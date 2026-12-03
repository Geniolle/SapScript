from __future__ import annotations

import base64
import http.cookiejar
import os
import ssl
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from typing import Any, Callable

from .models import AdtCapabilities, AdtEndpointConfig, SapEnvironment
from .security import SapSecurityGuard, mask_sensitive_text


class AdtHttpError(RuntimeError):
    """Structured error raised for SAP ADT HTTP/TLS/timeout failures."""

    def __init__(
        self,
        message: str,
        *,
        status_code: int | None = None,
        url: str = "",
        response_body: str = "",
        is_ssl_error: bool = False,
        is_timeout: bool = False,
    ) -> None:
        super().__init__(mask_sensitive_text(message))
        self.status_code = status_code
        self.url = url
        self.response_body = mask_sensitive_text(response_body[:500])
        self.is_ssl_error = is_ssl_error
        self.is_timeout = is_timeout


@dataclass
class AdtResponse:
    status: int
    headers: dict[str, str]
    body: str


class SapAdtClient:
    """Stateful SAP ABAP Development Tools (ADT) REST client using Python stdlib.

    Supports:
    - Basic authentication using existing project credentials (.env)
    - HTTPS with TLS certificate validation by default (optional CA bundle via SAP_ADT_CA_BUNDLE)
    - Automatic CSRF token fetch & stateful session cookies (sap-contextid)
    - ADT discovery parsing (/sap/bc/adt/discovery)
    - Source code reading when ADT is reachable
    - Strict enforcement via SapSecurityGuard
    """

    def __init__(
        self,
        config: AdtEndpointConfig,
        security_guard: SapSecurityGuard,
        *,
        transport: Callable[[urllib.request.Request, float, ssl.SSLContext | None], AdtResponse] | None = None,
    ) -> None:
        self.config = config
        self.security_guard = security_guard
        self._transport = transport
        self._cookie_jar = http.cookiejar.CookieJar()
        self._csrf_token: str | None = None
        self._context_id: str | None = None
        self._ssl_context = self._build_ssl_context()

    def _build_ssl_context(self) -> ssl.SSLContext | None:
        if self.config.scheme.lower() != "https":
            return None
        if self.config.ca_bundle:
            return ssl.create_default_context(cafile=self.config.ca_bundle)
        ctx = ssl.create_default_context()
        if not self.config.verify_ssl:
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
        return ctx

    @classmethod
    def from_env(
        cls,
        environment: str | SapEnvironment,
        security_guard: SapSecurityGuard,
        *,
        host_override: str | None = None,
        port_override: int | None = None,
        scheme_override: str | None = None,
    ) -> "SapAdtClient":
        from sap_rfc._rfc_common import build_connection_params_for, find_project_root, load_project_env

        env = environment if isinstance(environment, SapEnvironment) else SapEnvironment.parse(environment)
        load_project_env(find_project_root())
        rfc_params = build_connection_params_for(env.value)

        env_key = env.value
        scheme = (
            scheme_override
            or os.getenv(f"SAP_{env_key}_ADT_SCHEME")
            or os.getenv("SAP_ADT_SCHEME")
            or "https"
        ).strip().lower()

        default_port = 44300 if scheme == "https" else 8000
        raw_port = (
            str(port_override)
            if port_override is not None
            else os.getenv(f"SAP_{env_key}_ADT_PORT")
            or os.getenv("SAP_ADT_PORT")
            or str(default_port)
        )
        host = (
            host_override
            or os.getenv(f"SAP_{env_key}_ADT_HOST")
            or rfc_params["ashost"]
        ).strip()

        ca_bundle = (
            os.getenv(f"SAP_{env_key}_ADT_CA_BUNDLE")
            or os.getenv("SAP_ADT_CA_BUNDLE")
            or None
        )
        verify_ssl_raw = (
            os.getenv(f"SAP_{env_key}_ADT_VERIFY_SSL")
            or os.getenv("SAP_ADT_VERIFY_SSL")
            or "true"
        ).strip().lower()
        verify_ssl = verify_ssl_raw not in ("0", "false", "no")

        timeout_raw = os.getenv("SAP_ADT_TIMEOUT_SECONDS", "15").strip()
        try:
            timeout_seconds = float(timeout_raw)
        except ValueError:
            timeout_seconds = 15.0

        cfg = AdtEndpointConfig(
            environment=env,
            host=host,
            port=int(raw_port),
            client=rfc_params["client"],
            user=rfc_params["user"],
            passwd=rfc_params["passwd"],
            scheme=scheme,
            verify_ssl=verify_ssl,
            ca_bundle=ca_bundle,
            timeout_seconds=timeout_seconds,
            lang=rfc_params.get("lang", "PT"),
        )
        return cls(cfg, security_guard)

    def _auth_header(self) -> str:
        raw = f"{self.config.user}:{self.config.passwd}".encode("utf-8")
        return "Basic " + base64.b64encode(raw).decode("ascii")

    def _build_url(self, path: str, params: dict[str, str] | None = None) -> str:
        clean_path = path if path.startswith("/") else f"/{path}"
        query = {"sap-client": self.config.client}
        if params:
            query.update(params)
        return f"{self.config.base_url}{clean_path}?{urllib.parse.urlencode(query)}"

    def request(
        self,
        method: str,
        path: str,
        *,
        params: dict[str, str] | None = None,
        headers: dict[str, str] | None = None,
        body: str | bytes | None = None,
        stateful: bool = False,
        require_csrf: bool = False,
        timeout: float | None = None,
    ) -> AdtResponse:
        upper_method = method.strip().upper()
        self.security_guard.assert_http_method_allowed(upper_method, path)

        if require_csrf and not self._csrf_token:
            self.fetch_csrf_token()

        url = self._build_url(path, params)
        data = body.encode("utf-8") if isinstance(body, str) else body
        req = urllib.request.Request(url, data=data, method=upper_method)
        req.add_header("Authorization", self._auth_header())
        req.add_header("X-sap-adt-sessiontype", "stateful" if stateful else "stateless")
        if self._context_id and stateful:
            req.add_header("sap-contextid", self._context_id)
        if require_csrf and self._csrf_token:
            req.add_header("X-CSRF-Token", self._csrf_token)
        if headers:
            for k, v in headers.items():
                req.add_header(k, v)

        effective_timeout = timeout if timeout is not None else self.config.timeout_seconds
        if self._transport is not None:
            resp = self._transport(req, effective_timeout, self._ssl_context)
        else:
            resp = self._execute_urllib(req, effective_timeout)

        # Capture CSRF token and context id when returned
        lower_headers = {k.lower(): v for k, v in resp.headers.items()}
        if "x-csrf-token" in lower_headers and lower_headers["x-csrf-token"].lower() != "required":
            self._csrf_token = lower_headers["x-csrf-token"]
        if "sap-contextid" in lower_headers:
            self._context_id = lower_headers["sap-contextid"]
        return resp

    def _execute_urllib(self, req: urllib.request.Request, timeout: float) -> AdtResponse:
        handlers: list[Any] = [urllib.request.HTTPCookieProcessor(self._cookie_jar)]
        if self._ssl_context is not None:
            handlers.append(urllib.request.HTTPSHandler(context=self._ssl_context))
        opener = urllib.request.build_opener(*handlers)
        try:
            with opener.open(req, timeout=timeout) as resp:
                raw_body = resp.read().decode("utf-8", errors="replace")
                hdrs = {k: v for k, v in resp.headers.items()}
                return AdtResponse(status=int(resp.status), headers=hdrs, body=raw_body)
        except urllib.error.HTTPError as exc:
            err_body = ""
            try:
                err_body = exc.read().decode("utf-8", errors="replace")
            except Exception:
                pass
            raise AdtHttpError(
                f"SAP ADT HTTP {exc.code} on {req.get_method()} {req.full_url}: {exc.reason}",
                status_code=int(exc.code),
                url=req.full_url,
                response_body=err_body,
            ) from exc
        except urllib.error.URLError as exc:
            reason_str = str(exc.reason)
            is_ssl = isinstance(exc.reason, ssl.SSLError) or "CERTIFICATE_VERIFY_FAILED" in reason_str
            is_timeout = isinstance(exc.reason, TimeoutError) or "timed out" in reason_str.lower()
            raise AdtHttpError(
                f"SAP ADT connection error on {req.full_url}: {reason_str}",
                url=req.full_url,
                is_ssl_error=is_ssl,
                is_timeout=is_timeout,
            ) from exc
        except TimeoutError as exc:
            raise AdtHttpError(
                f"SAP ADT request timed out after {timeout}s on {req.full_url}",
                url=req.full_url,
                is_timeout=True,
            ) from exc

    def fetch_csrf_token(self) -> str:
        resp = self.request(
            "GET",
            "/sap/bc/adt/discovery",
            headers={"X-CSRF-Token": "Fetch", "Accept": "application/atomsvc+xml"},
            stateful=True,
        )
        lower_headers = {k.lower(): v for k, v in resp.headers.items()}
        token = lower_headers.get("x-csrf-token", "")
        if token:
            self._csrf_token = token
        return token

    def discover_capabilities(self) -> AdtCapabilities:
        caps = AdtCapabilities(
            environment=self.config.environment.value,
            base_url=self.config.base_url,
            ssl_verified=bool(self.config.scheme == "https" and self.config.verify_ssl),
        )
        try:
            resp = self.request(
                "GET",
                "/sap/bc/adt/discovery",
                headers={"Accept": "application/atomsvc+xml"},
            )
            caps.adt_reachable = True
            caps.http_status = resp.status
            root = ET.fromstring(resp.body)
            hrefs = sorted(
                {
                    elem.attrib.get("href", "")
                    for elem in root.iter()
                    if elem.tag.endswith("collection") and elem.attrib.get("href")
                }
            )
            caps.total_collections = len(hrefs)
            dbg_hrefs = [h for h in hrefs if "/debugger" in h.lower()]
            caps.announced_debugger_hrefs = dbg_hrefs
            caps.debugger_supported = any(h.lower() == "/sap/bc/adt/debugger" for h in hrefs)
            caps.breakpoints_supported = any("/debugger/breakpoints" in h.lower() for h in hrefs)
            caps.listeners_supported = any("/debugger/listeners" in h.lower() for h in hrefs)
            caps.stack_supported = any("/debugger/stack" in h.lower() for h in hrefs)
            caps.batch_supported = any("/debugger/batch" in h.lower() for h in hrefs)
            caps.traces_supported = any("/runtime/traces/abaptraces" in h.lower() for h in hrefs)
            caps.source_read_supported = any("/programs/programs" in h.lower() for h in hrefs)
            caps.message_search_supported = any("messagesearch" in h.lower() for h in hrefs)
            caps.dumps_adt_supported = any("/runtime/dumps" in h.lower() for h in hrefs)
            if not caps.dumps_adt_supported:
                caps.limitations.append(
                    "ADT endpoint /sap/bc/adt/runtime/dumps não anunciado; leitura de dumps ST22 usa RFC (SNAP)."
                )
        except AdtHttpError as exc:
            caps.adt_reachable = False
            caps.http_status = exc.status_code
            caps.error = str(exc)
            if exc.is_ssl_error:
                caps.limitations.append(
                    "Certificado HTTPS self-signed/não confiável. Configurar SAP_ADT_CA_BUNDLE com a CA interna."
                )
        except ET.ParseError as exc:
            caps.adt_reachable = False
            caps.error = f"Invalid XML from /sap/bc/adt/discovery: {exc}"
        return caps

    def read_source(self, object_uri: str) -> str:
        """Read ABAP source code via ADT (strictly GET)."""
        resp = self.request("GET", object_uri, headers={"Accept": "text/plain"})
        return resp.body
