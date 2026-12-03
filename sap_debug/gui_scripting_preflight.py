from __future__ import annotations

import winreg
from dataclasses import asdict, dataclass, field
from typing import Any

from .audit import SapAuditLogger
from .models import SapEnvironment
from .rfc_adapter import SapRfcDiagnosticsClient
from .security import SapSecurityError, mask_sensitive_data

PRIMARY_SCRIPTING_PARAM = "sapgui/user_scripting"
COMPLEMENTARY_SCRIPTING_PARAMS: tuple[str, ...] = (
    "sapgui/user_scripting_per_user",
    "sapgui/user_scripting_set_readonly",
    "sapgui/user_scripting_disable_recording",
    "sapgui/user_scripting_force_notification",
)
ACTIVE_VALUES: frozenset[str] = frozenset({"TRUE", "1", "X", "YES"})


@dataclass
class ScriptingPreflightReport:
    environment: str
    system_id: str
    client: str
    user: str
    primary_parameter: str
    before_value: str
    after_value: str
    active: bool
    changed: bool
    complementary_parameters: dict[str, str] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    blockers: list[str] = field(default_factory=list)
    error: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def inspect_local_sapgui_registry() -> dict[str, Any]:
    """Read-only inspection of local Windows SAP GUI Scripting client settings (HKCU)."""
    result: dict[str, Any] = {"checked": True, "user_scripting_enabled": None, "notify_attach": None, "notify_open": None}
    key_path = r"Software\SAP\SAPGUI Front\SAP Frontend Server\Scripting"
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
            for reg_name, out_key in (
                ("UserScripting", "user_scripting_enabled"),
                ("WarnOnAttach", "notify_attach"),
                ("WarnOnConnection", "notify_open"),
            ):
                try:
                    val, _ = winreg.QueryValueEx(key, reg_name)
                    result[out_key] = val
                except FileNotFoundError:
                    pass
    except FileNotFoundError:
        result["registry_key_found"] = False
    except Exception as exc:
        result["registry_error"] = str(exc)
    return result


class SapGuiScriptingPreflight:
    """Validates and (in DEV/QAD only) dynamically enables `sapgui/user_scripting` via RFC.

    Uses SapScript's existing RFC layer (TH_GET_PARAMETER / TH_CHANGE_PARAMETER with CHECK_PARAMETER=1):
    - Only S4D (DEV) and S4Q (QAD) are eligible for dynamic activation.
    - PRD / CUA are NEVER modified.
    - Never touches RZ10 permanent profiles or restarts instances.
    - Reads 4 complementary parameters strictly in read-only mode (never alters them).
    - Records every check and dynamic change in the audit log.
    """

    def __init__(
        self,
        *,
        environment: str | SapEnvironment,
        rfc_client: SapRfcDiagnosticsClient | None = None,
        audit_logger: SapAuditLogger | None = None,
        allowed_user: str = "CSILVA",
        allow_dynamic_enable: bool = True,
    ) -> None:
        self.environment = (
            environment if isinstance(environment, SapEnvironment) else SapEnvironment.parse(environment)
        )
        self._rfc = rfc_client
        self.audit = audit_logger or SapAuditLogger()
        self.allowed_user = allowed_user.strip().upper()
        self.allow_dynamic_enable = allow_dynamic_enable

    @staticmethod
    def _read_param(conn: Any, param_name: str) -> str:
        res = conn.call("TH_GET_PARAMETER", PARAMETER_NAME=param_name)
        return str((res or {}).get("PARAMETER_VALUE") or "").strip().upper()

    @staticmethod
    def _analyze_complementary(params: dict[str, str]) -> tuple[list[str], list[str]]:
        warnings: list[str] = []
        blockers: list[str] = []
        if params.get("sapgui/user_scripting_set_readonly") in ACTIVE_VALUES:
            blockers.append(
                "sapgui/user_scripting_set_readonly=TRUE impede envio de comandos ativos (Step Into/Over/Out/Continue); "
                "apenas leitura funcionará até ajuste manual na RZ11."
            )
        if params.get("sapgui/user_scripting_per_user") in ACTIVE_VALUES:
            warnings.append(
                "sapgui/user_scripting_per_user=TRUE ativo: o utilizador CSILVA necessita de autorização S_SCR."
            )
        if params.get("sapgui/user_scripting_force_notification") in ACTIVE_VALUES:
            warnings.append(
                "sapgui/user_scripting_force_notification=TRUE ativo: o SAP GUI exibirá aviso local ao anexar scripting."
            )
        if params.get("sapgui/user_scripting_disable_recording") in ACTIVE_VALUES:
            warnings.append(
                "sapgui/user_scripting_disable_recording=TRUE ativo (não impede o SAP AI Debugger)."
            )
        return warnings, blockers

    def ensure_ready(self) -> ScriptingPreflightReport:
        t0 = self.audit.start_timer()
        if self.environment in (SapEnvironment.PRD, SapEnvironment.CUA):
            raise SapSecurityError(
                f"Validação/ativação de SAP GUI Scripting para debugging é proibida em {self.environment.value}."
            )

        own_rfc = self._rfc is None
        rfc = self._rfc or SapRfcDiagnosticsClient(self.environment)
        sysid = self.environment.value
        client = ""
        user = self.allowed_user

        try:
            conn = rfc._ensure_connection()
            try:
                info = rfc.get_system_info()
                sysid = info.sysid or sysid
                client = info.client or client
                user = (info.user or user).strip().upper()
            except Exception:
                pass

            if user and user != self.allowed_user:
                raise SapSecurityError(
                    f"Utilizador RFC '{user}' não corresponde ao utilizador autorizado '{self.allowed_user}'."
                )

            before = self._read_param(conn, PRIMARY_SCRIPTING_PARAM)
            after = before
            changed = False
            error_msg: str | None = None

            if before not in ACTIVE_VALUES:
                if not self.allow_dynamic_enable:
                    error_msg = (
                        f"{PRIMARY_SCRIPTING_PARAM}='{before or 'FALSE'}' e ativação dinâmica desativada. "
                        "Ative manualmente na RZ11."
                    )
                else:
                    try:
                        conn.call(
                            "TH_CHANGE_PARAMETER",
                            PARAMETER_NAME=PRIMARY_SCRIPTING_PARAM,
                            PARAMETER_VALUE="TRUE",
                            CHECK_PARAMETER=1,
                        )
                        after = self._read_param(conn, PRIMARY_SCRIPTING_PARAM)
                        changed = after != before
                        if after not in ACTIVE_VALUES:
                            error_msg = (
                                f"TH_CHANGE_PARAMETER executou sem exceção mas {PRIMARY_SCRIPTING_PARAM} "
                                f"permaneceu '{after}'. Requer intervenção manual na RZ11."
                            )
                    except Exception as exc:
                        error_msg = (
                            f"Falha ao alterar dinamicamente {PRIMARY_SCRIPTING_PARAM} via TH_CHANGE_PARAMETER "
                            f"(sem contorno de autorizações — requer intervenção manual na RZ11): {exc}"
                        )

            comp_values: dict[str, str] = {}
            for pname in COMPLEMENTARY_SCRIPTING_PARAMS:
                try:
                    comp_values[pname] = self._read_param(conn, pname) or "FALSE"
                except Exception as exc:
                    comp_values[pname] = f"ERROR: {exc}"

            warnings, blockers = self._analyze_complementary(comp_values)
            active = after in ACTIVE_VALUES
            if not active and not error_msg:
                error_msg = f"{PRIMARY_SCRIPTING_PARAM} não está ativo ('{after}')."

            report = ScriptingPreflightReport(
                environment=self.environment.value,
                system_id=sysid,
                client=client,
                user=user,
                primary_parameter=PRIMARY_SCRIPTING_PARAM,
                before_value=before or "FALSE",
                after_value=after or "FALSE",
                active=active,
                changed=changed,
                complementary_parameters=comp_values,
                warnings=warnings,
                blockers=blockers,
                error=error_msg,
            )

            self.audit.record(
                environment=sysid,
                client=client,
                user=user,
                tool_name="sap_gui_scripting_preflight",
                abap_object=PRIMARY_SCRIPTING_PARAM,
                operation="dynamic_enable" if changed else "check_parameter",
                result="ok" if active else "error",
                duration_ms=self.audit.elapsed_ms(t0),
                error=error_msg or "",
            )
            return report
        finally:
            if own_rfc:
                rfc.close()
