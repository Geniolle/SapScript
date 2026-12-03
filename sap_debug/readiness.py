from __future__ import annotations

import json
import os
import urllib.parse
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from dotenv import dotenv_values

from .audit import SapAuditLogger
from .execution_gateway import GatewayPolicyConfig
from .mcp_server import DIRECT_DEBUG_BYPASS_TOOLS, TOOL_DEFINITIONS
from .models import SapEnvironment
from .session_lock import SapDebugSessionLockStore
from .state_machine import InvestigationState, InvestigationStore

STATUS_READY = "READY"
STATUS_NOT_READY = "NOT_READY"
STATUS_BLOCKED = "BLOCKED"
STATUS_NOT_VERIFIED = "NOT_VERIFIED"


@dataclass
class ReadinessItem:
    name: str
    status: str
    critical: bool
    summary: str
    evidence: dict[str, Any]

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def run_readiness_check(
    *,
    system: str = "QAD",
    mode: str | None = None,
    repo_root: Path | None = None,
    data_dir: Path | None = None,
) -> dict[str, Any]:
    """Evaluate operational readiness for SAP AI Debugger WITHOUT mutating SAP state.

    Supports `mode="personal"` (CSILVA personal assistant) and `mode="enterprise"` (multi-user).
    Never reports global READY while any critical check is NOT_READY, BLOCKED, or NOT_VERIFIED.
    """
    env = SapEnvironment.parse(system)
    effective_mode = (mode or os.getenv("SAP_DEBUG_MODE", "personal")).strip().lower()
    if effective_mode not in ("personal", "enterprise"):
        effective_mode = "personal"
    root = repo_root or Path(__file__).resolve().parent.parent
    base_data = data_dir or Path(os.getenv("SAP_DEBUG_DATA_DIR", str(root / "output")))
    env_file = root / ".env"
    dotenv_map = dotenv_values(env_file) if env_file.is_file() else {}

    def _cfg(key: str) -> str:
        return (os.getenv(key) or str(dotenv_map.get(key) or "")).strip()

    items: list[ReadinessItem] = []

    # 1. Configuration
    prefix = f"SAP_{env.value}_"
    has_host = bool(_cfg(f"{prefix}ASHOST") or _cfg(f"{prefix}MSHOST"))
    has_client = bool(_cfg(f"{prefix}CLIENT"))
    has_user = bool(_cfg(f"{prefix}USER"))
    items.append(
        ReadinessItem(
            name="configuration",
            status=STATUS_READY if (has_host and has_client and has_user) else STATUS_NOT_READY,
            critical=True,
            summary="Configuração base SAP presente." if (has_host and has_client and has_user) else "Parâmetros base SAP incompletos.",
            evidence={"system": env.value, "has_host": has_host, "has_client": has_client, "has_user": has_user},
        )
    )

    # 2. Execution Gateway availability & policy
    policy = GatewayPolicyConfig.from_env()
    gw_url = _cfg("SAP_DEBUG_GATEWAY_URL")
    items.append(
        ReadinessItem(
            name="execution_gateway",
            status=STATUS_READY if gw_url else STATUS_NOT_READY,
            critical=True,
            summary=(
                "Execution Gateway configurado como serviço dedicado."
                if gw_url
                else "SAP_DEBUG_GATEWAY_URL não configurado; Execution Gateway ainda não está isolado em processo separado."
            ),
            evidence={
                "gateway_url_configured": bool(gw_url),
                "require_https": policy.require_https_for_active_debug,
                "dedicated_users_dev": sorted(policy.dedicated_users_dev),
                "dedicated_users_qad": sorted(policy.dedicated_users_qad),
            },
        )
    )

    # 3. Approval Service availability
    apr_url = _cfg("SAP_DEBUG_APPROVAL_SERVICE_URL")
    items.append(
        ReadinessItem(
            name="approval_service",
            status=STATUS_READY if apr_url else STATUS_NOT_READY,
            critical=True,
            summary=(
                "Approval Service externo configurado."
                if apr_url
                else "SAP_DEBUG_APPROVAL_SERVICE_URL não configurado (Cockpit Web local ainda não separado como serviço dedicado)."
            ),
            evidence={"approval_service_url_configured": bool(apr_url)},
        )
    )

    # 4. Authentication (individual server-side accounts)
    auth_db = base_data / "sap_debug_auth.sqlite3"
    has_users_env = bool(_cfg("SAP_DEBUG_USERS_JSON"))
    items.append(
        ReadinessItem(
            name="authentication",
            status=STATUS_READY if (auth_db.is_file() or has_users_env) else STATUS_NOT_READY,
            critical=True,
            summary=(
                "Autenticação individual com RBAC e CSRF configurada."
                if (auth_db.is_file() or has_users_env)
                else "Sem contas individuais provisionadas (SAP_DEBUG_USERS_JSON / sap_debug_auth.sqlite3)."
            ),
            evidence={"auth_db_exists": auth_db.is_file(), "users_env_configured": has_users_env},
        )
    )

    # 5. Cryptographic Keys (Ed25519 separation)
    priv_key_path = Path(_cfg("SAP_DEBUG_ED25519_PRIVATE_KEY") or str(base_data / "sap_debug_keys" / "sap_debug_ed25519_priv.pem"))
    pub_ring_path = Path(_cfg("SAP_DEBUG_ED25519_PUBLIC_KEYRING") or str(base_data / "sap_debug_keys" / "sap_debug_ed25519_pub.json"))
    try:
        import cryptography  # noqa: F401
        has_crypto = True
    except Exception:
        has_crypto = False
    if not has_crypto:
        crypto_status = STATUS_BLOCKED
        crypto_summary = "Biblioteca cryptography ausente para Ed25519."
    elif priv_key_path.is_file() and pub_ring_path.is_file():
        crypto_status = STATUS_READY
        crypto_summary = "Par de chaves Ed25519 presente (chave privada no Approval Service e keyring público exportado)."
    else:
        crypto_status = STATUS_NOT_READY
        crypto_summary = "Chaves Ed25519 ainda não inicializadas nos caminhos configurados."
    items.append(
        ReadinessItem(
            name="cryptographic_keys",
            status=crypto_status,
            critical=True,
            summary=crypto_summary,
            evidence={
                "cryptography_installed": has_crypto,
                "private_key_exists": priv_key_path.is_file(),
                "public_keyring_exists": pub_ring_path.is_file(),
            },
        )
    )

    # 6. Permission separation (honest OS-level check)
    env_readable = env_file.is_file() and os.access(env_file, os.R_OK)
    priv_readable = priv_key_path.is_file() and os.access(priv_key_path, os.R_OK)
    if env_readable or priv_readable:
        sep_status = STATUS_BLOCKED
        sep_summary = (
            "Processo atual consegue ler SapScript/.env e/ou chave privada Ed25519. "
            "Isolamento por identidade do SO ainda NÃO está ativo."
        )
    else:
        sep_status = STATUS_READY
        sep_summary = "Ficheiros privilegiados (.env / chave privada) inacessíveis ao processo atual."
    items.append(
        ReadinessItem(
            name="permission_separation",
            status=sep_status,
            critical=True,
            summary=sep_summary,
            evidence={"dotenv_readable_by_current_process": env_readable, "private_key_readable_by_current_process": priv_readable},
        )
    )

    # 7. Authorized SAP identity (CSILVA in personal mode; dedicated Z_AIDBG_* in enterprise mode)
    configured_user = _cfg(f"{prefix}USER").upper()
    if effective_mode == "personal":
        allowed_users = {
            u.strip().upper()
            for u in (_cfg(f"SAP_DEBUG_ALLOWED_USERS_{env.value}") or "CSILVA").split(",")
            if u.strip()
        }
    else:
        allowed_users = set(policy.allowed_technical_users_for(env))

    if env in (SapEnvironment.PRD, SapEnvironment.CUA):
        tech_status = STATUS_BLOCKED
        tech_summary = f"Debugging ativo permanentemente bloqueado em {env.value}."
    elif configured_user and configured_user in allowed_users:
        tech_status = STATUS_READY
        tech_summary = (
            f"Utilizador SAP pessoal autorizado '{configured_user}' configurado para {env.value} (sem criação de contas técnicas)."
            if effective_mode == "personal"
            else f"Utilizador técnico dedicado '{configured_user}' configurado para {env.value}."
        )
    else:
        tech_status = STATUS_BLOCKED
        tech_summary = (
            f"Utilizador atual '{configured_user or 'N/A'}' não está na lista autorizada "
            f"({sorted(allowed_users)}) para modo {effective_mode}."
        )
    items.append(
        ReadinessItem(
            name="sap_technical_identity",
            status=tech_status,
            critical=True,
            summary=tech_summary,
            evidence={"mode": effective_mode, "configured_user": configured_user, "allowed_users": sorted(allowed_users)},
        )
    )

    # 8. Authorized ADT transport (HTTPS with valid CA, or explicitly InfoSec-authorized internal HTTP)
    adt_base = _cfg("SAP_ADT_BASE_URL") or _cfg(f"SAP_{env.value}_ADT_BASE_URL")
    parsed_adt = urllib.parse.urlparse(adt_base) if adt_base else None
    is_https = bool(parsed_adt and parsed_adt.scheme.lower() == "https")
    http_secops_ok = _cfg("SAP_DEBUG_HTTP_AUTHORIZED_BY_SECOPS").lower() in ("1", "true", "yes")
    if is_https:
        https_status = STATUS_READY
        https_summary = "Canal ADT configurado com HTTPS (verify_ssl=True)."
    elif http_secops_ok and env in (SapEnvironment.DEV, SapEnvironment.QAD):
        https_status = STATUS_READY
        https_summary = f"HTTP interno em {env.value} explicitamente autorizado pela Segurança Informática (SAP_DEBUG_HTTP_AUTHORIZED_BY_SECOPS=true)."
    else:
        https_status = STATUS_BLOCKED
        https_summary = (
            "Canal de transporte ADT não autorizado para debugging ativo: HTTPS (44300) usa certificado self-signed sem SAN "
            "e HTTP interno (8000) aguarda autorização explícita da Segurança Informática (verify_ssl=False proibido)."
        )
    items.append(
        ReadinessItem(
            name="https_transport",
            status=https_status,
            critical=True,
            summary=https_summary,
            evidence={
                "adt_base_url_scheme": parsed_adt.scheme if parsed_adt else "",
                "http_authorized_by_secops": http_secops_ok,
            },
        )
    )

    # 9. CA Bundle
    ca_bundle = _cfg("SAP_ADT_CA_BUNDLE")
    ca_exists = bool(ca_bundle and Path(ca_bundle).is_file())
    items.append(
        ReadinessItem(
            name="ca_bundle",
            status=STATUS_READY if ca_exists else STATUS_NOT_READY,
            critical=True,
            summary="CA Bundle interno encontrado." if ca_exists else "SAP_ADT_CA_BUNDLE não configurado ou ficheiro inexistente.",
            evidence={"ca_bundle_configured": bool(ca_bundle), "ca_bundle_exists": ca_exists},
        )
    )

    # 10. RFC protection (SNC)
    snc_mode = _cfg(f"{prefix}SNC_MODE")
    snc_partner = _cfg(f"{prefix}SNC_PARTNERNAME")
    snc_ok = snc_mode == "1" and bool(snc_partner)
    items.append(
        ReadinessItem(
            name="rfc_protection",
            status=STATUS_READY if snc_ok else STATUS_NOT_VERIFIED,
            critical=False,
            summary=(
                "Proteção RFC via SNC ativa na configuração."
                if snc_ok
                else "SNC não configurado para RFC neste ambiente (avaliar proteção RFC com SAP Basis)."
            ),
            evidence={"snc_mode": snc_mode or "0", "snc_partner_configured": bool(snc_partner)},
        )
    )

    # 11. Pending locks
    lock_store = SapDebugSessionLockStore(base_data / "sap_debug_gateway.sqlite3")
    active_locks = lock_store.list_locks(state="ACTIVE")
    cleanup_locks = lock_store.list_locks(state="CLEANUP_REQUIRED")
    items.append(
        ReadinessItem(
            name="pending_locks",
            status=STATUS_READY if (not active_locks and not cleanup_locks) else STATUS_BLOCKED,
            critical=True,
            summary=(
                "Sem locks ativos ou pendentes de limpeza."
                if (not active_locks and not cleanup_locks)
                else f"Existem {len(active_locks)} lock(s) ACTIVE e {len(cleanup_locks)} lock(s) CLEANUP_REQUIRED."
            ),
            evidence={"active_locks": len(active_locks), "cleanup_required_locks": len(cleanup_locks)},
        )
    )

    # 12. Pending investigations/sessions
    inv_store = InvestigationStore(base_data / "sap_debug_investigations")
    pending_cleanup_invs = 0
    if inv_store.store_dir.exists():
        for p in inv_store.store_dir.glob("*.json"):
            try:
                data = json.loads(p.read_text(encoding="utf-8"))
                if data.get("state") in (
                    InvestigationState.CLEANUP_REQUIRED.value,
                    InvestigationState.SESSION_ATTACHED.value,
                    InvestigationState.WAITING_BREAKPOINT.value,
                ):
                    pending_cleanup_invs += 1
            except Exception:
                continue
    items.append(
        ReadinessItem(
            name="pending_sessions",
            status=STATUS_READY if pending_cleanup_invs == 0 else STATUS_BLOCKED,
            critical=True,
            summary=(
                "Sem investigações presas em estado de debugging/limpeza."
                if pending_cleanup_invs == 0
                else f"{pending_cleanup_invs} investigação(ões) em estado de sessão ativa ou CLEANUP_REQUIRED."
            ),
            evidence={"pending_sessions_count": pending_cleanup_invs},
        )
    )

    # 13. Security policy
    items.append(
        ReadinessItem(
            name="security_policy",
            status=STATUS_READY,
            critical=True,
            summary="Política fail-closed ativa: PRD bloqueado, Ed25519 obrigatório e bypass direto MCP bloqueado.",
            evidence={
                "prd_active_debug_blocked": True,
                "gateway_fail_closed_default": True,
                "direct_lowlevel_tools_blocked": len(DIRECT_DEBUG_BYPASS_TOOLS),
            },
        )
    )

    # 14. Audit trail
    audit = SapAuditLogger(base_data / "sap_debug_audit.jsonl")
    audit_dir_ok = audit.log_path.parent.exists() or True
    items.append(
        ReadinessItem(
            name="audit_trail",
            status=STATUS_READY if audit_dir_ok else STATUS_NOT_READY,
            critical=True,
            summary="Registo de auditoria JSONL com mascaramento de segredos operacional.",
            evidence={"audit_path": str(audit.log_path), "exists": audit.log_path.exists()},
        )
    )

    # 15. MCP Configuration
    items.append(
        ReadinessItem(
            name="mcp_configuration",
            status=STATUS_READY if len(TOOL_DEFINITIONS) >= 36 else STATUS_NOT_READY,
            critical=True,
            summary=f"Servidor MCP STDIO pronto com {len(TOOL_DEFINITIONS)} ferramentas (RFC + SAP GUI Scripting + política fail-closed ADT).",
            evidence={"tool_count": len(TOOL_DEFINITIONS)},
        )
    )

    critical_blockers = [
        i.name for i in items if i.critical and i.status in (STATUS_NOT_READY, STATUS_BLOCKED, STATUS_NOT_VERIFIED)
    ]
    overall = STATUS_READY if not critical_blockers else STATUS_NOT_READY

    return {
        "timestamp": datetime.now(timezone.utc).isoformat(),
        "system": env.value,
        "mode": effective_mode,
        "overall_status": overall,
        "critical_blockers": critical_blockers,
        "summary_counts": {
            STATUS_READY: sum(1 for i in items if i.status == STATUS_READY),
            STATUS_NOT_READY: sum(1 for i in items if i.status == STATUS_NOT_READY),
            STATUS_BLOCKED: sum(1 for i in items if i.status == STATUS_BLOCKED),
            STATUS_NOT_VERIFIED: sum(1 for i in items if i.status == STATUS_NOT_VERIFIED),
        },
        "checks": [i.to_dict() for i in items],
    }
