from __future__ import annotations

from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from enum import Enum
from typing import Any


class SapEnvironment(str, Enum):
    DEV = "DEV"
    QAD = "QAD"
    PRD = "PRD"
    CUA = "CUA"

    @classmethod
    def parse(cls, value: str | None, default: str = "DEV") -> "SapEnvironment":
        normalized = str(value or default).strip().upper()
        try:
            return cls(normalized)
        except ValueError as exc:
            raise ValueError(f"Unsupported SAP environment: {value}") from exc


@dataclass(frozen=True)
class AdtEndpointConfig:
    """Connection settings for SAP ADT HTTP/HTTPS REST services.

    Passwords are never serialized in __repr__ or dictionaries.
    """

    environment: SapEnvironment
    host: str
    port: int
    client: str
    user: str
    passwd: str = field(repr=False)
    scheme: str = "https"
    verify_ssl: bool = True
    ca_bundle: str | None = None
    timeout_seconds: float = 15.0
    lang: str = "PT"

    @property
    def base_url(self) -> str:
        return f"{self.scheme}://{self.host}:{self.port}"

    def safe_summary(self) -> dict[str, Any]:
        return {
            "environment": self.environment.value,
            "base_url": self.base_url,
            "client": self.client,
            "user": self.user,
            "verify_ssl": self.verify_ssl,
            "ca_bundle_configured": bool(self.ca_bundle),
            "timeout_seconds": self.timeout_seconds,
        }


@dataclass
class SystemInfo:
    environment: str
    sysid: str = ""
    client: str = ""
    sap_release: str = ""
    sap_basis_release: str = ""
    sap_basis_sp: str = ""
    s4core_release: str = ""
    s4core_sp: str = ""
    db_system: str = ""
    os_type: str = ""
    host: str = ""
    http_host: str = ""
    http_port: str = ""
    https_host: str = ""
    https_port: str = ""
    user: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class AdtCapabilities:
    environment: str
    adt_reachable: bool = False
    base_url: str = ""
    http_status: int | None = None
    ssl_verified: bool = False
    total_collections: int = 0
    debugger_supported: bool = False
    breakpoints_supported: bool = False
    listeners_supported: bool = False
    stack_supported: bool = False
    batch_supported: bool = False
    traces_supported: bool = False
    source_read_supported: bool = False
    message_search_supported: bool = False
    dumps_adt_supported: bool = False
    announced_debugger_hrefs: list[str] = field(default_factory=list)
    authorizations: dict[str, Any] = field(default_factory=dict)
    limitations: list[str] = field(default_factory=list)
    error: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class Breakpoint:
    breakpoint_id: str
    environment: str
    object_uri: str
    line: int
    kind: str = "line"  # line | function | method | external
    user: str = ""
    owner_session: str = ""
    created_by_tool: bool = True
    created_at: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())
    active: bool = True

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class DebugSession:
    session_id: str
    debuggee_id: str
    environment: str
    user: str
    program: str = ""
    include: str = ""
    line: int = 0
    attached: bool = False
    steps_executed: int = 0
    started_at: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class StackFrame:
    index: int
    program: str
    include: str
    event_name: str
    event_type: str
    line: int
    uri: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class VariableInfo:
    name: str
    var_type: str
    value: str
    length: int | None = None
    is_table: bool = False
    is_structure: bool = False
    is_reference: bool = False

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class AuditEntry:
    timestamp: str
    environment: str
    client: str
    user: str
    tool_name: str
    abap_object: str
    operation: str
    session_id: str
    result: str
    duration_ms: float
    error: str = ""
    approval: str = ""
    dry_run: bool = False

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class DiagnosticFinding:
    category: str  # fact | hypothesis | recommendation
    summary: str
    evidence: str = ""
    source: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class DiagnosticReport:
    problem_description: str
    system: str
    client: str
    sap_process: str = ""
    error_message: str = ""
    abap_program: str = ""
    abap_include: str = ""
    abap_class: str = ""
    abap_method: str = ""
    code_line: int | None = None
    call_stack: list[dict[str, Any]] = field(default_factory=list)
    relevant_variables: list[dict[str, Any]] = field(default_factory=list)
    logical_condition: str = ""
    related_sap_config: list[dict[str, Any]] = field(default_factory=list)
    evidences: list[DiagnosticFinding] = field(default_factory=list)
    hypotheses: list[DiagnosticFinding] = field(default_factory=list)
    root_cause: str = "Causa raiz ainda não comprovada."
    root_cause_proven: bool = False
    confidence: str = "low"  # low | medium | high
    recommended_solution: str = ""
    functional_impacts: list[str] = field(default_factory=list)
    risks: list[str] = field(default_factory=list)
    next_steps: list[str] = field(default_factory=list)
    generated_at: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())

    def to_dict(self) -> dict[str, Any]:
        data = asdict(self)
        return data

    def to_markdown(self) -> str:
        lines: list[str] = [
            f"# Relatório de Diagnóstico SAP — {self.system} (Mandante {self.client})",
            "",
            f"- **Gerado em (UTC):** {self.generated_at}",
            f"- **Descrição do problema:** {self.problem_description}",
            f"- **Processo SAP:** {self.sap_process or 'Não identificado'}",
            f"- **Mensagem de erro:** {self.error_message or 'Não especificada'}",
            f"- **Programa ABAP:** `{self.abap_program or 'N/A'}`",
            f"- **Include:** `{self.abap_include or 'N/A'}`",
            f"- **Classe / Método:** `{self.abap_class or 'N/A'}` / `{self.abap_method or 'N/A'}`",
            f"- **Linha de código:** {self.code_line if self.code_line is not None else 'N/A'}",
            f"- **Condição lógica identificada:** {self.logical_condition or 'Não comprovada'}",
            f"- **Causa raiz comprovada:** {'Sim' if self.root_cause_proven else 'Não'}",
            f"- **Grau de confiança:** `{self.confidence}`",
            "",
            "## Causa Raiz",
            "",
            self.root_cause,
            "",
            "## Evidências Recolhidas (Factos Comprovados)",
            "",
        ]
        if self.evidences:
            for item in self.evidences:
                src = f" *({item.source})*" if item.source else ""
                ev = f" — `{item.evidence}`" if item.evidence else ""
                lines.append(f"- {item.summary}{ev}{src}")
        else:
            lines.append("- Nenhuma evidência técnica comprovada foi recolhida.")

        lines.extend(["", "## Hipóteses", ""])
        if self.hypotheses:
            for item in self.hypotheses:
                ev = f" — {item.evidence}" if item.evidence else ""
                lines.append(f"- {item.summary}{ev}")
        else:
            lines.append("- Sem hipóteses adicionais registadas.")

        lines.extend(["", "## Call Stack", ""])
        if self.call_stack:
            for frame in self.call_stack:
                lines.append(
                    f"- #{frame.get('index', '?')} `{frame.get('program', '')}` / "
                    f"`{frame.get('include', '')}`:{frame.get('line', '?')} ({frame.get('event_name', '')})"
                )
        else:
            lines.append("- Call stack indisponível (sem sessão ativa de debugger).")

        lines.extend(["", "## Variáveis Relevantes", ""])
        if self.relevant_variables:
            for var in self.relevant_variables:
                lines.append(f"- `{var.get('name', '')}` ({var.get('var_type', '')}) = `{var.get('value', '')}`")
        else:
            lines.append("- Sem variáveis inspecionadas.")

        lines.extend(["", "## Configurações SAP Relacionadas", ""])
        if self.related_sap_config:
            for cfg in self.related_sap_config:
                lines.append(f"- {cfg}")
        else:
            lines.append("- Nenhuma configuração adicional validada.")

        lines.extend([
            "",
            "## Solução Recomendada",
            "",
            self.recommended_solution or "Aguardar validação técnica adicional antes de propor alteração.",
            "",
            "## Impactos Funcionais",
            "",
        ])
        for imp in (self.functional_impacts or ["Nenhum impacto funcional confirmado nesta fase."]):
            lines.append(f"- {imp}")

        lines.extend(["", "## Riscos", ""])
        for risk in (self.risks or ["Sem riscos operacionais adicionais identificados em modo leitura."]):
            lines.append(f"- {risk}")

        lines.extend(["", "## Próximos Passos", ""])
        for step in (self.next_steps or ["Rever evidências recolhidas e confirmar se é necessário debugging em DEV."]):
            lines.append(f"- {step}")

        return "\n".join(lines) + "\n"
