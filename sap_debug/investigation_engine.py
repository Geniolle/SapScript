from __future__ import annotations

import json
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .adt_client import SapAdtClient
from .audit import SapAuditLogger
from .debugger_client import SapDebuggerClient
from .finance_profiles import interpret_problem_description
from .models import SapEnvironment
from .rfc_adapter import SapRfcDiagnosticsClient
from .security import SapSecurityError, SapSecurityGuard, mask_sensitive_data
from .source_analyzer import SapSourceAnalyzer
from .state_machine import (
    ApprovalStore,
    DebugPlan,
    InvestigationHypothesis,
    InvestigationRecord,
    InvestigationState,
    InvestigationStore,
    OperationalLimits,
    compute_plan_hash,
)


class AutonomousInvestigationEngine:
    """Persistent, state-machine-driven SAP AI Debugger Investigation Engine (Etapas A–F)."""

    def __init__(
        self,
        *,
        environment: SapEnvironment,
        rfc_client: SapRfcDiagnosticsClient,
        security_guard: SapSecurityGuard,
        audit_logger: SapAuditLogger,
        adt_client: SapAdtClient | None = None,
        debugger_client: SapDebuggerClient | None = None,
        store: InvestigationStore | None = None,
        approval_store: ApprovalStore | None = None,
        source_analyzer: SapSourceAnalyzer | None = None,
        limits: OperationalLimits | None = None,
    ) -> None:
        self.environment = environment
        self.rfc = rfc_client
        self.guard = security_guard
        self.audit = audit_logger
        self.adt = adt_client
        self.debugger = debugger_client or (
            SapDebuggerClient(adt_client, security_guard, audit_logger) if adt_client is not None else None
        )
        self.store = store or InvestigationStore()
        self.approvals = approval_store or ApprovalStore()
        self.analyzer = source_analyzer or SapSourceAnalyzer()
        self.limits = limits or OperationalLimits()

    def _increment_counter(self, record: InvestigationRecord, counter_name: str, limit_key: str) -> None:
        current = int(record.counters.get(counter_name, 0))
        max_val = int(record.limits.get(limit_key, 9999))
        if current >= max_val:
            raise SapSecurityError(f"Operational limit exceeded: {counter_name} ({current}/{max_val}).")
        record.counters[counter_name] = current + 1

    # --- Etapa A: Interpretação ---
    def create_investigation(
        self,
        *,
        problem_description: str,
        user: str = "",
        client: str = "100",
        message_class: str | None = None,
        message_number: str | None = None,
        investigation_id: str | None = None,
    ) -> InvestigationRecord:
        inv_id = investigation_id or f"inv_{uuid.uuid4().hex[:12]}"
        interp, profile = interpret_problem_description(
            problem_description,
            system=self.environment.value,
            client=client,
            explicit_message_class=message_class,
            explicit_message_number=message_number,
        )
        record = InvestigationRecord(
            investigation_id=inv_id,
            problem_description=problem_description,
            system=self.environment.value,
            client=str(client),
            user=user or (self.adt.config.user if self.adt else ""),
            state=InvestigationState.CREATED.value,
            interpretation=interp,
            finance_profile=profile.to_dict(),
            limits=self.limits.to_dict(),
        )
        self.store.save(record)
        return record

    def get_status(self, investigation_id: str) -> dict[str, Any]:
        rec = self.store.load(investigation_id)
        return {
            "investigation_id": rec.investigation_id,
            "state": rec.state,
            "system": rec.system,
            "client": rec.client,
            "counters": rec.counters,
            "limits": rec.limits,
            "cleanup_status": rec.cleanup_status,
            "updated_at": rec.updated_at,
            "error": rec.error,
        }

    # --- Etapa B: Recolha de evidências (idempotente) ---
    def collect_evidence(
        self,
        investigation_id: str,
        *,
        log_object: str | None = None,
        jobname: str | None = None,
        include_dumps: bool = False,
    ) -> InvestigationRecord:
        rec = self.store.load(investigation_id)
        step_key = f"collect_evidence:{log_object or ''}:{jobname or ''}:{include_dumps}"
        if step_key in rec.completed_steps:
            return rec  # Idempotent: do not repeat already-completed evidence collection

        if rec.state == InvestigationState.CREATED.value:
            self.store.transition(rec, InvestigationState.COLLECTING_EVIDENCE, reason="Starting read-only evidence collection")

        # 1. T100 error message
        msg_cls = rec.interpretation.get("message_class", "")
        msg_num = rec.interpretation.get("message_number", "")
        if msg_cls and msg_num:
            self._increment_counter(rec, "rfc_calls", "max_rfc_calls")
            t100 = self.rfc.get_error_message(msg_cls, msg_num)
            if t100:
                rec.evidences.append(
                    {
                        "source": "RFC:T100",
                        "summary": f"Mensagem {msg_cls} {msg_num}: {t100[0].get('TEXT', '')}",
                        "details": t100[0],
                    }
                )

        # 2. Application Log (SLG1)
        if log_object:
            self._increment_counter(rec, "rfc_calls", "max_rfc_calls")
            logs = self.rfc.read_application_log(log_object=log_object, limit=10)
            rec.evidences.append(
                {
                    "source": "RFC:BALHDR",
                    "summary": f"{len(logs)} registos SLG1 encontrados para objeto '{log_object}'.",
                    "details": logs[:5],
                }
            )

        # 3. Background Jobs (SM37)
        if jobname:
            self._increment_counter(rec, "rfc_calls", "max_rfc_calls")
            jobs = self.rfc.get_background_job(jobname=jobname, limit=10)
            rec.evidences.append(
                {
                    "source": "RFC:TBTCO",
                    "summary": f"{len(jobs)} jobs SM37 encontrados para '{jobname}'.",
                    "details": jobs[:5],
                }
            )

        # 4. Short Dumps (ST22 / SNAP)
        if include_dumps:
            self._increment_counter(rec, "rfc_calls", "max_rfc_calls")
            dumps = self.rfc.read_short_dump(limit=10)
            rec.evidences.append(
                {
                    "source": "RFC:SNAP",
                    "summary": f"{len(dumps)} dumps ST22 recentes consultados.",
                    "details": dumps[:5],
                }
            )

        rec.completed_steps.append(step_key)
        self.store.save(rec)
        return rec

    # --- Etapa B/C: Análise de código ABAP ---
    def analyze_source(
        self,
        investigation_id: str,
        *,
        abap_object: str,
        object_type: str = "PROG",
        method_name: str | None = None,
    ) -> InvestigationRecord:
        rec = self.store.load(investigation_id)
        step_key = f"analyze_source:{object_type.upper()}:{abap_object.upper()}:{method_name or ''}"
        if step_key in rec.completed_steps:
            return rec

        if rec.state in (InvestigationState.CREATED.value, InvestigationState.COLLECTING_EVIDENCE.value):
            if rec.state == InvestigationState.CREATED.value:
                self.store.transition(rec, InvestigationState.COLLECTING_EVIDENCE, reason="Preparing source read")
            self.store.transition(rec, InvestigationState.ANALYZING_SOURCE, reason=f"Analyzing {abap_object}")

        self._increment_counter(rec, "rfc_calls", "max_rfc_calls")
        src = self.rfc.read_abap_source(abap_object, object_type=object_type, method_name=method_name)
        if src.get("found"):
            analysis = self.analyzer.analyze(
                abap_object.upper(),
                src["lines"],
                target_message_class=rec.interpretation.get("message_class") or None,
                target_message_number=rec.interpretation.get("message_number") or None,
            )
            rec.source_analysis = {
                "object_name": abap_object.upper(),
                "object_type": object_type.upper(),
                "method_name": (method_name or "").upper(),
                "resolved_program": src.get("resolved_program", ""),
                **analysis.to_dict(),
            }
            rec.evidences.append(
                {
                    "source": "RFC:RPY_PROGRAM_READ",
                    "summary": (
                        f"Código de {abap_object.upper()} ({src.get('resolved_program', '')}) analisado: "
                        f"{len(analysis.message_matches)} mensagens, {len(analysis.conditional_guards)} guards, "
                        f"{len(analysis.branch_conditions)} condições IF/CASE."
                    ),
                    "details": {"suggested_breakpoints": analysis.suggested_breakpoints},
                }
            )
        else:
            rec.source_analysis = {"object_name": abap_object.upper(), "found": False}

        rec.completed_steps.append(step_key)
        self.store.save(rec)
        return rec

    # --- Etapa C: Formulação de hipóteses ---
    def build_hypotheses(self, investigation_id: str) -> InvestigationRecord:
        rec = self.store.load(investigation_id)
        if rec.state in (InvestigationState.COLLECTING_EVIDENCE.value, InvestigationState.ANALYZING_SOURCE.value):
            self.store.transition(rec, InvestigationState.BUILDING_HYPOTHESES, reason="Formulating grounded hypotheses")

        hypotheses: list[InvestigationHypothesis] = []
        sa = rec.source_analysis
        msg_matches = [m for m in sa.get("message_matches", []) if m.get("matches_target")]
        if msg_matches:
            first = msg_matches[0]
            hypotheses.append(
                InvestigationHypothesis(
                    hypothesis_id="H1",
                    description=(
                        f"A mensagem alvo é disparada na linha {first['line']} de "
                        f"{sa.get('resolved_program') or sa.get('object_name')} ({first['code']})."
                    ),
                    available_evidence=[f"Correspondência literal na linha {first['line']}"],
                    missing_evidence=["Valores exatos das variáveis em runtime no momento da condição."],
                    probability="high",
                    next_test=f"Colocar breakpoint controlado antes/na linha {first['line']} e inspecionar variáveis.",
                    risk="low",
                )
            )
        if sa.get("conditional_guards"):
            guard_line = sa["conditional_guards"][0]
            hypotheses.append(
                InvestigationHypothesis(
                    hypothesis_id=f"H{len(hypotheses) + 1}",
                    description=f"Condição de guarda/verificação em {sa.get('resolved_program')}:{guard_line['line']} ({guard_line['code']}) interrompe o fluxo.",
                    available_evidence=[f"Instrução CHECK/SY-SUBRC/RAISE localizada na linha {guard_line['line']}"],
                    missing_evidence=["Valor de SY-SUBRC e dados de entrada em runtime."],
                    probability="medium",
                    next_test=f"Breakpoint na linha {guard_line['line']} com leitura de SY-SUBRC.",
                    risk="low",
                )
            )
        if not hypotheses:
            hypotheses.append(
                InvestigationHypothesis(
                    hypothesis_id="H1",
                    description="Origem ainda não localizada estaticamente; possível configuração funcional ou erro em chamada subsequente.",
                    available_evidence=[e["summary"] for e in rec.evidences[:3]],
                    missing_evidence=["Código ABAP do ponto exato de falha e/ou trace em runtime."],
                    probability="low",
                    next_test="Validar configurações do perfil funcional e identificar objeto ABAP exato antes de debugging.",
                    risk="low",
                )
            )

        rec.hypotheses = [h.to_dict() for h in hypotheses]
        self.store.save(rec)
        return rec

    # --- Etapa D: Planeamento do debugging (antes de qualquer operação real) ---
    def plan_debug(
        self,
        investigation_id: str,
        *,
        target_uri: str | None = None,
        interactive_mode: bool = False,
        variables_to_inspect: list[str] | None = None,
        internal_tables: list[str] | None = None,
    ) -> InvestigationRecord:
        rec = self.store.load(investigation_id)
        if rec.state in (InvestigationState.ANALYZING_SOURCE.value, InvestigationState.BUILDING_HYPOTHESES.value, InvestigationState.INCONCLUSIVE.value):
            self.store.transition(rec, InvestigationState.PLANNING_DEBUG, reason="Building controlled debug plan")

        sa = rec.source_analysis
        max_bps = int(rec.limits.get("max_breakpoints", 5))
        suggested_lines = (sa.get("suggested_breakpoints") or [])[:max_bps]
        resolved_uri = target_uri or ""
        if not resolved_uri and sa.get("object_name"):
            otype = sa.get("object_type", "PROG")
            try:
                if otype in ("PROG", "INCL", "CLAS"):
                    resolved_uri = SapDebuggerClient.build_object_uri(sa["object_name"], object_type=otype)
            except ValueError:
                resolved_uri = ""

        plan = DebugPlan(
            target_program=sa.get("object_name", ""),
            target_include=sa.get("resolved_program", ""),
            target_class=sa.get("object_name", "") if sa.get("object_type") == "CLAS" else "",
            target_method=sa.get("method_name", ""),
            target_uri=resolved_uri,
            recommended_breakpoints=[{"uri": resolved_uri, "line": ln, "kind": "external"} for ln in suggested_lines],
            logical_conditions=[b["code"] for b in sa.get("branch_conditions", [])[:5]],
            target_message=f"{rec.interpretation.get('message_class', '')} {rec.interpretation.get('message_number', '')}".strip(),
            variables_to_inspect=list(variables_to_inspect or ["SY-SUBRC", "SY-MSGID", "SY-MSGNO", "SY-MSGTY"]),
            internal_tables_to_inspect=list(internal_tables or []),
            interactive_mode=interactive_mode,
            estimated_risk="high" if rec.system == "PRD" else "low",
            requires_external_approval=True,
        )
        rec.debug_plan = plan.to_dict()
        self.store.transition(rec, InvestigationState.WAITING_APPROVAL, reason="Debug plan ready; awaiting external human approval")
        return rec

    def get_approval_status(self, investigation_id: str) -> dict[str, Any]:
        rec = self.store.load(investigation_id)
        if rec.system == SapEnvironment.PRD.value:
            return {
                "investigation_id": investigation_id,
                "approved": False,
                "reason": "PRD bloqueado permanentemente para debugging ativo.",
            }
        apr = self.approvals.load(investigation_id)
        if apr is None:
            return {
                "investigation_id": investigation_id,
                "approved": False,
                "reason": "Aprovação externa ainda não concedida pelo consultor.",
            }
        expired = apr.is_expired()
        return {
            "investigation_id": investigation_id,
            "approved": (not apr.revoked and not expired),
            "revoked": apr.revoked,
            "expired": expired,
            "approval": apr.to_dict(),
        }

    # --- Etapa E: Execução controlada (exige aprovação externa válida!) ---
    def execute_debug(
        self,
        investigation_id: str,
        *,
        timeout_seconds: float = 15.0,
        step_over_count: int = 1,
    ) -> InvestigationRecord:
        rec = self.store.load(investigation_id)
        # Enforce external approval with plan_hash binding and atomic single-use consumption
        approval = self.approvals.validate(
            investigation_id=investigation_id,
            system=rec.system,
            client=rec.client,
            user=rec.user,
            operation="execute_debug",
            plan_hash=compute_plan_hash(rec.debug_plan),
            consume=True,
        )
        if self.debugger is None:
            raise RuntimeError("ADT debugger client is unavailable for this investigation.")
        plan = rec.debug_plan
        bps = plan.get("recommended_breakpoints") or []
        if not bps or not bps[0].get("uri"):
            raise ValueError("Debug plan has no valid target URI/breakpoint.")
        if len(bps) > approval.max_breakpoints:
            raise SapSecurityError(f"Plan exceeds approved breakpoint limit ({len(bps)} > {approval.max_breakpoints}).")
        if step_over_count > approval.max_steps:
            raise SapSecurityError(f"Requested steps ({step_over_count}) exceed approved limit ({approval.max_steps}).")

        if rec.state == InvestigationState.WAITING_APPROVAL.value:
            self.store.transition(rec, InvestigationState.WAITING_BREAKPOINT, reason=f"Approved by {approval.approved_by} ({approval.approval_id})")

        created_bp_ids: list[str] = []
        cleanup_errors: list[str] = []
        try:
            for bp_spec in bps:
                self._increment_counter(rec, "breakpoints", "max_breakpoints")
                self._increment_counter(rec, "adt_calls", "max_adt_calls")
                res_bp = self.debugger.set_breakpoint(bp_spec["uri"], int(bp_spec["line"]), kind="external", approved=True)
                if res_bp.get("status") != "ok":
                    raise RuntimeError(f"Breakpoint creation failed: {res_bp}")
                created_bp_ids.append(res_bp["breakpoint"]["breakpoint_id"])

            self._increment_counter(rec, "adt_calls", "max_adt_calls")
            listen_res = self.debugger.start_listener(target_user=rec.user, timeout_seconds=timeout_seconds, approved=True)
            rec.runtime_trace.append({"action": "start_listener", "result": listen_res.get("status")})
            if listen_res.get("status") != "ok" or not listen_res.get("sessions"):
                rec.diagnosis = {
                    "root_cause_proven": False,
                    "root_cause": "Nenhuma sessão capturada dentro do timeout; causa raiz não comprovada.",
                    "confidence": "low",
                }
                self.store.transition(rec, InvestigationState.CLEANING_UP, reason="Breakpoint not hit")
                return rec

            debuggee_id = listen_res["sessions"][0]["debuggee_id"]
            self._increment_counter(rec, "adt_calls", "max_adt_calls")
            att = self.debugger.attach_debug_session(debuggee_id, target_user=rec.user, approved=True)
            if att.get("status") != "ok":
                raise RuntimeError(f"Attach failed: {att}")
            self.store.transition(rec, InvestigationState.SESSION_ATTACHED, reason="Debuggee attached")

            # Inspect stack & variables
            self.store.transition(rec, InvestigationState.INSPECTING, reason="Inspecting call stack and variables")
            st = self.debugger.get_call_stack(approved=True)
            if st.get("status") == "ok":
                rec.runtime_call_stack = st.get("stack", [])[: int(rec.limits.get("max_stack_depth", 30))]

            v_res = self.debugger.get_variables(
                plan.get("variables_to_inspect", []),
                include_system_vars=True,
                approved=True,
            )
            if v_res.get("status") == "ok":
                rec.runtime_variables = v_res.get("variables", [])

            # Execute bounded step overs
            if step_over_count > 0:
                self.store.transition(rec, InvestigationState.STEPPING, reason=f"Executing {step_over_count} stepOver")
                for _ in range(step_over_count):
                    self._increment_counter(rec, "steps", "max_steps")
                    step_res = self.debugger.step_over(approved=True)
                    rec.runtime_trace.append({"action": "stepOver", "result": step_res.get("status")})
                    if step_res.get("status") != "ok":
                        break

            self.store.transition(rec, InvestigationState.ANALYZING_RUNTIME, reason="Analyzing captured runtime data")
            rec.diagnosis = {
                "root_cause_proven": bool(rec.runtime_variables or rec.runtime_call_stack),
                "root_cause": (
                    f"Execução capturada em {plan.get('target_include') or plan.get('target_program')} "
                    f"com {len(rec.runtime_variables)} variáveis inspecionadas e {len(rec.runtime_call_stack)} frames no call stack."
                ),
                "confidence": "high" if rec.runtime_variables else "medium",
            }
            self.store.transition(rec, InvestigationState.CLEANING_UP, reason="Runtime capture completed; starting cleanup")
            return rec
        except Exception as exc:
            rec.error = str(exc)
            if rec.state not in (InvestigationState.FAILED.value, InvestigationState.CLEANUP_REQUIRED.value):
                try:
                    self.store.transition(rec, InvestigationState.FAILED, reason=str(exc))
                except ValueError:
                    rec.state = InvestigationState.FAILED.value
                    self.store.save(rec)
            raise
        finally:
            try:
                det = self.debugger.detach(cleanup_breakpoints=True, stop_listener=True, approved=True)
                if det.get("status") != "ok":
                    cleanup_errors.append(f"detach={det}")
            except Exception as ce:
                cleanup_errors.append(str(ce))

            if cleanup_errors:
                rec.cleanup_status = {"clean": False, "errors": cleanup_errors}
                try:
                    self.store.transition(rec, InvestigationState.CLEANUP_REQUIRED, reason="Cleanup failed; manual check required")
                except ValueError:
                    rec.state = InvestigationState.CLEANUP_REQUIRED.value
                    self.store.save(rec)
            else:
                rec.cleanup_status = {"clean": True, "removed_breakpoints": created_bp_ids, "listener_stopped": True}
                if rec.state == InvestigationState.CLEANING_UP.value:
                    final_state = (
                        InvestigationState.COMPLETED
                        if rec.diagnosis.get("root_cause_proven")
                        else InvestigationState.INCONCLUSIVE
                    )
                    self.store.transition(rec, final_state, reason="Cleanup verified")
                else:
                    self.store.save(rec)

    def inspect_runtime(self, investigation_id: str) -> dict[str, Any]:
        rec = self.store.load(investigation_id)
        return {
            "investigation_id": rec.investigation_id,
            "state": rec.state,
            "call_stack": rec.runtime_call_stack,
            "variables": rec.runtime_variables,
            "runtime_trace": rec.runtime_trace,
        }

    def cancel(self, investigation_id: str, *, reason: str = "Cancelled by user") -> InvestigationRecord:
        rec = self.store.load(investigation_id)
        if rec.state in (InvestigationState.COMPLETED.value, InvestigationState.CANCELLED.value):
            return rec
        try:
            self.store.transition(rec, InvestigationState.CANCELLED, reason=reason)
        except ValueError:
            rec.state = InvestigationState.CANCELLED.value
            self.store.save(rec)
        return rec

    def cleanup(self, investigation_id: str) -> InvestigationRecord:
        rec = self.store.load(investigation_id)
        if self.debugger is not None and self.environment != SapEnvironment.PRD:
            try:
                det = self.debugger.detach(cleanup_breakpoints=True, stop_listener=True, approved=True)
                rec.cleanup_status = {"clean": det.get("status") == "ok", "details": det}
            except Exception as exc:
                rec.cleanup_status = {"clean": False, "error": str(exc)}
                self.store.save(rec)
                return rec
        if rec.state == InvestigationState.CLEANUP_REQUIRED.value and rec.cleanup_status.get("clean"):
            self.store.transition(rec, InvestigationState.COMPLETED, reason="Manual/explicit cleanup succeeded")
        else:
            self.store.save(rec)
        return rec

    # --- Etapa F: Relatório Markdown + JSON (Seção 12) ---
    def generate_report(self, investigation_id: str, *, output_dir: Path | str | None = None) -> dict[str, Any]:
        rec = self.store.load(investigation_id)
        out = Path(output_dir or (Path(__file__).resolve().parent.parent / "output" / "sap_debug_reports"))
        out.mkdir(parents=True, exist_ok=True)
        sanitized = mask_sensitive_data(rec.to_dict())

        diag = sanitized.get("diagnosis") or {}
        plan = sanitized.get("debug_plan") or {}
        sa = sanitized.get("source_analysis") or {}
        profile = sanitized.get("finance_profile") or {}
        proven = bool(diag.get("root_cause_proven", False))

        md_lines = [
            f"# Relatório de Investigação Autónoma SAP — `{rec.investigation_id}`",
            "",
            f"- **Identificador da investigação:** `{rec.investigation_id}`",
            f"- **Estado atual:** `{rec.state}`",
            f"- **Sistema / Mandante:** `{rec.system}` / `{rec.client}`",
            f"- **Descrição do problema:** {sanitized['problem_description']}",
            f"- **Módulo / Processo:** {sanitized['interpretation'].get('module', 'N/A')} — {sanitized['interpretation'].get('functional_process', 'N/A')}",
            f"- **Causa raiz comprovada:** {'Sim' if proven else 'Não'}",
            f"- **Grau de confiança:** `{diag.get('confidence', 'low')}`",
            "",
            "## Causa Raiz",
            diag.get("root_cause") or "Causa raiz ainda não comprovada com evidências suficientes.",
            "",
            "## Hipóteses",
            *([f"- **{h['hypothesis_id']}** ({h['probability']}): {h['description']} | Próximo teste: {h['next_test']}" for h in sanitized.get("hypotheses", [])] or ["- Sem hipóteses registadas."]),
            "",
            "## Evidências Recolhidas",
            *([f"- [{e.get('source', '')}] {e.get('summary', '')}" for e in sanitized.get("evidences", [])] or ["- Nenhuma evidência recolhida."]),
            "",
            "## Código ABAP Relevante e Condições Lógicas",
            f"- Objeto: `{sa.get('object_name', 'N/A')}` / Include: `{sa.get('resolved_program', 'N/A')}`",
            *([f"- Condição: `{c}`" for c in plan.get("logical_conditions", [])] or ["- Nenhuma condição lógica capturada."]),
            "",
            "## Sequência de Debugging e Variáveis Relevantes",
            *([f"- Step/Ação: `{t}`" for t in sanitized.get("runtime_trace", [])] or ["- Nenhuma sessão de debugging executada."]),
            *([f"- Variável `{v.get('name', '')}` = `{v.get('value', '')}`" for v in sanitized.get("runtime_variables", [])] or ["- Sem variáveis de runtime."]),
            "",
            "## Configuração Funcional Relacionada",
            *([f"- {c}" for c in profile.get("config_checkpoints", [])] or ["- Sem checkpoints funcionais adicionais."]),
            "",
            "## Solução Proposta, Limitações, Riscos e Próximos Passos",
            f"- **Solução proposta:** {diag.get('recommended_solution', 'Validar evidências antes de aplicar alteração.')}",
            "- **Limitações:** Execução estritamente não destrutiva; PRD bloqueado para debugging ativo.",
            f"- **Riscos:** {plan.get('estimated_risk', 'low')}",
            "- **Próximos passos:** Rever evidências e, se necessário, aprovar plano de debugging controlado em DEV/QAD.",
            "",
            "## Estado Final da Limpeza",
            f"- `{json.dumps(sanitized.get('cleanup_status', {}), ensure_ascii=False)}`",
        ]

        md_path = out / f"{rec.investigation_id}.md"
        json_path = out / f"{rec.investigation_id}.json"
        md_path.write_text("\n".join(md_lines) + "\n", encoding="utf-8")
        json_path.write_text(json.dumps(sanitized, indent=2, ensure_ascii=False), encoding="utf-8")
        return {"status": "ok", "files": {"markdown": str(md_path), "json": str(json_path)}, "investigation": sanitized}
