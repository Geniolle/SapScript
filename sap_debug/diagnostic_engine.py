from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from .adt_client import SapAdtClient
from .models import DiagnosticFinding, DiagnosticReport
from .rfc_adapter import SapRfcDiagnosticsClient
from .security import mask_sensitive_data
from .source_analyzer import SapSourceAnalyzer


class SapDiagnosticEngine:
    """Orchestrates structured read-only and debug-assisted SAP root-cause investigations."""

    def __init__(
        self,
        rfc_client: SapRfcDiagnosticsClient,
        adt_client: SapAdtClient | None = None,
        source_analyzer: SapSourceAnalyzer | None = None,
    ) -> None:
        self.rfc = rfc_client
        self.adt = adt_client
        self.analyzer = source_analyzer or SapSourceAnalyzer()

    def analyze_error(
        self,
        *,
        problem_description: str,
        message_class: str | None = None,
        message_number: str | None = None,
        abap_object: str | None = None,
        object_type: str = "PROG",
        method_name: str | None = None,
        log_object: str | None = None,
        jobname: str | None = None,
        sap_process: str = "",
        dry_run: bool = True,
    ) -> DiagnosticReport:
        sys_info = self.rfc.get_system_info()
        report = DiagnosticReport(
            problem_description=problem_description,
            system=sys_info.sysid or sys_info.environment,
            client=sys_info.client or "100",
            sap_process=sap_process,
        )

        # 1. Message lookup in T100
        if message_class and message_number:
            t100_rows = self.rfc.get_error_message(message_class, message_number)
            if t100_rows:
                msg_text = t100_rows[0].get("TEXT", "")
                report.error_message = f"{message_class.upper()} {str(message_number).zfill(3)}: {msg_text}"
                report.evidences.append(
                    DiagnosticFinding(
                        category="fact",
                        summary=f"Mensagem T100 confirmada: {report.error_message}",
                        evidence=f"SPRSL={t100_rows[0].get('SPRSL', '')}",
                        source="RFC:T100",
                    )
                )
            else:
                report.error_message = f"{message_class.upper()} {str(message_number).zfill(3)} (não encontrada na T100)"
                report.hypotheses.append(
                    DiagnosticFinding(
                        category="hypothesis",
                        summary="Mensagem não encontrada na T100 para os idiomas PT/EN.",
                    )
                )

        # 2. ABAP source inspection & static analysis
        if abap_object:
            src = self.rfc.read_abap_source(abap_object, object_type=object_type, method_name=method_name)
            if src.get("found"):
                if object_type.upper() == "CLAS":
                    report.abap_class = abap_object.upper()
                    report.abap_method = (method_name or "").upper()
                else:
                    report.abap_program = abap_object.upper()
                report.abap_include = src.get("resolved_program", "")

                analysis = self.analyzer.analyze(
                    abap_object.upper(),
                    src["lines"],
                    target_message_class=message_class,
                    target_message_number=message_number,
                )
                exact_matches = [m for m in analysis.message_matches if m.get("matches_target")]
                if exact_matches:
                    first = exact_matches[0]
                    report.code_line = first["line"]
                    report.logical_condition = first["code"]
                    report.evidences.append(
                        DiagnosticFinding(
                            category="fact",
                            summary=f"Ponto de emissão da mensagem localizado em {report.abap_include}:{first['line']}",
                            evidence=first["code"],
                            source="RFC:RPY_PROGRAM_READ",
                        )
                    )
                    report.root_cause = (
                        f"A mensagem {report.error_message or 'alvo'} é disparada na linha {first['line']} "
                        f"de {report.abap_include} ({first['code']})."
                    )
                    report.root_cause_proven = True
                    report.confidence = "medium"
                elif analysis.suggested_breakpoints:
                    report.code_line = analysis.suggested_breakpoints[0]
                    report.hypotheses.append(
                        DiagnosticFinding(
                            category="hypothesis",
                            summary=f"Mensagem não encontrada literalmente em {report.abap_include}; "
                            f"linhas candidatas para breakpoint: {analysis.suggested_breakpoints[:5]}.",
                        )
                    )
                if analysis.suggested_breakpoints:
                    report.next_steps.append(
                        f"Breakpoints propostos em {report.abap_include}: linhas {analysis.suggested_breakpoints[:5]} "
                        "(requer aprovação antes de reproduzir em DEV/QAD)."
                    )
            else:
                report.hypotheses.append(
                    DiagnosticFinding(
                        category="hypothesis",
                        summary=f"Objeto ABAP {abap_object} ({object_type}) não encontrado ou sem código legível via RFC.",
                    )
                )

        # 3. Application log (SLG1 / BALHDR)
        if log_object:
            logs = self.rfc.read_application_log(log_object=log_object, limit=10)
            if logs:
                err_logs = [l for l in logs if int(l.get("MSG_CNT_E", "0") or "0") > 0]
                report.evidences.append(
                    DiagnosticFinding(
                        category="fact",
                        summary=f"Encontrados {len(logs)} logs SLG1 para objeto {log_object} ({len(err_logs)} com erros).",
                        evidence=f"Último log: {logs[0].get('LOGNUMBER', '')} ({logs[0].get('ALDATE', '')})",
                        source="RFC:BALHDR",
                    )
                )

        # 4. Background job (SM37 / TBTCO)
        if jobname:
            jobs = self.rfc.get_background_job(jobname=jobname, limit=10)
            if jobs:
                aborted = [j for j in jobs if j.get("STATUS") == "A"]
                report.evidences.append(
                    DiagnosticFinding(
                        category="fact",
                        summary=f"Encontrados {len(jobs)} jobs SM37 para '{jobname}' ({len(aborted)} cancelados).",
                        evidence=f"Mais recente: {jobs[0].get('JOBNAME', '')}/{jobs[0].get('JOBCOUNT', '')} status={jobs[0].get('STATUS', '')}",
                        source="RFC:TBTCO",
                    )
                )

        if not report.root_cause_proven:
            report.root_cause = (
                "Causa raiz ainda não comprovada apenas por análise estática/leitura. "
                "Recomenda-se reproduzir em DEV com breakpoints autorizados para inspecionar variáveis em runtime."
            )
            report.confidence = "low"

        if dry_run:
            report.next_steps.append("Execução realizada em modo --dry-run (nenhum breakpoint criado e nenhuma sessão anexada).")

        return report

    @staticmethod
    def save_report(report: DiagnosticReport, output_dir: Path | str, stem: str = "diagnostic_report") -> dict[str, str]:
        out = Path(output_dir)
        out.mkdir(parents=True, exist_ok=True)
        md_path = out / f"{stem}.md"
        json_path = out / f"{stem}.json"
        md_path.write_text(report.to_markdown(), encoding="utf-8")
        json_path.write_text(
            json.dumps(mask_sensitive_data(report.to_dict()), indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
        return {"markdown": str(md_path), "json": str(json_path)}
