from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Sequence

from .adt_client import SapAdtClient
from .audit import SapAuditLogger
from .diagnostic_engine import SapDiagnosticEngine
from .mcp_server import SapDebugMcpServer
from .models import SapEnvironment
from .rfc_adapter import SapRfcDiagnosticsClient
from .security import SapSecurityGuard, mask_sensitive_data


def _build_runtime(
    system: str,
    *,
    dry_run: bool = False,
    adt_scheme: str | None = None,
    adt_port: int | None = None,
    adt_host: str | None = None,
) -> tuple[SapEnvironment, SapSecurityGuard, SapAuditLogger, SapRfcDiagnosticsClient, SapAdtClient]:
    env = SapEnvironment.parse(system)
    guard = SapSecurityGuard(environment=env, dry_run=dry_run)
    audit = SapAuditLogger()
    rfc = SapRfcDiagnosticsClient(env)
    adt = SapAdtClient.from_env(
        env,
        guard,
        host_override=adt_host,
        port_override=adt_port,
        scheme_override=adt_scheme,
    )
    return env, guard, audit, rfc, adt


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="python -m sap_debug",
        description="SAP ABAP Debugger, Diagnostics & MCP Server CLI",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    for cmd_name, help_text in (
        ("doctor", "Run read-only SAP RFC, ADT, and authorization diagnostics."),
        ("capabilities", "Inspect announced ADT debugger capabilities and policy status."),
    ):
        p = sub.add_parser(cmd_name, help=help_text)
        p.add_argument("--system", default="DEV", choices=["DEV", "QAD", "PRD", "CUA"])
        p.add_argument("--adt-scheme", choices=["http", "https"], default=None)
        p.add_argument("--adt-port", type=int, default=None)
        p.add_argument("--adt-host", default=None)

    p_analyze = sub.add_parser("analyze", help="Analyze a SAP error and generate structured diagnostic output.")
    p_analyze.add_argument("--system", default="DEV", choices=["DEV", "QAD", "PRD", "CUA"])
    p_analyze.add_argument("--problem", default="Investigação técnica de erro SAP")
    p_analyze.add_argument("--message-class", default=None)
    p_analyze.add_argument("--message-number", default=None)
    p_analyze.add_argument("--abap-object", default=None)
    p_analyze.add_argument("--object-type", default="PROG", choices=["PROG", "FUNC", "CLAS", "INCL"])
    p_analyze.add_argument("--method-name", default=None)
    p_analyze.add_argument("--log-object", default=None)
    p_analyze.add_argument("--jobname", default=None)
    p_analyze.add_argument("--process", default="")
    p_analyze.add_argument("--dry-run", action="store_true", help="Prevent breakpoints and state-changing operations.")
    p_analyze.add_argument("--output-dir", default=None, help="Optional directory to save .md and .json reports.")

    p_mcp = sub.add_parser("mcp", help="Start the Model Context Protocol (MCP) stdio server.")
    p_mcp.add_argument("--system", default="DEV", choices=["DEV", "QAD", "PRD", "CUA"])
    p_mcp.add_argument("--dry-run", action="store_true")
    p_mcp.add_argument("--gui-only", action="store_true", help="Run local RFC + SAP GUI Scripting MCP mode without ADT HTTP/HTTPS.")
    p_mcp.add_argument("--adt-scheme", choices=["http", "https"], default=None)
    p_mcp.add_argument("--adt-port", type=int, default=None)
    p_mcp.add_argument("--adt-host", default=None)

    p_apr = sub.add_parser("approve", help="Grant external human approval for a planned investigation (DEV/QAD only; blocked in PRD).")
    p_apr.add_argument("--investigation", required=True)
    p_apr.add_argument("--system", required=True, choices=["DEV", "QAD", "PRD"])
    p_apr.add_argument("--client", default="100")
    p_apr.add_argument("--approved-by", required=True)
    p_apr.add_argument("--target-user", required=True)
    p_apr.add_argument("--ttl-minutes", type=int, default=30)
    p_apr.add_argument("--max-steps", type=int, default=10)
    p_apr.add_argument("--max-breakpoints", type=int, default=3)
    p_apr.add_argument("--interactive", action="store_true")

    p_ready = sub.add_parser("readiness", help="Run non-mutating operational readiness diagnostics.")
    p_ready.add_argument("--system", default="QAD", choices=["DEV", "QAD", "PRD", "CUA"])
    p_ready.add_argument("--mode", default=None, choices=["personal", "enterprise"])
    p_ready.add_argument("--data-dir", default=None)

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command in ("doctor", "capabilities"):
        env, guard, audit, rfc, adt = _build_runtime(
            args.system,
            dry_run=True,
            adt_scheme=args.adt_scheme,
            adt_port=args.adt_port,
            adt_host=args.adt_host,
        )
        with rfc:
            sys_info = rfc.get_system_info()
            auths = rfc.check_user_authorizations()
            caps = adt.discover_capabilities()
            caps.authorizations = auths
        payload: dict[str, Any] = {
            "command": args.command,
            "system": env.value,
            "system_info": sys_info.to_dict(),
            "adt_config": adt.config.safe_summary(),
            "capabilities": caps.to_dict(),
            "active_debug_allowed_by_policy": env == SapEnvironment.DEV,
        }
        print(json.dumps(mask_sensitive_data(payload), indent=2, ensure_ascii=False))
        return 0

    if args.command == "analyze":
        env, guard, audit, rfc, adt = _build_runtime(args.system, dry_run=bool(args.dry_run))
        with rfc:
            engine = SapDiagnosticEngine(rfc, adt)
            report = engine.analyze_error(
                problem_description=args.problem,
                message_class=args.message_class,
                message_number=args.message_number,
                abap_object=args.abap_object,
                object_type=args.object_type,
                method_name=args.method_name,
                log_object=args.log_object,
                jobname=args.jobname,
                sap_process=args.process,
                dry_run=bool(args.dry_run),
            )
            saved = None
            if args.output_dir:
                saved = engine.save_report(report, Path(args.output_dir))
        output = {"status": "ok", "dry_run": bool(args.dry_run), "report": report.to_dict()}
        if saved:
            output["saved_files"] = saved
        print(json.dumps(mask_sensitive_data(output), indent=2, ensure_ascii=False))
        return 0

    if args.command == "mcp":
        if getattr(args, "gui_only", False):
            env = SapEnvironment.parse(args.system)
            guard = SapSecurityGuard(environment=env, dry_run=bool(args.dry_run))
            audit = SapAuditLogger()
            rfc = SapRfcDiagnosticsClient(env)
            adt = None
        else:
            env, guard, audit, rfc, adt = _build_runtime(
                args.system,
                dry_run=bool(args.dry_run),
                adt_scheme=args.adt_scheme,
                adt_port=args.adt_port,
                adt_host=args.adt_host,
            )
        server = SapDebugMcpServer(
            environment=env,
            security_guard=guard,
            audit_logger=audit,
            rfc_client=rfc,
            adt_client=adt,
        )
        server.serve_stdio()
        return 0

    if args.command == "approve":
        from .state_machine import ApprovalStore

        store = ApprovalStore()
        apr = store.grant_external_approval(
            investigation_id=args.investigation,
            system=args.system,
            client=args.client,
            approved_by=args.approved_by,
            target_user=args.target_user,
            allowed_operations=["execute_debug", "set_breakpoint", "attach", "step_over", "detach"],
            ttl_minutes=args.ttl_minutes,
            max_steps=args.max_steps,
            max_breakpoints=args.max_breakpoints,
            interactive_mode=bool(args.interactive),
        )
        print(json.dumps(mask_sensitive_data(apr.to_dict()), indent=2, ensure_ascii=False))
        return 0

    if args.command == "readiness":
        from .readiness import run_readiness_check

        report = run_readiness_check(
            system=args.system,
            mode=args.mode,
            data_dir=Path(args.data_dir) if args.data_dir else None,
        )
        print(json.dumps(mask_sensitive_data(report), indent=2, ensure_ascii=False))
        return 0 if report["overall_status"] == "READY" else 2

    return 1


if __name__ == "__main__":
    sys.exit(main())
