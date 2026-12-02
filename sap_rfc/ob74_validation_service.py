"""
ob74_validation_service.py - Serviço RFC READ-ONLY de validação de regras de compensação automática (OB74 / TF123).
Compara as regras de um ficheiro Excel contra a tabela TF123 no SAP via RFC_READ_TABLE.
"""
from __future__ import annotations

import re
import unicodedata
from pathlib import Path
from typing import Any

from sap_rfc._rfc_common import (
    build_connection_params_for,
    classify_rfc_error,
    find_project_root,
    load_project_env,
    make_read_only_guard,
    read_table,
)

TF123_FIELDS = [
    "KTOPL",
    "KOART",
    "KONT1",
    "KONT2",
    "BEDG1",
    "BEDG2",
    "BEDG3",
    "BEDG4",
    "BEDG5",
]

_HEADER_ALIASES = {
    "plano de contas": "KTOPL",
    "ktopl": "KTOPL",
    "tipo de conta": "KOART",
    "koart": "KOART",
    "de conta": "KONT1",
    "conta de": "KONT1",
    "kont1": "KONT1",
    "ate conta": "KONT2",
    "conta ate": "KONT2",
    "kont2": "KONT2",
    "criterio 1": "BEDG1",
    "bedg1": "BEDG1",
    "criterio 2": "BEDG2",
    "bedg2": "BEDG2",
    "criterio 3": "BEDG3",
    "bedg3": "BEDG3",
    "criterio 4": "BEDG4",
    "bedg4": "BEDG4",
    "criterio 5": "BEDG5",
    "bedg5": "BEDG5",
}


def _normalize_header(text: str) -> str:
    decomposed = unicodedata.normalize("NFKD", str(text or ""))
    plain = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
    plain = re.sub(r"[_\-]+", " ", plain)
    plain = re.sub(r"\s+", " ", plain).strip().lower()
    return plain


def normalize_ob74_account(value: Any) -> str:
    """Normaliza conta SAP para 10 dígitos com zeros à esquerda quando puramente numérica."""
    raw = str(value or "").strip().upper()
    if not raw:
        return ""
    if raw.isdigit() and len(raw) < 10:
        return raw.zfill(10)
    return raw


def parse_ob74_excel(excel_path: str) -> list[dict[str, Any]]:
    """Lê as regras OB74 a partir da primeira folha de um ficheiro .xlsx."""
    import openpyxl

    path = Path(excel_path)
    if not path.exists():
        raise FileNotFoundError(f"Ficheiro Excel não encontrado: {excel_path}")

    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        col_map: dict[str, int] = {}
        parsed_rows: list[dict[str, Any]] = []

        for line_no, raw_row in enumerate(ws.iter_rows(values_only=True), start=1):
            cells = ["" if c is None else str(c).strip() for c in raw_row]
            if not any(cells):
                continue

            if not col_map:
                for idx, cell in enumerate(cells):
                    mapped = _HEADER_ALIASES.get(_normalize_header(cell))
                    if mapped and mapped not in col_map:
                        col_map[mapped] = idx
                required = {"KTOPL", "KOART", "KONT1"}
                if not required.issubset(col_map.keys()):
                    missing = sorted(required - set(col_map.keys()))
                    raise ValueError(
                        f"Cabeçalho OB74 inválido no Excel. Colunas obrigatórias em falta: {', '.join(missing)}"
                    )
                continue

            def _cell(field: str) -> str:
                idx = col_map.get(field)
                if idx is None or idx >= len(cells):
                    return ""
                return cells[idx].strip()

            ktopl = _cell("KTOPL").upper()
            koart = _cell("KOART").upper()
            kont1_raw = _cell("KONT1")
            kont2_raw = _cell("KONT2") or kont1_raw
            if not ktopl and not koart and not kont1_raw:
                continue

            parsed_rows.append({
                "line": line_no,
                "ktopl": ktopl,
                "koart": koart,
                "kont1_raw": kont1_raw,
                "kont2_raw": kont2_raw,
                "kont1": normalize_ob74_account(kont1_raw),
                "kont2": normalize_ob74_account(kont2_raw),
                "criteria": [
                    _cell("BEDG1").upper(),
                    _cell("BEDG2").upper(),
                    _cell("BEDG3").upper(),
                    _cell("BEDG4").upper(),
                    _cell("BEDG5").upper(),
                ],
            })

        return parsed_rows
    finally:
        wb.close()


def compare_ob74_rows(
    excel_rows: list[dict[str, Any]],
    sap_rows: list[dict[str, str]],
) -> dict[str, Any]:
    """Compara regras do Excel contra registos da TF123 e classifica cada linha como CRIAR, MODIFICAR ou SEM_ALTERACAO."""
    sap_index: dict[tuple[str, str, str], dict[str, str]] = {}
    for s in sap_rows:
        key = (
            str(s.get("KTOPL") or "").strip().upper(),
            str(s.get("KOART") or "").strip().upper(),
            normalize_ob74_account(s.get("KONT1") or ""),
        )
        sap_index[key] = {
            "KTOPL": key[0],
            "KOART": key[1],
            "KONT1": key[2],
            "KONT2": normalize_ob74_account(s.get("KONT2") or ""),
            "BEDG1": str(s.get("BEDG1") or "").strip().upper(),
            "BEDG2": str(s.get("BEDG2") or "").strip().upper(),
            "BEDG3": str(s.get("BEDG3") or "").strip().upper(),
            "BEDG4": str(s.get("BEDG4") or "").strip().upper(),
            "BEDG5": str(s.get("BEDG5") or "").strip().upper(),
        }

    results: list[dict[str, Any]] = []
    counts = {"criar": 0, "modificar": 0, "sem_alteracao": 0}

    for row in excel_rows:
        key = (row["ktopl"], row["koart"], row["kont1"])
        sap_rec = sap_index.get(key)
        excel_criteria = list(row["criteria"])

        if not sap_rec:
            counts["criar"] += 1
            results.append({
                "line": row["line"],
                "ktopl": row["ktopl"],
                "koart": row["koart"],
                "kont1_raw": row["kont1_raw"],
                "kont2_raw": row["kont2_raw"],
                "kont1": row["kont1"],
                "kont2": row["kont2"],
                "excel_criteria": excel_criteria,
                "sap_exists": False,
                "sap_kont2": "",
                "sap_criteria": ["", "", "", "", ""],
                "status": "NAO_EXISTE",
                "action": "CRIAR",
                "differences": [],
            })
            continue

        sap_criteria = [
            sap_rec["BEDG1"],
            sap_rec["BEDG2"],
            sap_rec["BEDG3"],
            sap_rec["BEDG4"],
            sap_rec["BEDG5"],
        ]
        differences: list[dict[str, str]] = []
        if sap_rec["KONT2"] != row["kont2"]:
            differences.append({
                "field": "KONT2",
                "sap_value": sap_rec["KONT2"],
                "excel_value": row["kont2"],
            })
        for idx in range(5):
            if sap_criteria[idx] != excel_criteria[idx]:
                differences.append({
                    "field": f"BEDG{idx + 1}",
                    "sap_value": sap_criteria[idx],
                    "excel_value": excel_criteria[idx],
                })

        if differences:
            counts["modificar"] += 1
            status = "EXISTE_DIVERGENTE"
            action = "MODIFICAR"
        else:
            counts["sem_alteracao"] += 1
            status = "EXISTE_IGUAL"
            action = "SEM_ALTERACAO"

        results.append({
            "line": row["line"],
            "ktopl": row["ktopl"],
            "koart": row["koart"],
            "kont1_raw": row["kont1_raw"],
            "kont2_raw": row["kont2_raw"],
            "kont1": row["kont1"],
            "kont2": row["kont2"],
            "excel_criteria": excel_criteria,
            "sap_exists": True,
            "sap_kont2": sap_rec["KONT2"],
            "sap_criteria": sap_criteria,
            "status": status,
            "action": action,
            "differences": differences,
        })

    return {
        "total_rows": len(results),
        "summary": counts,
        "rows": results,
    }


def validate_ob74_excel_via_rfc(excel_path: str, environment: str = "DEV") -> dict[str, Any]:
    """Valida todas as linhas OB74 do ficheiro Excel contra a tabela TF123 via RFC (READ-ONLY)."""
    env_code = (environment or "DEV").strip().upper()
    if env_code not in {"DEV", "QAD", "PRD"}:
        return {"ok": False, "environment": env_code, "message": f"Ambiente inválido: {env_code}"}

    try:
        excel_rows = parse_ob74_excel(excel_path)
    except Exception as exc:
        return {"ok": False, "environment": env_code, "table": "TF123", "message": str(exc)}

    if not excel_rows:
        return {
            "ok": False,
            "environment": env_code,
            "table": "TF123",
            "message": "O ficheiro Excel não contém regras OB74 válidas.",
        }

    ktopls = sorted({r["ktopl"] for r in excel_rows if r["ktopl"]})
    load_project_env(find_project_root())
    guard = make_read_only_guard({"TF123"})

    try:
        import pyrfc

        conn_params = build_connection_params_for(env_code)
        conn = pyrfc.Connection(**conn_params)
    except Exception as exc:
        return {
            "ok": False,
            "environment": env_code,
            "table": "TF123",
            "message": f"Erro de ligação RFC ({env_code}): {classify_rfc_error(exc)}",
        }

    sap_rows: list[dict[str, str]] = []
    try:
        for ktopl in ktopls:
            safe_ktopl = re.sub(r"[^A-Z0-9]", "", ktopl)
            if not safe_ktopl:
                continue
            raw_rows = read_table(
                conn,
                guard,
                table_name="TF123",
                fields=TF123_FIELDS,
                options=[{"TEXT": f"KTOPL = '{safe_ktopl}'"}],
                rowcount=5000,
            )
            for raw in raw_rows:
                sap_rows.append(dict(zip(TF123_FIELDS, raw)))
    except Exception as exc:
        return {
            "ok": False,
            "environment": env_code,
            "table": "TF123",
            "message": f"Erro ao ler TF123 em {env_code}: {classify_rfc_error(exc)}",
        }
    finally:
        try:
            conn.close()
        except Exception:
            pass

    compared = compare_ob74_rows(excel_rows, sap_rows)
    return {
        "ok": True,
        "environment": env_code,
        "table": "TF123",
        "file_name": Path(excel_path).name,
        **compared,
    }
