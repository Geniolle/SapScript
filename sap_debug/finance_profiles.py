from __future__ import annotations

import re
from dataclasses import asdict, dataclass, field
from typing import Any


@dataclass(frozen=True)
class FinanceInvestigationProfile:
    module: str
    title: str
    keywords: tuple[str, ...]
    transactions: tuple[str, ...]
    candidate_tables: tuple[str, ...]
    candidate_log_objects: tuple[str, ...]
    config_checkpoints: tuple[str, ...]
    caution_note: str = (
        "Perfil orientativo: confirmar aplicabilidade real no sistema alvo antes de assumir "
        "que uma tabela, programa ou configuração é usada no processo."
    )

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


FINANCE_PROFILES: dict[str, FinanceInvestigationProfile] = {
    "FI": FinanceInvestigationProfile(
        module="FI",
        title="Financial Accounting (Contabilização, F110, Compensação, Impostos, OBYC/OB52)",
        keywords=("FI", "F110", "FB01", "FB05", "FB60", "FB70", "OBYC", "OB52", "OBB8", "CONTABILIZ", "PAGAMENTO", "COMPENSA", "IMPOSTO", "IVA", "PERÍODO", "PERIODO", "SUBSTITUI", "VALIDA"),
        transactions=("F110", "FB01", "FB03", "FB05", "FB60", "FB70", "OB52", "OBYC", "OB28", "OBBH", "FBZP"),
        candidate_tables=("BKPF", "BSEG", "ACDOCA", "REGUH", "REGUP", "T001", "T001B", "T030", "T007A", "T042Z"),
        candidate_log_objects=("F110", "ZFI", "FI"),
        config_checkpoints=("OB52 (períodos contabilísticos)", "OBYC/T030 (determinação de contas)", "OB28/OBBH (validações/substituições)", "FBZP (meios de pagamento)"),
    ),
    "FI-AA": FinanceInvestigationProfile(
        module="FI-AA",
        title="Asset Accounting (AFAB, AFAR, Depreciações, Movimentos de Ativos)",
        keywords=("AFAB", "AFAR", "AW01N", "AS03", "ATIVO", "IMOBILIZADO", "DEPRECIA", "AMORTIZA", "ÁREA DE AVALIAÇÃO", "AREA DE AVALIACAO", "FI-AA", "AA"),
        transactions=("AFAB", "AFAR", "AW01N", "AS03", "AO90", "OAYZ", "FAA_CMP"),
        candidate_tables=("ANLA", "ANLB", "ANLC", "ANEP", "FAAT_DOC_IT", "T093", "T095"),
        candidate_log_objects=("FAA", "AA", "AFAB"),
        config_checkpoints=("AO90 (determinação de contas AA)", "OAYZ (classes de imobilizado)", "FAA_CMP (áreas/exercícios abertos)"),
    ),
    "CO": FinanceInvestigationProfile(
        module="CO",
        title="Controlling (Centros de Custo, Centros de Lucro, OKB9, Imputação)",
        keywords=("CO", "OKB9", "KS03", "KE53", "CENTRO DE CUSTO", "CENTRO DE LUCRO", "IMPUTA", "COBL", "CONTROLLING"),
        transactions=("OKB9", "KS03", "KE53", "KA03", "OKC7", "OKC9", "KOB1"),
        candidate_tables=("CSKS", "CEPC", "TKA3A", "TKA3P", "COEP", "ACDOCA"),
        candidate_log_objects=("CO", "ZCO"),
        config_checkpoints=("OKB9 (imputação automática)", "OKC7/OKC9 (validações/substituições CO)", "Status do centro de custo/lucro"),
    ),
    "PS": FinanceInvestigationProfile(
        module="PS",
        title="Project System (CJ20N, CJ30, CJ8G, Orçamento e Liquidação)",
        keywords=("PS", "CJ20N", "CJ30", "CJ8G", "CJ88", "PEP", "WBS", "ORÇAMENTO", "ORCAMENTO", "LIQUIDAÇÃO DE PROJETO", "PROJETO"),
        transactions=("CJ20N", "CJ30", "CJ32", "CJ88", "CJ8G", "OPSX", "OPTK"),
        candidate_tables=("PRPS", "PROJ", "BPGE", "BPJA", "COBRB", "AUFK"),
        candidate_log_objects=("PS", "CJ8G"),
        config_checkpoints=("Perfil de orçamento/disponibilidade (AVAC)", "Norma de apropriação (COBRB)", "Status do elemento PEP"),
    ),
    "CREDIT": FinanceInvestigationProfile(
        module="CREDIT",
        title="Credit Management (FSCM UKM, Limites, Segmentos, Bloqueios de Entrega)",
        keywords=("CRÉDITO", "CREDITO", "CREDIT", "UKM", "VKM3", "GARANTIA", "LIMITE", "BLOQUEIO DE ENTREGA", "ENTREGA", "SEGMENTO DE CRÉDITO"),
        transactions=("UKM_BP", "UKM_CASE", "UKM_MY_DCDS", "VKM3", "OVA8", "VL01N"),
        candidate_tables=("UKMBP_CMS", "UKMBP_CMS_SGM", "UKM_ITEM", "VBAK", "LIKP", "T691F"),
        candidate_log_objects=("UKM", "FSCM_CR"),
        config_checkpoints=("Segmento de crédito do BP (UKM_BP)", "Regras de verificação/limites", "Garantias bancárias e bloqueios SD"),
    ),
    "INTEGRATIONS": FinanceInvestigationProfile(
        module="INTEGRATIONS",
        title="Integrações SAP (HR→FI, BAPIs, RFC, IDocs, Jobs, Application Logs)",
        keywords=("HR", "PAYROLL", "PCP0", "IDOC", "WE02", "BD87", "ZIF_COCKPIT", "BAPI", "RFC", "SM37", "JOB", "SLG1", "INTERFACE", "POS", "CBR"),
        transactions=("PCP0", "PC00_M99_CIPE", "WE02", "BD87", "ZIF_COCKPIT", "SM37", "SLG1", "SM58", "SM13", "ST22"),
        candidate_tables=("EDIDC", "EDIDS", "BALHDR", "TBTCO", "VBERROR", "ARFCSSTATE", "PPOIX", "PPOPX"),
        candidate_log_objects=("ZFI", "ZCBR", "HR", "IDOC"),
        config_checkpoints=("Mapeamento de contas HR→FI / símbolos", "Status de IDocs (EDIDC/EDIDS)", "Erros SM13/SM58/ST22 e constantes ZCA_CONSTANTS_T"),
    ),
}

_TCODE_RE = re.compile(r"\b(F110|AFAB|AFAR|OKB9|CJ20N|CJ30|CJ8G|CJ88|FB01|FB03|FB05|FB60|FB70|OB52|OBYC|OBB8|UKM_BP|VKM3|PCP0|WE02|BD87|SM37|SLG1|ST22|ZIF_COCKPIT)\b", re.IGNORECASE)
_BUKRS_RE = re.compile(r"(?:empresa|bukrs|company(?:\s+code)?)\s*[:=]?\s*(\d{4})\b", re.IGNORECASE)
_MSG_RE = re.compile(r"\b([A-Z][A-Z0-9_]{1,19})\s*[/\-:\s]\s*(\d{3})\b")
_BELNR_RE = re.compile(r"(?:documento|doc\.?|belnr)\s*[:=#]?\s*(\d{7,10})\b", re.IGNORECASE)


def interpret_problem_description(
    description: str,
    *,
    system: str,
    client: str,
    explicit_message_class: str | None = None,
    explicit_message_number: str | None = None,
) -> tuple[dict[str, Any], FinanceInvestigationProfile]:
    """Etapa A — Structured interpretation of a natural-language SAP problem description."""
    upper = description.upper()

    # Select best matching finance profile
    best_profile = FINANCE_PROFILES["FI"]
    best_score = -1
    for prof in FINANCE_PROFILES.values():
        score = sum(1 for kw in prof.keywords if kw in upper)
        if score > best_score:
            best_score = score
            best_profile = prof

    tcode_match = _TCODE_RE.search(description)
    bukrs_match = _BUKRS_RE.search(description)
    belnr_match = _BELNR_RE.search(description)

    msg_class = explicit_message_class.strip().upper() if explicit_message_class else ""
    msg_number = str(explicit_message_number).strip().zfill(3) if explicit_message_number else ""
    if not (msg_class and msg_number):
        m_msg = _MSG_RE.search(description)
        if m_msg and m_msg.group(1).upper() not in ("SAP", "RFC", "ADT", "PRD", "QAD", "DEV", "EMPRESA"):
            msg_class = m_msg.group(1).upper()
            msg_number = m_msg.group(2).zfill(3)

    interpretation = {
        "module": best_profile.module,
        "functional_process": best_profile.title,
        "transaction": tcode_match.group(1).upper() if tcode_match else "",
        "company_code": bukrs_match.group(1) if bukrs_match else "",
        "document_number": belnr_match.group(1) if belnr_match else "",
        "message_class": msg_class,
        "message_number": msg_number,
        "system": system,
        "client": client,
        "restrictions": [
            "PRD bloqueado para debugging ativo (somente leitura autorizada).",
            "Proibida alteração de variáveis, código ABAP, configurações ou lançamentos financeiros.",
            "Debugging ativo exige aprovação externa válida vinculada à investigação.",
        ],
    }
    return interpretation, best_profile
