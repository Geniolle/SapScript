# -*- coding: utf-8 -*-
"""Testes completos do módulo de notificações nativas Windows (SU53_AGENT Fase 4)."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, List

import openpyxl
import pytest

from sap_rfc.su53_agent_cli import main as cli_main
from sap_rfc.su53_agent_history import (
    CLASSIFICACAO_NOVA,
    CLASSIFICACAO_RECORRENTE,
    CLASSIFICACAO_SEM_ALTERACAO,
)
from sap_rfc.su53_agent_notifications import (
    APP_DISPLAY_NAME,
    EVENT_ERRO_TECNICO,
    EVENT_EXECUCAO_INCOMPLETA,
    EVENT_NENHUM,
    EVENT_NOVAS_FALHAS,
    EVENT_NOVAS_RECORRENCIAS,
    EVENT_RECUPERACAO,
    Su53NotificationConfig,
    Su53NotificationStore,
    evaluate_and_notify,
    run_visual_notification_test,
)
from sap_rfc.su53_agent_service import (
    ESTADO_SUCESSO,
    EXIT_SUCCESS,
    ReadOnlySu53RfcClient,
    Su53AgentConfig,
    run_su53_agent,
)


def _make_report_file(tmp_path: Path, name: str = "report.md") -> str:
    p = tmp_path / name
    p.write_text("# Relatório SU53 simulado\n", encoding="utf-8")
    return str(p)


def _make_result(
    *,
    run_id: str,
    report_md: str,
    estado_final: str = "SUCESSO",
    execucao_completa: bool = True,
    falhas: List[Dict[str, Any]] | None = None,
    resumo_dep_novas: List[Dict[str, Any]] | None = None,
    erros_execucao: Dict[str, List[Any]] | None = None,
) -> Dict[str, Any]:
    falhas_list = falhas or []
    novas = sum(1 for f in falhas_list if f.get("classificacao") == CLASSIFICACAO_NOVA)
    recorrentes = sum(1 for f in falhas_list if f.get("classificacao") == CLASSIFICACAO_RECORRENTE)
    sem_alt = sum(1 for f in falhas_list if f.get("classificacao") == CLASSIFICACAO_SEM_ALTERACAO)
    erros = erros_execucao or {
        "departamentos_nao_analisados": [],
        "utilizadores_nao_analisados": [],
        "erros_ligacao": [],
        "erros_autenticacao": [],
        "timeouts": [],
        "falhas_tecnicas_recolha": [],
        "outras_limitacoes": [],
    }
    total_erros = sum(
        len(erros.get(k) or [])
        for k in ("erros_ligacao", "erros_autenticacao", "timeouts", "falhas_tecnicas_recolha")
    )
    return {
        "run_id": run_id,
        "resumo_executivo": {
            "sistema": "PRD",
            "sid": "S4P",
            "mandante": "100",
            "estado_final": estado_final,
            "pesquisa_concluida_integralmente": execucao_completa,
            "total_departamentos_encontrados": 12,
            "total_departamentos_analisados": 12 if execucao_completa else 8,
            "total_utilizadores_analisados": 72 if execucao_completa else 40,
            "total_falhas_encontradas": len(falhas_list),
            "total_novas_falhas": novas,
            "total_falhas_recorrentes": recorrentes,
            "total_falhas_sem_alteracao": sem_alt,
            "total_erros_tecnicos": total_erros,
        },
        "agent_summary": {
            "run_id": run_id,
            "sistema": "PRD",
            "sid": "S4P",
            "mandante": "100",
            "estado_final": estado_final,
            "execucao_completa": execucao_completa,
            "alerta_tecnico": not execucao_completa,
            "departamentos_encontrados": 12,
            "departamentos_analisados": 12 if execucao_completa else 8,
            "utilizadores_analisados": 72 if execucao_completa else 40,
            "total_falhas": len(falhas_list),
            "novas_falhas": novas,
            "falhas_recorrentes": recorrentes,
            "falhas_sem_alteracao": sem_alt,
            "erros_tecnicos": total_erros,
            "resumo_por_departamento_novas": resumo_dep_novas or [],
        },
        "falhas": falhas_list,
        "erros_execucao": erros,
        "artefactos": {
            "report_md": report_md,
        },
    }


def test_primeira_execucao_estabelece_referencia_sem_alerta_retroativo(tmp_path):
    db = tmp_path / "hist.sqlite3"
    sent: List[Dict[str, Any]] = []
    report_md = _make_report_file(tmp_path, "run1.md")

    res1 = _make_result(
        run_id="run_001",
        report_md=report_md,
        falhas=[{
            "fingerprint": "fp_retro_1",
            "timestamp_sap": "20261207080000",
            "classificacao": CLASSIFICACAO_NOVA,
            "departamento": "Finance",
            "objeto": "S_TCODE",
            "transacao": "FB03",
        }],
        resumo_dep_novas=[{"departamento": "Finance", "novas_falhas": 1, "objetos": ["S_TCODE"], "transacoes": ["FB03"]}],
    )
    out = evaluate_and_notify(res1, db_path=db, sender=lambda **kw: sent.append(kw))

    assert out["should_notify"] is False
    assert out["notified"] is False
    assert out["event_type"] == EVENT_NENHUM
    assert sent == []
    assert Su53NotificationStore(db).get_state()["baseline_established"] is True


def test_nenhuma_alteracao_nao_notifica(tmp_path):
    db = tmp_path / "hist.sqlite3"
    sent: List[Dict[str, Any]] = []
    report_md = _make_report_file(tmp_path)

    # Estabelecer referência inicial
    evaluate_and_notify(_make_result(run_id="run_base", report_md=report_md), db_path=db, sender=lambda **kw: sent.append(kw))

    # Execução sem falhas
    out1 = evaluate_and_notify(_make_result(run_id="run_2", report_md=report_md), db_path=db, sender=lambda **kw: sent.append(kw))
    assert out1["notified"] is False

    # Execução apenas com falhas SEM_ALTERACAO
    res_same = _make_result(
        run_id="run_3",
        report_md=report_md,
        falhas=[{
            "fingerprint": "fp_old",
            "timestamp_sap": "20261207080000",
            "classificacao": CLASSIFICACAO_SEM_ALTERACAO,
            "departamento": "Legal",
            "objeto": "S_TCODE",
            "transacao": "VA03",
        }],
    )
    out2 = evaluate_and_notify(res_same, db_path=db, sender=lambda **kw: sent.append(kw))
    assert out2["notified"] is False
    assert sent == []


def test_uma_nova_falha_e_varias_novas_falhas_departamentos_diferentes_sanitizadas(tmp_path):
    db = tmp_path / "hist.sqlite3"
    sent: List[Dict[str, Any]] = []
    report1 = _make_report_file(tmp_path, "r1.md")
    report2 = _make_report_file(tmp_path, "r2.md")

    evaluate_and_notify(_make_result(run_id="base", report_md=report1), db_path=db, sender=lambda **kw: sent.append(kw))

    # Uma nova falha (com nome confidencial em falhas que NUNCA pode ir para o popup)
    res_one = _make_result(
        run_id="run_one",
        report_md=report1,
        falhas=[{
            "fingerprint": "fp_1",
            "timestamp_sap": "20261207100000",
            "classificacao": CLASSIFICACAO_NOVA,
            "departamento": "Finance",
            "usuario": "U_FIN1",
            "nome_utilizador": "Maria Secreta Silva",
            "objeto": "F_BKPF_BUK",
            "transacao": "FB03",
            "campos": [{"campo": "BUKRS", "valor": "VALOR_CONFIDENCIAL_99"}],
        }],
        resumo_dep_novas=[{"departamento": "Finance", "novas_falhas": 1, "objetos": ["F_BKPF_BUK"], "transacoes": ["FB03"]}],
    )
    out_one = evaluate_and_notify(res_one, db_path=db, sender=lambda **kw: sent.append(kw))
    assert out_one["notified"] is True
    assert out_one["event_type"] == EVENT_NOVAS_FALHAS
    assert len(sent) == 1
    assert sent[0]["app_name"] == APP_DISPLAY_NAME
    assert sent[0]["title"] == "SU53 — 1 nova falha"
    assert sent[0]["sound_enabled"] is False
    assert sent[0]["report_uri"] == Path(report1).resolve().as_uri()
    joined_1 = " ".join(sent[0]["lines"])
    assert "PRD/S4P/100" in joined_1
    assert "Finance (1)" in joined_1
    assert "F_BKPF_BUK" in joined_1
    assert "FB03" in joined_1
    assert "Maria Secreta Silva" not in joined_1
    assert "VALOR_CONFIDENCIAL_99" not in joined_1

    # Várias novas falhas em departamentos diferentes -> 1 notificação consolidada
    res_multi = _make_result(
        run_id="run_multi",
        report_md=report2,
        falhas=[
            {"fingerprint": "fp_2", "timestamp_sap": "20261207110000", "classificacao": CLASSIFICACAO_NOVA, "departamento": "Purchase & Services", "objeto": "M_EINK_FRG", "transacao": "ME23N"},
            {"fingerprint": "fp_3", "timestamp_sap": "20261207110100", "classificacao": CLASSIFICACAO_NOVA, "departamento": "Purchase & Services", "objeto": "S_TCODE", "transacao": "MIR4"},
            {"fingerprint": "fp_4", "timestamp_sap": "20261207110200", "classificacao": CLASSIFICACAO_NOVA, "departamento": "Logistics", "objeto": "S_TCODE", "transacao": "VL03"},
        ],
        resumo_dep_novas=[
            {"departamento": "Purchase & Services", "novas_falhas": 2, "objetos": ["M_EINK_FRG", "S_TCODE"], "transacoes": ["ME23N", "MIR4"]},
            {"departamento": "Logistics", "novas_falhas": 1, "objetos": ["S_TCODE"], "transacoes": ["VL03"]},
        ],
    )
    out_multi = evaluate_and_notify(res_multi, db_path=db, sender=lambda **kw: sent.append(kw))
    assert out_multi["notified"] is True
    assert len(sent) == 2  # consolidada: apenas +1 notificação
    assert sent[1]["title"] == "SU53 — 3 novas falhas"
    assert sent[1]["report_uri"] == Path(report2).resolve().as_uri()
    joined_2 = " ".join(sent[1]["lines"])
    assert "Purchase & Services (2)" in joined_2
    assert "Logistics (1)" in joined_2


def test_falhas_recorrentes_notificam_e_nao_duplicam(tmp_path):
    db = tmp_path / "hist.sqlite3"
    sent: List[Dict[str, Any]] = []
    report_md = _make_report_file(tmp_path)

    evaluate_and_notify(_make_result(run_id="base", report_md=report_md), db_path=db, sender=lambda **kw: sent.append(kw))

    res_rec = _make_result(
        run_id="run_rec_1",
        report_md=report_md,
        falhas=[{
            "fingerprint": "fp_known",
            "timestamp_sap": "20261207120000",
            "classificacao": CLASSIFICACAO_RECORRENTE,
            "departamento": "Brand",
            "objeto": "S_TCODE",
            "transacao": "VA25",
        }],
    )
    out1 = evaluate_and_notify(res_rec, db_path=db, sender=lambda **kw: sent.append(kw))
    assert out1["notified"] is True
    assert out1["event_type"] == EVENT_NOVAS_RECORRENCIAS
    assert sent[0]["title"] == "SU53 — 1 falha recorrente"

    # Repetir o mesmo evento/ocorrência (simula reexecução/reinício do PC com mesmos dados): suprimido
    res_rec_dup = dict(res_rec, run_id="run_rec_2")
    out2 = evaluate_and_notify(res_rec_dup, db_path=db, sender=lambda **kw: sent.append(kw))
    assert out2["notified"] is False
    assert len(sent) == 1


def test_erro_tecnico_nao_repete_e_recuperacao_notifica(tmp_path):
    db = tmp_path / "hist.sqlite3"
    sent: List[Dict[str, Any]] = []
    report_md = _make_report_file(tmp_path)

    evaluate_and_notify(_make_result(run_id="base", report_md=report_md), db_path=db, sender=lambda **kw: sent.append(kw))

    erros_vpn = {
        "departamentos_nao_analisados": [{"departamento": "Finance", "motivo": "VPN offline"}],
        "utilizadores_nao_analisados": [],
        "erros_ligacao": [{"etapa": "conexao_inicial_prd", "erro": "RFC_COMMUNICATION_FAILURE"}],
        "erros_autenticacao": [],
        "timeouts": [],
        "falhas_tecnicas_recolha": [],
        "outras_limitacoes": [],
    }
    # 1º erro técnico -> notifica
    out_err1 = evaluate_and_notify(
        _make_result(run_id="err_1", report_md=report_md, estado_final="FALHA", execucao_completa=False, erros_execucao=erros_vpn),
        db_path=db,
        sender=lambda **kw: sent.append(kw),
    )
    assert out_err1["notified"] is True
    assert out_err1["event_type"] == EVENT_ERRO_TECNICO
    assert len(sent) == 1

    # Mesmo erro técnico persistente na hora seguinte -> NÃO notifica novamente
    out_err2 = evaluate_and_notify(
        _make_result(run_id="err_2", report_md=report_md, estado_final="FALHA", execucao_completa=False, erros_execucao=erros_vpn),
        db_path=db,
        sender=lambda **kw: sent.append(kw),
    )
    assert out_err2["notified"] is False
    assert len(sent) == 1

    # Execução incompleta (estado diferente -> novo erro técnico) -> notifica
    erros_parcial = dict(erros_vpn, erros_ligacao=[], timeouts=[{"departamento": "Legal", "erro": "Timeout"}])
    out_inc = evaluate_and_notify(
        _make_result(run_id="err_3", report_md=report_md, estado_final="CONCLUIDO_COM_ERROS", execucao_completa=False, erros_execucao=erros_parcial),
        db_path=db,
        sender=lambda **kw: sent.append(kw),
    )
    assert out_inc["notified"] is True
    assert out_inc["event_type"] == EVENT_EXECUCAO_INCOMPLETA
    assert len(sent) == 2

    # Recuperação após erro técnico -> notifica recuperação
    out_rec = evaluate_and_notify(
        _make_result(run_id="ok_after_err", report_md=report_md, estado_final="SUCESSO", execucao_completa=True),
        db_path=db,
        sender=lambda **kw: sent.append(kw),
    )
    assert out_rec["notified"] is True
    assert out_rec["event_type"] == EVENT_RECUPERACAO
    assert sent[2]["title"] == "SU53 — Monitorização recuperada"


def test_falha_no_mecanismo_de_notificacao_nao_afeta_recolha_sap_nem_relatorio(tmp_path, monkeypatch):
    excel = tmp_path / "perfis.xlsx"
    wb = openpyxl.Workbook()
    ws_c = wb.active
    ws_c.title = "CONTROLO"
    ws_c.append(["DEPARTAMENTO", "STATUS"])
    ws_c.append(["IT", "PROCESSADO"])
    ws_a = wb.create_sheet("Proposta Ativa")
    ws_a.append(["Usuário", "Nome Completo", "Departamento"])
    ws_a.append(["U_IT1", "Tech User", "IT"])
    wb.save(excel)

    cfg = Su53AgentConfig(
        excel_path=excel,
        output_dir=tmp_path / "out",
        history_db_path=tmp_path / "hist.sqlite3",
        lock_path=tmp_path / "agent.lock",
        notifications=Su53NotificationConfig(enabled=True),
    )

    class _DummyConn:
        def call(self, fn: str, **_kw: Any) -> Dict[str, Any]:
            if fn == "RFC_SYSTEM_INFO":
                return {"RFCSI_EXPORT": {"RFCSYSID": "S4P"}}
            if fn == "SUSR_USER_SU53_READ":
                return {"ET_USR07_EXT": []}
            return {}

        def close(self) -> None:
            pass

    monkeypatch.setattr("sap_rfc.su53_agent_service.load_project_env", lambda *_a: None)
    monkeypatch.setattr(
        "sap_rfc.su53_agent_service.build_connection_params_for",
        lambda _env: {"user": "U", "passwd": "P", "ashost": "H", "sysnr": "00", "client": "100"},
    )

    # 1ª execução estabelece baseline
    client1 = ReadOnlySu53RfcClient(connection_factory=lambda _p: _DummyConn())
    res1, code1 = run_su53_agent(cfg, rfc_client=client1, notification_sender=lambda **_kw: None)
    assert code1 == EXIT_SUCCESS

    # Simular erro anterior para forçar notificação de recuperação na próxima execução
    Su53NotificationStore(cfg.history_db_path).save_state(
        baseline_established=True,
        last_run_id="prev_fail",
        last_valid_run_id=res1["run_id"],
        last_status="FALHA",
        last_error_signature="sig_x",
        last_notified_error_signature="sig_x",
    )

    def _broken_toast(**_kw: Any) -> None:
        raise RuntimeError("Serviço WinRT indisponível no sandbox")

    client2 = ReadOnlySu53RfcClient(connection_factory=lambda _p: _DummyConn())
    res2, code2 = run_su53_agent(cfg, rfc_client=client2, notification_sender=_broken_toast)

    # Recolha SAP, estado e relatórios permanecem 100% íntegros!
    assert code2 == EXIT_SUCCESS
    assert res2["resumo_executivo"]["estado_final"] == ESTADO_SUCESSO
    assert Path(res2["artefactos"]["report_md"]).exists()
    assert Path(res2["artefactos"]["report_json"]).exists()
    assert res2["notificacao"]["notified"] is False
    assert "WinRT indisponível" in (res2["notificacao"]["error"] or "")


def test_modo_teste_visual_sem_ligacao_sap_e_abre_relatorio_local(tmp_path, monkeypatch, capsys):
    # Garantir que nenhuma ligação SAP pode ser chamada no modo visual
    monkeypatch.setattr(
        "sap_rfc.su53_agent_service.run_su53_agent",
        lambda *_a, **_kw: (_ for _ in ()).throw(AssertionError("Não deve ligar ao SAP no teste visual")),
    )
    sent: List[Dict[str, Any]] = []
    monkeypatch.setattr("sap_rfc.su53_agent_notifications.send_windows_toast", lambda **kw: sent.append(kw))

    rc = cli_main(["--test-notification", "--output-dir", str(tmp_path / "out_visual")])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["ok"] is True
    assert payload["mode"] == "VISUAL_TEST_NO_SAP"
    assert Path(payload["report_md"]).is_file()
    assert payload["report_uri"].startswith("file:///")
    assert len(sent) == 1
    assert sent[0]["report_uri"] == payload["report_uri"]
    assert sent[0]["title"] == "SU53 — 2 novas falhas"
