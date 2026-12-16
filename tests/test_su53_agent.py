# -*- coding: utf-8 -*-
"""Testes de validação completos para o processo autónomo SU53_AGENT."""

from __future__ import annotations

import json
import os
from datetime import datetime, timedelta, timezone
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List

import openpyxl
import pytest

from sap_rfc.su53_agent_cli import main as cli_main
from sap_rfc.su53_agent_history import (
    CLASSIFICACAO_NOVA,
    CLASSIFICACAO_RECORRENTE,
    CLASSIFICACAO_SEM_ALTERACAO,
    Su53HistoryStore,
    build_finding_key,
)
from sap_rfc.su53_agent_notifications import Su53NotificationConfig
from sap_rfc.su53_agent_report import MENSAGEM_NENHUMA_NOVA_FALHA
from sap_rfc.su53_agent_service import (
    ESTADO_BLOQUEADO,
    ESTADO_CONCLUIDO_COM_ERROS,
    ESTADO_FALHA,
    ESTADO_SUCESSO,
    EXIT_FAILURE,
    EXIT_LOCKED,
    EXIT_PARTIAL_ERRORS,
    EXIT_SUCCESS,
    ReadOnlySu53RfcClient,
    Su53AgentConfig,
    Su53ExecutionLock,
    make_su53_readonly_guard,
    run_su53_agent,
    sanitize_message,
)


def _utc_sap_timestamp_today(hour: int = 9, minute: int = 15, second: int = 0) -> Decimal:
    now_utc = datetime.now(timezone.utc).replace(second=second, microsecond=0) - timedelta(minutes=max(1, (24 - hour) % 6 + 1))
    return Decimal(now_utc.strftime("%Y%m%d%H%M%S"))


def _create_excel(path: Path, departamentos: List[str], users_by_dep: Dict[str, List[tuple[str, str]]]) -> Path:
    wb = openpyxl.Workbook()
    ws_ctrl = wb.active
    ws_ctrl.title = "CONTROLO"
    ws_ctrl.append(["DEPARTAMENTO", "STATUS"])
    for dep in departamentos:
        ws_ctrl.append([dep, "PROCESSADO"])

    ws_ativa = wb.create_sheet("Proposta Ativa")
    ws_ativa.append(["Usuário", "Nome Completo", "Departamento"])
    for dep, pessoas in users_by_dep.items():
        for user_id, nome in pessoas:
            ws_ativa.append([user_id, nome, dep])

    ws_prop = wb.create_sheet("Proposta")
    ws_prop.append(["FUNÇÃO", "DESCRIÇÃO"])
    ws_prop.append(["Z_FI_DISPLAY", "Finance Display"])
    ws_prop.append(["FB03", None])
    ws_prop.append(["ME23N", None])

    wb.save(path)
    return path


class FakeRfcConnection:
    """Conexão RFC simulada que regista todas as chamadas para validar modo READ-ONLY."""

    def __init__(
        self,
        *,
        su53_by_user: Dict[str, List[Dict[str, Any]]] | None = None,
        roles_by_user: Dict[str, List[str]] | None = None,
        fail_users: Dict[str, Exception] | None = None,
        fail_ping: Exception | None = None,
    ):
        self.su53_by_user = su53_by_user or {}
        self.roles_by_user = roles_by_user or {}
        self.fail_users = fail_users or {}
        self.fail_ping = fail_ping
        self.calls: List[tuple[str, Dict[str, Any]]] = []
        self.closed = False

    def call(self, func_name: str, **kwargs: Any) -> Dict[str, Any]:
        self.calls.append((func_name, kwargs))
        if func_name == "RFC_PING":
            if self.fail_ping is not None:
                raise self.fail_ping
            return {}
        if func_name == "RFC_SYSTEM_INFO":
            return {"RFCSI_EXPORT": {"RFCSYSID": "S4P"}}
        if func_name == "SUSR_USER_SU53_READ":
            user = kwargs["IV_BNAME"]
            if user in self.fail_users:
                raise self.fail_users[user]
            return {"ET_USR07_EXT": list(self.su53_by_user.get(user, []))}
        if func_name == "BAPI_USER_GET_DETAIL":
            user = kwargs["USERNAME"]
            roles = self.roles_by_user.get(user, [])
            return {
                "ACTIVITYGROUPS": [
                    {"AGR_NAME": r, "FROM_DAT": "20200101", "TO_DAT": "99991231"}
                    for r in roles
                ]
            }
        if func_name == "RFC_READ_TABLE":
            table = kwargs.get("QUERY_TABLE")
            if table == "TOBJT":
                return {"DATA": [{"WA": "M_EINK_FRG|P|Liberação de documento de compras"}]}
            if table == "TSTCT":
                return {"DATA": [{"WA": "P|FB03|Exibir documento"}]}
            return {"DATA": []}
        raise AssertionError(f"Função RFC inesperada nos testes: {func_name}")

    def close(self) -> None:
        self.closed = True


def _make_config(tmp_path: Path, excel_path: Path) -> Su53AgentConfig:
    return Su53AgentConfig(
        excel_path=excel_path,
        output_dir=tmp_path / "output_su53",
        history_db_path=tmp_path / "su53_history.sqlite3",
        lock_path=tmp_path / "su53_agent.lock",
        timeout_seconds=120,
        window_hours=24,
        apenas_dia_atual=False,
        filtrar_ja_resolvidas=True,
        notifications=Su53NotificationConfig(enabled=False),
    )


def _make_client(fake_conn: FakeRfcConnection, monkeypatch: pytest.MonkeyPatch) -> ReadOnlySu53RfcClient:
    monkeypatch.setattr("sap_rfc.su53_agent_service.load_project_env", lambda *_a, **_kw: None)
    monkeypatch.setattr(
        "sap_rfc.su53_agent_service.build_connection_params_for",
        lambda env: {
            "user": "RFC_RO_USER",
            "passwd": "SUPER_SECRET_PASSWORD_123",
            "ashost": "sap-prd.local",
            "sysnr": "00",
            "client": "100",
            "lang": "PT",
            "_env_checked": env,
        },
    )
    def _factory(params: Dict[str, Any]) -> FakeRfcConnection:
        assert params["_env_checked"] == "PRD"
        return fake_conn

    return ReadOnlySu53RfcClient(connection_factory=_factory)


def test_selecao_dinamica_todos_departamentos_e_inclusao_automatica_novo_dep(tmp_path, monkeypatch):
    # Bloquear qualquer tentativa de input()
    monkeypatch.setattr("builtins.input", lambda *_a: (_ for _ in ()).throw(AssertionError("input() proibido")))

    excel = _create_excel(
        tmp_path / "perfis.xlsx",
        ["Finance", "Legal"],
        {
            "Finance": [("U_FIN1", "Maria Finance")],
            "Legal": [("U_LEG1", "João Legal")],
        },
    )
    cfg = _make_config(tmp_path, excel)
    conn1 = FakeRfcConnection()
    res1, code1 = run_su53_agent(cfg, rfc_client=_make_client(conn1, monkeypatch))

    assert code1 == EXIT_SUCCESS
    assert res1["resumo_executivo"]["estado_final"] == ESTADO_SUCESSO
    assert res1["resumo_executivo"]["sistema"] == "PRD"
    assert res1["resumo_executivo"]["mandante"] == "100"
    assert res1["resumo_executivo"]["sid"] == "S4P"
    assert res1["resumo_executivo"]["total_departamentos_encontrados"] == 2
    assert res1["resumo_executivo"]["total_departamentos_analisados"] == 2
    assert [d["departamento"] for d in res1["departamentos"]] == ["Finance", "Legal"]
    assert conn1.closed is True

    # Acrescentar novo departamento ao Excel sem tocar no código
    _create_excel(
        excel,
        ["Finance", "Legal", "Logística"],
        {
            "Finance": [("U_FIN1", "Maria Finance")],
            "Legal": [("U_LEG1", "João Legal")],
            "Logística": [("U_LOG1", "Carlos Logística")],
        },
    )
    conn2 = FakeRfcConnection()
    res2, code2 = run_su53_agent(cfg, rfc_client=_make_client(conn2, monkeypatch))

    assert code2 == EXIT_SUCCESS
    assert res2["resumo_executivo"]["total_departamentos_encontrados"] == 3
    assert [d["departamento"] for d in res2["departamentos"]] == ["Finance", "Legal", "Logística"]


def test_historico_nova_sem_alteracao_recorrente_e_idempotencia(tmp_path, monkeypatch):
    monkeypatch.setattr("builtins.input", lambda *_a: (_ for _ in ()).throw(AssertionError("input() proibido")))
    excel = _create_excel(
        tmp_path / "perfis.xlsx",
        ["Finance"],
        {"Finance": [("U_FIN1", "Maria Finance")]},
    )
    cfg = _make_config(tmp_path, excel)

    ts1 = _utc_sap_timestamp_today(8, 30, 0)
    entry_t1 = {
        "RC": 4,
        "TIMESTAMP": ts1,
        "INSTANCE": "prd_app01",
        "OBJCT": "S_TCODE",
        "ABAPPROG": "SAPMF05L",
        "ABAPLINE": 120,
        "P_TCODE": "FB03",
        "NAME": "FB03",
        "FIEL1": "TCD",
        "VAL01": "FB03",
    }

    # 1ª execução: NOVA (estabelece referência inicial)
    res1, code1 = run_su53_agent(cfg, rfc_client=_make_client(FakeRfcConnection(su53_by_user={"U_FIN1": [entry_t1]}), monkeypatch))
    assert code1 == EXIT_SUCCESS
    assert res1["resumo_executivo"]["primeira_execucao_historico"] is True
    assert res1["resumo_executivo"]["total_novas_falhas"] == 1
    assert res1["falhas"][0]["classificacao"] == CLASSIFICACAO_NOVA

    # 2ª execução com os MESMOS dados (mesmo timestamp): SEM_ALTERACAO e sem duplicados
    res2, code2 = run_su53_agent(cfg, rfc_client=_make_client(FakeRfcConnection(su53_by_user={"U_FIN1": [entry_t1]}), monkeypatch))
    assert code2 == EXIT_SUCCESS
    assert res2["resumo_executivo"]["total_novas_falhas"] == 0
    assert res2["resumo_executivo"]["total_falhas_sem_alteracao"] == 1
    assert res2["falhas"][0]["classificacao"] == CLASSIFICACAO_SEM_ALTERACAO

    # 3ª execução com NOVO timestamp para a mesma falha: RECORRENTE
    entry_t2 = dict(entry_t1, TIMESTAMP=_utc_sap_timestamp_today(10, 45, 0))
    res3, code3 = run_su53_agent(cfg, rfc_client=_make_client(FakeRfcConnection(su53_by_user={"U_FIN1": [entry_t2]}), monkeypatch))
    assert code3 == EXIT_SUCCESS
    assert res3["resumo_executivo"]["total_novas_falhas"] == 0
    assert res3["resumo_executivo"]["total_falhas_recorrentes"] == 1
    assert res3["falhas"][0]["classificacao"] == CLASSIFICACAO_RECORRENTE

    # Histórico mantém exatamente 1 ocorrência única (sem duplicados) e 3 execuções
    store = Su53HistoryStore(cfg.history_db_path)
    assert store.get_occurrence_count() == 1
    assert store.get_run_count() == 3

    # 4ª execução sem falhas: histórico preserva a ocorrência (não assume correção automática)
    res4, code4 = run_su53_agent(cfg, rfc_client=_make_client(FakeRfcConnection(), monkeypatch))
    assert code4 == EXIT_SUCCESS
    assert res4["resumo_executivo"]["total_falhas_encontradas"] == 0
    assert store.get_occurrence_count() == 1

    # Validar relatório Markdown com mensagem explícita de nenhuma nova falha
    md_text = Path(res4["artefactos"]["report_md"]).read_text(encoding="utf-8")
    assert MENSAGEM_NENHUMA_NOVA_FALHA in md_text


def test_relatorios_markdown_e_json_completos(tmp_path, monkeypatch):
    excel = _create_excel(
        tmp_path / "perfis.xlsx",
        ["Purchase & Services", "Legal"],
        {
            "Purchase & Services": [("U_PUR1", "Ana Compras")],
            "Legal": [("U_LEG1", "João Legal")],
        },
    )
    cfg = _make_config(tmp_path, excel)
    entry_obj = {
        "RC": 4,
        "TIMESTAMP": _utc_sap_timestamp_today(9, 0, 0),
        "INSTANCE": "prd_app02",
        "OBJCT": "M_EINK_FRG",
        "ABAPPROG": "SAPLMEPO",
        "ABAPLINE": 45,
        "P_TCODE": "ME23N",
        "NAME": "ME23N",
        "FIEL1": "FRGGR",
        "VAL01": "K7",
        "FIEL2": "FRGCO",
        "VAL02": "20",
    }
    res, code = run_su53_agent(
        cfg,
        rfc_client=_make_client(FakeRfcConnection(su53_by_user={"U_PUR1": [entry_obj]}), monkeypatch),
    )

    assert code == EXIT_SUCCESS
    md_path = Path(res["artefactos"]["report_md"])
    json_path = Path(res["artefactos"]["report_json"])
    assert md_path.exists()
    assert json_path.exists()
    assert Path(res["artefactos"]["latest_md"]).exists()
    assert Path(res["artefactos"]["latest_json"]).exists()

    md_text = md_path.read_text(encoding="utf-8")
    assert "## Resumo Executivo" in md_text
    assert "| Departamento | Utilizadores analisados | Falhas | Novas falhas | Estado |" in md_text
    assert "## Detalhamento das Novas Falhas" in md_text
    assert "## Análise Técnica" in md_text
    assert "## Erros de Execução" in md_text
    assert "M_EINK_FRG" in md_text
    assert "Objeto sensível de governança" in md_text
    assert MENSAGEM_NENHUMA_NOVA_FALHA not in md_text

    parsed_json = json.loads(json_path.read_text(encoding="utf-8"))
    assert parsed_json["configuracao"]["sistema"] == "PRD"
    assert parsed_json["configuracao"]["correcoes_habilitadas"] is False
    assert parsed_json["resumo_executivo"]["total_novas_falhas"] == 1


def test_erro_tecnico_isolado_continua_outros_departamentos_e_nao_marca_sucesso(tmp_path, monkeypatch):
    excel = _create_excel(
        tmp_path / "perfis.xlsx",
        ["Dep_A", "Dep_B"],
        {
            "Dep_A": [("U_A1", "User A1")],
            "Dep_B": [("U_B1", "User B1")],
        },
    )
    cfg = _make_config(tmp_path, excel)
    conn = FakeRfcConnection(
        fail_users={"U_A1": RuntimeError("Erro interno temporário no servidor")},
    )
    res, code = run_su53_agent(cfg, rfc_client=_make_client(conn, monkeypatch))

    assert code == EXIT_PARTIAL_ERRORS
    assert res["resumo_executivo"]["estado_final"] == ESTADO_CONCLUIDO_COM_ERROS
    assert res["resumo_executivo"]["pesquisa_concluida_integralmente"] is False
    assert res["resumo_executivo"]["total_erros_tecnicos"] == 1
    assert res["resumo_executivo"]["total_utilizadores_analisados"] == 1  # U_B1 foi analisado

    # Nunca deve apresentar a mensagem de nenhuma nova falha se a pesquisa foi incompleta
    md_text = Path(res["artefactos"]["report_md"]).read_text(encoding="utf-8")
    assert MENSAGEM_NENHUMA_NOVA_FALHA not in md_text
    assert "não foi concluída integralmente" in md_text


def test_falha_ligacao_inicial_registada_e_retorna_exit_failure(tmp_path, monkeypatch):
    excel = _create_excel(
        tmp_path / "perfis.xlsx",
        ["Finance"],
        {"Finance": [("U_FIN1", "Maria")]},
    )
    cfg = _make_config(tmp_path, excel)
    conn = FakeRfcConnection(
        fail_ping=RuntimeError("RFC_COMMUNICATION_FAILURE: partner not reached passwd=SUPER_SECRET_PASSWORD_123")
    )
    res, code = run_su53_agent(cfg, rfc_client=_make_client(conn, monkeypatch))

    assert code == EXIT_FAILURE
    assert res["resumo_executivo"]["estado_final"] == ESTADO_FALHA
    assert len(res["erros_execucao"]["erros_ligacao"]) == 1
    assert len(res["erros_execucao"]["departamentos_nao_analisados"]) == 1

    # Password nunca pode vazar para relatório ou JSON
    json_raw = Path(res["artefactos"]["report_json"]).read_text(encoding="utf-8")
    assert "SUPER_SECRET_PASSWORD_123" not in json_raw


def test_prevencao_execucao_simultanea_lock_ativo_e_stale_lock(tmp_path, monkeypatch):
    excel = _create_excel(
        tmp_path / "perfis.xlsx",
        ["Finance"],
        {"Finance": [("U_FIN1", "Maria")]},
    )
    cfg = _make_config(tmp_path, excel)

    # 1. Lock ocupado por PID atual (processo vivo)
    lock = Su53ExecutionLock(cfg.lock_path)
    acquired, _ = lock.acquire()
    assert acquired is True
    try:
        res, code = run_su53_agent(cfg, rfc_client=_make_client(FakeRfcConnection(), monkeypatch))
        assert code == EXIT_LOCKED
        assert res["resumo_executivo"]["estado_final"] == ESTADO_BLOQUEADO
    finally:
        lock.release()

    # 2. Stale lock com PID inexistente deve ser recuperado automaticamente
    cfg.lock_path.write_text(json.dumps({"pid": 999999, "started_at": "2026-01-01T00:00:00"}), encoding="utf-8")
    res_ok, code_ok = run_su53_agent(cfg, rfc_client=_make_client(FakeRfcConnection(), monkeypatch))
    assert code_ok == EXIT_SUCCESS
    assert res_ok["resumo_executivo"]["estado_final"] == ESTADO_SUCESSO
    assert not cfg.lock_path.exists()


def test_safety_guard_bloqueia_qualquer_escrita_no_sap():
    guard = make_su53_readonly_guard()

    # Funções de leitura permitidas
    guard.assert_function_allowed("RFC_PING")
    guard.assert_function_allowed("SUSR_USER_SU53_READ")
    guard.assert_function_allowed("BAPI_USER_GET_DETAIL")
    guard.assert_function_allowed("RFC_READ_TABLE")
    guard.assert_table_allowed("AGR_1251")

    # Funções de escrita / alteração estritamente bloqueadas
    for forbidden_fn in (
        "PRGN_RFC_CREATE_ACTIVITY_GROUP",
        "PRGN_RFC_ADD_TRANSACTION",
        "TH_CHANGE_PARAMETER",
        "BAPI_USER_CHANGE",
        "BAPI_TRANSACTION_COMMIT",
        "BPC_DELETE_SINGLE_ROLE",
    ):
        with pytest.raises(PermissionError):
            guard.assert_function_allowed(forbidden_fn)

    # Tabelas fora da whitelist bloqueadas
    with pytest.raises(PermissionError):
        guard.assert_table_allowed("USR02")


def test_chave_de_historico_nao_depende_apenas_de_usuario_ou_objeto():
    base = {
        "sistema": "PRD",
        "mandante": "400",
        "departamento": "Finance",
        "usuario": "U_FIN1",
        "objeto": "F_BKPF_BUK",
        "transacao": "FB03",
        "programa": "SAPMF05L",
        "rc": 4,
        "campos": [{"campo": "ACTVT", "valor": "03"}, {"campo": "BUKRS", "valor": "1000"}],
    }
    diff_val = dict(base, campos=[{"campo": "ACTVT", "valor": "03"}, {"campo": "BUKRS", "valor": "2000"}])
    diff_order = dict(base, campos=[{"campo": "BUKRS", "valor": "1000"}, {"campo": "ACTVT", "valor": "03"}])

    assert build_finding_key(base) != build_finding_key(diff_val)
    assert build_finding_key(base) == build_finding_key(diff_order)


def test_sanitize_message_remove_credenciais():
    raw = "Erro logon passwd=Segredo123 token=ABCXYZ"
    cleaned = sanitize_message(raw, secrets=("Segredo123",))
    assert "Segredo123" not in cleaned
    assert "ABCXYZ" not in cleaned


def test_cli_sem_input_e_json_stdout(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr("builtins.input", lambda *_a: (_ for _ in ()).throw(AssertionError("input() proibido")))
    excel = _create_excel(
        tmp_path / "perfis.xlsx",
        ["IT"],
        {"IT": [("U_IT1", "Tech User")]},
    )

    fake_conn = FakeRfcConnection()
    client = _make_client(fake_conn, monkeypatch)
    monkeypatch.setattr(
        "sap_rfc.su53_agent_cli.run_su53_agent",
        lambda cfg, logger=None: run_su53_agent(cfg, rfc_client=client, logger=logger),
    )

    rc = cli_main([
        "--excel", str(excel),
        "--output-dir", str(tmp_path / "out"),
        "--history-db", str(tmp_path / "hist.sqlite3"),
        "--lock-file", str(tmp_path / "agent.lock"),
        "--json-stdout",
    ])
    assert rc == EXIT_SUCCESS
    payload = json.loads(capsys.readouterr().out)
    assert payload["resumo_executivo"]["estado_final"] == ESTADO_SUCESSO
    assert payload["configuracao"]["sistema"] == "PRD"


def test_janela_temporal_sobreposta_captura_mudanca_de_dia(tmp_path, monkeypatch):
    excel = _create_excel(
        tmp_path / "perfis.xlsx",
        ["Finance"],
        {"Finance": [("U_FIN1", "Maria Finance")]},
    )
    cfg = _make_config(tmp_path, excel)
    now_utc = datetime(2026, 12, 8, 0, 5, 0, tzinfo=timezone.utc)
    ts_ontem_2355 = Decimal("20261207235500")  # 10 min antes -> dentro das 24h
    ts_antigo_30h = Decimal("20261206180000")  # 30h antes -> fora das 24h

    conn = FakeRfcConnection(
        su53_by_user={
            "U_FIN1": [
                {
                    "RC": 4,
                    "TIMESTAMP": ts_ontem_2355,
                    "INSTANCE": "sjsaps4happ01_S4P_00",
                    "OBJCT": "S_TCODE",
                    "ABAPPROG": "SAPMF05L",
                    "ABAPLINE": 10,
                    "P_TCODE": "FB03",
                    "NAME": "FB03",
                    "FIEL1": "TCD",
                    "VAL01": "FB03",
                },
                {
                    "RC": 4,
                    "TIMESTAMP": ts_antigo_30h,
                    "INSTANCE": "sjsaps4happ01_S4P_00",
                    "OBJCT": "S_TCODE",
                    "ABAPPROG": "SAPMF05L",
                    "ABAPLINE": 10,
                    "P_TCODE": "VA03",
                    "NAME": "VA03",
                    "FIEL1": "TCD",
                    "VAL01": "VA03",
                },
            ]
        }
    )
    client = _make_client(conn, monkeypatch)
    orig_consultar = client.consultar_su53_utilizador
    monkeypatch.setattr(
        client,
        "consultar_su53_utilizador",
        lambda usuario, **kw: orig_consultar(usuario, now_utc=now_utc, **kw),
    )

    res, code = run_su53_agent(cfg, rfc_client=client)
    assert code == EXIT_SUCCESS
    assert len(res["falhas"]) == 1
    assert res["falhas"][0]["transacao"] == "FB03"


def test_agent_summary_sanitizado_e_latest_successful_protegido(tmp_path, monkeypatch):
    excel = _create_excel(
        tmp_path / "perfis.xlsx",
        ["Finance"],
        {"Finance": [("U_FIN1", "Nome Confidencial Colaborador")]},
    )
    cfg = _make_config(tmp_path, excel)
    entry = {
        "RC": 4,
        "TIMESTAMP": _utc_sap_timestamp_today(8, 0, 0),
        "INSTANCE": "sjsaps4happ01_S4P_00",
        "OBJCT": "F_BKPF_BUK",
        "ABAPPROG": "SAPMF05L",
        "ABAPLINE": 50,
        "P_TCODE": "FB03",
        "NAME": "FB03",
        "FIEL1": "BUKRS",
        "VAL01": "9999_SECRETO",
    }

    # 1ª execução: SUCESSO
    res_ok, code_ok = run_su53_agent(
        cfg,
        rfc_client=_make_client(FakeRfcConnection(su53_by_user={"U_FIN1": [entry]}), monkeypatch),
    )
    assert code_ok == EXIT_SUCCESS
    summary_text = json.dumps(res_ok["agent_summary"], ensure_ascii=False)
    assert "Nome Confidencial Colaborador" not in summary_text
    assert "9999_SECRETO" not in summary_text
    assert res_ok["agent_summary"]["alerta_tecnico"] is False
    assert res_ok["agent_summary"]["resumo_por_departamento_novas"][0]["departamento"] == "Finance"
    assert Path(res_ok["artefactos"]["latest_successful_json"]).exists()

    # 2ª execução: FALHA -> latest_result.json reflete FALHA, latest_successful_result.json preserva último sucesso
    res_fail, code_fail = run_su53_agent(
        cfg,
        rfc_client=_make_client(FakeRfcConnection(fail_ping=RuntimeError("VPN offline")), monkeypatch),
    )
    assert code_fail == EXIT_FAILURE
    assert res_fail["agent_summary"]["alerta_tecnico"] is True
    latest_data = json.loads(Path(res_fail["artefactos"]["latest_json"]).read_text(encoding="utf-8"))
    latest_ok_data = json.loads(Path(res_fail["artefactos"]["latest_successful_json"]).read_text(encoding="utf-8"))
    assert latest_data["run_id"] == res_fail["run_id"]
    assert latest_data["resumo_executivo"]["estado_final"] == ESTADO_FALHA
    assert latest_ok_data["run_id"] == res_ok["run_id"]
    assert latest_ok_data["resumo_executivo"]["estado_final"] == ESTADO_SUCESSO
