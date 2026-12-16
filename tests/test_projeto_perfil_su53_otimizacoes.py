# -*- coding: utf-8 -*-
from __future__ import annotations

from datetime import datetime, timezone
from decimal import Decimal
import openpyxl

from sap_rfc import projeto_perfil_cli, projeto_perfil_service


def _criar_excel_su53(path):
    wb = openpyxl.Workbook()
    ws_c = wb.active
    ws_c.title = "CONTROLO"
    ws_c.append(["DEPARTAMENTO", "STATUS", "TIMESTAMP"])
    ws_c.append(["Purchase & Services", "PROCESSADO", "2026-09-17 18:46:23"])
    ws_c.append(["Digital", "PROCESSADO", "2026-09-16 19:45:45"])

    ws_pa = wb.create_sheet("Proposta Ativa")
    ws_pa.append(["User", "Status", "Nome", "ColD", "Departamento", "ColF", "Dept2"])
    ws_pa.append(["S105", "ATIVO", "Mario Salgado", "", "Purchase & Services", "", "Purchase & Services"])
    ws_pa.append(["S200", "ATIVO", "Sem Erros", "", "Digital", "", "Digital"])
    ws_pa.append(["S300", "ATIVO", "Outro User", "", "Digital", "", "Digital"])
    wb.save(path)


def test_calcular_iv_from_hoje_utc_retorna_meia_noite_local_em_utc():
    mod_su53 = projeto_perfil_service.get_pesquisa_su53_module()
    iv_from = mod_su53.calcular_iv_from_hoje_utc()
    assert isinstance(iv_from, Decimal)
    s = str(iv_from)
    assert len(s) == 14 and s.isdigit()
    esperado = (
        datetime.now()
        .astimezone()
        .replace(hour=0, minute=0, second=0, microsecond=0)
        .astimezone(timezone.utc)
        .strftime("%Y%m%d%H%M%S")
    )
    assert s == esperado


def test_diagnostico_su53_todos_apenas_erros_e_governanca(monkeypatch, tmp_path):
    excel_path = tmp_path / "perfis.xlsx"
    _criar_excel_su53(excel_path)

    mod_su53 = projeto_perfil_service.get_pesquisa_su53_module()
    hoje_utc = datetime.now(timezone.utc).strftime("%Y%m%d%H%M%S")

    class FakeConn:
        closed = False

        def call(self, fn_name, **kwargs):
            assert fn_name == "SUSR_USER_SU53_READ"
            assert kwargs["IV_FROM"] > Decimal("0")
            uid = kwargs["IV_BNAME"]
            if uid == "S105":
                return {
                    "ET_USR07_EXT": [
                        {
                            "RC": 12,
                            "TIMESTAMP": Decimal(hoje_utc),
                            "INSTANCE": "PRD01",
                            "OBJCT": "M_EINK_FRG",
                            "ABAPPROG": "LMERELCI2",
                            "ABAPLINE": 681,
                            "FIEL1": "FRGGR",
                            "VAL01": "JO",
                            "OTEXT": "Release Code",
                        }
                    ]
                }
            if uid == "S300":
                return {
                    "ET_USR07_EXT": [
                        {
                            "RC": 12,
                            "TIMESTAMP": Decimal(hoje_utc),
                            "INSTANCE": "PRD01",
                            "OBJCT": "S_BTCH_TMP",
                            "ABAPPROG": "CL_BTCH",
                            "ABAPLINE": 9,
                            "FIEL1": "ACTVT",
                            "VAL01": "63",
                            "OTEXT": "Job templates",
                        }
                    ]
                }
            return {"ET_USR07_EXT": []}

        def close(self):
            self.closed = True

    monkeypatch.setattr("pyrfc.Connection", lambda **_kw: FakeConn())
    monkeypatch.setattr("sap_rfc._rfc_common.load_project_env", lambda *_a, **_kw: None)
    monkeypatch.setattr("sap_rfc._rfc_common.build_connection_params_for", lambda _env: {"ashost": "mock"})
    # Garantir que Projeto Perfil.py não precisa ser carregado no caminho rápido
    monkeypatch.setattr(
        projeto_perfil_service,
        "get_projeto_perfil_module",
        lambda: (_ for _ in ()).throw(AssertionError("não deve carregar Projeto Perfil.py no caminho rápido")),
    )

    res = projeto_perfil_service.diagnostico_su53(
        departamento="TODOS",
        target_env="PRD",
        caminho_excel=str(excel_path),
        apenas_erros=True,
    )

    assert res["ok"] is True
    assert res["total_usuarios"] == 3
    assert res["total_usuarios_com_erros"] == 2
    assert len(res["usuarios_resumo"]) == 2
    assert all(u["total_erros"] > 0 for u in res["usuarios_resumo"])
    assert "transacoes_bloqueadas" not in res
    assert "objetos_em_falta" not in res

    by_obj = {o["objeto"]: o for o in res["objetos"]}
    assert by_obj["M_EINK_FRG"]["bloqueado_governanca"] is True
    assert by_obj["M_EINK_FRG"]["motivo_governanca"]
    assert by_obj["S_BTCH_TMP"]["bloqueado_governanca"] is False
    assert by_obj["S_BTCH_TMP"]["motivo_governanca"] is None


def test_cli_su53_default_todos_e_apenas_erros(monkeypatch):
    capturado = {}

    def fake_diag(**kwargs):
        capturado.update(kwargs)
        return {"ok": True}

    monkeypatch.setattr(projeto_perfil_cli, "diagnostico_su53", fake_diag)
    rc = projeto_perfil_cli.run_cli(["--action", "su53", "--env", "PRD", "--apenas-erros"])
    assert rc == 0
    assert capturado["departamento"] == "TODOS"
    assert capturado["apenas_erros"] is True
    assert capturado["target_env"] == "PRD"
