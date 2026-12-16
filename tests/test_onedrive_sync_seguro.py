# -*- coding: utf-8 -*-
from __future__ import annotations

import importlib.util
from pathlib import Path
import openpyxl


def _carregar_projeto_perfil():
    script_path = Path(__file__).resolve().parents[1] / "Processos" / "Projeto Autorizações" / "Projeto Perfil.py"
    spec = importlib.util.spec_from_file_location("projeto_perfil_sync_mod", str(script_path))
    mod = importlib.util.module_from_spec(spec)
    assert spec and spec.loader
    spec.loader.exec_module(mod)
    return mod


def _criar_xlsx_valido(path: Path, marcador: str = "v1") -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CONTROLO"
    ws.append(["DEPARTAMENTO", "STATUS", "TIMESTAMP"])
    ws.append(["Digital", marcador, "2026-12-15 10:00:00"])
    wb.create_sheet("Proposta").append(["Role", "Tcode"])
    wb.create_sheet("Proposta Ativa").append(["User", "Status"])
    wb.save(path)


def test_download_e_publicacao_segura_com_baseline_e_conflito(tmp_path):
    mod = _carregar_projeto_perfil()
    rede = tmp_path / "onedrive" / "S4H_Perfis de autorização_v1.xlsx"
    local = tmp_path / "local" / "S4H_Perfis de autorização_v1.xlsx"
    estado = tmp_path / "state.json"
    rede.parent.mkdir(parents=True)
    local.parent.mkdir(parents=True)

    _criar_xlsx_valido(rede, "rede_v1")
    _criar_xlsx_valido(local, "local_antigo")

    # 1. Download seguro: copia rede -> local e grava baseline SHA-256
    ok_dl, err_dl = mod.atualizar_excel_local_do_onedrive_seguro(
        caminho_destino=str(local),
        caminho_origem_onedrive=str(rede),
        caminho_estado=str(estado),
    )
    assert ok_dl is True, err_dl
    assert estado.is_file()
    assert mod.calcular_sha256_ficheiro(str(local)) == mod.calcular_sha256_ficheiro(str(rede))

    # 2. Publicação quando idêntico é no-op
    ok_noop, msg_noop = mod.publicar_excel_local_para_onedrive_seguro(
        caminho_local=str(local),
        caminho_destino_onedrive=str(rede),
        caminho_estado=str(estado),
    )
    assert ok_noop is True
    assert "idêntico" in msg_noop

    # 3. Alterar localmente e publicar com sucesso
    _criar_xlsx_valido(local, "local_v2")
    ok_pub, msg_pub = mod.publicar_excel_local_para_onedrive_seguro(
        caminho_local=str(local),
        caminho_destino_onedrive=str(rede),
        caminho_estado=str(estado),
    )
    assert ok_pub is True, msg_pub
    assert mod.calcular_sha256_ficheiro(str(rede)) == mod.calcular_sha256_ficheiro(str(local))

    # 4. Simular edição concorrente na rede -> publicação DEVE abortar com CONFLITO_ONEDRIVE
    _criar_xlsx_valido(rede, "colega_v3")
    _criar_xlsx_valido(local, "meu_v3")
    ok_conf, msg_conf = mod.publicar_excel_local_para_onedrive_seguro(
        caminho_local=str(local),
        caminho_destino_onedrive=str(rede),
        caminho_estado=str(estado),
    )
    assert ok_conf is False
    assert "CONFLITO_ONEDRIVE" in msg_conf


def test_publicacao_aborta_com_lock_ou_ficheiro_corrompido(tmp_path):
    mod = _carregar_projeto_perfil()
    rede = tmp_path / "onedrive" / "S4H_Perfis de autorização_v1.xlsx"
    local = tmp_path / "local" / "S4H_Perfis de autorização_v1.xlsx"
    estado = tmp_path / "state.json"
    rede.parent.mkdir(parents=True)
    local.parent.mkdir(parents=True)

    _criar_xlsx_valido(rede, "rede_v1")
    ok_dl, _ = mod.atualizar_excel_local_do_onedrive_seguro(
        caminho_destino=str(local),
        caminho_origem_onedrive=str(rede),
        caminho_estado=str(estado),
    )
    assert ok_dl is True

    # 1. Ficheiro local corrompido (não é ZIP) -> aborta
    local.write_bytes(b"nao-e-um-zip-valido")
    ok_bad, msg_bad = mod.publicar_excel_local_para_onedrive_seguro(
        caminho_local=str(local),
        caminho_destino_onedrive=str(rede),
        caminho_estado=str(estado),
    )
    assert ok_bad is False
    assert "inválido" in msg_bad.lower() or "zip" in msg_bad.lower()

    # 2. Ficheiro local válido, mas com lock '~$...' na pasta da rede -> aborta
    _criar_xlsx_valido(local, "local_v2")
    lock_file = rede.parent / f"~${rede.name}"
    lock_file.write_text("lock", encoding="utf-8")
    ok_lock, msg_lock = mod.publicar_excel_local_para_onedrive_seguro(
        caminho_local=str(local),
        caminho_destino_onedrive=str(rede),
        caminho_estado=str(estado),
    )
    assert ok_lock is False
    assert "lock" in msg_lock.lower() or "aberto" in msg_lock.lower()
