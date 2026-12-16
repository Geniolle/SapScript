# Skill: SAP Role Remocao e Sincronizacao de Perfis de Utilizador

Esta skill documenta o procedimento operacional e automatizado para auditoria, remocao controlada e sincronizacao de roles (especialmente roles compostas com sobreposicao ou excesso de privilegios) em utilizadores SAP nos ambientes **PRD** e **QAD**.

---

## 1. Contexto e Motivo da Operacao
- **Problema:** Roles compostas genericas (ex.: `Z_BR_TYPE_BP_GERAL`) frequentemente atribuem permissoes excessivas e duplicam atribuicoes diretas (ex.: roles organizacionais `ZORG_BP_*`).
- **Objetivo:** Remover a role composta preservando as roles individuais legitimas e garantindo paridade entre PRD e QAD com confirmacao via Readback BAPI.

---

## 2. Pre-requisitos e Seguranca
1. Credenciais dos ambientes (`SAP_PRD_*` e `SAP_QAD_*`) lidas exclusivamente de `SapScript/.env`.
2. O script deve ser executado no ambiente Python RFC:
   `C:\workspace\SapScript\.venv-rfc\Scripts\python.exe`
3. Regra de Seguranca: **Pre-validacao (Read) -> Confirmacao Explicita do Operador -> Escrita Atomica (BAPI) -> Commit -> Readback Obrigatorio**.

---

## 3. Fluxo Tecnico de Execucao

### A. Diagnostico e Auditoria Inicial
- Ler `BAPI_USER_GET_DETAIL` no PRD e QAD para listar `ACTIVITYGROUPS`.
- Identificar se a role-alvo esta presente e verificar quais outras roles estao atribuidas.

### B. Remocao Atomica por Ambiente (PRD e QAD)
Para cada ambiente (`PRD`, `QAD`):
1. Filtrar a lista de `ACTIVITYGROUPS`, retirando apenas a role designada.
2. Invocar `BAPI_USER_ACTGROUPS_ASSIGN` passando o novo conjunto.
3. Se houver retorno com tipo `E` ou `A`:
   - Executar `BAPI_TRANSACTION_ROLLBACK` e abortar.
4. Se OK:
   - Executar `BAPI_TRANSACTION_COMMIT(WAIT="X")`.
5. **Readback Obrigatorio:**
   - Chamar novamente `BAPI_USER_GET_DETAIL` e validar `assert not contains(role_alvo)`.

---

## 4. Exemplo de Codigo Reutilizavel (Script Template)

```python
from pyrfc import Connection
from sap_rfc._rfc_common import load_project_env, build_connection_params_for
from pathlib import Path

root = Path(r"C:\workspace\SapScript")
load_project_env(root)

def remover_role_utilizador(user: str, role_to_remove: str, ambientes=["PRD", "QAD"]):
    for env in ambientes:
        conn = Connection(**build_connection_params_for(env))
        try:
            # 1. Obter detalhe atual
            res = conn.call("BAPI_USER_GET_DETAIL", USERNAME=user)
            actgroups = res.get("ACTIVITYGROUPS", [])
            novas_roles = [
                {"AGR_NAME": r["AGR_NAME"], "FROM_DAT": r.get("FROM_DAT", ""), "TO_DAT": r.get("TO_DAT", "")}
                for r in actgroups if r["AGR_NAME"].strip().upper() != role_to_remove.upper()
            ]
            
            # 2. Atribuir novo conjunto
            res_bapi = conn.call("BAPI_USER_ACTGROUPS_ASSIGN", USERNAME=user, ACTIVITYGROUPS=novas_roles)
            erros = [m for m in res_bapi.get("RETURN", []) if m.get("TYPE") in ("E", "A")]
            if erros:
                conn.call("BAPI_TRANSACTION_ROLLBACK")
                raise RuntimeError(f"Erro BAPI {env}: {erros}")
                
            conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
            
            # 3. Readback
            rb = conn.call("BAPI_USER_GET_DETAIL", USERNAME=user)
            assert not any(r["AGR_NAME"].strip().upper() == role_to_remove.upper() for r in rb.get("ACTIVITYGROUPS", []))
            print(f"[{env}] Role {role_to_remove} removida do utilizador {user} com sucesso!")
        finally:
            conn.close()
```
