# Plano: evidências automáticas de Cadeias de Pesquisa

**Objetivo:** preencher os blocos de evidências e informações em falta com o resultado read-only do anexo, TPAMA e T028P ao abrir o modal.

## Tarefa 1 — contrato de apresentação

- Alterar: `tests/test_salsa_agent_routes.py`
- Adicionar teste estático para a função de renderização das evidências OTPM e para a chamada automática após o resumo do anexo.
- Executar o teste e confirmar falha antes da implementação.

## Tarefa 2 — validação e renderização

- Alterar: `web_api/static/js/cockpit.agent.js`
- Criar uma função pequena que converte o resultado existente de `otpm_excel_validate` em listas de evidências e faltas.
- Incluir o anexo como primeira evidência.
- Incluir cada cadeia TPAMA e cada atribuição T028P no bloco correto.
- Tratar `ERRO RFC` e falhas de job como falha técnica, não como ausência.
- Chamar automaticamente a validação depois de obter o resumo XLSX.
- Não chamar Dry-Run nem execução OTPM.

## Tarefa 3 — cache e verificação

- Alterar: `web_api/templates/index.html`
- Incrementar a versão de `cockpit.agent.js`.
- Executar o teste focado, `tests.test_salsa_agent_routes` e `tests/js_smoke.py`.

## Tarefa 4 — publicação PRD

- Criar backup dos ficheiros atuais no servidor.
- Copiar somente `cockpit.agent.js` e `index.html`.
- Reconstruir `sap-script-web`.
- Confirmar asset publicado, container ativo e logs sem erro.
- Abrir o ticket apenas para validação read-only; não acionar criação SAP.
