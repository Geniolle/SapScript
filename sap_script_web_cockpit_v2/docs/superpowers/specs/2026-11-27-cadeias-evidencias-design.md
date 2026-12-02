# Evidências automáticas de Cadeias de Pesquisa

## Intenção

Ao abrir o modal de um ticket do processo **FI Extracto Cadeias de Pesquisa**, validar automaticamente e em modo somente leitura o anexo XLSX, a existência das cadeias na TPAMA e as respetivas atribuições na T028P. O resultado deve substituir as mensagens genéricas dos blocos “Evidências Identificadas” e “Informações em Falta”.

## Comportamento

- O resumo do anexo continua a ser obtido pelo job `ticket_attachment_summary`.
- Depois de obter exatamente um XLSX válido, o frontend inicia o job existente `otpm_excel_validate` no ambiente DEV.
- Enquanto a validação decorre, os blocos indicam que a verificação SAP está em curso.
- Evidências positivas são apresentadas individualmente:
  - anexo XLSX identificado;
  - cada cadeia existente na TPAMA;
  - cada atribuição existente na T028P.
- Ausências são apresentadas individualmente em “Informações em Falta”:
  - anexo inexistente ou inválido;
  - cadeia inexistente na TPAMA;
  - atribuição Empresa/Banco inexistente na T028P.
- Falhas do worker ou RFC são apresentadas como falha de validação, nunca como inexistência do dado.
- A validação é read-only. Não executa Dry-Run nem criação OTPM.
- O botão “Criar Cadeia de Pesquisa” mantém o fluxo atual e a confirmação antes de qualquer escrita.

## Abordagens consideradas

- **Validação automática ao abrir o modal — escolhida:** reutiliza os endpoints e jobs existentes e mostra o estado atual do SAP.
- **Persistir o resultado na análise do ticket — rejeitada:** aumentaria o backend e poderia apresentar evidência desatualizada.

## Limites

- Aplica-se somente ao processo FI Extracto Cadeias de Pesquisa.
- O resultado é transitório e é recalculado quando o modal é aberto.
- Nenhuma alteração de esquema, dependência ou credencial.

## Verificação

- Teste do contrato de renderização das três categorias de evidência.
- Teste de ausências parciais e falha técnica.
- Bateria `tests.test_salsa_agent_routes` e `tests/js_smoke.py`.
- Em PRD, confirmar a versão do asset, container ativo e resposta dos endpoints sem executar criação SAP.
