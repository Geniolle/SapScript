# Instruções persistentes do projeto

## Comando de encerramento "Perfeito"

Quando o utilizador disser **"Perfeito"** como confirmação de que o trabalho atual foi concluído:

1. Atualizar a documentação ou memória relevante do projeto com as decisões, resultados e validações do trabalho concluído.
2. Rever as alterações pendentes e não incluir ficheiros com segredos, credenciais ou artefactos locais.
3. Executar as verificações técnicas proporcionais às alterações.
4. Criar um commit descritivo e publicar a branch atual no remoto GitHub configurado.
5. Informar o utilizador sobre os ficheiros atualizados, verificações executadas, commit e branch publicados.

Não interpretar a palavra dentro de uma citação, exemplo ou pergunta como ordem de publicação. A regra aplica-se quando ela for usada pelo utilizador como aprovação/encerramento do trabalho.

## Credenciais e Acesso SAP

As credenciais e conexões SAP para todos os ambientes estão configuradas no ficheiro .env deste projeto (SapScript/.env):
- SAP_PRD_*: Produção
- SAP_CUA_*: Central User Administration
- SAP_QAD_*: Qualidade / Testes
- SAP_DEV_*: Desenvolvimento
- SAP_R3_*: R/3
- SAP_BW_*: Business Warehouse (suporte SNC/Load Balancing)

Em qualquer pedido para aceder ao SAP em qualquer mandante/ambiente, usar diretamente as credenciais do .env sem perguntar ao utilizador onde estão localizadas as credenciais.

## Segurança SAP

As validações SAP devem ser feitas em modo somente leitura. Nunca alterar funções, atribuições, utilizadores ou outros dados SAP sem um pedido explícito e específico do utilizador.

### Proibição Obrigatória — `S_TABU_DIS` e `S_TABU_NAM` (Compliance EWA S4P 11.2.5.2.1)

- **NUNCA** atribuir, sugerir ou gerar em Excel (`PFCG_AUTHORITY`, `OBJETOS ATUALIZADOS`, `CUA_ADICIONAR`) os objetos **`S_TABU_DIS`** ou **`S_TABU_NAM`** em funções com o padrão **`Z_*_TABLE_VIEW`** (ex.: `Z_SALES_TABLE_VIEW`, `Z_ACCOUNT_TABLE_VIEW`, `Z_ARTICLE_TABLE_VIEW`, `Z_PURCHASE_TABLE_VIEW`).
- **NUNCA** atribuir **`S_TABU_DIS`** com `DICBERCLS = *` ou `ACTVT = *`/`02` em funções base/genéricas do projeto (ex.: `Z_BASIS_BASE`).
- Se uma análise ou erro SU53 envolver `S_TABU_DIS` ou `S_TABU_NAM` (especialmente apontando `Z_*_TABLE_VIEW`), bloquear a recomendação/automação, sinalizar a violação da regra EWA S4P 11.2.5.2.1 e indicar que **só podem ser atribuídos manualmente pela equipa de autorizações SAP**.

## Posição da janela SAP GUI

Sempre que uma sessão SAP GUI for aberta ou trazida para primeiro plano, restaurar a
janela e posicioná-la na metade esquerda do ecrã, salvo indicação diferente do utilizador.

## Pré-requisito Obrigatório para SAP GUI (Parâmetro RZ11 `sapgui/user_scripting`)

Antes de realizar qualquer operação ou abertura via **SAP GUI**:

1. Validar primeiro via **RFC** se o parâmetro de perfil RZ11 **`sapgui/user_scripting`** está ativo (`TRUE`) no ambiente-alvo (ex.: `sap_rfc.sap_gui_scripting_cli --environment <ENV>`).
2. Se não estiver ativo, ativá-lo via **RFC** e confirmar que a alteração foi gravada com sucesso.
3. Só depois da alteração confirmada/gravada, tentar abrir ou conectar à sessão via **SAP GUI** (usando `sap_session.py` e as credenciais do `.env`).

## Consulta de Processos em Estrutura.md

Antes de pesquisar a implementação de um processo no repositório:

1. Consultar primeiro `Estrutura.md` (na raiz do projeto `SapScript`).
2. Procurar o processo funcional solicitado.
3. Se existir, utilizar os caminhos, ficheiros e funções documentados como ponto inicial.
4. Confirmar essas referências no código atual.
5. Fazer pesquisa global apenas se o processo não estiver documentado, a referência estiver desatualizada ou forem necessárias dependências adicionais.
6. Não assumir que `Estrutura.md` contém todo o projeto: o documento é incremental.

O fluxo de trabalho esperado é:
`Pedido do utilizador → Estrutura.md → processo → ficheiros/funções → validação no código → análise`

## Regra "atualizar Estrutura.md"

Sempre que o utilizador solicitar **"atualiza o Estrutura.md"**, interpretar como:

1. Identificar o processo em que estamos atualmente a trabalhar.
2. Analisar a implementação REAL e atual desse processo no repositório.
3. Localizar frontend, API, worker/orquestração, serviços, SAP/RFC, scripts e testes relevantes.
4. Comparar com o que já existe em `Estrutura.md`.
5. Atualizar somente a área correspondente.
6. Adicionar caminhos/funções novos.
7. Corrigir referências alteradas.
8. Remover referências obsoletas daquela área.
9. Preservar integralmente as restantes áreas já documentadas.
10. Não tentar mapear processos não relacionados apenas para completar o documento.

`Estrutura.md` deve permanecer um índice técnico conciso e navegável, e não transformar-se numa documentação extensa da implementação.

## Extração de Dados SAP & Ficheiros Temporários

1. **Filtragem Local de Estruturas (`INTTAB`):** Em scripts de extração de tabelas via RFC (ex.: `RFC_READ_TABLE`), filtrar sempre por `TABCLASS = 'TRANSP'`, ignorando estruturas de memória (`INTTAB`) localmente. Elas não contêm registos persistidos e a sua tentativa de leitura gera falsos erros nos inventários.
2. **Isolamento de Artefactos Temporários (`output/.tmp/`):** Leituras temporárias, logs brutos e varreduras de teste devem ser guardados dentro de diretórios temporários (ex.: `SapScript/output/.tmp/` ou `tests/.tmp/`), evitando acumular ficheiros não estruturados na raiz.
3. **Garantia de Segurança SAP:** Qualquer eliminação ou limpeza é estritamente LOCAL nos inventários/manifestos da máquina. Nunca executar alterações ou eliminações no ambiente SAP.

## Padrão de Design e Layout de Cards no Agente Salsa IT

Todo e qualquer cartão de resultado gerado no chat do Agente Salsa IT (`sap_script_web_cockpit_v2`) deve seguir estritamente a configuração compacta e harmoniosa:

1. **Largura Contida (`wide: false`):**
   - Mensagens de resultado não devem usar `wide: true` por padrão. Devem manter largura contida (`max-width: 580px; width: 100%;` ou a restrição da bolha `max-width: min(78%, 720px);`), eliminando esticamento desproporcional e vãos vazios.
2. **Estrutura Visual Padrão (`.asi-pfcg-result-card`):**
   - Chamar sempre `asiEnsurePfcgResultStyles()`.
   - **Cabeçalho Unificado:** Usar `.asi-pfcg-result-heading-row` contendo o título em `.asi-pfcg-result-heading` e o status em `.asi-pfcg-result-pill`, lado a lado na mesma linha sem quebras de linha ou margens soltas de `<h4>`.
   - **Subtítulo/Nota:** Usar `.asi-pfcg-result-note` com espaçamento vertical mínimo (`margin: 4px 0 6px 0;`).
   - **Grelha de Metadados:** Dispor dados-chave em grelhas com `.asi-pfcg-result-grid` e `asiBuildPfcgResultField` (ex.: 2 a 3 colunas compactas).
   - **Blocos de Detalhes:** Transações, objetos ou listas devem ser apresentados em caixas compactas estilizadas (bordas suaves, fundo translúcido, tipografia contida), sem tags soltas com margens padrão de navegador.
3. **Cache-Busting Obrigatório em Mudanças Frontend:**
   - Sempre que `cockpit.agent.js`, `cockpit.core.js` ou `styles.css` forem alterados, atualizar a query string de versão em `web_api/templates/index.html` (ex.: `?v=...`) e reiniciar o container Docker (`docker restart sap-script-web`).


