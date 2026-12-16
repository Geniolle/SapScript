# Layout padrão — análise SU53

Formato para cada análise de erros de autorização (SU53) por departamento ou utilizador.

## Cabeçalho

```
Departamento: <nome> | Ambiente: <PRD|QAS> | Data: <dd.mm.aaaa>
Utilizadores analisados: <n> | Com erros: <n> | Sem erros: <n> | Falhas RFC: <n>
```

## Por utilizador (só com erros)

```
<USER> – <Nome> (<n> registos hoje)
  Erros:
    - <OBJETO> <campos/valores> × <n>
    - <OBJETO> <campos/valores> × <n>
  Função sugerida: <Z_ROLE> (<Folha>, linha <n>) | Descrição: <texto>
```

Regras:
- Erros por utilizador, sem comentários nem explicações.
- Uma linha por combinação objeto + campos/valores, com contagem.
- `S_TCODE`: indicar `TCD=<transação>`.
- `S_APPL_LOG`, `S_ADMI_FCD` e similares: indicar campos completos.
- Função sugerida: a Função Z_ da folha `Proposta` (ou `Single Roles (S4H)` / `PFCG_CREATE`) que contém a transação ou objeto. Se não houver, escrever `Sem função no catálogo`.
- Dados sempre do dia da análise, salvo indicação em contrário.
- **Regra obrigatória de segurança (EWA S4P 11.2.5.2.1 — `S_TABU_DIS` / `S_TABU_NAM`)**:
  - **NUNCA** sugerir funções `Z_*_TABLE_VIEW` (ex.: `Z_SALES_TABLE_VIEW`, `Z_ACCOUNT_TABLE_VIEW`, `Z_ARTICLE_TABLE_VIEW`, `Z_PURCHASE_TABLE_VIEW`) para `S_TABU_DIS` ou `S_TABU_NAM`, nem `S_TABU_DIS` com `DICBERCLS=*` ou `ACTVT=*/02` em `Z_BASIS_BASE`.
  - Sempre que surgirem `S_TABU_DIS` ou `S_TABU_NAM`, sinalizar bloqueio de segurança e indicar explicitamente: **`Atribuição apenas manual pela equipa de autorizações SAP (EWA S4P 11.2.5.2.1)`**.
