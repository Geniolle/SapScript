# Pedido SAP Basis (Documento A) — Criação de Utilizadores Técnicos Dedicados e Proteção RFC

## 1. Contexto e Objetivo

Durante a validação técnica em **SAP S/4HANA (`SAP_BASIS 758 SP02`, `S4CORE 108 SP02`)**, comprovou-se empiricamente que o endpoint ADT `POST /sap/bc/adt/debugger/breakpoints` com `syncScope mode="full"` e `debuggingMode="user"` sobrescreve **todos os breakpoints externos do utilizador (`requestUser`)**, independentemente de `terminalId` ou `ideId`.

Para garantir isolamento total face aos consultores humanos em Eclipse ADT e SAP GUI, a arquitetura aprovada (**Arquitetura A**) exige **utilizadores técnicos SAP dedicados e exclusivos** para o SAP AI Debugger em **DEV** e **QAD** (sendo **PRD** permanentemente bloqueado para debugging ativo).

---

## 2. Contas Técnicas Solicitadas

| Ambiente | SID | Mandante | Utilizador Técnico | Tipo de Conta (`SU01`) | Finalidade |
| --- | --- | --- | --- | --- | --- |
| Desenvolvimento | `S4D` | `100` | `Z_AIDBG_DEV` | `SYSTEM` ou `SERVICE` (avaliar suporte ADT/Debugger em `758`) | Leitura ABAP/RFC e debugging controlado em DEV |
| Qualidade | `S4Q` | `100` | `Z_AIDBG_QAD` | `SYSTEM` ou `SERVICE` | Leitura ABAP/RFC e debugging controlado em QAD mediante aprovação humana Ed25519 |
| Produção | `S4P` | `100` | *(Nenhuma conta de debug)* | — | **Debugging ativo permanentemente proibido em PRD** |

> **Regras de governação:**
> - Contas exclusivas do **SAP Debug Execution Gateway** (nunca partilhadas com utilizadores humanos nem expostas ao processo do agente IA).
> - Sem perfis `SAP_ALL`, `SAP_NEW` nem permissões de alteração de código, transporte ou contabilização financeira.

---

## 3. Autorizações Mínimas Propostas (`SAP_BASIS 758`) — Princípio do Menor Privilégio

> [!IMPORTANT]
> As autorizações abaixo constituem uma proposta técnica baseada no princípio do menor privilégio para `SAP_BASIS 758` e **devem ser validadas e ajustadas pela equipa SAP Basis / Segurança** (incluindo trace `STAUTHTRACE` em DEV) antes da promoção a QAD.

### 3.1. `S_ADT_RES` (Acesso a Recursos REST ADT)
- Permitir exclusivamente os prefixos necessários à descoberta, leitura de código e debugging:
  - `/sap/bc/adt/discovery`
  - `/sap/bc/adt/programs/*`
  - `/sap/bc/adt/functions/*`
  - `/sap/bc/adt/oo/*`
  - `/sap/bc/adt/debugger/*`
- Negar recursos de edição/ativação/transporte (`/sap/bc/adt/cts/*`, `POST/PUT` em repositórios de código).

### 3.2. `S_DEVELOP` (Leitura de Código e Debugging — Sem Alteração)
- `DEVCLASS`: `*` (ou pacotes `Z*` / financeiros aprovados)
- `OBJTYPE`: `PROG`, `FUGR`, `FUNC`, `CLAS`, `INTF`, `INCL`, `DEBUG`
- `OBJNAME`: `*` (restringir se política interna exigir escopo por namespace)
- `P_GROUP`: `*`
- `ACTVT`:
  - `03` (Display — leitura de código e inspeção de variáveis em runtime)
  - **NÃO atribuir `01` (Create), `02` (Change — proibir alteração de valores de variáveis no debugger!), `06` (Delete), `07` (Activate).**

### 3.3. `S_DEBUG` (Controlo de Sessões de Debugging — se aplicável no perfil Basis 758)
- Avaliar com a equipa Basis a segregação entre `S_DEVELOP (OBJTYPE=DEBUG, ACTVT=03)` e objetos complementares de debugging externo em `SAP_BASIS 758`, garantindo:
  - Permissão para criar breakpoints externos e efetuar attach/step/inspeção **apenas para o próprio utilizador técnico (`Z_AIDBG_*`)**.
  - **Proibição estrita** de alterar valores de variáveis em memória (`Replace` / `Change` / `ACTVT=02`), saltar instruções (`Goto Statement`) ou anexar sessões de terceiros.

### 3.4. `S_RFC` (Consultas Diagnósticas Somente Leitura)
- `RFC_TYPE`: `FUGR` / `FUNC`
- `ACTVT`: `16` (Execute)
- Restringir exclusivamente aos módulos de leitura/diagnóstico utilizados:
  - `RFC_SYSTEM_INFO`
  - `RFC_READ_TABLE` (ou alternativa corporativa aprovada `BBP_RFC_READ_TABLE` / wrapper `Z*` de leitura)
  - `ICM_GET_INFO` / leitura de portas ICM
  - `SUSR_USER_AUTH_FOR_OBJ_GET` (verificação das próprias autorizações)
  - `STFC_CONNECTION` (exclusivamente em DEV/QAD para testes controlados de conectividade)
- **Negar** todas as BAPIs de contabilização (`BAPI_ACC_*`, `BAPI_GOODSMVT_*`, etc.) e funções de alteração de utilizadores/perfis.

### 3.5. `S_TABU_NAM` / `S_TABU_DIS` (Leitura de Tabelas de Diagnóstico)
- Restringir estritamente a tabelas de diagnóstico somente leitura (`ACTVT=03`): `TADIR`, `T100`, `BALHDR`, `SNAP`, `TBTCO`, `USR02` (apenas cabeçalho/estado).

---

## 4. Avaliação de Proteção da Comunicação RFC (SNC)

Atualmente, no ambiente de desenvolvimento local, a ligação RFC para `S4D` e `S4Q` não tem **SNC (`Secure Network Communications`)** configurado (`SNC_MODE=0`), enquanto o ambiente BW já suporta SNC no projeto.

**Recomendações para SAP Basis:**
1. Avaliar ativação de **SNC** (`SAP_DEV_SNC_MODE=1`, `SAP_QAD_SNC_MODE=1`, `SNC_PARTNERNAME`, `SNC_QOP=3` — privacidade + integridade) nas ligações RFC do **Execution Gateway** para `S4D` e `S4Q`, utilizando CommonCryptoLib (`sapcrypto.dll`).
2. Caso SNC não seja ativado de imediato em DEV/QAD, restringir o tráfego RFC à VLAN/sub-rede interna autorizada entre o host do Execution Gateway e os servidores SAP (`172.19.66.4` / `172.19.66.22`), documentando o risco residual.
3. Complementar com o **Documento B** ([SAP_BASIS_HTTPS_ADT_GUIDE.md](file:///C:/workspace/SapScript/docs/SAP_BASIS_HTTPS_ADT_GUIDE.md)) para ativação de TLS/HTTPS com certificado CA interna e SAN obrigatório no `STRUST` para o canal ADT.
