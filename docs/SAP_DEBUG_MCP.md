# SAP ABAP Debugger & Diagnostics MCP (`sap_debug`)

Documentação técnica da infraestrutura modular de diagnóstico SAP, cliente ADT, cliente de ABAP Debugger e servidor **Model Context Protocol (MCP)** integrada no projeto `SapScript`.

---

## 1. Arquitetura da Solução

```text
Agentes de IA (Codex / Claude Code / Google Antigravity)
        │  JSON-RPC 2.0 over stdio (MCP)
        ▼
sap_debug/mcp_server.py (24 ferramentas MCP + validação de schema)
        │
        ├──► sap_debug/security.py      (SapSecurityGuard: deny-by-default, PRD/QAD/DEV, --dry-run, masking)
        ├──► sap_debug/audit.py         (SapAuditLogger: output/sap_debug_audit.jsonl)
        ├──► sap_debug/diagnostic_engine.py + source_analyzer.py (relatórios MD/JSON + análise ABAP)
        │
        ├──► sap_debug/rfc_adapter.py   ──► sap_rfc/_rfc_common.py + sap_agent/safety.py (PyRFC read-only)
        └──► sap_debug/adt_client.py    ──► sap_debug/debugger_client.py (HTTP/HTTPS ADT REST API)
```

### Princípios de desenho
- **Zero dependências externas adicionais:** utiliza apenas Python 3.12 stdlib (`urllib.request`, `http.cookiejar`, `ssl`, `xml.etree.ElementTree`, `json`) + pacotes já presentes no `.venv` (`pyrfc`, `python-dotenv`, `pytest`).
- **Independência de fornecedor de IA:** interface MCP padrão (`stdio` JSON-RPC 2.0).
- **Preservação total do projeto existente:** nenhum ficheiro funcional existente de `sap_rfc/`, `sap_agent/`, `Processos/` ou `sap_script_web_cockpit_v2/` foi alterado.

---

## 2. Pré-requisitos SAP (Comprovados em `S4D` e `S4Q`)

| Componente | Validado em DEV (`S4D`) | Validado em QAD (`S4Q`) |
| :--- | :--- | :--- |
| **SAP_BASIS** | `758 SP02` | `758 SP02` |
| **S4CORE** | `108 SP02` (S/4HANA 2023) | `108 SP02` (S/4HANA 2023) |
| **Base de dados / OS** | `HDB` / `Linux` | `HDB` / `Linux` |
| **ICM HTTP / HTTPS** | `8000` / `44300` | `8000` / `44300` |
| **`/sap/bc/adt/discovery`** | HTTP `200` (668–674 coleções) | HTTP `200` (674 coleções) |

### Endpoints ADT de Debugging comprovados no sistema
- `/sap/bc/adt/debugger`
- `/sap/bc/adt/debugger/actions`
- `/sap/bc/adt/debugger/batch`
- `/sap/bc/adt/debugger/breakpoints` (+ `/conditions`, `/messagetypes`, `/statements`, `/validations`)
- `/sap/bc/adt/debugger/listeners`
- `/sap/bc/adt/debugger/stack`
- `/sap/bc/adt/debugger/variables`
- `/sap/bc/adt/debugger/watchpoints`
- `/sap/bc/adt/runtime/traces/abaptraces`
- `/sap/bc/adt/programs/programs`, `/sap/bc/adt/functions/groups`, `/sap/bc/adt/oo/classes`
- `/sap/bc/adt/repository/informationsystem/messagesearch`

---

## 3. Autorizações Necessárias

| Objeto | Aplicabilidade em `SAP_BASIS 758` | Estado comprovado (`CSILVA` em `S4D`) |
| :--- | :--- | :--- |
| **`S_ADT_RES`** | Obrigatório para acesso REST `/sap/bc/adt/*` | `URI = *` (OK) |
| **`S_DEVELOP`** | Obrigatório para leitura de código e debugging (`OBJTYPE = 'DEBUG'`, `ACTVT = '03'` para visualizar / `'02'` para alterar — nunca usado para alterar pela ferramenta) | `OBJTYPE = *`, `ACTVT = *` e `03` (OK) |
| **`S_RFC`** | Obrigatório para chamadas RFC read-only | `ACTVT = *`, `RFC_NAME = *`, `RFC_TYPE = *` (OK) |
| **`S_DEBUG`** | **Não aplicável** em `SAP_BASIS 758` (devolve `ID:01 Number:128`); o controlo de debugging é feito por `S_DEVELOP` (`OBJTYPE = 'DEBUG'`). | N/A |

---

## 4. Configuração de Autenticação e TLS (Ação Recomendada Basis)

A autenticação reutiliza automaticamente as variáveis `SAP_<ENV>_*` já configuradas em `C:\workspace\SapScript\.env` (sem credenciais em código, logs ou relatórios).

Variáveis opcionais para o cliente ADT:
```env
SAP_DEV_ADT_SCHEME=https
SAP_DEV_ADT_PORT=44300
SAP_DEV_ADT_HOST=172.19.66.4
SAP_ADT_CA_BUNDLE=C:\caminho\para\ca_interna_salsa.pem
SAP_ADT_TIMEOUT_SECONDS=15
```

> **Intervenção recomendada à equipa SAP Basis:**
> A porta HTTPS **`44300`** em `S4D` (`172.19.66.4`) responde, mas apresenta atualmente um **certificado self-signed** (`SSL: CERTIFICATE_VERIFY_FAILED`).
> Recomenda-se instalar um certificado assinado pela CA corporativa na transação `STRUST` (SSL Server Standard) ou distribuir o certificado raiz `.pem` para configurar em `SAP_ADT_CA_BUNDLE`. Até lá, em rede interna controlada de DEV, pode usar-se `--adt-scheme http --adt-port 8000`.

---

## 5. Utilização via CLI

A partir de `C:\workspace\SapScript`:

```cmd
.venv\Scripts\python.exe -m sap_debug doctor --system DEV --adt-scheme http --adt-port 8000
.venv\Scripts\python.exe -m sap_debug capabilities --system DEV --adt-scheme http --adt-port 8000
.venv\Scripts\python.exe -m sap_debug analyze --system DEV --message-class F5 --message-number 001 --dry-run
.venv\Scripts\python.exe -m sap_debug mcp --system DEV --dry-run
```

---

## 6. Integração do Servidor MCP com Agentes de IA

### OpenAI Codex (`~/.codex/config.toml`)
```toml
[mcp_servers.sap-debug]
command = "C:\\workspace\\SapScript\\.venv\\Scripts\\python.exe"
args = ["-m", "sap_debug", "mcp", "--system", "DEV", "--dry-run"]
```

### Claude Code (`.mcp.json` na raiz do projeto ou `~/.claude.json`)
```json
{
  "mcpServers": {
    "sap-debug": {
      "command": "C:\\workspace\\SapScript\\.venv\\Scripts\\python.exe",
      "args": ["-m", "sap_debug", "mcp", "--system", "DEV", "--dry-run"],
      "env": {
        "PYTHONPATH": "C:\\workspace\\SapScript"
      }
    }
  }
}
```

### Google Antigravity (`~/.gemini/antigravity/mcp_config.json`)
```json
{
  "mcpServers": {
    "sap-debug": {
      "command": "C:\\workspace\\SapScript\\.venv\\Scripts\\python.exe",
      "args": ["-m", "sap_debug", "mcp", "--system", "DEV", "--dry-run"],
      "env": {
        "PYTHONPATH": "C:\\workspace\\SapScript"
      }
    }
  }
}
```

---

## 7. Segurança, Auditoria e Limitações

### Política por ambiente (`SapSecurityGuard`)
- **`PRD`:** Debugging ativo, breakpoints e requisições ADT não-`GET` são **bloqueados por defeito**. Apenas consultas read-only na whitelist.
- **`QAD`:** Consultas permitidas; debugging ativo exige aprovação explícita (`approved=True`).
- **`DEV`:** Consultas e debugging autorizado dentro do orçamento máximo de passos (`max_debug_steps=25`) e limite de linhas de tabela (`max_table_rows=100`).
- **`--dry-run`:** Bloqueia criação/remoção de breakpoints e qualquer operação de execução/attach.
- **Sempre bloqueado:** alteração de variáveis no debugger, edição/ativação de código ABAP, `COMMIT WORK`, criação de transportes, alterações de tabelas/autorizações e remoção de breakpoints alheios.

### Auditoria
Todas as operações são registadas em `C:\workspace\SapScript\output\sap_debug_audit.jsonl` com mascaramento automático de credenciais, cabeçalhos `Basic`/`Bearer`, passwords e IBANs.

### Limitações identificadas
1. `/sap/bc/adt/runtime/dumps` não é anunciado no discovery de `S4D`/`S4Q`; a consulta de dumps ST22 é feita via RFC na tabela `SNAP`.
2. A porta HTTPS `44300` em `S4D` possui certificado self-signed (requer `SAP_ADT_CA_BUNDLE` ou ação Basis em `STRUST`).
3. Em `S4Q`, o hostname FQDN `sjsaps4hapq01.salsajeans.corp:8000` deu timeout de rede/DNS a partir da estação local, enquanto o IP `172.19.66.22:8000` respondeu normalmente.

---

## 8. Troubleshooting e Rollback

- **`SSL: CERTIFICATE_VERIFY_FAILED`:** configurar `SAP_ADT_CA_BUNDLE` com o certificado da CA interna ou usar `--adt-scheme http --adt-port 8000` em DEV.
- **`blocked` no MCP em QAD/PRD:** comportamento intencional da política de segurança. Em PRD o debugging ativo é proibido; em QAD exige aprovação externa.
- **Rollback:** como todo o código novo está isolado em `sap_debug/`, `tests/test_sap_debug*.py` e `docs/SAP_DEBUG_MCP.md`, o rollback consiste em remover a entrada do servidor MCP da configuração do agente e eliminar essas pastas/ficheiros sem impacto nas funcionalidades RFC ou cockpit existentes.

---

## 9. Fase 3 — Motor de Investigação Autónoma e Aprovação Externa

### Componentes adicionados
- `sap_debug/state_machine.py`: Máquina de estados persistente (18 estados: `CREATED` → `COMPLETED` / `INCONCLUSIVE` / `FAILED` / `CANCELLED` / `CLEANUP_REQUIRED`), `OperationalLimits`, `InvestigationStore` e `ApprovalStore`.
- `sap_debug/finance_profiles.py`: Perfis orientativos SAP Finance (**FI**, **FI-AA**, **CO**, **PS**, **Credit Management**, **Integrações**).
- `sap_debug/investigation_engine.py`: Orquestração das Etapas A–F (Interpretação → Recolha de Evidências idempotente → Análise de Código → Hipóteses → Plano de Debug → Execução Controlada → Relatório MD/JSON).
- **12 novas ferramentas MCP** (`sap_investigation_*`, total de **36 ferramentas MCP** no servidor).

### Conceder aprovação externa (consultor humano via CLI)
O agente de IA **não pode aprovar as suas próprias operações**. Após rever o plano gerado em `WAITING_APPROVAL`, o consultor executa externamente:

```cmd
.venv\Scripts\python.exe -m sap_debug approve --investigation <inv_id> --system QAD --client 100 --approved-by <SEU_NOME> --target-user CSILVA --ttl-minutes 30 --max-steps 10 --max-breakpoints 3
```

### Descobertas reais comprovadas em `SAP_BASIS 758` (`S4Q`)
- **BLOQUEIO DE SEGURANÇA — Isolamento de Breakpoints (`syncScope mode="full"`):** comprovado experimentalmente em `S4Q` que, em `debuggingMode="user"` + `scope="external"`, o `syncScope mode="full"` **sobrescreve todos os breakpoints externos do utilizador (`requestUser`) mesmo entre `terminalId`s e `ideId`s diferentes** (`TERMA` vs `TERMB`). Antes de uso regular em ambientes partilhados com Eclipse/SAP GUI, é obrigatório usar `debuggingMode="terminal"` (quando aplicável) ou consultar/preservar previamente os breakpoints existentes do utilizador, ou validar o schema exato de `syncScope mode="partial"` suportado por `SAP_BASIS 758`.
- **Listeners:** `POST /sap/bc/adt/debugger/listeners` exige `Accept: application/vnd.sap.as+xml` e devolve `<STPDA_DEBUGGEE>` em `asx:abap`.
- **Variáveis:** `GET /sap/bc/adt/debugger/variables/{name}/valueStatement?maxStringLength=200` devolve HTTP `200` com os valores reais em runtime.
- **Step Over & Detach:** `POST /sap/bc/adt/debugger?method=stepOver` e `method=detach` devolvem HTTP `200` e libertam a chamada RFC com sucesso. `method=stepContinue` devolveu HTTP `500 (AdiFailed)` e nunca é substituído automaticamente por `detach`.

---

## 10. Auditoria de Segurança, HTTPS e Limpeza de Emergência

### Segurança do Mecanismo de Aprovação
- `ApprovalStore` implementa vinculação criptográfica ao `plan_hash` (SHA-256), assinatura `HMAC-SHA256` (`SAP_DEBUG_APPROVAL_SECRET`), `nonce` e consumo atómico único (`used=True` contra replay).
- **Fronteira efetiva em produção:** quando o agente tem acesso ao shell do mesmo utilizador OS, ficheiros locais não são fronteira suficiente; a assinatura HMAC deve ser gerada por um serviço externo (ex.: endpoint autenticado no Cockpit Web FastAPI com chave inacessível ao agente).

### Estado Real do HTTPS (Porta `44300`)
- `S4D` (`172.19.66.4:44300`) e `S4Q` (`172.19.66.22:44300`) usam o certificado default **self-signed** do SAP Web AS (`O=SAP Trust Community`, `OU=SAP Web AS`, válido `2025-03-06` a `2038-01-01`, **`subjectAltName = None`**).
- **Ação SAP Basis (`STRUST` → SSL Server Standard):** emitir certificado assinado pela CA interna com **SAN obrigatório** (`DNS` + `IP`) e fornecer o `.pem` da CA raiz para `SAP_ADT_CA_BUNDLE`.

### Procedimento de Limpeza de Emergência
Caso uma sessão de debugging seja interrompida abruptamente (`CLEANUP_REQUIRED`):
1. **SAP GUI (`SM04` / `SM50`):** verificar sessões do utilizador (`CSILVA`) presas em `Stopped (Debug)` e encerrar apenas a sessão própria se necessário.
2. **SAP GUI (`SRDEBUG` ou `SE37`/`SE80` → Utilitários → Breakpoints):** remover manualmente eventuais breakpoints externos órfãos do utilizador.
3. **ADT Listener:** chamar `DELETE /sap/bc/adt/debugger/listeners?debuggingMode=user&requestUser=<USER>&terminalId=<TID>&ideId=<IDE>&checkConflict=true`.



---

## 11. Fase 6 — Integração com Cockpit Web, Execution Gateway e Preparação Operacional

### Componentes adicionados na Fase 6
- **`sap_debug/session_lock.py` (`SapDebugSessionLockStore`):** locks persistentes em SQLite (`output/sap_debug_gateway.sqlite3`) com transações `IMMEDIATE`, garantindo exclusividade por `(system, client, technical_user)`, `heartbeat()`, expiração automática com transição persistida para `CLEANUP_REQUIRED` (bloqueando novas sessões até limpeza explícita) e `reconcile_after_restart()`.
- **`sap_debug/execution_gateway.py` (`SapDebugExecutionGateway` & `GatewayPolicyConfig`):**
  - Allowlist estrita de utilizadores técnicos dedicados (`SAP_DEBUG_TECH_USERS_DEV=Z_AIDBG_DEV`, `SAP_DEBUG_TECH_USERS_QAD=Z_AIDBG_QAD`).
  - Bloqueio de `PRD`, `CUA`, contas humanas partilhadas e tentativa de adulteração de `requestUser`.
  - Validação estrita de HTTPS (`verify_ssl=True`, `SAP_ADT_CA_BUNDLE`, sem `verify=False`).
  - Verificação criptográfica e consumo atómico único de aprovações externas vinculadas ao `plan_hash`.
- **Módulo Cockpit Web (`sap_script_web_cockpit_v2`):**
  - Backend FastAPI: `web_api/sap_debug_routes.py` montado em `web_api/main.py` sob `/api/sap-debugger/*` (`/dashboard`, `/investigations`, `/investigations/{id}`, `/approve`, `/reject`, `/cancel`, `/cleanup`, `/report`, `/locks`, `/audit`).
  - Frontend: nova área **SAP AI Debugger** integrada em `web_api/templates/index.html`, `web_api/static/js/cockpit.agent.js` (`switchView('sap-debugger')`) e `web_api/static/js/cockpit.debugger.js`, com KPIs 100% reais (sem dados simulados), filtros, criação, detalhe com hipóteses/evidências/timeline, ações de aprovação/rejeição/limpeza/cancelamento e painéis de locks e auditoria.
  - Autenticação de aprovador humano via headers (`X-Approver-Token`, `X-Approver-User`, `X-Approver-Role` em `{ADMIN, SAP_DEBUG_APPROVER, SAP_LEAD}`), bloqueando identidades de agentes IA e aprovações em `PRD`.
- **MCP Server + Execution Gateway:** `sap_debug/mcp_server.py` aceita `execution_gateway: SapDebugExecutionGateway` para delegar `sap_investigation_execute_debug` ao gateway sem expor segredos ou permitir autoaprovação.

### Avaliação Ed25519 vs. HMAC-SHA256
- O pacote `cryptography` **não** está instalado nos ambientes virtuais atuais (`.venv` e `sap_script_web_cockpit_v2/.venv`).
- Atualmente a assinatura de aprovações usa **HMAC-SHA256** (stdlib). Quando `cryptography` for aprovado e instalado, recomenda-se evoluir para **Ed25519** (chave privada exclusivamente no serviço de aprovação do Cockpit Web; apenas chave pública no Execution Gateway).

### Validação Local do Codex CLI (`codex-cli 0.163.0`)
- Confirmada presença local de `codex-cli 0.163.0` (`codex mcp list` funcional).
- Para registar o servidor MCP no Codex CLI (em modo somente leitura / DEV):
  ```toml
  [mcp_servers.sap_debug]
  command = "C:\\workspace\\SapScript\\.venv\\Scripts\\python.exe"
  args = ["-m", "sap_debug", "mcp", "--env", "DEV"]
  ```

### Auditoria Honesta da Fronteira de Segurança (Caminhos de Bypass Remanescentes)
- A fronteira de segurança **ainda não pode ser declarada 100% fechada** enquanto o agente IA executar sob o mesmo utilizador do sistema operativo local que consegue ler `SapScript/.env`, `sap_rfc/` e os ficheiros locais de estado.
- **Requisito para fecho completo em operação:** executar o Cockpit Web (Approval Service) e o Execution Gateway sob contas/processos isolados cujas variáveis `SAP_DEBUG_APPROVER_TOKEN`, `SAP_DEBUG_SIGNING_SECRET` e credenciais de `Z_AIDBG_DEV`/`Z_AIDBG_QAD` não sejam acessíveis ao processo do agente IA.
