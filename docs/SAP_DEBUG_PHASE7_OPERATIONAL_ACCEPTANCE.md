# Fase 7 — Arquitetura de Isolamento, Auditoria de Bypass e Plano de Aceitação Operacional

## 1. Arquitetura de Isolamento Efetivo (3 Componentes Independentes)

Em ambiente operacional, processos separados sob a **mesma identidade do sistema operativo** não constituem fronteira de segurança suficiente. A arquitetura alvo separa estritamente 3 componentes sob **identidades distintas do SO** (serviços Windows dedicados / containers Docker isolados):

| Componente | Identidade do SO | Porta / Rede | Segredos Acessíveis | Ficheiros Acessíveis (NTFS ACL) |
| --- | --- | --- | --- | --- |
| **A. MCP Server** (consumido por Codex / Claude / Antigravity) | `svc_sap_mcp` (ou utilizador do agente IA) | `stdio` local; saída HTTPS apenas para Gateway/Approval API | **NENHUM** segredo SAP ou chave privada | Apenas código-fonte `sap_debug/` (leitura) e cache temporário não privilegiado |
| **B. Approval Service** (Cockpit Web FastAPI) | `svc_sap_approval` | HTTPS interno (reverse proxy/TLS) acessível a consultores humanos | Chave privada **Ed25519** (`sap_debug_ed25519_priv.pem`), `sap_debug_auth.sqlite3` | Leitura/escrita exclusiva em `approvals/`, `auth.sqlite3`, `keys/priv.pem` (`icacls /inheritance:r /grant svc_sap_approval:F`) |
| **C. SAP Debug Execution Gateway** | `svc_sap_gateway` | HTTPS mTLS/Bearer interno (apenas de `svc_sap_mcp` e `svc_sap_approval`) | Credenciais de `Z_AIDBG_DEV` / `Z_AIDBG_QAD`, **apenas chave pública Ed25519** (`sap_debug_ed25519_pub.json`), `SAP_ADT_CA_BUNDLE` | Leitura/escrita em `sap_debug_gateway.sqlite3` (locks) e append-only em `sap_debug_audit.jsonl` |

### Plano de Instalação e Validação (Sem execução automática sem autorização)
1. Criar 3 contas de serviço dedicadas (`svc_sap_mcp`, `svc_sap_approval`, `svc_sap_gateway`) ou 3 containers com volumes separados e sem partilha de `.env`.
2. Aplicar ACLs NTFS restritivas (`icacls`) em:
   - Diretório de chaves privadas Ed25519 → leitura exclusiva por `svc_sap_approval`.
   - Ficheiro de credenciais `Z_AIDBG_*` → leitura exclusiva por `svc_sap_gateway`.
   - `sap_debug_audit.jsonl` → escrita/append apenas por `svc_sap_approval` e `svc_sap_gateway`; leitura apenas para auditores.
3. Configurar comunicação autenticada (mTLS ou tokens de serviço rotativos por componente) entre MCP Server → Execution Gateway e Approval Service → Execution Gateway.
4. Restringir firewall de saída para `S4D`/`S4Q` (`44300` HTTPS ADT e `3300` RFC) exclusivamente ao host/processo do `svc_sap_gateway`.
5. Validar executando `python -m sap_debug readiness --system QAD` sob a conta `svc_sap_mcp`: `permission_separation` só passa a `READY` quando o processo do agente **não conseguir ler** `.env` nem a chave privada Ed25519.

---

## 2. Auditoria de Caminhos de Bypass — Matriz de Acessos por Componente

Estado atual auditado na estação local de desenvolvimento (`C:\workspace\SapScript`):

| Recurso / Vetor | Agente IA / MCP (Atual Local) | Agente IA / MCP (Alvo Isolado) | Approval Service (Alvo) | Execution Gateway (Alvo) | Risco Atual & Mitigação |
| --- | --- | --- | --- | --- | --- |
| `SapScript/.env` | **Leitura (RISCO)** | Bloqueado | Bloqueado | Leitura (só `Z_AIDBG_*`) | Contém credenciais humanas (`CSILVA`). Migrar para cofres/ACLs por serviço. |
| `sap_rfc/` (CLIs RFC) | **Execução (RISCO)** | Bloqueado (sem credenciais) | Bloqueado | Execução controlada | Agente local pode invocar scripts RFC se tiver `.env`. Isolar conta OS. |
| `sap_debug/` (MCP tools) | Fail-closed ativo | Fail-closed ativo | N/A | Execução autorizada | **Corrigido na Fase 7**: `require_execution_gateway=True` bloqueia todas as 13 ferramentas ativas sem gateway. |
| `sap_debug/cli.py` (`approve`) | **Acesso local (RISCO)** | Removido do host MCP | Substituído por API autenticada | Bloqueado | Em produção, aprovações existem apenas via Cockpit Web autenticado com Ed25519. |
| `sap_debug_ed25519_priv.pem` | **Leitura local (RISCO)** | Bloqueado | Leitura exclusiva | Bloqueado (só pubkey) | **Corrigido na Fase 7**: separação criptográfica Ed25519 implementada no código; falta ACL do SO. |
| `sap_debug_gateway.sqlite3` | **Leitura/Escrita local (RISCO)** | Bloqueado | Leitura (via API) | Leitura/Escrita | Locks exclusivos multi-processo + `CLEANUP_REQUIRED` implementados; falta ACL do SO. |
| `sap_debug_audit.jsonl` | **Escrita local (RISCO)** | Bloqueado | Append | Append | Mascaramento ativo; proteção contra adulteração exige conta OS dedicada. |
| `X-Approver-*` Headers | **Bloqueado (`403`)** | Bloqueado (`403`) | Bloqueado (`403`) | N/A | **Corrigido na Fase 7**: autenticação individual server-side + RBAC + CSRF + SoD. |

---

## 3. Plano de Aceitação Operacional (T01–T10 — Preparação Sem Execução em SAP)

> [!NOTE]
> Estes testes **não foram executados em SAP** nesta fase. Só devem ser agendados em `S4Q/100` após cumprimento integral dos pré-requisitos de **SAP Basis** (Documentos A e B) e **Isolamento de Processos** (`readiness --system QAD` = `READY`).

| ID | Teste | Pré-requisitos | Passos Principais | Evidências Esperadas | Critério de Aceitação | Limpeza |
| --- | --- | --- | --- | --- | --- | --- |
| **T01** | **Conectividade segura (HTTPS + CA + RFC/SNC)** | Certificado SAN em `STRUST`, `SAP_ADT_CA_BUNDLE` configurado, SNC avaliado | Executar `readiness --system QAD` e `doctor --system QAD` via Gateway | JSON `readiness` sem erros TLS; handshake HTTPS válido com `verify_ssl=True`; sem fallback HTTP | `https_transport=READY`, `ca_bundle=READY`, zero avisos TLS | Nenhuma (somente leitura) |
| **T02** | **Autorizações mínimas (`Z_AIDBG_QAD`)** | Conta `Z_AIDBG_QAD` criada pela equipa Basis | Executar `capabilities --system QAD` e tentativa de alteração/BAPI de escrita em teste | `S_ADT_RES`/`S_DEVELOP (03)` confirmados; tentativa de alteração negada pelo SAP | Menor privilégio comprovado; zero permissões `ACTVT=02` ou `SAP_ALL` | Nenhuma |
| **T03** | **Isolamento de breakpoints** | Consultor humano com breakpoint ativo em Eclipse/SAP GUI (`CSILVA`) e `Z_AIDBG_QAD` configurado | Criar e remover breakpoint de teste em `LSTFCU01` L13 via `Z_AIDBG_QAD` | Snapshot antes/depois do consultor `CSILVA` 100% idêntico | Zero interferência em breakpoints humanos | Remoção automática do breakpoint de `Z_AIDBG_QAD` |
| **T04** | **Aprovação humana independente (Ed25519 + SoD)** | 2 utilizadores distintos no Cockpit Web (`INVEST1` e `APPROVER1`) | 1) Tentar spoofing de headers (`403`); 2) `INVEST1` tenta aprovar própria investigação (`403`); 3) `APPROVER1` aprova com CSRF válido (`200`); 4) Testar replay (`blocked`) | Logs de auditoria + registo Ed25519 com `key_id` e consumo único | SoD, CSRF, Ed25519 e anti-replay 100% comprovados | Revogar sessão de teste |
| **T05** | **Debugging integrado através do Codex** | Codex CLI ligado ao MCP Server (`svc_sap_mcp`) + Gateway + Approval Service | No Codex: criar investigação → recolher evidências → gerar plano → bloquear sem aprovação → aprovar no Cockpit → executar debug em `STFC_CONNECTION` → gerar relatório | Transcrição Codex + auditoria correlacionada (`investigation_id`, `approval_id`, `session_id`) | Ciclo completo E2E com `REQUTEXT` inspecionado e detach limpo | Confirmar 0 breakpoints e 0 locks ativos |
| **T06** | **Investigação autónoma de causa raiz desconhecida** | Programa `Z*` de teste em QAD com falha controlada (não financeira) | Submeter descrição funcional do erro sem indicar linha/programa; validar etapas A–F | Hipóteses priorizadas, evidências reais, plano aprovado e diagnóstico fundamentado (ou `INCONCLUSIVE` honesto) | Sem alucinação; diagnóstico suportado por evidências de código/runtime | Limpeza automática de sessão/breakpoints |
| **T07** | **Captura interativa SAP GUI** | Sessão SAP GUI executada sob `Z_AIDBG_QAD` em QAD | Aprovar plano com `interactive_mode=true`; iniciar listener no Gateway; disparar transação de teste; capturar, inspecionar stack/variáveis e efetuar `detach` | Registo de attach/inspeção/detach e conclusão normal no SAP GUI | Sessão libertada sem bloqueio em `SM04`/`SM50` | Verificar `SM04` e `SRDEBUG` limpos |
| **T08** | **Recuperação após falha abrupta** | Ambiente QAD + Gateway ativo | Interromper processo do Gateway após criação de breakpoint/listener; reiniciar Gateway | `reconcile_after_restart()` marca lock como `CLEANUP_REQUIRED` com último `stage`; novas sessões bloqueadas até `/cleanup` | Zero repetição silenciosa; bloqueio efetivo até limpeza confirmada | Executar `/cleanup` e confirmar `SRDEBUG` limpo |
| **T09** | **Concorrência** | 2 instâncias/clientes simultâneos visando `QAD/100/Z_AIDBG_QAD` | Submeter 2 execuções aprovadas em simultâneo | 1ª adquire lock exclusivo; 2ª rejeitada imediatamente com `Concurrent session blocked` | Zero sobreposição de sessões/breakpoints | Libertar lock da 1ª sessão |
| **T10** | **Bloqueio de PRD** | Configuração apontada a `PRD` | Tentar `POST /approve` em investigação PRD, `execute_debug` em PRD e `sap_set_breakpoint` em PRD | Todas as tentativas devolvem `403` / `blocked` e ficam auditadas | Impossibilidade absoluta de debugging ativo em PRD | Nenhuma |
