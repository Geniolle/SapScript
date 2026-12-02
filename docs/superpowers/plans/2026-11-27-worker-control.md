# Worker Control Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Controlar com segurança o worker Windows pelo rodapé do cockpit, incluindo ligar, desligar, reiniciar e cancelar uma ação que aguarda um job.

**Architecture:** A API persiste um único estado de controlo SQLite e bloqueia atomicamente novos claims durante drenagem. `start_worker_auto.ps1` torna-se supervisor assíncrono e consulta somente comandos enumerados pela API usando ligações de saída. `worker.py` termina voluntariamente depois do job atual; o frontend mostra estados confirmados e nunca declara sucesso apenas pelo clique.

**Tech Stack:** FastAPI, Pydantic, SQLite, Python 3.12, PowerShell 7, JavaScript sem framework, Docker Compose.

**Spec:** `docs/superpowers/specs/2026-11-27-worker-control-design.md`

## Global Constraints

- Não abrir portas nem aceitar ligações de entrada no Windows.
- Não alterar Windows Defender, firewall, políticas, registo ou serviços Windows.
- Não instalar dependências.
- Aceitar somente `start`, `stop` e `restart`; nunca transportar comandos, argumentos ou caminhos arbitrários.
- Nunca expor `WORKER_TOKEN` ao browser, HTML, respostas públicas ou logs.
- Qualquer utilizador já autenticado no cockpit pode pedir ações.
- Um job SAP ativo nunca pode ser interrompido por timeout.
- O controlador só pode terminar o PID filho que iniciou e validou.
- Preservar compatibilidade até o heartbeat do novo controlador ser confirmado.
- Não fazer commit ou push antes de o utilizador dizer `Perfeito`.

## Review Focus

- Corrida entre criar `stop` e reclamar novo job: o teste deve provar a mesma transação `BEGIN IMMEDIATE`.
- Conclusão SAP sem confirmação por falha de rede: a ação deve permanecer em reconciliação e nunca forçar o processo.
- Resultado atrasado de comando antigo: `command_id` diferente não pode concluir o comando atual.
- PID reutilizado por outro processo: o supervisor deve recusar terminá-lo.
- Pedido cross-site com sessão nginx: o endpoint do browser deve rejeitar `Sec-Fetch-Site: cross-site` ou `Origin` incompatível.

---

### Task 1: Persistência atómica do controlo

**Files:**
- Modify: `sap_script_web_cockpit_v2/web_api/store.py`
- Create: `sap_script_web_cockpit_v2/tests/test_worker_control_store.py`

**Interfaces:**
- Produces: `get_worker_control(worker_name: str) -> dict[str, Any]`
- Produces: `create_worker_command(worker_name: str, action: str) -> dict[str, Any]`
- Produces: `cancel_worker_command(worker_name: str, command_id: int) -> dict[str, Any]`
- Produces: `record_controller_heartbeat(worker_name: str, controller_name: str, worker_pid: int | None, worker_running: bool) -> dict[str, Any]`
- Produces: `claim_worker_command(worker_name: str, command_id: int) -> dict[str, Any]`
- Produces: `complete_worker_command(worker_name: str, command_id: int, outcome: str, message: str) -> dict[str, Any]`
- Produces: `claim_next_job(worker_name: str) -> dict[str, Any] | None`, preservando a assinatura e bloqueando claims durante drenagem.

- [ ] **Step 1: Escrever testes que falham para schema e estado inicial**

Adicionar `WorkerControlStoreTest` com BD temporária. Confirmar estado inicial `idle`, `desired_state=running`, heartbeats vazios e ausência de comando.

- [ ] **Step 2: Executar o teste RED**

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe -m unittest tests.test_worker_control_store.WorkerControlStoreTest.test_initial_state`

Expected: FAIL porque `get_worker_control` não existe.

- [ ] **Step 3: Criar tabela `worker_control` e `get_worker_control`**

Tabela de linha por `worker_name`, com `command_id INTEGER`, `action`, `command_state`, `desired_state`, `controller_name`, `controller_last_seen`, `worker_last_seen`, `worker_pid`, `message`, `created_at` e `updated_at`. Usar migração idempotente em `init_db()`.

- [ ] **Step 4: Escrever testes RED para comandos, idempotência e conflito**

Cobrir ações inválidas, segundo comando ativo, `command_id` monotónico, resultado antigo ignorado e repetição do estado já pedido.

- [ ] **Step 5: Implementar transições de comando**

Usar `BEGIN IMMEDIATE`. Estados permitidos: `idle`, `waiting_for_job`, `pending_controller`, `executing`, `succeeded`, `failed`, `reconciling`, `cancelled`.

- [ ] **Step 6: Escrever teste RED da corrida command/claim**

Criar um job pendente, criar `stop` e chamar `claim_next_job` para o mesmo worker. Confirmar retorno `None`. Cancelar o comando e confirmar que o job volta a ser reclamável.

- [ ] **Step 7: Integrar drenagem em `claim_next_job`**

Consultar `worker_control` dentro da mesma transação do claim. Bloquear somente o `worker_name` que possui comando de drenagem.

- [ ] **Step 8: Executar testes da task**

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe -m unittest tests.test_worker_control_store -v`

Expected: PASS.

### Task 2: API pública e API autenticada do controlador

**Files:**
- Modify: `sap_script_web_cockpit_v2/web_api/main.py`
- Create: `sap_script_web_cockpit_v2/tests/test_worker_control_routes.py`

**Interfaces:**
- Consumes: funções da Task 1.
- Produces: `GET /api/worker/control/status`
- Produces: `POST /api/worker/control/commands`
- Produces: `POST /api/worker/control/commands/{command_id}/cancel`
- Produces: `GET /api/worker/controller/command`
- Produces: `POST /api/worker/controller/heartbeat`
- Produces: `POST /api/worker/controller/commands/{command_id}/claim`
- Produces: `POST /api/worker/controller/commands/{command_id}/result`

- [ ] **Step 1: Escrever testes RED das rotas públicas**

Testar status combinado, ações válidas, ação inválida `422`, conflito `409`, cancelamento apenas em `waiting_for_job`, cancelamento tardio `409` e rejeição cross-site `403`.

- [ ] **Step 2: Executar testes RED públicos**

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe -m unittest tests.test_worker_control_routes.WorkerControlPublicRoutesTest -v`

Expected: FAIL por rotas ausentes.

- [ ] **Step 3: Implementar modelos e rotas públicas**

Criar `WorkerCommandRequest(action: Literal["start", "stop", "restart"])`. Validar `Sec-Fetch-Site` e, quando presente, `Origin` contra o host recebido. Não aceitar nem devolver token.

- [ ] **Step 4: Escrever testes RED das rotas do controlador**

Cobrir token ausente/incorreto, heartbeat persistente, claim por `command_id`, confirmação correta, confirmação antiga e mensagem sanitizada.

- [ ] **Step 5: Implementar rotas autenticadas**

Reutilizar `validate_worker_token`. Fixar `worker_name` e `controller_name` nos payloads validados; limitar mensagens e nunca devolver configuração sensível.

- [ ] **Step 6: Atualizar status legado**

Manter `GET /api/worker/status`, mas derivar `online` de `worker_last_seen`. Não remover `last_worker_ping` até a fase de compatibilidade terminar.

- [ ] **Step 7: Executar testes da task**

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe -m unittest tests.test_worker_control_routes tests.test_worker_reap -v`

Expected: PASS.

### Task 3: Saída voluntária do worker depois do job

**Files:**
- Modify: `sap_script_web_cockpit_v2/worker/worker.py`
- Modify: `sap_script_web_cockpit_v2/web_api/main.py`
- Create: `sap_script_web_cockpit_v2/tests/test_worker_graceful_control.py`

**Interfaces:**
- Consumes: estado persistente da Task 1.
- Produces: resposta de `/api/worker/jobs/next` com `job` e `control.shutdown_requested`, `control.command_id`.
- Produces: `claim_next_job_response() -> tuple[dict[str, Any] | None, dict[str, Any]]` no worker.

- [ ] **Step 1: Escrever testes RED do contrato de polling**

Confirmar `shutdown_requested=false` em operação normal e `true` somente quando não há job ativo e existe `stop` ou `restart` para o worker.

- [ ] **Step 2: Executar teste RED**

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe -m unittest tests.test_worker_graceful_control -v`

Expected: FAIL porque a resposta ainda contém apenas `job`.

- [ ] **Step 3: Implementar resposta compatível na API**

Adicionar `control` sem alterar `job`. O bloqueio de claim vem da Task 1. Se existir job `running` por reconciliar, devolver espera, não shutdown.

- [ ] **Step 4: Implementar saída voluntária em `worker.py`**

Após polling sem job, se `shutdown_requested` for verdadeiro, registar mensagem sem segredo, remover heartbeat/PID pelo fluxo existente e retornar de `main()`.

- [ ] **Step 5: Testar falha de conclusão por rede**

Simular job ainda `running`; confirmar que shutdown permanece falso e estado passa a `reconciling`.

- [ ] **Step 6: Executar testes da task**

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe -m unittest tests.test_worker_graceful_control tests.test_worker_reap -v`

Expected: PASS.

### Task 4: Supervisor PowerShell permanente

**Files:**
- Modify: `sap_script_web_cockpit_v2/worker/start_worker_auto.ps1`
- Create: `sap_script_web_cockpit_v2/worker/worker_controller_helpers.ps1`
- Create: `sap_script_web_cockpit_v2/tests/test_worker_controller.ps1`

**Interfaces:**
- Consumes: rotas autenticadas da Task 2 e saída voluntária da Task 3.
- Produces: `Test-ControlledWorkerProcess -ProcessId <int> -ExpectedExecutable <string> -ExpectedScript <string> -> bool`
- Produces: `Get-ControllerDecision -Action <string> -CommandState <string> -WorkerRunning <bool> -> string`
- Produces: supervisor que mantém heartbeat e possui um único filho `worker.py`.

- [ ] **Step 1: Escrever harness PowerShell RED para decisões puras**

Cobrir `start` offline, `stop` online, `restart` online, estado já satisfeito, ação desconhecida recusada e PID incompatível recusado.

- [ ] **Step 2: Executar teste RED**

Run: `pwsh -NoProfile -File sap_script_web_cockpit_v2\tests\test_worker_controller.ps1`

Expected: FAIL porque helpers não existem.

- [ ] **Step 3: Implementar helpers puros**

Não usar Pester. O ficheiro de helpers não inicia nem termina processos quando importado.

- [ ] **Step 4: Converter launcher síncrono em supervisor assíncrono**

Usar `System.Diagnostics.Process` para iniciar o Python validado, capturar stdout/stderr em UTF-8 e manter o ciclo PowerShell livre. Guardar PID, hora de criação, executável e argumento esperado.

- [ ] **Step 5: Implementar polling autenticado e confirmação**

Enviar somente heartbeat, estado, PID e resultados enumerados. Em falha de API, manter o estado local e tentar novamente. Nunca mudar o worker por suposição.

- [ ] **Step 6: Implementar stop/restart seguro**

Aguardar a saída voluntária. Só encerrar forçadamente após timeout se a API confirmar ausência de job ativo e o PID continuar validado. Nunca forçar em `reconciling`.

- [ ] **Step 7: Executar harness PowerShell**

Run: `pwsh -NoProfile -File sap_script_web_cockpit_v2\tests\test_worker_controller.ps1`

Expected: PASS sem criar ou terminar processos reais.

### Task 5: Menu acessível e feedback no rodapé

**Files:**
- Modify: `sap_script_web_cockpit_v2/web_api/templates/index.html`
- Modify: `sap_script_web_cockpit_v2/web_api/static/js/cockpit.core.js`
- Modify: `sap_script_web_cockpit_v2/tests/test_salsa_agent_routes.py`
- Modify: `sap_script_web_cockpit_v2/tests/js_smoke.py`

**Interfaces:**
- Consumes: rotas públicas da Task 2.
- Produces: `openWorkerControlMenu()`, `closeWorkerControlMenu()`, `submitWorkerControlAction(action)`, `cancelPendingWorkerControl(commandId)`.

- [ ] **Step 1: Escrever testes RED da estrutura HTML**

Exigir botão de estado com `aria-haspopup="menu"`, menu `role="menu"`, ações `start`, `stop`, `restart`, `cancel`, região `aria-live` e ausência de navegação `sap-worker://start` no JavaScript final.

- [ ] **Step 2: Executar teste RED**

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe -m unittest tests.test_salsa_agent_routes.SalsaAgentRoutesTest.test_worker_control_menu_contract -v`

Expected: FAIL por elementos ausentes.

- [ ] **Step 3: Implementar menu e estilos existentes**

Reutilizar tokens visuais do cockpit. Abrir por clique/Enter/Espaço; fechar por Escape, clique exterior ou ação. Desativar opções incompatíveis com o estado confirmado.

- [ ] **Step 4: Implementar chamadas e mensagens**

Mostrar confirmação antes de enviar. Durante `waiting_for_job`, mostrar a mensagem aprovada e `Cancelar ação pendente`. Manter polling após fechar o menu.

- [ ] **Step 5: Remover fluxo customizado somente após feature flag de compatibilidade**

O frontend usa o novo menu quando `controller_online=true`. Até a implantação do controlador, conservar o botão legado oculto como fallback; removê-lo depois da validação da Task 6.

- [ ] **Step 6: Executar testes frontend**

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe -m unittest tests.test_salsa_agent_routes.SalsaAgentRoutesTest.test_worker_control_menu_contract -v`

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe tests\js_smoke.py`

Expected: PASS.

### Task 6: Verificação completa e implantação faseada

**Files:**
- Modify: `Estrutura.md`
- Verify: `sap_script_web_cockpit_v2/docker-compose.yml`

**Interfaces:**
- Consumes: todas as tasks anteriores.
- Produces: funcionalidade validada localmente e implantação reversível.

- [ ] **Step 1: Executar bateria completa local**

Run: `cd sap_script_web_cockpit_v2; .\.venv\Scripts\python.exe tests\run_all.py`

Run: `pwsh -NoProfile -File sap_script_web_cockpit_v2\tests\test_worker_controller.ps1`

Expected: zero falhas; skips preexistentes reportados pelo nome.

- [ ] **Step 2: Fazer backup remoto e publicar somente API compatível**

Construir e recriar `sap-script-web`. Confirmar rotas antigas e novas sem alterar o worker local.

- [ ] **Step 3: Confirmar ausência de job ativo antes do controlador**

Consultar estado persistente. Se existir job ativo ou reconciliação, não substituir o launcher.

- [ ] **Step 4: Fazer backup local e iniciar novo supervisor**

Parar somente o launcher antigo validado. Iniciar o supervisor pelo mecanismo já usado, sem criar serviço, porta, regra ou exceção. Confirmar `controller_last_seen` e worker atual.

- [ ] **Step 5: Publicar frontend**

Recriar o container web. Confirmar menu, status e ausência de token no HTML/JS/respostas públicas.

- [ ] **Step 6: Validar ações reais em estado ocioso**

Testar `restart`, `stop` e `start` sem job. Confirmar PID/heartbeat e resultado da API após cada ação.

- [ ] **Step 7: Validar espera e cancelamento com job controlado**

Usar um job de teste seguro já suportado. Confirmar bloqueio de novos claims, aviso, cancelamento antes da execução e conclusão posterior sem interrupção.

- [ ] **Step 8: Remover fallback legado e repetir testes**

Remover `sap-worker://start` após heartbeat confirmado. Reexecutar `tests\run_all.py` e o harness PowerShell.

- [ ] **Step 9: Atualizar mapa técnico**

Documentar somente este fluxo em `Estrutura.md`: frontend, API, store, worker, supervisor e testes.

- [ ] **Step 10: Atualizar Graphify**

Run: `graphify update .`

Expected: exit code `0`.

- [ ] **Step 11: Preparar commit sem o executar**

Listar ficheiros e mensagem de commit proposta. Executar commit e push somente após o utilizador dizer `Perfeito`.
