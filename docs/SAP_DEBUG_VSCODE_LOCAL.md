# SAP AI Debugger — Execução Exclusivamente Local no VS Code (STDIO + SAP GUI Scripting)

## 1. Arquitetura Local (Sem Cockpit Web, Sem HTTP, Sem Docker)

```
VS Code (Codex / Claude Code / Cliente MCP)
        │  STDIO (JSON-RPC 2.0)
        ▼
python -m sap_debug mcp --system QAD --gui-only
        ├── SAP RFC (read-only via SapScript/.env — CSILVA)
        └── SAP GUI Scripting (pywin32 — sessão SAP GUI já autenticada de CSILVA)
```

- **Utilizador exclusivo:** `CSILVA` (verificado em `session.Info.User`).
- **Sistemas permitidos para debugging ativo:** `S4D` (DEV) e `S4Q` (QAD).
- **PRD (`S4P` / `PRD`):** permanentemente bloqueado.
- **Confirmação humana local:** diálogo modal nativo Windows (`MessageBoxW`) obrigatório antes de qualquer `Step Into (F5)`, `Step Over (F6)`, `Step Out (F7)` ou `Continue (F8)`.
- **Sem fallback para HTTP ADT não autorizado.**

---

## 2. Configuração MCP (Pronta a Usar)

### A. Codex (`~/.codex/config.toml`)
```toml
[mcp_servers.sap_debug_local]
command = "C:\\workspace\\SapScript\\.venv\\Scripts\\python.exe"
args = ["-m", "sap_debug", "mcp", "--system", "QAD", "--gui-only"]
cwd = "C:\\workspace\\SapScript"
```

### B. Claude Code (`.mcp.json` no projeto ou configuração local)
```json
{
  "mcpServers": {
    "sap-debug-local": {
      "command": "C:\\workspace\\SapScript\\.venv\\Scripts\\python.exe",
      "args": ["-m", "sap_debug", "mcp", "--system", "QAD", "--gui-only"],
      "cwd": "C:\\workspace\\SapScript"
    }
  }
}
```

### C. VS Code (`.vscode/mcp.json`)
```json
{
  "servers": {
    "sap-debug-local": {
      "type": "stdio",
      "command": "C:\\workspace\\SapScript\\.venv\\Scripts\\python.exe",
      "args": ["-m", "sap_debug", "mcp", "--system", "QAD", "--gui-only"],
      "cwd": "C:\\workspace\\SapScript"
    }
  }
}
```

---

## 3. Ferramentas MCP Disponíveis para SAP GUI Scripting

| Ferramenta MCP | Modo | Descrição |
| --- | --- | --- |
| `sap_gui_list_sessions` | Read-only | Lista sessões SAP GUI abertas (`SID`, mandante, utilizador, transação, deteção de debugger) |
| `sap_gui_select_session` | Read-only | Seleciona inequivocamente a sessão de `CSILVA` (bloqueia `S4P`/`PRD`) |
| `sap_gui_debug_status` | Read-only | Lê programa, include, linha atual, mensagem da barra de estado e amostra de controlos |
| `sap_gui_debug_source` | Read-only | Lê código ABAP visível no editor do New ABAP Debugger |
| `sap_gui_debug_stack` | Read-only | Lê o Call Stack visível na grelha do ABAP Debugger |
| `sap_gui_debug_variables` | Read-only | Lê variáveis visíveis (com mascaramento automático de dados sensíveis) |
| `sap_gui_debug_read_variable` | Read-only | Lê uma variável ou campo `SY-*` específico (ex.: `REQUTEXT`, `SY-SUBRC`) |
| `sap_gui_debug_read_table` | Read-only | Lê linhas de uma grelha de tabela interna aberta (máximo 100 linhas) |
| `sap_gui_debug_breakpoints` | Read-only | Inspeciona breakpoints visíveis sem alterar nem apagar breakpoints pré-existentes |
| `sap_gui_debug_step_into` | Ativo (confirmação humana) | Executa `F5` após diálogo modal nativo Windows |
| `sap_gui_debug_step_over` | Ativo (confirmação humana) | Executa `F6` após diálogo modal nativo Windows |
| `sap_gui_debug_step_out` | Ativo (confirmação humana) | Executa `F7` após diálogo modal nativo Windows |
| `sap_gui_debug_continue` | Ativo (confirmação humana) | Executa `F8` após diálogo modal nativo Windows |
| `sap_gui_debug_finish` | Controlo local | Liberta o tracking da sessão sem fechar o SAP GUI nem mexer em breakpoints |
| `sap_investigate_error` | Read-only | Diagnóstico local RFC + perfis SAP Finance |
| `sap_generate_diagnosis` | Read-only | Gera relatório estruturado de causa raiz (Markdown/JSON) |

---

## 4. Limitações de Segurança na Mesma Identidade Windows

Como o VS Code, o agente IA e o `SapScript` executam sob a **mesma conta de utilizador Windows** do consultor:
1. Um agente com acesso livre ao terminal local poderia teoricamente ler `SapScript/.env` ou invocar scripts Python diretamente fora do MCP.
2. A confirmação humana via `MessageBoxW` é uma barreira eficaz contra chamadas MCP não autorizadas, mas **não substitui** isolamento de contas do SO num cenário multiutilizador.
3. Os controlos do New ABAP Debugger expostos via SAP GUI Scripting dependem da aba ativa no SAP GUI (recomenda-se a aba **Desktop 3** / **Standard** onde o editor ABAP, o Call Stack e o painel de variáveis ficam visíveis em simultâneo).

---

## 5. Plano do Primeiro Teste Real (`S4Q/100`, `CSILVA`, `SE37` → `STFC_CONNECTION`)

1. O consultor abre o SAP GUI autenticado em **`S4Q/100`** com **`CSILVA`**.
2. O agente executa `sap_gui_list_sessions` e `sap_gui_select_session(system_id="S4Q", client="100")`.
3. O consultor abre a transação **`SE37`**, função **`STFC_CONNECTION`**, preenche `REQUTEXT = SAP_DEBUG_VSCODE_TEST` e entra no ABAP Debugger (F8 com `/h` ou botão Debugging).
4. O agente executa `sap_gui_debug_status` e confirma: `in_debugger=true`, programa `SAPLSTFC`, include `LSTFCU01` e linha atual.
5. O agente executa `sap_gui_debug_stack`, `sap_gui_debug_variables` e `sap_gui_debug_read_variable("REQUTEXT")` (mais `SY-SUBRC`, `SY-UNAME`, `SY-MANDT`).
6. O agente solicita `sap_gui_debug_step_over`; o diálogo modal Windows aparece e o consultor clica **Sim** para executar exatamente 1 `Step Over (F6)`.
7. O agente confirma a mudança de linha (`line_before` → `line_after`), apresenta o resultado e chama `sap_gui_debug_finish`, deixando a sessão SAP GUI e todos os breakpoints do consultor intactos.
