# Controlo seguro do worker pelo cockpit

## Intenção

Permitir que qualquer utilizador do cockpit clique no estado do worker, no rodapé esquerdo, e escolha `Ligar`, `Desligar` ou `Reiniciar`. Cada ação deve controlar o worker Windows real e só terminar quando o estado pedido for confirmado.

Quando existir um job em execução, `Desligar` e `Reiniciar` entram em espera. O worker deixa de aceitar novos jobs, termina o job atual e só depois executa a ação. A interface informa claramente essa espera.

## Restrições de segurança

- Não abrir portas no computador Windows.
- Não criar servidor HTTP local nem permitir ligações de entrada.
- Não alterar Windows Defender, firewall, políticas, registo ou exceções de segurança.
- Não executar comandos enviados pelo servidor.
- Aceitar somente as ações enumeradas `start`, `stop` e `restart`.
- Reutilizar `WORKER_TOKEN`; nunca expor o token ao browser ou aos logs.
- Toda comunicação parte do Windows para a API já existente.
- Qualquer utilizador que já tenha acesso ao cockpit pode pedir uma ação.
- A API rejeita pedidos cross-site usando os cabeçalhos de origem disponíveis e usa o controlo de acesso já existente no nginx.
- Não existe auditoria nominal até o nginx encaminhar uma identidade autenticada confiável à aplicação.

## Abordagens consideradas

### 1. Reutilizar `start_worker_auto.ps1` como controlador — escolhida

O PowerShell existente continua ativo quando `worker.py` está desligado. Ele consulta a API, controla apenas o processo conhecido do worker e confirma o resultado. Não exige porta, serviço Windows novo ou alteração de segurança.

### 2. Serviço HTTP no Windows

Permitiria chamadas diretas do servidor, mas exigiria entrada de rede, firewall e maior superfície de ataque. Rejeitada.

### 3. Protocolo `sap-worker://`

O comportamento atual depende do navegador e do computador de quem clicou. Não garante controlo do worker central, desligamento ou confirmação. Será removido do fluxo de controlo.

## Componentes

### Interface

O bloco `Ambiente Atual` torna-se clicável e abre um menu compacto:

- `Ligar`
- `Desligar`
- `Reiniciar`

As opções incompatíveis com o estado atual ficam desativadas. A ação exige uma confirmação curta antes do envio.

Enquanto `Desligar` ou `Reiniciar` aguarda o job atual, o menu mostra `Cancelar ação pendente`. O cancelamento só é aceite antes do controlador iniciar a mudança do processo. Ao cancelar, o worker volta a aceitar novos jobs.

Estados apresentados:

- `Online`
- `Offline`
- `Job em execução`
- `A desligar após o job`
- `A reiniciar após o job`
- `A ligar`
- `Controlador indisponível`
- `Erro no controlo`

Mensagem durante espera:

> Existe um job em execução. O worker não aceitará novos jobs. A ação será concluída quando o job atual terminar.

A interface consulta o estado periodicamente e mostra o resultado confirmado. Fechar a página não cancela a ação.

### API

A API mantém um único estado de controlo persistente:

- ação pedida;
- estado da ação;
- instante do pedido e atualização;
- identificador monotónico do comando;
- nome do controlador;
- mensagem segura de resultado;
- heartbeat do controlador;
- heartbeat e estado do worker;
- indicação de job ativo.

Rotas propostas:

- `GET /api/worker/control/status`: estado combinado para a interface.
- `POST /api/worker/control/commands`: recebe somente `start`, `stop` ou `restart`.
- `POST /api/worker/control/commands/{id}/cancel`: cancela somente um comando ainda em `waiting_for_job`.
- `GET /api/worker/controller/command`: consulta autenticada pelo controlador Windows.
- `POST /api/worker/controller/heartbeat`: heartbeat e confirmação autenticados.
- `POST /api/worker/controller/commands/{id}/result`: resultado autenticado.

O pedido do browser não contém `WORKER_TOKEN`. As rotas do controlador exigem esse token.

### Controlador Windows

`start_worker_auto.ps1` passa a possuir o ciclo de vida de `worker.py`. O filho é iniciado de forma assíncrona para o supervisor continuar a consultar comandos:

1. Envia heartbeat à API.
2. Consulta a ação desejada.
3. Verifica o processo filho conhecido e o PID registado.
4. Inicia somente `worker.py` pelo Python já validado no projeto.
5. Pede saída normal ao filho e termina somente o PID que ele próprio iniciou e validou.
6. Confirma o estado real à API.

Não recebe caminhos, argumentos ou comandos arbitrários da API.

### Espera segura do job

Ao pedir `stop` ou `restart`:

1. A API grava a ação como `waiting_for_job` quando existe job ativo.
2. A criação do comando e o bloqueio de novos claims usam a mesma transação SQLite.
3. `/api/worker/jobs/next` deixa de atribuir novos jobs especificamente a esse worker.
4. O job atual continua sem interrupção.
5. Quando o job termina, `/api/worker/jobs/next` devolve a instrução de saída normal ao `worker.py`.
6. O controlador confirma a saída do filho. Nunca força terminação enquanto existir job SAP ativo ou estado por reconciliar.
7. Em `restart`, inicia um novo filho e aguarda heartbeat.
8. Em `stop`, mantém o controlador ativo e o worker desligado.

Se o processamento SAP terminar, mas a conclusão do job falhar por rede, a ação permanece em espera de reconciliação. A interface mostra esse estado; nenhum timeout força o processo.

Um novo comando não substitui silenciosamente outro em curso. A API responde `409` enquanto houver ação pendente.

O cancelamento usa a mesma transação do estado de drenagem. Se o controlador já tiver iniciado a ação, a API responde `409` e mantém a ação original.

## Persistência e concorrência

Uma nova tabela SQLite `worker_control` guarda uma única linha de estado, versão e comando monotónico. O claim de jobs e as transições de drenagem usam `BEGIN IMMEDIATE`. Reiniciar a API não perde uma ação pendente. Apenas um comando fica ativo por vez.

Os heartbeats `controller_last_seen` e `worker_last_seen` são distintos e persistentes. Cada resultado contém `command_id`; uma confirmação antiga nunca conclui um comando novo.

## Falhas

- Controlador sem heartbeat: mostrar `Controlador indisponível` e não declarar ação concluída.
- Worker sem heartbeat após `start`: marcar erro com mensagem curta. O timeout serve apenas para confirmar o arranque.
- API indisponível: controlador mantém o estado local atual e tenta novamente; não muda o worker por suposição.
- Job falha: a espera termina quando o job sai de `running`; depois a ação pedida continua.
- Processo já no estado pedido: concluir de forma idempotente.
- PID inválido ou pertencente a outro processo: não terminar e reportar erro.

## Testes e aceitação

- O menu abre ao clicar no rodapé e fecha por Escape, clique exterior e seleção.
- Navegação por teclado e atributos ARIA permanecem funcionais.
- A API aceita somente três ações válidas.
- O browser nunca recebe o `WORKER_TOKEN`.
- `stop` e `restart` bloqueiam novas atribuições durante um job ativo.
- O job ativo termina antes do processo ser encerrado.
- `start`, `stop` e `restart` são idempotentes.
- Um segundo comando concorrente recebe `409`.
- O cancelamento pendente reabre os claims; cancelamento tardio recebe `409`.
- Heartbeat ausente nunca aparece como sucesso.
- Testes PowerShell simulam processos; não encerram processos reais.
- Testes Python cobrem estado, persistência, autenticação e transições.
- Teste JavaScript cobre menu, mensagens e polling.
- Validação manual confirma os três comandos no computador autorizado, sem alterar firewall ou Defender.
- As funções PowerShell de decisão e validação de PID são testadas com o PowerShell existente, sem nova dependência.

## Fora do escopo

- Acesso remoto genérico ao computador.
- Terminal web ou execução de PowerShell arbitrário.
- Controlo de SAP GUI fora do ciclo do worker.
- Alteração de firewall, Defender, políticas ou serviços Windows.
- Controlo de vários computadores nesta primeira versão.

## Implantação e reversão

Implantar em fases:

1. API compatível com o worker atual.
2. Controlador Windows, somente quando não existir job ativo.
3. Confirmar heartbeat do novo controlador.
4. Frontend e remoção do fluxo `sap-worker://`.

Manter backup dos ficheiros alterados. A reversão ocorre na ordem inversa. O fluxo `sap-worker://` só é removido após o novo controlador estar confirmado.
