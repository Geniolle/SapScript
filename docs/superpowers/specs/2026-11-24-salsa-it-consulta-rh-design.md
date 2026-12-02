# Agente Salsa IT — consulta RH pelo número de colaborador

## Intenção

Permitir que o operador introduza manualmente um número de colaborador, como `81000753`, no diagnóstico do ticket Jira e consulte os dados de RH necessários para preparar a criação de um utilizador SAP.

## Comportamento aprovado

- Adicionar um ícone de pesquisa junto ao campo atualmente apresentado como `Utilizador SAP`.
- Aceitar um PERNR com até oito dígitos.
- Ao acionar a pesquisa, reutilizar o job assíncrono existente `hr_lookup`.
- Consultar RH somente em PRD e somente para leitura nas tabelas `PA0002` e `PA0105`.
- Apresentar nome, apelido, email e utilizador SAP sugerido.
- Guardar PERNR, dados encontrados e utilizador sugerido na análise do ticket.
- Restaurar esses dados quando o modal for fechado e aberto novamente.
- Mostrar estados claros de pesquisa, colaborador não encontrado e erro técnico.

## Limites

- A pesquisa não cria nem altera utilizadores SAP.
- A pesquisa não escreve no Jira nem no SAP.
- Não consulta outros dados de RH além dos já devolvidos pelo serviço existente.
- Não inicia automaticamente o fluxo de criação de utilizador.
- Não adiciona dependências.

## Abordagens consideradas

1. **Consulta e persistência no ticket — escolhida.** Reutiliza o serviço RH existente e mantém os dados após fechar o modal.
2. **Consulta apenas no frontend.** Menor alteração, mas perde os dados ao fechar o modal.
3. **Abrir o fluxo completo de criação.** Reutiliza o fluxo inteiro, mas remove o operador do contexto do diagnóstico.

## Implementação prevista

- Frontend: botão de pesquisa, estado de carregamento e bloco compacto com os dados RH.
- API: endpoint específico do ticket para iniciar/associar a consulta ou persistir o resultado validado.
- Persistência: campos RH dentro de `extracted_data_json`, sem alteração de esquema SQLite.
- Worker/RFC: reutilizar `hr_lookup`; não duplicar acesso às tabelas SAP.
- Testes: validação das rotas, persistência/readback e comportamento JavaScript relevante.
- Runtime: atualizar cache-busting de `cockpit.agent.js` e reiniciar o container após alterações.

## Aceitação

Ao pesquisar `81000753`, o modal mostra os dados devolvidos pelo RH e o utilizador SAP sugerido. Após fechar e reabrir o ticket, os mesmos dados continuam disponíveis. Nenhuma escrita SAP ou Jira ocorre.
