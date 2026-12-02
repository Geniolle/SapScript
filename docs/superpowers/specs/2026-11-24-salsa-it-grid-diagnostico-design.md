# Agente Salsa IT — grelha do diagnóstico

## Objetivo

Organizar os seis cartões de dados extraídos em duas linhas previsíveis de três colunas.

## Layout aprovado

- Linha 1: `Utilizador SAP`, `Utilizador de Referência`, `Solicitante (Jira)`.
- Linha 2: `Ambiente(s)`, `Estado Operacional`, `Dependência Identificada`.
- As três colunas têm largura igual em ecrãs largos.
- Em ecrãs estreitos, os cartões empilham sem criar deslocamento horizontal.
- Conteúdo, pesquisa RH, IDs, eventos e comportamento dos cartões permanecem iguais.

## Abordagens

- Escolhida: uma grelha explícita com ordem DOM correspondente às duas linhas.
- Rejeitada: duas grelhas independentes, porque duplica estrutura sem benefício visual.

## Aceitação

No modal largo, a primeira linha contém exatamente os três cartões destacados. A segunda linha contém Ambiente, Estado e Dependência. A pesquisa RH e os restantes comportamentos continuam funcionais.
