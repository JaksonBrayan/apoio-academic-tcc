# Etapa TCC Final

Fontes. Manual de Instruções e Normas para TCC, 2º semestre de 2025, itens 8, 9, 15, 16 e Tabela 3. Checklist do TCC Final. Regras de `regras.json` com etapa Todas, Final ou Preliminar e Final.

## Sumário

- O que é esta etapa
- Estrutura
- Conteúdo de cada seção
- Formatação geral
- Entrega e pontos sem volta
- Checagem antes do depósito

## O que é esta etapa

A pesquisa está concluída. Os resultados aparecem completos e discutidos, e a conclusão responde ao objetivo. O TCC usa o Template do TCC e tem todos os elementos da Tabela 3. O título agora é definitivo e não muda depois da defesa (R152).

## Estrutura

| Parte | Elementos | Inserção |
|---|---|---|
| Pré-textual | Folha de rosto, Título, Resumo (ou Sumário Executivo em Gestão de Projetos), Palavras-chave | Obrigatório |
| Pré-textual | Título em inglês ou espanhol, Abstract ou Resumen, Keywords ou Palabras Clave | Opcional |
| Textual | Introdução, Metodologia (ou Material e Métodos), Resultados e Discussão, Conclusão ou Considerações Finais | Obrigatório |
| Pós-textual | Agradecimentos | Opcional |
| Pós-textual | Referências | Obrigatório |
| Pós-textual | Apêndice(s), Anexo(s) | Opcional |

Qualquer seção fora dessa lista é Crítico pela R160. Introdução e Metodologia podem ser a mesma versão dos Resultados Preliminares ou uma versão atualizada.

## Conteúdo de cada seção

| Seção | O que conferir | Regras |
|---|---|---|
| Título | Até 15 palavras, sem expressões redundantes, negrito, centralizado, só a primeira letra maiúscula | R064 a R066, R152, R159 |
| Folha de rosto | Autores por extenso separados por ponto e vírgula, sobrescritos de endereço, asterisco só no primeiro autor, endereços em Arial 9 | R067 a R071 |
| Resumo | Frase introdutória de contexto, objetivo, metodologia, principais resultados e conclusão. Pretérito perfeito, até 250 palavras, parágrafo único, sem citações | R072 a R077 |
| Palavras-chave | De três a cinco, diferentes das palavras do título, separadas por ponto e vírgula, com ponto final | R078 |
| Introdução | Contexto pela literatura, problema, justificativa, objetivo no último parágrafo, até duas páginas | R080 a R086, R163, R164 |
| Metodologia | Pretérito perfeito impessoal, reprodutível, tipo e delineamento, coleta e análise, CAAE quando houver | R087 a R095, R161, R162 |
| Resultados e Discussão | Resultados completos, discutidos à luz da literatura, com limitações e pontos positivos. Subtítulos iguais aos da Metodologia | R096 a R104 |
| Conclusão ou Considerações Finais | Resposta inequívoca ao objetivo, sucinta, sem citações, sem tabelas ou figuras, sem repetir resultados | R105 a R111 |
| Agradecimentos | Até três linhas, sem nomes de empresas, instituições ou pessoas sem autorização documentada | R112 |
| Referências | Ordem alfabética, Arial 11, espaçamento simples, à esquerda, formato por tipo de obra | R113 a R123 |
| Apêndices e Anexos | Apêndice A. Título, numeração de figuras e tabelas reiniciada | R133 a R136 |

Na Conclusão escolha o nome pela função. Conclusão quando responde ao objetivo com os principais resultados. Considerações Finais quando traz reflexões a partir dos resultados (R109). Limitações da pesquisa entram na conclusão com sugestões para estudos futuros. Resultados negativos ou inesperados são válidos quando os dados são originais e não manipulados.

## Formatação geral

| Item | Norma | Regras |
|---|---|---|
| Papel e margens | A4 retrato, 2,5 cm em todas as margens | R001, R002 |
| Fonte | Arial 11 preta no texto. Arial 9 nos endereços, notas de rodapé e número de página | R003, R004 |
| Parágrafo | Justificado, recuo de 1,25 cm na primeira linha, espaçamento 1,5 nas seções textuais | R005, R008, R017 |
| Espaçamento simples | Folha de rosto, título, resumo, palavras-chave, legendas, fontes, notas, tabelas e referências | R015, R016, R018 |
| Títulos de seção | Negrito, à esquerda, sem recuo, sem numeração | R010 |
| Subtítulos | Negrito, recuo de 1,25 cm | R011, R093 |
| Paginação | Arábica, canto inferior, Arial 9, contando desde a folha de rosto | R007, R136 |
| Extensão | Até 30 páginas com apêndices e anexos. Até 50 em Data Science e Analytics e Engenharia de Software com implementação de algoritmo | R013, R014 |
| Figuras | Chamada no parágrafo anterior, legenda abaixo com Figura N. sem ponto final, fonte logo abaixo | R027 a R040 |
| Tabelas | Feitas no Word ou Excel, título acima, fonte abaixo, só bordas horizontais do cabeçalho e do fim, sem cores e sem negrito | R041 a R055 |
| Quadros | Não são permitidos | R056 |
| Equações | Editor de equações do Word, chamada como eq. (1), número à direita, explicação dos termos logo abaixo iniciando em minúscula | R057 a R063 |

Para a paginação o manual fala em canto inferior direito no item 16.1 e em canto inferior externo na Tabela 4. Em documento de impressão só frente, os dois coincidem.

## Entrega e pontos sem volta

A entrega do TCC dentro do prazo libera o agendamento da defesa. O aluno deposita pelo MBX, Sistema de TCCs.

- TCC em Word e em PDF, identificados com o nome completo, revisados pelo orientador (R143, R144).
- Resultado do FDE ou parecer do Comitê de Ética, em PDF (R140).
- Para trabalhos de viabilidade econômica, a planilha em Excel com investimento, custos, receitas, fórmulas dos indicadores e fluxo de caixa.

Depois de entregar, não é possível trocar os arquivos. Depois de agendar, não é possível mudar data ou horário. Avise o aluno disso antes de ele confirmar.

Trabalho fora das normas pode ser rejeitado pela Coordenação ou ter a nota reduzida pela banca.

## Checagem antes do depósito

Use esta ordem quando o aluno pedir uma revisão completa do Final.

1. Confirmar a etapa e rodar `scripts/conferir_docx.py --etapa final` se houver .docx e execução de código.
2. Conferir as regras de Julgamento ligadas à coerência entre título, objetivo, método, resultados e conclusão (R145 a R149).
3. Conferir as citações e a lista de referências (R115, R116, R121). Formato certo não prova que a obra existe. Referência que não puder ser verificada fica marcada como não verificada.
4. Conferir que não sobrou nenhuma instrução do template, marcador ou comentário (R142).
5. Lembrar o aluno de conferir o PDF exportado. Margens, número de páginas e quebras só se confirmam no documento renderizado.
