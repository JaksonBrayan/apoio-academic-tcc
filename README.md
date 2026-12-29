# Apoio Academic | TCC Pecege

Skill que revisa e corrige TCC e Business Case dos MBA e especializações do Pecege, entre eles USP/ESALQ, USP PRO e USP FMVZ, segundo as normas do manual das turmas 251 e 252, do 2º semestre de 2025.

Ela atende todas as etapas, do Projeto de Pesquisa aos Resultados Preliminares, à entrega do TCC, à defesa e à Versão Revisada. Confere formatação, limite de páginas, estrutura das seções, resumo, citações autor-ano, referências, figuras e tabelas, anonimato e similaridade. Aponta o que a banca e o orientador costumam devolver e entrega o trabalho com comentários no Word.

Material independente, feito pela Apoio Academic a partir do manual oficial. Não é produto da USP, da ESALQ nem do Pecege, e não tem chancela dessas instituições.

## Para o aluno, no Claude.ai

1. Baixe [dist/apoio-academic-tcc-usp-esalq.skill](dist/apoio-academic-tcc-usp-esalq.skill).
2. No Claude.ai, abra Configurações e Capacidades, ligue a execução de código e a criação de arquivos, e suba o arquivo em Skills.
3. Na conversa, descreva o que precisa e mande o .docx do trabalho. Não é preciso citar o nome da skill.

Funciona no plano gratuito. A conferência automática do .docx depende da execução de código estar ligada. Sem ela, a revisão é feita manualmente pela própria conversa, com menos alcance.

Quem preferir instalar pela página de plugins do Claude.ai pode usar Add e Add marketplace, informando este repositório.

## Para quem usa o Claude Code

```
/plugin marketplace add SEU-USUARIO/apoio-academic-tcc
/plugin install apoio-academic-tcc@apoio-academic
```

Troque `SEU-USUARIO` pelo dono do repositório no GitHub.

## O que tem aqui

| Caminho | O que é |
|---|---|
| `.claude-plugin/plugin.json` | Manifesto do plugin |
| `.claude-plugin/marketplace.json` | Catálogo, para instalar direto do GitHub |
| `skills/apoio-academic-tcc-usp-esalq/SKILL.md` | Roteiro da skill, com as etapas e o formato dos apontamentos |
| `skills/.../references/regras.json` | As 164 regras, cada uma com etapa, severidade, tipo, texto para o aluno e fonte no manual |
| `skills/.../references/*.md` | Guias por etapa, redação por seção, referências, leitura de parecer, defesa e assessoria |
| `skills/.../scripts/conferir_docx.py` | Confere o .docx e grava um comentário nativo do Word em cada problema |
| `skills/.../evals/` | Os oito casos de teste, no formato que o `claude plugin eval` lê |
| `dist/*.skill` | O pacote pronto para o aluno subir no Claude.ai |

## Como a conferência funciona

As 164 regras vêm do manual e se dividem em três tipos. As determinísticas, que são 97, o script confere sozinho no arquivo. As semideterminísticas e as de julgamento, que somam 67, dependem de leitura do texto e ficam com o assistente.

Cada apontamento sai com localização, requisito afetado, gravidade, correção proposta e fonte da regra. A gravidade é a do manual, entre Crítico, Ajustar e Recomendação.

A skill não inventa aprovação ética, número de CAAE, parecer, referência, autor nem resultado. Também não declara formatação conforme sem ter conferido o arquivo, e não confirma se uma referência existe de verdade.

## Rodar os testes

Precisa do Claude Code instalado.

```
claude plugin validate .
claude plugin eval skills/apoio-academic-tcc-usp-esalq/evals
```

## Uso e direitos

Uso educacional pelos alunos dos cursos atendidos. O manual oficial pertence às instituições e não está incluído neste repositório, nem reproduzido nele.

## Contato

Apoio Academic
WhatsApp (65) 99281-2138
jakson@apoioacademic.com.br
apoioacademic.com.br
