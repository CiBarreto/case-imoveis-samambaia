# Skill de IA para Busca e Comparação de Imóveis (Samambaia-DF)

> Case técnico: construção colaborativa de uma **Claude Skill** — um agente de IA
> reutilizável que extrai dados de anúncios de aluguel, aplica um sistema de
> pontuação ponderado e mantém uma planilha comparativa viva, tudo via
> conversa em linguagem natural com uma usuária não-técnica.

📄 **Quer só instalar e usar?** Pule direto para o
[guia passo a passo (COMO_USAR.md)](./COMO_USAR.md).

---

## Contexto

Este repositório documenta uma skill construída ao longo de uma sessão real de
uso do Claude (assistente de IA da Anthropic) para resolver um problema
concreto: comparar dezenas de anúncios de apartamentos para alugar em
Samambaia (Brasília-DF) sem depender de anotações manuais espalhadas ou
julgamento inconsistente entre um imóvel e outro.

O que começou como "analisa esses dois links pra mim" virou, ao longo da
conversa, um sistema com:

- **Extração automatizada** de dados de anúncios (OLX, DFImóveis) via
  navegador, contornando bloqueio de bots que os sites impõem a acesso
  automatizado direto;
- **Uma planilha viva** (`.xlsx`) com 28 colunas, fórmulas nativas do Excel
  (sem código externo rodando por trás — a lógica de pontuação vive dentro
  do próprio arquivo) e formatação condicional para sinalização visual;
- **Um motor de pontuação ponderado** com 8 critérios e 7 regras de
  eliminação automática, calibrado e recalibrado várias vezes em conversa
  direta com a usuária;
- **Uma skill reutilizável** (`SKILL.md` + scripts) — não um script
  descartável, mas uma capacidade persistente que qualquer sessão futura do
  Claude, neste projeto, consegue invocar de novo.

Não é um projeto de portfólio "de araque" — é a transcrição real de como a
solução evoluiu, erro por erro, pergunta por pergunta.

---

## Por que isso é um case interessante

A parte tecnicamente mais rica deste trabalho não é a extração de dados em
si (relativamente direta), mas a **engenharia por trás de fazer um agente de
IA colaborar com um usuário não-técnico para chegar numa ferramenta
confiável** — incluindo os erros cometidos e como foram detectados e
corrigidos. Alguns destaques:

### 1. Ambiente sem Python → replicar a lógica em outra stack sem perder fidelidade

O ambiente de execução não tinha Python disponível (só o stub da Microsoft
Store). A solução foi usar Node.js + [`exceljs`](https://github.com/exceljs/exceljs)
como substituto, replicando exatamente a mesma estrutura de fórmulas que
seria gerada por `openpyxl`. Isso incluiu lidar com uma particularidade do
formato `.xlsx`: funções mais recentes do Excel como `MINIFS`/`MAXIFS`
precisam do prefixo `_xlfn.` quando escritas por uma biblioteca externa (não
pelo próprio Excel), senão o arquivo abre com `#NOME?` em vez de calcular.

### 2. Bug sutil: string vazia `""` não é a mesma coisa que célula vazia

Uma célula Excel genuinamente vazia é tratada como `0` em contas
matemáticas. Mas uma célula com uma **string vazia** (`""`) — que é o que
várias bibliotecas escrevem por padrão quando o valor de origem é
`undefined` — quebra fórmulas como `INT(H/100)` com erro `#VALOR!`. Esse
erro apareceu de forma enganosa: como a fórmula da coluna de Rank dependia
transitivamente da coluna de Pontuação, um único `#VALOR!` em qualquer
célula do intervalo contaminava a coluna inteira via `RANK(...)`, fazendo
parecer que *todo* o sistema de rank tinha quebrado quando na verdade eram
só 3 células malformadas. Diagnosticado isolando o range afetado e
comparando com uma reconstrução limpa.

### 3. Regras de formatação condicional colidindo silenciosamente

Ao adicionar novas regras de destaque visual (cinza para "descartar",
vermelho/laranja para "atenção"), duas regras diferentes acabaram herdando a
mesma prioridade (`priority: 1`), o que é inválido no formato OOXML e fez o
Excel simplesmente não aplicar a formatação nova — sem erro visível, só
"não funcionou". A correção não foi só ajustar prioridades manualmente, mas
**redesenhar a regra de destaque como uma fórmula autocontida**, que
recalcula as condições de eliminação do zero em vez de depender do
resultado de outra fórmula — mais verboso, porém resiliente a qualquer erro
em cascata de outra coluna.

### 4. Levantamento de requisitos iterativo com um "cliente" não-técnico

Quando a usuária propôs uma reestruturação completa do sistema de
pontuação (pesos, sub-pontos, bônus combinados), a resposta não foi
implementar direto — foi **auditar a matemática da proposta antes de
codificar**: os pesos declarados de algumas categorias não batiam com o
máximo real alcançável pelos sub-critérios listados, e uma categoria tinha
um item duplicado (sugerindo um item ausente por erro de digitação). Voltar
essas inconsistências para confirmação evitou implementar uma lógica de
pontuação inconsistente sem que ninguém percebesse.

### 5. Controle de qualidade proativo pego pela própria usuária (e daí auditoria completa)

Ao migrar uma coluna de nota manual (0–4) para uma classificação categórica
derivada de texto livre ("Formas de Garantia" → Fiador/Caução/Seguro
Fiança/Outros), um erro de classificação passou despercebido numa primeira
tentativa — e foi a usuária quem notou. Isso motivou uma **auditoria
sistemática linha por linha**, comparando o texto original com a
classificação atribuída, que revelou mais 7 erros semelhantes (incluindo um
causado pela própria tentativa de correção anterior). O processo documentado
no `SKILL.md` agora inclui essa auditoria como etapa obrigatória — negações
como *"sem fiador tradicional"* são uma armadilha real de correspondência
ingênua por palavra-chave.

### 6. Skill como capacidade persistente, não script descartável

Depois de toda a lógica validada, o material foi formalizado como uma
[Claude Skill](https://www.anthropic.com/news/skills) — um pacote de
instruções (`SKILL.md`) + scripts + molde de planilha que o Claude carrega
sob demanda. Isso expôs um problema de **escopo de armazenamento**: a
primeira versão ficou salva num diretório de cache específico daquela
sessão de conversa, invisível para sessões futuras. O diagnóstico (buscar
no sistema de arquivos por todas as cópias existentes) revelou que o local
correto para uma skill "de projeto" é `.claude/skills/<nome>/` dentro do
repositório — e que faltava também o *frontmatter* YAML (`name`/`description`)
necessário para o Claude descobrir a skill automaticamente.

### 7. Autorização explícita antes de tocar em dados sensíveis do usuário

Um dos requisitos foi tentar revelar telefones mascarados usando a extensão
**Claude in Chrome** (que dá acesso à sessão logada real do navegador do
usuário). Em vez de fazer isso silenciosamente sempre que possível, a skill
foi desenhada para **sempre perguntar explicitamente** antes — e informar
que a funcionalidade depende de uma extensão específica instalada, evitando
o cenário de o usuário achar que algo quebrou quando na verdade a
pré-condição simplesmente não estava satisfeita.

---

## Como funciona (visão geral)

```
Usuário manda link(s) de anúncio
        │
        ▼
Claude tenta acessar o anúncio (nesta ordem):
  1. web_fetch direto            → geralmente bloqueado por anti-bot
  2. busca por trechos do título → nem sempre acha o anúncio exato
  3. navegador (Claude Browser)  → funciona na prática pra OLX/DFImóveis
        │
        ▼
Extrai e mapeia os dados pras 28 colunas da planilha
(nunca inventa dado ausente — sinaliza em "VERIFICAR")
        │
        ▼
Escreve a linha + fórmulas de pontuação (nativas do Excel)
        │
        ▼
Reordena fisicamente as linhas por pontuação
(eliminados sempre no final, marcados "EXC")
        │
        ▼
Entrega a planilha atualizada ao usuário
```

### Sistema de pontuação (máximo ≈170 pontos)

| Critério | Peso | Detalhe |
|---|---|---|
| Piscina | 30 | Sim = 30 pts |
| Localização (quadra) | 25 | Varia por série/quadra específica — ver `SKILL.md` |
| Quartos | 25 | 2+ = 25 pts, 1 = 10 pts |
| Garantia | 20 | Fiador=20, Caução=10, Seguro Fiança=5 |
| Armários | até 25 | Cozinha +15, Quarto +10, Sala **−5** (penalidade) |
| Valor (aluguel+condomínio) | 15 | Normalizado pelo grupo — mais barato pontua mais |
| Vista livre | 10 | Livre=10, Meio=5, Sem vista=−5 |
| Vaga de garagem | 10 | Sim = 10 pts |
| **Bônus especial** | +10 | Combo específico (piscina + 2+ quartos + armários + fiador + vista livre + boa localização) |
| Restrição a pet | −10 | Penalidade |

### Eliminação automática (7 critérios)

Qualquer um destes zera a pontuação do imóvel e o joga pro final da lista,
sem intervenção manual:

1. Quadra na série 500 ou 600
2. Quadra ímpar terminada em 05+ nas séries 100–400
3. Marcado como indisponível (anúncio expirado)
4. Publicado há 90+ dias
5. Sem piscina confirmada
6. Aluguel + condomínio acima de R$ 1.900
7. Sem armário de cozinha confirmado

---

## Estrutura deste repositório

```
├── README.md                          # este arquivo
├── skill/
│   ├── SKILL.md                       # definição completa da skill (regras, fluxo, pontuação)
│   ├── scripts/
│   │   ├── build_template.py          # gera a planilha do zero
│   │   └── add_property.py            # adiciona um imóvel à planilha existente
│   └── assets/
│       └── template_comparativo_imoveis.xlsx   # molde em branco, pronto pra usar
└── exemplo/
    └── comparativo_imoveis_exemplo.xlsx        # planilha preenchida com 4 imóveis FICTÍCIOS
                                                  # (nomes, telefones e links inventados)
                                                  # — demonstra o sistema de pontuação,
                                                  # o destaque cinza de eliminados e o
                                                  # bônus especial funcionando
```

> **Nota sobre os dados**: os 32 imóveis reais analisados durante a sessão
> original (com telefones e observações pessoais da usuária) **não estão
> neste repositório** — só a skill em si e um exemplo com dados
> inteiramente fictícios, para preservar a privacidade dela.

---

## Stack técnica

- **Claude (Anthropic)** como agente orquestrador, guiado pela definição da
  skill em `SKILL.md`
- **Node.js + exceljs** (e `openpyxl` como alternativa em Python, conforme
  documentado na skill) para geração/edição do `.xlsx`
- **Fórmulas nativas do Excel** (`IF`, `RANK`, `MINIFS`/`MAXIFS`,
  formatação condicional por expressão) como "motor de regras" — a lógica
  de pontuação roda dentro da própria planilha, não em código externo
- **Automação de navegador** (Claude Browser / Claude in Chrome) para
  extração de dados de sites com proteção anti-bot

---

## O que eu faria diferente com mais tempo

- Mover o motor de pontuação de fórmulas Excel para uma pequena biblioteca
  testável (a lógica embutida em fórmula é poderosa para o usuário final
  mexer diretamente, mas frágil pra evoluir sem testes automatizados —
  vários dos bugs descritos acima só foram pegos por inspeção manual).
- Adicionar testes automatizados para as regras de pontuação/eliminação
  (hoje a validação é feita recalculando em JS e comparando manualmente).
- Persistir a reordenação de linhas como uma operação idempotente separada
  da escrita de dados, em vez de acoplada ao script de inserção.
