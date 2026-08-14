# Como usar esta skill no seu Claude

Guia passo a passo para instalar e usar a skill **imoveis-samambaia** a
partir deste repositório. Existem dois caminhos, dependendo de qual versão
do Claude você usa — escolha o seu:

- **[Caminho A — Claude Desktop ou Claude Code](#caminho-a--claude-desktop-ou-claude-code-recomendado)**
  (app instalado no computador, skill de projeto)
- **[Caminho B — Claude.ai pelo navegador](#caminho-b--claudeai-pelo-navegador)**
  (site claude.ai, skill pessoal)

Depois de instalar por qualquer um dos dois, pule para
[Usando no dia a dia](#usando-no-dia-a-dia) e
[Extensão Claude in Chrome (opcional)](#extensão-claude-in-chrome-opcional).

---

## Pré-requisitos

- Uma conta com acesso ao Claude (Anthropic) — Desktop, Code ou claude.ai.
- **Python 3 com a biblioteca `openpyxl`** instalada, para os scripts que
  criam/editam a planilha:
  ```bash
  pip install openpyxl
  ```
  Se não tiver Python disponível no seu computador, sem problema — o
  `SKILL.md` documenta uma alternativa usando Node.js (`npm install
  exceljs`), e o Claude consegue seguir esse caminho sozinho.
- Baixar este repositório:
  ```bash
  git clone https://github.com/CiBarreto/case-imoveis-samambaia.git
  ```
  (ou clique em **Code → Download ZIP** na página do GitHub, se preferir
  não usar linha de comando)

---

## Caminho A — Claude Desktop ou Claude Code (recomendado)

Esse é o caminho usado durante a construção original da skill.

1. **Crie (ou use) uma pasta de projeto** no seu computador — pode ser uma
   pasta vazia, ex: `C:\Users\voce\Documents\meus-imoveis\`.

2. **Copie a pasta `skill/`** deste repositório para dentro do seu projeto,
   **renomeando** para `imoveis-samambaia`:
   ```
   meus-imoveis/
   └── .claude/
       └── skills/
           └── imoveis-samambaia/     ← conteúdo de skill/ deste repo, renomeado
               ├── SKILL.md
               ├── scripts/
               │   ├── build_template.py
               │   └── add_property.py
               └── assets/
                   └── template_comparativo_imoveis.xlsx
   ```
   O nome da pasta (`imoveis-samambaia`) precisa ser exatamente esse — é
   assim que o Claude identifica e lista a skill.

3. **Abra o Claude Desktop ou Claude Code** com essa pasta (`meus-imoveis/`)
   como diretório de trabalho da conversa.

4. Pronto — a skill já fica disponível automaticamente nessa pasta, em
   qualquer conversa nova. Vá para [Usando no dia a dia](#usando-no-dia-a-dia).

---

## Caminho B — Claude.ai pelo navegador

No site claude.ai, skills pessoais são instaladas via upload, não por pasta
de projeto:

1. No repositório baixado, entre na pasta `skill/` e **compacte o conteúdo
   dela em um `.zip`** (o zip deve conter `SKILL.md`, `scripts/` e
   `assets/` diretamente dentro dele — não uma pasta `skill` dentro do
   zip).
2. No claude.ai, vá em **Configurações → Capacidades → Skills**.
3. Clique em **adicionar/carregar skill** e envie o `.zip` criado.
4. Dê um nome caso seja pedido (ex: `imoveis-samambaia`) e confirme.
5. A skill fica disponível nas suas conversas dali em diante.

> Esse caminho pode variar um pouco conforme a Anthropic atualiza a
> interface do claude.ai — se não achar exatamente essas opções, procure
> por "Skills" nas configurações da sua conta.

---

## Usando no dia a dia

1. Comece uma conversa nova (no projeto configurado, ou no claude.ai com a
   skill instalada).
2. Mande um ou mais **links de anúncio de aluguel** em Samambaia (Sul ou
   Norte), de OLX, DFImóveis, QuintoAndar, WImóveis ou site de imobiliária.
   Não precisa pedir nada especial — o Claude reconhece pela descrição da
   skill. Se quiser garantir, pode pedir explicitamente: *"usa a skill
   imoveis-samambaia pra analisar esses links"*.
3. Se for a primeira vez, o Claude cria a planilha do zero a partir do
   molde (`template_comparativo_imoveis.xlsx`). Nas próximas vezes, ele
   atualiza a planilha existente.
4. O Claude tenta acessar cada anúncio automaticamente (via navegador) e
   preenche os dados que conseguir confirmar. Campos que não aparecem
   claramente no anúncio ficam em branco e são sinalizados na coluna
   **VERIFICAR** — o Claude não inventa dado.
5. No final, você recebe o arquivo `.xlsx` atualizado, com a pontuação e o
   ranking já calculados.

### Ficar logada nos sites de origem ajuda (mas não é obrigatório)

Você **não precisa** estar logada em nada para a extração básica funcionar
(preço, metragem, quadra, características, etc. vêm do texto público do
anúncio). Onde fazer login importa é especificamente para **revelar
telefones mascarados** (ex: "(61) 3541-3..."), que o OLX só mostra
completos para usuários logados. Para isso, veja a seção abaixo.

---

## Extensão Claude in Chrome (opcional)

Alguns anúncios mostram o telefone mascarado até alguém clicar em "Exibir
telefone" **logado** no site. A skill sabe lidar com isso usando a extensão
**Claude in Chrome**, que dá ao Claude acesso ao seu navegador Chrome real
— com as sessões em que você já está logada — em vez do navegador isolado
padrão que ele usa por default.

### O que fazer

1. **Instale a extensão Claude in Chrome** na Chrome Web Store (procure por
   "Claude for Chrome" ou acesse pelas configurações da sua conta Claude).
2. **Conecte a extensão** à sua conta Claude, seguindo as instruções da
   própria extensão.
3. **Fique logada normalmente no OLX** (ou outro site do anúncio) no seu
   Chrome — do jeito que você já usaria o site no dia a dia.
4. Quando mandar links pra skill analisar, se algum telefone aparecer
   mascarado, **o Claude vai te perguntar** se você topa que ele tente
   revelar o número usando essa sessão logada — e vai deixar claro que isso
   depende da extensão estar instalada e conectada. Você decide na hora,
   não precisa configurar nada antes além de ter a extensão pronta.
5. Se você **não tiver a extensão** ou preferir não usar, é só responder
   que não — a skill continua funcionando normalmente, só que o telefone
   fica com o trecho visível mesmo (ex: "(61) 3541-3...") e isso fica
   anotado na planilha.

### Por que a skill pergunta em vez de tentar sozinha

Acessar sua sessão logada é uma ação que dá ao Claude uma visão do que você
vê no seu próprio navegador. Por isso a skill **nunca faz isso
silenciosamente** — sempre pergunta antes, uma vez por conversa, e nunca
faz login em seu nome (só usa uma sessão que você já autenticou).

---

## Problemas comuns

- **"A skill não aparece" / Claude não reconhece os links automaticamente**
  → confira se a pasta se chama exatamente `imoveis-samambaia` (Caminho A)
  e se está dentro de `.claude/skills/` na pasta que o Claude está usando
  como projeto. Tente pedir explicitamente pelo nome da skill.
- **Erro ao rodar os scripts Python** → confirme que `openpyxl` está
  instalado (`pip install openpyxl`) e que está usando `python3` (ou
  `python`, dependendo do seu sistema).
- **Anúncio não abre / bloqueado** → é esperado para alguns sites com
  proteção anti-bot; a skill tenta métodos alternativos automaticamente
  (busca, navegador). Em último caso, você pode colar o texto do anúncio
  direto na conversa.
- **Telefone continua mascarado mesmo logada** → confirme que a extensão
  Claude in Chrome está instalada *e conectada*, e que você está
  realmente logada no site naquele navegador.
