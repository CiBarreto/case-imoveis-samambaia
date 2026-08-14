---
name: imoveis-samambaia
description: Analisa anúncios de aluguel de apartamento (OLX, QuintoAndar, DFImóveis, WImóveis, sites de imobiliárias) em Samambaia (Sul/Norte), Brasília-DF, extrai os dados do imóvel e adiciona/atualiza uma linha numa planilha comparativa com sistema de pontuação ponderado (valor, quadra, piscina, quartos, armários, garagem, garantia, vista livre, PET). Use esta skill sempre que o usuário mandar um ou mais links de imóveis para alugar, pedir para "analisar imóvel", "adicionar na planilha de imóveis", "comparar apartamentos", mencionar "planilha de mudança" ou "comparativo_imoveis.xlsx", ou qualquer variação envolvendo procurar apartamento para alugar em Samambaia. Também use para criar a planilha do zero se o usuário ainda não tiver uma.
---

# Comparador de Imóveis — Samambaia (Aluguel)

Esta skill captura o fluxo completo de busca de apartamento para alugar em
Samambaia (Brasília-DF): dado um link de anúncio (ou vários), extrai as
informações do imóvel, aplica um sistema de pontuação ponderado calibrado
com o usuário, e grava/atualiza uma linha na planilha `comparativo_imoveis.xlsx`.

## Visão geral do fluxo

1. Verificar se o usuário já tem uma planilha (pediu para você editar um
   arquivo existente) ou se precisa criar uma nova a partir do molde
   (`assets/template_comparativo_imoveis.xlsx`).
2. Para cada link de imóvel recebido: tentar extrair o texto da página
   (ver "Como acessar o anúncio" abaixo).
3. Mapear as informações extraídas para as colunas da planilha (ver
   "Esquema de colunas" abaixo) — nunca inventar dado que não está no
   anúncio; deixe em branco e sinalize na coluna VERIFICAR (AB).
4. Adicionar a linha com `scripts/add_property.py` (ou manualmente, seguindo
   o mesmo padrão de formatação) e sempre rodar o `recalc.py` da skill xlsx
   em seguida para recalcular as fórmulas de pontuação.
5. Apresentar o arquivo atualizado ao usuário com `present_files`.

Se o usuário mandar vários links na mesma mensagem, processe todos e só
apresente o arquivo uma vez no final (não gere um arquivo por imóvel).

**Ambiente sem Python**: se `python3`/`python` não estiverem disponíveis no
ambiente (aconteceu numa sessão local Windows), use Node.js com o pacote
`exceljs` como alternativa — instale com `npm install exceljs --no-save` no
diretório de trabalho e replique a mesma lógica de `build_template.py` /
`add_property.py` (colunas, fórmulas, formatação condicional, validações).
As fórmulas usam `_xlfn.MINIFS`/`_xlfn.MAXIFS` (prefixo `_xlfn.` obrigatório
ao escrever xlsx fora do próprio Excel). **Importante**: nunca escreva string
vazia (`""`) em colunas usadas em contas matemáticas (Endereço, Nº Quartos,
Nota/Garantia) — uma célula "vazia mas com texto ''" quebra fórmulas tipo
`INT(H/100)` com `#VALOR!`. Deixe essas células genuinamente em branco
(`null`/omitido), nunca `""`.

## Como acessar o anúncio

Siga esta ordem, parando no primeiro método que funcionar:

1. **`web_fetch` direto na URL.** Funciona para a maioria dos sites de
   imobiliária, mas **tanto OLX quanto DFImóveis costumam bloquear** acesso
   automatizado (ROBOTS_DISALLOWED ou verificação anti-bot "Um momento...").
2. **Se bloqueado, tente `web_search`** por trechos únicos do título do
   anúncio ou pelo ID do anúncio — nem sempre encontra o anúncio exato mas
   pode achar a mesma unidade replicada em outro portal.
3. **Se ainda não conseguir, use o navegador (Claude Browser / Claude in
   Chrome).** Na prática, **navegar direto para a URL do anúncio e ler o
   texto da página (`get_page_text`) funciona tanto para OLX quanto para
   DFImóveis** mesmo quando `web_fetch` é bloqueado — é o caminho mais
   confiável nesta skill. Detalhes:
   - Se o usuário mencionar que já abriu o link numa aba, use
     `tabs_context_mcp` para localizar a aba e leia o conteúdo direto — não
     precisa navegar você mesmo.
   - **Nunca faça login em nome do usuário.** Se um telefone aparecer
     mascarado (ex: "(61) 3541-3...") e exigir clique em "Exibir telefone",
     **pergunte ao usuário** se ela topa que você tente revelar usando a
     sessão *dela já logada* no Claude in Chrome — ver seção "Revelar
     telefones completos" abaixo, que é obrigatória sempre que houver
     telefone mascarado (não pule essa pergunta).
   - Só abra fotos do anúncio se precisar confirmar piscina/armários E o
     usuário não tiver pedido para pular essa etapa. Se o usuário disser
     "não precisa olhar fotos", nunca mais abra fotos nessa sessão — apenas
     use o texto da descrição.
4. **Se nada funcionar**, peça ao usuário para colar o texto da descrição
   ou mandar print do anúncio.

### Revelar telefones completos — SEMPRE perguntar antes

Telefones em anúncios do OLX aparecem mascarados (ex: "(61) 3541-3...") até
alguém clicar em "Exibir telefone" estando logado. **Sempre que encontrar
pelo menos um telefone mascarado**, pergunte ao usuário (uma vez por
sessão, não uma vez por imóvel) algo como:

> "Alguns telefones aparecem mascarados no anúncio. Pra eu tentar revelar
> o número completo, preciso usar a extensão **Claude in Chrome** com o
> seu navegador já logado no OLX/site — você tem essa extensão instalada e
> conectada, e topa que eu tente? Se não tiver a extensão ou preferir não
> usar, eu sigo só com os números parciais visíveis."

A pergunta **precisa deixar claro que depende da extensão Claude in
Chrome** estar instalada e conectada — não presuma que o usuário sabe
disso. Não assuma silenciosamente nem o "sim" nem o "não" — pergunte de
verdade e espere a resposta antes de prosseguir com a extração dos
telefones. Não é necessário perguntar de novo a cada novo imóvel/link na
mesma conversa, uma resposta vale para a sessão toda (a menos que o
usuário mude de ideia).

**Se o usuário topar**, use a ferramenta **Claude in Chrome** (navegador
real do usuário, com sessões já logadas) em vez do navegador isolado
padrão:
1. Confirme com `list_connected_browsers` que há um navegador conectado —
   se não houver nenhum conectado, avise o usuário e siga com os números
   parciais.
2. Navegue até o anúncio na aba do Claude in Chrome.
3. Clique no botão "Exibir telefone" (localizar via `find` ou clique por
   coordenada após `screenshot` — cliques por `ref` de acessibilidade nem
   sempre disparam o handler JS do OLX; **clique por coordenada após um
   `screenshot` é o método mais confiável**, testado e validado nesta
   skill).
4. Espere alguns segundos (`wait`) e releia a página (`get_page_text`) — o
   número completo deve substituir o texto mascarado. Se o texto ainda
   mostrar mascarado depois disso, tente clicar de novo (o primeiro clique
   às vezes não registra) antes de desistir.
5. **Muitos anúncios de aluguel expiram rápido** (o código do anúncio pode
   inclusive ser reaproveitado pela OLX para outro imóvel completamente
   diferente). Ao notar isso, marque `Agendamento = "Indisponível"` na linha
   correspondente em vez de deixar dado desatualizado.

**Se o usuário não topar (ou não houver navegador conectado)**: preencha a
coluna Telefone (P) só com o que estiver visível no texto (ex: "(61)
3541-3..."), e anote em VERIFICAR (AB) que o número está incompleto —
nunca deixe isso silencioso, sempre sinalize que falta a parte final do
número.

## Esquema de colunas (aba "Imóveis")

A planilha tem **28 colunas (A até AB)**. Ordem e função:

| Col | Campo | Tipo | Cor | Observação |
|---|---|---|---|---|
| A | RANK | **fórmula** | verde | `=IF(D="","",IF(ISNUMBER(AA),RANK(AA,$AA$2:$AA$60),"EXC"))` — imóveis eliminados mostram **"EXC"** em vez de número |
| B | Agendamento | manual | laranja | Preenchido pelo usuário livremente, ex: `"Seg - 18/08 (9:30)"`. Também é onde se marca **"Indisponível"** quando o anúncio saiu do ar |
| C | Observações Pós-Visita | manual | laranja | Texto livre, preenchido depois de visitar o imóvel |
| D | Link do Imóvel | manual (hyperlink) | azul "chip" | Texto do hyperlink é `"🔗 " + Site` (ex: "🔗 OLX"), não a URL crua. Tooltip (`hyperlink.tooltip`) mostra nome do condomínio + site ao passar o mouse |
| E | Maps | manual (hyperlink) | azul "chip" | Link de busca do Google Maps: `https://www.google.com/maps/search/` + nome do condomínio (ou quadra) + "Samambaia" + região + "Brasília". Texto do link: `"🗺️ Maps"` |
| F | Dias Publicado | manual | — (condicional) | Calculado na hora da extração: data do anúncio até a data atual da conversa |
| G | Região (Sul/Norte) | manual, dropdown `Sul,Norte` | — | Informativo, não entra na pontuação |
| H | Endereço | manual, número | **amarelo só se vazio** (condicional) | Número da quadra (ex: 103, 206, 412). Vira cor padrão assim que preenchido. **Nunca escrever `""` — deixar null/omitido se desconhecido** |
| I | Nome Condomínio | manual | — | |
| J | Valor Aluguel (R$) | manual | — | |
| K | Valor Condomínio (R$) | manual | — | |
| L | Valor Total (R$) | **fórmula** | verde | `=IFERROR(SUM(J:K),0)` — **só Aluguel + Condomínio, NÃO inclui Outras Taxas** |
| M | Outras Taxas (R$) | manual | — | IPTU e afins — fica **depois** de Valor Total e não entra na soma |
| N | Tipo Anunciante | manual, dropdown `Imobiliária,Proprietário` | — | |
| O | Contato | manual | — | Nome da imobiliária/corretor/proprietário. Alinhamento à **esquerda** (exceção) |
| P | Telefone | manual | — | |
| Q | Formas de Garantia | manual (texto livre) | — | Texto original do anúncio (ex: "Fiador OU Caução"). Alinhamento à **esquerda** (exceção). Serve de base para classificar a coluna Z |
| R | Nº Quartos | manual, número | — | **Nunca escrever `""`** |
| S | Piscina | manual, dropdown `Sim,Não` | — | "Não" **elimina** o imóvel (ver regras abaixo) |
| T | Armário Cozinha | manual, dropdown `Sim,Não` | — | "Não" **elimina** o imóvel |
| U | Armário Quarto | manual, dropdown `Sim,Não` | — | |
| V | Armário Sala | manual, dropdown `Sim,Não` | — | "Sim" é **penalidade** na pontuação (ver abaixo) |
| W | Vista Livre | manual, dropdown `Livre,Meio,Sem vista` | laranja | |
| X | Vaga Garagem | manual, dropdown `Sim,Não` | — | |
| Y | Restrição PET | manual, dropdown `Sim,Não` | — | "Sim" = penalidade |
| Z | Garantia | manual, dropdown `Fiador,Caução,Seguro Fiança,Outros` | laranja | Classificado a partir do texto da coluna Q (ver "Como classificar Garantia" abaixo) |
| AA | PONTUAÇÃO FINAL | **fórmula** | verde | Ver "Sistema de pontuação" abaixo |
| AB | VERIFICAR | manual | — | Observações gerais, divergências, alertas. Alinhamento à **esquerda** (exceção) |

**Alinhamento**: todas as colunas são **centralizadas**, exceto Contato (O),
Formas de Garantia (Q) e VERIFICAR (AB), que ficam à **esquerda** (texto
mais longo).

**Filtro**: a linha 1 tem AutoFilter ativado (`A1:AB60`).

**Congelamento**: primeira linha congelada (`ySplit: 1`).

## Sistema de pontuação (embutido na fórmula de PONTUAÇÃO FINAL, coluna AA)

Pesos calibrados nesta conversa com a usuária — **não altere sem confirmar
antes**, pois refletem prioridades pessoais dela. Máximo teórico ≈ 170
pontos (com o bônus especial).

- **Piscina — peso 30**: 30 pts se "Sim", 0 se "Não" (e "Não" também
  elimina, ver abaixo).
- **Localização — peso 25**, pelo número da coluna Endereço:
  - **25 pts**: quadra par na série 100 (ex: 102, 104... 198)
  - **20 pts**: quadras **302 e 320** (exceção específica — checar ANTES da
    regra geral de série, pois 302 também é par-300)
  - **10 pts**: quadras ímpares 101, 103, 301, 303 (exceção específica)
  - **10 pts**: quadra par na série 300 (exceto 302/320, já cobertas acima)
  - **10 pts**: quadra par na série 200
  - **5 pts**: quadra par na série 400
  - **5 pts**: quadras ímpares 201, 203
  - qualquer outra combinação: 0 pts
  - **ELIMINADO** (ver critérios de eliminação abaixo)
- **Quantidade de quartos — peso 25**: 25 pts se 2 ou mais quartos, 10 pts
  se 1 quarto (não há distinção entre 2, 3 ou mais — todos valem 25).
- **Garantia — peso 20** (coluna Z, dropdown): 20 (Fiador), 10 (Caução), 5
  (Seguro Fiança), 0 (Outros ou vazio).
- **Armários — peso 15 nominal, mas pode compor até 25**: 15 pts se
  Armário Cozinha = Sim, +10 pts se Armário Quarto = Sim, **−5 pts** se
  Armário Sala = Sim (penalidade, não bônus — confirmado explicitamente
  pela usuária).
- **Valor (Aluguel + Condomínio) — peso 15**: normalizado pelo grupo
  (`MINIFS`/`MAXIFS` da coluna L, ignorando linhas vazias) — quanto mais
  barato em relação aos outros imóveis da lista, mais pontos. Outras Taxas
  (M) **não entra** nessa conta.
- **Vista Livre — peso 10** (coluna W, dropdown): 10 (Livre), 5 (Meio), −5
  (Sem vista).
- **Vaga de garagem — peso 10**: 10 pts se "Sim".
- **Bônus especial — +10 pts** se TODAS as condições ao mesmo tempo:
  Piscina=Sim **e** Quartos≥2 **e** Armário Cozinha=Sim **e** Armário
  Quarto=Sim **e** Garantia=Fiador **e** Vista Livre=Livre **e**
  localização boa (série 100 par, OU quadra 302, OU quadra 320).
- **Restrição PET — penalidade −10 pts** se "Sim".

### Critérios de ELIMINAÇÃO (7 no total)

Qualquer um destes zera a pontuação (`AA` mostra o texto `"ELIMINADO"`, sem
número) e o RANK (coluna A) mostra **"EXC"** em vez de posição numérica:

1. Endereço na série **500** ou **600** (qualquer paridade)
2. Endereço **ímpar terminado em 05 ou mais** nas séries 100/200/300/400
   (ex: 105, 107, 205, 309, 411 — mas 101/103/301/303 continuam valendo
   pontos normalmente, não são eliminados)
3. Agendamento = **"Indisponível"**
4. Dias Publicado **≥ 90**
5. Piscina = **"Não"**
6. Valor Total (Aluguel+Condomínio, coluna L) **> R$ 1.900**
7. Armário Cozinha = **"Não"**

Campos em **branco** (não "Não") nunca eliminam — só o valor explícito
"Não" elimina. Ex: piscina desconhecida (célula vazia) não elimina, só
piscina confirmada como ausente.

**Reorganização física das linhas**: depois de calcular a pontuação de cada
imóvel, **as linhas da planilha são fisicamente reordenadas** por
pontuação decrescente, com todos os "EXC" (eliminados) empurrados para o
final. Isso não é feito por fórmula — é um passo de reescrita das linhas
que precisa ser refeito toda vez que dados que afetam pontuação/eliminação
mudam (adicionar imóvel, editar Piscina/Quadra/Valor/etc). Ver
`scripts/add_property.py` — ele já faz esse recálculo+reordenação
automaticamente.

## Como classificar Garantia (coluna Z) a partir do texto (coluna Q)

A coluna Q guarda o texto original do anúncio; a coluna Z é a classificação
manual em uma das 4 opções fixas. **Classifique com cuidado, lendo o texto
completo — não faça correspondência ingênua de palavra-chave**, porque
negações são comuns e trocam completamente o sentido:

- Se o texto **aceita fiador** como opção (não negado) → **Fiador**
  (prioridade máxima, mesmo se outras opções também estiverem listadas).
- Senão, se **caução** é uma opção explícita → **Caução**.
- Senão, se **"seguro fiança"** (ou "seguro-fiança") aparece explicitamente
  → **Seguro Fiança**.
- Senão, se há outra modalidade mencionada (Título de Capitalização,
  Fiança Locatícia LOFT, CredAluga, etc.) sem fiador/caução/seguro-fiança
  explícitos → **Outros**.
- Se o anúncio não menciona garantia → deixe **vazio** (não é "Outros";
  vazio = informação desconhecida, pontua 0 igual a Outros mas é
  semanticamente diferente).

**Cuidado com negação explícita**: textos como *"sem fiador tradicional"*,
*"aluguel SEM fiador"*, *"não aceita fiador, somente seguro fiança"*
significam que fiador **não** é aceito — não marque Fiador nesses casos,
mesmo que a palavra "fiador" apareça no texto. Depois de classificar todas
as linhas, é uma boa prática **auditar comparando Q e Z lado a lado** antes
de entregar a planilha (rodar uma consulta simples que lista as duas
colunas juntas e revisar cada uma) — esse tipo de erro de leitura já
aconteceu nesta skill mais de uma vez.

## Extraindo os demais campos — dicas práticas

- **Valor do aluguel com desconto de pontualidade**: muitos anúncios em
  Brasília mostram um valor "bruto" e um valor "com desconto de
  pontualidade". Use o valor com desconto na coluna J (é o que a
  imobiliária efetivamente cobra se pago em dia) e anote o valor bruto na
  coluna AB (VERIFICAR).
- **Divergências entre o texto da descrição e os campos estruturados do
  anúncio** (ex: descrição diz "QN 312" mas o mapa/localização mostra "QR
  114") são comuns — anote a divergência em VERIFICAR e não pontue a
  localização até confirmar com o usuário.
- **IPTU/outras taxas às vezes vêm como valor ANUAL disfarçado de mensal**
  — se a soma dos componentes não bater com o "valor total previsto" do
  anúncio, teste dividir por 12; anote qual valor foi usado em VERIFICAR.
- **Dias publicado**: anúncios do OLX mostram data e hora tipo "23/07 às
  16:12". Calcule a diferença em dias até a data atual da conversa.
- **Piscina/armários**: só marque "Sim" se estiver explícito no texto da
  descrição, na lista de características do imóvel/condomínio, ou
  confirmado por foto (quando permitido revisar fotos). Na dúvida, deixe
  em branco e anote em VERIFICAR — nunca assuma. Lembre-se que Piscina="Não"
  e Armário Cozinha="Não" **eliminam** o imóvel, então só marque "Não"
  quando o anúncio for realmente explícito sobre a ausência (não apenas
  "não mencionado").
- **Telefone**: se o número estiver mascarado e exigir login para revelar,
  use o que estiver visível; ver seção "Revelar telefones completos" acima
  se o usuário quiser que você tente com a sessão dela.
- **Quadra pelo nome do condomínio (Google Maps)**: se o anúncio citar o
  nome do prédio/residencial mas não a quadra, buscar `"<nome do
  condomínio> Samambaia <região> Brasília"` no Google Maps geralmente
  retorna o endereço exato (funciona bem via `get_page_text`, mesmo sem
  captura de tela/imagem de satélite disponível).
- **Anúncios que somem/mudam de conteúdo**: o código de um anúncio da OLX
  pode ser **reaproveitado para outro imóvel completamente diferente**
  depois que o original expira. Se o texto da página não bater mais com o
  que está na planilha, marque `Agendamento = "Indisponível"` e anote em
  VERIFICAR.

## Trabalhando com a planilha

**Se o usuário não tiver uma planilha ainda:**
```bash
python3 scripts/build_template.py /mnt/user-data/outputs/comparativo_imoveis.xlsx
python3 /mnt/skills/public/xlsx/scripts/recalc.py /mnt/user-data/outputs/comparativo_imoveis.xlsx 60
```
(Isso usa o molde já calibrado com todas as fórmulas e formatação.)

**Se o usuário já tiver uma planilha** (arquivo enviado ou já criado numa
sessão anterior neste mesmo chat): copie o arquivo para `/home/claude/`,
edite ali, então use `add_property.py` para cada imóvel novo, e por fim
copie o resultado para `/mnt/user-data/outputs/` antes de `present_files`.

```bash
python3 scripts/add_property.py <caminho_xlsx> <caminho_json_do_imovel>
python3 /mnt/skills/public/xlsx/scripts/recalc.py <caminho_xlsx> 60
```

Monte o JSON do imóvel com as chaves de coluna conforme o esquema acima
(**nunca inclua as colunas L, AA — são fórmulas**; a coluna A/RANK também é
fórmula). Veja `scripts/add_property.py` (docstring) para um exemplo
completo de JSON. O script já recalcula pontuação/elegibilidade e
**reordena fisicamente as linhas** por rank após inserir o novo imóvel.

**Sempre rode o `recalc.py` depois de qualquer edição manual direta** (fora
do `add_property.py`) — sem isso, o Excel/Google Sheets pode abrir
mostrando os valores de fórmula desatualizados até recalcular manualmente.

**Sempre confira o cabeçalho da linha 1 antes de escrever**, caso a
planilha do usuário tenha sido customizada desde a última sessão (colunas
podem ter sido reordenadas). Se o layout não bater com o esquema acima,
avise o usuário e pergunte como proceder em vez de escrever nas colunas
erradas.

## Ao final

Depois de adicionar o(s) imóvel(is), copie o arquivo para
`/mnt/user-data/outputs/` e use `present_files`. Não é necessário narrar
cada etapa técnica (rodar script, recalcular) — apresente um resumo curto
do que foi adicionado (nome do condomínio, pontuação, rank) e o link do
arquivo. Se algum imóvel foi eliminado por algum dos 7 critérios, mencione
qual critério bateu.
