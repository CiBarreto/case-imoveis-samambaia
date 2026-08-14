import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

# ============ ABA 1: IMÓVEIS ============
ws = wb.active
ws.title = "Imóveis"

FONT_NAME = "Arial"
HEADER_FILL = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=10)
CALC_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
MANUAL_USER_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
MENTION_FILL = PatternFill(start_color="DCE6F8", end_color="DCE6F8", fill_type="solid")
MENTION_FONT = Font(name=FONT_NAME, size=10, bold=True, color="1F4E96")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

LEFT_ALIGN_COLS = {"O", "Q", "AB"}  # Contato, Formas de Garantia, VERIFICAR

# col, título, largura, tipo
# tipo: calc | manual | manual_user | mention | quadra | calc_total
headers = [
    ("A", "RANK", 8, "calc"),
    ("B", "Agendamento", 20, "manual_user"),
    ("C", "Observações Pós-Visita", 26, "manual_user"),
    ("D", "Link do Imóvel", 16, "mention"),
    ("E", "Maps", 14, "mention"),
    ("F", "Dias Publicado", 13, "manual"),
    ("G", "Região (Sul/Norte)", 14, "manual"),
    ("H", "Endereço", 16, "quadra"),
    ("I", "Nome Condomínio", 22, "manual"),
    ("J", "Valor Aluguel (R$)", 15, "manual"),
    ("K", "Valor Condomínio (R$)", 16, "manual"),
    ("L", "Valor Total (R$)", 15, "calc_total"),
    ("M", "Outras Taxas (R$)", 15, "manual"),
    ("N", "Tipo Anunciante", 16, "manual"),
    ("O", "Contato", 20, "manual"),
    ("P", "Telefone", 14, "manual"),
    ("Q", "Formas de Garantia", 26, "manual"),
    ("R", "Nº Quartos", 11, "manual"),
    ("S", "Piscina", 10, "manual"),
    ("T", "Armário Cozinha", 14, "manual"),
    ("U", "Armário Quarto", 14, "manual"),
    ("V", "Armário Sala", 12, "manual"),
    ("W", "Vista Livre", 12, "manual_user"),
    ("X", "Vaga Garagem", 13, "manual"),
    ("Y", "Restrição PET", 13, "manual"),
    ("Z", "Garantia", 14, "manual_user"),
    ("AA", "PONTUAÇÃO FINAL", 15, "calc"),
    ("AB", "VERIFICAR", 26, "manual"),
]

for col, title, width, _ in headers:
    cell = ws[f"{col}1"]
    cell.value = title
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    cell.border = BORDER
    ws.column_dimensions[col].width = width
ws.row_dimensions[1].height = 34
ws.freeze_panes = "A2"
ws.auto_filter.ref = "A1:AB60"

LAST_ROW = 60  # linhas prontas para preencher (até 59 imóveis)

# Linha de exemplo (linha 2) — mostra o formato esperado
example = {
    "B": "Seg - 12/08 (9:30)",
    "C": "Ex: apto claro, vizinho barulhento, dona flexível no valor",
    "F": 12,
    "G": "Norte",
    "H": 206,
    "I": "Ed. Exemplo Park",
    "J": 1200,
    "K": 650,
    "M": 80,
    "N": "Imobiliária",
    "O": "Imobiliária Exemplo",
    "P": "(61) 90000-0000",
    "Q": "Aceita Fiador",
    "R": 2,
    "S": "Sim",
    "T": "Sim",
    "U": "Não",
    "V": "Sim",
    "W": "Meio",
    "X": "Sim",
    "Y": "Não",
    "Z": "Fiador",
    "AB": "Confirmar armário do quarto pela foto 6 do anúncio",
}
for col, val in example.items():
    ws[f"{col}2"] = val
ws["D2"] = "https://www.olx.com.br/imovel-exemplo-123"
ws["D2"].hyperlink = "https://www.olx.com.br/imovel-exemplo-123"
ws["E2"] = "🗺️ Maps"
ws["E2"].hyperlink = "https://www.google.com/maps/search/Ed.+Exemplo+Park+Samambaia+Norte+Bras%C3%ADlia"

# Validações (dropdowns)
dv_simnao = DataValidation(type="list", formula1='"Sim,Não"', allow_blank=True)
dv_tipo = DataValidation(type="list", formula1='"Imobiliária,Proprietário"', allow_blank=True)
dv_regiao = DataValidation(type="list", formula1='"Sul,Norte"', allow_blank=True)
dv_garantia = DataValidation(type="list", formula1='"Fiador,Caução,Seguro Fiança,Outros"', allow_blank=True)
dv_vista = DataValidation(type="list", formula1='"Livre,Meio,Sem vista"', allow_blank=True)
for dv in (dv_simnao, dv_tipo, dv_regiao, dv_garantia, dv_vista):
    ws.add_data_validation(dv)

for col in ["S", "T", "U", "V", "X", "Y"]:
    dv_simnao.add(f"{col}2:{col}{LAST_ROW}")
dv_tipo.add(f"N2:N{LAST_ROW}")
dv_regiao.add(f"G2:G{LAST_ROW}")
dv_garantia.add(f"Z2:Z{LAST_ROW}")
dv_vista.add(f"W2:W{LAST_ROW}")

# Preenche fórmulas e formatação para todas as linhas de dados
for row in range(2, LAST_ROW + 1):
    # Valor Total = SÓ Aluguel + Condomínio (Outras Taxas NÃO entra)
    ws[f"L{row}"] = f"=IFERROR(SUM(J{row}:K{row}),0)"

    minL = f'_xlfn.MINIFS($L$2:$L${LAST_ROW},$D$2:$D${LAST_ROW},"<>")'
    maxL = f'_xlfn.MAXIFS($L$2:$L${LAST_ROW},$D$2:$D${LAST_ROW},"<>")'

    # Peso 15: Valor (quanto menor em relação ao grupo, mais pontos)
    valor_score = (
        f'IF(L{row}=0,0,15*(1-(L{row}-{minL})/'
        f'IF(({maxL}-{minL})=0,1,({maxL}-{minL}))))'
    )

    QD = f"H{row}"
    hundred = f"(INT({QD}/100)*100)"
    is_even = f"(MOD({QD},2)=0)"

    # Peso 25: Localização — exceções específicas antes da regra geral por série
    loc_score = (
        f'IF({QD}="",0,'
        f'IF(OR({QD}=302,{QD}=320),20,'
        f'IF(AND({hundred}=100,{is_even}),25,'
        f'IF(OR({QD}=101,{QD}=103,{QD}=301,{QD}=303),10,'
        f'IF(AND({hundred}=300,{is_even}),10,'
        f'IF(AND({hundred}=200,{is_even}),10,'
        f'IF(AND({hundred}=400,{is_even}),5,'
        f'IF(OR({QD}=201,{QD}=203),5,'
        f'0)))))))))'
    )

    # Peso 30: Piscina
    piscina_score = f'IF(S{row}="Sim",30,0)'
    # Peso 25: Quartos (2+ vale o máximo, 1 vale menos)
    quartos_score = f'IF(R{row}>=2,25,IF(R{row}=1,10,0))'
    # Armários: cozinha +15, quarto +10, sala -5 (penalidade)
    armarios_score = (
        f'(IF(T{row}="Sim",15,0)+IF(U{row}="Sim",10,0)+IF(V{row}="Sim",-5,0))'
    )
    # Peso 10: Vaga de garagem
    garagem_score = f'IF(X{row}="Sim",10,0)'
    # Peso 20: Garantia (dropdown Fiador/Caução/Seguro Fiança/Outros)
    garantia_score = f'IF(Z{row}="Fiador",20,IF(Z{row}="Caução",10,IF(Z{row}="Seguro Fiança",5,0)))'
    # Peso 10: Vista Livre (dropdown Livre/Meio/Sem vista)
    vista_score = f'IF(W{row}="Livre",10,IF(W{row}="Meio",5,IF(W{row}="Sem vista",-5,0)))'
    # Penalidade: restrição PET
    pet_penalty = f'IF(Y{row}="Sim",-10,0)'

    good_loc = f'OR(AND({hundred}=100,{is_even}),{QD}=302,{QD}=320)'
    combo_bonus = (
        f'IF(AND(S{row}="Sim",R{row}>=2,T{row}="Sim",U{row}="Sim",'
        f'Z{row}="Fiador",W{row}="Livre",{good_loc}),10,0)'
    )

    # --- Critérios de eliminação (7 no total) ---
    elim_500_600 = f"OR({hundred}=500,{hundred}=600)"
    elim_odd_high = (
        f'AND((MOD({QD},2)=1),OR({hundred}=100,{hundred}=200,{hundred}=300,{hundred}=400),'
        f"(MOD({QD},100))>=5)"
    )
    elim_indisponivel = f'B{row}="Indisponível"'
    elim_dias = f'AND(F{row}<>"",F{row}>=90)'
    elim_piscina = f'S{row}="Não"'
    elim_valor = f"L{row}>1900"
    elim_arm_cozinha = f'T{row}="Não"'

    formula_final = (
        f'=IF(D{row}="","",'
        f"IF(OR({elim_500_600},{elim_odd_high},{elim_indisponivel},{elim_dias},"
        f'{elim_piscina},{elim_valor},{elim_arm_cozinha}),"ELIMINADO",'
        f"({valor_score})"
        f"+({loc_score})"
        f"+({piscina_score})"
        f"+({quartos_score})"
        f"+{armarios_score}"
        f"+({garagem_score})"
        f"+({garantia_score})"
        f"+({vista_score})"
        f"+({combo_bonus})"
        f"+({pet_penalty})"
        f")"
        f")"
    )
    ws[f"AA{row}"] = formula_final

    # Rank: eliminados mostram "EXC" em vez de posição numérica
    ws[f"A{row}"] = f'=IF(D{row}="","",IF(ISNUMBER(AA{row}),RANK(AA{row},$AA$2:$AA${LAST_ROW}),"EXC"))'

    # Bordas, fonte e alinhamento
    for col, _, _, kind in headers:
        cell = ws[f"{col}{row}"]
        cell.border = BORDER
        cell.font = MENTION_FONT if kind == "mention" else Font(name=FONT_NAME, size=10)
        if kind in ("calc", "calc_total"):
            cell.fill = CALC_FILL
        elif kind == "manual_user":
            cell.fill = MANUAL_USER_FILL
        elif kind == "mention":
            cell.fill = MENTION_FILL
        cell.alignment = Alignment(
            vertical="center",
            horizontal=("left" if col in LEFT_ALIGN_COLS else "center"),
            wrap_text=False,
        )
    for col in ("J", "K", "L", "M"):
        ws[f"{col}{row}"].number_format = '"R$" #,##0'
    ws[f"AA{row}"].number_format = "0.0"
    ws.row_dimensions[row].height = 18

# Formata linha de exemplo em itálico cinza para deixar claro que é modelo
for col, *_ in headers:
    ws[f"{col}2"].font = Font(name=FONT_NAME, size=10, italic=True, color="808080")

# === Formatação condicional ===
gray_fill = PatternFill(start_color="BFBFBF", end_color="BFBFBF", fill_type="solid")
yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
red_font = Font(name=FONT_NAME, size=10, color="CC0000", bold=True)
orange_font = Font(name=FONT_NAME, size=10, color="E07C00", bold=True)

# Linha inteira cinza — cobre todo critério de eliminação/deprioridade, sem exceção
gray_formula = (
    'OR('
    'OR((INT($H2/100)*100)=500,(INT($H2/100)*100)=600),'
    'AND(MOD($H2,2)=1,OR((INT($H2/100)*100)=100,(INT($H2/100)*100)=200,'
    '(INT($H2/100)*100)=300,(INT($H2/100)*100)=400),MOD($H2,100)>=5),'
    '$B2="Indisponível",'
    'AND($F2<>"",$F2>=90),'
    '$S2="Não",'
    '$L2>1900,'
    '$T2="Não"'
    ')'
)
ws.conditional_formatting.add(
    f"A2:AB{LAST_ROW}",
    FormulaRule(formula=[gray_formula], fill=gray_fill),
)
# Endereço: amarelo só enquanto vazio
ws.conditional_formatting.add(
    f"H2:H{LAST_ROW}",
    FormulaRule(formula=["ISBLANK(H2)"], fill=yellow_fill),
)
# Valor Total: texto vermelho se > 1900
ws.conditional_formatting.add(
    f"L2:L{LAST_ROW}",
    FormulaRule(formula=['AND($D2<>"",L2>1900)'], font=red_font),
)
# Dias Publicado: texto vermelho (>90) / laranja (40-89)
ws.conditional_formatting.add(
    f"F2:F{LAST_ROW}",
    FormulaRule(formula=['AND($F2<>"",$F2>90)'], font=red_font),
)
ws.conditional_formatting.add(
    f"F2:F{LAST_ROW}",
    FormulaRule(formula=['AND($F2<>"",$F2>=40,$F2<=89)'], font=orange_font),
)
# Endereço: texto vermelho especificamente para os casos eliminados por localização
loc_elim_formula = (
    'OR(OR((INT(H2/100)*100)=500,(INT(H2/100)*100)=600),'
    'AND(MOD(H2,2)=1,OR((INT(H2/100)*100)=100,(INT(H2/100)*100)=200,'
    '(INT(H2/100)*100)=300,(INT(H2/100)*100)=400),MOD(H2,100)>=5))'
)
ws.conditional_formatting.add(
    f"H2:H{LAST_ROW}",
    FormulaRule(formula=[loc_elim_formula], font=red_font),
)

# ============ ABA 2: LEGENDA / COMO USAR ============
ws2 = wb.create_sheet("Como Usar")
ws2.column_dimensions["A"].width = 100
legend_font = Font(name=FONT_NAME, size=11)
title_font = Font(name=FONT_NAME, size=13, bold=True, color="2F5496")

lines = [
    ("COMO USAR ESTA PLANILHA", title_font),
    ("", legend_font),
    ("1) A linha 2 da aba 'Imóveis' é um EXEMPLO (em itálico cinza) mostrando o formato esperado de cada coluna. Apague o conteúdo dela quando começar a preencher de verdade, ou simplesmente comece a digitar a partir da linha 3.", legend_font),
    ("", legend_font),
    ("2) A coluna Endereço (H) fica AMARELA só enquanto estiver vazia — assim que você preenche o número da quadra, a cor volta ao padrão. Digite o número puro (ex: 103, 206, 412, 320).", legend_font),
    ("", legend_font),
    ("3) SISTEMA DE PONTUAÇÃO (máximo teórico ~170 pontos, com bônus):", title_font),
    ("   - Piscina (peso 30): 30 pts se 'Sim'.", legend_font),
    ("   - Localização (peso 25): 25 pts quadra par série 100; 20 pts quadras 302 e 320; 10 pts quadras 101/103/301/303 e séries 200/300 par; 5 pts série 400 par e quadras 201/203; 0 pts demais casos.", legend_font),
    ("   - Quartos (peso 25): 25 pts se 2 ou mais quartos, 10 pts se 1 quarto.", legend_font),
    ("   - Garantia (peso 20, dropdown coluna Z): 20 (Fiador), 10 (Caução), 5 (Seguro Fiança), 0 (Outros/vazio).", legend_font),
    ("   - Armários: Cozinha +15, Quarto +10, Sala -5 (penalidade, não bônus).", legend_font),
    ("   - Valor Aluguel+Condomínio (peso 15): normalizado pelo grupo — mais barato = mais pontos. Outras Taxas NÃO entram nessa conta.", legend_font),
    ("   - Vista Livre (peso 10, dropdown coluna W): 10 (Livre), 5 (Meio), -5 (Sem vista).", legend_font),
    ("   - Vaga de garagem (peso 10): 10 pts se 'Sim'.", legend_font),
    ("   - BÔNUS ESPECIAL (+10): piscina + 2 ou mais quartos + armário cozinha + armário quarto + garantia Fiador + vista livre + localização boa (série 100 par, 302 ou 320), todos ao mesmo tempo.", legend_font),
    ("   - Restrição PET: penalidade de -10 pontos.", legend_font),
    ("", legend_font),
    ("4) CRITÉRIOS DE ELIMINAÇÃO — qualquer um destes zera a pontuação (mostra 'ELIMINADO') e o RANK mostra 'EXC':", title_font),
    ("   a) Endereço na série 500 ou 600 (qualquer paridade).", legend_font),
    ("   b) Endereço ímpar terminado em 05 ou mais nas séries 100/200/300/400 (ex: 105, 205, 309, 411) — mas 101/103/301/303 continuam valendo pontos normalmente.", legend_font),
    ("   c) Agendamento = 'Indisponível'.", legend_font),
    ("   d) Dias Publicado >= 90.", legend_font),
    ("   e) Piscina = 'Não'.", legend_font),
    ("   f) Valor Total (Aluguel+Condomínio) > R$ 1.900.", legend_font),
    ("   g) Armário Cozinha = 'Não'.", legend_font),
    ("   Campos em BRANCO nunca eliminam — só o valor explícito 'Não' elimina.", legend_font),
    ("", legend_font),
    ("5) As linhas são reorganizadas fisicamente por pontuação (maior para menor), com os imóveis eliminados ('EXC') sempre no final da lista.", legend_font),
    ("", legend_font),
    ("6) Colunas verdes (Valor Total, Pontuação Final, Rank) são calculadas automaticamente — não edite. Colunas laranja (Agendamento, Observações Pós-Visita, Vista Livre, Garantia) são de preenchimento manual/seleção.", legend_font),
    ("", legend_font),
    ("7) Para os campos que só aparecem em FOTO (piscina, armários, etc.) e não na descrição do anúncio: preencha o que puder identificar e anote na coluna VERIFICAR o que precisa confirmar.", legend_font),
    ("", legend_font),
    ("8) FLUXO SUGERIDO: me envie os links dos imóveis (podem ser vários de uma vez). Eu abro cada anúncio, extraio os dados possíveis e preencho as linhas para você. Você completa o Endereço, a Garantia e a Vista Livre, e o Rank se atualiza sozinho.", legend_font),
]
r = 1
for text, font in lines:
    cell = ws2[f"A{r}"]
    cell.value = text
    cell.font = font
    cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws2.row_dimensions[r].height = 30 if text else 8
    r += 1

import sys
output_path = sys.argv[1] if len(sys.argv) > 1 else "comparativo_imoveis.xlsx"
wb.save(output_path)
print("Planilha criada com sucesso")
