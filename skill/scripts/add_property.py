"""
Adiciona um imóvel (uma linha) à planilha "Imóveis" de comparativo_imoveis.xlsx
e reordena as linhas por pontuação (maior para menor, eliminados no final).

Uso:
    python3 add_property.py <caminho_xlsx> <caminho_json_do_imovel>

O JSON deve ter chaves = letras de coluna (A-Z, AA, AB), por exemplo:

{
  "B": "",
  "C": "",
  "D": "https://...",
  "D_site": "OLX",
  "E": "https://www.google.com/maps/search/San+Martin+Residence+Samambaia+Sul+Brasilia",
  "F": 19,
  "G": "Sul",
  "H": 303,
  "I": "San Martin Residence",
  "J": 1200,
  "K": 346,
  "M": 387,
  "N": "Imobiliária",
  "O": "Edvaldo Moreira Imóveis (CRECI CJ 25319)",
  "P": "(61) 3541-3167",
  "Q": "Fiança Locatícia LOFT ou Título de Capitalização (sem fiador tradicional)",
  "R": 2,
  "S": "Sim",
  "T": "Sim",
  "U": "",
  "V": "",
  "W": "",
  "X": "Sim",
  "Y": "",
  "Z": "Outros",
  "AB": "Observações / o que falta confirmar"
}

Onde:
  D        = URL do anúncio (usada como hyperlink real da coluna Link)
  D_site   = nome do site (OLX, DFImóveis, etc) — usado para montar o texto
             do "chip" do link ("🔗 " + site) e o tooltip. Opcional; se
             ausente, o chip usa "🔗 Ver anúncio".
  E        = URL de busca do Google Maps (também vira hyperlink, texto fixo
             "🗺️ Maps"). Opcional — se ausente, a coluna Maps fica vazia.
  H        = número da quadra (Endereço) — SEMPRE número puro (ex: 303), ou
             omitido/None se desconhecido. NUNCA usar "" (string vazia)
             aqui, quebra as fórmulas de pontuação com #VALOR!.
  R        = número de quartos, mesmo cuidado: número puro ou omitido, nunca "".
  Q        = texto original do anúncio sobre garantia (livre, informativo).
  Z        = classificação da garantia já decidida por você a partir do
             texto de Q: "Fiador", "Caução", "Seguro Fiança", "Outros" ou
             omitido/"" se o anúncio não mencionar garantia. Ver a seção
             "Como classificar Garantia" do SKILL.md antes de preencher —
             cuidado com negações tipo "sem fiador tradicional".
  W        = "Livre", "Meio", "Sem vista" ou omitido/"" se desconhecido.
  S,T,U,V,X,Y = sempre "Sim", "Não" ou "" (nunca invente; deixe "" se o
             anúncio não confirmar).

Nunca inclua as colunas A, L, AA — são fórmulas e são recalculadas
automaticamente. Depois de rodar este script, SEMPRE rode o recalc.py da
skill xlsx para forçar o recálculo das fórmulas:
    python3 /mnt/skills/public/xlsx/scripts/recalc.py <caminho_xlsx> 60
"""
import sys
import json
import openpyxl
from openpyxl.styles import Font, Border, Side, PatternFill

FONT_NAME = "Arial"
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MANUAL_USER_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
MENTION_FILL = PatternFill(start_color="DCE6F8", end_color="DCE6F8", fill_type="solid")
MENTION_FONT = Font(name=FONT_NAME, size=10, bold=True, color="1F4E96")

CALC_COLUMNS = {"A", "L", "AA"}  # colunas com fórmula — nunca escrever valor manual aqui
MONEY_COLUMNS = {"J", "K", "L", "M"}
LEFT_ALIGN_COLS = {"O", "Q", "AB"}
MANUAL_USER_COLS = {"B", "C", "W", "Z"}
NUMERIC_COLS = {"H", "R"}  # nunca gravar "" aqui — usar None/omitir

LAST_ROW = 60


def next_empty_row(ws, last_row=LAST_ROW, first_data_row=2):
    for row in range(first_data_row, last_row + 1):
        if ws[f"D{row}"].value in (None, "") and not ws[f"D{row}"].hyperlink:
            return row
    raise RuntimeError(
        "Não há linhas vazias disponíveis (limite de 60 linhas atingido). "
        "Aumente LAST_ROW no template ou crie uma nova planilha."
    )


def is_example_row(ws, row):
    cell = ws[f"D{row}"]
    return bool(cell.font and cell.font.italic)


def write_property_row(ws, row, prop):
    for col, val in prop.items():
        col = col.upper()
        if col in ("D_SITE",):
            continue
        if col in CALC_COLUMNS:
            continue
        if col == "D":
            if val:
                site = prop.get("D_site") or prop.get("d_site") or ""
                condo = prop.get("I", "")
                tooltip = " — ".join([p for p in (condo, site) if p]) or "Ver anúncio"
                cell = ws[f"D{row}"]
                cell.value = "🔗 " + (site or "Ver anúncio")
                cell.hyperlink = val
                cell.hyperlink.tooltip = tooltip
            continue
        if col == "E":
            if val:
                cell = ws[f"E{row}"]
                cell.value = "🗺️ Maps"
                cell.hyperlink = val
            continue
        if col in NUMERIC_COLS and val == "":
            continue  # nunca gravar string vazia em coluna numérica
        ws[f"{col}{row}"] = val

    for col_letter in [c[0] for c in _all_columns()]:
        cell = ws[f"{col_letter}{row}"]
        cell.border = BORDER
        cell.font = MENTION_FONT if col_letter in ("D", "E") else Font(name=FONT_NAME, size=10)
        if col_letter in MANUAL_USER_COLS:
            cell.fill = MANUAL_USER_FILL
        elif col_letter in ("D", "E"):
            cell.fill = MENTION_FILL
        cell.alignment = cell.alignment.copy(
            horizontal=("left" if col_letter in LEFT_ALIGN_COLS else "center")
        )
    for col_letter in MONEY_COLUMNS:
        ws[f"{col_letter}{row}"].number_format = '"R$" #,##0'


def _all_columns():
    from openpyxl.utils import get_column_letter
    cols = []
    for i in range(1, 29):  # A..AB
        cols.append((get_column_letter(i),))
    return cols


# ---- pontuação (espelha as fórmulas da planilha, para decidir a ordenação) ----

def loc_score(v):
    if v in (None, ""):
        return 0
    v = int(v)
    if v in (302, 320):
        return 20
    hundred = (v // 100) * 100
    even = v % 2 == 0
    if hundred == 100 and even:
        return 25
    if v in (101, 103, 301, 303):
        return 10
    if hundred == 300 and even:
        return 10
    if hundred == 200 and even:
        return 10
    if hundred == 400 and even:
        return 5
    if v in (201, 203):
        return 5
    return 0


def garantia_score(g):
    return {"Fiador": 20, "Caução": 10, "Seguro Fiança": 5}.get(g, 0)


def vista_score(v):
    return {"Livre": 10, "Meio": 5, "Sem vista": -5}.get(v, 0)


def is_eliminated(rec):
    H = rec.get("H")
    H = int(H) if H not in (None, "") else None
    total = (rec.get("J") or 0) + (rec.get("K") or 0)
    if total > 1900:
        return True
    if rec.get("B") == "Indisponível":
        return True
    F = rec.get("F")
    if isinstance(F, (int, float)) and F >= 90:
        return True
    if rec.get("S") == "Não":
        return True
    if rec.get("T") == "Não":
        return True
    if H is not None:
        hundred = (H // 100) * 100
        odd = H % 2 == 1
        last_two = H % 100
        if hundred in (500, 600):
            return True
        if hundred in (100, 200, 300, 400) and odd and last_two >= 5:
            return True
    return False


def score_row(rec):
    H = rec.get("H")
    H = int(H) if H not in (None, "") else None
    total = (rec.get("J") or 0) + (rec.get("K") or 0)
    return {"total": total, "eliminated": is_eliminated(rec)}


def compute_score(rec, min_total, max_total):
    H = rec.get("H")
    H = int(H) if H not in (None, "") else None
    total = (rec.get("J") or 0) + (rec.get("K") or 0)
    valor = 0 if total == 0 else 15 * (1 - (total - min_total) / ((max_total - min_total) or 1))
    loc = loc_score(H)
    piscina = 30 if rec.get("S") == "Sim" else 0
    R = rec.get("R")
    quartos = 25 if (isinstance(R, (int, float)) and R >= 2) else (10 if R == 1 else 0)
    armarios = (15 if rec.get("T") == "Sim" else 0) + (10 if rec.get("U") == "Sim" else 0) + (-5 if rec.get("V") == "Sim" else 0)
    garagem = 10 if rec.get("X") == "Sim" else 0
    garantia = garantia_score(rec.get("Z"))
    vista = vista_score(rec.get("W"))
    good_loc = H is not None and (((H // 100) * 100 == 100 and H % 2 == 0) or H in (302, 320))
    combo = 10 if (
        rec.get("S") == "Sim" and isinstance(R, (int, float)) and R >= 2
        and rec.get("T") == "Sim" and rec.get("U") == "Sim"
        and rec.get("Z") == "Fiador" and rec.get("W") == "Livre" and good_loc
    ) else 0
    pet = -10 if rec.get("Y") == "Sim" else 0
    return round((valor + loc + piscina + quartos + armarios + garagem + garantia + vista + combo + pet) * 10) / 10


def read_row(ws, row):
    from openpyxl.utils import get_column_letter
    rec = {}
    for i in range(1, 29):
        col = get_column_letter(i)
        cell = ws[f"{col}{row}"]
        val = cell.value
        if col == "D":
            val = cell.hyperlink.target if cell.hyperlink else val
        rec[col] = val
    return rec


def reorder_rows(ws, last_row=LAST_ROW):
    """Recalcula pontuação/eliminação de cada linha e reescreve as linhas
    (só as colunas manuais — as fórmulas de cada linha já existem e ficam
    intactas) em ordem decrescente de pontuação, com eliminados no final.
    A linha de exemplo (itálico) fica sempre fixa no topo."""
    from openpyxl.utils import get_column_letter

    example_rows = []
    data_rows = []
    for row in range(2, last_row + 1):
        d_cell = ws[f"D{row}"]
        has_link = bool(d_cell.value) or bool(d_cell.hyperlink)
        if not has_link:
            continue
        rec = read_row(ws, row)
        rec["_row"] = row
        if is_example_row(ws, row):
            example_rows.append(rec)
        else:
            data_rows.append(rec)

    totals = [(r.get("J") or 0) + (r.get("K") or 0) for r in data_rows]
    min_total = min(totals) if totals else 0
    max_total = max(totals) if totals else 0
    for rec in data_rows:
        rec["_eliminated"] = is_eliminated(rec)
        rec["_score"] = None if rec["_eliminated"] else compute_score(rec, min_total, max_total)

    data_rows.sort(key=lambda r: (r["_eliminated"], -(r["_score"] or 0)))

    ordered = example_rows + data_rows

    for i, rec in enumerate(ordered):
        dest_row = i + 2
        for j in range(1, 29):
            col = get_column_letter(j)
            if col in CALC_COLUMNS:
                continue
            cell = ws[f"{col}{dest_row}"]
            if col == "D":
                if rec.get("D"):
                    cell.value = ws[f"D{rec['_row']}"].value if rec["_row"] != dest_row else cell.value
                continue
            val = rec.get(col)
            cell.value = val


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    xlsx_path, json_path = sys.argv[1], sys.argv[2]
    with open(json_path, "r", encoding="utf-8") as f:
        property_dict = json.load(f)

    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb["Imóveis"]

    row = next_empty_row(ws)
    write_property_row(ws, row, property_dict)

    # NOTE: a reordenação física de linhas via openpyxl é delicada quando
    # envolve hyperlinks (o hyperlink fica associado à célula original, não
    # se move automaticamente ao copiar só o .value). Se você precisar
    # reordenar por pontuação de forma confiável, prefira reescrever as
    # colunas manuais linha a linha com um script dedicado (como foi feito
    # nesta sessão com Node/exceljs) em vez de mover hyperlinks com
    # openpyxl — ou reordene manualmente recortando/colando linhas inteiras
    # no próprio Excel depois de rodar o recalc.py.

    wb.save(xlsx_path)
    print(f"Imóvel adicionado na linha {row} de {xlsx_path}")
    print("Lembre-se de rodar o recalc.py em seguida para atualizar as fórmulas,")
    print("e de reordenar as linhas por pontuação (RANK/EXC) se necessário.")
