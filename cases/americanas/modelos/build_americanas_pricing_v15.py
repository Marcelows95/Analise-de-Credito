"""Americanas: precificação v15 a partir da v14. Seção nova com o fluxo da dívida reestruturada e dois cenários de retorno.

Abas Model, a partir da linha 107:
  - Premissas (B:D): crédito no default (D52) vira, na reestruturação (D50), uma dívida nova com face = crédito × (1 − haircut),
    128% do CDI (D56), prazo de D57 anos, juros capitalizados na carência (D116, meses; = prazo → bullet com juros no vencimento).
  - Fluxo trimestral (G:AV, datas de pagamento da 22ª: 26/jan, abr, jul e out): cupons da 22ª até o default (linha 25 da timeline
    mensal), saldo da dívida nova com juros pelo CDI forward da ETTJ PRE ANBIMA (aba IPCA) e índice de inflação implícita.
  - Cenário I (base): compra a D35 do PU PAR e carrega a dívida reestruturada até o vencimento.
  - Cenário II: venda no secundário na data D126 a IPCA + D127. Valor de saída = VP do fluxo após a saída, descontado pela inflação
    implícita da curva entre a saída e cada pagamento e pela taxa real (prazo em dias úteis/252 da curva).
  - Tabelas de dados (a partir da linha 138): TIR do cenário I por preço de compra × haircut (nominal e em IPCA +), TIR do cenário II
    e PU de saída implícito por taxa de saída × data de saída.
Resumo: os dois cenários novos no topo; a saída no default da v14 fica como referência.

Uso: python3 build_americanas_pricing_v15.py [--base v14.xlsx] [--out v15.xlsx] [--preco p] [--saida dd/mm/aaaa] [--taxa-saida t]
"""
import argparse
import copy
import datetime as dt
import os
import sys

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.formula import DataTableFormula

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_americanas_pricing_v14 as v14  # noqa: E402

BASE = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v14.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v15.xlsx")
style = v14.style

C0, NQ = 8, 40                                   # H = aquisição; I.. = 40 trimestres (até out/36)
COLS = [L(C0 + i) for i in range(NQ + 1)]
FIRST, LAST = COLS[0], COLS[-1]
PRECOS = [round(0.05 * i, 2) for i in range(1, 21)]                     # 5% a 100% do PU PAR
HAIRCUTS = [0.0, 0.10, 0.20, 0.30]
TAXAS = [0.10, 0.125, 0.15, 0.175, 0.20, 0.225, 0.25, 0.275, 0.30]      # IPCA + (base 20%, 5ª linha)
SAIDAS = [dt.datetime(y, m, 26) for y, m in ((2028, 7), (2028, 10), (2029, 1), (2029, 4), (2029, 7), (2029, 10),
                                             (2030, 1), (2030, 4), (2030, 7))]   # base jul/29 (5ª coluna)

DMY, RS, PCT, PCT2 = "dd/mm/yy", "#,##0.00", "0.0%", "0.00%"
VL = lambda d, k: f"VLOOKUP(EOMONTH({d},0),IPCA!$B:$G,{k},1)"           # k: 3 = du/252, 4 = real, 5 = pré, 6 = inflação


def rng(r):
    return f"${FIRST}${r}:${LAST}${r}"


def model(ws, preco, saida, taxa_saida):
    ws["D35"] = preco
    lab, unit, inp, calc = ws["B35"], ws["C35"], ws["D35"], ws["D21"]
    hdr_b, hdr_g = ws["B6"], ws["G15"]
    g_lab, g_val, g_tot = ws["G16"], ws["I16"], ws["G25"]

    def inp_row(r, text, u, val, fmt, is_input=False, bold=False):
        ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = text, u, val
        style(ws[f"B{r}"], ws["B45"] if bold else lab)
        style(ws[f"C{r}"], unit)
        style(ws[f"D{r}"], inp if is_input else calc, fmt)

    ws["B107"] = "Dívida reestruturada (nova dívida): fluxo e cenários de retorno"
    style(ws["B107"], hdr_b)
    rows = [
        (108, "Data do default (D47)", "data", "=$D$47", DMY),
        (109, "Crédito no default (posição adquirida; congelado até a reestruturação)", "R$", "=$D$52", RS),
        (110, "Haircut de face na reestruturação (D48)", "%", "=$D$48", PCT),
        (111, "Data da reestruturação: emissão da dívida nova (D50)", "data", "=$D$50", DMY),
        (112, "Face da dívida nova = crédito × (1 − haircut)", "R$", "=$D$109*(1-$D$110)", RS),
        (113, "Remuneração da dívida nova (D56)", "% do CDI", "=$D$56", "0%"),
        (114, "Prazo da dívida nova (D57)", "anos", "=$D$57", "0.0"),
        (115, "Vencimento da dívida nova", "data", "=EDATE($D$111,12*$D$114)", DMY),
    ]
    for r, t, u, v, f in rows:
        inp_row(r, t, u, v, f)
    inp_row(116, "Carência de juros (juros capitalizados; = prazo × 12 → bullet com juros no vencimento)", "meses", 60, "0", True)
    inp_row(117, "Amortização", "texto", "Bullet no vencimento", "@")

    inp_row(119, "Cenário I (base): compra e carrega a dívida reestruturada até o vencimento", None, None, "General", bold=True)
    inp_row(120, "Preço de compra (% do PU PAR, D35)", "%", "=$D$35", PCT)
    inp_row(121, "TIR (% a.a., nominal)", "% a.a.", f"=XIRR({FIRST}133:{LAST}133,{FIRST}108:{LAST}108)", PCT)
    inp_row(122, "TIR em IPCA + (deflacionada pela inflação implícita até o vencimento)", "IPCA+ % a.a.",
            f"=(1+$D$121)/(1+{VL('$D$115', 6)})-1", PCT)
    inp_row(123, "MOIC", "x", f'=SUMIF({FIRST}133:{LAST}133,">0")/-SUMIF({FIRST}133:{LAST}133,"<0")', '0.00"x"')

    inp_row(125, "Cenário II: venda no mercado secundário a IPCA + taxa de saída", None, None, "General", bold=True)
    inp_row(126, "Data de saída (usar datas da grade trimestral, dia 26)", "data", saida, DMY, True)
    inp_row(127, "Taxa de saída (IPCA +, retorno real do comprador)", "IPCA+ % a.a.", taxa_saida, PCT, True)
    inp_row(128, "Índice de inflação implícita na saída (ETTJ ANBIMA)", "índice",
            f"=((1+{VL('$D$126', 5)})/(1+{VL('$D$126', 4)}))^{VL('$D$126', 3)}", "0.0000")
    inp_row(129, "Prazo da curva na saída (dias úteis ÷ 252)", "anos", f"={VL('$D$126', 3)}", "0.000")
    inp_row(130, "Valor de saída = VP do fluxo após a saída a IPCA + taxa", "R$", f"=SUM({FIRST}136:{LAST}136)", RS)
    inp_row(131, "Saldo do crédito na saída (dívida nova ou crédito no default)", "R$",
            f"=IFERROR(LOOKUP($D$126,{FIRST}108:{LAST}108,{FIRST}122:{LAST}122),0)", RS)
    inp_row(132, "PU de saída implícito (% do saldo do crédito)", "%", "=IFERROR($D$130/$D$131,0)", PCT)
    inp_row(133, "TIR (% a.a., nominal)", "% a.a.", f"=XIRR({FIRST}137:{LAST}137,{FIRST}108:{LAST}108)", PCT)
    inp_row(134, "TIR em IPCA + (deflacionada pela inflação implícita até a saída)", "IPCA+ % a.a.",
            f"=(1+$D$133)/(1+{VL('$D$126', 6)})-1", PCT)
    inp_row(135, "MOIC", "x", f'=SUMIF({FIRST}137:{LAST}137,">0")/-SUMIF({FIRST}137:{LAST}137,"<0")', '0.00"x"')

    # ---------------------------------------------------------------- fluxo trimestral
    ws["G107"] = "Fluxo trimestral da posição (R$/debênture): 22ª até o default, crédito congelado e dívida nova"
    style(ws["G107"], hdr_g)
    labels = {
        108: "Data (aquisição; depois 26/jan, abr, jul e out)",
        109: "Prazo da curva (dias úteis ÷ 252, ETTJ ANBIMA)",
        110: "Fator pré acumulado (ETTJ PRE)",
        111: "Índice de inflação implícita acumulado (pré ÷ real)",
        112: "CDI forward do período (% a.a.)",
        113: "Juros da dívida nova no período (% do saldo, % do CDI × CDI forward)",
        114: "Fluxo da 22ª até o default (cupons, linha 25)",
        115: "Dívida nova: saldo inicial",
        116: "(+) Emissão da dívida nova (face)",
        117: "(+) Juros do período",
        118: "(−) Juros pagos (após a carência)",
        119: "(−) Amortização no vencimento (principal + juros capitalizados)",
        120: "Dívida nova: saldo final",
        121: "Fluxo da dívida nova ao credor",
        122: "Saldo do crédito (22ª até o default; crédito congelado; dívida nova)",
        124: "Cenário I: fluxo do investidor (carrega até o vencimento)",
        126: "Cenário II: fluxo recebido até a saída",
        127: "Cenário II: fator de desconto do comprador (inflação implícita × IPCA + taxa)",
        128: "Cenário II: (+) valor de saída",
        133: "Cenário I: fluxo de investimento",
        136: "Cenário II: VP do fluxo após a saída",
        137: "Cenário II: fluxo de investimento",
    }
    for r, t in labels.items():
        ws[f"G{r}"] = t
        style(ws[f"G{r}"], g_tot if r in (120, 121, 124, 133, 137) else g_lab)
    for i, c in enumerate(COLS):
        p = COLS[i - 1] if i else None
        d = f"{c}$108"
        f = {}
        f[108] = "=$D$34" if i == 0 else ("=EDATE($D$14,3)" if i == 1 else f"=EDATE({p}108,3)")
        f[109] = f"={VL(d, 3)}"
        f[110] = f"=(1+{VL(d, 5)})^{c}109"
        f[111] = f"=((1+{VL(d, 5)})/(1+{VL(d, 4)}))^{c}109"
        if i == 0:
            f[112] = f[113] = 0
            f[115] = f[116] = f[117] = f[118] = f[119] = 0
        else:
            f[112] = f"=IFERROR(({c}110/{p}110)^(1/({c}109-{p}109))-1,0)"
            f[113] = f"=(1+$D$113*((1+{c}112)^(1/252)-1))^(({c}109-{p}109)*252)-1"
            f[115] = f"={p}120"
            f[116] = f"=IF(AND({c}108>=$D$111,{p}108<$D$111),$D$112,0)"
            f[117] = f"={c}115*{c}113"
            f[118] = f"=-IF({c}108>EDATE($D$111,$D$116),{c}117,0)"
            f[119] = f"=-IF(AND({c}108>=$D$115,{p}108<$D$115),{c}115+{c}116+{c}117+{c}118,0)"
        f[114] = (f"=IF({c}108<$D$47,SUMIFS($H$25:$BV$25,$H$3:$BV$3,\">\"&EOMONTH({c}108,-1),"
                  f"$H$3:$BV$3,\"<=\"&EOMONTH({c}108,0)),0)") if i else 0
        f[120] = f"=SUM({c}115:{c}119)"
        f[121] = f"=-({c}118+{c}119)"
        f[122] = (f"=IF({c}108<$D$47,IFERROR(LOOKUP({c}108,$H$3:$BV$3,$H$26:$BV$26),0),"
                  f"IF({c}108<$D$111,$D$109,{c}120))")
        f[124] = f"={c}114+{c}121"
        f[126] = f"=IF({c}108<=$D$126,{c}124,0)"
        f[127] = f"=IF({c}108>$D$126,($D$128/{c}111)*(1+$D$127)^(-({c}109-$D$129)),0)"
        f[128] = (f"=IF({c}108>=$D$126,$D$130,0)" if i == 0 else
                  f"=IF(AND({c}108>=$D$126,{p}108<$D$126),$D$130,0)")
        f[133] = "=-$D$42" if i == 0 else f"={c}124"
        f[136] = f"={c}124*{c}127"
        f[137] = f"=-$D$42+{c}128" if i == 0 else f"={c}126+{c}128"
        fmts = {108: DMY, 109: "0.000", 110: "0.0000", 111: "0.0000", 112: PCT2, 113: PCT2, 127: "0.0000"}
        for r, v in f.items():
            ws[f"{c}{r}"] = v
            src = g_val if r not in (120, 121, 124, 133, 137) else ws["I25"]
            style(ws[f"{c}{r}"], src, fmts.get(r, RS))

    # ---------------------------------------------------------------- tabelas de dados
    def table(top, col0, title, corner, cols, rows, r1, r2, fmt, cfmt, rfmt):
        h = L(col0)
        letters = [L(col0 + 1 + i) for i in range(len(cols))]
        ws[f"{h}{top}"] = title
        style(ws[f"{h}{top}"], ws["G72"])
        ws[f"{h}{top + 1}"] = corner
        style(ws[f"{h}{top + 1}"], ws["H73"], fmt)
        for c, v in zip(letters, cols):
            ws[f"{c}{top + 1}"] = v
            style(ws[f"{c}{top + 1}"], ws["I73"], cfmt)
        for k, v in enumerate(rows):
            r = top + 2 + k
            ws[f"{h}{r}"] = v
            style(ws[f"{h}{r}"], ws["H74"], rfmt)
            for c in letters:
                ws[f"{c}{r}"].value = None
                style(ws[f"{c}{r}"], ws["I74"], fmt)
        ref = f"{letters[0]}{top + 2}:{letters[-1]}{top + 1 + len(rows)}"
        ws[f"{letters[0]}{top + 2}"] = DataTableFormula(ref=ref, ca="1", dt2D="1", dtr="1", r1=r1, r2=r2)

    ws["G140"] = "Tabelas de dados da seção (Excel: Dados > Teste de hipóteses > Tabela de dados)"
    style(ws["G140"], hdr_g)
    table(141, 8, "Cenário I | TIR nominal (% a.a.): preço de compra (% do PU PAR) × haircut", "=$D$121",
          HAIRCUTS, PRECOS, "D48", "D35", PCT, "0%", "0%")
    table(141, 14, "Cenário I | TIR em IPCA + (% a.a.): preço × haircut", "=$D$122",
          HAIRCUTS, PRECOS, "D48", "D35", PCT, "0%", "0%")
    table(165, 8, "Cenário II | TIR nominal (% a.a.): taxa de saída (IPCA +) × data de saída (preço de D35)", "=$D$133",
          SAIDAS, TAXAS, "D126", "D127", PCT, "mmm/yy", "0.0%")
    table(177, 8, "Cenário II | PU de saída implícito (% do saldo do crédito): taxa de saída × data de saída", "=$D$132",
          SAIDAS, TAXAS, "D126", "D127", PCT, "mmm/yy", "0.0%")
    table(189, 8, "Cenário II | TIR em IPCA + (% a.a.): taxa de saída × data de saída", "=$D$134",
          SAIDAS, TAXAS, "D126", "D127", PCT, "mmm/yy", "0.0%")


RESUMO = [
    ("h", "Cenário I (base): compra e carrega a dívida reestruturada até o vencimento", None, None),
    ("n", "Preço de compra (% do PU PAR)", "D35", "0.0%"),
    ("n", "TIR nominal", "D121", "0.0%"),
    ("n", "TIR em IPCA +", "D122", "0.0%"),
    ("n", "MOIC", "D123", '0.00"x"'),
    ("n", "Vencimento da dívida nova", "D115", "dd/mm/yy"),
    ("n", "Face da dívida nova (R$/deb.)", "D112", "#,##0.00"),
    (None, None, None, None),
    ("h", "Cenário II: venda no secundário a IPCA + taxa de saída", None, None),
    ("n", "Data de saída", "D126", "dd/mm/yy"),
    ("n", "Taxa de saída (IPCA +)", "D127", "0.0%"),
    ("n", "Valor de saída (R$/deb.)", "D130", "#,##0.00"),
    ("n", "PU de saída implícito (% do saldo do crédito)", "D132", "0.0%"),
    ("n", "TIR nominal", "D133", "0.0%"),
    ("n", "TIR em IPCA +", "D134", "0.0%"),
    ("n", "MOIC", "D135", '0.00"x"'),
    (None, None, None, None),
    ("h", "Referência (v14): venda da dívida nova na reestruturação a IPCA + D58", None, None),
] + v14.RESUMO[1:]


def resumo(ws):
    hdr = [copy.copy(ws.cell(25, c)._style) for c in (2, 3, 4)]
    nrm = [copy.copy(ws.cell(26, c)._style) for c in (2, 3, 4)]
    blank = [copy.copy(ws.cell(80, c)._style) for c in (2, 3, 4)]
    for r in range(25, 25 + len(RESUMO) + 5):
        for c in (2, 3, 4):
            ws.cell(r, c).value = None
            ws.cell(r, c)._style = copy.copy(blank[c - 2])
    for i, (kind, lab, ref, fmt) in enumerate(RESUMO):
        r = 25 + i
        if kind is None:
            continue
        for c in (2, 3, 4):
            ws.cell(r, c)._style = copy.copy((hdr if kind == "h" else nrm)[c - 2])
        ws.cell(r, 2).value = lab
        if kind == "h":
            ws.cell(r, 3).value, ws.cell(r, 4).value = "AMERE2", "AMERF2"
            continue
        for c, s in ((3, "AMERE2"), (4, "AMERF2")):
            ws.cell(r, c).value = ref.format(s=s) if ref.startswith("=") else f"='Model {s}'!{ref}"
            ws.cell(r, c).number_format = fmt


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--preco", type=float, default=0.40)
    ap.add_argument("--saida", default="26/07/2029")
    ap.add_argument("--taxa-saida", type=float, default=0.20)
    a = ap.parse_args()
    saida = dt.datetime.strptime(a.saida, "%d/%m/%Y")
    wb = load_workbook(a.base)
    for name in ("Model AMERE2", "Model AMERF2"):
        model(wb[name], a.preco, saida, a.taxa_saida)
    resumo(wb["Resumo"])
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
