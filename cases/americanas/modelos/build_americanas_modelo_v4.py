"""ATENÇÃO: o xlsx v4 commitado é a versão revisada pelo usuário (22/12/2026). Este script gera
a versão anterior, sem os ajustes dele; não rode por cima do v4. Novas versões partem do xlsx revisado.

Modelo v4 da Americanas: three-statement model (DRE, balanço e DFC) até 2034E.

Parte do modelo v3 (premissas e DRE projetada) e acrescenta:
- colunas 2032E-2034E (W:Y), com as fórmulas e premissas de 2031E;
- visão gerencial pré-IFRS 16 na projeção: aluguel no SG&A (dentro do EBITDA), sem depreciação do
  direito de uso e sem encargos de arrendamento; direito de uso e passivo de arrendamento constantes;
- capital de giro em dias, roll-forward do imobilizado e do intangível, cronograma da dívida por série
  (AMERE2, AMERF2, AMERG2 e empréstimos bancários), prejuízos acumulados pelo lucro do período;
- balanço e DFC projetados (4T26E, 2026E e 2027E-2034E), caixa = resultado da DFC (pode ficar negativo),
  check do balanço, EBITDA gerencial, FCFF e indicadores de dívida.

Salva com openpyxl (sem cópia recalculada pelo LibreOffice).
"""
from copy import copy
from datetime import datetime
import re

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI

SRC = "Vision_Brazil_-_Americanas_modelo_v3.xlsx"
OUT = "Vision_Brazil_-_Americanas_modelo_v4_gerado.xlsx"  # não sobrescreve o v4 revisado

wb = openpyxl.load_workbook(SRC)
ws = wb["3 Demonstrações"]

HIST = [L(c) for c in range(CI("D"), CI("O") + 1)]     # 2017A..3T26
ANN_HIST = [L(c) for c in range(CI("D"), CI("L") + 1)]  # 2017A..2025A
QH = ["M", "N", "O"]                                    # 1T26..3T26
P, Q = "P", "Q"
YRS = [L(c) for c in range(CI("R"), CI("Y") + 1)]       # 2027E..2034E
PROJ = [P, Q] + YRS
ALLC = HIST + PROJ
LASTC = "Y"

NUM = '#,##0;\\(#,##0\\);\\-'
PCT = '0.0%;\\(0.0%\\);\\-'
DAYS = '0.0;\\(0.0\\);\\-'
MULT = '0.0"x";\\(0.0"x"\\);\\-'
DATE = 'dd/mm/yy'

BLUE, BLACK, GREY = "FF0000FF", "FF000000", "FF7F7F7F"
F_IN = PatternFill("solid", fgColor="FFFFFCCB")
F_SEC = PatternFill("solid", fgColor="FF0C2842")
F_SUB = PatternFill("solid", fgColor="FFDCEBF7")
F_TOT = PatternFill("solid", fgColor="FFF2F2F2")
NOFILL = PatternFill(fill_type=None)
CENTER = Alignment(horizontal="center")
THIN = Side(style="thin")


def prev(c):
    return L(CI(c) - 1)


# ---------------------------------------------------------------------------
# 1. Colunas 2032E-2034E: copia V para W, X e Y (fórmulas transladadas e estilos)
# ---------------------------------------------------------------------------
for r in range(1, ws.max_row + 1):
    src = ws[f"V{r}"]
    for c in ["W", "X", "Y"]:
        dst = ws[f"{c}{r}"]
        v = src.value
        if isinstance(v, str) and v.startswith("="):
            v = Translator(v, origin=f"V{r}").translate_formula(f"{c}{r}")
        dst.value = v
        if src.has_style:
            dst._style = copy(src._style)
ws["W3"], ws["X3"], ws["Y3"] = "2032E", "2033E", "2034E"
for c in ["W", "X", "Y"]:
    ws.column_dimensions[c].width = ws.column_dimensions["V"].width or 8.68
ws.column_dimensions["Z"].width = 3.77
ws.freeze_panes = "D4"

ws["B4"] = ("Realizado: 2017A-3T26 · Projetado: 4T26E-2034E · Projeção na visão gerencial pré-IFRS 16 "
            "(aluguel no SG&A; direito de uso e passivo de arrendamento constantes) · 2017A-2020A: B2W "
            "Companhia Digital (antecessora jurídica; só o digital); 2021A inclui o varejo físico da LASA "
            "a partir de jun/21; balanço de 2020 reapresentado na DFP 2022")


# ---------------------------------------------------------------------------
# helpers de estilo
# ---------------------------------------------------------------------------
def style(cell, fmt=NUM, color=BLACK, bold=False, italic=False, fill=None, center=True):
    cell.number_format = fmt
    cell.font = Font(name=ws["B15"].font.name, sz=ws["B15"].font.sz, color=color, b=bold, i=italic)
    cell.fill = fill if fill is not None else NOFILL
    if center:
        cell.alignment = CENTER


def put(ref, val, fmt=NUM, inp=False, bold=False, italic=False, fill=None):
    c = ws[ref]
    c.value = val
    style(c, fmt, BLUE if inp else BLACK, bold, italic, F_IN if inp else fill)
    return c


def label(r, text, unit="R$ mm", bold=False, italic=False, grey=False):
    b = ws[f"B{r}"]
    b.value = text
    b.font = Font(name=ws["B15"].font.name, sz=ws["B15"].font.sz, b=bold, i=italic,
                  color=GREY if grey else BLACK)
    if unit is not None:
        c = ws[f"C{r}"]
        c.value = unit
        c.font = Font(name=ws["C15"].font.name, sz=ws["C15"].font.sz, i=True, color=GREY)


def note(r, text):
    b = ws[f"B{r}"]
    b.value = text
    b.font = Font(name=ws["B11"].font.name, sz=ws["B11"].font.sz, i=True, color="FF404040")


def band(r, text, fill, white=False, hdr=None):
    for c in range(2, CI(LASTC) + 1):
        ws.cell(r, c).fill = copy(fill)
    b = ws[f"B{r}"]
    b.value = text
    b.font = Font(name=ws["B15"].font.name, sz=ws["B15"].font.sz, b=True,
                  color="FFFFFFFF" if white else BLACK)
    if hdr:
        for col, txt in hdr.items():
            ws[f"{col}{r}"].value = txt
            ws[f"{col}{r}"].font = Font(name=ws["B15"].font.name, sz=ws["B15"].font.sz, b=True,
                                       color="FFFFFFFF" if white else BLACK)
            ws[f"{col}{r}"].alignment = CENTER


def total_style(r):
    for c in range(2, CI(LASTC) + 1):
        cell = ws.cell(r, c)
        cell.fill = copy(F_TOT)
        cell.border = Border(top=THIN)
        f = copy(cell.font)
        f.b = True
        cell.font = f


# ---------------------------------------------------------------------------
# 2. Nova seção (linhas 258+): premissas do balanço, cronograma da dívida e indicadores
# ---------------------------------------------------------------------------
R = {}
r0 = 258
band(r0, "4. Premissas do balanço e da DFC, cronograma da dívida e indicadores "
         "(projeção gerencial pré-IFRS 16)", F_SEC, white=True)
note(r0 + 1, "Inputs em azul com fundo amarelo. Projeção: 4T26E (trimestre), 2026E (9M26 realizado + 4T26E) e "
             "2027E-2034E (anual). Caixa = resultado da DFC, sem revolver: pode ficar negativo (custo do caixa "
             "negativo ao custo da dívida, % do CDI da linha 75).")

# -- datas do período
r = r0 + 3
band(r, "Datas do período e CDI", F_SUB, hdr={"D": "Parâmetro"})
R["ini"], R["fim"], R["cdi"] = r + 1, r + 2, r + 3
label(R["ini"], "Início do período", "data")
label(R["fim"], "Fim do período", "data")
label(R["cdi"], "CDI do período (4T26E: CDI de 2026E)", "% a.a.")
put(f"P{R['ini']}", datetime(2026, 9, 30), DATE, inp=True)
put(f"P{R['fim']}", datetime(2026, 12, 31), DATE, inp=True)
put(f"Q{R['ini']}", datetime(2025, 12, 31), DATE, inp=True)
put(f"Q{R['fim']}", f"=P{R['fim']}", DATE)
for c in YRS:
    put(f"{c}{R['ini']}", f"={prev(c)}{R['fim']}", DATE)
    put(f"{c}{R['fim']}", f"=EDATE({prev(c)}{R['fim']},12)", DATE)
put(f"P{R['cdi']}", "=$Q$10", PCT)
put(f"Q{R['cdi']}", "=Q10", PCT)
for c in YRS:
    put(f"{c}{R['cdi']}", f"={c}10", PCT)

# -- capital de giro
r = R["cdi"] + 2
band(r, "Capital de giro (dias; anual: saldo ÷ fluxo do ano × 365; trimestre: fluxo × 4)", F_SUB)
R["dcr"], R["dest"], R["dforn"], R["drs"] = r + 1, r + 2, r + 3, r + 4
label(R["dcr"], "Contas a receber de clientes, dias da receita líquida", "dias")
label(R["dest"], "Estoques, dias do CMV", "dias")
label(R["dforn"], "Fornecedores (CP + LP), dias do CMV", "dias")
label(R["drs"], "Risco sacado (CP + LP), dias do CMV", "dias")
WC = {R["dcr"]: ("{c}121", "{c}92", 1), R["dest"]: ("{c}123", "{c}93", -1),
      R["dforn"]: ("({c}147+{c}163)", "{c}93", -1), R["drs"]: ("({c}148+{c}164)", "{c}93", -1)}
for row, (bal, flow, sg) in WC.items():
    for c in ANN_HIST + QH:
        k = 4 if c in QH else 1
        sgn = "-" if sg < 0 else ""
        put(f"{c}{row}", f"=IFERROR({bal.format(c=c)}/({sgn}{flow.format(c=c)}*{k})*365,0)", DAYS)
# premissa: dias de 2025A (fim de ano, com a sazonalidade do 4T)
WC_IN = {R["dcr"]: 43.5, R["dest"]: 75.2, R["dforn"]: 110.5, R["drs"]: 12.5}
for row, v in WC_IN.items():
    put(f"P{row}", v, DAYS, inp=True)
    put(f"Q{row}", f"=P{row}", DAYS)
    for c in YRS:
        put(f"{c}{row}", f"={prev(c) if c != 'R' else 'P'}{row}", DAYS, inp=True)
note(R["drs"] + 1, "Premissa: dias de 2025A (saldo de fim de ano). Demais contas do balanço constantes no saldo de "
                   "3T26 (tributos a recuperar, depósitos judiciais, mantidos para venda, provisões, outros).")

# -- imobilizado e intangível
r = R["drs"] + 3
band(r, "Imobilizado e intangível", F_SUB)
R["capex%"], R["intg%"], R["da%"] = r + 1, r + 2, r + 3
R["imo0"], R["imoc"], R["imod"], R["imo1"] = r + 4, r + 5, r + 6, r + 7
R["int0"], R["intc"], R["intd"], R["int1"] = r + 8, r + 9, r + 10, r + 11
R["capex"], R["da"] = r + 12, r + 13
label(R["capex%"], "Capex (imobilizado + intangível), % da receita líquida", "%")
label(R["intg%"], "   parcela do capex em intangível", "%")
label(R["da%"], "D&A, % do saldo inicial (a.a.)", "%")
label(R["imo0"], "Imobilizado: saldo inicial")
label(R["imoc"], "   (+) capex")
label(R["imod"], "   (−) depreciação")
label(R["imo1"], "Imobilizado: saldo final", bold=True)
label(R["int0"], "Intangível: saldo inicial")
label(R["intc"], "   (+) capex")
label(R["intd"], "   (−) amortização")
label(R["int1"], "Intangível: saldo final", bold=True)
label(R["capex"], "Capex total", bold=True)
label(R["da"], "D&A do imobilizado e do intangível (sem direito de uso)", bold=True)
for c in ANN_HIST + QH:
    put(f"{c}{R['capex%']}", f"=IFERROR(-{c}234/{c}92,0)", PCT)
# 9M26: D&A implícita sem direito de uso = saldo inicial + capex − saldo final
put(f"O{R['da%']}", "=IFERROR((L139+L140-SUM(M234:O234)-O139-O140)/(L139+L140)*4/3,0)", PCT)
for c in [P] + YRS:
    put(f"{c}{R['capex%']}", 0.015 if c == P else f"={'P' if c == 'R' else prev(c)}{R['capex%']}", PCT, inp=True)
    put(f"{c}{R['intg%']}", 0.30 if c == P else f"={'P' if c == 'R' else prev(c)}{R['intg%']}", PCT, inp=True)
    put(f"{c}{R['da%']}", 0.22 if c == P else f"={'P' if c == 'R' else prev(c)}{R['da%']}", PCT, inp=True)
for c in [P] + YRS:
    b = "O" if c == P else ("Q" if c == "R" else prev(c))
    k = "/4" if c == P else ""
    put(f"{c}{R['imo0']}", f"={b}139")
    put(f"{c}{R['imoc']}", f"={c}{R['capex']}*(1-{c}{R['intg%']})")
    put(f"{c}{R['imod']}", f"=-{c}{R['imo0']}*{c}{R['da%']}{k}")
    put(f"{c}{R['imo1']}", f"={c}{R['imo0']}+{c}{R['imoc']}+{c}{R['imod']}", bold=True)
    put(f"{c}{R['int0']}", f"={b}140")
    put(f"{c}{R['intc']}", f"={c}{R['capex']}*{c}{R['intg%']}")
    put(f"{c}{R['intd']}", f"=-{c}{R['int0']}*{c}{R['da%']}{k}")
    put(f"{c}{R['int1']}", f"={c}{R['int0']}+{c}{R['intc']}+{c}{R['intd']}", bold=True)
    put(f"{c}{R['capex']}", f"={c}28*{c}{R['capex%']}", bold=True)
    put(f"{c}{R['da']}", f"=-({c}{R['imod']}+{c}{R['intd']})", bold=True)
put(f"Q{R['imo1']}", f"=P{R['imo1']}", bold=True)
put(f"Q{R['int1']}", f"=P{R['int1']}", bold=True)
for c in ANN_HIST + QH:
    put(f"{c}{R['capex']}", f"=-{c}234", bold=True)
put(f"Q{R['capex']}", f"=SUM(M{R['capex']}:P{R['capex']})", bold=True)

# -- arrendamentos
r = R["da"] + 2
band(r, "Arrendamentos (gerencial pré-IFRS 16)", F_SUB)
R["lpag"], R["alug"] = r + 1, r + 2
label(R["lpag"], "Pagamentos de arrendamento (juros + principal; histórico pela DFC; projeção = aluguel)")
label(R["alug"], "Aluguel nas despesas (só na projeção; reajuste anual pelo IPCA)")
for c in HIST:
    put(f"{c}{R['lpag']}", f"=-({c}226+{c}248)")
put(f"P{R['lpag']}", f"=O{R['lpag']}")
put(f"Q{R['lpag']}", f"=SUM(M{R['lpag']}:P{R['lpag']})")
for c in YRS:
    put(f"{c}{R['lpag']}", f"={prev(c)}{R['lpag']}*(1+{c}9)")
for c in HIST:
    put(f"{c}{R['alug']}", 0)
for c in [P] + YRS:
    put(f"{c}{R['alug']}", f"=-{c}{R['lpag']}")
put(f"Q{R['alug']}", f"=SUM(M{R['alug']}:P{R['alug']})")
note(R["alug"] + 1, "4T26E = pagamentos do 3T26 (juros R$ 107 mm + principal R$ 93 mm). 2026E mistura 9M26 publicado "
                    "(IFRS 16) e 4T26E gerencial. Projeção sem depreciação do direito de uso e sem encargos de "
                    "arrendamento; direito de uso e passivo de arrendamento constantes no saldo de 3T26.")

# -- cronograma da dívida
r = R["alug"] + 3
band(r, "Cronograma da dívida (juros trimestrais pagos em caixa; amortização no vencimento)", F_SUB,
     hdr={"D": "Parâmetro"})
R["refi"], R["usinf"], R["fx"] = r + 1, r + 2, r + 3
label(R["refi"], "Parcela do vencimento refinanciada com dívida nova", "%")
put(f"D{R['refi']}", 0.0, PCT, inp=True)
label(R["usinf"], "Inflação americana", "% a.a.")
put(f"D{R['usinf']}", 0.025, PCT, inp=True)
label(R["fx"], "Desvalorização do real (diferencial de inflação: IPCA − inflação americana)", "% a.a.")
for c in [P, Q] + YRS:
    put(f"{c}{R['fx']}", f"={'Q' if c == P else c}9-$D${R['usinf']}", PCT)

SERIES = [
    ("AMERE2 (22ª emissão, 1ª série, prioritária): 128% do CDI, bullet em jul/28", 1363, datetime(2028, 7, 26),
     "cdi", 1.28, False),
    ("AMERF2 (22ª emissão, 2ª série): 128% do CDI, bullet em jul/29", 689, datetime(2029, 7, 26),
     "cdi", 1.28, False),
    ("AMERG2 (22ª emissão, 3ª série, em USD): PTAX + 8,35% a.a., bullet em jul/29", None, datetime(2029, 7, 26),
     "fix", 0.0835, True),
    ("Empréstimos bancários (premissa: rolados, sem amortização)", None, datetime(2099, 12, 31),
     "cdi", 1.28, False),
]
r = R["fx"] + 2
ser_rows = []
for name, bal, mat, kind, cost, usd in SERIES:
    s = dict(hdr=r, bal=r + 1, mat=r + 2, cost=r + 3, bop=r + 4, fxa=r + 5, am=r + 6, cap=r + 7, eop=r + 8,
             jur=r + 9)
    ws[f"B{r}"].value = name
    ws[f"B{r}"].font = Font(name=ws["B15"].font.name, sz=ws["B15"].font.sz, b=True)
    label(s["bal"], "   saldo em 3T26")
    label(s["mat"], "   vencimento", "data")
    label(s["cost"], "   custo, % do CDI" if kind == "cdi" else "   taxa em USD", "%" if kind == "cdi" else "% a.a.")
    label(s["bop"], "   saldo inicial")
    label(s["fxa"], "   (+) variação cambial")
    label(s["am"], "   (−) amortização")
    label(s["cap"], "   (+) refinanciamento")
    label(s["eop"], "   saldo final", bold=True)
    label(s["jur"], "   juros do período")
    ser_rows.append(s)
    r += 11
E2, F2, G2, BK = ser_rows
put(f"D{E2['bal']}", 1363, NUM, inp=True)
put(f"D{F2['bal']}", 689, NUM, inp=True)
put(f"D{G2['bal']}", f"=O150+O166-D{E2['bal']}-D{F2['bal']}", NUM)
put(f"D{BK['bal']}", "=O149+O165", NUM)
for s, (_, _, mat, kind, cost, usd) in zip(ser_rows, SERIES):
    put(f"D{s['mat']}", mat, DATE, inp=True)
    put(f"D{s['cost']}", cost, PCT if kind == "fix" else '0%', inp=True)
    for c in [P] + YRS:
        b = "O" if c == P else ("Q" if c == "R" else prev(c))
        bop = f"$D${s['bal']}" if c == P else f"{b}{s['eop']}"
        days = f"MAX(0,MIN({c}${R['fim']},$D${s['mat']})-{c}${R['ini']})/365"
        put(f"{c}{s['bop']}", f"={bop}")
        if usd:
            put(f"{c}{s['fxa']}", f"={c}{s['bop']}*{c}${R['fx']}*{days}")
            rate = f"$D${s['cost']}"
        else:
            put(f"{c}{s['fxa']}", 0)
            rate = f"{c}${R['cdi']}*$D${s['cost']}"
        put(f"{c}{s['am']}", f"=-IF(AND($D${s['mat']}>{c}${R['ini']},$D${s['mat']}<={c}${R['fim']}),"
                             f"{c}{s['bop']}+{c}{s['fxa']},0)")
        put(f"{c}{s['cap']}", f"=-{c}{s['am']}*$D${R['refi']}")
        put(f"{c}{s['eop']}", f"={c}{s['bop']}+{c}{s['fxa']}+{c}{s['am']}+{c}{s['cap']}", bold=True)
        put(f"{c}{s['jur']}", f"={c}{s['bop']}*{rate}*{days}")
    put(f"Q{s['eop']}", f"=P{s['eop']}", bold=True)

r = BK["jur"] + 2
R["dtot"], R["dcp"], R["jtot"], R["fxtot"], R["amtot"], R["captot"], R["neg"], R["jneg"] = range(r, r + 8)
label(R["dtot"], "Dívida bruta: saldo final (empréstimos + debêntures)", bold=True)
label(R["dcp"], "   debêntures com vencimento em até 12 meses (circulante)")
label(R["jtot"], "Juros da dívida")
label(R["fxtot"], "Variação cambial (AMERG2; sem efeito caixa)")
label(R["amtot"], "Amortizações")
label(R["captot"], "Captações (refinanciamento)")
label(R["neg"], "Caixa negativo no início do período (caixa + TVM)")
label(R["jneg"], "Custo do caixa negativo (CDI × custo da dívida da linha 75)")
for c in [P, Q] + YRS:
    put(f"{c}{R['dtot']}", "=" + "+".join(f"{c}{s['eop']}" for s in ser_rows), bold=True)
for c in [P] + YRS:
    put(f"{c}{R['dcp']}", "=" + "+".join(f"IF($D${s['mat']}<=EDATE({c}${R['fim']},12),{c}{s['eop']},0)"
                                         for s in (E2, F2, G2)))
    put(f"{c}{R['jtot']}", "=" + "+".join(f"{c}{s['jur']}" for s in ser_rows))
    put(f"{c}{R['fxtot']}", "=" + "+".join(f"{c}{s['fxa']}" for s in ser_rows))
    put(f"{c}{R['amtot']}", "=" + "+".join(f"{c}{s['am']}" for s in ser_rows))
    put(f"{c}{R['captot']}", "=" + "+".join(f"{c}{s['cap']}" for s in ser_rows))
    b = "O" if c == P else ("Q" if c == "R" else prev(c))
    put(f"{c}{R['neg']}", f"=MIN(0,{b}64)")
    k = "/4" if c == P else ""
    put(f"{c}{R['jneg']}", f"=-{c}{R['neg']}*{c}{R['cdi']}*{c}75{k}")
put(f"Q{R['dcp']}", f"=P{R['dcp']}")
note(R["jneg"] + 1, "Saldos em 3T26: AMERE2 e AMERF2 pelo PU do SND × quantidade; AMERG2 = debêntures do balanço − "
                    "AMERE2 − AMERF2. Sem amortizações extraordinárias do cash sweep (venda de UPIs).")

# -- indicadores
r = R["jneg"] + 3
band(r, "EBITDA gerencial, fluxo de caixa livre e indicadores", F_SUB)
R["ebitda"], R["ebm"], R["fcff"], R["fcfe"], R["cxtvm"], R["dl"], R["dlx"], R["cob"], R["chk"] = range(r + 1, r + 10)
label(R["ebitda"], "EBITDA gerencial pré-IFRS 16 (EBITDA − pagamentos de arrendamento)", bold=True)
label(R["ebm"], "   margem EBITDA gerencial", "%")
label(R["fcff"], "FCFF gerencial (operacional + juros pagos da dívida + investimento − principal de arrendamento)",
      bold=True)
label(R["fcfe"], "Fluxo de caixa após serviço da dívida (variação de caixa)")
label(R["cxtvm"], "Caixa e TVM (fim do período)")
label(R["dl"], "Dívida líquida (sem arrendamento)")
label(R["dlx"], "Dívida líquida / EBITDA gerencial", "x")
label(R["cob"], "EBITDA gerencial / juros da dívida", "x")
label(R["chk"], "Check: ativo − (passivo + PL)", bold=True)
for c in HIST:
    put(f"{c}{R['ebitda']}", f"={c}112-{c}{R['lpag']}", bold=True)
for c in [P] + YRS:
    put(f"{c}{R['ebitda']}", f"={c}112", bold=True)
put(f"Q{R['ebitda']}", f"=SUM(M{R['ebitda']}:P{R['ebitda']})", bold=True)
for c in ALLC:
    put(f"{c}{R['ebm']}", f"=IFERROR({c}{R['ebitda']}/{c}92,0)", PCT)
    put(f"{c}{R['fcff']}", f"={c}230-{c}225+{c}242+{c}248", bold=True)
    put(f"{c}{R['fcfe']}", f"={c}255")
    put(f"{c}{R['cxtvm']}", f"={c}119+{c}120+{c}131")
    put(f"{c}{R['dl']}", f"={c}191")
    put(f"{c}{R['chk']}", f"=ROUND({c}144-{c}187,3)", bold=True)
for c in ANN_HIST + [Q] + YRS:
    put(f"{c}{R['dlx']}", f"=IFERROR(IF({c}{R['ebitda']}>0,{c}{R['dl']}/{c}{R['ebitda']},\"n.s.\"),0)", MULT)
for c in [Q] + YRS:
    put(f"{c}{R['cob']}", f"=IFERROR({c}{R['ebitda']}/-{c}74,0)", MULT)
note(R["chk"] + 1, "Histórico do FCFF pela DFC publicada (IFRS 16: juros de arrendamento no operacional e principal "
                   "no financiamento); na projeção, aluguel já está no operacional. n.s. = EBITDA negativo.")
LAST_ROW = R["chk"] + 1

# ---------------------------------------------------------------------------
# 3. Ajustes nas premissas da DRE (linhas 47-79) para a visão pré-IFRS 16 e a dívida por série
# ---------------------------------------------------------------------------
for c in PROJ:
    ws[f"{c}47"].value = f"={c}39+{c}45+{c}42+{c}{R['alug']}"
ws["B47"].value = "SG&A sem D&A (projeção inclui o aluguel, gerencial pré-IFRS 16)"
for c in [P] + YRS:
    ws[f"{c}49"].value = f"=-{c}{R['da']}"
for c in [P, Q] + YRS:
    ws[f"{c}50"].value = f"=IFERROR(-{c}49/{c}28,0)"
    style(ws[f"{c}50"], PCT, BLACK, italic=True)
ws["B49"].value = "Depreciação e amortização (nas despesas; projeção sem direito de uso)"
ws["B50"].value = "   % da receita líquida (projeção: cronograma do imobilizado e do intangível)"
ws["B63"].value = ("Saldos: balanço histórico e projetado (caixa e dívida do balanço; arrendamento constante na "
                   "visão pré-IFRS 16). Juros e rendimentos sobre o saldo do início do período.")
for c in PROJ:
    ws[f"{c}64"].value = f"={c}119+{c}120+{c}131"
    ws[f"{c}65"].value = f"={c}190"
    ws[f"{c}66"].value = f"={c}192"
ws["B64"].value = "Caixa, equivalentes e aplicações (saldo do balanço)"
ws["B65"].value = "Dívida bruta (saldo do balanço; juros pelo cronograma por série)"
ws["B66"].value = "Passivo de arrendamento (saldo do balanço; constante na projeção)"
ws["P67"].value = "=MAX(0,O64)*Q10*P68/4"
for c in YRS:
    ws[f"{c}67"].value = f"=MAX(0,{prev(c) if c != 'R' else 'Q'}64)*{c}10*{c}68"
ws["B67"].value = "Rendimento de caixa e aplicações (sobre o saldo positivo do início do período)"
for c in [P] + YRS:
    ws[f"{c}74"].value = f"=-({c}{R['jtot']}+{c}{R['fxtot']}+{c}{R['jneg']})"
    ws[f"{c}76"].value = 0
    ws[f"{c}77"].value = None
ws["B74"].value = ("Juros de empréstimos, debêntures, risco sacado e antecipação (projeção: cronograma por série, "
                   "variação cambial da AMERG2 e custo do caixa negativo)")
ws["B76"].value = "Encargos de arrendamento (zero na projeção, gerencial pré-IFRS 16)"

# -- recalibração das premissas operacionais para a visão gerencial pré-IFRS 16
#    (margem bruta no nível de 2025A/9M26; ganho de margem vem do SG&A)
GM = dict(zip(YRS, [0.265, 0.270, 0.270, 0.270, 0.270, 0.270, 0.270, 0.270]))
PES = dict(zip(YRS, [-0.03, -0.02, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0]))
COM = dict(zip(YRS, [0.0800, 0.0775, 0.0750, 0.0750, 0.0750, 0.0750, 0.0750, 0.0750]))
for c in YRS:
    put(f"{c}34", GM[c], PCT, inp=True, italic=True)
    put(f"{c}40", PES[c], PCT, inp=True, italic=True)
    put(f"{c}46", COM[c], PCT, inp=True, italic=True)
ws["B34"].value = ("   Margem bruta (projeção: 26,5% em 2027E e 27,0% a partir de 2028E, nível de 2025A e do 9M26)")
ws["B40"].value = ("   variação nominal (histórico) | 4T26E contra 3T26 | crescimento real (projeção: −3% em 2027E "
                   "e −2% em 2028E, ganho de eficiência)")
ws["B46"].value = "   % da receita líquida (projeção: de 8,2% a 7,5% em 2029E, nível do 2T26)"

# ---------------------------------------------------------------------------
# 4. Balanço projetado (P = 4T26E; Q = P; R:Y anual)
# ---------------------------------------------------------------------------
CONST = [120, 122, 124, 125, 126, 127, 128, 131, 132, 133, 134, 135, 136, 137, 138, 141, 142,
         151, 152, 153, 154, 155, 156, 157, 158, 159, 160, 164, 165, 167, 168, 169, 170, 171, 172, 173,
         177, 178, 179, 180, 181, 182, 184, 185]
TOTALS = [129, 143, 144, 161, 174, 186, 187, 190, 191, 192, 193, 194]
for c in [P] + YRS:
    b = "O" if c == P else ("Q" if c == "R" else prev(c))
    for rr in CONST:
        put(f"{c}{rr}", f"={b}{rr}")
    put(f"{c}119", f"={b}119+{c}255")
    put(f"{c}121", f"={c}{R['dcr']}*{'Q' if c == P else c}92/365")
    put(f"{c}123", f"={c}{R['dest']}*-{'Q' if c == P else c}93/365")
    put(f"{c}139", f"={c}{R['imo1']}")
    put(f"{c}140", f"={c}{R['int1']}")
    forn = f"{c}{R['dforn']}*-{'Q' if c == P else c}93/365"
    put(f"{c}147", f"={forn}*{b}147/({b}147+{b}163)")
    put(f"{c}163", f"={forn}*{b}163/({b}147+{b}163)")
    put(f"{c}148", f"={c}{R['drs']}*-{'Q' if c == P else c}93/365")
    put(f"{c}149", f"={c}{BK['eop']}")
    put(f"{c}150", f"={c}{R['dcp']}")
    put(f"{c}166", f"={c}{R['dtot']}-{c}149-{c}150")
    put(f"{c}183", f"={b}183+{c}109")
for c in [Q]:
    for rr in list(range(119, 129)) + list(range(131, 143)) + list(range(147, 161)) + list(range(163, 174)) + \
              list(range(177, 186)):
        put(f"Q{rr}", f"=P{rr}")
for c in PROJ:
    for rr in TOTALS:
        f = ws[f"O{rr}"].value
        put(f"{c}{rr}", Translator(f, origin=f"O{rr}").translate_formula(f"{c}{rr}"),
            bold=ws[f"O{rr}"].font.b, fill=copy(ws[f"O{rr}"].fill) if ws[f"O{rr}"].fill.fill_type else None)
# check na linha 195
label(195, "Check: ativo − (passivo + PL)", None, italic=True, grey=True)
for c in ALLC:
    put(f"{c}195", f"=ROUND({c}144-{c}187,3)", NUM, italic=True)

# ---------------------------------------------------------------------------
# 5. DFC projetada (P = 4T26E; Q = soma de 1T26 a 4T26E; R:Y anual)
# ---------------------------------------------------------------------------
def d(c, rows, sign=-1):
    """variação dos saldos (ativo: sign=-1, passivo: sign=+1) contra o período anterior."""
    b = "O" if c == P else ("Q" if c == "R" else prev(c))
    s = "+".join(f"{c}{x}" for x in rows)
    t = "+".join(f"{b}{x}" for x in rows)
    return f"={'-' if sign < 0 else ''}(({s})-({t}))"


ZERO = [203, 204, 205, 206, 207, 208, 209, 210, 211, 222, 224, 226, 228, 229, 235, 236, 237, 238, 239, 241,
        247, 248, 249, 250, 251, 253]
DFC_TOT = [230, 242, 254, 255]
for c in [P] + YRS:
    put(f"{c}198", f"={c}107")
    put(f"{c}199", f"={c}108")
    put(f"{c}200", f"=-{c}49")
    put(f"{c}201", f"=-{c}105")
    put(f"{c}202", f"=-{c}74")
    for rr in ZERO:
        put(f"{c}{rr}", 0)
    put(f"{c}212", d(c, [121]))
    put(f"{c}213", d(c, [123]))
    put(f"{c}214", d(c, [124, 125, 132, 134, 135]))
    put(f"{c}215", d(c, [126, 137]))
    put(f"{c}216", d(c, [136]))
    put(f"{c}217", d(c, [122, 128, 133, 138, 141, 142]))
    put(f"{c}218", d(c, [147, 163], 1))
    put(f"{c}219", d(c, [148, 164], 1))
    put(f"{c}220", d(c, [151], 1))
    put(f"{c}221", d(c, [152, 153, 167, 168], 1))
    put(f"{c}223", d(c, [154, 155, 156, 157, 158, 160, 169, 170, 171, 172, 173], 1))
    put(f"{c}225", f"=-({c}{R['jtot']}+{c}{R['jneg']})")
    put(f"{c}227", f"={c}105")
    put(f"{c}233", d(c, [120, 131]))
    put(f"{c}234", f"=-{c}{R['capex']}")
    put(f"{c}240", d(c, [127]))
    put(f"{c}245", f"={c}{R['captot']}")
    put(f"{c}246", f"={c}{R['amtot']}")
    put(f"{c}252", d(c, [159], 1))
for rr in list(range(198, 230)) + list(range(233, 242)) + list(range(245, 254)):
    put(f"Q{rr}", f"=SUM(M{rr}:P{rr})")
for c in PROJ:
    for rr in DFC_TOT:
        f = ws[f"O{rr}"].value
        put(f"{c}{rr}", Translator(f, origin=f"O{rr}").translate_formula(f"{c}{rr}"), bold=ws[f"O{rr}"].font.b)
ws["B196"].value = ("3. Demonstração dos fluxos de caixa (consolidado; 2026 trimestral; projeção gerencial "
                    "pré-IFRS 16)")
# patrimônio líquido e capital de giro: tributos/depósitos com mesmo estilo; ajusta o ativo de direito de uso
ws["B141"].value = "Ativo de direito de uso (constante na projeção)"
ws["B156"].value = "Passivo de arrendamento (constante na projeção)"
ws["B170"].value = "Passivo de arrendamento (constante na projeção)"

# faixa de título da nova seção e linhas 3/5 até Y já copiadas; print area
ws.print_area = f"A1:{LASTC}{LAST_ROW}"
wb.save(OUT)
print("salvo", OUT, "linhas", r0, "-", LAST_ROW, R)
