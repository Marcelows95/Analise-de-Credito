"""Abas de valuation (estrutura das abas WACC, Comps e Controle-Output do modelo Rumo): Valuation, WACC, Comps e Suporte WACC.

Valuation por FCFF desalavancado de cada SPE até o fim da concessão (2056), sem perpetuidade, data-base 31/12/2026.
Sensibilidades com fórmulas diretas (SUMPRODUCT), sem tabelas de dados do Excel.
"""
import datetime as dt

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL

from valuation_dados import DADOS

RF = "Calibri"
BLUE, GREEN, NAVY, GRAY1, INFILL = "FF0066FF", "FF00B050", "FF0F243E", "FFD9D9D9", "FFFFFFCC"
NUM = '#,##0;\\(#,##0\\);\\-'
NUM1 = '#,##0.0;\\(#,##0.0\\);\\-'
NUM2 = '#,##0.00;\\(#,##0.00\\);\\-'
NUM3 = '0.000'
PCT = '0.0%;\\(0.0%\\);\\-'
PCT2 = '0.00%;\\(0.00%\\);\\-'
MULT = '0.0"x";\\(0.0"x"\\);\\-'
DATE = "dd/mm/yyyy"
thin = Side(style="thin", color="FF000000")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
TOPB = Border(top=thin)
BOTB = Border(bottom=thin)


def ft(kind="calc", bold=False, italic=False, size=11):
    color = {"calc": "FF000000", "input": BLUE, "data": BLUE, "link": GREEN, "note": "FF404040"}[kind]
    if kind == "input":
        italic = True
    if kind == "note":
        italic, size = True, 10
    return Font(name=RF, size=size, bold=bold, italic=italic, color=color)


def put(ws, ref, value, kind="calc", fmt=None, bold=False, italic=False, box=None, align=None):
    c = ws[ref]
    c.value = value
    c.font = ft(kind, bold, italic)
    if fmt:
        c.number_format = fmt
    if kind == "input":
        c.fill = PatternFill("solid", fgColor=INFILL)
        if box is not False:
            c.border = BOX
    if align:
        c.alignment = Alignment(horizontal=align, wrap_text=False)
    return c


def band(ws, r, text, last_col, fill=GRAY1, size=12, color="FF000000"):
    for col in range(2, last_col + 1):
        ws.cell(r, col).fill = PatternFill("solid", fgColor=fill)
    c = ws.cell(r, 2, text)
    c.font = Font(name=RF, size=size, bold=True, color=color)


def sec(ws, r, text, last_col):
    band(ws, r, text, last_col, NAVY, 14, "FFFFFFFF")
    ws.row_dimensions[r].height = 18


def hdr(ws, r, cols_vals, wrap=True):
    for col, v in cols_vals.items():
        c = ws[f"{col}{r}"]
        c.value = v
        c.font = Font(name=RF, size=11, bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=wrap)
        c.border = BOTB


def note(ws, ref, text):
    c = ws[ref]
    c.value = text
    c.font = ft("note")


# ============================================================================================ Suporte WACC
def build_suporte(wb):
    """Séries de mercado: preços semanais (B3), Treasury 20 anos (nominal e real), debêntures das SPEs e NTN-B (ANBIMA)."""
    ws = wb.create_sheet("Suporte WACC")
    T = DADOS["tickers"]
    pos = {}
    sec(ws, 5, "Preços semanais (fechamento do último pregão da semana) e retornos", 11)
    note(ws, "B6", "Fonte: B3, séries históricas COTAHIST (lote padrão). SBSP3 ajustada pelo desdobramento 1:5 de 29/04/2026 "
                   "(preços anteriores ÷ 5). BOVA11 como proxy do Ibovespa. Último ponto: pregão de 14/12/2026.")
    hdr(ws, 7, {"B": "Data", **{CL(3 + i): t for i, t in enumerate(T)}, **{CL(8 + i): f"Retorno {t}" for i, t in enumerate(T)}})
    r0 = 8
    for k, (d, ps) in enumerate(DADOS["semanal"]):
        r = r0 + k
        put(ws, f"B{r}", dt.date(int(d[:4]), int(d[4:6]), int(d[6:])), "data", DATE)
        for i, p in enumerate(ps):
            put(ws, f"{CL(3 + i)}{r}", p, "data", NUM2)
            if k:
                put(ws, f"{CL(8 + i)}{r}", f"={CL(3 + i)}{r}/{CL(3 + i)}{r - 1}-1", "calc", PCT2)
    r1 = r0 + len(DADOS["semanal"]) - 1
    pos["ret"] = {t: f"'Suporte WACC'!${CL(8 + i)}${r0 + 1}:${CL(8 + i)}${r1}" for i, t in enumerate(T)}
    pos["preco"] = {t: f"'Suporte WACC'!${CL(3 + i)}${r1}" for i, t in enumerate(T)}

    # Treasury
    for col in range(13, 17):
        ws.cell(5, col).fill = PatternFill("solid", fgColor=NAVY)
        ws.cell(5, col).font = Font(name=RF, size=14, bold=True, color="FFFFFFFF")
    ws["M5"] = "US Treasury 20 anos (últimos 90 dias)"
    note(ws, "M6", "Fonte: U.S. Department of the Treasury, Daily Treasury Par Yield e Real Yield Curve Rates (% a.a.).")
    hdr(ws, 7, {"M": "Data", "N": "Nominal 20a", "O": "Real 20a (TIPS)", "P": "Inflação implícita"})
    for k, (d, n, rr) in enumerate(DADOS["ust"]):
        r = r0 + k
        put(ws, f"M{r}", dt.date.fromisoformat(d), "data", DATE)
        put(ws, f"N{r}", n, "data", NUM2)
        put(ws, f"O{r}", rr, "data", NUM2)
        put(ws, f"P{r}", f"=(1+N{r}/100)/(1+O{r}/100)*100-100", "calc", NUM2)
    u1 = r0 + len(DADOS["ust"]) - 1
    pos["ust_n"] = f"'Suporte WACC'!$N${r0}:$N${u1}"
    pos["ust_be"] = f"'Suporte WACC'!$P${r0}:$P${u1}"

    # ANBIMA
    for col in range(19, 28):
        ws.cell(5, col).fill = PatternFill("solid", fgColor=NAVY)
    c = ws["S5"]
    c.value, c.font = "Debêntures das SPEs e NTN-B (ANBIMA, 14/12/2026)", Font(name=RF, size=14, bold=True, color="FFFFFFFF")
    note(ws, "S6", "Fonte: ANBIMA, mercado secundário de debêntures (db261214) e de títulos públicos (ms261214). Taxa indicativa, % a.a. sobre o IPCA.")
    hdr(ws, 7, {"S": "Código", "T": "Emissor", "U": "Vencimento", "V": "Remuneração", "W": "Taxa indicativa", "X": "% PU par",
                "Y": "Duration (du)", "Z": "Spread s/ NTN-B 2035"})
    deb = DADOS["deb"]
    ntnb_r = r0 + len(deb) + 3
    n35 = next(k for k, (v, _) in enumerate(DADOS["ntnb"]) if v.startswith("2035"))
    for k, d in enumerate(deb):
        r = r0 + k
        put(ws, f"S{r}", d["cod"], "data")
        put(ws, f"T{r}", d["emissor"], "data")
        put(ws, f"U{r}", d["venc"], "data", align="center")
        put(ws, f"V{r}", d["idx"], "data")
        put(ws, f"W{r}", d["taxa"] / 100 if d["taxa"] else "n.d.", "data", PCT2, align="right")
        put(ws, f"X{r}", d["pupar"] / 100 if d["pupar"] else "n.d.", "data", PCT, align="right")
        put(ws, f"Y{r}", d["dur"] if d["dur"] else "n.d.", "data", NUM, align="right")
        put(ws, f"Z{r}", f'=IFERROR(W{r}-$U${ntnb_r + 1 + n35},"n.d.")', "calc", PCT2, align="right")
    d1 = r0 + len(deb) - 1
    put(ws, f"S{d1 + 1}", "Média (séries com taxa)", "calc", bold=True)
    put(ws, f"W{d1 + 1}", f"=AVERAGE(W{r0}:W{d1})", "calc", PCT2, bold=True)
    put(ws, f"X{d1 + 1}", f"=AVERAGE(X{r0}:X{d1})", "calc", PCT, bold=True)
    put(ws, f"Z{d1 + 1}", f"=AVERAGE(Z{r0}:Z{d1})", "calc", PCT2, bold=True)
    for col in "SWXZ":
        ws[f"{col}{d1 + 1}"].border = TOPB
    pos["deb_media"] = f"'Suporte WACC'!$W${d1 + 1}"
    pos["deb_pu"] = f"'Suporte WACC'!$X${d1 + 1}"
    pos["deb_spread"] = f"'Suporte WACC'!$Z${d1 + 1}"
    hdr(ws, ntnb_r, {"S": "NTN-B", "T": "", "U": "Taxa indicativa"})
    for k, (v, tx) in enumerate(DADOS["ntnb"]):
        r = ntnb_r + 1 + k
        put(ws, f"S{r}", dt.date(int(v[:4]), int(v[4:6]), int(v[6:])), "data", DATE, align="left")
        put(ws, f"U{r}", tx / 100, "data", PCT2)
    pos["ntnb35"] = f"'Suporte WACC'!$U${ntnb_r + 1 + n35}"
    n45 = next(k for k, (v, _) in enumerate(DADOS["ntnb"]) if v.startswith("2045"))
    pos["ntnb45"] = f"'Suporte WACC'!$U${ntnb_r + 1 + n45}"
    pos["deb_rng"] = (f"'Suporte WACC'!$T${r0}:$T${d1}", f"'Suporte WACC'!$X${r0}:$X${d1}")
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 12
    for col in "CDEFHIJK":
        ws.column_dimensions[col].width = 11
    ws.column_dimensions["G"].width = 3
    ws.column_dimensions["L"].width = 3
    ws.column_dimensions["M"].width = 12
    for col in "NOP":
        ws.column_dimensions[col].width = 12
    ws.column_dimensions["Q"].width = 3
    ws.column_dimensions["R"].width = 3
    ws.column_dimensions["S"].width = 12
    ws.column_dimensions["T"].width = 9
    ws.column_dimensions["U"].width = 13
    ws.column_dimensions["V"].width = 16
    for col in "WXYZ":
        ws.column_dimensions[col].width = 13
    for r in (7, ntnb_r):
        ws.row_dimensions[r].height = 30
    ws.freeze_panes = "A8"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    return pos


# ============================================================================================ Comps
def build_comps(wb, R1, R4):
    ws = wb.create_sheet("Comps")
    pos = {}
    sec(ws, 5, "Informações financeiras das comps (R$ milhões, exceto quando indicado)", 16)
    note(ws, "B6", "Fonte: CVM, dados abertos (DFP 2025 e ITR 3T26; consolidado para Sabesp e Copasa, individual para a Sanepar, que não "
                   "consolida). Cotações: B3, fechamento de 14/12/2026. LTM = 2025 + 9M26 − 9M25.")
    for col, t in (("D", ""), ("H", 'DRE LTM ("Last Twelve Months") até set/26'), ("L", "Rentabilidade"), ("N", "Mercado")):
        if t:
            c = ws[f"{col}7"]
            c.value, c.font = t, Font(name=RF, size=11, bold=True, italic=True)
    hdr(ws, 8, {"B": "Empresas comparáveis", "C": "Ticker", "D": "Enterprise value", "E": "Valor de mercado", "F": "Dívida bruta",
                "G": "Caixa e aplicações", "H": "Receita líquida", "I": "EBITDA", "J": "EBIT", "K": "Lucro líquido",
                "L": "Margem EBITDA %", "M": "Margem líquida %", "N": "Preço (R$)", "O": "Ações (mm)", "P": "PL contábil"})
    ws.row_dimensions[8].height = 32
    rows = []
    for k, c in enumerate(DADOS["comps"]):
        r = 9 + k
        rows.append(r)

        def ltm(t):
            a, b, cc = t
            return f"={a}+{b}-{cc}"
        put(ws, f"B{r}", c["nome"])
        put(ws, f"C{r}", c["ticker"], align="center")
        put(ws, f"D{r}", f"=E{r}+F{r}-G{r}", fmt=NUM)
        put(ws, f"E{r}", f"=N{r}*O{r}", fmt=NUM)
        put(ws, f"F{r}", f"={c['dcp']}+{c['dlp']}", "data", NUM)
        put(ws, f"G{r}", f"={c['cx']}+{c['apl']}", "data", NUM)
        put(ws, f"H{r}", ltm(c["rev"]), "data", NUM)
        a, b, cc = c["ebit"]
        da, db, dc = c["da"]
        put(ws, f"I{r}", f"=({a}+{b}-{cc})+({da}+{db}-{dc})", "data", NUM)
        put(ws, f"J{r}", ltm(c["ebit"]), "data", NUM)
        put(ws, f"K{r}", ltm(c["ni"]), "data", NUM)
        put(ws, f"L{r}", f"=I{r}/H{r}", fmt=PCT, italic=True)
        put(ws, f"M{r}", f"=K{r}/H{r}", fmt=PCT, italic=True)
        put(ws, f"N{r}", c["preco"], "data", NUM2)
        put(ws, f"O{r}", round(c["acoes"] / 1e6, 2), "data", NUM1)
        put(ws, f"P{r}", c["pl"], "data", NUM)
    a, b = rows[0], rows[-1]
    for lab, fn, r in (("Média", "AVERAGE", b + 2), ("Mediana", "MEDIAN", b + 3)):
        put(ws, f"B{r}", lab, bold=True)
        for col in "DEFGHIJKLM":
            put(ws, f"{col}{r}", f"={fn}({col}{a}:{col}{b})", fmt=PCT if col in "LM" else NUM, bold=True, italic=col in "LM")
        if lab == "Média":
            for col in "BCDEFGHIJKLM":
                ws[f"{col}{r}"].border = TOPB
    pos["rows"] = rows
    note(ws, f"B{b + 5}", "EBITDA = EBIT (resultado antes do financeiro) + depreciação e amortização da DFC. Dívida bruta = empréstimos, "
                          "financiamentos e debêntures (CP + LP). Sanepar: unit SAPR11 = 1 ON + 4 PN (ações ÷ 5). "
                          "Sanepar 9M26 com lucro deprimido (provisões), o P/L fica distorcido.")

    m0 = b + 7
    sec(ws, m0, "Múltiplos de mercado (LTM)", 16)
    hdr(ws, m0 + 2, {"B": "Empresas comparáveis", "C": "Ticker", "D": "EV/Receita", "E": "EV/EBITDA", "F": "EV/EBIT", "G": "Preço/Lucro",
                     "H": "Preço/VPA", "I": "Dívida/EBITDA"})
    mrows = []
    for k, r in enumerate(rows):
        rr = m0 + 3 + k
        mrows.append(rr)
        put(ws, f"B{rr}", f"=B{r}")
        put(ws, f"C{rr}", f"=C{r}", align="center")
        for col, f in (("D", f"=D{r}/H{r}"), ("E", f"=D{r}/I{r}"), ("F", f"=D{r}/J{r}"), ("G", f'=IF(K{r}>0,E{r}/K{r},"n.m.")'),
                       ("H", f"=E{r}/P{r}"), ("I", f"=(F{r}-G{r})/I{r}")):
            put(ws, f"{col}{rr}", f, fmt=MULT, align="right")
    a2, b2 = mrows[0], mrows[-1]
    for lab, fn, rr in (("Média", "AVERAGE", b2 + 2), ("Mediana", "MEDIAN", b2 + 3)):
        put(ws, f"B{rr}", lab, bold=True)
        for col in "DEFGHI":
            put(ws, f"{col}{rr}", f"={fn}({col}{a2}:{col}{b2})", fmt=MULT, bold=True, align="right")
        if lab == "Média":
            for col in "BCDEFGHI":
                ws[f"{col}{rr}"].border = TOPB
    pos["mult_med"] = b2 + 3
    pos["mult_avg"] = b2 + 2

    # Águas do Rio: dados LTM (R$ milhões) e múltiplos implícitos do DCF
    s0 = b2 + 6
    sec(ws, s0, "Águas do Rio: múltiplos implícitos do DCF e valor pelos múltiplos das comps", 16)
    note(ws, f"B{s0 + 1}", "LTM set/26 = 2025 + 9M26 − 9M25 (abas Rio 1 e Rio 4). Receita e EBITDA ex-margem de construção. "
                           "EV do DCF na aba Valuation (data-base 31/12/2026); dívida líquida de dez/26E (modelo).")
    hdr(ws, s0 + 2, {"B": "SPE", "D": "EV (DCF)", "E": "Dívida líquida dez/26E", "F": "Equity (DCF)", "H": "Receita LTM",
                     "I": "EBITDA LTM", "J": "EBITDA 2027E", "K": "EV/Receita LTM", "L": "EV/EBITDA LTM", "M": "EV/EBITDA 2027E"})
    ws.row_dimensions[s0 + 2].height = 32
    spe = (("Águas do Rio 1", "'Rio 1'!", R1, "E"), ("Águas do Rio 4", "'Rio 4'!", R4, "F"))
    srows = []
    for k, (nm, sh, R, vcol) in enumerate(spe):
        r = s0 + 3 + k
        srows.append(r)
        put(ws, f"B{r}", nm)
        put(ws, f"D{r}", f"=Valuation!{vcol}$7/1000", "link", NUM)
        put(ws, f"E{r}", f"=Valuation!{vcol}$10/1000", "link", NUM)
        put(ws, f"F{r}", f"=D{r}-E{r}", fmt=NUM)
        for col, key in (("H", "rol_x"), ("I", "ebitda_x")):
            put(ws, f"{col}{r}", f"=({sh}I{R[key]}+{sh}K{R[key]}-{sh}J{R[key]})/1000", "link", NUM)
        put(ws, f"J{r}", f"={sh}N{R['ebitda_x']}/1000", "link", NUM)
        put(ws, f"K{r}", f"=D{r}/H{r}", fmt=MULT, align="right")
        put(ws, f"L{r}", f"=D{r}/I{r}", fmt=MULT, align="right")
        put(ws, f"M{r}", f"=D{r}/J{r}", fmt=MULT, align="right")
    r = s0 + 5
    put(ws, f"B{r}", "Águas do Rio 1 + 4", bold=True)
    for col in "DEFHIJ":
        put(ws, f"{col}{r}", f"={col}{srows[0]}+{col}{srows[1]}", fmt=NUM, bold=True)
    for col, num, den in (("K", "D", "H"), ("L", "D", "I"), ("M", "D", "J")):
        put(ws, f"{col}{r}", f"={num}{r}/{den}{r}", fmt=MULT, bold=True, align="right")
    for col in "BCDEFGHIJKLM":
        ws[f"{col}{r}"].border = TOPB
    srows.append(r)
    pos["spe_rows"] = srows

    v0 = r + 3
    band(ws, v0, "Valor implícito pelos múltiplos das comps (mediana EV/EBITDA)", 16)
    hdr(ws, v0 + 1, {"B": "SPE", "D": "EV/EBITDA (mediana)", "E": "EV sobre EBITDA LTM", "F": "Equity sobre EBITDA LTM",
                     "G": "EV sobre EBITDA 2027E", "H": "Equity sobre EBITDA 2027E", "I": "EV (DCF)", "J": "DCF ÷ múltiplo (LTM)"})
    ws.row_dimensions[v0 + 1].height = 32
    for k, r in enumerate(srows):
        rr = v0 + 2 + k
        put(ws, f"B{rr}", f"=B{r}", bold=k == 2)
        put(ws, f"D{rr}", f"=$E${pos['mult_med']}", fmt=MULT, align="right")
        put(ws, f"E{rr}", f"=D{rr}*I{r}", fmt=NUM, bold=k == 2)
        put(ws, f"F{rr}", f"=E{rr}-E{r}", fmt=NUM, bold=k == 2)
        put(ws, f"G{rr}", f"=D{rr}*J{r}", fmt=NUM, bold=k == 2)
        put(ws, f"H{rr}", f"=G{rr}-E{r}", fmt=NUM, bold=k == 2)
        put(ws, f"I{rr}", f"=D{r}", fmt=NUM, bold=k == 2)
        put(ws, f"J{rr}", f"=I{rr}/E{rr}", fmt=MULT, align="right", bold=k == 2)
    note(ws, f"B{v0 + 6}", "Os múltiplos das comps refletem empresas maduras (margem EBITDA de 35-40%, perdas baixas e base de ativos regulatória). "
                           "Aplicados ao EBITDA atual das SPEs, ainda em ramp-up, subestimam o potencial; aplicados ao 2027E, ainda não capturam "
                           "a convergência de perdas e PECLD até 2032. Referência, não premissa.")
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 9
    for col in "DEFGHIJKLMNOP":
        ws.column_dimensions[col].width = 13
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    return pos


# ============================================================================================ WACC
def build_wacc(wb, sup, comps, macro):
    ws = wb.create_sheet("WACC")
    sec(ws, 5, "Custo de capital médio ponderado (WACC)", 12)
    put(ws, "B7", "Custo de capital próprio Ke (R$, nominal)")
    put(ws, "B8", "Custo da dívida pós impostos Kd (R$, nominal)")
    put(ws, "B9", "Dívida / capital total")
    put(ws, "B10", "WACC (R$, nominal)", bold=True)
    put(ws, "B11", "WACC real (deflacionado pela inflação brasileira de longo prazo)")
    sec(ws, 13, "Custo de capital próprio (Ke)", 12)
    band(ws, 15, "Beta", 12)
    note(ws, "B16", "Betas: regressão de 2 anos de retornos semanais contra o BOVA11 (proxy do Ibovespa), dez/24-dez/26, aba Suporte WACC. "
                    "Valor de mercado e dívida bruta: aba Comps (R$ milhões). Taxa de imposto: 34% (IR + CS).")
    hdr(ws, 17, {"B": "Empresas comparáveis", "C": "Ticker", "D": "Beta", "E": "Valor de mercado", "F": "Dívida bruta", "G": "Capital total",
                 "H": "Dívida/Equity", "I": "Dívida/Capital total", "J": "Taxa de imposto efetiva", "K": "Beta desalavancado", "L": "R² da regressão"})
    ws.row_dimensions[17].height = 32
    rows = []
    for k, c in enumerate(DADOS["comps"]):
        r = 18 + k
        rows.append(r)
        cr = comps["rows"][k]
        put(ws, f"B{r}", f"=Comps!B{cr}", "link")
        put(ws, f"C{r}", f"=Comps!C{cr}", "link", align="center")
        put(ws, f"D{r}", f"=SLOPE({sup['ret'][c['ticker']]},{sup['ret']['BOVA11']})", fmt=NUM2)
        put(ws, f"E{r}", f"=Comps!E{cr}", "link", NUM)
        put(ws, f"F{r}", f"=Comps!F{cr}", "link", NUM)
        put(ws, f"G{r}", f"=SUM(E{r}:F{r})", fmt=NUM)
        put(ws, f"H{r}", f"=F{r}/E{r}", fmt=PCT, italic=True)
        put(ws, f"I{r}", f"=F{r}/G{r}", fmt=PCT, italic=True)
        put(ws, f"J{r}", 0.34, "data", PCT)
        put(ws, f"K{r}", f"=D{r}/(1+H{r}*(1-J{r}))", fmt=NUM2)
        put(ws, f"L{r}", f"=RSQ({sup['ret'][c['ticker']]},{sup['ret']['BOVA11']})", fmt=NUM2)
    a, b = rows[0], rows[-1]
    for lab, fn, r in (("Média", "AVERAGE", b + 2), ("Mediana", "MEDIAN", b + 3)):
        put(ws, f"B{r}", lab, bold=True)
        for col in "DEFGHIJKL":
            put(ws, f"{col}{r}", f"={fn}({col}{a}:{col}{b})", fmt=PCT if col in "HIJ" else (NUM if col in "EFG" else NUM2), bold=True,
                italic=col in "HIJ")
        if lab == "Média":
            for col in "BCDEFGHIJKL":
                ws[f"{col}{r}"].border = TOPB
    avg = b + 2
    r = b + 4
    put(ws, f"B{r}", "Referência: Damodaran, Utility (Water), EUA, jan/26 (14 empresas)", italic=True)
    put(ws, f"D{r}", 0.41, "data", NUM2)
    put(ws, f"H{r}", 0.6236, "data", PCT)
    put(ws, f"J{r}", 0.1119, "data", PCT)
    put(ws, f"K{r}", 0.28, "data", NUM2)
    note(ws, f"B{r + 1}", "Os betas locais (1,1-1,3x) refletem a correlação das três empresas com o mercado brasileiro em 2025-26 (privatizações da "
                          "Sabesp e da Copasa e a queda de out/26). O beta desalavancado das utilities de água nos EUA (0,28) fica como referência.")

    s = r + 3
    band(ws, s, "Beta alavancado", 12)
    put(ws, f"B{s + 2}", "Beta desalavancado")
    put(ws, f"C{s + 2}", f"=K{avg}", fmt=NUM2)
    note(ws, f"D{s + 2}", "Média das empresas comparáveis")
    put(ws, f"B{s + 3}", "Alavancagem alvo (D/E)")
    put(ws, f"C{s + 3}", f"=H{avg}", fmt=PCT)
    note(ws, f"D{s + 3}", "Média das empresas comparáveis")
    put(ws, f"B{s + 4}", "Taxa de imposto efetiva")
    put(ws, f"C{s + 4}", 0.34, "input", PCT)
    put(ws, f"B{s + 6}", "Beta alavancado", bold=True)
    put(ws, f"C{s + 6}", f"=C{s + 2}*(1+C{s + 3}*(1-C{s + 4}))", fmt=NUM2, bold=True)
    beta, de, tax = f"C{s + 6}", f"C{s + 3}", f"C{s + 4}"

    p = s + 8
    band(ws, p, "Taxa livre de risco, prêmio de risco e outras premissas", 12)
    lines = [
        ("rf", "Taxa livre de risco", f"=AVERAGE({sup['ust_n']})/100", "calc",
         "Média de 90 dias do Treasury de 20 anos (até 14/12/2026). Fonte: U.S. Department of the Treasury."),
        ("erp", "Prêmio de risco de mercado", 0.0423, "input",
         "Damodaran, prêmio de mercado maduro (jan/26): ERP total do Brasil 7,47% − prêmio país 3,24%. Fonte: pages.stern.nyu.edu/~adamodar."),
        ("crp", "Risco país (Brasil)", 0.0213, "input",
         "Spread de default soberano do Brasil (rating Ba1), Damodaran jan/26; equivalente ao EMBI usado no modelo Rumo. "
         "Alternativa: prêmio país ajustado pela volatilidade (3,24%)."),
        ("pius", "Inflação americana (US$)", f"=AVERAGE({sup['ust_be']})/100", "calc",
         "Inflação implícita de 20 anos (Treasury nominal ÷ TIPS), média de 90 dias."),
        ("pibr", "Inflação brasileira (R$)", f"=(Macro!AQ{macro['ias']}/Macro!M{macro['ias']})^(1/30)-1", "link",
         "Média geométrica 2027-56 da curva de IPCA implícita da B3 (aba Macro), a mesma inflação dos fluxos de caixa."),
    ]
    P = {}
    for k, (key, lab, v, kind, src) in enumerate(lines):
        r = p + 2 + k
        put(ws, f"B{r}", lab)
        put(ws, f"C{r}", v, kind, PCT2)
        note(ws, f"D{r}", src)
        P[key] = f"C{r}"
    r = p + 2 + len(lines) + 1
    put(ws, f"B{r}", "Custo de capital próprio Ke (US$)", bold=True)
    put(ws, f"C{r}", f"={P['rf']}+{P['erp']}*{beta}+{P['crp']}", fmt=PCT2, bold=True)
    P["ke_usd"] = f"C{r}"
    put(ws, f"B{r + 1}", "Custo de capital próprio Ke (R$): CAPM em US$ convertido pela inflação")
    put(ws, f"C{r + 1}", f"=(1+{P['ke_usd']})*((1+{P['pibr']})/(1+{P['pius']}))-1", fmt=PCT2)
    note(ws, f"D{r + 1}", "Abordagem do modelo Rumo. Captura o risco Brasil só pelo spread soberano (2,13%): juro real implícito em R$ bem abaixo da NTN-B.")
    P["ke_us"] = f"C{r + 1}"
    put(ws, f"B{r + 3}", "Juro real local (NTN-B 2045, ANBIMA 14/12/2026)")
    put(ws, f"C{r + 3}", f"={sup['ntnb45']}", "link", PCT2)
    note(ws, f"D{r + 3}", "Vértice próximo da duration dos fluxos (82% do EV após 2036). Já embute o risco país: sem prêmio adicional.")
    put(ws, f"B{r + 4}", "Custo de capital próprio Ke (R$): curva local")
    put(ws, f"C{r + 4}", f"=(1+C{r + 3}+{beta}*{P['erp']})*(1+{P['pibr']})-1", fmt=PCT2)
    note(ws, f"D{r + 4}", "(1 + NTN-B 2045 + beta × prêmio de mercado) × (1 + inflação brasileira) − 1.")
    P["ke_loc"] = f"C{r + 4}"
    put(ws, f"B{r + 5}", "Base do Ke (1 = curva local; 2 = CAPM em US$)")
    put(ws, f"C{r + 5}", 1, "input", "0")
    note(ws, f"D{r + 5}", "Caso base: curva local.")
    P["ke_sel"] = f"C{r + 5}"
    put(ws, f"B{r + 6}", "Custo de capital próprio Ke (R$, nominal)", bold=True)
    put(ws, f"C{r + 6}", f"=IF({P['ke_sel']}=2,{P['ke_us']},{P['ke_loc']})", fmt=PCT2, bold=True)
    P["ke"] = f"C{r + 6}"
    ws[f"C{r + 6}"].border = TOPB

    k0 = r + 8
    sec(ws, k0, "Custo da dívida (Kd)", 12)
    note(ws, f"B{k0 + 1}", "As debêntures das SPEs (2ª e 4ª emissões, IPCA + 6,90% a 7,69%) são a maior parte da dívida. A taxa de mercado (ANBIMA) "
                           "reflete o estresse de crédito atual (PU de 56-74% do par) e não o custo de longo prazo de uma estrutura de capital alvo.")
    kl = [
        ("kd_emis", "Juro real da dívida: taxa de emissão", 0.072, "input",
         "Média das debêntures (2ª emissão IPCA + 6,90%/7,20%; 4ª emissão IPCA + 7,36%/7,69%) e BNDES (IPCA + 5,23% + 2,6-3,6%). FRE 2026 da Rio 1."),
        ("kd_mkt", "Juro real da dívida: taxa de mercado (ANBIMA)", f"={sup['deb_media']}", "link",
         "Média das taxas indicativas das debêntures da Rio 1 e da Rio 4 em 14/12/2026 (aba Suporte WACC)."),
        ("kd_sel", "Base do Kd (1 = taxa de emissão; 2 = taxa de mercado)", 1, "input", "Premissa do caso base: taxa de emissão (como no modelo Rumo)."),
    ]
    for k, (key, lab, v, kind, src) in enumerate(kl):
        rr = k0 + 3 + k
        put(ws, f"B{rr}", lab)
        put(ws, f"C{rr}", v, kind, "0" if key == "kd_sel" else PCT2)
        note(ws, f"D{rr}", src)
        P[key] = f"C{rr}"
    rr = k0 + 3 + len(kl)
    put(ws, f"B{rr}", "Juro real da dívida (base)")
    put(ws, f"C{rr}", f"=IF({P['kd_sel']}=2,{P['kd_mkt']},{P['kd_emis']})", fmt=PCT2)
    P["kd_real"] = f"C{rr}"
    put(ws, f"B{rr + 1}", "Custo da dívida antes de impostos Kd (R$, nominal)")
    put(ws, f"C{rr + 1}", f"=(1+{P['kd_real']})*(1+{P['pibr']})-1", fmt=PCT2)
    note(ws, f"D{rr + 1}", "Juro real × inflação brasileira de longo prazo.")
    put(ws, f"B{rr + 2}", "Taxa de imposto efetiva")
    put(ws, f"C{rr + 2}", f"={tax}", fmt=PCT)
    put(ws, f"B{rr + 3}", "Custo da dívida pós impostos Kd (R$, nominal)", bold=True)
    put(ws, f"C{rr + 3}", f"=C{rr + 1}*(1-C{rr + 2})", fmt=PCT2, bold=True)
    P["kd"] = f"C{rr + 3}"
    put(ws, f"B{rr + 5}", "Memo: NTN-B 2035 (juro real, ANBIMA 14/12/2026)", italic=True)
    put(ws, f"C{rr + 5}", f"={sup['ntnb35']}", "link", PCT2)
    put(ws, f"B{rr + 6}", "Memo: spread médio das debêntures das SPEs sobre a NTN-B 2035", italic=True)
    put(ws, f"C{rr + 6}", f"={sup['deb_spread']}", "link", PCT2)
    put(ws, f"B{rr + 7}", "Memo: preço médio das debêntures das SPEs (% do PU par)", italic=True)
    put(ws, f"C{rr + 7}", f"={sup['deb_pu']}", "link", PCT)

    put(ws, "C7", f"={P['ke']}", fmt=PCT2)
    put(ws, "C8", f"={P['kd']}", fmt=PCT2)
    put(ws, "C9", f"={de}/(1+{de})", fmt=PCT2)
    put(ws, "C10", "=C9*C8+C7*(1-C9)", fmt=PCT2, bold=True)
    put(ws, "C11", f"=(1+C10)/(1+{P['pibr']})-1", fmt=PCT2)
    ws["C10"].border = BOX
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 58
    ws.column_dimensions["C"].width = 12
    for col in "DEFGHIJKL":
        ws.column_dimensions[col].width = 13
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    return {"wacc": "WACC!$C$10", "ke": "WACC!$C$7", "kd": "WACC!$C$8", "tax": f"WACC!${tax[0]}${tax[1:]}", "pibr": f"WACC!${P['pibr'][0]}${P['pibr'][1:]}",
            "kd_sel": f"WACC!${P['kd_sel'][0]}${P['kd_sel'][1:]}"}


# ============================================================================================ Valuation
def build_valuation(wb, R1, R4, wacc, sup, PC, PY, last_idx):
    ws = wb.create_sheet("Valuation")
    cols = [PC[y] for y in PY]
    first, last = cols[0], cols[-1]
    yr0 = PY[0]  # 2026: data-base 31/12/2026, fluxos de 2027 em diante
    spe = {"Rio 1": ("'Rio 1'!", R1), "Rio 4": ("'Rio 4'!", R4)}

    # ---------------------------------------------------------------- premissas e resumo (topo)
    sec(ws, 5, "Valuation por fluxo de caixa descontado (R$ mil, exceto quando indicado)", last_idx)
    hdr(ws, 6, {"E": "Águas do Rio 1", "F": "Águas do Rio 4", "G": "Rio 1 + 4"})
    ws.row_dimensions[6].height = 30
    # linhas do resumo são preenchidas depois que os blocos do DCF têm linha definida
    put(ws, "I6", "Premissas", bold=True)
    ws["I6"].border = BOTB
    prem = [("Data-base", dt.date(yr0, 12, 31), "data", DATE),
            ("WACC (R$, nominal)", f"={wacc['wacc']}", "link", PCT2),
            ("Convenção de meio de ano (0 = fim do ano; 1 = meio do ano)", 0, "input", "0"),
            ("Alíquota de IR/CS sobre o EBIT", f"={wacc['tax']}", "link", PCT),
            ("Inflação brasileira de longo prazo", f"={wacc['pibr']}", "link", PCT2)]
    PR = {}
    for k, (lab, v, kind, fmt) in enumerate(prem):
        r = 7 + k
        put(ws, f"I{r}", lab)
        put(ws, f"N{r}", v, kind, fmt)
        PR[k] = f"$N${r}"
    w, mid, tax = PR[1], PR[2], PR[3]
    note(ws, "I12", "Horizonte: fluxos de 2027 a 2056 (fim da concessão), sem perpetuidade. Indenização de ativos não amortizados (cl. 40.3) "
                    "não considerada: o modelo amortiza tudo no prazo. IR/CS sobre o EBIT sem o benefício do prejuízo fiscal acumulado (conservador).")

    # ---------------------------------------------------------------- DCF por SPE
    r = 22
    rows = {}
    sec(ws, r, "Fluxo de caixa livre desalavancado (FCFF) por SPE", last_idx)
    years = {c: y for c, y in zip(cols, PY)}
    r += 1
    put(ws, f"B{r}", "Fim do período", italic=True)
    for c, y in years.items():
        put(ws, f"{c}{r}", dt.date(y, 12, 31), fmt="[$-416]mmm-yy;@", italic=True, align="center")
    r += 1
    put(ws, f"B{r}", "Período de desconto (anos)", italic=True)
    for c, y in years.items():
        put(ws, f"{c}{r}", f"=IF({y}>{yr0},{y}-{yr0}-0.5*{mid},0)", fmt=NUM2, align="center")
    per = r
    r += 1
    put(ws, f"B{r}", "Incluído no valuation (1 = sim)", italic=True)
    for c, y in years.items():
        put(ws, f"{c}{r}", f"=IF({y}>{yr0},1,0)", fmt="0", align="center")
    inc = r
    r += 1
    put(ws, f"B{r}", "Fator de desconto", italic=True)
    for c in cols:
        put(ws, f"{c}{r}", f"={c}{inc}/(1+{w})^{c}{per}", fmt="0.0000", align="center")
    dfr = r
    r += 2
    for name, (sh, R) in spe.items():
        band(ws, r, f"Águas do Rio {name[-1]}", last_idx)
        r += 1
        k = {}
        lines = [
            ("rol", "Receita operacional líquida ex-construção", lambda c: f"={sh}{c}{R['rol_x']}", "link", NUM, False),
            ("ebitda", "EBITDA ex-margem de construção", lambda c: f"={sh}{c}{R['ebitda_x']}", "link", NUM, True),
            ("mg", "  Margem EBITDA", lambda c: f"={c}{{ebitda}}/{c}{{rol}}", "calc", PCT, False),
            ("da", "(−) Depreciação e amortização", lambda c: f"={sh}{c}{R['da']}", "link", NUM, False),
            ("ebit", "EBIT ex-margem de construção", lambda c: f"={c}{{ebitda}}+{c}{{da}}", "calc", NUM, True),
            ("tax", "(−) IR/CS sobre o EBIT", lambda c: f"=-{tax}*MAX(0,{c}{{ebit}})", "calc", NUM, False),
            ("nopat", "NOPAT", lambda c: f"={c}{{ebit}}+{c}{{tax}}", "calc", NUM, True),
            ("da_b", "(+) Depreciação e amortização", lambda c: f"=-{c}{{da}}", "calc", NUM, False),
            ("nwc", "(−) Variação do capital de giro", lambda c: f"={sh}{c}{R['f_nwc']}", "link", NUM, False),
            ("capex", "(−) Capex", lambda c: f"={sh}{c}{R['f_capex']}", "link", NUM, False),
            ("arr", "(−) Arrendamentos", lambda c: f"={sh}{c}{R['f_arr']}", "link", NUM, False),
            ("fcff", "FCFF desalavancado", lambda c: f"={c}{{nopat}}+{c}{{da_b}}+{c}{{nwc}}+{c}{{capex}}+{c}{{arr}}", "calc", NUM, True),
            ("pv", "Valor presente do FCFF", lambda c: f"={c}{{fcff}}*{c}${dfr}", "calc", NUM, False),
        ]
        for key, *_ in lines:
            k[key] = r
            r += 1
        for key, lab, fn, kind, fmt, bold in lines:
            rr = k[key]
            put(ws, f"B{rr}", lab, bold=bold, italic=key == "mg")
            for c in cols:
                v = fn(c).replace("{ebitda}", str(k["ebitda"])).replace("{rol}", str(k["rol"])).replace("{da}", str(k["da"])) \
                    .replace("{ebit}", str(k["ebit"])).replace("{tax}", str(k["tax"])).replace("{nopat}", str(k["nopat"])) \
                    .replace("{da_b}", str(k["da_b"])).replace("{nwc}", str(k["nwc"])).replace("{capex}", str(k["capex"])) \
                    .replace("{arr}", str(k["arr"])).replace("{fcff}", str(k["fcff"]))
                put(ws, f"{c}{rr}", v, kind, fmt, bold=bold, italic=key == "mg", align="center")
            if key in ("ebit", "nopat", "fcff"):
                for c in cols:
                    ws[f"{c}{rr}"].border = TOPB
        rows[name] = k
        r += 1
    # consolidado
    band(ws, r, "Águas do Rio 1 + 4", last_idx)
    r += 1
    kc = {}
    for key, lab, bold in (("rol", "Receita operacional líquida ex-construção", False), ("ebitda", "EBITDA ex-margem de construção", True),
                           ("mg", "  Margem EBITDA", False), ("capex", "(−) Capex", False), ("fcff", "FCFF desalavancado", True),
                           ("pv", "Valor presente do FCFF", False)):
        kc[key] = r
        put(ws, f"B{r}", lab, bold=bold, italic=key == "mg")
        for c in cols:
            if key == "mg":
                v, fmt = f"={c}{kc['ebitda']}/{c}{kc['rol']}", PCT
            else:
                v, fmt = f"={c}{rows['Rio 1'][key]}+{c}{rows['Rio 4'][key]}", NUM
            put(ws, f"{c}{r}", v, fmt=fmt, bold=bold, italic=key == "mg", align="center")
        r += 1
    rows["Rio 1+4"] = kc
    r_end = r

    # ---------------------------------------------------------------- resumo
    def rng(row):
        return f"${first}${row}:${last}${row}"
    summ = [
        ("ev", "Enterprise value (VP do FCFF 2027-56)", True),
        ("div", "(−) Dívida bruta dez/26E", False),
        ("cx", "(+) Caixa e aplicações dez/26E", False),
        ("dl", "Dívida líquida dez/26E", False),
        ("eq", "Equity value", True),
        ("pl", "Patrimônio líquido contábil dez/26E", False),
        ("pvpa", "Equity value / PL contábil", False),
        ("ev_e26", "EV / EBITDA 2026E", False),
        ("ev_e27", "EV / EBITDA 2027E", False),
        ("ltv", "Dívida bruta / EV", False),
        ("cob", "EV / dívida bruta", False),
        ("tv", "% do EV gerado após 2036", False),
        ("pu", "Memo: preço de mercado das debêntures (% do par, ANBIMA)", False),
    ]
    S = {}
    for k, (key, lab, bold) in enumerate(summ):
        S[key] = 7 + k
        put(ws, f"B{7 + k}", lab, bold=bold)
    m26 = PC[yr0]
    m27 = PC[yr0 + 1]
    y36 = PC[2036]
    for col, name in (("E", "Rio 1"), ("F", "Rio 4")):
        sh, R = spe[name]
        k = rows[name]
        put(ws, f"{col}{S['ev']}", f"=SUM({rng(k['pv'])})", fmt=NUM, bold=True)
        put(ws, f"{col}{S['div']}", f"=-{sh}{m26}{R['d_fim']}", "link", NUM)
        put(ws, f"{col}{S['cx']}", f"={sh}{m26}{R['cx']}", "link", NUM)
        put(ws, f"{col}{S['pl']}", f"={sh}{m26}{R['b_pl']}", "link", NUM)
        put(ws, f"{col}{S['ev_e26']}", f"={col}{S['ev']}/{m26}{k['ebitda']}", fmt=MULT)
        put(ws, f"{col}{S['ev_e27']}", f"={col}{S['ev']}/{m27}{k['ebitda']}", fmt=MULT)
        put(ws, f"{col}{S['tv']}", f"=SUM({PC[2037]}{k['pv']}:{last}{k['pv']})/{col}{S['ev']}", fmt=PCT)
    for col, name in (("E", "Rio 1"), ("F", "Rio 4")):
        put(ws, f"{col}{S['pu']}", f'=AVERAGEIFS({sup["deb_rng"][1]},{sup["deb_rng"][0]},"{name}")', "link", PCT)
    put(ws, f"G{S['pu']}", f"={sup['deb_pu']}", "link", PCT)
    for key in ("ev", "div", "cx", "pl"):
        put(ws, f"G{S[key]}", f"=E{S[key]}+F{S[key]}", fmt=NUM, bold=key == "ev")
    put(ws, f"G{S['ev_e26']}", f"=G{S['ev']}/{m26}{kc['ebitda']}", fmt=MULT)
    put(ws, f"G{S['ev_e27']}", f"=G{S['ev']}/{m27}{kc['ebitda']}", fmt=MULT)
    put(ws, f"G{S['tv']}", f"=SUM({PC[2037]}{kc['pv']}:{last}{kc['pv']})/G{S['ev']}", fmt=PCT)
    for col in "EFG":
        put(ws, f"{col}{S['dl']}", f"=-({col}{S['div']}+{col}{S['cx']})", fmt=NUM)
        put(ws, f"{col}{S['eq']}", f"={col}{S['ev']}+{col}{S['div']}+{col}{S['cx']}", fmt=NUM, bold=True)
        put(ws, f"{col}{S['pvpa']}", f"={col}{S['eq']}/{col}{S['pl']}", fmt=MULT)
        put(ws, f"{col}{S['ltv']}", f"=-{col}{S['div']}/{col}{S['ev']}", fmt=PCT)
        put(ws, f"{col}{S['cob']}", f"=-{col}{S['ev']}/{col}{S['div']}", fmt=MULT)
        ws[f"{col}{S['eq']}"].border = TOPB
    ws[f"B{S['eq']}"].border = TOPB
    for key in ("pvpa", "ev_e26", "ev_e27", "ltv", "cob", "tv", "pu"):
        ws[f"B{S[key]}"].font = ft(italic=True)
        for col in "EFG":
            ws[f"{col}{S[key]}"].font = ft("link" if key == "pu" else "calc", italic=True)

    # ---------------------------------------------------------------- sensibilidades (fórmulas diretas, sem tabela de dados)
    put(ws, "I13", "Sensibilidades: equity value Rio 1 + 4 (R$ milhões)", bold=True)
    r1, r4 = rows["Rio 1"], rows["Rio 4"]
    net_debt = f"$G${S['dl']}"

    def ev_formula(wcell, adj):
        return (f"=(SUMPRODUCT(({rng(r1['fcff'])}+{rng(r4['fcff'])}{adj})*{rng(inc)}/(1+{wcell})^{rng(per)})-{net_debt})/1000")
    # tabela 1: WACC × choque de EBITDA
    t1 = 15
    put(ws, f"I{t1 - 1}", "WACC ↓ · choque no EBITDA (todos os anos) →", italic=True)
    shocks = [-0.2, -0.1, 0.0, 0.1]
    deltas = [-0.01, -0.005, 0.0, 0.005, 0.01]
    scol = ["J", "K", "L", "M"]
    for c, s in zip(scol, shocks):
        put(ws, f"{c}{t1}", s, "input", PCT, box=False, align="center")
    for i, d in enumerate(deltas):
        rr = t1 + 1 + i
        put(ws, f"I{rr}", f"={w}+({d})", fmt=PCT2, align="right")
        for c in scol:
            adj = f"+{c}${t1}*({rng(r1['ebitda'])}+{rng(r4['ebitda'])})*(1-{tax})"
            put(ws, f"{c}{rr}", ev_formula(f"$I{rr}", adj), fmt=NUM, align="center", bold=(d == 0 and c == "L"))
    # tabela 2: WACC × capex
    put(ws, f"O{t1 - 1}", "WACC ↓ · variação do capex →", italic=True)
    ccol = ["P", "Q", "R", "S"]
    for c, s in zip(ccol, [-0.1, 0.0, 0.1, 0.2]):
        put(ws, f"{c}{t1}", s, "input", PCT, box=False, align="center")
    for i, d in enumerate(deltas):
        rr = t1 + 1 + i
        put(ws, f"O{rr}", f"={w}+({d})", fmt=PCT2, align="right")
        for c in ccol:
            adj = f"+{c}${t1}*({rng(r1['capex'])}+{rng(r4['capex'])})"
            put(ws, f"{c}{rr}", ev_formula(f"$O{rr}", adj), fmt=NUM, align="center", bold=(d == 0 and c == "Q"))
    note(ws, f"I{t1 + 6}", "Choque de EBITDA líquido de IR/CS (34%) sobre o FCFF; variação de capex sem efeito na depreciação (efeito caixa direto). "
                           "Fórmulas diretas (SUMPRODUCT), sem tabela de dados. Dívida líquida fixa (dez/26E).")
    # checagem: célula central = equity do resumo
    put(ws, f"B{S['pu'] + 1}", "Checagem: sensibilidade central − equity value (R$ mil)", italic=True)
    put(ws, f"G{S['pu'] + 1}", f"=ROUND(L{t1 + 3}*1000-G{S['eq']},0)+ROUND(Q{t1 + 3}*1000-G{S['eq']},0)", fmt=NUM, italic=True)

    # cabeçalho dos anos no topo (linha 3 é a faixa navy, preenchida pelo rumo_style)
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 46
    ws.column_dimensions["C"].width = 4
    ws.column_dimensions["D"].width = 4
    for col in "EFG":
        ws.column_dimensions[col].width = 14
    ws.column_dimensions["H"].width = 3
    for c in cols:
        ws.column_dimensions[c].width = 11
    ws.column_dimensions["I"].width = 12
    ws.column_dimensions["N"].width = 12
    ws.freeze_panes = "C5"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    return {"S": S, "rows": rows, "end": r_end}


def build_all(wb, R1, R4, macro, PC, PY, last_idx):
    sup = build_suporte(wb)
    comps = build_comps(wb, R1, R4)
    wacc = build_wacc(wb, sup, comps, macro)
    val = build_valuation(wb, R1, R4, wacc, sup, PC, PY, last_idx)
    return val
