"""Gera o modelo de recovery (SOTP) da Raízen: Raizen_recovery_SOTP_v1.xlsx.

Uso:  python3 build_raizen_recovery.py [saida.xlsx]
Todas as contas ficam em fórmulas do Excel (inputs em azul na aba Inputs).
Fontes: Plano de RE (05/06/2026), Sentença de homologação (30/07/2026), Blowout (mai/26 e out/26),
planilha de fundamentos do RI (2T26/27), carta da Polo Capital (nov/26), PUs ANBIMA (nov/26).
"""
import sys
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L

OUT = sys.argv[1] if len(sys.argv) > 1 else "Raizen_recovery_SOTP_v1.xlsx"
wb = Workbook()

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
HDR = Font(bold=True, color="FFFFFF")
HFILL = PatternFill("solid", fgColor="1F3864")
SFILL = PatternFill("solid", fgColor="D9E1F2")
YFILL = PatternFill("solid", fgColor="FFF2CC")
GFILL = PatternFill("solid", fgColor="E2EFDA")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
PCT, PCT1, X, BI, R2 = "0.0%", "0.0%", '0.0"x"', '#,##0.00', '#,##0.0000'
DT = "dd/mm/yyyy"


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14, color="1F3864")
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(italic=True, color="595959")
    ws.column_dimensions["A"].width = 3


def section(ws, row, text, ncols=6):
    ws.cell(row, 2, text).font = HDR
    for c in range(2, 2 + ncols):
        ws.cell(row, c).fill = HFILL


# ---------------------------------------------------------------- Capa
cv = wb.active
cv.title = "Capa"
title(cv, "Raízen | Modelo de recovery (SOTP) da Opção A do Plano de RE",
      "Vision Brazil · v1 · base nov/2026 · R$ bilhões, salvo indicação")
rows = [
    ("Objetivo", "Estimar o valor recebido por R$ 1,00 de crédito sujeito (Opção A) e o retorno ao preço de mercado."),
    ("Método", "Soma das partes: títulos RSA (Distribuição) + títulos RESA (Energia) + units Raízen S.A. + ações Raízen Energia."),
    ("Abas", "Inputs · Titulos (fluxos e preços) · SOTP_Vision · SOTP_Polo (réplica) · Sensibilidade · Cenarios · Mercado · Fundamentos · Pendencias"),
    ("Convenção", "Azul = input; preto = fórmula; fundo amarelo = premissa provisória a validar."),
    ("Fontes", "Plano de RE (05/06/26, cl. 3 e 9.4); Sentença (30/07/26); Blowout mai/26 (p. 50-56) e out/26; RI 2T26/27; Polo Capital nov/26; ANBIMA."),
]
for i, (k, v) in enumerate(rows, start=4):
    cv.cell(i, 2, k).font = BOLD
    cv.cell(i, 3, v)
cv.column_dimensions["B"].width = 14
cv.column_dimensions["C"].width = 130

# ---------------------------------------------------------------- Inputs
ws = wb.create_sheet("Inputs")
title(ws, "Inputs", "Valores em azul podem ser alterados. Fonte de cada premissa na coluna F.")
for col, w in zip("BCDEF", (52, 14, 12, 3, 90)):
    ws.column_dimensions[col].width = w
N = {}  # nome -> referência absoluta


def inp(row, name, label, value, unit="", src="", fmt=None, prov=False):
    ws.cell(row, 2, label)
    c = ws.cell(row, 3, value)
    c.font = BLUE
    c.border = BOX
    if fmt:
        c.number_format = fmt
    if prov:
        c.fill = YFILL
    ws.cell(row, 4, unit)
    ws.cell(row, 6, src).font = Font(color="595959", size=9)
    N[name] = f"Inputs!$C${row}"


r = 4
section(ws, r, "Créditos e datas", 5); r += 1
inp(r, "claims", "Créditos sujeitos (pool)", 65.14, "R$ bi", "Sentença de homologação (30/07/26): R$ 65,14 bi na data do ajuizamento", BI); r += 1
inp(r, "claims_polo", "Memo: pool usado pela Polo", 65.7, "R$ bi", "Carta Polo nov/26", BI); r += 1
inp(r, "d_filing", "Data do pedido de RE", date(2026, 3, 10), "", "Sentença: ajuizamento em 10/03/2026", DT); r += 1
inp(r, "d_close", "Data de fechamento (closing)", date(2027, 3, 31), "", "Plano cl. 9.4: longstop 31/03/2027 (+6m só p/ cond. 9.1.5). Fato relevante 23/11/26 sugere crédito dos títulos após 18/12/26", DT, prov=True); r += 1
inp(r, "d_buy", "Data de compra", date(2026, 11, 30), "", "Data-base da análise", DT); r += 1
r += 1
section(ws, r, "Troca por R$ 1,00 de crédito (Opção A, cl. 3.2)", 5); r += 1
inp(r, "a_rsa", "Títulos RSA (Raízen S.A. / Distribuição)", 0.374, "R$", "Plano cl. 3.2(i)", R2); r += 1
inp(r, "a_resa", "Títulos RESA (Raízen Energia)", 0.176, "R$", "Plano cl. 3.2(i)", R2); r += 1
inp(r, "a_units", "Units Raízen S.A. (1 ON + 1 PN)", 0.45, "R$", "Plano cl. 3.2(ii); conversão sem correção desde o protocolo (blowout p. 50, nota 1)", R2); r += 1
inp(r, "w_usd", "Mix de moedas dos créditos: USD", 0.595, "%", "Polo, nota 6 (a validar no Anexo D)", PCT, prov=True); r += 1
inp(r, "w_brl", "Mix de moedas dos créditos: BRL", 0.360, "%", "Polo, nota 6 (a validar no Anexo D)", PCT, prov=True); r += 1
inp(r, "w_eur", "Mix de moedas dos créditos: EUR", 0.046, "%", "Polo, nota 6 (a validar no Anexo D)", PCT, prov=True); r += 1
r += 1
section(ws, r, "Macro", 5); r += 1
inp(r, "cdi", "CDI médio (a.a.)", 0.135, "% a.a.", "BCB SGS 12: DI diário 0,0508% em 27/11/26 ≈ 13,7% a.a.; premissa de média futura", PCT, prov=True); r += 1
r += 1
section(ws, r, "Cupons dos títulos novos (cl. 3.2.1.5 e 3.2.2.5)", 5); r += 1
inp(r, "c_rsa_usd", "RSA USD (notes / term loan)", 0.085, "% a.a.", "Plano cl. 3.2.1.5", PCT1); r += 1
inp(r, "s_rsa_brl", "RSA BRL (debêntures): spread sobre CDI", 0.0275, "% a.a.", "Plano cl. 3.2.1.5", "0.00%"); r += 1
inp(r, "c_rsa_eur", "RSA EUR (term loan)", 0.0765, "% a.a.", "Plano cl. 3.2.1.5", "0.00%"); r += 1
inp(r, "c_resa_usd", "RESA USD", 0.07, "% a.a.", "Plano cl. 3.2.2.5", PCT1); r += 1
inp(r, "s_resa_brl", "RESA BRL (debêntures): spread sobre CDI", 0.0125, "% a.a.", "Plano cl. 3.2.2.5 (incentivadas: IPCA + 9%, não modelado à parte)", "0.00%"); r += 1
inp(r, "c_resa_eur", "RESA EUR", 0.0615, "% a.a.", "Plano cl. 3.2.2.5", "0.00%"); r += 1
inp(r, "pik_on", "RESA: exerce PIK nos 3 primeiros anos? (1/0)", 1, "", "Plano cl. 3.2.2.5.1; blowout assume PIK na Energia", "0"); r += 1
inp(r, "pik_prem", "RESA: prêmio do PIK", 0.02, "% a.a.", "Plano cl. 3.2.2.5.1", "0.00%"); r += 1
r += 1
section(ws, r, "Taxas exigidas para marcar os títulos novos", 5); r += 1
inp(r, "y_rsa_usd", "RSA USD: yield exigido", 0.080, "% a.a.", "Premissa Vision (Polo: Distribuição deveria negociar ~CDI + 2%)", PCT1, prov=True); r += 1
inp(r, "ys_rsa_brl", "RSA BRL: spread exigido sobre CDI", 0.020, "% a.a.", "Polo: CDI + 2% (Vibra/Ultrapar a CDI + 0,7%)", "0.00%"); r += 1
inp(r, "y_rsa_eur", "RSA EUR: yield exigido", 0.072, "% a.a.", "Premissa Vision", PCT1, prov=True); r += 1
inp(r, "y_resa_brl", "RESA BRL: yield exigido", 0.39, "% a.a.", "Polo: yield de saída de 39% a.a. (47% do par)", PCT1); r += 1
inp(r, "y_resa_usd", "RESA USD: yield exigido", 0.25, "% a.a.", "Polo: ~25% a.a. em dólar", PCT1); r += 1
inp(r, "y_resa_eur", "RESA EUR: yield exigido", 0.24, "% a.a.", "Premissa Vision", PCT1, prov=True); r += 1
r += 1
section(ws, r, "Equity Raízen S.A. (Distribuição)", 5); r += 1
inp(r, "px_conv", "Preço de conversão / aporte", 0.25, "R$/ação", "Blowout p. 50: conversão e aporte Shell a R$ 0,25/ação", "0.00"); r += 1
inp(r, "shell", "Aporte Shell", 3.5, "R$ bi", "Blowout p. 50; plano cl. 5.2", BI); r += 1
inp(r, "agua", "Aporte Aguassanta", 0.5, "R$ bi", "Blowout p. 50 (potencial)", BI); r += 1
inp(r, "sh_exist", "Ações existentes", 10.35, "bi ações", "A validar no FRE/estatuto; calibra os 7,2% dos atuais acionistas citados pela Polo", BI, prov=True); r += 1
inp(r, "margin", "Margem EBITDA normalizada", 210, "R$/m³", "Polo: normaliza para R$ 210/m³ (média 2019-25: R$ 143/m³; LTM: R$ 282/m³)", "0"); r += 1
inp(r, "volume", "Volume anual", 30.48, "mi m³", "Calibrado para EBITDA de R$ 6,4 bi a R$ 210/m³ (Polo); RI: 14,8 mi m³ no 1S26/27", BI); r += 1
inp(r, "mult", "EV/EBITDA", 6.0, "x", "Polo: 6,0x, similar a Vibra", X); r += 1
inp(r, "nd_blowout", "Dívida líquida Raízen Combustíveis no closing (blowout)", 25.264, "R$ bi", "Blowout mai/26 p. 56: ~R$ 25,3 bi em mar/27E (EBITDA 26'27E R$ 5,385 bi)", BI); r += 1
inp(r, "ebitda_bo", "EBITDA Distribuição 26'27E no blowout", 5.385, "R$ bi", "Blowout mai/26 p. 56", BI); r += 1
inp(r, "ebitda_new", "EBITDA Distribuição 26'27E revisado", 9.27, "R$ bi", "1S realizado R$ 7,16 bi (RI) e ano a R$ 304/m³ (Polo) × volume", BI, prov=True); r += 1
inp(r, "conv", "Conversão do EBITDA adicional em caixa", 0.85, "%", "Premissa Vision", PCT, prov=True); r += 1
inp(r, "nd_mode", "Dívida líquida usada no equity: 1 = Vision (closing) · 2 = Polo (fim/27)", 1, "", "Polo implícito: 6,4 × 6,0 − 19,1 = R$ 19,3 bi", "0"); r += 1
inp(r, "nd_polo", "Dívida líquida implícita na carta da Polo", 19.3, "R$ bi", "EV 38,4 − market cap 19,1", BI); r += 1
r += 1
section(ws, r, "Raízen Energia", 5); r += 1
inp(r, "prepay", "Pré-pagamento dos títulos RESA 2033 ao par", 3.0, "R$ bi", "Fato relevante 23/11/26 (conforme carta Polo)", BI); r += 1
inp(r, "prepay_sa", "% do pré-pagamento que sai de caixa que iria para a Raízen S.A.", 0.5, "%", "Depende do plano de segregação (cl. 5.4); premissa Vision", PCT, prov=True); r += 1
inp(r, "eq_en", "Valor do equity da Raízen Energia", 0.0, "R$ bi", "Polo: zero (conservador)", BI); r += 1
inp(r, "ke", "Custo do equity Raízen S.A. (carry das units após o closing)", 0.18, "% a.a.", "Premissa Vision", PCT1, prov=True); r += 1
r += 1
section(ws, r, "Mercado e estresse", 5); r += 1
inp(r, "price", "Preço de compra (% do crédito na data do pedido)", 0.58, "%", "ANBIMA nov/26: 53-62% do PU PAR atual; ver aba Mercado", PCT, prov=True); r += 1
inp(r, "rec_stress", "Recovery se o plano cair (status quo ante → nova RJ)", 0.35, "%", "PROVISÓRIO: a calibrar com a cascata de liquidação (etapa E8)", PCT, prov=True); r += 1

# ---------------------------------------------------------------- Titulos (fluxos)
tt = wb.create_sheet("Titulos")
title(tt, "Títulos novos: fluxo por R$ 1,00 de face no closing e preço",
      "Juros semestrais (31/mar e 30/set). RSA amortiza 50% em 2032 e 50% em 2034; RESA 50% em 2033 e 50% em 2035 (cl. 3.2.1.7 e 3.2.2.6).")
tt.column_dimensions["B"].width = 38
dates = [date(2027, 3, 31)]
y, m = 2027, 9
while True:
    dates.append(date(y, m, 30 if m == 9 else 31))
    if (y, m) == (2035, 3):
        break
    if m == 9:
        y, m = y + 1, 3
    else:
        m = 9
C0 = 3  # coluna do closing
tt.cell(5, 2, "Data").font = BOLD
tt.cell(5, C0, f"={N['d_close']}").number_format = DT
for j, d in enumerate(dates):
    c = tt.cell(5, C0 + 1 + j, d)
    c.number_format = DT
    c.font = BOLD
for j in range(len(dates) + 1):
    tt.column_dimensions[L(C0 + j)].width = 11
lastc = L(C0 + len(dates))

instr = [
    # nome, cupom, yield, flag pik, amort1, amort2, face acumulada (pedido→closing)
    ("RSA USD", f"{N['c_rsa_usd']}", f"{N['y_rsa_usd']}", False, date(2032, 3, 31), date(2034, 3, 31)),
    ("RSA BRL", f"({N['cdi']}+{N['s_rsa_brl']})", f"({N['cdi']}+{N['ys_rsa_brl']})", False, date(2032, 3, 31), date(2034, 3, 31)),
    ("RSA EUR", f"{N['c_rsa_eur']}", f"{N['y_rsa_eur']}", False, date(2032, 3, 31), date(2034, 3, 31)),
    ("RESA USD", f"{N['c_resa_usd']}", f"{N['y_resa_usd']}", True, date(2033, 3, 31), date(2035, 3, 31)),
    ("RESA BRL", f"({N['cdi']}+{N['s_resa_brl']})", f"{N['y_resa_brl']}", True, date(2033, 3, 31), date(2035, 3, 31)),
    ("RESA EUR", f"{N['c_resa_eur']}", f"{N['y_resa_eur']}", True, date(2033, 3, 31), date(2035, 3, 31)),
]
PRICE, ACCR = {}, {}
row = 7
for name, cup, yld, pik, a1, a2 in instr:
    section(tt, row, name, len(dates) + 2)
    r0 = row + 1
    labels = ["Cupom (a.a.)", "Yield exigido (a.a.)", "Fração de ano no período", "PIK no período? (1/0)",
              "Saldo BoP", "Juros capitalizados (PIK)", "Juros pagos em caixa", "Amortização", "Saldo EoP",
              "Fluxo de caixa", "Fator de desconto", "Valor presente"]
    for k, lab in enumerate(labels):
        tt.cell(r0 + k, 2, lab)
    rc, ry, rf, rp, rb, rk, rj, ra, re, rcf, rdf, rpv = range(r0, r0 + 12)
    tt.cell(rc, C0, f"={cup}").number_format = "0.00%"
    tt.cell(ry, C0, f"={yld}").number_format = "0.00%"
    tt.cell(re, C0, 1).font = BLUE  # face 1,00 no closing
    for j in range(len(dates)):
        col = C0 + 1 + j
        cl, pl = L(col), L(col - 1)
        dcell = f"{cl}$5"
        prev = f"MAX({pl}$5,{N['d_close']})" if j > 0 else N['d_close']
        tt.cell(rf, col, f"=IF({dcell}<={N['d_close']},0,YEARFRAC({prev},{dcell},1))").number_format = "0.000"
        if pik:
            tt.cell(rp, col, f"=IF(AND({N['pik_on']}=1,{dcell}>{N['d_close']},{dcell}<=EDATE({N['d_close']},36)),1,0)")
        else:
            tt.cell(rp, col, 0)
        tt.cell(rb, col, f"={pl}{re}").number_format = "0.0000"
        tt.cell(rk, col, f"=IF({cl}{rp}=1,{cl}{rb}*((1+${L(C0)}${rc}+{N['pik_prem']})^{cl}{rf}-1),0)").number_format = "0.0000"
        tt.cell(rj, col, f"=IF({cl}{rp}=1,0,{cl}{rb}*((1+${L(C0)}${rc})^{cl}{rf}-1))").number_format = "0.0000"
        tt.cell(ra, col, f"=IF({dcell}=DATE({a1.year},{a1.month},{a1.day}),0.5*({cl}{rb}+{cl}{rk}),"
                         f"IF({dcell}=DATE({a2.year},{a2.month},{a2.day}),{cl}{rb}+{cl}{rk},0))").number_format = "0.0000"
        tt.cell(re, col, f"={cl}{rb}+{cl}{rk}-{cl}{ra}").number_format = "0.0000"
        tt.cell(rcf, col, f"={cl}{rj}+{cl}{ra}").number_format = "0.0000"
        tt.cell(rdf, col, f"=IF({dcell}<={N['d_close']},0,1/(1+${L(C0)}${ry})^YEARFRAC({N['d_close']},{dcell},1))").number_format = "0.0000"
        tt.cell(rpv, col, f"={cl}{rcf}*{cl}{rdf}").number_format = "0.0000"
    rr = r0 + 12
    tt.cell(rr, 2, "Preço no closing (% da face)").font = BOLD
    pc = tt.cell(rr, C0, f"=SUM({L(C0+1)}{rpv}:{lastc}{rpv})")
    pc.number_format = PCT
    pc.fill = GFILL
    tt.cell(rr + 1, 2, "Fator de acúmulo pedido → closing")
    ac = tt.cell(rr + 1, C0, f"=(1+${L(C0)}${rc})^YEARFRAC({N['d_filing']},{N['d_close']},1)")
    ac.number_format = "0.0000"
    PRICE[name] = f"Titulos!${L(C0)}${rr}"
    ACCR[name] = f"Titulos!${L(C0)}${rr+1}"
    row = rr + 3

# ---------------------------------------------------------------- SOTP_Vision
sv = wb.create_sheet("SOTP_Vision")
title(sv, "SOTP Vision: recovery por R$ 1,00 de crédito sujeito (Opção A)", "R$ bilhões. Conferências contra o blowout em cinza.")
sv.column_dimensions["B"].width = 62
for c, w in zip("CDE", (14, 14, 60)):
    sv.column_dimensions[c].width = w
S = {}


def line(row, key, label, formula, fmt=BI, bold=False, note=""):
    sv.cell(row, 2, label).font = BOLD if bold else Font()
    c = sv.cell(row, 3, formula)
    c.number_format = fmt
    if bold:
        c.font = BOLD
    if note:
        sv.cell(row, 5, note).font = Font(color="7F7F7F", size=9)
    S[key] = f"SOTP_Vision!$C${row}"


w = (N['w_usd'], N['w_brl'], N['w_eur'])
r = 4
section(sv, r, "1. Títulos RSA (Distribuição)", 4); r += 1
line(r, "rsa_face", "Face no closing (com juros desde o pedido)",
     f"={N['claims']}*{N['a_rsa']}*({w[0]}*{ACCR['RSA USD']}+{w[1]}*{ACCR['RSA BRL']}+{w[2]}*{ACCR['RSA EUR']})/({w[0]}+{w[1]}+{w[2]})",
     note="Conferência: blowout indica ~R$ 28,0 bi de dívida reestruturada na Combustíveis"); r += 1
line(r, "rsa_px", "Preço médio ponderado (% da face)",
     f"=({w[0]}*{ACCR['RSA USD']}*{PRICE['RSA USD']}+{w[1]}*{ACCR['RSA BRL']}*{PRICE['RSA BRL']}+{w[2]}*{ACCR['RSA EUR']}*{PRICE['RSA EUR']})"
     f"/({w[0]}*{ACCR['RSA USD']}+{w[1]}*{ACCR['RSA BRL']}+{w[2]}*{ACCR['RSA EUR']})", PCT); r += 1
line(r, "rsa_val", "Valor dos títulos RSA", f"={S['rsa_face']}*{S['rsa_px']}", bold=True); r += 2

section(sv, r, "2. Títulos RESA (Energia)", 4); r += 1
line(r, "resa_face", "Face no closing (com juros desde o pedido)",
     f"={N['claims']}*{N['a_resa']}*({w[0]}*{ACCR['RESA USD']}+{w[1]}*{ACCR['RESA BRL']}+{w[2]}*{ACCR['RESA EUR']})/({w[0]}+{w[1]}+{w[2]})",
     note="Conferência: blowout indica ~R$ 13,0 bi de dívida reestruturada na Energia"); r += 1
line(r, "resa_px", "Preço médio ponderado (% da face)",
     f"=({w[0]}*{ACCR['RESA USD']}*{PRICE['RESA USD']}+{w[1]}*{ACCR['RESA BRL']}*{PRICE['RESA BRL']}+{w[2]}*{ACCR['RESA EUR']}*{PRICE['RESA EUR']})"
     f"/({w[0]}*{ACCR['RESA USD']}+{w[1]}*{ACCR['RESA BRL']}+{w[2]}*{ACCR['RESA EUR']})", PCT,
     note="Polo: 47% do par"); r += 1
line(r, "prepay", "(+) Pré-pagamento ao par", f"=MIN({N['prepay']},{S['resa_face']})"); r += 1
line(r, "resa_rest", "(+) Saldo remanescente marcado a mercado", f"=({S['resa_face']}-{S['prepay']})*{S['resa_px']}"); r += 1
line(r, "resa_val", "Valor dos títulos RESA", f"={S['prepay']}+{S['resa_rest']}", bold=True); r += 2

section(sv, r, "3. Units Raízen S.A. (equity da Distribuição)", 4); r += 1
line(r, "sh_cred", "Ações dos credores (bi)", f"={N['claims']}*{N['a_units']}/{N['px_conv']}"); r += 1
line(r, "sh_new", "Ações Shell + Aguassanta (bi)", f"=({N['shell']}+{N['agua']})/{N['px_conv']}"); r += 1
line(r, "sh_tot", "Total de ações pós-plano (bi)", f"={S['sh_cred']}+{S['sh_new']}+{N['sh_exist']}"); r += 1
line(r, "stake", "Participação dos credores", f"={S['sh_cred']}/{S['sh_tot']}", PCT, note="Polo: 81,8% (credores), 11,1% (Shell/Aguassanta), 7,2% (atuais)"); r += 1
line(r, "ebitda", "EBITDA normalizado", f"={N['margin']}*{N['volume']}/1000"); r += 1
line(r, "ev", "EV", f"={S['ebitda']}*{N['mult']}"); r += 1
line(r, "nd_v", "Dívida líquida no closing (Vision)",
     f"={N['nd_blowout']}-({N['ebitda_new']}-{N['ebitda_bo']})*{N['conv']}+{N['prepay']}*{N['prepay_sa']}",
     note="Blowout − caixa extra da margem de 26'27 + parcela do pré-pagamento RESA paga com caixa da S.A."); r += 1
line(r, "nd", "Dívida líquida usada", f"=IF({N['nd_mode']}=2,{N['nd_polo']},{S['nd_v']})"); r += 1
line(r, "eq", "Equity Raízen S.A.", f"=MAX(0,{S['ev']}-{S['nd']})"); r += 1
line(r, "eq_cred", "Parcela dos credores", f"={S['eq']}*{S['stake']}", bold=True); r += 2

section(sv, r, "4. Ações Raízen Energia", 4); r += 1
line(r, "en_cred", "Parcela dos credores (premissa: mesma participação)", f"={N['eq_en']}*{S['stake']}", bold=True); r += 2

section(sv, r, "5. Recovery (% do crédito)", 4); r += 1
sv.cell(r, 3, "R$ bi").font = BOLD
sv.cell(r, 4, "% crédito").font = BOLD
r += 1
comps = [("Títulos RSA (Distribuição)", "rsa_val"), ("Equity Raízen S.A. (credores)", "eq_cred"),
         ("Títulos RESA (Energia)", "resa_val"), ("Equity Raízen Energia (credores)", "en_cred")]
r_first = r
for lab, k in comps:
    sv.cell(r, 2, lab)
    sv.cell(r, 3, f"={S[k]}").number_format = BI
    sv.cell(r, 4, f"=C{r}/{N['claims']}").number_format = PCT
    r += 1
sv.cell(r, 2, "Recovery total").font = BOLD
sv.cell(r, 3, f"=SUM(C{r_first}:C{r-1})").number_format = BI
c = sv.cell(r, 4, f"=C{r}/{N['claims']}")
c.number_format = PCT
c.font = BOLD
c.fill = GFILL
S["rec"] = f"SOTP_Vision!$D${r}"
S["rec_bi"] = f"SOTP_Vision!$C${r}"
r += 1
sv.cell(r, 2, "Memo: Polo (caso-base)")
sv.cell(r, 4, 0.75).number_format = PCT
r += 2
section(sv, r, "6. Retorno ao preço de compra", 4); r += 1
line(r, "px", "Preço de compra (% do crédito)", f"={N['price']}", PCT); r += 1
line(r, "moic", "MOIC (recovery / preço)", f"={S['rec']}/{S['px']}", X); r += 1
line(r, "irr_c", "TIR até o closing (retorno absoluto anualizado)", f"=({S['moic']})^(1/YEARFRAC({N['d_buy']},{N['d_close']},1))-1", PCT,
     note="Anualizar 4 meses exagera; o retorno absoluto até o closing é o MOIC − 1"); r += 1
line(r, "carry", "Carry do pacote após o closing (média ponderada das taxas exigidas)",
     f"=({S['rsa_val']}*({N['cdi']}+{N['ys_rsa_brl']})+{S['resa_rest']}*{N['y_resa_brl']}+{S['prepay']}*{N['cdi']}+{S['eq_cred']}*{N['ke']})/{S['rec_bi']}", PCT,
     note="Cada instrumento rende a taxa a que foi marcado; base em R$"); r += 1
line(r, "irr_12", "TIR com saída 12 meses após o closing", f"=({S['moic']}*(1+{S['carry']}))^(1/(YEARFRAC({N['d_buy']},{N['d_close']},1)+1))-1", PCT); r += 1
line(r, "irr_24", "TIR com saída 24 meses após o closing", f"=({S['moic']}*(1+{S['carry']})^2)^(1/(YEARFRAC({N['d_buy']},{N['d_close']},1)+2))-1", PCT); r += 1
line(r, "be", "Preço máximo de compra para TIR de 25% a.a. com saída em 24 meses",
     f"={S['rec']}*(1+{S['carry']})^2/(1.25)^(YEARFRAC({N['d_buy']},{N['d_close']},1)+2)", PCT); r += 1

# ---------------------------------------------------------------- SOTP_Polo
sp = wb.create_sheet("SOTP_Polo")
title(sp, "Réplica do caso-base da Polo Capital (carta de nov/26)", "Serve para conferir o método; números da carta em azul.")
sp.column_dimensions["B"].width = 50
sp.column_dimensions["C"].width = 14
sp.column_dimensions["D"].width = 14
sp.column_dimensions["E"].width = 70
P = {}
pr = [("claims", "Créditos sujeitos", 65.7, BI, "Carta"),
      ("dist_debt", "Títulos novos Distribuição (valor)", 28.3, BI, "Carta: 43,0%"),
      ("en_debt", "Títulos novos Energia (47% de R$ 11,5 bi)", "=0.47*11.5", BI, "Carta: 8,3%"),
      ("ebitda", "EBITDA Distribuição 2027 (R$ 210/m³)", 6.4, BI, "Carta"),
      ("mult", "EV/EBITDA", 6.0, X, "Carta"),
      ("mcap", "Valor de mercado Raízen S.A.", 19.1, BI, "Carta"),
      ("stake", "Participação dos credores", 0.818, PCT, "Carta")]
for i, (k, lab, v, fmt, src) in enumerate(pr, start=4):
    sp.cell(i, 2, lab)
    c = sp.cell(i, 3, v)
    c.font = BLUE
    c.number_format = fmt
    sp.cell(i, 5, src).font = Font(color="7F7F7F", size=9)
    P[k] = f"SOTP_Polo!$C${i}"
i = 12
sp.cell(i, 2, "Dívida líquida implícita (EV − market cap)")
sp.cell(i, 3, f"={P['ebitda']}*{P['mult']}-{P['mcap']}").number_format = BI
P["nd"] = f"SOTP_Polo!$C${i}"
i = 14
sp.cell(i, 2, "Componente").font = BOLD
sp.cell(i, 3, "R$ bi").font = BOLD
sp.cell(i, 4, "% crédito").font = BOLD
for j, (lab, f) in enumerate([("Títulos novos Distribuição", f"={P['dist_debt']}"),
                              ("Equity Raízen S.A. (credores)", f"={P['mcap']}*{P['stake']}"),
                              ("Títulos novos Energia", f"={P['en_debt']}"),
                              ("Equity Raízen Energia", "=0")], start=15):
    sp.cell(j, 2, lab)
    sp.cell(j, 3, f).number_format = BI
    sp.cell(j, 4, f"=C{j}/{P['claims']}").number_format = PCT
sp.cell(19, 2, "Total").font = BOLD
sp.cell(19, 3, "=SUM(C15:C18)").number_format = BI
c = sp.cell(19, 4, f"=C19/{P['claims']}")
c.number_format = PCT
c.font = BOLD
c.fill = GFILL
sp.cell(20, 2, "Carta: 75,0% · diferença (p.p.)")
sp.cell(20, 4, "=(D19-0.75)*100").number_format = "0.00"
sp.cell(22, 2, "Observação").font = BOLD
sp.cell(23, 2, "A dívida da Distribuição vale 43% do crédito com face de 37,4%: a face acumula juros desde o pedido (cl. 3.2.1.3) e o cupom (8,5% USD / CDI + 2,75%) fica acima da taxa exigida (CDI + 2%).")
sp.cell(24, 2, "A dívida da Energia foi marcada sobre R$ 11,5 bi (0,176 × 65,7), sem os juros desde o pedido; o blowout indica ~R$ 13,0 bi.")

# ---------------------------------------------------------------- Sensibilidade
se = wb.create_sheet("Sensibilidade")
title(se, "Sensibilidades", "Recovery total (% do crédito) em função de margem e múltiplo, mantidos os demais inputs.")
se.column_dimensions["B"].width = 26
margins = [150, 180, 210, 240, 270, 300, 330]
mults = [5.0, 5.5, 6.0, 6.5, 7.0]
polo = {150: [55.7, 58.5, 61.4, 64.2, 67.0], 180: [61.4, 64.8, 68.2, 71.6, 75.0], 210: [67.0, 71.0, 75.0, 79.0, 82.9],
        240: [72.7, 77.3, 81.8, 86.3, 90.9], 270: [78.4, 83.5, 88.6, 93.7, 98.8], 300: [84.1, 89.8, 95.4, 101.1, 106.8],
        330: [89.8, 96.0, 102.2, 108.5, 114.7]}


def grid(top, label, f):
    se.cell(top, 2, label).font = BOLD
    se.cell(top + 1, 2, "Margem (R$/m³) \\ EV/EBITDA").font = BOLD
    for j, mu in enumerate(mults):
        c = se.cell(top + 1, 3 + j, mu)
        c.number_format = X
        c.font = BOLD
        c.fill = SFILL
    for i, mg in enumerate(margins):
        c = se.cell(top + 2 + i, 2, mg)
        c.font = BOLD
        c.fill = SFILL
        for j, mu in enumerate(mults):
            cell = se.cell(top + 2 + i, 3 + j, f(f"$B{top+2+i}", f"{L(3+j)}${top+1}", mg, j))
            cell.number_format = PCT


grid(4, "A) Vision: recovery total",
     lambda m, mu, mg, j: f"=({S['rsa_val']}+{S['resa_val']}+{S['en_cred']}+{S['stake']}*MAX(0,{m}*{N['volume']}/1000*{mu}-{S['nd']}))/{N['claims']}")
grid(14, "B) Réplica da tabela da Polo (volume calibrado = EBITDA 6,4 ÷ 210)",
     lambda m, mu, mg, j: f"=({P['dist_debt']}+{P['en_debt']}+{P['stake']}*MAX(0,{m}*{P['ebitda']}/210*{mu}-{P['nd']}))/{P['claims']}")
grid(24, "C) Tabela publicada pela Polo", lambda m, mu, mg, j: polo[mg][j] / 100)
grid(34, "D) Diferença réplica − Polo (p.p.)", lambda m, mu, mg, j: f"=({L(3+j)}{16+margins.index(mg)}-{L(3+j)}{26+margins.index(mg)})*100")
for i in range(len(margins)):
    for j in range(len(mults)):
        se.cell(36 + i, 3 + j).number_format = "0.00"

top = 44
se.cell(top, 2, "E) TIR com saída 24 meses após o closing (com carry do caso-base): preço de compra × recovery").font = BOLD
recs = [0.55, 0.60, 0.65, 0.70, 0.75, 0.80, 0.85]
prices = [0.50, 0.55, 0.58, 0.60, 0.65, 0.70]
se.cell(top + 1, 2, "Preço \\ Recovery").font = BOLD
for j, rv in enumerate(recs):
    c = se.cell(top + 1, 3 + j, rv)
    c.number_format = PCT
    c.font = BOLD
    c.fill = SFILL
for i, pv in enumerate(prices):
    c = se.cell(top + 2 + i, 2, pv)
    c.number_format = PCT
    c.font = BOLD
    c.fill = SFILL
    for j in range(len(recs)):
        se.cell(top + 2 + i, 3 + j,
                f"=({L(3+j)}${top+1}*(1+{S['carry']})^2/$B{top+2+i})^(1/(YEARFRAC({N['d_buy']},{N['d_close']},1)+2))-1").number_format = PCT
se.column_dimensions["B"].width = 30
for j in range(8):
    se.column_dimensions[L(3 + j)].width = 10

# ---------------------------------------------------------------- Cenarios
sc = wb.create_sheet("Cenarios")
title(sc, "Cenários ponderados", "Base = SOTP_Vision. Demais cenários: inputs próprios (azul). Pesos provisórios.")
sc.column_dimensions["B"].width = 44
heads = ["Pessimista", "Base", "Otimista", "Plano cai"]
for j, h in enumerate(heads):
    c = sc.cell(4, 3 + j, h)
    c.font = HDR
    c.fill = HFILL
    sc.column_dimensions[L(3 + j)].width = 14
rows = [
    ("Peso", [0.20, 0.55, 0.20, 0.05], PCT),
    ("Margem Distribuição (R$/m³)", [150, f"={N['margin']}", 240, None], "0"),
    ("EV/EBITDA", [5.0, f"={N['mult']}", 6.5, None], X),
    ("Preço títulos RSA (% face)", [0.92, f"={S['rsa_px']}", f"={S['rsa_px']}", None], PCT),
    ("Preço títulos RESA remanescentes (% face)", [0.30, f"={S['resa_px']}", 1.00, None], PCT),
    ("Dívida líquida Raízen S.A. (R$ bi)", [f"={S['nd']}+2", f"={S['nd']}", f"={S['nd']}-2", None], BI),
]
for i, (lab, vals, fmt) in enumerate(rows, start=5):
    sc.cell(i, 2, lab)
    for j, v in enumerate(vals):
        if v is None:
            continue
        c = sc.cell(i, 3 + j, v)
        c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")):
            c.font = BLUE
            if lab == "Peso":
                c.fill = YFILL
sc.cell(12, 2, "Recovery total (% do crédito)").font = BOLD
for j in range(3):
    cl = L(3 + j)
    f = (f"=({S['rsa_face']}*{cl}8+{S['prepay']}+({S['resa_face']}-{S['prepay']})*{cl}9+{S['en_cred']}"
         f"+{S['stake']}*MAX(0,{cl}6*{N['volume']}/1000*{cl}7-{cl}10))/{N['claims']}")
    sc.cell(12, 3 + j, f).number_format = PCT
sc.cell(12, 6, f"={N['rec_stress']}").number_format = PCT
sc.cell(12, 6).fill = YFILL
sc.cell(13, 2, "Memo: base = SOTP_Vision")
sc.cell(13, 4, f"={S['rec']}").number_format = PCT
sc.cell(15, 2, "Recovery esperado (ponderado)").font = BOLD
c = sc.cell(15, 3, "=SUMPRODUCT(C5:F5,C12:F12)")
c.number_format = PCT
c.font = BOLD
c.fill = GFILL
sc.cell(16, 2, "Soma dos pesos (deve ser 100%)")
sc.cell(16, 3, "=SUM(C5:F5)").number_format = PCT
sc.cell(17, 2, "MOIC ao preço de compra")
sc.cell(17, 3, f"=C15/{N['price']}").number_format = X
sc.cell(18, 2, "TIR esperada (realização 24m após o closing)")
sc.cell(18, 3, f"=(C17*(1+{S['carry']})^2)^(1/(YEARFRAC({N['d_buy']},{N['d_close']},1)+2))-1").number_format = PCT
sc.cell(19, 2, "Perda no cenário 'plano cai' (vs. preço)")
sc.cell(19, 3, f"=F12/{N['price']}-1").number_format = PCT
sc.cell(21, 2, "Notas: Pessimista = margem de R$ 150/m³ (média histórica), 5,0x, Energia a 30% e RSA com spread maior; "
               "Otimista = R$ 240/m³, 6,5x e Energia paga integralmente (upside citado pela Polo).")

# ---------------------------------------------------------------- Mercado
mk = wb.create_sheet("Mercado")
title(mk, "Papéis em circulação (ANBIMA, nov/26)",
      "Todos recebem o mesmo pacote por R$ 1,00 de crédito; o preço relevante é PU indicativo ÷ crédito por título na data do pedido (Anexo D).")
hdr = ["Papel", "Emissor / devedor", "Tipo", "Remuneração", "Vencimento", "PU PAR atual", "PU indicativo",
       "% PU PAR atual", "Crédito por título em 10/03/26 (Anexo D)", "Preço / crédito", "MOIC no recovery base"]
for j, h in enumerate(hdr):
    c = mk.cell(4, 2 + j, h)
    c.font = HDR
    c.fill = HFILL
    c.alignment = Alignment(wrap_text=True)
mk.row_dimensions[4].height = 45
for j, wdt in enumerate([16, 22, 8, 16, 12, 13, 13, 11, 18, 11, 12]):
    mk.column_dimensions[L(2 + j)].width = wdt
papers = [
    ("RAIZ13", "Raízen S.A.", "Deb. 12.431", "IPCA + 6,4879%", "15/09/2034", 1101.320938, 631.354045),
    ("RAIZ14", "Raízen S.A.", "Debênture", "DI + 1,30%", "15/07/2030", 1022.539537, 631.498731),
    ("RAIZ23", "Raízen S.A.", "Deb. 12.431", "IPCA + 6,4794%", "15/09/2039", 1101.278379, 586.452762),
    ("RAIZ12", "Raízen S.A.", "Debênture", "DI + 0,83%", "11/03/2026", None, None),
    ("RESA14", "Raízen Energia", "Deb. 12.431", "IPCA + 3,5390%", "15/11/2029", 1439.259274, 799.743701),
    ("RESA15", "Raízen Energia", "Deb. 12.431", "IPCA + 5,80%", "15/06/2030", 1424.198058, 747.276721),
    ("RESA17", "Raízen Energia", "Deb. 12.431", "IPCA + 5,9219%", "15/03/2029", 1252.919167, 712.168912),
    ("RESA27", "Raízen Energia", "Deb. 12.431", "IPCA + 5,9645%", "15/03/2032", 1253.415070, 678.279170),
    ("CRA019000GT", "Raízen Energia (Opea)", "CRA", "IPCA + 4,04%", "16/03/2099", None, 789.68969369),
    ("CRA019003V2", "Raízen Energia (Opea)", "CRA", "100% DI", "16/07/2029", None, 587.53996555),
    ("CRA019003V3", "Raízen Energia (Opea)", "CRA", "IPCA + 3,602%", "16/07/2029", None, 808.34357848),
    ("CRA020001P7", "Raízen Energia (True)", "CRA", "IPCA + 5,40%", "15/06/2027", None, 747.59787282),
    ("CRA020001P8", "Raízen Energia (True)", "CRA", "IPCA + 5,80%", "17/06/2030", None, 798.55179075),
    ("CRA022008NB", "Raízen Energia (Opea)", "CRA", "IPCA + 6,5885%", "16/08/2032", None, 653.99034785),
    ("CRA022008ND", "Raízen Energia (Opea)", "CRA", "IPCA + 6,7382%", "17/08/2037", None, 671.18759754),
    ("CRA02300JR5", "Raízen Energia (Opea)", "CRA", "IPCA + 6,0081%", "15/10/2030", None, None),
    ("CRA02300JR6", "Raízen Energia (Opea)", "CRA", "IPCA + 0,0%", "17/10/2033", None, None),
    ("CRA02300JR7", "Raízen Energia (Opea)", "CRA", "Pré 12,2874%", "17/10/2033", None, None),
]
for i, p in enumerate(papers, start=5):
    for j, v in enumerate(p):
        c = mk.cell(i, 2 + j, v)
        if j >= 5 and v is not None:
            c.font = BLUE
            c.number_format = "#,##0.00"
    mk.cell(i, 9, f'=IF(AND(ISNUMBER(G{i}),ISNUMBER(H{i})),H{i}/G{i},"-")').number_format = PCT
    k = mk.cell(i, 10)
    k.fill = YFILL
    k.number_format = "#,##0.00"
    mk.cell(i, 11, f'=IF(AND(ISNUMBER(H{i}),ISNUMBER(J{i})),H{i}/J{i},"-")').number_format = PCT
    mk.cell(i, 12, f'=IF(ISNUMBER(K{i}),{S["rec"]}/K{i},"-")').number_format = X
n = 5 + len(papers) + 1
notes = [
    "Leitura: o pacote é o mesmo por R$ 1,00 de crédito (Raízen S.A. ou Energia, debênture ou CRA); o papel mais barato por R$ de crédito é a melhor compra.",
    "O PU PAR atual da ANBIMA não serve como denominador: os créditos foram fixados em 10/03/26 (cl. 2.2) e a acumulação posterior da ANBIMA não fecha com o indexador contratual.",
    "Preencher a coluna J com o valor por título do Anexo D (lista de créditos sujeitos) para obter o preço por R$ de crédito.",
    "Debêntures 12.431 (incentivadas): na parcela RESA recebem 'New RESA Instruments' a IPCA + 9% preservando o benefício fiscal (cl. 3.2 e 3.2.2.5).",
    "CRAs: o crédito sujeito é o lastro (CPR-F/debênture) contra a Raízen Energia; conferir no termo de securitização despesas do patrimônio separado e se a securitizadora repassa o pacote integral.",
]
for t in notes:
    mk.cell(n, 2, "• " + t)
    n += 1

# ---------------------------------------------------------------- Fundamentos
fd = wb.create_sheet("Fundamentos")
title(fd, "Fundamentos (RI Raízen, 2T26/27) e business plan (blowout mai/26 e out/26)", "R$ milhões, salvo indicação")
fd.column_dimensions["B"].width = 52
heads = ["1T26", "2T26", "1T27", "2T27", "1S26/27"]
blocks = [
    ("Distribuição Brasil", [
        ("Volume (mi m³)", [6.735, 7.459, 7.178, 7.645, 14.823]),
        ("EBITDA ajustado", [959.3, 1356.7, 3540.8, 3618.3, 7159.1]),
        ("Margem EBITDA ajustada (R$/m³)", [142.4, 182.4, 493.3, 473.3, 483.0])]),
    ("Etanol, Açúcar e Bioenergia", [
        ("Cana moída (mil t)", [24509, 35126, 19684, 24578, 44262]),
        ("EBITDA ajustado", [814.4, 1807.5, 300.8, 754.3, 1055.1]),
        ("Preço médio açúcar próprio (R$/t)", [2587.6, 2450.9, 2010.5, 1853.9, 1921.3])]),
    ("Consolidado", [
        ("EBITDA ajustado", [1700.5, 3098.0, 3847.5, 4377.8, 8225.3]),
        ("Dívida bruta", [63060.7, 68611.7, 68971.7, 68870.6, 68870.6]),
        ("Caixa (inclui TVM)", [15737.7, 18617.5, 13992.7, 15406.3, 15406.3]),
        ("Dívida líquida", [49219.7, 53437.6, 56869.8, 55680.6, 55680.6]),
        ("Patrimônio líquido", [16830.4, 14418.6, -10603.2, -11537.4, -11537.4])]),
]
r = 4
for name, items in blocks:
    section(fd, r, name, 6)
    for j, h in enumerate(heads):
        fd.cell(r, 3 + j, h).font = HDR
    r += 1
    for lab, vals in items:
        fd.cell(r, 2, lab)
        for j, v in enumerate(vals):
            c = fd.cell(r, 3 + j, v)
            c.font = BLUE
            c.number_format = "#,##0.0"
        r += 1
    r += 1
section(fd, r, "Business plan (blowout mai/26): Raízen Combustíveis", 6); r += 1
bp = [("Ano-safra", ["26'27", "27'28", "28'29", "29'30", "30'31"]),
      ("EBITDA ajustado pré-IFRS 16", [5385, 6236, 7143, 8104, 9032]),
      ("Dívida líquida EoP", [25264, 25964, 25976, 25676, 25056]),
      ("DL/EBITDA (x)", [4.8, 4.2, 3.7, 3.2, 2.8])]
for lab, vals in bp:
    fd.cell(r, 2, lab)
    for j, v in enumerate(vals):
        c = fd.cell(r, 3 + j, v)
        c.font = BLUE if lab != "Ano-safra" else BOLD
    r += 1
r += 1
section(fd, r, "Business plan (blowout mai/26): Raízen Energia (inclui Argentina)", 6); r += 1
bp = [("Ano-safra", ["26'27", "27'28", "28'29", "29'30", "30'31"]),
      ("EBITDA ajustado pré-IFRS 16", [5767, 4304, 4383, 6412, 7805]),
      ("Capex de manutenção", [-5590, -4829, -5007, -5201, -5388]),
      ("Fluxo de caixa sustentável", [None, -47, -397, 996, 815]),
      ("Dívida líquida EoP", [12181, 7650, 10255, 11847, 12221])]
for lab, vals in bp:
    fd.cell(r, 2, lab)
    for j, v in enumerate(vals):
        c = fd.cell(r, 3 + j, v)
        c.font = BLUE if lab != "Ano-safra" else BOLD
    r += 1
r += 1
section(fd, r, "Atualização out/26 (consolidado ex-Argentina, ano-safra 26'27)", 6); r += 1
for lab, v in [("EBITDA ajustado 26'27E (R$ bi)", 13.1), ("Fluxo de caixa livre para a firma (R$ bi)", 7.3),
               ("Transação tributária: pagamento em caixa (R$ bi)", 2.5), ("Aporte Shell (R$ bi)", 3.5),
               ("Caixa final 26'27E (R$ bi)", 18.1)]:
    fd.cell(r, 2, lab)
    c = fd.cell(r, 3, v)
    c.font = BLUE
    r += 1

# ---------------------------------------------------------------- Pendencias
pd = wb.create_sheet("Pendencias")
title(pd, "Pendências e reconciliações")
pd.column_dimensions["B"].width = 4
pd.column_dimensions["C"].width = 150
items = [
    "Anexo D do plano (créditos por título na data do pedido): necessário para o preço por R$ de crédito de cada papel (aba Mercado) e para o mix de moedas.",
    "Anexos 3.2.1 e 3.2.2 (term sheets RSA/RESA): garantias, covenants, cash sweep e pré-pagamento obrigatório; podem mudar o preço dos títulos novos.",
    "Pool de créditos: sentença R$ 65,14 bi × Polo R$ 65,7 bi (provável diferença de câmbio na data-base).",
    "Face da dívida da Energia: Polo usa R$ 11,5 bi (sem juros desde o pedido); plano e blowout implicam ~R$ 13 bi no closing.",
    "Dívida líquida da Raízen S.A.: Polo implícita R$ 19,3 bi (fim de 2027) × Vision no closing (blowout ajustado pela margem de 26'27). Divisão do caixa na segregação (cl. 5.4) é o principal risco.",
    "Fato relevante de 23/11/26 (pré-pagamento de R$ 3 bi da RESA 2033): confirmar data de crédito dos títulos (closing antes de 31/03/27?) e a origem do caixa.",
    "Ações existentes e aumento de capital privado (out-nov/26, direito de preferência): se os minoritários subscreverem, a participação dos credores cai.",
    "CRAs: PU PAR e crédito do lastro; despesas e fundo de reserva do patrimônio separado.",
    "PIK da RESA: com PIK (premissa do blowout) a RESA vale ~37% da face a 39% a.a.; sem PIK, ~46% (próximo dos 47% da Polo). Monitorar a decisão da companhia.",
    "Cenário 'plano cai': construir a cascata de liquidação/RJ (etapa E8) para substituir o recovery provisório de 35%.",
    "Fatos relevantes de set-nov/26 não baixados: o servidor da CVM interrompeu as transferências. Tentar de novo ou receber os PDFs.",
]
for i, t in enumerate(items, start=4):
    pd.cell(i, 2, i - 3)
    pd.cell(i, 3, t).alignment = Alignment(wrap_text=True)

for wsx in wb.worksheets:
    wsx.sheet_view.showGridLines = False
wb.save(OUT)
print("ok", OUT)
