"""Vision Brazil - Aquisição de debêntures e CRAs secundários da Raízen | Opção A do Plano de RE.

Padrão: modelo "Aquisição CRI Itaú Proposta 2 v5" (Oncoclínicas). O arquivo é gerado a partir desse template
(fora do git): mantém Cover, Suporte, CDI, IPCA, TR e feriados e reconstrói a aba Model A para a Opção A da Raízen.

Uso:
    python3 build_raizen_pricing_model.py [--template <Aquisicao_CRI_Itau_Proposta_2_v5.xlsx>] [--out <saida.xlsx>]

Opção A, por R$ 1,00 de crédito sujeito (valor na data do pedido, 10/03/2026):
  - R$ 0,374 em debêntures RSA (Raízen S.A.), CDI + 2,75%, 50% em 31/03/2032 e 50% em 31/03/2034;
  - R$ 0,176 em instrumentos RESA (Raízen Energia): CDI + 1,25% ou, para debêntures incentivadas (Lei 12.431), IPCA + 9%;
    50% em 31/03/2033 e 50% em 31/03/2035; PIK opcional nos 3 primeiros anos (+2%); pré-pagamento de R$ 3 bi da série 2033;
  - R$ 0,45 em units da Raízen S.A. a R$ 0,25/ação.
A face dos títulos novos acumula juros desde o pedido (cl. 3.2.1.3). Juros semestrais em 31/03 e 30/09.
"""
import argparse
import os
from datetime import date

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.formula import DataTableFormula

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
TEMPLATE = os.path.join(ROOT, "referencias", "privado", "templates", "Aquisicao_CRI_Itau_Proposta_2_v5.xlsx")
OUT = os.path.join(HERE, "Aquisicao_Raizen_Opcao_A_v1.xlsx")

AN = "Arial Narrow"
F = Font(name=AN, size=11)
FB = Font(name=AN, size=11, bold=True)
FI = Font(name=AN, size=11, italic=True)
FBLUE = Font(name=AN, size=11, color="FF0000FF")
FBLUEB = Font(name=AN, size=11, bold=True, color="FF0000FF")
FGREEN = Font(name=AN, size=11, color="FF00B050")
FT = Font(name=AN, size=12, bold=True)
FNOTE = Font(name=AN, size=10, italic=True, color="FF7F7F7F")
FRED = Font(name=AN, size=10, bold=True, color="FFC00000")
YFILL = PatternFill("solid", fgColor="FFFFFFCC")
NUM = '#,##0;\\(#,##0\\);"-"'
NUM2 = '#,##0.00;\\(#,##0.00\\);"-"'
PCT1, PCT2, PCT3 = "0.0%", "0.00%", "0.000%"
DATEF = "mm-dd-yy"
MMMYY = "[$-416]mmm\\-yy;@"
FER = "feriados!$A$3:$A$938"

NCOL = 104                      # nov/26 a jun/35
C0 = 7                          # coluna G
COLS = [CL(C0 + i) for i in range(NCOL)]
LAST = COLS[-1]
RNG = lambda r: f"$G${r}:${LAST}${r}"
RNGR = lambda r: f"G{r}:{LAST}{r}"

PAPERS = [  # papel, emissor/devedor, descrição, incentivada, PU PAR atual, PU indicativo, crédito total no Anexo D (R$)
    ("RAIZ13", "Raízen S.A.", "Debênture incentivada 3ª emissão 1ª série, IPCA + 6,4879% (set/34)", 1, 1101.320938, 631.354045, 958673055.24),
    ("RAIZ23", "Raízen S.A.", "Debênture incentivada 3ª emissão 2ª série, IPCA + 6,4794% (set/39)", 1, 1101.278379, 586.452762, 692287301.90),
    ("RAIZ14", "Raízen S.A.", "Debênture 4ª emissão, DI + 1,30% (jul/30)", 0, 1022.539537, 631.498731, 868635172.63),
    ("RAIZ12", "Raízen S.A.", "Debênture 2ª emissão, DI + 0,83%", 0, None, None, 1081109790.73),
    ("RESA14", "Raízen Energia", "Debênture incentivada 4ª emissão, IPCA + 3,5390% (nov/29)", 1, 1439.259274, 799.743701, 1294692452.80),
    ("RESA15", "Raízen Energia", "Debênture incentivada 5ª emissão, IPCA + 5,80% (jun/30)", 1, 1424.198058, 747.276721, 241287186.67),
    ("RESA17", "Raízen Energia", "Debênture incentivada, IPCA + 5,9219% (mar/29)", 1, 1252.919167, 712.168912, 961798942.95),
    ("RESA27", "Raízen Energia", "Debênture incentivada, IPCA + 5,9645% (mar/32)", 1, 1253.415070, 678.279170, 536888542.23),
    ("CRA019000GT", "Raízen Energia (Opea)", "CRA VI, IPCA + 4,04%", 0, None, 789.68969369, 905715403.49),
    ("CRA019003V2", "Raízen Energia (True)", "CRA VII 1ª série, 100% DI (jul/29)", 0, None, 587.53996555, 232762892.92),
    ("CRA019003V3", "Raízen Energia (True)", "CRA VII 2ª série, IPCA + 3,602% (jul/29)", 0, None, 808.34357848, 1153262672.56),
    ("CRA020001P7", "Raízen Energia (True)", "CRA VIII 1ª série, IPCA + 5,40% (jun/27)", 0, None, 747.59787282, 501203718.45),
    ("CRA020001P8", "Raízen Energia (True)", "CRA VIII 2ª série, IPCA + 5,80% (jun/30)", 0, None, 798.55179075, 1036294576.25),
    ("CRA022008NB", "Raízen Energia (Opea)", "CRA IX 1ª série, IPCA + 6,5885% (ago/32)", 0, None, 653.99034785, 1282945117.90),
    ("CRA022008ND", "Raízen Energia (Opea)", "CRA IX 2ª série, IPCA + 6,7382% (ago/37)", 0, None, 671.18759754, 1138606159.36),
    ("CRA02300JR5", "Raízen Energia (Opea)", "CRA Doctor X 1ª série, IPCA + 6,0081% (out/30)", 0, None, None, 218430067.03),
    ("CRA02300JR6", "Raízen Energia (Opea)", "CRA Doctor X 2ª série (out/33)", 0, None, None, 301264360.68),
    ("CRA02300JR7", "Raízen Energia (Opea)", "CRA Doctor X 3ª série, pré 12,2874% (out/33)", 0, None, None, 567943999.36),
]


def build(template, out):
    wb = load_workbook(template)
    for n in ["Model A", "Model C", "Model D", "Model RJ", "Support >>>"]:
        if n in wb.sheetnames:
            del wb[n]
    for nm in list(wb.defined_names.keys()):
        del wb.defined_names[nm]

    cv = wb["Cover"]
    cv["C14"] = "Modelo Financeiro - Aquisição de debêntures e CRAs secundários | Raízen - Opção A"
    cv["C15"] = "São Paulo, Brazil | novembro de 2026"

    # ------------------------------------------------------------------------------------- Papéis (base ANBIMA)
    pp = wb.create_sheet("Papéis", 1)
    pp.sheet_view.showGridLines = False
    pp["B2"] = "Papéis da Raízen sujeitos ao Plano de RE | ANBIMA, nov/26"
    pp["B2"].font = FT
    pp["B3"] = ("Crédito por título = crédito total da emissão no Anexo D ÷ quantidade em circulação (preencher, ANBIMA/agente fiduciário). "
                "Sem a quantidade, o modelo usa o PU PAR atual como aproximação.")
    pp["B3"].font = FRED
    heads = ["Papel", "Emissor / devedor", "Descrição", "Incentivada 12.431 (0/1)", "PU PAR atual", "PU indicativo",
             "Crédito total no Anexo D (R$)", "Quantidade em circulação", "Crédito por título (Anexo D)", "Crédito usado", "Preço / crédito"]
    for j, h in enumerate(heads):
        c = pp.cell(5, 2 + j, h)
        c.font = FB
        c.alignment = Alignment(wrap_text=True)
    pp.row_dimensions[5].height = 45
    for j, w in enumerate([14, 22, 52, 11, 12, 12, 17, 13, 13, 12, 10]):
        pp.column_dimensions[CL(2 + j)].width = w
    for i, (p, em, desc, inc, par, ind, tot) in enumerate(PAPERS, start=6):
        for j, v in enumerate([p, em, desc, inc, par, ind, tot]):
            c = pp.cell(i, 2 + j, v)
            c.font = FBLUE if j >= 3 else F
            if j >= 4:
                c.number_format = NUM2 if j < 6 else NUM
        q = pp.cell(i, 9)
        q.fill, q.font, q.number_format = YFILL, FBLUE, "#,##0"
        pp.cell(i, 10, f'=IF(AND(ISNUMBER(H{i}),ISNUMBER(I{i}),I{i}>0),H{i}/I{i},"")').number_format = NUM2
        pp.cell(i, 11, f'=IF(ISNUMBER(J{i}),J{i},IF(ISNUMBER(F{i}),F{i},""))').number_format = NUM2
        pp.cell(i, 12, f'=IFERROR(G{i}/K{i},"-")').number_format = PCT1
    n = 6 + len(PAPERS)
    pp.cell(n, 2, "Total dos títulos de mercado de capitais locais listados").font = FB
    pp.cell(n, 8, f"=SUM(H6:H{n-1})").number_format = NUM
    pp.cell(n + 1, 2, "Fonte: Plano de RE (05/06/2026), Anexo D, lista de créditos sujeitos (PTAX 03/06/26: USD 5,0409; EUR 5,8500); ANBIMA (PU), nov/26.").font = FNOTE
    last_p = 5 + len(PAPERS)

    # ------------------------------------------------------------------------------------- Model A
    ws = wb.create_sheet("Model A", 1)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    for col, w in (("A", 2.0), ("B", 50), ("C", 19.4), ("D", 18.8), ("E", 2.0), ("F", 46)):
        ws.column_dimensions[col].width = w
    for c in COLS:
        ws.column_dimensions[c].width = 12.8
    ws["B2"] = "Vision Brazil - Aquisição de debêntures secundárias | Raízen - Opção A do Plano de RE"
    ws["B2"].font = FT

    def put(cell, v, font=F, fmt=None, fill=None):
        c = ws[cell]
        c.value = v
        c.font = font
        if fmt:
            c.number_format = fmt
        if fill:
            c.fill = fill
        return c

    def inp(r, label, unit, v, fmt=None, blue=True, note=None):
        put(f"B{r}", label)
        put(f"C{r}", unit, FI)
        put(f"D{r}", v, FBLUE if blue else F, fmt)
        if note:
            put(f"E{r}", None)
            ws[f"B{r}"].comment = None

    def sec(r, label, col="B"):
        if col == "B":
            put(f"A{r}", "x")
        put(f"{col}{r}", label, FB)

    # ---------------- cabeçalho temporal (linhas 1-3)
    for i, c in enumerate(COLS):
        put(f"{c}1", f"=YEAR({c}2)", FI)
        if i == 0:
            put(f"{c}2", "=$D$48", F, "mmm-yy")
            put(f"{c}3", 0, FB, '"Mês "0')
        else:
            p = COLS[i - 1]
            put(f"{c}2", f"=WORKDAY(EOMONTH({p}2,1),-1,{FER})", F, "mmm-yy")
            put(f"{c}3", f"=+{p}3+1", FB, '"Mês "0')

    # ---------------- inputs do ativo
    sec(5, "Inputs do ativo")
    inp(6, "Papel", "ticker / código", "RAIZ13")
    pv = lambda k: f"=VLOOKUP($D$6,'Papéis'!$B$6:$L${last_p},{k},0)"
    put("B7", "Emissor / devedor"); put("C7", "texto", FI); put("D7", pv(2), FGREEN)
    put("B8", "Debênture incentivada (Lei 12.431)"); put("C8", "(0/1)", FI); put("D8", pv(4), FGREEN, "0")
    put("B9", "PU PAR atual (ANBIMA)"); put("C9", "BRL", FI); put("D9", pv(5), FGREEN, NUM2)
    put("B10", "PU indicativo (ANBIMA)"); put("C10", "BRL", FI); put("D10", pv(6), FGREEN, NUM2)
    put("B11", "Crédito sujeito por título na data do pedido (Anexo D)"); put("C11", "BRL", FI); put("D11", pv(10), FGREEN, NUM2)
    inp(12, "Data do pedido de RE", "data", date(2026, 3, 10), DATEF)
    put("B13", "Preço indicativo / crédito"); put("C13", "%", FI); put("D13", "=D10/D11", F, PCT1)

    # ---------------- inputs da RE - Opção A
    sec(15, "Inputs da RE - Opção A")
    inp(16, "Títulos RSA (Raízen S.A.) por R$ 1,00 de crédito", "%", 0.374, PCT1)
    inp(17, "RSA: correção", "CDI+ % a.a.", 0.0275, PCT3)
    inp(18, "RSA 1ª série (50%): vencimento", "data", date(2032, 3, 31), DATEF)
    inp(19, "RSA 2ª série (50%): vencimento", "data", date(2034, 3, 31), DATEF)
    inp(20, "Títulos RESA (Raízen Energia) por R$ 1,00 de crédito", "%", 0.176, PCT1)
    put("B21", "RESA: índice de correção"); put("C21", "CDI / IPCA", FI); put("D21", '=IF($D$8=1,"IPCA","CDI")')
    inp(22, "RESA: correção se CDI (Debêntures RESA)", "CDI+ % a.a.", 0.0125, PCT3)
    inp(23, "RESA: correção se IPCA (Novos Instrumentos RESA, incentivadas)", "IPCA+ % a.a.", 0.09, PCT3)
    inp(24, "RESA 1ª série (50%): vencimento", "data", date(2033, 3, 31), DATEF)
    inp(25, "RESA 2ª série (50%): vencimento", "data", date(2035, 3, 31), DATEF)
    inp(26, "RESA: capitalização de juros (PIK)", "(0/1)", 1, "0")
    put("B27", "RESA: PIK até (3º aniversário do closing)"); put("C27", "data", FI); put("D27", "=EDATE($D$49,36)", F, DATEF)
    inp(28, "RESA: prêmio do PIK", "% a.a.", 0.02, PCT2)
    inp(29, "RESA 1ª série: pré-pagamento ao par (R$ 3 bi ÷ R$ 6,3 bi)", "% do saldo", 0.4746, PCT1)
    put("B30", "RESA 1ª série: data do pré-pagamento"); put("C30", "data", FI); put("D30", "=$D$49", F, DATEF)
    inp(31, "RESA: % do principal pago nos vencimentos (100% = contratual)", "%", 1.0, PCT1)
    inp(32, "Units Raízen S.A. por R$ 1,00 de crédito", "%", 0.45, PCT1)
    inp(33, "Preço de emissão das units", "R$/ação", 0.25, NUM2)
    put("B34", "Ações recebidas por R$ 1,00 de crédito"); put("C34", "#", FI); put("D34", "=D32/D33", F, NUM2)
    inp(35, "Preço por ação na venda (Fin model v1: equity ÷ ações, base)", "R$/ação", 0.1166, "#,##0.0000")
    put("B36", "Upside / Downside vs. emissão"); put("C36", "%", FI); put("D36", "=D35/D33-1", F, PCT1)
    put("B37", "Data de venda das ações (fim do lock-up de 12 meses)"); put("C37", "data", FI); put("D37", "=EDATE($D$49,12)", F, DATEF)
    inp(38, "CDI médio entre o pedido e o closing", "% a.a.", 0.142, PCT1)
    inp(39, "IPCA acumulado entre o pedido e o closing", "%", 0.040, PCT1)
    put("B40", "Fator de acúmulo da face RSA (pedido → closing)"); put("C40", "x", FI)
    put("D40", "=((1+$D$38)*(1+$D$17))^YEARFRAC($D$12,$D$49,1)", F, "0.0000")
    put("B41", "Fator de acúmulo da face RESA (pedido → closing)"); put("C41", "x", FI)
    put("D41", '=IF($D$21="IPCA",(1+$D$39)*(1+$D$23)^YEARFRAC($D$12,$D$49,1),((1+$D$38)*(1+$D$22))^YEARFRAC($D$12,$D$49,1))', F, "0.0000")
    put("B43", "Cash sweep RSA (% do saldo) | Fin model v1, cenário base")
    put("C43", "data", FI)
    for r, (dd, v) in zip((44, 45, 46), [(date(2028, 3, 31), 0.1441), (date(2029, 3, 31), 0.0063), (date(2030, 3, 31), 0.0)]):
        put(f"B{r}", r - 43)
        put(f"C{r}", dd, FI, MMMYY)
        put(f"D{r}", v, FBLUE, PCT1)

    # ---------------- inputs de aquisição
    sec(47, "Inputs de aquisição")
    inp(48, "Data de aquisição", "data", date(2026, 11, 30), DATEF)
    inp(49, "Data de closing (emissão dos títulos novos e das units)", "data", date(2027, 3, 31), DATEF)
    inp(50, "Aquisição em % do crédito", "%", 0.5733, PCT1)
    inp(51, "Data de saída", "data", date(2029, 3, 31), DATEF)
    put("B52", "Data de saída (dia útil)"); put("C52", "data", FI); put("D52", f"=WORKDAY(EOMONTH(D51,0),-1,{FER})", F, DATEF)
    inp(53, "Retorno do comprador na saída: títulos RSA", "CDI+ % a.a.", 0.02, PCT1)
    inp(54, "Retorno do comprador na saída: títulos RESA (nominal)", "% a.a.", 0.39, PCT1)
    inp(55, "Quantidade de aquisição", "#", 1000, "#,##0")
    inp(56, "Considerar venda do ativo na saída", "(0/1)", 1, "#,##0")
    put("B57", "Taxa de desconto do comprador RSA (nominal)"); put("C57", "% a.a.", FI)
    put("D57", f'=(1+IFERROR(AVERAGEIFS({RNG(7)},{RNG(2)},">"&$D$52),$G$7))*(1+$D$53)-1', F, PCT1)
    put("B58", "Saída em % do crédito (implícita)"); put("C58", "%", FI); put("D58", "=IFERROR(($G$127+$G$128)/($D$55*$D$11),0)", F, PCT1)
    put("B59", "Valor de aquisição"); put("C59", "R$", FI); put("D59", "=$D$50*$D$11*$D$55", F, NUM)
    put("B60", "Preço de aquisição por título"); put("C60", "R$", FI); put("D60", "=$D$50*$D$11", F, NUM2)
    put("B61", "Memo: aquisição em % do PU PAR atual"); put("C61", "%", FI); put("D61", "=IFERROR(D60/D9,0)", F, PCT1)

    # ---------------- suporte de correção (F/G..)
    R = {}

    def row(r, key, label, fn, fmt=NUM, bold=False, first=None):
        R[key] = r
        put(f"F{r}", label, FB if bold else F)
        for i, c in enumerate(COLS):
            p = COLS[i - 1] if i else None
            v = first if (i == 0 and first is not None) else fn(c, p, i)
            put(f"{c}{r}", v, FB if bold else F, fmt)

    sec(5, "Suporte de correção", "F")
    row(6, "du", "Dias úteis", lambda c, p, i: f"=NETWORKDAYS({p}$2,{c}$2,{FER})", "#,##0;\\(#,##0\\)", first=0)
    ws["G6"].font = FBLUE
    row(7, "cdi", "CDI (a.a.)", lambda c, p, i: f"=VLOOKUP({c}$2,CDI!$B:$H,6,1)", PCT1)
    row(8, "ipca", "IPCA (a.a., inflação implícita)", lambda c, p, i: f"=VLOOKUP({c}$2,IPCA!$B:$I,6,1)", PCT1)
    row(9, "f_rsa", '=_xlfn.CONCAT("CDI+ ",TEXT($D$17,"0.000%")," (% do período) | RSA")',
        lambda c, p, i: f"=((1+$D$17)^({c}$6/252))*((1+{c}$7)^({c}$6/252))-1", PCT2)
    row(10, "f_resa", "Juros RESA (% do período): CDI + spread ou taxa real",
        lambda c, p, i: f'=IF($D$21="IPCA",(1+$D$23)^({c}$6/252)-1,((1+$D$22)^({c}$6/252))*((1+{c}$7)^({c}$6/252))-1)', PCT2)
    row(11, "f_ipca", "Atualização IPCA RESA (% do período)",
        lambda c, p, i: f'=IF($D$21="IPCA",(1+{c}$8)^({c}$6/252)-1,0)', PCT2)
    row(12, "f_pik", "Juros RESA capitalizados no PIK (% do período, + prêmio)",
        lambda c, p, i: f'=IF($D$21="IPCA",(1+$D$23+$D$28)^({c}$6/252)-1,((1+$D$22+$D$28)^({c}$6/252))*((1+{c}$7)^({c}$6/252))-1)', PCT2)
    row(13, "post", "Após o closing (flag)", lambda c, p, i: f"=IF({c}$2>$D$49,1,0)", "0")
    row(14, "pay", "Mês de pagamento de juros (mar/set)", lambda c, p, i: f"=IF(AND({c}$13=1,OR(MONTH({c}$2)=3,MONTH({c}$2)=9)),1,0)", "0")
    row(15, "pik", "Período de PIK RESA (flag)", lambda c, p, i: f"=IF(AND($D$26=1,{c}$13=1,{c}$2<=$D$27),1,0)", "0")
    row(16, "clos", "Mês do closing (flag)", lambda c, p, i: f"=IF(EOMONTH({c}$2,0)=EOMONTH($D$49,0),1,0)", "0")
    put("F17", "Crédito sujeito detido (R$)", FB)
    for i, c in enumerate(COLS):
        put(f"{c}17", f"=IF(EOMONTH({c}$2,0)<EOMONTH($D$49,0),$D$55*$D$11,0)", F, NUM)

    # ---------------- séries de títulos
    def series(r0, name, share, acc, mat, resa, sweep=False, prepay=False):
        """Bloco de 14 linhas: principal (BoP..EoP) e juros acumulados (BoP..EoP)."""
        put(f"F{r0}", name, FB)
        rb, re_, ri, rk, rpp, ram, rwo, ree = range(r0 + 1, r0 + 9)
        jb, jp, jpay, je = range(r0 + 9, r0 + 13)
        labels = {rb: (f"{name} BoP", True), re_: ("(+) Emissão no closing", False), ri: ("(+) Atualização IPCA", False),
                  rk: ("(+) Juros capitalizados (PIK)", False), rpp: ("(-) Pré-pagamento / cash sweep (ao par)", False),
                  ram: ("(-) Amortização no vencimento", False), rwo: ("(-) Principal não pago no vencimento (baixa)", False),
                  ree: (f"{name} EoP", True), jb: ("Juros acumulados BoP", True), jp: ("(+) Juros do período", False),
                  jpay: ("(-) Pagamento de juros", False), je: ("Juros acumulados EoP", True)}
        for rr, (lab, b) in labels.items():
            put(f"F{rr}", lab, FB if b else F)
        for i, c in enumerate(COLS):
            p = COLS[i - 1] if i else None
            put(f"{c}{rb}", 0 if i == 0 else f"={p}{ree}", FBLUEB if i == 0 else FB, NUM)
            put(f"{c}{re_}", f"=IF({c}$16=1,$D$55*$D$11*{share}*{acc},0)", F, NUM)
            put(f"{c}{ri}", f"=IF({c}$13=1,{c}{rb}*{c}$11,0)" if resa else "=0", F, NUM)
            put(f"{c}{rk}", f"=IF({c}$15=1,{c}{rb}*{c}$12,0)" if resa else "=0", F, NUM)
            base = f"({c}{rb}+{c}{re_}+{c}{ri}+{c}{rk})"
            if sweep:
                put(f"{c}{rpp}", f"=-{base}*IFERROR(VLOOKUP(EOMONTH({c}$2,0),$C$44:$D$46,2,0),0)", F, NUM)
            elif prepay:
                put(f"{c}{rpp}", f"=IF(EOMONTH({c}$2,0)=EOMONTH($D$30,0),-{base}*$D$29,0)", F, NUM)
            else:
                put(f"{c}{rpp}", "=0", F, NUM)
            payf = "$D$31" if resa else "1"
            put(f"{c}{ram}", f"=IF(EOMONTH({c}$2,0)=EOMONTH({mat},0),-({base}+{c}{rpp})*{payf},0)", F, NUM)
            put(f"{c}{rwo}", f"=IF(EOMONTH({c}$2,0)=EOMONTH({mat},0),-({base}+{c}{rpp})*(1-{payf}),0)" if resa else "=0", F, NUM)
            put(f"{c}{ree}", f"=SUM({c}{rb}:{c}{rwo})", FB, NUM)
            put(f"{c}{jb}", 0 if i == 0 else f"={p}{je}", FBLUEB if i == 0 else FB, NUM)
            rate = f"{c}$10" if resa else f"{c}$9"
            pikcond = f"{c}$15=0" if resa else "TRUE"
            put(f"{c}{jp}", f"=IF(AND({c}$13=1,{pikcond}),({c}{rb}+{c}{ri})*{rate},0)", F, NUM)
            put(f"{c}{jpay}", f"=IF(OR({c}$14=1,EOMONTH({c}$2,0)=EOMONTH({mat},0)),-({c}{jb}+{c}{jp}),0)", F, NUM)
            put(f"{c}{je}", f"=SUM({c}{jb}:{c}{jpay})", FB, NUM)
        return {"pp": rpp, "am": ram, "jpay": jpay, "eop": ree, "je": je}

    S1 = series(19, "RSA 1ª série (2032)", "$D$16*0.5", "$D$40", "$D$18", False, sweep=True)
    S2 = series(33, "RSA 2ª série (2034)", "$D$16*0.5", "$D$40", "$D$19", False, sweep=True)
    S3 = series(47, "RESA 1ª série (2033)", "$D$20*0.5", "$D$41", "$D$24", True, prepay=True)
    S4 = series(61, "RESA 2ª série (2035)", "$D$20*0.5", "$D$41", "$D$25", True)

    # ---------------- units
    put("F75", "Units Raízen S.A.", FB)
    put("F76", "Balanço de ações BoP (#)", FB)
    put("F77", "(+) Ações recebidas no closing", F)
    put("F78", "(-) Venda das ações", F)
    put("F79", "Balanço de ações EoP (#)", FB)
    put("F80", "Valor recebido pela venda das ações (R$)", F)
    for i, c in enumerate(COLS):
        p = COLS[i - 1] if i else None
        put(f"{c}76", 0 if i == 0 else f"={p}79", FBLUEB if i == 0 else FB, NUM)
        put(f"{c}77", f"=IF({c}$16=1,$D$55*$D$11*$D$34,0)", F, NUM)
        put(f"{c}78", f"=IF(EOMONTH({c}$2,0)=EOMONTH($D$37,0),-({c}76+{c}77),0)", F, NUM)
        put(f"{c}79", f"=SUM({c}76:{c}78)", FB, NUM)
        put(f"{c}80", f"=-{c}78*$D$35", F, NUM)

    # ---------------- fluxo total do pacote (sem saída)
    put("F82", "Fluxo total do pacote ao credor (sem saída)", FB)
    put("F83", "Fluxo RSA (juros + amortizações + pré-pagamentos)", F)
    put("F84", "Fluxo RESA (juros + amortizações + pré-pagamentos)", F)
    put("F85", "Venda das ações", F)
    put("F86", "Fluxo total do pacote", FB)
    for c in COLS:
        put(f"{c}83", f"=-({c}{S1['pp']}+{c}{S1['am']}+{c}{S1['jpay']}+{c}{S2['pp']}+{c}{S2['am']}+{c}{S2['jpay']})", F, NUM)
        put(f"{c}84", f"=-({c}{S3['pp']}+{c}{S3['am']}+{c}{S3['jpay']}+{c}{S4['pp']}+{c}{S4['am']}+{c}{S4['jpay']})", F, NUM)
        put(f"{c}85", f"={c}80", F, NUM)
        put(f"{c}86", f"=SUM({c}83:{c}85)", FB, NUM)

    # ---------------- fluxo de aquisição - Vision (com saída)
    sec(88, "Fluxo de aquisição - Vision", "F")
    put("F89", "(-) Aquisição", F)
    put("F90", "(+) Fluxo recebido até a saída", F)
    put("F91", "(+) Valor de saída dos títulos (retorno do comprador)", F)
    put("F92", "(+) Valor de saída das ações ainda não vendidas", F)
    put("F93", "Fluxo de investimento", FB)
    put("F94", "NPV", FI)
    for i, c in enumerate(COLS):
        put(f"{c}89", f"=IF({c}$3=0,-$D$59,0)", F, NUM)
        put(f"{c}90", f"=IF(AND({c}$3>0,{c}$2<=$D$52),{c}86,0)", F, NUM)
        put(f"{c}91", f"=IF(AND({c}$2=$D$52,$D$56=1),$G$127,0)", F, NUM)
        put(f"{c}92", f"=IF(AND({c}$2=$D$52,$D$56=1),$G$128,0)", F, NUM)
        put(f"{c}93", f"=SUM({c}89:{c}92)", FB, NUM)
        put(f"{c}94", f"=IF({c}93<0,0,{c}93/((1+{c}$7)^(1/12))^{c}$3)", FI, NUM)
    put("G95", "Com saída", FI); put("H95", "Sem saída", FI); put("I95", "Diferença", FI)
    put("F96", "TIR (% a.a.)", FB)
    put("G96", f"=XIRR({RNGR(93)},{RNGR(2)})", FB, PCT1)
    put("H96", "=G136", FB, PCT1)
    put("I96", "=G96-H96", F, PCT2)
    put("F97", "MOIC", FB)
    put("G97", f"=SUMIF({RNGR(93)},\">0\")/-SUMIF({RNGR(93)},\"<0\")", FB, '0.00"x"')
    put("H97", f"=SUMIF({RNGR(135)},\">0\")/-SUMIF({RNGR(135)},\"<0\")", FB, '0.00"x"')
    put("F98", "Duration", FB)
    put("G98", f"=IFERROR(SUMPRODUCT({RNGR(94)},{RNGR(3)})/SUM({RNGR(94)})/12,0)", FB, '0.00\\ "anos"')
    put("F99", "CDI médio no período", F)
    put("G99", f'=AVERAGEIFS({RNG(7)},{RNG(2)},">"&$D$48,{RNG(2)},"<="&$D$52)', F, PCT1)
    put("H99", f'=AVERAGEIFS({RNG(7)},{RNG(2)},">"&$D$48,{RNG(2)},"<="&$D$25)', F, PCT1)
    put("F100", "Spread CDI", FB)
    put("G100", "=(1+G96)/(1+G99)-1", FB, '"CDI+"\\ 0.0%')
    put("H100", "=(1+H96)/(1+H99)-1", FB, '"CDI+"\\ 0.0%')
    put("F101", "IPCA médio no período", F)
    put("G101", f'=AVERAGEIFS({RNG(8)},{RNG(2)},">"&$D$48,{RNG(2)},"<="&$D$52)', F, PCT1)
    put("H101", f'=AVERAGEIFS({RNG(8)},{RNG(2)},">"&$D$48,{RNG(2)},"<="&$D$25)', F, PCT1)
    put("F102", "Spread IPCA", FB)
    put("G102", "=(1+G96)/(1+G101)-1", FB, '"IPCA+"\\ 0.0%')
    put("H102", "=(1+H96)/(1+H101)-1", FB, '"IPCA+"\\ 0.0%')
    put("F103", "Recovery no closing às taxas exigidas (RSA: CDI + spread, teto no par; RESA: taxa nominal; ações: preço) | % do crédito", F)

    # ---------------- sensibilidades (tabelas de dados do Excel)
    def table(r0, title, top_label, left_label, out_cell, row_vals, col_vals, r1, r2, row_fmt, col_fmt, out_fmt=PCT1):
        put(f"H{r0}", title, FB)
        put(f"I{r0+1}", top_label, FB)
        put(f"H{r0+2}", f"={out_cell}", F, out_fmt)
        for j, v in enumerate(row_vals):
            put(f"{CL(9 + j)}{r0+2}", v, FB, row_fmt)
        put(f"G{r0+3}", left_label, FB)
        for k, v in enumerate(col_vals):
            put(f"H{r0+3+k}", v, FB, col_fmt)
        ref = f"I{r0+3}:{CL(8 + len(row_vals))}{r0+2+len(col_vals)}"
        ws[f"I{r0+3}"] = DataTableFormula(ref=ref, dt2D=True, dtr=True, r1=r1, r2=r2, ca=True)
        for k in range(len(col_vals)):
            for j in range(len(row_vals)):
                ws[f"{CL(9 + j)}{r0+3+k}"].number_format = out_fmt
                ws[f"{CL(9 + j)}{r0+3+k}"].font = F

    yields = [0.25, 0.30, 0.35, 0.39, 0.45, 0.50, 0.55]
    exits = [date(2027, 9, 30), date(2028, 3, 31), date(2028, 9, 30), date(2029, 3, 31), date(2029, 9, 30), date(2030, 3, 31), date(2031, 3, 31)]
    prices = [0.45, 0.50, 0.54, 0.5733, 0.60, 0.65, 0.70]
    share_px = [0.05, 0.08, 0.1166, 0.15, 0.20, 0.25, 0.30]
    resa_pay = [0.0, 0.25, 0.40, 0.60, 0.80, 1.0]
    # linha 103: recovery (VP sem saída ao CDI + 2%)
    dts = RNGR(2)
    put("H103", f'=(1+AVERAGEIFS({RNG(7)},{RNG(2)},">"&$D$49))*(1+$D$53)-1', F, PCT1)
    put("I103", "← taxa RSA no closing", FI)
    put("G103", (f"=(MIN(SUMPRODUCT({RNGR(83)}*({dts}>$D$49)*(1+$H$103)^(-({dts}-$D$49)/365)),$D$55*$D$11*$D$16*$D$40)"
                 f"+SUMPRODUCT({RNGR(84)}*({dts}>$D$49)*(1+$D$54)^(-({dts}-$D$49)/365))"
                 f"+$D$55*$D$11*$D$20*0.5*$D$41*$D$29+$D$55*$D$11*$D$34*$D$35)/($D$55*$D$11)"), FB, PCT1)
    table(105, "Sensibilidade de retorno (% a.a.) - Data de saída na célula D51", "Aquisição em % do crédito",
          "Retorno do comprador RESA na saída (a.a.)", "$G$96", prices, yields, "D50", "D54", PCT1, PCT1)
    # bloco de saída (linhas 120-130) antes das demais tabelas
    sec(119, "Valor de saída - pelo retorno do comprador", "F")
    put("F120", "Fluxo RSA após a saída (R$)", F)
    put("F121", "Fator de desconto do comprador RSA", F)
    put("F122", "Fluxo RESA após a saída (R$)", F)
    put("F123", "Fator de desconto do comprador RESA", F)
    put("F124", "VP do fluxo RSA (R$)", F)
    put("F125", "VP do fluxo RESA (R$)", F)
    for c in COLS:
        put(f"{c}120", f"=IF({c}$2>$D$52,{c}83,0)", F, NUM)
        put(f"{c}121", f"=IF({c}$2>$D$52,(1+$D$57)^(-({c}$2-$D$52)/365),0)", F, "0.0000")
        put(f"{c}122", f"=IF({c}$2>$D$52,{c}84,0)", F, NUM)
        put(f"{c}123", f"=IF({c}$2>$D$52,(1+$D$54)^(-({c}$2-$D$52)/365),0)", F, "0.0000")
        put(f"{c}124", f"={c}120*{c}121", F, NUM)
        put(f"{c}125", f"={c}122*{c}123", F, NUM)
    put("F127", "Valor de saída dos títulos (R$)", FB)
    bal = "+".join(f"INDEX({RNGR(k)},MATCH($D$52,{RNGR(2)},0))" for k in (S1['eop'], S2['eop'], S1['je'], S2['je']))
    put("G127", f"=MIN(SUM({RNGR(124)}),{bal})+SUM({RNGR(125)})", FB, NUM)
    put("H127", "← RSA com teto no saldo (resgatável ao par sem prêmio)", FI)
    put("F128", "Valor de saída das ações não vendidas (R$)", FB)
    put("G128", f"=IF($D$37>$D$52,INDEX({RNGR(79)},MATCH($D$52,{RNGR(2)},0))*$D$35,0)", FB, NUM)
    put("F129", "Saída em % do crédito (implícita)", F)
    put("G129", "=$D$58", F, PCT1)
    put("F130", "Memo: preço implícito RSA / RESA na saída (% do saldo)", F)
    put("G130", f"=IFERROR(MIN(1,SUM({RNGR(124)})/(INDEX({RNGR(S1['eop'])},MATCH($D$52,{RNGR(2)},0))+INDEX({RNGR(S2['eop'])},MATCH($D$52,{RNGR(2)},0)))),0)", F, PCT1)
    put("H130", f"=IFERROR(SUM({RNGR(125)})/(INDEX({RNGR(S3['eop'])},MATCH($D$52,{RNGR(2)},0))+INDEX({RNGR(S4['eop'])},MATCH($D$52,{RNGR(2)},0))),0)", F, PCT1)

    sec(133, "Retorno Vision - manter até o vencimento", "F")
    put("F135", "Fluxo Vision - sem saída (R$)", F)
    for c in COLS:
        put(f"{c}135", f"={c}89+IF({c}$3>0,{c}86,0)", F, NUM)
    put("F136", "TIR (% a.a.) - até o vencimento", FB)
    put("G136", f"=XIRR({RNGR(135)},{RNGR(2)})", FB, PCT1)
    put("F137", "TIR saída (G96) - TIR até o vencimento", F)
    put("G137", "=G96-G136", F, PCT2)

    table(140, "Sensibilidade de retorno (% a.a.) - Aquisição em % do crédito na célula D50", "Data de saída",
          "Retorno do comprador RESA na saída (a.a.)", "$G$96", exits, yields, "D51", "D54", "mmm-yy", PCT1)
    table(152, "Sensibilidade da saída implícita (% do crédito)", "Data de saída",
          "Retorno do comprador RESA na saída (a.a.)", "$D$58", exits, yields, "D51", "D54", "mmm-yy", PCT1)
    table(164, "Sensibilidade de retorno até o vencimento (% a.a.)", "RESA: % do principal pago nos vencimentos",
          "Preço por ação na venda (R$)", "$G$136", resa_pay, share_px, "D31", "D35", PCT1, "#,##0.0000")

    put("B63", "Notas", FB)
    notes = [
        "1. Crédito por título = crédito total da emissão no Anexo D ÷ quantidade em circulação (aba Papéis). Sem a quantidade, usa o PU PAR atual.",
        "2. Títulos domésticos recebem instrumentos em BRL: RSA a CDI + 2,75%; RESA a IPCA + 9% (incentivadas) ou CDI + 1,25%.",
        "3. A face acumula juros do pedido ao closing (cl. 3.2.1.3). Juros semestrais em 31/03 e 30/09; RESA com PIK por 3 anos (+2%).",
        "4. Cash sweep RSA e preço por ação vêm do Fin model v1 (cenário base); o pré-pagamento de R$ 3 bi da RESA 2033 ocorre no closing.",
        "5. A saída valora os títulos pelo retorno exigido do comprador (RSA: CDI + spread; RESA: taxa nominal) e as ações pelo preço da linha 35.",
        "6. As tabelas de sensibilidade são tabelas de dados do Excel (Dados > Teste de hipóteses); recalcule com F9 se o cálculo estiver em 'Automático exceto tabelas'.",
        "7. Curvas CDI (03/09/2026) e IPCA (14/10/2026) herdadas do template: atualizar antes do comitê.",
    ]
    for k, t in enumerate(notes):
        put(f"B{64+k}", t, FNOTE)
    ws.freeze_panes = "G5"
    wb.calculation.fullCalcOnLoad = True
    order = ["Cover", "Model A", "Papéis", "Suporte", "CDI", "IPCA", "TR", "feriados"]
    wb._sheets = [wb[n] for n in order if n in wb.sheetnames] + [s for s in wb._sheets if s.title not in order]
    wb.active = 1
    wb.save(out)
    print("ok", out)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=TEMPLATE)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    if not os.path.exists(a.template):
        raise SystemExit(f"Template não encontrado: {a.template}")
    build(a.template, a.out)
