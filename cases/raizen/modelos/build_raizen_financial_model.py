"""Vision Brazil - Raízen financial model, no padrão dos modelos de Oncoclínicas (v4) e Alliança (v7).

Uso:
    python3 build_raizen_financial_model.py [--template <Allianca_financial_model_v7.xlsx>] [--out <saida.xlsx>]

O template (modelo Alliança v7, confidencial, fora do git) fornece as abas genéricas de mercado
(Macro, SELIC, Inflation IPCA, IPCA, T Bond, Feriados) e a formatação. As abas da companhia são reconstruídas:
Fin model, DCF, Capacidade de pagamento, Recovery, Support-->, WACC, DRE, BP e DFC.

Unidade: R$ milhões. Ano-safra (abril-março): 2027 = safra 26/27 (closing do plano em 31/03/2027).
Se o LibreOffice estiver instalado, o script recalcula os 4 cenários e grava os resultados na aba Recovery.
"""
import argparse
import csv
import os
import shutil
import subprocess
import tempfile
from datetime import date

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
CVM = os.path.join(HERE, "..", "dados", "raizen_cvm_dfp_itr.csv")
TEMPLATE = os.path.join(ROOT, "referencias", "privado", "templates", "Allianca_financial_model_v7.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Raizen_financial_model_v1.xlsx")

# ----------------------------------------------------------------------------------------------- estilo (template)
A = "Arial"
F = Font(name=A, size=11, color="FF000000")
FB = Font(name=A, size=11, bold=True, color="FF000000")
FI = Font(name=A, size=11, italic=True, color="FF000000")
FG = Font(name=A, size=11, italic=True, color="FF7F7F7F")
FBLUE = Font(name=A, size=11, color="FF0000FF")
FBLUEB = Font(name=A, size=11, bold=True, color="FF0000FF")
FGREEN = Font(name=A, size=11, color="FF008000")
FTITLE = Font(name=A, size=14, bold=True, color="FF000000")
FSEC = Font(name=A, size=11, bold=True, color="FFFFFFFF")
FNOTE = Font(name=A, size=10, color="FF404040")
FRED = Font(name=A, size=11, bold=True, color="FFC00000")
FILL_SEC = PatternFill("solid", fgColor="FF0C2842")
FILL_SUB = PatternFill("solid", fgColor="FFDCEBF7")
FILL_IN = PatternFill("solid", fgColor="FFFFFCCB")
NUM = '#,##0;\\(#,##0\\);\\-'
NUM1 = '#,##0.0;\\(#,##0.0\\);\\-'
NUM2 = '#,##0.00;\\(#,##0.00\\);\\-'
PCT = '0.0%;\\(0.0%\\);\\-'
PCT2 = '0.00%;\\(0.00%\\);\\-'
MULT = '0.0"x";\\(0.0"x"\\);\\-'
YA, YE = '0\\A', '0\\E'
DT = "dd/mm/yyyy"
thin = Side(style="thin", color="FF000000")

YEARS = list(range(2023, 2036))                     # E..Q
YC = {y: CL(5 + i) for i, y in enumerate(YEARS)}    # ano -> coluna no Fin model
HIST = [2023, 2024, 2025, 2026]
OPEN = 2027
PROJ = list(range(2028, 2036))
DC = {y: CL(5 + i) for i, y in enumerate(PROJ)}     # DCF / Capacidade / Recovery: E..L = 2028..2035


def mcol(y):          # coluna da aba Macro para o ano civil y (F = 2017)
    return CL(6 + (y - 2017))


def fy_macro(y):      # ano-safra y (abr/y-1 a mar/y) ~ ano civil y-1
    return mcol(y - 1)


# ----------------------------------------------------------------------------------------------- motor de linhas
class Sheet:
    """Planilha no padrão Vision: B rótulo, C unidade, D valor único/média, E.. anos. Duas passadas (linhas -> fórmulas)."""

    def __init__(self, ws, start_row, cols):
        self.ws, self.r0, self.cols = ws, start_row, cols
        self.spec, self.R = [], {}

    def sec(self, text):
        self.spec.append(("sec", text))

    def sub(self, text):
        self.spec.append(("sub", text))

    def blank(self):
        self.spec.append(("blank",))

    def note(self, text):
        self.spec.append(("note", text))

    def row(self, key, label, unit="", vals=None, d=None, fmt=NUM, style="line", vfont=None, dfont=None, dfmt=None, din=False, vin=None):
        """vals: dict ano->valor/fórmula ou função(ano)->valor; d: coluna D; vin: anos com célula de input (amarelo)."""
        self.spec.append(("row", key, label, unit, vals, d, fmt, style, vfont, dfont, dfmt, din, vin or ()))

    def __call__(self, key):
        return self.R[key]

    def layout(self):
        r, seen = self.r0, set()
        for it in self.spec:
            if it[0] == "row":
                assert it[1] not in seen, f"chave duplicada na aba {self.ws.title}: {it[1]}"
                seen.add(it[1])
                self.R[it[1]] = r
            r += 1
        return self

    def build(self):
        self.layout()
        ws, r = self.ws, self.r0
        for it in self.spec:
            k = it[0]
            if k == "sec":
                ws.cell(r, 1, "x").font = F
                c = ws.cell(r, 2, it[1])
                c.font, c.fill = FSEC, FILL_SEC
            elif k == "sub":
                c = ws.cell(r, 2, it[1])
                c.font, c.fill = FB, FILL_SUB
            elif k == "note":
                ws.cell(r, 2, it[1]).font = FNOTE
            elif k == "row":
                _, key, label, unit, vals, d, fmt, style, vfont, dfont, dfmt, din, vin = it
                lf = {"line": F, "bold": FB, "grey": FG, "ital": FI}[style]
                ws.cell(r, 2, label).font = lf
                if unit:
                    ws.cell(r, 3, unit).font = FG
                if d is not None:
                    dv = d() if callable(d) else d
                    c = ws.cell(r, 4, dv)
                    c.number_format = dfmt or fmt
                    c.font = dfont or (FBLUE if din else (FB if style == "bold" else F))
                    if din:
                        c.fill = FILL_IN
                if vals is not None:
                    for y, col in self.cols.items():
                        v = vals(y) if callable(vals) else vals.get(y)
                        if v is None:
                            continue
                        c = ws.cell(r, 4 + list(self.cols).index(y) + 1, v)
                        c.number_format = fmt
                        if y in vin:
                            c.font, c.fill = FBLUE, FILL_IN
                        elif vfont is not None:
                            c.font = vfont(y) if callable(vfont) else vfont
                        else:
                            c.font = {"bold": FB, "grey": FI, "ital": FI}.get(style, F)
            r += 1
        return self


def header(ws, title, sub, years, fmt_fn, row=3, col0=5, zoom=80):
    ws["B2"] = title
    ws["B2"].font = FTITLE
    ws["B3"] = sub
    ws["B3"].font = FI
    for i, y in enumerate(years):
        c = ws.cell(row, col0 + i, y)
        c.font = FB
        c.number_format = fmt_fn(y)
        c.border = Border(bottom=thin)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = zoom
    ws.column_dimensions["A"].width = 2.6
    ws.column_dimensions["B"].width = 62
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 14
    for i in range(len(years)):
        ws.column_dimensions[CL(col0 + i)].width = 11.5


# ----------------------------------------------------------------------------------------------- dados CVM
def load_cvm():
    d = {}
    for r in csv.DictReader(open(CVM, encoding="utf-8")):
        d[(r["demonstracao"], r["dt_ini"], r["dt_fim"], r["cd_conta"])] = float(r["valor_rs_mil"]) / 1000.0  # R$ mm
    rows = list(csv.DictReader(open(CVM, encoding="utf-8")))
    return d, rows


FLOW_PER = [("2022-04-01", "2023-03-31"), ("2023-04-01", "2024-03-31"), ("2024-04-01", "2025-03-31"),
            ("2025-04-01", "2026-03-31"), ("2026-04-01", "2026-09-30")]
BP_PER = ["2023-03-31", "2024-03-31", "2025-03-31", "2026-03-31", "2026-09-30"]


def build(template, scenario=2, snapshots=None):
    d, rows = load_cvm()
    wb = load_workbook(template)
    for n in ["Fin model", "DCF", "Capacidade de pagamento", "Support-->", "WACC", "DFC", "DRE", "BP", "Liquidez 2026-27"]:
        if n in wb.sheetnames:
            del wb[n]
    for nm in list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else []:
        del wb.defined_names[nm]

    # ------------------------------------------------------------------------------------------- Macro (estende até 2034)
    mc = wb["Macro"]
    mc["C2"] = "Raízen - Macro"
    for col in ("V", "W"):
        prev = CL(mc[col + "1"].column - 1)
        mc[f"{col}2"] = f"=EOMONTH({prev}2,12)"
        mc[f"{col}3"] = f"={prev}3+1"
        mc[f"{col}3"].font = FB
        for rr in (9, 10, 11, 13, 15, 16):
            mc[f"{col}{rr}"] = f"={prev}{rr}"
            mc[f"{col}{rr}"].number_format = mc[f"U{rr}"].number_format
        mc[f"{col}12"] = f"=VLOOKUP({col}2,IPCA!$B$10:$E$480,4)"
        mc[f"{col}14"] = f"=VLOOKUP({col}2,SELIC!$B$4:$E$280,4)/100"
        mc[f"{col}17"] = f"={col}14*120%"
        for rr in (12, 14, 17):
            mc[f"{col}{rr}"].number_format = "0.0%"
    mc["C20"] = "Curvas (SELIC, IPCA, T-Bond) herdadas do template com data-base 12/08/2026: atualizar antes do comitê."
    mc["C20"].font = FRED

    # ------------------------------------------------------------------------------------------- DRE / BP / DFC (CVM)
    def support_fin(name, title, per_labels, lines):
        ws = wb.create_sheet(name)
        ws["B2"], ws["B3"] = title, "Fonte: CVM, dados abertos (DFP/ITR consolidados), Raízen S.A. CNPJ 33.453.598/0001-23. R$ milhões."
        ws["B2"].font, ws["B3"].font = FB, FI
        ws.column_dimensions["A"].width = 2.6
        ws.column_dimensions["B"].width = 58
        for j, lab in enumerate(per_labels):
            c = ws.cell(5, 3 + j, lab)
            c.font, c.border = FB, Border(bottom=thin)
            c.alignment = Alignment(horizontal="right")
            ws.column_dimensions[CL(3 + j)].width = 13
        ws.cell(5, 2, "R$ milhões").font = FB
        pos = {}
        r = 6
        for key, label, getter in lines:
            if getter is None:
                c = ws.cell(r, 2, label)
                c.font = FB
                r += 1
                continue
            ws.cell(r, 2, label).font = FB if label == label.upper() or key.endswith("_t") else F
            for j in range(len(per_labels)):
                v = getter(j)
                if v is not None:
                    c = ws.cell(r, 3 + j, round(v, 3))
                    c.font, c.number_format = FBLUE, NUM1
            pos[key] = r
            r += 1
        ws.sheet_view.showGridLines = False
        return ws, pos

    def dre(cd):
        return lambda j: d.get(("DRE_con", FLOW_PER[j][0], FLOW_PER[j][1], cd))

    def bpv(demo, cd):
        return lambda j: d.get((demo, "", BP_PER[j], cd))

    def dfcv(keys, prefix):
        def g(j):
            ini, fim = FLOW_PER[j]
            tot, found = 0.0, False
            for rr in rows:
                if rr["demonstracao"] == "DFC_MI_con" and rr["dt_fim"] == fim and rr["dt_ini"] == ini and rr["cd_conta"].startswith(prefix):
                    if any(k in rr["ds_conta"].lower() for k in keys):
                        tot += float(rr["valor_rs_mil"]) / 1000.0
                        found = True
            return tot if found else None
        return g

    fl = ["2023A", "2024A", "2025A", "2026A", "1S27 (abr-set/26)"]
    wsd, PD = support_fin("DRE", "DRE consolidada (Raízen S.A.)", fl, [
        ("rec", "Receita líquida", dre("3.01")), ("cpv", "Custo dos produtos vendidos", dre("3.02")),
        ("lb", "Lucro bruto", dre("3.03")), ("dv", "Despesas com vendas", dre("3.04.01")),
        ("ga", "Despesas gerais e administrativas", dre("3.04.02")), ("ori", "Outras receitas operacionais", dre("3.04.04")),
        ("ode", "Outras despesas operacionais (impairments e baixas)", dre("3.04.05")), ("eq", "Resultado de equivalência patrimonial", dre("3.04.06")),
        ("ebit", "EBIT (resultado antes do financeiro e tributos)", dre("3.05")), ("rfi", "Receitas financeiras", dre("3.06.01")),
        ("rfd", "Despesas financeiras", dre("3.06.02")), ("rf", "Resultado financeiro", dre("3.06")),
        ("ebt", "Resultado antes dos tributos", dre("3.07")), ("ir", "IR/CS", dre("3.08")),
        ("llc", "Lucro (prejuízo) das operações continuadas", dre("3.09")), ("disc", "Operações descontinuadas", dre("3.10")),
        ("ll", "Lucro (prejuízo) líquido", dre("3.11")),
        ("da", "Depreciação e amortização (DFC)", dfcv(["depreciação e amortização"], "6.01.01")),
        ("lease", "Arrendamentos pagos, principal + juros (DFC)", dfcv(["arrendamento"], "6.03")),
    ])
    wsb, PB = support_fin("BP", "Balanço patrimonial consolidado (Raízen S.A.)", ["mar/23", "mar/24", "mar/25", "mar/26", "set/26"], [
        ("at", "Total do ativo", bpv("BPA_con", "1")), ("ac", "Ativo circulante", bpv("BPA_con", "1.01")),
        ("cx", "Caixa e equivalentes de caixa", bpv("BPA_con", "1.01.01")), ("cxr", "Caixa restrito", bpv("BPA_con", "1.01.08.03.01")),
        ("cr", "Contas a receber", bpv("BPA_con", "1.01.03")), ("est", "Estoques", bpv("BPA_con", "1.01.04")),
        ("bio", "Ativos biológicos", bpv("BPA_con", "1.01.05")), ("tr", "Tributos a recuperar (CP)", bpv("BPA_con", "1.01.06")),
        ("dva", "Derivativos (CP)", bpv("BPA_con", "1.01.08.03.02")), ("anc", "Ativo não circulante", bpv("BPA_con", "1.02")),
        ("trl", "Tributos a recuperar (LP)", bpv("BPA_con", "1.02.01.10.03")), ("dta", "IR/CS diferido ativo", bpv("BPA_con", "1.02.01.07")),
        ("dval", "Derivativos (LP)", bpv("BPA_con", "1.02.01.10.04")), ("hfs", "Ativos mantidos para venda", bpv("BPA_con", "1.02.01.10.01")),
        ("inv", "Investimentos", bpv("BPA_con", "1.02.02")), ("imo", "Imobilizado", bpv("BPA_con", "1.02.03")),
        ("int", "Intangível", bpv("BPA_con", "1.02.04")),
        ("pt", "Total do passivo e patrimônio líquido", bpv("BPP_con", "2")), ("pc", "Passivo circulante", bpv("BPP_con", "2.01")),
        ("forn", "Fornecedores (inclui convênios / risco sacado)", bpv("BPP_con", "2.01.02")),
        ("ecp", "Empréstimos e financiamentos (CP)", bpv("BPP_con", "2.01.04")), ("dvp", "Derivativos (CP)", bpv("BPP_con", "2.01.05.02.04")),
        ("oob", "Outras obrigações (CP)", bpv("BPP_con", "2.01.05")), ("pnc", "Passivo não circulante", bpv("BPP_con", "2.02")),
        ("elp", "Empréstimos e financiamentos (LP)", bpv("BPP_con", "2.02.01")), ("prov", "Provisões (LP)", bpv("BPP_con", "2.02.04")),
        ("pl", "Patrimônio líquido consolidado", bpv("BPP_con", "2.03")), ("cap", "Capital social realizado", bpv("BPP_con", "2.03.01")),
    ])
    wsf, PF_ = support_fin("DFC", "Fluxo de caixa consolidado (Raízen S.A.)", fl, [
        ("cfo", "Fluxo de caixa das atividades operacionais", dfcv(["caixa líquido atividades operacionais"], "6.01")),
        ("forn", "   Fornecedores", dfcv(["fornecedores"], "6.01.02.08")),
        ("conv", "   Convênios com fornecedores (risco sacado)", dfcv(["convênios", "fornecedores - conv"], "6.01.02.09")),
        ("adc", "   Adiantamentos de clientes", dfcv(["adiantamentos de clientes", "adiantamento de clientes"], "6.01.02")),
        ("cfi", "Fluxo de caixa das atividades de investimento", dfcv(["caixa líquido atividades de investimento"], "6.02")),
        ("capex", "   Imobilizado e intangível", dfcv(["aquisição de ativos imobilizado"], "6.02")),
        ("plant", "   Ativos biológicos (plantio)", dfcv(["adições aos ativos biol"], "6.02")),
        ("cff", "Fluxo de caixa das atividades de financiamento", dfcv(["caixa líquido atividades de financiamento"], "6.03")),
        ("jur", "   Juros pagos (empréstimos)", dfcv(["juros pagos sobre empréstimos", "pagamentos de juros sobre empréstimos"], "6.03")),
        ("arr", "   Arrendamentos (principal + juros)", dfcv(["arrendamento"], "6.03")),
    ])

    # ------------------------------------------------------------------------------------------- Support-->
    sp = wb.create_sheet("Support-->")
    sp["B2"] = "Raízen - dados de suporte (blowout, RI, sentença, anexos do plano)"
    sp["B2"].font = FB
    sp["B3"] = "R$ milhões. Fontes na coluna D. Anos-safra (abr-mar) nas colunas E-M = 2027-2035."
    sp["B3"].font = FI
    sp.sheet_view.showGridLines = False
    sp.column_dimensions["A"].width = 3
    sp.column_dimensions["B"].width = 62
    sp.column_dimensions["C"].width = 10
    sp.column_dimensions["D"].width = 34
    SY = {y: CL(5 + i) for i, y in enumerate(range(2027, 2036))}
    for y, c in SY.items():
        cc = sp[f"{c}5"]
        cc.value, cc.font, cc.number_format, cc.border = y, FB, YE, Border(bottom=thin)
        sp.column_dimensions[c].width = 10
    S = {}

    def srow(r, key, label, unit, src, series=None, single=None, fmt=NUM):
        sp.cell(r, 2, label).font = F
        sp.cell(r, 3, unit).font = FG
        sp.cell(r, 4, src).font = FG
        if series:
            for y, v in series.items():
                c = sp[f"{SY[y]}{r}"]
                c.value, c.font, c.number_format = v, FBLUE, fmt
        if single is not None:
            c = sp.cell(r, 5, single)
            c.font, c.number_format = FBLUE, fmt
        S[key] = r

    def ssub(r, t):
        c = sp.cell(r, 2, t)
        c.font, c.fill = FB, FILL_SUB

    yrs = range(2027, 2036)
    z = lambda vals: dict(zip(yrs, vals))
    r = 7
    ssub(r, "Business plan Raízen Combustíveis (blowout mai/26, p. 56)"); r += 1
    srow(r, "bo_c_ebitda", "EBITDA ajustado (pré-IFRS 16)", "R$ mm", "Blowout mai/26 p. 56", z([5385, 6236, 7143, 8104, 9032, 9549, 10103, 10723, 11386])); r += 1
    srow(r, "bo_c_cred", "Variação no DTA e impostos a recuperar (créditos não caixa)", "R$ mm", "idem", z([1549, 1628, 1714, 1810, 1913, 1961, 2014, 2072, 2130])); r += 1
    srow(r, "bo_c_ga", "Outros (G&A corporativo não alocado)", "R$ mm", "idem", z([456, 442, 468, 495, 520, 545, 570, 598, 628])); r += 1
    srow(r, "bo_c_wc", "Variação de capital de giro", "R$ mm", "idem", z([100, 662, 580, 899, 1060, 716, 876, 952, 1010])); r += 1
    srow(r, "bo_c_capm", "Capex de manutenção", "R$ mm", "idem", z([894, 974, 1063, 1161, 1267, 1338, 1413, 1498, 1589])); r += 1
    srow(r, "bo_c_cape", "Capex de expansão", "R$ mm", "idem", z([145, 32, 34, 38, 42, 0, 0, 0, 0])); r += 1
    srow(r, "bo_c_nsam", "Amortização da dívida não sujeita à RE", "R$ mm", "idem", z([2370, 0, 293, 0, 0, 0, 0, 0, 0])); r += 1
    srow(r, "bo_c_nd", "Dívida líquida EoP (referência)", "R$ mm", "idem", z([25264, 25964, 25976, 25676, 25056, 23588, 21871, 19767, 16307])); r += 2
    ssub(r, "Business plan Raízen Energia (blowout mai/26, p. 57; inclui Argentina, vendida em set/26)"); r += 1
    srow(r, "bo_e_ebitda", "EBITDA ajustado (pré-IFRS 16)", "R$ mm", "Blowout mai/26 p. 57", z([5767, 4304, 4383, 6412, 7805, 8502, 8459, 8650, 9000])); r += 1
    srow(r, "bo_e_capm", "Capex de manutenção", "R$ mm", "idem", z([5590, 4829, 5007, 5201, 5388, 5576, 5765, 5964, 6174])); r += 1
    srow(r, "bo_e_wc", "Variação de capital de giro", "R$ mm", "idem", z([94, 264, 212, 529, 485, 359, 266, 300, 336])); r += 1
    srow(r, "bo_e_adv", "Efeitos adversos, adiantamentos de clientes / forfaiting", "R$ mm", "idem", z([1366, 746, 626, 828, 931, 910, 929, 867, 0])); r += 1
    srow(r, "bo_e_cape", "Capex de expansão", "R$ mm", "idem", z([897, 48, 50, 51, 53, 0, 0, 0, 0])); r += 1
    srow(r, "bo_e_ir", "Imposto de renda", "R$ mm", "idem", z([386, 0, 0, 0, 0, 158, 159, 168, 301])); r += 1
    srow(r, "bo_e_nsam", "Amortização da dívida não sujeita à RE", "R$ mm", "idem", z([1170, 120, 121, 53, 51, 51, 52, 52, 53])); r += 1
    srow(r, "anexo1", "Cash sweep RESA: limite de caixa (Anexo I, com venda da Argentina)", "R$ mm", "Anexos do plano, Anexo I",
         z([None, 11000, 8400, 7000, 6200, 6200, 6200, 6200, 6200])); r += 2
    ssub(r, "Atualização do blowout (out/26): ano-safra 26/27, consolidado ex-Argentina"); r += 1
    for key, lab, v in [("oc_ebitda", "EBITDA ajustado", 13100), ("oc_wc", "Capital de giro, OA/OL, iniciativas, impostos", -6100),
                        ("oc_cfo", "Fluxo de caixa operacional", 7000), ("oc_capex", "Capex (recorrente + expansão)", -5900),
                        ("oc_div", "Desinvestimentos (Argentina, Caarapó)", 6200), ("oc_fcff", "Fluxo de caixa livre para a firma", 7300),
                        ("oc_acc", "ACCs, FINEM e derivativos", -4000), ("oc_tax", "Transação tributária federal", -2500),
                        ("oc_shell", "Aporte de capital (Shell)", 3500), ("oc_fin", "Receita financeira e outros", 1200),
                        ("oc_dcash", "Caixa líquido gerado", 5400), ("oc_cash", "Caixa final do período", 18100)]:
        srow(r, key, lab, "R$ mm", "Blowout out/26 p. 4", single=v); r += 1
    r += 1
    ssub(r, "RI 2T26/27: dados por segmento (planilha de fundamentos)"); r += 1
    for key, lab, v, fmt in [("ri_vol1s", "Volume Distribuição Brasil 1S27", 14.823, NUM2), ("ri_eb_c1s", "EBITDA ajustado Distribuição 1S27", 7159.1, NUM),
                             ("ri_mg1s", "Margem EBITDA ajustada Distribuição 1S27 (R$/m³)", 483.0, NUM), ("ri_rev_c1s", "Receita líquida Distribuição 1S27", 91204.3, NUM),
                             ("ri_eb_e1s", "EBITDA ajustado EAB 1S27", 1055.1, NUM), ("ri_rev_e1s", "Receita líquida EAB 1S27", 15902.0, NUM),
                             ("ri_mg1s26", "Margem EBITDA ajustada Distribuição 1S26 (R$/m³)", 163.2, NUM), ("ri_dl2t", "Dívida líquida consolidada 2T27 (RI)", 55680.6, NUM)]:
        srow(r, key, lab, "R$ mm" if fmt == NUM else "mi m³", "RI Raízen, fundamentos 2T26/27", single=v, fmt=fmt); r += 1
    r += 1
    ssub(r, "RI 2T26/27: dívida por instrumento (antes da RE)"); r += 1
    debt = [("Senior Notes 2027/2032/2037", 10459.1), ("Green Notes 2034/2035/2054", 17492.0), ("Term loan", 3025.3), ("Pré-pagamento de exportações", 11962.8),
            ("ACC", 1034.2), ("Notas de crédito e outros (moeda estrangeira)", 3793.2), ("BNDES", 504.6), ("CRA", 7785.9), ("Debêntures", 7067.5),
            ("Notas de crédito (moeda local)", 1126.1), ("CPR-F", 4324.2), ("Crédito rural e outros", 295.7)]
    for i, (lab, v) in enumerate(debt):
        srow(r, f"debt{i}", lab, "R$ mm", "RI 2T26/27, dívida por unidade", single=v); r += 1
    S["debt_first"], S["debt_last"] = S["debt0"], S[f"debt{len(debt)-1}"]
    r += 1
    ssub(r, "Processo (sentença de homologação, 30/07/2026)"); r += 1
    srow(r, "s_claims", "Créditos sujeitos", "R$ mm", "Sentença, proc. 4037759-13.2026.8.26.0100", single=65140); r += 1
    srow(r, "s_inter", "Créditos intercompany (fora do pool)", "R$ mm", "idem", single=33490); r += 1
    srow(r, "s_adesao", "Adesão", "%", "idem", single=0.816, fmt=PCT); r += 1

    # ------------------------------------------------------------------------------------------- WACC
    wc = wb.create_sheet("WACC")
    wc["B2"], wc["B3"] = "Raízen - WACC indicativo", "R$ milhões, exceto quando indicado"
    wc["B2"].font, wc["B3"].font = FB, FI
    wc.sheet_view.showGridLines = False
    wc.column_dimensions["A"].width = 2.6
    wc.column_dimensions["B"].width = 50
    for c in "CDEFGH":
        wc.column_dimensions[c].width = 16
    W = {}

    def wrow(r, key, label, c=None, dd=None, note=None, fmt=PCT, inp=False):
        wc.cell(r, 2, label).font = F
        for col, v in ((3, c), (4, dd)):
            if v is not None:
                cell = wc.cell(r, col, v)
                cell.number_format = fmt
                cell.font = FBLUE if inp else F
                if inp:
                    cell.fill = FILL_IN
        if note:
            wc.cell(r, 5, note).font = FG
        W[key] = r

    def wsec(r, t):
        wc.cell(r, 1, "x").font = F
        c = wc.cell(r, 2, t)
        c.font, c.fill = FSEC, FILL_SEC

    wsec(5, "WACC")
    wc.cell(6, 3, "Raízen S.A.").font = FB
    wc.cell(6, 4, "Raízen Energia").font = FB
    wrow(7, "ke", "Ke (BRL)", "=C46", "=D46")
    wrow(8, "kd", "Kd after taxes (BRL)", "=C53", "=D53")
    wrow(9, "dv", "Debt/Total capital", "=C31/(1+C31)", "=D31/(1+D31)")
    wrow(10, "wacc", "WACC", "=C9*C8+C7*(1-C9)", "=D9*D8+D7*(1-D9)")
    wrow(11, "chk", "Check: Ke acima do Kd antes de IR", '=IF(C7>C52,"OK","ATENÇÃO")', '=IF(D7>D52,"OK","ATENÇÃO")', fmt="General")
    wsec(13, "Beta")
    for j, h in enumerate(["Comparable companies", "Ticker", "Levered beta", "Market cap (R$ mm)", "Total debt (R$ mm)", "Unlevered beta"]):
        c = wc.cell(15, 2 + j, h)
        c.font, c.fill = FB, FILL_SUB
    comps = [("Vibra Energia (Distribuição)", "VBBR3"), ("Ultrapar (Distribuição)", "UGPA3"), ("Cosan", "CSAN3"),
             ("São Martinho (Energia)", "SMTO3"), ("Jalles Machado (Energia)", "JALL3")]
    for i, (n, t) in enumerate(comps, start=16):
        wc.cell(i, 2, n).font = F
        wc.cell(i, 3, t).font = F
        for c in (4, 5, 6):
            cell = wc.cell(i, c)
            cell.fill, cell.font = FILL_IN, FBLUE
            cell.number_format = NUM2 if c == 4 else NUM
        wc.cell(i, 7, f'=IF(COUNT(D{i}:F{i})=3,D{i}/(1+(1-0.34)*F{i}/E{i}),"")').number_format = NUM2
    wc.cell(22, 2, "Betas, market cap e dívida: preencher (Bloomberg/Economatica). Enquanto vazios, vale o beta desalavancado da linha 29.").font = FRED
    wsec(26, "Unlevered beta e estrutura")
    wrow(28, "bu_comps", "Unlevered beta médio dos comparáveis", '=IFERROR(AVERAGE(G16:G18),"")', '=IFERROR(AVERAGE(G19:G20),"")', fmt=NUM2)
    wrow(29, "bu", "Unlevered beta adotado", 0.60, 0.70, "PROVISÓRIO: Damodaran setorial (distribuição / açúcar e álcool); trocar pelos comparáveis", fmt=NUM2, inp=True)
    wrow(30, "bu_use", "Unlevered beta usado", '=IF(ISNUMBER(C28),C28,C29)', '=IF(ISNUMBER(D28),D28,D29)', fmt=NUM2)
    wrow(31, "de", "Target leverage (D/E)", 1.2, 1.0, "Pós-plano: DL/EV de ~55% (Raízen S.A.)", fmt=NUM2, inp=True)
    wrow(32, "tax", "Tax rate", 0.34, 0.34, inp=True)
    wrow(34, "bl", "Levered beta", "=C30*(1+C31*(1-C32))", "=D30*(1+D31*(1-D32))", fmt=NUM2)
    wsec(36, "Assumptions")
    wrow(38, "rf", "Risk free rate", "=AVERAGE('T Bond'!N4:N67)/100", "=C38", "90 days average of T-Bond 20 years (template)")
    wrow(39, "erp", "Risk premium", 0.0446, 0.0446, "NYU (Damodaran), como nos modelos Oncoclínicas/Alliança", inp=True)
    wrow(40, "crp", "Country risk (Brazil)", 0.0221, 0.0221, "NYU (Damodaran)", inp=True)
    wrow(41, "spec", "Prêmio de risco específico (pós-RE)", 0.03, 0.05, "Premissa Vision", inp=True)
    wrow(42, "usinf", "USD Inflation (USD)", 0.0253125, 0.0253125, "FRED (template)", inp=True)
    wrow(43, "brinf", "Brazilian inflation (BRL)", "=IPCA!G480", "=C43", "Inflação implícita de longo prazo (template)")
    wrow(45, "keusd", "Ke (USD)", "=C38+C39*C34+C40+C41", "=D38+D39*D34+D40+D41")
    wrow(46, "kebrl", "Ke (BRL)", "=(1+C45)*((1+C43)/(1+C42))-1", "=(1+D45)*((1+D43)/(1+D42))-1")
    wsec(48, "Kd")
    wrow(50, "cdi", "CDI médio 2027-2034 (curva Macro)", "=AVERAGE(Macro!P14:W14)", "=C50")
    wrow(51, "sprd", "Spread dos títulos novos (RSA CDI + 2,75% / RESA CDI + 1,25%)", 0.0275, 0.0125, "Anexos III e IV do plano", inp=True)
    wrow(52, "kdb", "Kd before taxes (BRL)", "=C50+C51", "=D50+D51")
    wrow(53, "kda", "Kd after taxes (BRL)", "=C52*(1-C32)", "=D52*(1-D32)")

    # ------------------------------------------------------------------------------------------- Recovery (inputs de cenário primeiro: são lidos pelo Fin model)
    rc = wb.create_sheet("Recovery")
    header(rc, "Raízen - Recovery da Opção A e precificação", "R$ milhões, exceto quando indicado | fluxos anuais por ano-safra (closing em 31/03/2027)",
           PROJ, lambda y: YE, zoom=80)
    RV = Sheet(rc, 5, DC)
    RV.sec("Premissas de cenário e de mercado")
    RV.row("scn", "Cenário ativo (1 Pessimista · 2 Base · 3 Otimista · 4 Plano da companhia)", "", d=scenario, dfmt="0", din=True)
    RV.blank()
    RV.sub("Parâmetros por cenário (colunas E-H = cenários 1-4; coluna D = cenário ativo)")
    scen = [("s_mg", "Margem normalizada Distribuição (0 = trajetória do plano da companhia)", "R$/m³", [150, 210, 240, 0], NUM),
            ("s_mult", "EV/EBITDA Distribuição", "x", [5.0, 6.0, 6.5, 6.0], MULT),
            ("s_hc", "Haircut no EBITDA da Energia vs. plano da companhia", "%", [0.35, 0.20, 0.05, 0.0], PCT),
            ("s_y", "Ajuste no yield exigido dos títulos RSA", "p.p.", [0.02, 0.0, -0.005, 0.0], PCT)]
    for key, lab, unit, vals, fmt in scen:
        RV.row(key, lab, unit, vals={2028 + j: v for j, v in enumerate(vals)}, d=lambda key=key: f"=INDEX(E{RV(key)}:H{RV(key)},$D${RV('scn')})",
               fmt=fmt, vin=(2028, 2029, 2030, 2031))
    RV.row("s_names", "Cenário", "", vals={2028: "Pessimista", 2029: "Base", 2030: "Otimista", 2031: "Plano Cia."}, fmt="@", style="grey")
    RV.blank()
    RV.sub("Taxas exigidas para os títulos novos | premissas Vision")
    for key, lab, v, note in [("y_rsa_usd", "RSA USD: yield exigido", 0.08, ""), ("ys_rsa_brl", "RSA BRL: spread exigido sobre CDI", 0.02, ""),
                              ("y_rsa_eur", "RSA EUR: yield exigido", 0.072, ""), ("y_resa_usd", "RESA USD: yield exigido", 0.25, ""),
                              ("y_resa_brl", "RESA BRL: yield exigido", 0.39, ""), ("y_resa_eur", "RESA EUR: yield exigido", 0.24, ""),
                              ("rec_def", "Recovery do principal não pago no fim do horizonte", 0.40, ""),
                              ("ke", "Custo do equity (carry das units após o closing)", 0.18, ""),
                              ("cred_adj", "Excluir créditos fiscais não caixa do EBITDA de valuation (1/0)", 0, "")]:
        RV.row(key, lab, "%" if key != "cred_adj" else "flag", d=v, dfmt=PCT if key != "cred_adj" else "0", din=True)
    RV.sub("Mercado")
    RV.row("d_buy", "Data de compra", "data", d=date(2026, 11, 30), dfmt=DT, din=True)
    RV.row("price", "Preço de compra (% do crédito na data do pedido)", "%", d=0.58, dfmt=PCT, din=True)
    RV.row("rec_stress", "Recovery se o plano cair (status quo ante) | PROVISÓRIO", "%", d=0.35, dfmt=PCT, din=True)
    # (o restante da aba Recovery é montado depois do Fin model)

    # ------------------------------------------------------------------------------------------- DCF (premissas do PRE)
    dc = wb.create_sheet("DCF")
    header(dc, "Raízen - Premissas do Plano de RE e fluxo de caixa descontado", "R$ milhões, exceto quando indicado", PROJ, lambda y: YE, zoom=80)
    DCF = Sheet(dc, 5, DC)
    DCF.sec("Premissas do Plano de Recuperação Extrajudicial")
    DCF.row("impl", "Cenário: plano de RE implementado", "", d="Sim", dfmt="@", din=True)
    DCF.row("yr", "Ano-safra do closing (31/03/2027 = longstop, cl. 9.4)", "", d=2027, dfmt="0", din=True)
    DCF.row("d_filing", "Data do pedido de RE", "data", d=date(2026, 3, 10), dfmt=DT, din=True)
    DCF.row("d_close", "Data de closing", "data", d=date(2027, 3, 31), dfmt=DT, din=True)
    DCF.sub("Créditos sujeitos ao plano")
    DCF.row("claims", "Créditos sujeitos (sentença de 30/07/2026)", "R$ mm", d=f"='Support-->'!E{S['s_claims']}", dfont=FGREEN)
    DCF.row("adesao", "Adesão (art. 163)", "%", d=f"='Support-->'!E{S['s_adesao']}", dfmt=PCT, dfont=FGREEN)
    DCF.row("pct_c", "% dos créditos na Opção C (R$ 150 mm ÷ 75%)", "%", d=lambda: f"=200/D{DCF('claims')}", dfmt=PCT2)
    DCF.row("pct_b", "% dos créditos na Opção B (padrão para quem não elege)", "%", d=0.0, dfmt=PCT, din=True)
    DCF.row("pct_a", "% dos créditos na Opção A", "%", d=lambda: f"=1-D{DCF('pct_c')}-D{DCF('pct_b')}", dfmt=PCT)
    DCF.sub("Opção A | títulos RSA + títulos RESA + units (cl. 3.2)")
    for key, lab, unit, v, fmt in [("a_rsa", "Títulos RSA por R$ 1,00 de crédito", "R$", 0.374, "0.000"),
                                   ("a_resa", "Títulos RESA por R$ 1,00 de crédito", "R$", 0.176, "0.000"),
                                   ("a_units", "Units Raízen S.A. por R$ 1,00 de crédito", "R$", 0.45, "0.000"),
                                   ("w_usd", "Mix de moedas dos créditos: USD | Anexo D (créditos de terceiros, PTAX 03/06/26)", "%", 0.595, PCT),
                                   ("w_brl", "Mix de moedas dos créditos: BRL | Anexo D", "%", 0.360, PCT),
                                   ("w_eur", "Mix de moedas dos créditos: EUR | Anexo D", "%", 0.046, PCT),
                                   ("c_rsa_usd", "Cupom RSA USD (Anexo II)", "% a.a.", 0.085, PCT2),
                                   ("s_rsa_brl", "Cupom RSA BRL: spread sobre CDI (Anexo III)", "% a.a.", 0.0275, PCT2),
                                   ("c_rsa_eur", "Cupom RSA EUR (cl. 3.2.1.5)", "% a.a.", 0.0765, PCT2),
                                   ("c_resa_usd", "Cupom RESA USD (Anexo I)", "% a.a.", 0.07, PCT2),
                                   ("s_resa_brl", "Cupom RESA BRL: spread sobre CDI (Anexo IV)", "% a.a.", 0.0125, PCT2),
                                   ("c_resa_eur", "Cupom RESA EUR (cl. 3.2.2.5)", "% a.a.", 0.0615, PCT2),
                                   ("pik_on", "RESA: PIK nos 3 primeiros anos (1/0)", "flag", 1, "0"),
                                   ("pik_prem", "RESA: prêmio do PIK", "% a.a.", 0.02, PCT2),
                                   ("cdi_acc", "CDI médio entre o pedido e o closing", "% a.a.", 0.142, PCT)]:
        DCF.row(key, lab, unit, d=v, dfmt=fmt, din=True)
    nm = "($D${w_usd}+$D${w_brl}+$D${w_eur})"

    def accr(cu, sb, ce):
        yf = "YEARFRAC($D${df},$D${dcl},1)"
        return (f"=($D${{w_usd}}*(1+$D${{{cu}}})^{yf}+$D${{w_brl}}*(1+$D${{cdi_acc}}+$D${{{sb}}})^{yf}+$D${{w_eur}}*(1+$D${{{ce}}})^{yf})/{nm}")

    DCF.row("acc_rsa", "Fator de acúmulo da face RSA (juros desde o pedido, cl. 3.2.1.3)", "x", d=lambda: accr("c_rsa_usd", "s_rsa_brl", "c_rsa_eur").format(**DCF.R, df=DCF("d_filing"), dcl=DCF("d_close")), dfmt="0.0000")
    DCF.row("acc_resa", "Fator de acúmulo da face RESA", "x", d=lambda: accr("c_resa_usd", "s_resa_brl", "c_resa_eur").format(**DCF.R, df=DCF("d_filing"), dcl=DCF("d_close")), dfmt="0.0000")
    DCF.row("rsa_face", "Títulos RSA no closing (face)", "R$ mm", d=lambda: f"=$D${DCF('claims')}*$D${DCF('pct_a')}*$D${DCF('a_rsa')}*$D${DCF('acc_rsa')}", dfmt=NUM)
    DCF.row("resa_face", "Títulos RESA no closing (face, antes do pré-pagamento)", "R$ mm", d=lambda: f"=$D${DCF('claims')}*$D${DCF('pct_a')}*$D${DCF('a_resa')}*$D${DCF('acc_resa')}", dfmt=NUM)
    DCF.row("px_conv", "Preço de emissão das units (R$/ação)", "R$", d=0.25, dfmt=NUM2, din=True)
    DCF.row("sh_cred", "Ações emitidas aos credores (milhões)", "mi", d=lambda: f"=$D${DCF('claims')}*$D${DCF('pct_a')}*$D${DCF('a_units')}/$D${DCF('px_conv')}", dfmt=NUM)
    DCF.row("shell", "Aporte Shell (R$ 0,25/ação)", "R$ mm", d=3500, dfmt=NUM, din=True)
    DCF.row("agua", "Aporte Aguassanta (potencial)", "R$ mm", d=500, dfmt=NUM, din=True)
    DCF.row("sh_ex", "Ações existentes (milhões) | validar FRE", "mi", d=10350, dfmt=NUM, din=True)
    DCF.row("stake", "Participação dos credores na Raízen S.A.", "%", d=lambda: f"=$D${DCF('sh_cred')}/($D${DCF('sh_cred')}+($D${DCF('shell')}+$D${DCF('agua')})/$D${DCF('px_conv')}+$D${DCF('sh_ex')})", dfmt=PCT)
    DCF.sub("Opção B | 80% de deságio, parcela única em 31/03/2047, TR (cl. 3.3)")
    DCF.row("b_des", "Deságio", "%", d=0.80, dfmt=PCT, din=True)
    DCF.row("b_tr", "TR projetada", "% a.a.", d=0.02, dfmt=PCT, din=True)
    DCF.row("b_pv", "Memo: VP por R$ 1,00 de crédito a 15% a.a.", "R$", d=lambda: f"=(1-$D${DCF('b_des')})*(1+$D${DCF('b_tr')})^20/1.15^20", dfmt="0.000")
    DCF.sub("Opção C | menor entre 75% do crédito e R$ 9.750, teto global de R$ 150 mm (cl. 3.4)")
    DCF.row("c_cash", "Pagamento em caixa no closing", "R$ mm", d=150, dfmt=NUM, din=True)
    DCF.sub("Pré-pagamento RESA e balanço de abertura (closing)")
    DCF.row("prepay", "Pré-pagamento dos títulos RESA 2033 ao par (fato relevante 23/11/26)", "R$ mm", d=3000, dfmt=NUM, din=True)
    DCF.row("prepay_sa", "% do pré-pagamento financiado com caixa da Raízen S.A.", "%", d=0.0, dfmt=PCT, din=True)
    DCF.row("cash_cons", "Caixa consolidado no fim da safra 26/27 (blowout out/26)", "R$ mm", d=f"='Support-->'!E{S['oc_cash']}", dfmt=NUM, dfont=FGREEN)
    DCF.row("cash_en", "Caixa alocado à Raízen Energia, antes do pré-pagamento | divisão não definida no Exhibit 5.4", "R$ mm", d=9400, dfmt=NUM, din=True)
    DCF.row("ns_c", "Dívida não sujeita: Raízen S.A.", "R$ mm", d=2800, dfmt=NUM, din=True)
    DCF.row("ns_e", "Dívida não sujeita: Raízen Energia", "R$ mm", d=4000, dfmt=NUM, din=True)
    DCF.row("noa_c", "Ativo operacional líquido: Raízen S.A. | PROVISÓRIO (só afeta o PL)", "R$ mm", d=12000, dfmt=NUM, din=True)
    DCF.row("noa_e", "Ativo operacional líquido: Raízen Energia | PROVISÓRIO", "R$ mm", d=27000, dfmt=NUM, din=True)
    DCF.sub("Liquidez, cash sweep e refinanciamento")
    for key, lab, unit, v, fmt in [("minc_c", "Caixa mínimo: Raízen S.A.", "R$ mm", 2000, NUM), ("minc_e", "Caixa mínimo: Raízen Energia", "R$ mm", 4000, NUM),
                                   ("sweep_c", "Cash sweep RSA: caixa acima de (Anexo II, corrigido por IPCA)", "R$ mm", 3500, NUM),
                                   ("lev_c", "Refinanciamento: dívida bruta máxima / EBITDA (Raízen S.A.)", "x", 3.5, MULT),
                                   ("lev_e", "Refinanciamento: dívida bruta máxima / EBITDA (Raízen Energia)", "x", 2.5, MULT),
                                   ("r_ns_c", "Juros da dívida não sujeita: Raízen S.A.", "% a.a.", 0.09, PCT),
                                   ("r_ns_e", "Juros da dívida não sujeita: Raízen Energia", "% a.a.", 0.06, PCT),
                                   ("asw", "% da venda de ativos destinado a pré-pagar os títulos (Anexos I e II)", "%", 0.75, PCT),
                                   ("rev_sp", "Revolver / refinanciamento: spread sobre CDI", "% a.a.", 0.03, PCT2),
                                   ("mg2s", "Margem EBITDA Distribuição no 2S da safra 26/27 (out-mar)", "R$/m³", 230, NUM)]:
        DCF.row(key, lab, unit, d=v, dfmt=fmt, din=True)
    DCF.blank()
    # FCFF blocks are appended after Fin model is laid out (precisam das linhas do Fin model)
    dcf_after = len(DCF.spec)

    DCF.layout()
    RV.layout()
    # ------------------------------------------------------------------------------------------- Fin model
    fm = wb.create_sheet("Fin model")
    header(fm, "Raízen (RAIZ4) - Financial model", "R$ milhões | ano-safra abr-mar (2027 = safra 26/27; closing do plano em 31/03/2027)",
           YEARS, lambda y: YA if y <= 2026 else YE, zoom=75)
    FM = Sheet(fm, 10, YC)
    D_ = lambda k: f"DCF!$D${DCF(k)}"
    RVd = lambda k: f"Recovery!$D${RV(k)}"
    SUP = lambda k, y: f"'Support-->'!{SY[y]}{S[k]}"
    hcol = {2023: "C", 2024: "D", 2025: "E", 2026: "F"}

    def H(sheet, pos, k):
        return {y: f"={sheet}!{hcol[y]}{pos[k]}" for y in HIST}

    P = PROJ
    prev = lambda y: YC[y - 1]
    x = lambda k, y: f"{YC[y]}{FM(k)}"
    xp = lambda k, y: f"{YC[y-1]}{FM(k)}"

    FM.sec("Premissas")
    FM.sub("Distribuição de combustíveis | Raízen S.A. (títulos RSA e units)")
    FM.row("c_vol", "Volume vendido Brasil", "mi m³",
           vals=lambda y: (f"='Support-->'!E{S['ri_vol1s']}*2" if y == OPEN else (f"={xp('c_vol', y)}*(1+{x('c_vg', y)})" if y in P else None)), fmt=NUM1)
    FM.row("c_vg", "% growth", "%", vals=lambda y: 0.02 if y in P else None, fmt=PCT, style="grey", vin=P)
    FM.row("c_mg", "Margem EBITDA ajustada", "R$/m³",
           vals=lambda y: (f"={x('c_ebitda', y)}/{x('c_vol', y)}" if y == OPEN else
                           (f"=IF({RVd('s_mg')}=0,{x('c_ebitda_bo', y)}/{x('c_vol', y)},{RVd('s_mg')})" if y in P else None)), fmt=NUM,
           d=f"='Support-->'!E{S['ri_mg1s']}", dfmt=NUM)
    fm.cell(1, 1)  # noop
    FM.row("c_ebitda_bo", "EBITDA ajustado | plano da companhia (blowout mai/26)", "R$ mm",
           vals=lambda y: f"={SUP('bo_c_ebitda', y)}" if y >= OPEN else None, vfont=FGREEN)
    FM.row("c_ebitda", "EBITDA ajustado (pré-IFRS 16)", "R$ mm",
           vals=lambda y: (f"='Support-->'!E{S['ri_eb_c1s']}+{D_('mg2s')}*({x('c_vol', y)}-'Support-->'!E{S['ri_vol1s']})" if y == OPEN else
                           (f"={x('c_vol', y)}*{x('c_mg', y)}" if y in P else None)), style="bold")
    FM.row("c_rpm", "Receita líquida por m³ (corrigida por IPCA)", "R$/m³",
           vals=lambda y: (f"='Support-->'!E{S['ri_rev_c1s']}/'Support-->'!E{S['ri_vol1s']}" if y == OPEN else (f"={xp('c_rpm', y)}*(1+{YC[y]}$5)" if y in P else None)))
    FM.row("c_rev", "Receita líquida", "R$ mm", vals=lambda y: f"={x('c_vol', y)}*{x('c_rpm', y)}" if y >= OPEN else None)
    for key, lab, sk in [("c_cred", "Créditos fiscais não caixa reconhecidos no EBITDA (PIS/COFINS)", "bo_c_cred"),
                         ("c_ga", "G&A corporativo não alocado (fora do EBITDA)", "bo_c_ga"),
                         ("c_wc", "Investimento em capital de giro", "bo_c_wc"),
                         ("c_capm", "Capex de manutenção", "bo_c_capm"), ("c_cape", "Capex de expansão", "bo_c_cape"),
                         ("c_nsam", "Amortização da dívida não sujeita", "bo_c_nsam")]:
        FM.row(key, lab, "R$ mm", vals=lambda y, sk=sk: f"={SUP(sk, y)}" if y in P else None, vfont=FGREEN)
    FM.row("c_da", "Depreciação e amortização", "R$ mm", vals=lambda y: dict(zip(P, [620, 645, 670, 700, 725, 755, 785, 815])).get(y), vin=P)
    FM.row("c_tax", "IR/CS caixa (compensado com créditos, blowout)", "R$ mm", vals=lambda y: 0 if y in P else None, vin=P)
    FM.row("c_sale", "Venda de ativos (Logum e outros, a incluir)", "R$ mm", vals=lambda y: 0 if y in P else None, vin=P)
    FM.blank()
    FM.sub("Etanol, açúcar e bioenergia | Raízen Energia (títulos RESA)")
    FM.row("e_ebitda_bo", "EBITDA ajustado | plano da companhia (blowout mai/26)", "R$ mm",
           vals=lambda y: f"={SUP('bo_e_ebitda', y)}" if y >= OPEN else None, vfont=FGREEN)
    FM.row("e_hc", "Haircut do cenário", "%", vals=lambda y: f"={RVd('s_hc')}" if y in P else None, fmt=PCT, style="grey", vfont=FGREEN)
    FM.row("e_ebitda", "EBITDA ajustado (pré-IFRS 16)", "R$ mm",
           vals=lambda y: (f"='Support-->'!E{S['oc_ebitda']}-{x('c_ebitda', y)}" if y == OPEN else
                           (f"={x('e_ebitda_bo', y)}*(1-{x('e_hc', y)})" if y in P else None)), style="bold")
    FM.row("e_rev", "Receita líquida (corrigida por IPCA)", "R$ mm",
           vals=lambda y: (f"='Support-->'!E{S['ri_rev_e1s']}*2" if y == OPEN else (f"={xp('e_rev', y)}*(1+{YC[y]}$5)" if y in P else None)))
    for key, lab, sk in [("e_adv", "Efeitos adversos, adiantamentos de clientes / forfaiting", "bo_e_adv"),
                         ("e_wc", "Investimento em capital de giro", "bo_e_wc"), ("e_capm", "Capex de manutenção (inclui plantio)", "bo_e_capm"),
                         ("e_cape", "Capex de expansão", "bo_e_cape"), ("e_tax", "IR/CS caixa", "bo_e_ir"),
                         ("e_nsam", "Amortização da dívida não sujeita", "bo_e_nsam"), ("e_thr", "Cash sweep RESA: limite de caixa (Anexo I)", "anexo1")]:
        FM.row(key, lab, "R$ mm", vals=lambda y, sk=sk: f"={SUP(sk, y)}" if y in P else None, vfont=FGREEN)
    FM.row("e_da", "Depreciação e amortização (inclui amortização de canaviais)", "R$ mm", vals=lambda y: 6500 if y in P else None, vin=P)
    FM.row("e_sale", "Venda de usinas (pré-paga 75% dos títulos RESA)", "R$ mm", vals=lambda y: 0 if y in P else None, vin=P)
    FM.blank()

    FM.sub("Resultado financeiro")
    FM.row("rf_hist", "Resultado financeiro (histórico)", "R$ mm", vals=H("DRE", PD, "rf"), vfont=FBLUE)
    FM.row("c_int_t", "Juros dos títulos RSA (caixa)", "R$ mm", vals=lambda y: f"=-{x('c_icash', y)}" if y in P else None)
    FM.row("e_int_t", "Juros dos títulos RESA (caixa + PIK)", "R$ mm", vals=lambda y: f"=-({x('e_icash', y)}+{x('e_pik', y)})" if y in P else None)
    FM.row("c_int_ns", "Juros da dívida não sujeita: Raízen S.A.", "R$ mm", vals=lambda y: f"=-{xp('c_ns', y)}*{D_('r_ns_c')}" if y in P else None)
    FM.row("e_int_ns", "Juros da dívida não sujeita: Raízen Energia", "R$ mm", vals=lambda y: f"=-{xp('e_ns', y)}*{D_('r_ns_e')}" if y in P else None)
    FM.row("c_int_rv", "Juros do refinanciamento (revolver): Raízen S.A.", "R$ mm", vals=lambda y: f"=-{xp('c_rv', y)}*{YC[y]}$7" if y in P else None)
    FM.row("e_int_rv", "Juros do refinanciamento (revolver): Raízen Energia", "R$ mm", vals=lambda y: f"=-{xp('e_rv', y)}*{YC[y]}$7" if y in P else None)
    FM.row("c_fin", "Receita financeira: Raízen S.A. (CDI sobre caixa de abertura)", "R$ mm", vals=lambda y: f"={xp('c_cash', y)}*{YC[y]}$6" if y in P else None)
    FM.row("e_fin", "Receita financeira: Raízen Energia", "R$ mm", vals=lambda y: f"={xp('e_cash', y)}*{YC[y]}$6" if y in P else None)
    FM.row("rf", "Resultado financeiro", "R$ mm", vals=lambda y: (f"={x('rf_hist', y)}" if y in HIST else
                                                                     (f"=SUM({YC[y]}{FM('c_int_t')}:{YC[y]}{FM('e_fin')})" if y in P else None)), style="bold")
    FM.blank()

    def waterfall(p, ent):
        """Cascata de pagamento dos títulos (RSA ou RESA) e do caixa de cada entidade."""
        c = p == "c"
        mat1, mat2 = (2032, 2034) if c else (2033, 2035)
        cpn = (f"(({D_('w_usd')}*{D_('c_rsa_usd')}+{D_('w_brl')}*({{cdi}}+{D_('s_rsa_brl')})+{D_('w_eur')}*{D_('c_rsa_eur')})/({D_('w_usd')}+{D_('w_brl')}+{D_('w_eur')}))" if c else
               f"(({D_('w_usd')}*{D_('c_resa_usd')}+{D_('w_brl')}*({{cdi}}+{D_('s_resa_brl')})+{D_('w_eur')}*{D_('c_resa_eur')})/({D_('w_usd')}+{D_('w_brl')}+{D_('w_eur')}))")
        tit0 = f"={D_('rsa_face')}" if c else f"={D_('resa_face')}-{D_('prepay')}"
        cash0 = (f"={D_('cash_cons')}-{D_('cash_en')}-{D_('prepay')}*{D_('prepay_sa')}" if c else
                 f"={D_('cash_en')}-{D_('prepay')}*(1-{D_('prepay_sa')})")
        mc = D_("minc_c" if c else "minc_e")
        lev = D_("lev_c" if c else "lev_e")
        FM.sub(f"Dívida financeira - com Recuperação Extrajudicial | {ent}")
        FM.row(f"{p}_cpn", "Cupom médio ponderado por moeda", "% a.a.", vals=lambda y: f"={cpn.format(cdi=YC[y] + '$6')}" if y in P else None, fmt=PCT2, style="grey")
        FM.row(f"{p}_pikf", "PIK no ano (1/0)", "flag",
               vals=lambda y: ("=0" if c else f"=IF(AND({D_('pik_on')}=1,{y}<=2030),1,0)") if y in P else None, fmt="0", style="grey")
        FM.row(f"{p}_tbop", "Títulos " + ("RSA" if c else "RESA") + " BoP", "R$ mm", vals=lambda y: f"={xp(p + '_tit', y)}" if y in P else None)
        FM.row(f"{p}_pik", "(+) Juros capitalizados (PIK, cupom + 2%)", "R$ mm",
               vals=lambda y: f"=IF({x(p+'_pikf', y)}=1,{x(p+'_tbop', y)}*({x(p+'_cpn', y)}+{D_('pik_prem')}),0)" if y in P else None)
        FM.row(f"{p}_icash", "Juros pagos em caixa", "R$ mm",
               vals=lambda y: f"=IF({x(p+'_pikf', y)}=1,0,{x(p+'_tbop', y)}*{x(p+'_cpn', y)})" if y in P else None)
        FM.row(f"{p}_due", "(-) Vencimento programado (" + ("50% em 2032 e 50% em 2034" if c else "50% em 2033 e 50% em 2035") + ")", "R$ mm",
               vals=lambda y: (f"=-{0.5 if y == mat1 else 1}*({x(p+'_tbop', y)}+{x(p+'_pik', y)})" if y in (mat1, mat2) else "=0") if y in P else None)
        FM.row(f"{p}_asw", "(-) Pré-pagamento obrigatório com venda de ativos", "R$ mm",
               vals=lambda y: f"=-MIN({x(p+'_tbop', y)}+{x(p+'_pik', y)}+{x(p+'_due', y)},{D_('asw')}*{x(p+'_sale', y)})" if y in P else None)
        FM.row(f"{p}_cb", "Caixa antes de refinanciamento e cash sweep", "R$ mm",
               vals=lambda y: f"={xp(p+'_cash', y)}+{x(p+'_fcff', y)}-{x(p+'_icash', y)}+{x(p+'_int_ns', y)}+{x(p+'_int_rv', y)}+{x(p+'_fin', y)}-MIN({xp(p+'_ns', y)},{x(p+'_nsam', y)})+{x(p+'_due', y)}+{x(p+'_asw', y)}" if y in P else None)
        FM.row(f"{p}_draw", "(+) Refinanciamento sacado (dívida bruta ≤ teto × EBITDA)", "R$ mm",
               vals=lambda y: (f"=MIN(MAX(0,{lev}*{x(p+'_ebitda', y)}-({x(p+'_tbop', y)}+{x(p+'_pik', y)}+{x(p+'_due', y)}+{x(p+'_asw', y)})"
                               f"-({xp(p+'_ns', y)}-MIN({xp(p+'_ns', y)},{x(p+'_nsam', y)}))-{xp(p+'_rv', y)}),MAX(0,{mc}-{x(p+'_cb', y)}))") if y in P else None)
        FM.row(f"{p}_unpaid", "Vencimento não pago (falta de liquidez)", "R$ mm",
               vals=lambda y: f"=MIN(-{x(p+'_due', y)},MAX(0,{mc}-{x(p+'_cb', y)}-{x(p+'_draw', y)}))" if y in P else None)
        FM.row(f"{p}_ca", "Caixa após refinanciamento", "R$ mm", vals=lambda y: f"={x(p+'_cb', y)}+{x(p+'_draw', y)}+{x(p+'_unpaid', y)}" if y in P else None)
        if c:
            FM.row("c_thr", "Limite do cash sweep (R$ 3,5 bi × IPCA + 6 meses de juros)", "R$ mm",
                   vals=lambda y: f"=MAX({mc},{D_('sweep_c')}*" + "*".join(f"(1+{YC[t]}$5)" for t in range(2028, y + 1)) + f"+0.5*{x('c_icash', y)})" if y in P else None)
        else:
            FM.row("e_thr2", "Limite do cash sweep (Anexo I + 6 meses de juros)", "R$ mm",
                   vals=lambda y: f"=MAX({mc},{x('e_thr', y)}+0.5*{x('e_icash', y)})" if y in P else None)
        thr = "c_thr" if c else "e_thr2"
        FM.row(f"{p}_rvrep", "(-) Amortização do refinanciamento", "R$ mm",
               vals=lambda y: f"=-MIN({xp(p+'_rv', y)}+{x(p+'_draw', y)},MAX(0,{x(p+'_ca', y)}-{mc}))" if y in P else None)
        FM.row(f"{p}_sweep", "(-) Cash sweep para os títulos (ao par)", "R$ mm",
               vals=lambda y: f"=-MIN({x(p+'_tbop', y)}+{x(p+'_pik', y)}+{x(p+'_due', y)}+{x(p+'_asw', y)},MAX(0,{x(p+'_ca', y)}+{x(p+'_rvrep', y)}-{x(thr, y)}))" if y in P else None)
        FM.row(f"{p}_tit", "Títulos " + ("RSA" if c else "RESA") + " EoP", "R$ mm",
               vals=lambda y: (tit0 if y == OPEN else f"={x(p+'_tbop', y)}+{x(p+'_pik', y)}+{x(p+'_due', y)}+{x(p+'_unpaid', y)}+{x(p+'_asw', y)}+{x(p+'_sweep', y)}") if y >= OPEN else None,
               style="bold")
        FM.row(f"{p}_ns", "Dívida não sujeita EoP", "R$ mm",
               vals=lambda y: (f"={D_('ns_c' if c else 'ns_e')}" if y == OPEN else f"={xp(p+'_ns', y)}-MIN({xp(p+'_ns', y)},{x(p+'_nsam', y)})") if y >= OPEN else None)
        FM.row(f"{p}_rv", "Refinanciamento (revolver) EoP", "R$ mm",
               vals=lambda y: ("=0" if y == OPEN else f"={xp(p+'_rv', y)}+{x(p+'_draw', y)}+{x(p+'_rvrep', y)}") if y >= OPEN else None)
        FM.row(f"{p}_cash", "Caixa EoP", "R$ mm",
               vals=lambda y: (cash0 if y == OPEN else f"={x(p+'_ca', y)}+{x(p+'_rvrep', y)}+{x(p+'_sweep', y)}") if y >= OPEN else None, style="bold")
        FM.row(f"{p}_flow", "Fluxo aos credores dos títulos (juros + amortizações + pré-pagamentos)", "R$ mm",
               vals=lambda y: f"={x(p+'_icash', y)}-{x(p+'_due', y)}-{x(p+'_unpaid', y)}-{x(p+'_asw', y)}-{x(p+'_sweep', y)}" if y in P else None, style="bold")
        FM.row(f"{p}_flag", "Alerta: vencimento não pago ou caixa abaixo do mínimo", "",
               vals=lambda y: f'=IF(OR({x(p+"_unpaid", y)}>0.5,{x(p+"_cash", y)}<{mc}-0.5),"ALERTA","ok")' if y in P else None, fmt="@", style="grey")
        FM.blank()

    # aliases usados na cascata (mesmos nomes por entidade)
    FM.sub("Dívida financeira - sem Recuperação Extrajudicial | posição 2T26/27 (sujeita à RE ou fora dela)")
    for i, (lab, _) in enumerate(debt):
        FM.row(f"d{i}", lab, "R$ mm", d=f"='Support-->'!E{S[f'debt{i}']}", dfont=FGREEN)
    FM.row("dtot", "Dívida bruta (RI, 2T26/27)", "R$ mm", d=lambda: f"=SUM(D{FM('d0')}:D{FM(f'd{len(debt)-1}')})", style="bold")
    FM.row("dclaims", "Créditos sujeitos ao plano (valor no pedido)", "R$ mm", d=f"={D_('claims')}", dfont=FGREEN)
    FM.blank()

    # linhas auxiliares com nomes por entidade para a cascata
    FM.sub("Fluxo operacional por entidade (FCFF)")
    for p, ent in (("c", "Raízen S.A."), ("e", "Raízen Energia")):
        if p == "c":
            FM.row("c_fcff", f"FCFF {ent} (EBITDA − créditos − G&A − capital de giro − IR − capex + vendas)", "R$ mm",
                   vals=lambda y: f"={x('c_ebitda', y)}-{x('c_cred', y)}-{x('c_ga', y)}-{x('c_wc', y)}-{x('c_tax', y)}-{x('c_capm', y)}-{x('c_cape', y)}+{x('c_sale', y)}" if y in P else None, style="bold")
        else:
            FM.row("e_fcff", f"FCFF {ent} (EBITDA − efeitos adversos − capital de giro − IR − capex + vendas)", "R$ mm",
                   vals=lambda y: f"={x('e_ebitda', y)}-{x('e_adv', y)}-{x('e_wc', y)}-{x('e_tax', y)}-{x('e_capm', y)}-{x('e_cape', y)}+{x('e_sale', y)}" if y in P else None, style="bold")
    FM.blank()
    waterfall("c", "Raízen S.A. (títulos RSA)")
    waterfall("e", "Raízen Energia (títulos RESA)")
    # aliases para nomes genéricos usados na cascata
    alias = {"c_sale": "c_sale", "e_sale": "e_sale", "c_fin": "c_fin", "e_fin": "e_fin"}

    FM.sub("Imobilizado, intangível e capital de giro (ativo operacional líquido)")
    for p, noa in (("c", "noa_c"), ("e", "noa_e")):
        adv = "c_ga" if p == "c" else "e_adv"
        FM.row(f"{p}_noa", f"Ativo operacional líquido EoP | {'Raízen S.A.' if p == 'c' else 'Raízen Energia'}", "R$ mm",
               vals=lambda y, p=p, noa=noa: (f"={D_(noa)}" if y == OPEN else
                                               f"={xp(p+'_noa', y)}+{x(p+'_capm', y)}+{x(p+'_cape', y)}-{x(p+'_da', y)}+{x(p+'_wc', y)}+{x('c_cred', y) if p == 'c' else '0'}-{x(p+'_sale', y)}") if y >= OPEN else None)
    FM.blank()
    FM.sub("Patrimônio Líquido")
    for p in ("c", "e"):
        FM.row(f"{p}_eq", f"Patrimônio líquido EoP | {'Raízen S.A.' if p == 'c' else 'Raízen Energia'}", "R$ mm",
               vals=lambda y, p=p: (f"={x(p+'_cash', y)}+{x(p+'_noa', y)}-{x(p+'_tit', y)}-{x(p+'_ns', y)}-{x(p+'_rv', y)}" if y == OPEN else
                                    f"={xp(p+'_eq', y)}+{x(p+'_ni', y)}") if y >= OPEN else None)
    FM.note("2027E: PL pro forma no closing (ativo − dívida), após conversão de 45% dos créditos em units e aporte da Shell.")
    FM.blank()

    # ---------------- DRE
    FM.sec("DRE")
    FM.row("rev", "Receita líquida", "R$ mm", vals=lambda y: (H("DRE", PD, "rec")[y] if y in HIST else f"={x('c_rev', y)}+{x('e_rev', y)}"), style="bold",
           vfont=lambda y: FBLUE if y in HIST else FB)
    FM.row("rev_g", "% growth", "%", vals=lambda y: f"={x('rev', y)}/{xp('rev', y)}-1" if y > 2023 else None, fmt=PCT, style="grey")
    FM.row("ebitda_h", "EBITDA contábil (EBIT + D&A + impairments − ganhos não recorrentes)", "R$ mm",
           vals=lambda y: (f"=DRE!{hcol[y]}{PD['ebit']}+DRE!{hcol[y]}{PD['da']}-DRE!{hcol[y]}{PD['ode']}-DRE!{hcol[y]}{PD['ori']}" if y in HIST else None),
           vfont=FBLUE)
    FM.row("lease_h", "(-) Arrendamentos pagos (ajuste para pré-IFRS 16)", "R$ mm", vals=lambda y: f"=DRE!{hcol[y]}{PD['lease']}" if y in HIST else None, vfont=FBLUE)
    FM.row("c_ebitda2", "   EBITDA Raízen S.A. (Distribuição)", "R$ mm", vals=lambda y: f"={x('c_ebitda', y)}" if y >= OPEN else None)
    FM.row("e_ebitda2", "   EBITDA Raízen Energia", "R$ mm", vals=lambda y: f"={x('e_ebitda', y)}" if y >= OPEN else None)
    FM.row("ebitda", "EBITDA ajustado (pré-IFRS 16)", "R$ mm",
           vals=lambda y: (f"={x('ebitda_h', y)}+{x('lease_h', y)}" if y in HIST else f"={x('c_ebitda2', y)}+{x('e_ebitda2', y)}"), style="bold")
    FM.row("ebitda_m", "Margem EBITDA", "%", vals=lambda y: f"={x('ebitda', y)}/{x('rev', y)}", fmt=PCT, style="grey")
    FM.row("oth", "(-) G&A corporativo / efeitos adversos (fora do EBITDA)", "R$ mm", vals=lambda y: f"=-({x('c_ga', y)}+{x('e_adv', y)})" if y in P else None)
    FM.row("da", "(-) D&A", "R$ mm", vals=lambda y: (f"=-DRE!{hcol[y]}{PD['da']}" if y in HIST else (f"=-({x('c_da', y)}+{x('e_da', y)})" if y in P else None)),
           vfont=lambda y: FBLUE if y in HIST else F)
    FM.row("ebit", "EBIT", "R$ mm", vals=lambda y: (f"=DRE!{hcol[y]}{PD['ebit']}" if y in HIST else (f"={x('ebitda', y)}+{x('oth', y)}+{x('da', y)}" if y in P else None)),
           style="bold", vfont=lambda y: FBLUE if y in HIST else FB)
    FM.row("rf2", "Resultado financeiro", "R$ mm", vals=lambda y: f"={x('rf', y)}" if y != OPEN else None)
    FM.row("ebt", "Resultado antes dos tributos", "R$ mm", vals=lambda y: f"={x('ebit', y)}+{x('rf2', y)}" if y != OPEN else None, style="bold")
    FM.row("ir", "IR/CS", "R$ mm", vals=lambda y: (f"=DRE!{hcol[y]}{PD['ir']}" if y in HIST else (f"=-({x('c_tax', y)}+{x('e_tax', y)})" if y in P else None)),
           vfont=lambda y: FBLUE if y in HIST else F)
    FM.row("disc", "Operações descontinuadas", "R$ mm", vals=lambda y: (f"=DRE!{hcol[y]}{PD['disc']}" if y in HIST else ("=0" if y in P else None)), vfont=lambda y: FBLUE if y in HIST else F)
    FM.row("ni", "Lucro (prejuízo) líquido", "R$ mm", vals=lambda y: f"={x('ebt', y)}+{x('ir', y)}+{x('disc', y)}" if y != OPEN else None, style="bold")
    FM.row("ni_m", "Margem líquida", "%", vals=lambda y: f"={x('ni', y)}/{x('rev', y)}" if y != OPEN else None, fmt=PCT, style="grey")
    for p in ("c", "e"):
        ent = "Raízen S.A." if p == "c" else "Raízen Energia"
        adv = f"{x('c_ga', 0)}" if False else None
        FM.row(f"{p}_ni", f"   Lucro líquido {ent}", "R$ mm",
               vals=lambda y, p=p: (f"={x(p+'_ebitda', y)}-{x('c_ga' if p == 'c' else 'e_adv', y)}-{x(p+'_da', y)}+{x(p+'_int_t', y)}+{x(p+'_int_ns', y)}+{x(p+'_int_rv', y)}+{x(p+'_fin', y)}-{x(p+'_tax', y)}") if y in P else None)
    FM.note("Histórico: DRE contábil (IFRS 16). Projeção: visão gerencial pré-IFRS 16 por entidade. 2027E: ano do evento (RE e closing), sem DRE abaixo do EBITDA.")
    FM.blank()

    # ---------------- Balanço
    FM.sec("Balanço Patrimonial (capital empregado)")
    hb = lambda k: {y: f"=BP!{hcol[y]}{PB[k]}" for y in HIST}
    FM.row("bs_cash", "Caixa e equivalentes (inclui caixa restrito)", "R$ mm",
           vals=lambda y: (f"=BP!{hcol[y]}{PB['cx']}+BP!{hcol[y]}{PB['cxr']}" if y in HIST else f"={x('c_cash', y)}+{x('e_cash', y)}"), vfont=lambda y: FBLUE if y in HIST else F)
    FM.row("bs_noa", "Ativo operacional líquido (ativo − caixa − passivos operacionais)", "R$ mm",
           vals=lambda y: (f"=BP!{hcol[y]}{PB['at']}-{x('bs_cash', y)}-(BP!{hcol[y]}{PB['pt']}-BP!{hcol[y]}{PB['pl']}-BP!{hcol[y]}{PB['ecp']}-BP!{hcol[y]}{PB['elp']})" if y in HIST
                           else f"={x('c_noa', y)}+{x('e_noa', y)}"), vfont=lambda y: FBLUE if y in HIST else F)
    FM.row("bs_ce", "Capital empregado", "R$ mm", vals=lambda y: f"={x('bs_cash', y)}+{x('bs_noa', y)}", style="bold")
    FM.row("bs_loan", "Empréstimos e financiamentos (antes da RE)", "R$ mm",
           vals=lambda y: (f"=BP!{hcol[y]}{PB['ecp']}+BP!{hcol[y]}{PB['elp']}" if y in HIST else "=0"), vfont=lambda y: FBLUE if y in HIST else F)
    FM.row("bs_rsa", "Títulos RSA", "R$ mm", vals=lambda y: f"={x('c_tit', y)}" if y >= OPEN else None)
    FM.row("bs_resa", "Títulos RESA", "R$ mm", vals=lambda y: f"={x('e_tit', y)}" if y >= OPEN else None)
    FM.row("bs_ns", "Dívida não sujeita à RE", "R$ mm", vals=lambda y: f"={x('c_ns', y)}+{x('e_ns', y)}" if y >= OPEN else None)
    FM.row("bs_rev", "Refinanciamento (revolver)", "R$ mm", vals=lambda y: f"={x('c_rv', y)}+{x('e_rv', y)}" if y >= OPEN else None)
    FM.row("bs_debt", "Dívida bruta", "R$ mm", vals=lambda y: f"=SUM({YC[y]}{FM('bs_loan')}:{YC[y]}{FM('bs_rev')})", style="bold")
    FM.row("bs_pl", "Patrimônio líquido", "R$ mm", vals=lambda y: (f"=BP!{hcol[y]}{PB['pl']}" if y in HIST else f"={x('c_eq', y)}+{x('e_eq', y)}"),
           style="bold", vfont=lambda y: FBLUE if y in HIST else FB)
    FM.row("bs_tot", "Dívida + patrimônio líquido", "R$ mm", vals=lambda y: f"={x('bs_debt', y)}+{x('bs_pl', y)}", style="bold")
    FM.row("bs_chk", "Balance check", "R$ mm", vals=lambda y: f"=ROUND({x('bs_ce', y)}-{x('bs_tot', y)},2)", fmt=NUM1, style="grey")
    FM.blank()

    # ---------------- Fluxo de caixa
    FM.sec("Fluxo de Caixa")
    hf = lambda k, y: f"=DFC!{hcol[y]}{PF_[k]}"
    oc = lambda k: f"='Support-->'!E{S[k]}"
    FM.row("cf_ebitda", "EBITDA ajustado (pré-IFRS 16)", "R$ mm", vals=lambda y: (oc("oc_ebitda") if y == OPEN else (f"={x('ebitda', y)}" if y in P else None)),
           vfont=lambda y: FGREEN if y == OPEN else F)
    FM.row("cf_cred", "(-) Créditos fiscais não caixa (Raízen S.A.)", "R$ mm", vals=lambda y: f"=-{x('c_cred', y)}" if y in P else None)
    FM.row("cf_oth", "(-) G&A corporativo / efeitos adversos", "R$ mm", vals=lambda y: f"={x('oth', y)}" if y in P else None)
    FM.row("cf_wc", "(-) Capital de giro, outros ativos e passivos", "R$ mm", vals=lambda y: (oc("oc_wc") if y == OPEN else (f"=-({x('c_wc', y)}+{x('e_wc', y)})" if y in P else None)),
           vfont=lambda y: FGREEN if y == OPEN else F)
    FM.row("cf_tax", "(-) IR/CS", "R$ mm", vals=lambda y: f"={x('ir', y)}" if y in P else None)
    FM.row("cfo", "Fluxo de caixa das atividades operacionais", "R$ mm",
           vals=lambda y: (hf("cfo", y) if y in HIST else (oc("oc_cfo") if y == OPEN else f"=SUM({YC[y]}{FM('cf_ebitda')}:{YC[y]}{FM('cf_tax')})")),
           style="bold", vfont=lambda y: FBLUE if y in HIST else (FGREEN if y == OPEN else FB))
    FM.row("cf_capex", "(-) Capex (manutenção + expansão)", "R$ mm",
           vals=lambda y: (f"=DFC!{hcol[y]}{PF_['capex']}+DFC!{hcol[y]}{PF_['plant']}" if y in HIST else (oc("oc_capex") if y == OPEN else
                           f"=-({x('c_capm', y)}+{x('c_cape', y)}+{x('e_capm', y)}+{x('e_cape', y)})")), vfont=lambda y: FBLUE if y in HIST else (FGREEN if y == OPEN else F))
    FM.row("cf_sale", "(+) Venda de ativos", "R$ mm", vals=lambda y: (oc("oc_div") if y == OPEN else (f"={x('c_sale', y)}+{x('e_sale', y)}" if y in P else None)),
           vfont=lambda y: FGREEN if y == OPEN else F)
    FM.row("fcff", "Free cash flow to firm (pré-IFRS 16)", "R$ mm",
           vals=lambda y: (f"={x('cfo', y)}+{x('cf_capex', y)}" if y in HIST else (oc("oc_fcff") if y == OPEN else f"={x('cfo', y)}+{x('cf_capex', y)}+{x('cf_sale', y)}")),
           style="bold", vfont=lambda y: FGREEN if y == OPEN else FB)
    FM.row("cf_int", "(-) Juros pagos em caixa", "R$ mm",
           vals=lambda y: (f"=DFC!{hcol[y]}{PF_['jur']}" if y in HIST else (f"=-({x('c_icash', y)}+{x('e_icash', y)})+{x('c_int_ns', y)}+{x('e_int_ns', y)}+{x('c_int_rv', y)}+{x('e_int_rv', y)}" if y in P else None)),
           vfont=lambda y: FBLUE if y in HIST else F)
    FM.row("cf_lease", "(-) Arrendamentos (histórico IFRS 16)", "R$ mm", vals=lambda y: f"=DFC!{hcol[y]}{PF_['arr']}" if y in HIST else None, vfont=FBLUE)
    FM.row("cf_fin", "(+) Receita financeira", "R$ mm", vals=lambda y: (oc("oc_fin") if y == OPEN else (f"={x('c_fin', y)}+{x('e_fin', y)}" if y in P else None)),
           vfont=lambda y: FGREEN if y == OPEN else F)
    FM.row("cf_spec", "(+/-) Itens do ano do evento: transação tributária, aporte Shell, ACCs", "R$ mm",
           vals=lambda y: f"='Support-->'!E{S['oc_tax']}+'Support-->'!E{S['oc_shell']}+'Support-->'!E{S['oc_acc']}" if y == OPEN else None, vfont=FGREEN)
    FM.row("cf_prep", "(-) Pré-pagamento RESA (dez/26)", "R$ mm", vals=lambda y: f"=-{D_('prepay')}" if y == OPEN else None, vfont=FGREEN)
    FM.row("cf_nsam", "(-) Amortização da dívida não sujeita", "R$ mm",
           vals=lambda y: f"=-MIN({xp('c_ns', y)},{x('c_nsam', y)})-MIN({xp('e_ns', y)},{x('e_nsam', y)})" if y in P else None)
    FM.row("cf_due", "(-) Vencimentos pagos dos títulos", "R$ mm",
           vals=lambda y: f"={x('c_due', y)}+{x('c_unpaid', y)}+{x('e_due', y)}+{x('e_unpaid', y)}" if y in P else None)
    FM.row("cf_pre", "(-) Pré-pagamentos (cash sweep e venda de ativos)", "R$ mm",
           vals=lambda y: f"={x('c_sweep', y)}+{x('c_asw', y)}+{x('e_sweep', y)}+{x('e_asw', y)}" if y in P else None)
    FM.row("cf_rev", "(+/-) Refinanciamento (revolver), líquido", "R$ mm",
           vals=lambda y: f"={x('c_draw', y)}+{x('c_rvrep', y)}+{x('e_draw', y)}+{x('e_rvrep', y)}" if y in P else None)
    FM.row("cf_cff", "Fluxo de caixa das atividades de financiamento (histórico)", "R$ mm", vals=lambda y: hf("cff", y) if y in HIST else None, vfont=FBLUE)
    FM.row("cf_cfi_oth", "Outros fluxos de investimento (histórico)", "R$ mm",
           vals=lambda y: f"=DFC!{hcol[y]}{PF_['cfi']}-DFC!{hcol[y]}{PF_['capex']}-DFC!{hcol[y]}{PF_['plant']}" if y in HIST else None, vfont=FBLUE)
    FM.row("dcash", "Variação de caixa", "R$ mm",
           vals=lambda y: (f"={x('cfo', y)}+{x('cf_capex', y)}+{x('cf_cfi_oth', y)}+{x('cf_cff', y)}" if y in HIST else
                           (f"={x('fcff', y)}+{x('cf_fin', y)}+{x('cf_spec', y)}+{x('cf_prep', y)}" if y == OPEN else
                            f"={x('fcff', y)}+{x('cf_int', y)}+{x('cf_fin', y)}+{x('cf_nsam', y)}+{x('cf_due', y)}+{x('cf_pre', y)}+{x('cf_rev', y)}")), style="bold")
    FM.row("cash_eop", "Caixa EoP", "R$ mm", vals=lambda y: (f"={x('bs_cash', y)}"), style="bold")
    FM.row("cash_chk", "Check: caixa EoP − (caixa BoP + variação)", "R$ mm",
           vals=lambda y: f"=ROUND({x('cash_eop', y)}-({xp('cash_eop', y)}+{x('dcash', y)}),0)" if y in P else None, fmt=NUM, style="grey")
    FM.note("2027E: fluxo da safra 26/27 da companhia (blowout out/26), ex-Argentina; o caixa no closing é dividido entre as entidades na aba DCF.")
    FM.blank()

    # ---------------- Indicadores e análise de balanço
    FM.sec("Indicadores")
    FM.row("i_debt", "Dívida bruta", "R$ mm", vals=lambda y: f"={x('bs_debt', y)}")
    FM.row("i_cash", "Caixa", "R$ mm", vals=lambda y: f"={x('bs_cash', y)}")
    FM.row("i_nd", "Dívida líquida", "R$ mm", vals=lambda y: f"={x('i_debt', y)}-{x('i_cash', y)}", style="bold")
    FM.row("i_lev", "Dívida líquida / EBITDA (pré-IFRS 16)", "x", vals=lambda y: f"=IFERROR({x('i_nd', y)}/{x('ebitda', y)},0)", fmt=MULT)
    FM.row("i_lev_c", "Dívida líquida / EBITDA | Raízen S.A.", "x",
           vals=lambda y: f"=IFERROR(({x('c_tit', y)}+{x('c_ns', y)}+{x('c_rv', y)}-{x('c_cash', y)})/{x('c_ebitda', y)},0)" if y >= OPEN else None, fmt=MULT)
    FM.row("i_lev_e", "Dívida líquida / EBITDA | Raízen Energia", "x",
           vals=lambda y: f"=IFERROR(({x('e_tit', y)}+{x('e_ns', y)}+{x('e_rv', y)}-{x('e_cash', y)})/{x('e_ebitda', y)},0)" if y >= OPEN else None, fmt=MULT)
    FM.row("i_cov", "EBITDA / juros pagos", "x", vals=lambda y: f"=IFERROR(-{x('ebitda', y)}/{x('cf_int', y)},0)" if y != OPEN else None, fmt=MULT)
    FM.row("i_dlpl", "Dívida líquida / PL", "x", vals=lambda y: f'=IF({x("bs_pl", y)}>0,{x("i_nd", y)}/{x("bs_pl", y)},"PL<0")', fmt=MULT)
    FM.blank()
    FM.sub("Análise de balanço (histórico)")
    bpr = lambda k, y: f"BP!{hcol[y]}{PB[k]}"
    FM.row("ab_lc", "Liquidez corrente", "x", vals=lambda y: f"={bpr('ac', y)}/{bpr('pc', y)}" if y in HIST else None, fmt=NUM2)
    FM.row("ab_ls", "Liquidez seca", "x", vals=lambda y: f"=({bpr('ac', y)}-{bpr('est', y)}-{bpr('bio', y)})/{bpr('pc', y)}" if y in HIST else None, fmt=NUM2)
    FM.row("ab_pmp", "Prazo de fornecedores (dias de receita)", "dias", vals=lambda y: f"={bpr('forn', y)}/{x('rev', y)}*365" if y in HIST else None)
    FM.row("ab_cc", "Ciclo de caixa (recebimento + estoques − fornecedores)", "dias",
           vals=lambda y: f"=({bpr('cr', y)}+{bpr('est', y)}-{bpr('forn', y)})/{x('rev', y)}*365" if y in HIST else None)
    FM.row("ab_forn", "Fornecedores (inclui convênios / risco sacado)", "R$ mm", vals=lambda y: f"={bpr('forn', y)}" if y in HIST else None, vfont=FBLUE)
    FM.row("ab_conv", "Fluxo de convênios com fornecedores no ano", "R$ mm", vals=lambda y: f"=DFC!{hcol[y]}{PF_['conv']}" if y in HIST else None, vfont=FBLUE)
    FM.row("ab_adc", "Fluxo de adiantamentos de clientes no ano", "R$ mm", vals=lambda y: f"=DFC!{hcol[y]}{PF_['adc']}" if y in HIST else None, vfont=FBLUE)
    FM.row("ab_trib", "Tributos a recuperar (CP + LP)", "R$ mm", vals=lambda y: f"={bpr('tr', y)}+N({bpr('trl', y)})" if y in HIST else None)
    FM.row("ab_dta", "IR/CS diferido ativo", "R$ mm", vals=lambda y: f"=N({bpr('dta', y)})" if y in HIST else None)
    FM.row("ab_bio", "Ativos biológicos", "R$ mm", vals=lambda y: f"={bpr('bio', y)}" if y in HIST else None)
    FM.row("ab_ppe", "Imobilizado + intangível", "R$ mm", vals=lambda y: f"={bpr('imo', y)}+{bpr('int', y)}" if y in HIST else None)
    FM.row("ab_z", "Altman Z'' (3,25 + 6,56·X1 + 3,26·X2 + 6,72·X3 + 1,05·X4)", "score",
           vals=lambda y: (f"=3.25+6.56*({bpr('ac', y)}-{bpr('pc', y)})/{bpr('at', y)}+3.26*({bpr('pl', y)}-{bpr('cap', y)})/{bpr('at', y)}"
                           f"+6.72*{x('ebit', y)}/{bpr('at', y)}+1.05*{bpr('pl', y)}/({bpr('pc', y)}+{bpr('pnc', y)})") if y in HIST else None, fmt=NUM2, style="bold")
    FM.row("ab_zz", "Zona (> 2,6 segura · 1,1-2,6 cinzenta · < 1,1 distress)", "",
           vals=lambda y: f'=IF({x("ab_z", y)}>2.6,"segura",IF({x("ab_z", y)}>1.1,"cinzenta","distress"))' if y in HIST else None, fmt="@", style="grey")
    FM.blank()
    FM.sub("Leitura do balanço")
    for t in ["1. Crise de liquidez antes de solvência: convênios com fornecedores (−R$ 9,5 bi em 2026A) e adiantamentos de clientes (−R$ 8,5 bi em 2025-26A) se desfizeram",
              "   após os rebaixamentos, um aperto de ~R$ 20 bi fora da dívida bruta. Para crédito, esses passivos são dívida.",
              "2. Dívida líquida de ~R$ 30 bi (2023A) para ~R$ 57 bi (set/26) com EBITDA pré-IFRS 16 caindo de ~R$ 13 bi para ~R$ 7,4 bi: 6,2x em 2025A e 8,2x em 2026A.",
              "3. PL de +R$ 18 bi para −R$ 11,5 bi (impairments de R$ 12,5 bi e baixa do IR diferido). Os créditos tributários (~R$ 11,6 bi) viraram o principal ativo não operacional.",
              "4. O Z'' ficou em zona segura até 2025A: o capital de giro financiado por fornecedores inflava a liquidez. Só acusou distress em 2026A.",
              "5. Arrendamentos (IFRS 16) de R$ 3,5-4,2 bi/ano ficam fora da dívida líquida; a alavancagem pós-IFRS 16 subestima o risco."]:
        FM.note(t)
    FM.build()
    fm.freeze_panes = "E4"
    fm["B4"], fm["B5"], fm["B6"], fm["B7"], fm["B8"], fm["B9"] = ("Balance check", "IPCA", "CDI", "Taxa do refinanciamento (CDI + spread)",
                                                                  "Cenário ativo (aba Recovery)", "Closing do plano (flag)")
    for rr in range(4, 10):
        fm[f"B{rr}"].font = FG
    for rr in (5, 6, 7):
        fm[f"C{rr}"] = "%"
        fm[f"C{rr}"].font = FG
    fm["D7"] = f"={D_('rev_sp')}"
    fm["D7"].font, fm["D7"].number_format = FGREEN, PCT2
    fm["D8"] = f"={RVd('scn')}"
    fm["D8"].font = FGREEN
    for y in YEARS:
        c = YC[y]
        fm[f"{c}4"] = f"={c}{FM('bs_chk')}"
        fm[f"{c}5"] = f"=Macro!{fy_macro(y)}11"
        fm[f"{c}6"] = f"=Macro!{fy_macro(y)}14"
        fm[f"{c}7"] = f"={c}6+$D$7"
        fm[f"{c}9"] = f"=IF({c}$3={D_('yr')},1,0)"
        for rr, fmt in ((4, NUM1), (5, PCT), (6, PCT), (7, PCT), (9, "0")):
            fm[f"{c}{rr}"].number_format = fmt
            fm[f"{c}{rr}"].font = FI

    # ------------------------------------------------------------------------------------------- DCF (FCFF por entidade)
    fmx = lambda k, y: f"='Fin model'!{YC[y]}{FM(k)}"
    for p, ent, wcol in (("c", "Raízen S.A. (Distribuição)", "C"), ("e", "Raízen Energia", "D")):
        DCF.sec(f"FCFF | {ent} | cenário ativo")
        DCF.row(f"{p}_ebitda", "EBITDA ajustado (pré-IFRS 16)", "R$ mm", vals=lambda y, p=p: fmx(p + "_ebitda", y), vfont=FGREEN)
        if p == "c":
            DCF.row("c_cred", "(-) Créditos fiscais não caixa", "R$ mm", vals=lambda y: f"=-'Fin model'!{YC[y]}{FM('c_cred')}", vfont=FGREEN)
            DCF.row("c_oth", "(-) G&A corporativo", "R$ mm", vals=lambda y: f"=-'Fin model'!{YC[y]}{FM('c_ga')}", vfont=FGREEN)
        else:
            DCF.row("e_cred", "(-) Itens não caixa", "R$ mm", vals=lambda y: "=0")
            DCF.row("e_oth", "(-) Efeitos adversos / forfaiting", "R$ mm", vals=lambda y: f"=-'Fin model'!{YC[y]}{FM('e_adv')}", vfont=FGREEN)
        DCF.row(f"{p}_wc", "(+/-) Capital de giro", "R$ mm", vals=lambda y, p=p: f"=-'Fin model'!{YC[y]}{FM(p + '_wc')}", vfont=FGREEN)
        DCF.row(f"{p}_tax", "(-) IR/CS", "R$ mm", vals=lambda y, p=p: f"=-'Fin model'!{YC[y]}{FM(p + '_tax')}", vfont=FGREEN)
        DCF.row(f"{p}_capex", "(-) CAPEX", "R$ mm", vals=lambda y, p=p: f"=-'Fin model'!{YC[y]}{FM(p + '_capm')}-'Fin model'!{YC[y]}{FM(p + '_cape')}", vfont=FGREEN)
        DCF.row(f"{p}_sale", "(+) Venda de ativos", "R$ mm", vals=lambda y, p=p: f"='Fin model'!{YC[y]}{FM(p + '_sale')}", vfont=FGREEN)
        DCF.row(f"{p}_fcff", "Free cash flow to firm (FCFF)", "R$ mm",
                vals=lambda y, p=p: f"=SUM({DC[y]}{DCF(p + '_ebitda')}:{DC[y]}{DCF(p + '_sale')})", style="bold")
        DCF.row(f"{p}_t", "Período (anos desde o closing)", "", vals=lambda y: y - 2027, fmt="0.00")
        DCF.row(f"{p}_wacc", "WACC", "%", d=f"=WACC!{wcol}10", dfmt=PCT, dfont=FGREEN,
                vals=lambda y, p=p: f"=1/(1+$D${DCF(p + '_wacc')})^{DC[y]}{DCF(p + '_t')}", fmt="0.000")
        DCF.row(f"{p}_dfcff", "FCFF descontado", "R$ mm", vals=lambda y, p=p: f"={DC[y]}{DCF(p + '_fcff')}*{DC[y]}{DCF(p + '_wacc')}", style="bold")
        DCF.row(f"{p}_g", "Crescimento na perpetuidade (nominal)", "%", d=0.045, dfmt=PCT, din=True)
        DCF.row(f"{p}_tv", "Valor terminal (Gordon sobre FCFF 2035E)", "R$ mm",
                d=lambda p=p: f"=L{DCF(p + '_fcff')}*(1+D{DCF(p + '_g')})/(D{DCF(p + '_wacc')}-D{DCF(p + '_g')})")
        DCF.row(f"{p}_sum", "(+) Soma FCFF descontado", "R$ mm", d=lambda p=p: f"=SUM(E{DCF(p + '_dfcff')}:L{DCF(p + '_dfcff')})")
        DCF.row(f"{p}_pvtv", "(+) VP valor terminal", "R$ mm", d=lambda p=p: f"=D{DCF(p + '_tv')}*L{DCF(p + '_wacc')}")
        DCF.row(f"{p}_ev", "EV DCF (31/03/2027)", "R$ mm", d=lambda p=p: f"=D{DCF(p + '_sum')}+D{DCF(p + '_pvtv')}", style="bold")
        DCF.row(f"{p}_evm", "Memo: EV por múltiplo (EBITDA 2028E × " + ("EV/EBITDA do cenário)" if p == "c" else "5,0x)"), "R$ mm",
                d=lambda p=p: f"=E{DCF(p + '_ebitda')}*{RVd('s_mult')}" if p == "c" else f"=E{DCF(p + '_ebitda')}*5")
        DCF.row(f"{p}_conv", "Memo: conversão FCFF / EBITDA", "%",
                vals=lambda y, p=p: f"=IFERROR({DC[y]}{DCF(p + '_fcff')}/{DC[y]}{DCF(p + '_ebitda')},0)", fmt=PCT, style="grey")
        DCF.row(f"{p}_tvev", "Memo: valor terminal / EV", "%", d=lambda p=p: f"=IFERROR(D{DCF(p + '_pvtv')}/D{DCF(p + '_ev')},0)", dfmt=PCT)
        DCF.blank()
    DCF.build()
    dc.freeze_panes = "E4"

    # ------------------------------------------------------------------------------------------- Capacidade de pagamento
    cp = wb.create_sheet("Capacidade de pagamento")
    header(cp, "Raízen - Capacidade de pagamento dos títulos do plano",
           "R$ milhões. FCFF do Fin model contra o serviço dos títulos RSA/RESA e da dívida fora do plano, por entidade", PROJ, lambda y: YE, zoom=75)
    CP = Sheet(cp, 5, DC)
    CP.sec("Premissas")
    CP.row("liq_c", "Liquidez de partida no closing: Raízen S.A.", "R$ mm", d=f"='Fin model'!I{FM('c_cash')}", dfont=FGREEN)
    CP.row("liq_e", "Liquidez de partida no closing: Raízen Energia", "R$ mm", d=f"='Fin model'!I{FM('e_cash')}", dfont=FGREEN)
    CP.row("wacc", "Taxa para valor presente das obrigações (WACC Raízen S.A.)", "%", d="=WACC!C10", dfmt=PCT, dfont=FGREEN)
    for p, ent, tit in (("c", "Raízen S.A.", "RSA"), ("e", "Raízen Energia", "RESA")):
        CP.sub(f"Fluxos anuais | {ent} (títulos {tit})")
        CP.row(f"{p}_fcff", "Free cash flow to firm (FCFF)", "R$ mm", vals=lambda y, p=p: fmx(p + "_fcff", y), vfont=FGREEN, style="bold")
        CP.row(f"{p}_int", f"(-) Juros dos títulos {tit} em caixa", "R$ mm", vals=lambda y, p=p: f"=-'Fin model'!{YC[y]}{FM(p + '_icash')}", vfont=FGREEN)
        CP.row(f"{p}_pik", f"Memo: juros capitalizados (PIK)", "R$ mm", vals=lambda y, p=p: f"='Fin model'!{YC[y]}{FM(p + '_pik')}", vfont=FGREEN, style="grey")
        CP.row(f"{p}_due", f"(-) Vencimento programado dos títulos {tit}", "R$ mm", vals=lambda y, p=p: f"='Fin model'!{YC[y]}{FM(p + '_due')}", vfont=FGREEN)
        CP.row(f"{p}_svc", f"Serviço dos títulos {tit}", "R$ mm", vals=lambda y, p=p: f"={DC[y]}{CP(p + '_int')}+{DC[y]}{CP(p + '_due')}", style="bold")
        CP.row(f"{p}_ns", "(-) Dívida não sujeita e refinanciamento (juros + amortização)", "R$ mm",
               vals=lambda y, p=p: f"='Fin model'!{YC[y]}{FM(p + '_int_ns')}+'Fin model'!{YC[y]}{FM(p + '_int_rv')}-MIN('Fin model'!{YC[y-1]}{FM(p + '_ns')},'Fin model'!{YC[y]}{FM(p + '_nsam')})",
               vfont=FGREEN)
        CP.row(f"{p}_tot", "Serviço total", "R$ mm", vals=lambda y, p=p: f"={DC[y]}{CP(p + '_svc')}+{DC[y]}{CP(p + '_ns')}", style="bold")
        CP.row(f"{p}_cov", f"Cobertura do serviço dos títulos {tit} pelo FCFF (x)", "x",
               vals=lambda y, p=p: f'=IF({DC[y]}{CP(p + "_svc")}=0,"n.a.",{DC[y]}{CP(p + "_fcff")}/-{DC[y]}{CP(p + "_svc")})', fmt='0.00"x";\\(0.00"x"\\);\\-')
        CP.row(f"{p}_covt", "Cobertura do serviço total pelo FCFF (x)", "x",
               vals=lambda y, p=p: f'=IF({DC[y]}{CP(p + "_tot")}=0,"n.a.",{DC[y]}{CP(p + "_fcff")}/-{DC[y]}{CP(p + "_tot")})', fmt='0.00"x";\\(0.00"x"\\);\\-')
        CP.row(f"{p}_after", "FCFF após serviço total", "R$ mm", vals=lambda y, p=p: f"={DC[y]}{CP(p + '_fcff')}+{DC[y]}{CP(p + '_tot')}")
        CP.row(f"{p}_ref", "Refinanciamento sacado no ano", "R$ mm", vals=lambda y, p=p: f"='Fin model'!{YC[y]}{FM(p + '_draw')}", vfont=FGREEN)
        CP.row(f"{p}_swp", "Cash sweep pago aos títulos", "R$ mm", vals=lambda y, p=p: f"=-'Fin model'!{YC[y]}{FM(p + '_sweep')}", vfont=FGREEN)
        CP.row(f"{p}_unp", "Vencimento não pago", "R$ mm", vals=lambda y, p=p: f"='Fin model'!{YC[y]}{FM(p + '_unpaid')}", vfont=FGREEN)
        CP.row(f"{p}_liq", "Caixa EoP", "R$ mm", vals=lambda y, p=p: f"='Fin model'!{YC[y]}{FM(p + '_cash')}", vfont=FGREEN, style="bold")
        CP.blank()
    CP.sec("Resumo")
    for p, ent, tit in (("c", "Raízen S.A.", "RSA"), ("e", "Raízen Energia", "RESA")):
        CP.row(f"{p}_r1", f"{ent}: serviço dos títulos {tit} 2028-35E (nominal)", "R$ mm", d=lambda p=p: f"=-SUM(E{CP(p + '_svc')}:L{CP(p + '_svc')})")
        CP.row(f"{p}_r2", f"{ent}: FCFF acumulado 2028-35E", "R$ mm", d=lambda p=p: f"=SUM(E{CP(p + '_fcff')}:L{CP(p + '_fcff')})")
        CP.row(f"{p}_r3", f"{ent}: menor cobertura do serviço total (x)", "x", d=lambda p=p: f"=MIN(E{CP(p + '_covt')}:L{CP(p + '_covt')})", dfmt='0.00"x";\\(0.00"x"\\);\\-')
        CP.row(f"{p}_r4", f"{ent}: anos com FCFF abaixo do serviço total", "#", d=lambda p=p: f"=SUMPRODUCT(--(E{CP(p + '_after')}:L{CP(p + '_after')}<0))", dfmt="0")
        CP.row(f"{p}_r5", f"{ent}: refinanciamento necessário (pico do revolver)", "R$ mm", d=lambda p=p: f"=MAX('Fin model'!J{FM(p + '_rv')}:Q{FM(p + '_rv')})", style="bold")
        CP.row(f"{p}_r6", f"{ent}: principal dos títulos não pago no horizonte", "R$ mm", d=lambda p=p: f"=SUM(E{CP(p + '_unp')}:L{CP(p + '_unp')})", style="bold")
    CP.blank()
    CP.sub("Notas")
    for t in ["1. FCFF desalavancado e pré-IFRS 16, já líquido de créditos fiscais não caixa (Raízen S.A.) e de efeitos adversos (Raízen Energia).",
              "2. Os vencimentos de 2032-35 são pagos com caixa e, no que faltar, com refinanciamento limitado pela alavancagem (aba DCF).",
              "3. Cash sweep semestral aproximado no fim de cada ano-safra; RSA: caixa acima de R$ 3,5 bi (IPCA); RESA: tabela do Anexo I.",
              "4. Títulos resgatáveis ao par sem prêmio; o PIK da RESA (3 anos, cupom + 2%) aumenta o principal a vencer."]:
        CP.note(t)
    CP.build()
    cp.freeze_panes = "E4"

    # ------------------------------------------------------------------------------------------- Recovery (resto)
    RV.blank()
    RV.sec("Fluxos aos credores dos títulos (R$ mm, por ano-safra)")
    for p, tit in (("c", "RSA"), ("e", "RESA")):
        RV.row(f"{p}_flow", f"Fluxo aos credores {tit} (Fin model)", "R$ mm", vals=lambda y, p=p: fmx(p + "_flow", y), vfont=FGREEN)
        RV.row(f"{p}_term", f"(+) Recovery do principal {tit} remanescente em 2035E", "R$ mm",
               vals=lambda y, p=p: f"='Fin model'!Q{FM(p + '_tit')}*$D${RV('rec_def')}" if y == 2035 else "=0")
        if p == "c":
            ylab = (f"=(DCF!$D${DCF('w_usd')}*($D${RV('y_rsa_usd')}+$D${RV('s_y')})+DCF!$D${DCF('w_brl')}*('Fin model'!J6+$D${RV('ys_rsa_brl')}+$D${RV('s_y')})"
                    f"+DCF!$D${DCF('w_eur')}*($D${RV('y_rsa_eur')}+$D${RV('s_y')}))/(DCF!$D${DCF('w_usd')}+DCF!$D${DCF('w_brl')}+DCF!$D${DCF('w_eur')})")
        else:
            ylab = (f"=(DCF!$D${DCF('w_usd')}*$D${RV('y_resa_usd')}+DCF!$D${DCF('w_brl')}*$D${RV('y_resa_brl')}+DCF!$D${DCF('w_eur')}*$D${RV('y_resa_eur')})"
                    f"/(DCF!$D${DCF('w_usd')}+DCF!$D${DCF('w_brl')}+DCF!$D${DCF('w_eur')})")
        RV.row(f"{p}_y", f"Yield exigido {tit} (ponderado por moeda) e fator de desconto", "%", d=ylab, dfmt=PCT2,
               vals=lambda y, p=p: f"=1/(1+$D${RV(p + '_y')})^({y}-2027)", fmt="0.000")
        RV.row(f"{p}_pv", f"VP dos fluxos {tit}", "R$ mm",
               vals=lambda y, p=p: f"=({DC[y]}{RV(p + '_flow')}+{DC[y]}{RV(p + '_term')})*{DC[y]}{RV(p + '_y')}", style="bold")
        RV.blank()
    RV.sec("Recovery por R$ 1,00 de crédito sujeito (Opção A)")
    RV.row("rsa_face", "Títulos RSA: face no closing", "R$ mm", d=f"='Fin model'!I{FM('c_tit')}", dfont=FGREEN)
    RV.row("rsa_val", "Títulos RSA: valor (VP dos fluxos, teto na face por serem resgatáveis ao par)", "R$ mm",
           d=lambda: f"=MIN(SUM(E{RV('c_pv')}:L{RV('c_pv')}),D{RV('rsa_face')})", style="bold")
    RV.row("rsa_px", "Títulos RSA: preço implícito", "% face", d=lambda: f"=D{RV('rsa_val')}/D{RV('rsa_face')}", dfmt=PCT)
    RV.row("resa_face", "Títulos RESA: face no closing (após pré-pagamento)", "R$ mm", d=f"='Fin model'!I{FM('e_tit')}", dfont=FGREEN)
    RV.row("resa_val", "Títulos RESA: valor (VP dos fluxos)", "R$ mm", d=lambda: f"=MIN(SUM(E{RV('e_pv')}:L{RV('e_pv')}),D{RV('resa_face')})")
    RV.row("resa_px", "Títulos RESA: preço implícito", "% face", d=lambda: f"=D{RV('resa_val')}/D{RV('resa_face')}", dfmt=PCT)
    RV.row("prepay", "(+) Pré-pagamento RESA recebido ao par", "R$ mm", d=f"={D_('prepay')}", dfont=FGREEN)
    RV.row("resa_tot", "Títulos RESA: valor total", "R$ mm", d=lambda: f"=D{RV('resa_val')}+D{RV('prepay')}", style="bold")
    RV.row("ebitda_v", "EBITDA de valuation Raízen S.A. (2028E)", "R$ mm",
           d=f"='Fin model'!J{FM('c_ebitda')}-$D${RV('cred_adj')}*'Fin model'!J{FM('c_cred')}", dfont=FGREEN)
    RV.row("ev", "EV Raízen S.A. (múltiplo do cenário)", "R$ mm", d=lambda: f"=D{RV('ebitda_v')}*$D${RV('s_mult')}")
    RV.row("nd", "Dívida líquida Raízen S.A. no closing (Fin model)", "R$ mm",
           d=f"='Fin model'!I{FM('c_tit')}+'Fin model'!I{FM('c_ns')}+'Fin model'!I{FM('c_rv')}-'Fin model'!I{FM('c_cash')}", dfont=FGREEN)
    RV.row("eq", "Equity Raízen S.A.", "R$ mm", d=lambda: f"=MAX(0,D{RV('ev')}-D{RV('nd')})")
    RV.row("stake", "Participação dos credores", "%", d=f"={D_('stake')}", dfmt=PCT, dfont=FGREEN)
    RV.row("eq_cred", "Equity Raízen S.A.: parcela dos credores", "R$ mm", d=lambda: f"=D{RV('eq')}*D{RV('stake')}", style="bold")
    RV.row("eq_dcf", "Memo: equity pelo DCF (EV DCF − dívida líquida)", "R$ mm", d=lambda: f"=MAX(0,DCF!D{DCF('c_ev')}-D{RV('nd')})")
    RV.row("en_cred", "Ações Raízen Energia: parcela dos credores (premissa: zero)", "R$ mm", d=0, din=True)
    RV.blank()
    RV.sub("Recovery (% do crédito)")
    for key, lab, ref in [("r_rsa", "Títulos RSA", "rsa_val"), ("r_eq", "Equity Raízen S.A.", "eq_cred"), ("r_resa", "Títulos RESA (com pré-pagamento)", "resa_tot"),
                          ("r_en", "Equity Raízen Energia", "en_cred")]:
        RV.row(key, lab, "%", d=lambda ref=ref: f"=D{RV(ref)}/{D_('claims')}", dfmt=PCT)
    RV.row("rec", "Recovery total", "%", d=lambda: f"=SUM(D{RV('r_rsa')}:D{RV('r_en')})", dfmt=PCT, style="bold")
    RV.row("polo", "Memo: referência de mercado | carta Polo Capital (nov/26), não é fonte", "%", d=0.75, dfmt=PCT)
    RV.blank()
    RV.sub("Retorno ao preço de compra")
    RV.row("moic", "MOIC no closing", "x", d=lambda: f"=D{RV('rec')}/$D${RV('price')}", dfmt=MULT)
    RV.row("carry", "Carry do pacote após o closing (taxas exigidas ponderadas)", "%",
           d=lambda: f"=(D{RV('rsa_val')}*D{RV('c_y')}+D{RV('resa_val')}*D{RV('e_y')}+D{RV('prepay')}*'Fin model'!J6+D{RV('eq_cred')}*$D${RV('ke')})/(D{RV('rec')}*{D_('claims')})", dfmt=PCT)
    RV.row("irr12", "TIR com saída 12 meses após o closing", "%",
           d=lambda: f"=(D{RV('moic')}*(1+D{RV('carry')}))^(1/(YEARFRAC($D${RV('d_buy')},{D_('d_close')},1)+1))-1", dfmt=PCT)
    RV.row("irr24", "TIR com saída 24 meses após o closing", "%",
           d=lambda: f"=(D{RV('moic')}*(1+D{RV('carry')})^2)^(1/(YEARFRAC($D${RV('d_buy')},{D_('d_close')},1)+2))-1", dfmt=PCT, style="bold")
    RV.row("pmax", "Preço máximo para TIR de 25% a.a. (saída em 24 meses)", "%",
           d=lambda: f"=D{RV('rec')}*(1+D{RV('carry')})^2/1.25^(YEARFRAC($D${RV('d_buy')},{D_('d_close')},1)+2)", dfmt=PCT, style="bold")
    RV.row("chk", "Checagem do balanço projetado (soma dos desvios)", "R$ mm", d=f"=SUMPRODUCT(ABS('Fin model'!J{FM('bs_chk')}:Q{FM('bs_chk')}))", dfmt=NUM1)
    RV.blank()
    RV.sec("Cenários do modelo completo (gerados pelo script) e recovery ponderado")
    RV.row("w", "Peso (E-H = cenários 1-4; coluna D = plano cai)", "%", d=0.05, dfmt=PCT, din=True,
           vals={2028: 0.20, 2029: 0.50, 2030: 0.15, 2031: 0.10}, fmt=PCT, vin=(2028, 2029, 2030, 2031))
    snap_lab = ["Recovery total", "Títulos RSA", "Equity Raízen S.A.", "Títulos RESA", "Dívida líquida Raízen S.A. no closing",
                "Preço RESA (% face)", "Principal RESA não pago (R$ mm)", "Pico do refinanciamento Energia (R$ mm)"]
    for i, lab in enumerate(snap_lab):
        v = {2028 + j: (snapshots[j][i] if snapshots else None) for j in range(4)}
        RV.row(f"sn{i}", lab, "", vals=v, fmt=PCT if i in (0, 1, 2, 3, 5) else NUM,
               d=(lambda: f"=$D${RV('rec_stress')}") if i == 0 else None, dfmt=PCT)
    RV.row("rec_w", "Recovery esperado (ponderado)", "%", d=lambda: f"=SUMPRODUCT(E{RV('w')}:H{RV('w')},E{RV('sn0')}:H{RV('sn0')})+D{RV('w')}*D{RV('sn0')}", dfmt=PCT, style="bold")
    RV.row("moic_w", "MOIC ponderado ao preço de compra", "x", d=lambda: f"=D{RV('rec_w')}/$D${RV('price')}", dfmt=MULT)
    RV.row("irr_w", "TIR ponderada (saída 24 meses, carry do cenário ativo)", "%",
           d=lambda: f"=(D{RV('moic_w')}*(1+D{RV('carry')})^2)^(1/(YEARFRAC($D${RV('d_buy')},{D_('d_close')},1)+2))-1", dfmt=PCT, style="bold")
    RV.blank()
    RV.sec("Sensibilidade: recovery total por margem (linhas) × EV/EBITDA (colunas E-I)")
    mults = [5.0, 5.5, 6.0, 6.5, 7.0]
    RV.row("sm_h", "Margem (R$/m³) \\ EV/EBITDA", "", vals={2028 + j: m for j, m in enumerate(mults)}, fmt=MULT, style="bold")
    for mg in (150, 180, 210, 240, 270, 300):
        RV.row(f"sm{mg}", "", "", d=mg, dfmt=NUM, dfont=FB,
               vals=lambda y, mg=mg: (f"=($D${RV('rsa_val')}+$D${RV('resa_tot')}+$D${RV('en_cred')}+$D${RV('stake')}*MAX(0,($D{RV('sm'+str(mg))}*'Fin model'!$J${FM('c_vol')}"
                                      f"-$D${RV('cred_adj')}*'Fin model'!$J${FM('c_cred')})*{DC[y]}${RV('sm_h')}-$D${RV('nd')}))/{D_('claims')}") if y <= 2032 else None, fmt=PCT)
    RV.blank()
    RV.sec("Sensibilidade: TIR (saída 24 meses) por preço de compra (linhas) × recovery (colunas E-J)")
    recs = [0.55, 0.60, 0.65, 0.70, 0.75, 0.80]
    RV.row("st_h", "Preço \\ Recovery", "", vals={2028 + j: v for j, v in enumerate(recs)}, fmt=PCT, style="bold")
    for pz in (0.50, 0.54, 0.58, 0.62):
        k = f"st{int(pz*100)}"
        RV.row(k, "", "", d=pz, dfmt=PCT, dfont=FB,
               vals=lambda y, k=k: (f"=({DC[y]}${RV('st_h')}*(1+$D${RV('carry')})^2/$D{RV(k)})^(1/(YEARFRAC($D${RV('d_buy')},{D_('d_close')},1)+2))-1") if y <= 2033 else None, fmt=PCT)
    RV.blank()
    RV.sec("Mercado secundário (ANBIMA, nov/26) | mesmo pacote por R$ 1,00 de crédito")
    RV.row("mk_h", "Papel | remuneração | vencimento", "", d="PU PAR", dfmt="@",
           vals={2028: "PU indicativo", 2029: "% PU PAR", 2030: "Crédito/título (Anexo D)", 2031: "Preço/crédito", 2032: "MOIC"}, fmt="@", style="bold")
    papers = [("RAIZ13 | IPCA + 6,49% | set/34", 1101.320938, 631.354045), ("RAIZ14 | DI + 1,30% | jul/30", 1022.539537, 631.498731),
              ("RAIZ23 | IPCA + 6,48% | set/39", 1101.278379, 586.452762), ("RESA14 | IPCA + 3,54% | nov/29", 1439.259274, 799.743701),
              ("RESA15 | IPCA + 5,80% | jun/30", 1424.198058, 747.276721), ("RESA17 | IPCA + 5,92% | mar/29", 1252.919167, 712.168912),
              ("RESA27 | IPCA + 5,96% | mar/32", 1253.415070, 678.279170), ("CRA022008NB | IPCA + 6,59% | ago/32", None, 653.99034785),
              ("CRA022008ND | IPCA + 6,74% | ago/37", None, 671.18759754), ("CRA019003V2 | 100% DI | jul/29", None, 587.53996555)]
    for i, (lab, par, ind) in enumerate(papers):
        k = f"mk{i}"
        RV.row(k, lab, "", d=par, dfmt=NUM2, din=par is not None,
               vals=lambda y, k=k, ind=ind: {2028: ind, 2029: f'=IF(ISNUMBER($D{RV(k)}),E{RV(k)}/$D{RV(k)},"-")', 2030: None,
                                             2031: f'=IF(ISNUMBER(G{RV(k)}),E{RV(k)}/G{RV(k)},"-")', 2032: f'=IF(ISNUMBER(H{RV(k)}),$D${RV("rec")}/H{RV(k)},"-")'}.get(y),
               fmt=NUM2, vin=(2028,))
    RV.note("Preencher a coluna G com o crédito por título na data do pedido (Anexo D). O PU PAR atual da ANBIMA não serve de denominador (cl. 2.2).")
    RV.blank()
    RV.sec("Referência de mercado: réplica da carta da Polo Capital (nov/26), só para comparação")
    RV.row("p1", "Títulos Distribuição (R$ 28,3 bi) + Energia (47% × R$ 11,5 bi) + 81,8% × equity de R$ 19,1 bi, sobre R$ 65,7 bi", "%",
           d="=(28300+0.47*11500+0.818*19100)/65700", dfmt=PCT)
    RV.row("p2", "Dívida líquida implícita na Polo (6,0x × R$ 6,4 bi − R$ 19,1 bi)", "R$ mm", d="=6*6400-19100")
    RV.build()
    rc.freeze_panes = "E4"
    for c, w in (("B", 72), ("D", 14)):
        rc.column_dimensions[c].width = w

    # ------------------------------------------------------------------------------------------- ordem das abas
    order = ["Fin model", "DCF", "Capacidade de pagamento", "Recovery", "Support-->", "Macro", "SELIC", "Inflation IPCA", "WACC",
             "T Bond", "IPCA", "DFC", "DRE", "BP", "Feriados"]
    wb._sheets = [wb[n] for n in order] + [s for s in wb._sheets if s.title not in order]
    wb.active = 0
    return wb, RV


def recalc(path, outdir):
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir, path],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=True)
    return os.path.join(outdir, os.path.basename(path))


def snapshot(path, RV):
    ws = load_workbook(path, data_only=True)["Recovery"]
    g = lambda k: ws[f"D{RV(k)}"].value
    fm = load_workbook(path, data_only=True)["Fin model"]
    return [g("rec"), g("r_rsa"), g("r_eq"), g("r_resa"), g("nd"), g("resa_px"), None, None], g("chk")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=TEMPLATE)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    if not os.path.exists(a.template):
        raise SystemExit(f"Template não encontrado: {a.template}\nCopie o modelo Alliança v7 para referencias/privado/templates/.")
    snaps = None
    if shutil.which("soffice"):
        tmp = tempfile.mkdtemp()
        snaps = []
        for k in (1, 2, 3, 4):
            wb, RV = build(a.template, scenario=k)
            p = os.path.join(tmp, f"scn{k}.xlsx")
            wb.save(p)
            od = os.path.join(tmp, f"o{k}")
            os.makedirs(od, exist_ok=True)
            out = recalc(p, od)
            vals, chk = snapshot(out, RV)
            ws = load_workbook(out, data_only=True)
            cp = ws["Capacidade de pagamento"]
            # principal RESA não pago e pico do refinanciamento da Energia (resumo da aba Capacidade)
            res = {cp.cell(r, 2).value: cp.cell(r, 4).value for r in range(1, cp.max_row + 1) if cp.cell(r, 2).value}
            vals[6] = res.get("Raízen Energia: principal dos títulos não pago no horizonte")
            vals[7] = res.get("Raízen Energia: refinanciamento necessário (pico do revolver)")
            print(f"cenário {k}: recovery={vals[0]:.4f} checagem={chk}")
            snaps.append(vals)
    wb, RV = build(a.template, scenario=2, snapshots=snaps)
    wb.save(a.out)
    print("ok", a.out)
