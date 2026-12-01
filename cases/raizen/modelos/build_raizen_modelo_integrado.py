"""Vision Brazil - Raízen: modelo integrado (companhia -> dívida reestruturada -> recovery -> título no secundário).

Uma única aba de cálculo ("Modelo"), linear e vertical, de cima para baixo:
  1. Premissas gerais (macro e cenários)
  2. Distribuição de Combustíveis BR | Raízen S.A. (títulos RSA e units): operacional, DRE do segmento, investimentos e plano
  3. Etanol, Açúcar e Bioenergia | Raízen Energia (títulos RESA): agroindustrial, DRE do segmento, investimentos e plano
  4. DRE consolidada e por entidade
  5. FCFF por segmento
  6. Dívida reestruturada (Plano de RE, Opção A): termos e cascata de pagamento por entidade
  7. Fluxo de caixa consolidado
  8. Balanço patrimonial (consolidado e por entidade)
  9. Indicadores de crédito
 10. Valuation e recovery por R$ 1,00 de crédito
 11. Precificação do título no secundário (fluxos do papel, TIR, MOIC, preço máximo)
Abas de suporte: "Dados RI" (série trimestral 1T23-2T27 resolvida a partir das planilhas do RI, regra: em conflito vale a planilha
do trimestre mais recente), "Conflitos RI" (divergências entre as planilhas) e "Dados CVM" (conciliação e Z'').
Premissas de projeção calibradas no histórico; o plano da companhia (blowout) só entra no sanity check e no cenário Plano Cia.

Colunas: 2023A-2026A (anual, CVM) · 1S26A e 1S27A (abr-set, RI, com quebra por segmento) · 2027E (safra 26/27, closing em 31/03/2027) ·
2028E-2035E (projeção). Ano-safra abr-mar. R$ milhões, exceto quando indicado.

Uso: python3 build_raizen_modelo_integrado.py [--out saida.xlsx] [--no-scenarios]
Com o LibreOffice instalado, o script recalcula os 4 cenários e grava os resultados na seção 10.
"""
import argparse
import csv
import os
import shutil
import subprocess
import tempfile
from datetime import date

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
import collections
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
DADOS = os.path.join(HERE, "..", "dados")
CVM_CSV = os.path.join(DADOS, "raizen_cvm_dfp_itr.csv")
sys.path.insert(0, DADOS)
import ri_series  # noqa: E402
OUT = os.path.join(HERE, "Vision_Brazil_-_Raizen_modelo_integrado_v2.xlsx")

# ----------------------------------------------------------------------------------------------- estilo Vision
A = "Arial"
F = Font(name=A, size=10, color="FF000000")
FB = Font(name=A, size=10, bold=True, color="FF000000")
FI = Font(name=A, size=10, italic=True, color="FF000000")
FG = Font(name=A, size=10, italic=True, color="FF7F7F7F")
FBLUE = Font(name=A, size=10, color="FF0000FF")
FGREEN = Font(name=A, size=10, color="FF008000")
FTITLE = Font(name=A, size=14, bold=True, color="FF0C2842")
FSEC = Font(name=A, size=10, bold=True, color="FFFFFFFF")
FNOTE = Font(name=A, size=9, italic=True, color="FF404040")
FRED = Font(name=A, size=10, bold=True, color="FFC00000")
FILL_SEC = PatternFill("solid", fgColor="FF0C2842")
FILL_SUB = PatternFill("solid", fgColor="FFDCEBF7")
FILL_IN = PatternFill("solid", fgColor="FFFFFCCB")
FILL_KEY = PatternFill("solid", fgColor="FFF2F2F2")
NUM = '#,##0;\\(#,##0\\);\\-'
NUM1 = '#,##0.0;\\(#,##0.0\\);\\-'
NUM2 = '#,##0.00;\\(#,##0.00\\);\\-'
NUM4 = '0.0000'
PCT = '0.0%;\\(0.0%\\);\\-'
PCT2 = '0.00%;\\(0.00%\\);\\-'
MULT = '0.0"x";\\(0.0"x"\\);\\-'
MULT2 = '0.00"x";\\(0.00"x"\\);\\-'
DT = "dd/mm/yyyy"
thin = Side(style="thin", color="FF000000")

# ----------------------------------------------------------------------------------------------- linha do tempo
HIST = [2023, 2024, 2025, 2026]
SEM = ["1S26", "1S27"]
OPEN = 2027
P = list(range(2028, 2036))
PO = [OPEN] + P
KEYS = [2023, 2024, 2025, "1S26", 2026, "1S27", 2027] + P
COL = {k: CL(5 + i) for i, k in enumerate(KEYS)}
LBL = {k: (f"{k}A" if k in HIST else (f"{k}A" if isinstance(k, str) else f"{k}E")) for k in KEYS}
ENDD = {2023: date(2023, 3, 31), 2024: date(2024, 3, 31), 2025: date(2025, 3, 31), "1S26": date(2025, 9, 30), 2026: date(2026, 3, 31),
        "1S27": date(2026, 9, 30), 2027: date(2027, 3, 31), **{y: date(y, 3, 31) for y in P}}
PREV = {2024: 2023, 2025: 2024, 2026: 2025, "1S27": "1S26", 2027: "1S27", **{y: y - 1 for y in P}}
PB = {2024: 2023, 2025: 2024, "1S26": 2025, 2026: 2025, "1S27": 2026, 2027: 2026, **{y: y - 1 for y in range(2028, 2036)}}   # saldo inicial do período
SCEN = ["Pessimista", "Base", "Otimista", "Plano Cia."]

# macro: curvas de mercado (DI futuro e inflação implícita) com data-base do template Vision (12/08/2026); atualizar antes do comitê
IPCA = {2023: 0.0579, 2024: 0.0462, 2025: 0.0483, 2026: 0.0426, 2027: 0.0448, 2028: 0.0526, 2029: 0.0541, 2030: 0.0558, 2031: 0.0575,
        2032: 0.0591, 2033: 0.0607, 2034: 0.0607, 2035: 0.0607}
CDI = {2023: 0.1375, 2024: 0.1175, 2025: 0.1225, 2026: 0.15, 2027: 0.1376, 2028: 0.1392, 2029: 0.1422, 2030: 0.1437, 2031: 0.1445,
       2032: 0.1452, 2033: 0.1455, 2034: 0.1455, 2035: 0.1455}

# plano da companhia (blowout mai/26, p. 56-57) e Anexo I do plano; anos-safra 2027-2035
z = lambda vals: dict(zip(PO, vals))
BO = {
    "c_eaj": z([5385, 6236, 7143, 8104, 9032, 9549, 10103, 10723, 11386]),
    "c_cred": z([1549, 1628, 1714, 1810, 1913, 1961, 2014, 2072, 2130]),
    "c_ga": z([456, 442, 468, 495, 520, 545, 570, 598, 628]),
    "c_wc": z([100, 662, 580, 899, 1060, 716, 876, 952, 1010]),
    "c_capm": z([894, 974, 1063, 1161, 1267, 1338, 1413, 1498, 1589]),
    "c_cape": z([145, 32, 34, 38, 42, 0, 0, 0, 0]),
    "c_nsam": z([2370, 0, 293, 0, 0, 0, 0, 0, 0]),
    "e_eaj": z([5767, 4304, 4383, 6412, 7805, 8502, 8459, 8650, 9000]),
    "e_capm": z([5590, 4829, 5007, 5201, 5388, 5576, 5765, 5964, 6174]),
    "e_wc": z([94, 264, 212, 529, 485, 359, 266, 300, 336]),
    "e_adv": z([1366, 746, 626, 828, 931, 910, 929, 867, 0]),
    "e_cape": z([897, 48, 50, 51, 53, 0, 0, 0, 0]),
    "e_tax": z([386, 0, 0, 0, 0, 158, 159, 168, 301]),
    "e_nsam": z([1170, 120, 121, 53, 51, 51, 52, 52, 53]),
    "e_thr": z([None, 11000, 8400, 7000, 6200, 6200, 6200, 6200, 6200]),
}

# papéis no secundário: ANBIMA (nov/26) e crédito total por emissão no Anexo D do plano (R$, PTAX 03/06/26)
PAPERS = [  # ticker, emissor, incentivada, PU PAR, PU indicativo, crédito Anexo D (R$)
    ("RAIZ13", "Raízen S.A.", 1, 1101.320938, 631.354045, 958673055.24),
    ("RAIZ23", "Raízen S.A.", 1, 1101.278379, 586.452762, 692287301.90),
    ("RAIZ14", "Raízen S.A.", 0, 1022.539537, 631.498731, 868635172.63),
    ("RAIZ12", "Raízen S.A.", 1, None, None, 1081109790.73),
    ("RESA14", "Raízen Energia", 1, 1439.259274, 799.743701, 1294692452.80),
    ("RESA15", "Raízen Energia", 1, 1424.198058, 747.276721, 241287186.67),
    ("RESA17", "Raízen Energia", 1, 1252.919167, 712.168912, 961798942.95),
    ("RESA27", "Raízen Energia", 1, 1253.415070, 678.279170, 536888542.23),
    ("CRA NB (IPCA + 6,59%, ago/32)", "Raízen Energia", 0, None, 653.99034785, 1282900000.0),
    ("CRA ND (IPCA + 6,74%, ago/37)", "Raízen Energia", 0, None, 671.18759754, 1138600000.0),
    ("CRA V2 (100% DI, jul/29)", "Raízen Energia", 0, None, 587.53996555, 232800000.0),
]


# ----------------------------------------------------------------------------------------------- motor de linhas
class Sheet:
    """B rótulo, C unidade, D valor único/premissa, E.. colunas da linha do tempo. Duas passadas: layout -> fórmulas."""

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

    def row(self, key, label, unit="", vals=None, d=None, fmt=NUM, style="line", vfont=None, dfont=None, dfmt=None, din=False, vin=()):
        self.spec.append(("row", key, label, unit, vals, d, fmt, style, vfont, dfont, dfmt, din, vin))

    def __call__(self, key):
        return self.R[key]

    def layout(self):
        r, seen = self.r0, set()
        for it in self.spec:
            if it[0] == "row":
                assert it[1] not in seen, f"chave duplicada: {it[1]}"
                seen.add(it[1])
                self.R[it[1]] = r
            r += 1
        return self

    def build(self):
        self.layout()
        ws, r = self.ws, self.r0
        last = 4 + len(self.cols)
        for it in self.spec:
            k = it[0]
            if k == "sec":
                for c in range(2, last + 1):
                    ws.cell(r, c).fill = FILL_SEC
                c = ws.cell(r, 2, it[1])
                c.font = FSEC
            elif k == "sub":
                for c in range(2, last + 1):
                    ws.cell(r, c).fill = FILL_SUB
                ws.cell(r, 2, it[1]).font = FB
            elif k == "note":
                ws.cell(r, 2, it[1]).font = FNOTE
            elif k == "row":
                _, key, label, unit, vals, d, fmt, style, vfont, dfont, dfmt, din, vin = it
                lf = {"line": F, "bold": FB, "grey": FG, "ital": FI, "key": FB}[style]
                ws.cell(r, 2, label).font = lf
                if unit:
                    ws.cell(r, 3, unit).font = FG
                if d is not None:
                    dv = d() if callable(d) else d
                    c = ws.cell(r, 4, dv)
                    c.number_format = dfmt or (fmt if not callable(fmt) else NUM)
                    c.font = dfont or (FBLUE if din else (FB if style in ("bold", "key") else F))
                    if din:
                        c.fill = FILL_IN
                if vals is not None:
                    for kk, col in self.cols.items():
                        v = vals(kk) if callable(vals) else vals.get(kk)
                        if v is None:
                            continue
                        c = ws[f"{col}{r}"]
                        c.value = v
                        c.number_format = fmt(kk) if callable(fmt) else fmt
                        if kk in vin:
                            c.font, c.fill = FBLUE, FILL_IN
                        elif vfont is not None:
                            c.font = vfont(kk) if callable(vfont) else vfont
                        else:
                            c.font = {"bold": FB, "key": FB, "grey": FI, "ital": FI}.get(style, F)
                if style == "key":
                    for c in range(2, last + 1):
                        ws.cell(r, c).fill = FILL_KEY
                        ws.cell(r, c).border = Border(top=thin)
            r += 1
        return self


# ----------------------------------------------------------------------------------------------- abas de dados brutos
RI_PER = ["1T26", "2T26", "3T26", "4T26", "1T27", "2T27", "1S26", "1S27", "FY26"]
RI_ABA = {"R": "RAÍZEN S.A", "BP": "BP RAÍZEN S.A", "DFC": "DFC CONSOLIDADO", "DIV": "DÍVIDA LÍQUIDA", "INV": "INVESTIMENTOS",
          "EAB": "ETANOL, AÇÚCAR E BIOENERGIA", "DIS": "DISTRIBUIÇÃO COMBUSTÍVEIS BR"}


class RIData:
    """Aba 'Dados RI': série trimestral resolvida (1T23-2T27), uma linha por item, e helpers de agregação por período."""
    PER = {2023: ["1T23", "2T23", "3T23", "4T23"], 2024: ["1T24", "2T24", "3T24", "4T24"], 2025: ["1T25", "2T25", "3T25", "4T25"],
           2026: ["1T26", "2T26", "3T26", "4T26"], "1S26": ["1T26", "2T26"], "1S27": ["1T27", "2T27"], "2S26": ["3T26", "4T26"],
           "LTM": ["3T26", "4T26", "1T27", "2T27"]}

    def __init__(self, wb):
        val, src, conf = ri_series.resolve()
        ws = wb.create_sheet("Dados RI")
        ws["B2"] = "Dados RI | série trimestral resolvida (1T23-2T27)"
        ws["B2"].font = FTITLE
        ws["B3"] = ("Fontes: planilha de fundamentos 2T26/27 (ITR2T27), série histórica até o 4T26 (HIST26) e até o 4T25 (HIST25). Em conflito vale a planilha do "
                    "trimestre mais recente (ITR2T27 > HIST26 > HIST25). Cor da fonte: azul = ITR2T27 · preto = HIST26 · roxo = derivado (consolidado ex-Argentina).")
        ws["B3"].font = FI
        self.Q = ri_series.QUARTERS
        heads = ["Chave", "Item", "Unidade"] + self.Q + ["Fontes"]
        for j, h in enumerate(heads):
            c = ws.cell(5, 2 + j, h)
            c.font, c.fill, c.border = FB, FILL_SUB, Border(bottom=thin)
        self.qcol = {q: CL(5 + i) for i, q in enumerate(self.Q)}
        labels = {k: v[0] for k, v in ri_series.ITEMS.items()}
        kinds = {k: v[2] for k, v in ri_series.ITEMS.items()}
        units = {k: v[1] for k, v in ri_series.ITEMS.items()}
        for k in [k for k in val if k.startswith("x_")]:
            base = k[2:]
            labels[k] = (labels.get(base, "EBIT da Argentina dentro do consolidado") + " | consolidado ex-Argentina") if base in labels else "EBIT da Argentina dentro do consolidado (série histórica)"
            kinds[k], units[k] = "f", "R$ mm"
        order = list(ri_series.ITEMS) + sorted(k for k in val if k.startswith("x_"))
        self.row, self.kind = {}, kinds
        r = 6
        FPURP = Font(name=A, size=10, color="FF7030A0")
        FNAVY = Font(name=A, size=10, color="FF1F4E79")
        for k in order:
            if k not in val:
                continue
            ws.cell(r, 2, k).font = FG
            ws.cell(r, 3, labels[k]).font = F
            ws.cell(r, 4, units[k]).font = FG
            used = collections.OrderedDict()
            for q in self.Q:
                if q in val[k]:
                    c = ws[f"{self.qcol[q]}{r}"]
                    c.value = round(val[k][q], 4)
                    s = src[k][q]
                    c.number_format = NUM1 if kinds[k] != "a" or units[k] != "%" else PCT
                    c.font = FNAVY if s.startswith("ITR") else (FPURP if "ARG" in s else F)
                    used.setdefault(s, []).append(q)
            ws.cell(r, 5 + len(self.Q), " | ".join(f"{s}: {qs[0]}–{qs[-1]}" for s, qs in used.items())).font = FG
            self.row[k] = r
            r += 1
        ws.column_dimensions["A"].width = 2
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 52
        ws.column_dimensions["D"].width = 10
        for q in self.Q:
            ws.column_dimensions[self.qcol[q]].width = 10
        ws.column_dimensions[CL(5 + len(self.Q))].width = 60
        ws.freeze_panes = "E6"
        ws.sheet_view.showGridLines = False
        # conflitos
        wc = wb.create_sheet("Conflitos RI")
        wc["B2"] = "Conflitos entre as planilhas do RI (resolvidos pela planilha do trimestre mais recente)"
        wc["B2"].font = FTITLE
        wc["B3"] = (f"{len(conf)} divergências acima de 0,5% (ou R$ 0,5 mm). ITR2T27 × HIST26: reapresentação de 1T26-2T26 sem a Argentina (descontinuada) e "
                    "realocação de despesas corporativas aos segmentos. HIST26 × HIST25: reapresentações da série (Argentina, estoques, fornecedores, imobilizado, IFRS 16).")
        wc["B3"].font = FI
        for j, h in enumerate(["Chave", "Item", "Trimestre", "Fonte usada", "Valor usado", "Outra fonte", "Valor da outra fonte", "Diferença", "Diferença %"]):
            c = wc.cell(5, 2 + j, h)
            c.font, c.fill = FB, FILL_SUB
        for i, (k, lab, q, f1, v1, f2, v2) in enumerate(sorted(conf, key=lambda t: (t[3], t[0], int(t[2][2:]), t[2][0])), start=6):
            for j, v in enumerate([k, lab, q, f1, v1, f2, v2]):
                c = wc.cell(i, 2 + j, v)
                c.font = F
                if isinstance(v, float):
                    c.number_format = NUM1
            wc.cell(i, 9, f"=F{i}-H{i}").number_format = NUM1
            wc.cell(i, 10, f"=IFERROR(F{i}/H{i}-1,0)").number_format = PCT
        for col, w in zip("ABCDEFGHIJ", [2, 12, 46, 10, 12, 12, 12, 14, 12, 11]):
            wc.column_dimensions[col].width = w
        wc.freeze_panes = "B6"
        wc.sheet_view.showGridLines = False

    def R(self, key, per):
        qs = self.PER[per]
        return f"'Dados RI'!{self.qcol[qs[0]]}{self.row[key]}:{self.qcol[qs[-1]]}{self.row[key]}"

    def A(self, key, per):
        """Agrega o item no período: soma (fluxo) ou saldo do último trimestre (estoque)."""
        if self.kind.get(key) == "s":
            return f"'Dados RI'!{self.qcol[self.PER[per][-1]]}{self.row[key]}"
        return f"SUM({self.R(key, per)})"

    def W(self, key, wkey, per):
        """Média ponderada (preços, ATR, mix, custo caixa)."""
        return f'IF(COUNT({self.R(key, per)})<COUNT({self.R(wkey, per)}),"n.d.",SUMPRODUCT({self.R(key, per)},{self.R(wkey, per)})/SUM({self.R(wkey, per)}))'


FLOW_PER = [("2022-04-01", "2023-03-31"), ("2023-04-01", "2024-03-31"), ("2024-04-01", "2025-03-31"), ("2025-04-01", "2026-03-31")]
BP_PER = ["2023-03-31", "2024-03-31", "2025-03-31", "2026-03-31"]


def build_cvm(wb):
    d, rows = {}, list(csv.DictReader(open(CVM_CSV, encoding="utf-8")))
    for r in rows:
        d[(r["demonstracao"], r["dt_ini"], r["dt_fim"], r["cd_conta"])] = float(r["valor_rs_mil"]) / 1000.0
    ws = wb.create_sheet("Dados CVM")
    ws["B2"] = "Dados CVM | demonstrações consolidadas anuais da Raízen S.A."
    ws["B2"].font = FTITLE
    ws["B3"] = "Fonte: CVM, dados abertos (DFP), CNPJ 33.453.598/0001-23. R$ milhões. Ano-safra abr-mar."
    ws["B3"].font = FI
    for j, lab in enumerate(["2023A", "2024A", "2025A", "2026A"]):
        c = ws.cell(5, 3 + j, lab)
        c.font, c.border, c.fill = FB, Border(bottom=thin), FILL_SUB
    ws.cell(5, 2, "R$ milhões").font = FB
    ws.cell(5, 2).fill = FILL_SUB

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

    blocks = [
        ("DRE", [("rec", "Receita líquida", dre("3.01")), ("ori", "Outras receitas operacionais", dre("3.04.04")),
                 ("ode", "Outras despesas operacionais (impairments e baixas)", dre("3.04.05")), ("ebit", "EBIT", dre("3.05")),
                 ("rf", "Resultado financeiro", dre("3.06")), ("ebt", "Resultado antes dos tributos", dre("3.07")), ("ir", "IR/CS", dre("3.08")),
                 ("disc", "Operações descontinuadas", dre("3.10")), ("ll", "Lucro (prejuízo) líquido", dre("3.11")),
                 ("da", "Depreciação e amortização (DFC)", dfcv(["depreciação e amortização"], "6.01.01")),
                 ("lease", "Arrendamentos pagos, principal + juros (DFC)", dfcv(["arrendamento"], "6.03"))]),
        ("Balanço patrimonial", [
            ("at", "Total do ativo", bpv("BPA_con", "1")), ("ac", "Ativo circulante", bpv("BPA_con", "1.01")),
            ("cx", "Caixa e equivalentes de caixa", bpv("BPA_con", "1.01.01")), ("cxr", "Caixa restrito", bpv("BPA_con", "1.01.08.03.01")),
            ("cr", "Contas a receber", bpv("BPA_con", "1.01.03")), ("est", "Estoques", bpv("BPA_con", "1.01.04")),
            ("bio", "Ativos biológicos", bpv("BPA_con", "1.01.05")), ("imo", "Imobilizado", bpv("BPA_con", "1.02.03")),
            ("int", "Intangível", bpv("BPA_con", "1.02.04")), ("pt", "Total do passivo e patrimônio líquido", bpv("BPP_con", "2")),
            ("pc", "Passivo circulante", bpv("BPP_con", "2.01")), ("forn", "Fornecedores (inclui convênios / risco sacado)", bpv("BPP_con", "2.01.02")),
            ("ecp", "Empréstimos e financiamentos (CP)", bpv("BPP_con", "2.01.04")), ("pnc", "Passivo não circulante", bpv("BPP_con", "2.02")),
            ("elp", "Empréstimos e financiamentos (LP)", bpv("BPP_con", "2.02.01")), ("pl", "Patrimônio líquido consolidado", bpv("BPP_con", "2.03")),
            ("cap", "Capital social realizado", bpv("BPP_con", "2.03.01"))]),
        ("Fluxo de caixa", [
            ("cfo", "Fluxo de caixa das atividades operacionais", dfcv(["caixa líquido atividades operacionais"], "6.01")),
            ("cfi", "Fluxo de caixa das atividades de investimento", dfcv(["caixa líquido atividades de investimento"], "6.02")),
            ("capex", "   Imobilizado e intangível", dfcv(["aquisição de ativos imobilizado"], "6.02")),
            ("plant", "   Ativos biológicos (plantio)", dfcv(["adições aos ativos biol"], "6.02")),
            ("cff", "Fluxo de caixa das atividades de financiamento", dfcv(["caixa líquido atividades de financiamento"], "6.03")),
            ("jur", "   Juros pagos (empréstimos)", dfcv(["juros pagos sobre empréstimos", "pagamentos de juros sobre empréstimos"], "6.03"))]),
    ]
    pos, r = {}, 6
    for title, lines in blocks:
        c = ws.cell(r, 2, title)
        c.font, c.fill = FSEC, FILL_SEC
        r += 1
        for key, label, getter in lines:
            ws.cell(r, 2, label).font = F
            for j in range(4):
                v = getter(j)
                if v is not None:
                    c = ws.cell(r, 3 + j, round(v, 3))
                    c.font, c.number_format = FBLUE, NUM1
            pos[key] = r
            r += 1
        r += 1
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 58
    for j in range(4):
        ws.column_dimensions[CL(3 + j)].width = 12
    ws.sheet_view.showGridLines = False
    hc = {2023: "C", 2024: "D", 2025: "E", 2026: "F"}
    return lambda key, y: f"'Dados CVM'!{hc[y]}{pos[key]}"


# ----------------------------------------------------------------------------------------------- modelo
def build(scenario=2, snapshots=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Modelo"
    RI = RIData(wb)
    cvm = build_cvm(wb)

    M = Sheet(ws, 8, COL)
    x = lambda k, c: f"{COL[c]}{M(k)}"
    xp = lambda k, c: f"{COL[PREV[c]]}{M(k)}"
    d = lambda k: f"$D${M(k)}"
    rng = lambda k, a="1S27", b=2035: f"{COL[a]}{M(k)}:{COL[b]}{M(k)}"
    gfont = lambda c: FGREEN if (c in HIST or c in SEM) else F
    on = lambda ks, f: (lambda c: f(c) if c in ks else None)
    HS = HIST + SEM
    g = gfont
    hA = lambda key, scale="": (lambda c: f"={RI.A(key, c)}{scale}" if c in HS else None)
    s1 = lambda key: RI.A(key, "1S27")
    s2 = lambda key: RI.A(key, "2S26")

    # =========================================================================================== RESUMO
    M.sec("Resumo | cenário ativo")
    M.row("r_scn", "Cenário ativo", "", d=lambda: f'=CHOOSE({d("scn")},"Pessimista","Base","Otimista","Plano Cia.")', dfmt="@", style="bold")
    M.row("r_paper", "Papel analisado", "", d=lambda: f"={d('t_sel')}", dfmt="@", style="bold")
    M.row("r_rec", "Recovery da Opção A (% do crédito, no closing)", "%", d=lambda: f"={d('rec')}", dfmt=PCT, style="bold")
    M.row("r_recw", "Recovery ponderado pelos cenários", "%", d=lambda: f"={d('rec_w')}", dfmt=PCT)
    M.row("r_px", "Preço de compra (% do crédito)", "%", d=lambda: f"={d('t_px')}", dfmt=PCT)
    M.row("r_irr2", "TIR | Cenário II (venda dos títulos e units na data de saída)", "%", d=lambda: f"={d('t_irr2')}", dfmt=PCT, style="bold")
    M.row("r_irr1", "TIR | Cenário I (carregar até o vencimento)", "%", d=lambda: f"={d('t_irr1')}", dfmt=PCT)
    M.row("r_moic2", "MOIC | Cenário II", "x", d=lambda: f"={d('t_moic2')}", dfmt=MULT2)
    M.row("r_pmax", "Preço máximo para a TIR-alvo (Cenário II)", "%", d=lambda: f"={d('t_pmax2')}", dfmt=PCT)
    M.row("r_recon", "Sanity check: EBITDA 26/27 Vision − blowout out/26 | caixa no closing Vision − blowout", "R$ mm",
          d=lambda: f'=TEXT({d("sc_e26")},"#,##0")&" | "&TEXT({d("sc_cash")},"#,##0")', dfmt="@")
    M.row("r_chk", "Checks: balanço + caixa + reconciliação com o RI (deve ser zero)", "R$ mm",
          d=lambda: f"=SUMPRODUCT(ABS({rng('b_chk', 2028)}))+SUMPRODUCT(ABS({rng('f_chk', 2028)}))+SUMPRODUCT(ABS({rng('c_chk', 2028)}))"
                    f"+SUMPRODUCT(ABS({rng('e_chk', 2028)}))+SUMPRODUCT(ABS({rng('c_rchk', 2023, '1S27')}))"
                    f"+SUMPRODUCT(ABS({rng('e_rchk', 2023, '1S27')}))+SUMPRODUCT(ABS({rng('d_llchk', 2023, '1S27')}))+SUMPRODUCT(ABS({rng('f_chk', 2024, 2035)}))", dfmt=NUM1, style="bold")
    M.blank()

    # =========================================================================================== 1. PREMISSAS GERAIS
    M.sec("1. Premissas gerais")
    M.row("ipca", "IPCA", "% a.a.", vals=IPCA, fmt=PCT, vin=KEYS)
    M.row("cdi", "CDI", "% a.a.", vals=CDI, fmt=PCT, vin=KEYS)
    M.note("Curvas de mercado (DI futuro e inflação implícita) com data-base 12/08/2026: atualizar antes do comitê.")
    M.row("rv_sp", "Refinanciamento (revolver): spread sobre o CDI", "% a.a.", d=0.03, dfmt=PCT2, din=True)
    M.row("rrate", "Taxa do refinanciamento", "% a.a.", vals=on(P, lambda c: f"={x('cdi', c)}+{d('rv_sp')}"), fmt=PCT)
    M.blank()
    M.sub("Cenários (premissas Vision)")
    M.row("scn", "Cenário ativo (1 Pessimista · 2 Base · 3 Otimista · 4 Plano da companhia)", "#", d=scenario, dfmt="0", din=True)
    params = [("s_mg", "Margem EBITDA normalizada da Distribuição (0 = trajetória do plano da companhia)", "R$/m³", [150, 210, 240, 0], NUM),
              ("s_mult", "EV/EBITDA da Distribuição (equity da Raízen S.A.)", "x", [5.0, 6.0, 6.5, 6.0], MULT),
              ("s_em", "EBITDA ajustado da EAB por t de açúcar equivalente, R$ de 2028 (Pess. = últimos 12 meses · Otim. = FY26 · Base = média · 0 = plano)", "R$/t",
               [f"={RI.A('e_eaj', 'LTM')}/{RI.A('e_v_aeq', 'LTM')}*1000", lambda: f"=AVERAGE({d('s_em1')},{d('s_em3')})",
                f"={RI.A('e_eaj', 2026)}/{RI.A('e_v_aeq', 2026)}*1000", 0], NUM),
              ("s_y", "Ajuste no yield exigido dos títulos RSA", "p.p.", [0.02, 0.0, -0.005, 0.0], PCT2)]
    for key, lab, unit, vals, fmt in params:
        for i, v in enumerate(vals):
            M.row(f"{key}{i + 1}", f"{lab} | {SCEN[i]}", unit, d=v, dfmt=fmt, din=True, style="grey")
        M.row(key, f"{lab} | cenário ativo", unit, d=lambda key=key: f"=CHOOSE({d('scn')},{d(key + '1')},{d(key + '2')},{d(key + '3')},{d(key + '4')})",
              dfmt=fmt, style="bold")
    M.blank()

    # =========================================================================================== 2. DISTRIBUIÇÃO
    M.sec("2. Distribuição de Combustíveis BR | Raízen S.A. (títulos RSA e units)")
    M.note("Histórico (2023A-1S27A): série trimestral do RI (aba Dados RI). 2027E = 1S27A + 2S27E, com o 2S27E na sazonalidade do 2S26A. 2028E+: premissas calibradas no histórico.")
    M.sub("2.1 Dados operacionais")
    v2s = lambda: f"({x('c_vol', OPEN)}*1000-{s1('c_vol')})"                       # volume do 2S27E (mi litros)
    f2s = lambda: f"({v2s()}/{s2('c_vol')})"                                          # 2S27E / 2S26A
    M.row("c_vol", "Volume vendido Brasil", "mi m³",
          vals=lambda c: (f"={RI.A('c_vol', c)}/1000" if c in HS else (f"=({s1('c_vol')}+{s2('c_vol')}*(1+{d('c_vg2s')}))/1000" if c == OPEN else
                          (f"={xp('c_vol', c)}*(1+{x('c_vg', c)})" if c in P else None))), fmt=NUM2, style="bold", vfont=lambda c: FGREEN if c in HS else FB)
    M.row("c_vg", "% crescimento", "%", vals=lambda c: (f"={x('c_vol', c)}/{xp('c_vol', c)}-1" if c in (2024, 2025, 2026) else (0.02 if c in P else None)),
          fmt=PCT, style="grey", vin=P)
    M.row("c_vg2s", "Crescimento do volume no 2S27E contra o 2S26A | premissa Vision", "%", d=0.02, dfmt=PCT, din=True)
    for i, (lab, ik) in enumerate([("Etanol", "c_v_et"), ("Gasolina", "c_v_ga"), ("Diesel", "c_v_di"), ("Aviação", "c_v_av"), ("Outros produtos", "c_v_ou")]):
        M.row(f"c_v{i}", f"   {lab} (coluna D: participação nos últimos 12 meses)", "mi m³", d=f"={RI.A(ik, 'LTM')}/{RI.A('c_vol', 'LTM')}", dfmt=PCT,
              vals=lambda c, ik=ik, i=i: (f"={RI.A(ik, c)}/1000" if c in HS else (f"={x('c_vol', c)}*{d(f'c_v{i}')}" if c in PO else None)), fmt=NUM2, vfont=g)
    M.row("c_postos", "Postos Shell (fim do período)", "#", vals=hA("c_postos"), vfont=FGREEN)
    M.sub("2.2 DRE do segmento (gerencial: custos e despesas sem D&A)")
    M.row("c_rpm", "Receita líquida por m³", "R$/m³",
          vals=lambda c: (f"={x('c_rev', c)}/{x('c_vol', c)}" if c in HS + [OPEN] else (f"={xp('c_rpm', c)}*(1+{x('ipca', c)})" if c in P else None)), style="grey")
    M.row("c_rev", "Receita operacional líquida", "R$ mm",
          vals=lambda c: (f"={RI.A('c_rev', c)}" if c in HS else (f"={s1('c_rev')}+{s2('c_rev')}*{f2s()}*(1+{x('ipca', OPEN)})" if c == OPEN else
                          (f"={x('c_vol', c)}*{x('c_rpm', c)}" if c in P else None))), style="bold", vfont=lambda c: FGREEN if c in HS else FB)
    M.row("c_cpv", "Custo do produto vendido (sem D&A)", "R$ mm",
          vals=lambda c: (f"={RI.A('c_cpv', c)}-{RI.A('c_da_cpv', c)}" if c in HS else (f"={x('c_lb', c)}-{x('c_rev', c)}" if c in PO else None)), vfont=g)
    M.row("c_lb", "Lucro bruto (sem D&A)", "R$ mm",
          vals=lambda c: (f"={x('c_rev', c)}+{x('c_cpv', c)}" if c in HS else (f"={x('c_ebitda', c)}-{x('c_sell', c)}-{x('c_ga', c)}-{x('c_oth', c)}" if c in PO else None)),
          style="bold")
    M.row("c_lbm", "Lucro bruto por m³", "R$/m³", vals=on(HS + PO, lambda c: f"={x('c_lb', c)}/{x('c_vol', c)}"), style="grey")
    for key, it_, itd, lab in [("c_sell", "c_sell", "c_da_sell", "Despesas com vendas (sem D&A)"), ("c_ga", "c_ga", "c_da_ga", "Despesas gerais e administrativas (sem D&A)")]:
        M.row(key, lab, "R$ mm",
              vals=lambda c, key=key, it_=it_, itd=itd: (f"={RI.A(it_, c)}-{RI.A(itd, c)}" if c in HS else
                                                        (f"={s1(it_)}-{s1(itd)}+({s2(it_)}-{s2(itd)})*{f2s()}*(1+{x('ipca', OPEN)})" if c == OPEN else
                                                         (f"={xp(key, c)}*{x('c_vol', c)}/{xp('c_vol', c)}*(1+{x('ipca', c)})" if c in P else None))), vfont=g)
        M.row(key + "_u", "   por m³", "R$/m³", vals=on(HS + PO, lambda c, key=key: f"={x(key, c)}/{x('c_vol', c)}"), style="grey")
    M.row("c_oth", "Outras receitas (despesas) operacionais e equivalência", "R$ mm",
          vals=lambda c: (f"={RI.A('c_oth', c)}+{RI.A('c_eq', c)}" if c in HS else (f"={x('c_oth', '1S27')}" if c == OPEN else ("=0" if c in P else None))), vfont=g)
    M.row("c_ebitda", "EBITDA", "R$ mm",
          vals=lambda c: (f"={x('c_lb', c)}+{x('c_sell', c)}+{x('c_ga', c)}+{x('c_oth', c)}" if c in HS else
                          (f"={x('c_eaj', c)}-{x('c_ifrs15', c)}-{x('c_pont', c)}" if c in PO else None)), style="bold")
    M.row("c_ifrs15", "(+) IFRS 15: amortização de ativos de contratos com clientes", "R$ mm",
          vals=lambda c: (f"={RI.A('c_ifrs15', c)}" if c in HS else (f"={s1('c_ifrs15')}+{s2('c_ifrs15')}*{f2s()}" if c == OPEN else
                          (f"={xp('c_ifrs15', c)}*{x('c_vol', c)}/{xp('c_vol', c)}" if c in P else None))), vfont=g)
    M.row("c_pont", "(+) Efeitos pontuais", "R$ mm",
          vals=lambda c: (f"={RI.A('c_pont', c)}" if c in HS else (f"={x('c_pont', '1S27')}" if c == OPEN else ("=0" if c in P else None))), vfont=g)
    M.row("c_eaj", "EBITDA ajustado", "R$ mm",
          vals=lambda c: (f"={x('c_ebitda', c)}+{x('c_ifrs15', c)}+{x('c_pont', c)}" if c in HS else
                          (f"={s1('c_eaj')}+{d('c_mg2s')}*{v2s()}/1000" if c == OPEN else (f"={x('c_vol', c)}*{x('c_mg', c)}" if c in P else None))), style="key")
    M.row("c_mg", "Margem EBITDA ajustada", "R$/m³",
          vals=lambda c: (f"={x('c_eaj', c)}/{x('c_vol', c)}" if c in HS + [OPEN] else
                          (f"=IF({d('s_mg')}=0,{x('c_eaj_bo', c)}/{x('c_vol', c)},{d('s_mg')})" if c in P else None)), style="bold")
    M.row("c_mg2s", "Margem EBITDA ajustada no 2S27E (out/26-mar/27) = 2S26A", "R$/m³", d=f"={s2('c_eaj')}/{s2('c_vol')}*1000", dfmt=NUM, din=True)
    M.row("c_mgref", "Referência: margem média FY23-FY26 (RI)", "R$/m³", d=lambda: f"=AVERAGE({COL[2023]}{M('c_mg')}:{COL[2026]}{M('c_mg')})", dfmt=NUM, style="grey")
    M.row("c_da", "(-) Depreciação e amortização", "R$ mm",
          vals=lambda c: (f"={RI.A('c_da', c)}" if c in HS else (f"={s1('c_da')}+{s2('c_da')}" if c == OPEN else (f"={xp('c_da', c)}*(1+{x('ipca', c)})" if c in P else None))),
          vfont=g)
    M.row("c_ebit", "EBIT", "R$ mm", vals=on(HS + PO, lambda c: f"={x('c_ebitda', c)}+{x('c_da', c)}"), style="bold")
    M.row("c_rchk", "Check: EBITDA, EBITDA ajustado e EBIT contra o RI (tolerância de arredondamento: R$ 1 mm)", "R$ mm",
          vals=on(HS, lambda c: f"=IF(ABS({x('c_ebitda', c)}-{RI.A('c_ebitda', c)})<1,0,ROUND({x('c_ebitda', c)}-{RI.A('c_ebitda', c)},1))+IF(ABS({x('c_eaj', c)}-{RI.A('c_eaj', c)})<1,0,ROUND({x('c_eaj', c)}-{RI.A('c_eaj', c)},1))+IF(ABS({x('c_ebit', c)}-{RI.A('c_ebit', c)})<1,0,ROUND({x('c_ebit', c)}-{RI.A('c_ebit', c)},1))"),
          fmt=NUM1, style="grey")
    M.sub("2.3 Investimentos")
    M.row("c_capm", "Capex recorrente (inclui ativos de contratos com clientes)", "R$ mm",
          vals=lambda c: (f"={RI.A('i_c_rec', c)}" if c in HS else (f"={s1('i_c_rec')}+{s2('i_c_rec')}*(1+{x('ipca', OPEN)})" if c == OPEN else
                          (f"={xp('c_capm', c)}*{x('c_vol', c)}/{xp('c_vol', c)}*(1+{x('ipca', c)})" if c in P else None))), vfont=g)
    M.row("c_cape", "Capex de expansão", "R$ mm",
          vals=lambda c: (f"={RI.A('i_c_exp', c)}" if c in HS else (f"={s1('i_c_exp')}+{s2('i_c_exp')}" if c == OPEN else
                          (f"={xp('c_cape', c)}*(1+{x('ipca', c)})" if c in P else None))), vfont=g)
    M.row("c_capex", "Capex total", "R$ mm", vals=on(HS + PO, lambda c: f"={x('c_capm', c)}+{x('c_cape', c)}"), style="bold")
    M.row("c_capu", "Capex recorrente por m³", "R$/m³", vals=on(HS + PO, lambda c: f"={x('c_capm', c)}/{x('c_vol', c)}"), style="grey")
    M.sub("2.4 Itens fora do EBITDA, capital de giro e impostos (calibrados no histórico)")
    M.row("h_imp", "Impostos e IR/CS a recuperar (saldo consolidado, RI)", "R$ mm", vals=hA("b_imp"), vfont=FGREEN)
    M.row("c_cred_u", "Créditos fiscais não caixa no EBITDA: variação média dos impostos a recuperar FY23-FY26 ÷ volume FY26", "R$/m³",
          d=lambda: f"=({x('h_imp', 2026)}-{x('h_imp', 2023)})/3/{x('c_vol', 2026)}", dfmt=NUM, din=True)
    M.row("c_cred", "Créditos fiscais não caixa reconhecidos no EBITDA (PIS/COFINS)", "R$ mm",
          vals=on(P, lambda c: (f"={x('c_vol', c)}*{d('c_cred_u')}" if c == 2028 else f"={xp('c_cred', c)}*{x('c_vol', c)}/{xp('c_vol', c)}*(1+{x('ipca', c)})")))
    M.row("h_wc", "Capital de giro operacional (recebíveis + estoques + ativo biológico − fornecedores, consolidado)", "R$ mm",
          vals=on(HS, lambda c: f"={RI.A('b_cr', c)}+{RI.A('b_est', c)}+{RI.A('b_bio', c)}-{RI.A('b_forn', c)}"), vfont=FGREEN)
    M.row("wc_r", "Capital de giro / receita (mar/26, consolidado ex-Argentina) | aplicado à variação da receita de cada segmento", "%",
          d=lambda: f"={x('h_wc', 2026)}/{RI.A('x_rev', 2026)}", dfmt=PCT, din=True)
    M.row("c_wc", "Investimento em capital de giro", "R$ mm", vals=on(P, lambda c: f"={d('wc_r')}*({x('c_rev', c)}-{xp('c_rev', c)})"))
    M.row("h_irp", "IR e CS pagos (DFC consolidado, RI)", "R$ mm", vals=hA("f_irp"), vfont=FGREEN)
    M.row("tx_r", "IR/CS caixa ÷ EBITDA ajustado (média FY24-FY26, consolidado)", "%",
          d=lambda: f"=-SUM({COL[2024]}{M('h_irp')},{COL[2025]}{M('h_irp')},{COL[2026]}{M('h_irp')})/({RI.A('x_eaj', 2024)}+{RI.A('x_eaj', 2025)}+{RI.A('x_eaj', 2026)})",
          dfmt=PCT, din=True)
    M.row("c_tax", "IR/CS caixa", "R$ mm", vals=on(P, lambda c: f"=MAX(0,{x('c_eaj', c)}*{d('tx_r')})"))
    M.row("c_sale", "Venda de ativos (pré-paga 75% dos títulos RSA) | premissa", "R$ mm", vals=on(P, lambda c: 0), vin=P)
    M.row("c_nsam", "Amortização da dívida não sujeita | cronograma contratual, ref. blowout (sem série no RI)", "R$ mm", vals=BO["c_nsam"], vin=PO)
    M.sub("2.5 Plano da companhia (blowout mai/26, p. 56) | só referência: sanity check e cenário Plano Cia.")
    M.row("c_eaj_bo", "EBITDA ajustado | plano", "R$ mm", vals=BO["c_eaj"], vin=PO)
    M.row("c_cred_bo", "Créditos fiscais não caixa | plano", "R$ mm", vals=BO["c_cred"], vin=PO)
    M.row("c_ga_bo", "G&A corporativo não alocado | plano", "R$ mm", vals=BO["c_ga"], vin=PO)
    M.row("c_wc_bo", "Investimento em capital de giro | plano", "R$ mm", vals=BO["c_wc"], vin=PO)
    M.row("c_capex_bo", "Capex | plano", "R$ mm", vals={k: BO["c_capm"][k] + BO["c_cape"][k] for k in PO}, vin=PO)
    M.blank()

    # =========================================================================================== 3. EAB
    M.sec("3. Etanol, Açúcar e Bioenergia | Raízen Energia (títulos RESA)")
    M.sub("3.1 Dados agroindustriais e operacionais")
    ve2s = lambda: f"({x('e_v_aeq', OPEN)}-{s1('e_v_aeq')})"
    for key, lab, unit, ik, div, fmt in [("e_cana", "Cana moída", "mi t", "e_cana", 1000, NUM1), ("e_canap", "   Própria", "mi t", "e_canap", 1000, NUM1),
                                         ("e_canat", "   Terceiros", "mi t", "e_canat", 1000, NUM1), ("e_p_ac", "Produção de açúcar", "mil t", "e_p_ac", 1, NUM),
                                         ("e_p_et", "Produção de etanol", "mil m³", "e_p_et", 1, NUM), ("e_p_e2g", "Produção de E2G", "mil m³", "e_p_e2g", 1, NUM1),
                                         ("e_p_aeq", "Produção em açúcar equivalente", "mil t", "e_p_aeq", 1, NUM),
                                         ("e_v_ac", "Venda de açúcar próprio", "mil t", "e_v_ac", 1, NUM), ("e_v_et", "Venda de etanol próprio", "mil m³", "e_v_et", 1, NUM),
                                         ("e_v_cg", "Venda de energia própria", "mil MWh", "e_v_cg", 1, NUM)]:
        M.row(key, lab, unit, vals=hA(ik, f"/{div}" if div != 1 else ""), fmt=fmt, vfont=FGREEN)
    for key, lab, unit, ik, wk, fmt in [("e_atr", "ATR", "kg/t", "e_atr", "e_cana", NUM1), ("e_tch", "TCH cana própria", "t/ha", "e_tch", "e_canap", NUM1),
                                        ("e_mix", "Mix de produção: açúcar", "%", "e_mix", "e_cana", PCT), ("e_x_ac", "Preço médio do açúcar próprio", "R$/t", "e_x_ac", "e_v_ac", NUM),
                                        ("e_x_et", "Preço médio do etanol próprio", "R$/m³", "e_x_et", "e_v_et", NUM),
                                        ("e_x_en", "Preço médio da energia própria", "R$/MWh", "e_x_en", "e_v_cg", NUM),
                                        ("e_cc", "Custo caixa por t de açúcar equivalente", "R$/t", "e_cc", "e_v_aeq", NUM)]:
        M.row(key, lab + " (média ponderada)", unit, vals=on(HS, lambda c, ik=ik, wk=wk: f"={RI.W(ik, wk, c)}"), fmt=fmt, vfont=FGREEN)
    M.row("e_v_aeq", "Venda própria em açúcar equivalente", "mil t",
          vals=lambda c: (f"={RI.A('e_v_aeq', c)}" if c in HS else (f"={s1('e_v_aeq')}+{s2('e_v_aeq')}*{s1('e_v_aeq')}/{RI.A('e_v_aeq', '1S26')}" if c == OPEN else
                          (f"={xp('e_v_aeq', c)}*(1+{x('e_vg', c)})" if c in P else None))), style="bold", vfont=lambda c: FGREEN if c in HS else FB)
    M.row("e_vg", "% crescimento (2028E-29E: recuperação da moagem ao nível do FY26 | premissa Vision)", "%",
          vals=lambda c: (f"={x('e_v_aeq', c)}/{xp('e_v_aeq', c)}-1" if c in (2024, 2025, 2026) else ({2028: 0.05, 2029: 0.05}.get(c, 0.0) if c in P else None)),
          fmt=PCT, style="grey", vin=P)
    M.note("2S27E: venda própria do 2S26A × (1S27A / 1S26A), mantendo a quebra de safra do 1S27 (moagem de 44,3 mi t contra 59,6 mi t).")
    M.sub("3.2 DRE do segmento (gerencial: custos e despesas sem D&A)")
    M.row("e_rpt", "Receita líquida por t de açúcar equivalente vendido (inclui revenda)", "R$/t",
          vals=lambda c: (f"={x('e_rev', c)}/{x('e_v_aeq', c)}*1000" if c in HS + [OPEN] else (f"={xp('e_rpt', c)}*(1+{x('ipca', c)})" if c in P else None)), style="grey")
    M.row("e_rev", "Receita operacional líquida", "R$ mm",
          vals=lambda c: (f"={RI.A('e_rev', c)}" if c in HS else (f"={s1('e_rev')}+{s2('e_rev')}*{ve2s()}/{s2('e_v_aeq')}" if c == OPEN else
                          (f"={x('e_v_aeq', c)}*{x('e_rpt', c)}/1000" if c in P else None))), style="bold", vfont=lambda c: FGREEN if c in HS else FB)
    for key, lab, ik in [("e_r_ac", "   Açúcar", "e_r_ac"), ("e_r_et", "   Etanol", "e_r_et"), ("e_r_en", "   Energia elétrica", "e_r_en"), ("e_r_ou", "   Outros produtos e serviços", "e_r_ou")]:
        M.row(key, lab + " (série histórica)", "R$ mm", vals=on(HIST + ["1S26"], lambda c, ik=ik: f"={RI.A(ik, c)}"), vfont=FGREEN)
    M.row("e_cpv", "Custo dos produtos vendidos (sem D&A, inclui valor justo do ativo biológico)", "R$ mm",
          vals=lambda c: (f"={RI.A('e_cpv', c)}-{RI.A('e_da_cpv', c)}" if c in HS else (f"={x('e_lb', c)}-{x('e_rev', c)}" if c in PO else None)), vfont=g)
    M.row("e_lb", "Lucro bruto (sem D&A)", "R$ mm",
          vals=lambda c: (f"={x('e_rev', c)}+{x('e_cpv', c)}" if c in HS else (f"={x('e_ebitda', c)}-{x('e_sga', c)}-{x('e_oth', c)}" if c in PO else None)), style="bold")
    M.row("e_sga", "Despesas com vendas, gerais e administrativas (sem D&A)", "R$ mm",
          vals=lambda c: (f"={RI.A('e_sell', c)}+{RI.A('e_ga', c)}-{RI.A('e_da_sga', c)}" if c in HS else
                          (f"={s1('e_sell')}+{s1('e_ga')}-{s1('e_da_sga')}+({s2('e_sell')}+{s2('e_ga')}-{s2('e_da_sga')})*(1+{x('ipca', OPEN)})" if c == OPEN else
                           (f"={xp('e_sga', c)}*(1+{x('ipca', c)})" if c in P else None))), vfont=g)
    M.row("e_oth", "Outras receitas (despesas) operacionais e equivalência", "R$ mm",
          vals=lambda c: (f"={RI.A('e_oth', c)}+{RI.A('e_eq', c)}" if c in HS else (f"={x('e_oth', '1S27')}" if c == OPEN else ("=0" if c in P else None))), vfont=g)
    M.row("e_ebitda", "EBITDA", "R$ mm",
          vals=lambda c: (f"={x('e_lb', c)}+{x('e_sga', c)}+{x('e_oth', c)}" if c in HS else
                          (f"={x('e_eaj', c)}-{x('e_lease', c)}-{x('e_bio', c)}-{x('e_pont', c)}" if c in PO else None)), style="bold")
    M.row("e_lease", "(-) IFRS 16: arrendamentos pagos (custo da terra)", "R$ mm",
          vals=lambda c: (f"={RI.A('e_ifrs16', c)}" if c in HS else (f"={s1('e_ifrs16')}+{s2('e_ifrs16')}" if c == OPEN else
                          (f"={xp('e_lease', c)}*(1+{x('ipca', c)})" if c in P else None))), vfont=g)
    M.row("e_bio", "(+) Efeitos do ativo biológico", "R$ mm",
          vals=lambda c: (f"={RI.A('e_bio', c)}" if c in HS else (f"={x('e_bio', '1S27')}" if c == OPEN else ("=0" if c in P else None))), vfont=g)
    M.row("e_pont", "(+) Efeitos pontuais", "R$ mm",
          vals=lambda c: (f"={RI.A('e_pont', c)}" if c in HS else (f"={x('e_pont', '1S27')}" if c == OPEN else ("=0" if c in P else None))), vfont=g)
    idx = lambda c: "*".join(f"(1+{x('ipca', t)})" for t in range(2029, c + 1)) or "1"
    M.row("e_eaj", "EBITDA ajustado (pré-IFRS 16)", "R$ mm",
          vals=lambda c: (f"={x('e_ebitda', c)}+{x('e_lease', c)}+{x('e_bio', c)}+{x('e_pont', c)}" if c in HS else
                          (f"={s1('e_eaj')}+{ve2s()}*{d('e_mg2s')}/1000" if c == OPEN else
                           (f"=IF({d('s_em')}=0,{x('e_eaj_bo', c)},{x('e_v_aeq', c)}*{d('s_em')}*{idx(c)}/1000)" if c in P else None))), style="key")
    M.row("e_mgt", "EBITDA ajustado por t de açúcar equivalente vendido", "R$/t", vals=on(HS + PO, lambda c: f"={x('e_eaj', c)}/{x('e_v_aeq', c)}*1000"), style="bold")
    M.row("e_mg2s", "EBITDA ajustado por t no 2S27E = últimos 12 meses (RI)", "R$/t", d=f"={RI.A('e_eaj', 'LTM')}/{RI.A('e_v_aeq', 'LTM')}*1000", dfmt=NUM, din=True)
    M.row("e_mref", "Referência: EBITDA ajustado por t, média FY23-FY26 (RI)", "R$/t", d=lambda: f"=AVERAGE({COL[2023]}{M('e_mgt')}:{COL[2026]}{M('e_mgt')})", dfmt=NUM, style="grey")
    M.row("e_mg", "Margem EBITDA ajustada", "%", vals=on(HS + PO, lambda c: f"={x('e_eaj', c)}/{x('e_rev', c)}"), fmt=PCT, style="grey")
    M.row("e_da", "(-) Depreciação e amortização", "R$ mm",
          vals=lambda c: (f"={RI.A('e_da', c)}" if c in HS else (f"={s1('e_da')}+{s2('e_da')}" if c == OPEN else (f"=-{x('e_capm', c)}" if c in P else None))), vfont=g)
    M.row("e_ebit", "EBIT", "R$ mm",
          vals=lambda c: (f"={x('e_ebitda', c)}+{x('e_da', c)}" if c in HS + [OPEN] else (f"={x('e_eaj', c)}+{x('e_da', c)}" if c in P else None)), style="bold")
    M.row("e_rchk", "Check: EBITDA, EBITDA ajustado e EBIT contra o RI (tolerância de arredondamento: R$ 1 mm)", "R$ mm",
          vals=on(HS, lambda c: f"=IF(ABS({x('e_ebitda', c)}-{RI.A('e_ebitda', c)})<1,0,ROUND({x('e_ebitda', c)}-{RI.A('e_ebitda', c)},1))+IF(ABS({x('e_eaj', c)}-{RI.A('e_eaj', c)})<1,0,ROUND({x('e_eaj', c)}-{RI.A('e_eaj', c)},1))+IF(ABS({x('e_ebit', c)}-{RI.A('e_ebit', c)})<1,0,ROUND({x('e_ebit', c)}-{RI.A('e_ebit', c)},1))"),
          fmt=NUM1, style="grey")
    M.note("Projeção (2028E+) pré-IFRS 16: arrendamento de terra dentro do EBITDA ajustado; D&A sem direito de uso, igual ao capex recorrente (plantio e manutenção).")
    M.sub("3.3 Investimentos")
    M.row("e_capm", "Capex recorrente (plantio, tratos, entressafra e agroindustrial)", "R$ mm",
          vals=lambda c: (f"={RI.A('i_e_rec', c)}" if c in HS else (f"={s1('i_e_rec')}+{s2('i_e_rec')}*(1+{x('ipca', OPEN)})" if c == OPEN else
                          (f"={xp('e_capm', c)}*{x('e_v_aeq', c)}/{xp('e_v_aeq', c)}*(1+{x('ipca', c)})" if c in P else None))), vfont=g)
    M.row("e_cape_pct", "Capex de expansão: % do ritmo do 1S27A anualizado | premissa Vision (restrição do plano)", "%", d=0.5, dfmt=PCT, din=True)
    M.row("e_cape", "Capex de expansão (E2G, energia e outros)", "R$ mm",
          vals=lambda c: (f"={RI.A('i_e_exp', c)}" if c in HS else (f"={s1('i_e_exp')}+{s2('i_e_exp')}" if c == OPEN else
                          (f"=2*{s1('i_e_exp')}*{d('e_cape_pct')}" if c == 2028 else (f"={xp('e_cape', c)}*(1+{x('ipca', c)})" if c in P else None)))), vfont=g)
    M.row("e_capex", "Capex total", "R$ mm", vals=on(HS + PO, lambda c: f"={x('e_capm', c)}+{x('e_cape', c)}"), style="bold")
    M.row("e_capu", "Capex recorrente por t de açúcar equivalente", "R$/t", vals=on(HS + PO, lambda c: f"={x('e_capm', c)}/{x('e_v_aeq', c)}*1000"), style="grey")
    M.sub("3.4 Itens fora do EBITDA, capital de giro e impostos")
    M.row("e_adv", "Efeitos adversos: adiantamentos de clientes e forfaiting | premissa sem série no RI (calibrada no plano da companhia)", "R$ mm",
          vals=BO["e_adv"], vin=PO)
    M.row("e_wc", "Investimento em capital de giro (capital de giro / receita × variação da receita)", "R$ mm",
          vals=on(P, lambda c: f"={d('wc_r')}*({x('e_rev', c)}-{xp('e_rev', c)})"))
    M.row("e_tax", "IR/CS caixa (% do EBITDA ajustado, média FY24-FY26)", "R$ mm", vals=on(P, lambda c: f"=MAX(0,{x('e_eaj', c)}*{d('tx_r')})"))
    M.row("e_sale", "Venda de usinas (pré-paga 75% dos títulos RESA) | premissa", "R$ mm", vals=on(P, lambda c: 0), vin=P)
    M.row("e_nsam", "Amortização da dívida não sujeita | cronograma contratual, ref. blowout (sem série no RI)", "R$ mm", vals=BO["e_nsam"], vin=PO)
    M.row("e_thr", "Cash sweep RESA: caixa máximo (Anexo I do plano)", "R$ mm", vals=BO["e_thr"], vin=P)
    M.sub("3.5 Plano da companhia (blowout mai/26, p. 57; inclui a Argentina) | só referência")
    M.row("e_eaj_bo", "EBITDA ajustado | plano", "R$ mm", vals=BO["e_eaj"], vin=PO)
    M.row("e_wc_bo", "Investimento em capital de giro | plano", "R$ mm", vals=BO["e_wc"], vin=PO)
    M.row("e_tax_bo", "IR/CS | plano", "R$ mm", vals=BO["e_tax"], vin=PO)
    M.row("e_capex_bo", "Capex | plano", "R$ mm", vals={k: BO["e_capm"][k] + BO["e_cape"][k] for k in PO}, vin=PO)
    M.sub("3.6 Distribuição Argentina (vendida em set/26; fora da base da projeção)")
    HA = HIST + ["1S26"]
    M.row("a_vol", "Volume vendido", "mi m³", vals=on(HA, lambda c: f"={RI.A('a_vol', c)}/1000"), fmt=NUM2, vfont=FGREEN)
    M.row("a_rev", "Receita operacional líquida", "R$ mm", vals=on(HA, lambda c: f"={RI.A('a_rev', c)}"), vfont=FGREEN)
    M.row("a_eaj", "EBITDA ajustado", "R$ mm", vals=on(HA, lambda c: f"={RI.A('a_eaj', c)}"), vfont=FGREEN, style="bold")
    M.row("a_mg", "Margem EBITDA ajustada", "R$/m³", vals=on(HA, lambda c: f"={x('a_eaj', c)}/{x('a_vol', c)}"), style="grey")
    M.row("a_capex", "Capex", "R$ mm", vals=on(HA, lambda c: f"={RI.A('i_a', c)}"), vfont=FGREEN)
    M.sub("3.7 Corporativo e eliminações")
    M.row("k_rev", "Receita: corporativo e eliminações", "R$ mm",
          vals=lambda c: (f"={RI.A('x_rev', c)}-{x('c_rev', c)}-{x('e_rev', c)}" if c in HS else
                          (f"={x('k_rev', '1S27')}+({RI.A('x_rev', '2S26')}-{s2('c_rev')}-{s2('e_rev')})*(1+{x('ipca', OPEN)})" if c == OPEN else
                           (f"={xp('k_rev', c)}*{x('e_rev', c)}/{xp('e_rev', c)}" if c in P else None))))
    M.row("k_eaj", "EBITDA ajustado: corporativo e eliminações", "R$ mm",
          vals=lambda c: (f"={RI.A('x_eaj', c)}-{x('c_eaj', c)}-{x('e_eaj', c)}" if c in HS else (f"=2*{x('k_eaj', '1S27')}" if c == OPEN else
                          (f"={xp('k_eaj', c)}*(1+{x('ipca', c)})" if c in P else None))))
    M.note("Na base do 2T27 o G&A corporativo já está alocado aos segmentos (resíduo de R$ 11 mm no 1S27A); a projeção mantém esse ritmo.")
    M.blank()

    # =========================================================================================== 4. DRE
    M.sec("4. DRE consolidada (ex-Argentina) e por entidade")
    M.row("d_rev", "Receita operacional líquida", "R$ mm",
          vals=lambda c: (f"={RI.A('x_rev', c)}" if c in HS else f"={x('c_rev', c)}+{x('e_rev', c)}+{x('k_rev', c)}"),
          style="bold", vfont=lambda c: FGREEN if c in HS else FB)
    M.row("d_rev_c", "   Distribuição de combustíveis", "R$ mm", vals=on(HS + PO, lambda c: f"={x('c_rev', c)}"))
    M.row("d_rev_e", "   Etanol, açúcar e bioenergia", "R$ mm", vals=on(HS + PO, lambda c: f"={x('e_rev', c)}"))
    M.row("d_rev_k", "   Corporativo e eliminações", "R$ mm", vals=on(HS + PO, lambda c: f"={x('k_rev', c)}"))
    M.row("d_rev_g", "% crescimento", "%", vals=lambda c: (f"={x('d_rev', c)}/{xp('d_rev', c)}-1" if c in (2024, 2025, 2026) + tuple(P) else None), fmt=PCT, style="grey")
    M.row("d_eaj", "EBITDA ajustado (pré-IFRS 16)", "R$ mm",
          vals=lambda c: (f"={RI.A('x_eaj', c)}" if c in HS else f"={x('c_eaj', c)}+{x('e_eaj', c)}+{x('k_eaj', c)}"),
          style="key", vfont=lambda c: FGREEN if c in HS else FB)
    M.row("d_eaj_c", "   Distribuição de combustíveis", "R$ mm", vals=on(HS + PO, lambda c: f"={x('c_eaj', c)}"))
    M.row("d_eaj_e", "   Etanol, açúcar e bioenergia", "R$ mm", vals=on(HS + PO, lambda c: f"={x('e_eaj', c)}"))
    M.row("d_eaj_k", "   Corporativo e eliminações", "R$ mm", vals=on(HS + PO, lambda c: f"={x('k_eaj', c)}"))
    M.row("d_eaj_a", "Memo: EBITDA ajustado da Argentina (fora da base)", "R$ mm", vals=on(HA, lambda c: f"={x('a_eaj', c)}"), style="grey")
    M.row("d_mg", "Margem EBITDA ajustada", "%", vals=lambda c: f"={x('d_eaj', c)}/{x('d_rev', c)}", fmt=PCT, style="grey")
    M.row("d_adj", "(-) Ajustes do EBITDA: IFRS 15/16, ativo biológico e pontuais (histórico IFRS; projeção pré-IFRS 16)", "R$ mm",
          vals=lambda c: (f"={RI.A('x_ebitda', c)}-{RI.A('x_eaj', c)}" if c in HS else
                          (f"=-({x('c_ifrs15', c)}+{x('c_pont', c)}+{x('e_bio', c)}+{x('e_pont', c)})" if c in P else None)), vfont=g)
    M.row("d_ebitda", "EBITDA", "R$ mm", vals=on(HS + P, lambda c: f"={x('d_eaj', c)}+{x('d_adj', c)}"), style="bold")
    M.row("d_da", "(-) Depreciação e amortização", "R$ mm",
          vals=lambda c: (f"={RI.A('x_da', c)}" if c in HS else (f"={x('c_da', c)}+{x('e_da', c)}" if c in P else None)), vfont=g)
    M.row("d_ebit", "EBIT", "R$ mm",
          vals=lambda c: (f"={RI.A('x_ebit', c)}" if c in HS else (f"={x('d_ebitda', c)}+{x('d_da', c)}" if c in P else None)),
          style="bold", vfont=lambda c: FGREEN if c in HS else FB)
    M.row("d_arg", "EBIT da Argentina (dentro do consolidado até o 4T26 na série histórica)", "R$ mm", vals=on(HS, lambda c: f"={RI.A('x_arg_ebit', c)}"), vfont=FGREEN)
    M.row("d_rf", "Resultado financeiro", "R$ mm",
          vals=lambda c: (f"={RI.A('rf', c)}" if c in HS else (f"={x('c_rf', c)}+{x('e_rf', c)}" if c in P else None)), vfont=g)
    M.row("d_ebt", "Resultado antes dos tributos", "R$ mm",
          vals=lambda c: (f"={x('d_ebit', c)}+{x('d_arg', c)}+{x('d_rf', c)}" if c in HS else (f"={x('d_ebit', c)}+{x('d_rf', c)}" if c in P else None)))
    M.row("d_ir", "IR/CS", "R$ mm",
          vals=lambda c: (f"={RI.A('ir', c)}" if c in HS else (f"=-({x('c_tax', c)}+{x('e_tax', c)})" if c in P else None)), vfont=g)
    M.row("d_nci", "Participação de não controladores", "R$ mm", vals=on(HS, lambda c: f"={RI.A('nci', c)}"), vfont=FGREEN)
    M.row("d_disc", "Operações descontinuadas (Argentina, a partir da reapresentação do 2T27)", "R$ mm",
          vals=lambda c: (f"={RI.A('disc', c)}" if c in HS else ("=0" if c in P else None)), vfont=g)
    M.row("d_ll", "Lucro (prejuízo) líquido", "R$ mm",
          vals=lambda c: (f"={x('d_ebt', c)}+{x('d_ir', c)}+{x('d_nci', c)}+{x('d_disc', c)}" if c in HS else (f"={x('d_ebt', c)}+{x('d_ir', c)}" if c in P else None)),
          style="key")
    M.row("d_llchk", "Check: lucro líquido contra o RI", "R$ mm", vals=on(HS, lambda c: f"=ROUND({x('d_ll', c)}-{RI.A('ll', c)},1)"), fmt=NUM1, style="grey")
    M.row("c_ll", "   Lucro líquido Raízen S.A. (Distribuição e corporativo)", "R$ mm",
          vals=on(P, lambda c: f"={x('c_eaj', c)}-{x('c_ifrs15', c)}-{x('c_pont', c)}+{x('k_eaj', c)}+{x('c_da', c)}+{x('c_rf', c)}-{x('c_tax', c)}"))
    M.row("e_ll", "   Lucro líquido Raízen Energia", "R$ mm",
          vals=on(P, lambda c: f"={x('e_eaj', c)}-{x('e_bio', c)}-{x('e_pont', c)}+{x('e_da', c)}+{x('e_rf', c)}-{x('e_tax', c)}"))
    M.note("Histórico na base ex-Argentina: trimestres da série histórica sem o segmento Argentina (EBIT da Argentina em linha própria); 1T26 em diante como reapresentado no 2T27.")
    M.note("2027E: ano do evento (RE, transação tributária, closing); a DRE consolidada para no EBITDA e o balanço de abertura é pro forma (seção 8).")
    M.sub("4.1 Conciliação: RI × CVM (consolidado como reportado, com Argentina)")
    M.row("cv_rev", "Receita: RI (como reportada) − CVM", "R$ mm", vals=on(HIST, lambda c: f"={RI.A('rev', c)}-{cvm('rec', c)}"), fmt=NUM1, style="grey")
    M.row("cv_ll", "Lucro líquido: RI − CVM", "R$ mm", vals=on(HIST, lambda c: f"={RI.A('ll', c)}-{cvm('ll', c)}"), fmt=NUM1, style="grey")
    M.row("cv_pl", "Patrimônio líquido: RI − CVM", "R$ mm", vals=on(HIST, lambda c: f"={RI.A('b_pl', c)}-{cvm('pl', c)}"), fmt=NUM1, style="grey")
    M.note("No FY26 a receita do RI soma 1T26-2T26 sem a Argentina (reapresentação do 2T27) e 3T26-4T26 com a Argentina; a CVM traz o ano todo com a Argentina.")
    M.blank()
    # =========================================================================================== 5. FCFF POR SEGMENTO
    M.sec("5. Fluxo de caixa livre para a firma (FCFF) por segmento")
    for p, ent in (("c", "Raízen S.A. | Distribuição e corporativo"), ("e", "Raízen Energia | EAB")):
        M.sub(ent)
        M.row(f"{p}_f_hist", "Histórico: EBITDA ajustado − capex (aproximação do caixa operacional antes de capital de giro)", "R$ mm",
              vals=on(HS, lambda c, p=p: f"={x(p + '_eaj', c)}-{x(p + '_capex', c)}"), style="grey")
        M.row(f"{p}_f_eaj", "EBITDA ajustado (pré-IFRS 16)", "R$ mm", vals=on(P, lambda c, p=p: f"={x(p + '_eaj', c)}"))
        if p == "c":
            M.row("c_f_cred", "(-) Créditos fiscais não caixa", "R$ mm", vals=on(P, lambda c: f"=-{x('c_cred', c)}"))
            M.row("c_f_ga", "(+/-) Corporativo e eliminações (EBITDA)", "R$ mm", vals=on(P, lambda c: f"={x('k_eaj', c)}"))
        else:
            M.row("e_f_cred", "(-) Efeitos adversos (adiantamentos de clientes e forfaiting)", "R$ mm", vals=on(P, lambda c: f"=-{x('e_adv', c)}"))
            M.row("e_f_ga", "(-) Outros", "R$ mm", vals=on(P, lambda c: "=0"))
        M.row(f"{p}_f_wc", "(-) Investimento em capital de giro", "R$ mm", vals=on(P, lambda c, p=p: f"=-{x(p + '_wc', c)}"))
        M.row(f"{p}_f_tax", "(-) IR/CS caixa", "R$ mm", vals=on(P, lambda c, p=p: f"=-{x(p + '_tax', c)}"))
        M.row(f"{p}_f_cfo", "Fluxo de caixa operacional", "R$ mm", vals=on(P, lambda c, p=p: f"=SUM({COL[c]}{M(p + '_f_eaj')}:{COL[c]}{M(p + '_f_tax')})"), style="bold")
        M.row(f"{p}_f_capex", "(-) Capex", "R$ mm", vals=on(P, lambda c, p=p: f"=-{x(p + '_capex', c)}"))
        M.row(f"{p}_f_sale", "(+) Venda de ativos", "R$ mm", vals=on(P, lambda c, p=p: f"={x(p + '_sale', c)}"))
        M.row(f"{p}_fcff", "FCFF", "R$ mm", vals=on(P, lambda c, p=p: f"={x(p + '_f_cfo', c)}+{x(p + '_f_capex', c)}+{x(p + '_f_sale', c)}"), style="key")
        M.row(f"{p}_f_conv", "Conversão FCFF / EBITDA ajustado", "%", vals=on(P, lambda c, p=p: f"=IFERROR({x(p + '_fcff', c)}/{x(p + '_eaj', c)},0)"), fmt=PCT, style="grey")
    M.blank()

    # =========================================================================================== 6. DÍVIDA REESTRUTURADA
    M.sec("6. Dívida reestruturada | Plano de RE, Opção A (pagamento por segmento com o FCFF projetado)")
    M.sub("6.1 Termos do plano (cl. 3.2 e anexos) e balanço de abertura no closing")
    M.row("claims", "Créditos sujeitos (sentença de 30/07/2026)", "R$ mm", d=65140, din=True)
    M.row("pct_b", "% dos créditos na Opção B (padrão para quem não elege)", "%", d=0.0, dfmt=PCT, din=True)
    M.row("pct_c", "% dos créditos na Opção C (teto de R$ 150 mm ÷ 75%)", "%", d=lambda: f"=200/{d('claims')}", dfmt=PCT2)
    M.row("pct_a", "% dos créditos na Opção A", "%", d=lambda: f"=1-{d('pct_b')}-{d('pct_c')}", dfmt=PCT)
    M.row("claims_a", "Créditos na Opção A", "R$ mm", d=lambda: f"={d('claims')}*{d('pct_a')}", style="bold")
    for key, lab, unit, v, fmt in [("a_rsa", "Títulos RSA por R$ 1,00 de crédito", "R$", 0.374, "0.000"),
                                   ("a_resa", "Títulos RESA por R$ 1,00 de crédito", "R$", 0.176, "0.000"),
                                   ("a_units", "Units Raízen S.A. por R$ 1,00 de crédito", "R$", 0.45, "0.000"),
                                   ("w_usd", "Mix de moedas dos créditos: USD (Anexo D, PTAX 03/06/26)", "%", 0.595, PCT),
                                   ("w_brl", "Mix de moedas dos créditos: BRL (Anexo D)", "%", 0.360, PCT),
                                   ("w_eur", "Mix de moedas dos créditos: EUR (Anexo D)", "%", 0.046, PCT),
                                   ("c_rsa_usd", "Cupom RSA USD (Anexo II)", "% a.a.", 0.085, PCT2),
                                   ("s_rsa_brl", "Cupom RSA BRL: spread sobre o CDI (Anexo III)", "% a.a.", 0.0275, PCT2),
                                   ("c_rsa_eur", "Cupom RSA EUR (cl. 3.2.1.5)", "% a.a.", 0.0765, PCT2),
                                   ("c_resa_usd", "Cupom RESA USD (Anexo I)", "% a.a.", 0.07, PCT2),
                                   ("s_resa_brl", "Cupom RESA BRL: spread sobre o CDI (Anexo IV)", "% a.a.", 0.0125, PCT2),
                                   ("c_resa_ipca", "Cupom RESA incentivada (Lei 12.431): sobre o IPCA", "% a.a.", 0.09, PCT2),
                                   ("c_resa_eur", "Cupom RESA EUR (cl. 3.2.2.5)", "% a.a.", 0.0615, PCT2),
                                   ("pik_on", "RESA: PIK nos 3 primeiros anos (1/0)", "flag", 1, "0"),
                                   ("pik_prem", "RESA: prêmio do PIK sobre o cupom", "% a.a.", 0.02, PCT2)]:
        M.row(key, lab, unit, d=v, dfmt=fmt, din=True)
    M.row("d_filing", "Data do pedido de RE", "data", d=date(2026, 3, 10), dfmt=DT, din=True)
    M.row("d_close", "Data de closing (longstop, cl. 9.4)", "data", d=date(2027, 3, 31), dfmt=DT, din=True)
    M.row("cdi_acc", "CDI médio entre o pedido e o closing", "% a.a.", d=0.142, dfmt=PCT, din=True)
    M.row("ipca_acc", "IPCA acumulado entre o pedido e o closing", "%", d=0.040, dfmt=PCT, din=True)
    M.row("yf_acc", "Prazo entre o pedido e o closing", "anos", d=lambda: f"=YEARFRAC({d('d_filing')},{d('d_close')},1)", dfmt=NUM4)
    nm = lambda: f"({d('w_usd')}+{d('w_brl')}+{d('w_eur')})"
    M.row("acc_rsa", "Fator de acúmulo da face RSA (juros desde o pedido, cl. 3.2.1.3; ponderado por moeda)", "x",
          d=lambda: f"=({d('w_usd')}*(1+{d('c_rsa_usd')})^{d('yf_acc')}+{d('w_brl')}*((1+{d('cdi_acc')})*(1+{d('s_rsa_brl')}))^{d('yf_acc')}"
                    f"+{d('w_eur')}*(1+{d('c_rsa_eur')})^{d('yf_acc')})/{nm()}", dfmt=NUM4)
    M.row("acc_resa", "Fator de acúmulo da face RESA (ponderado por moeda)", "x",
          d=lambda: f"=({d('w_usd')}*(1+{d('c_resa_usd')})^{d('yf_acc')}+{d('w_brl')}*((1+{d('cdi_acc')})*(1+{d('s_resa_brl')}))^{d('yf_acc')}"
                    f"+{d('w_eur')}*(1+{d('c_resa_eur')})^{d('yf_acc')})/{nm()}", dfmt=NUM4)
    M.row("rsa_face", "Títulos RSA no closing (face)", "R$ mm", d=lambda: f"={d('claims_a')}*{d('a_rsa')}*{d('acc_rsa')}", style="bold")
    M.row("resa_face", "Títulos RESA no closing (face, antes do pré-pagamento)", "R$ mm", d=lambda: f"={d('claims_a')}*{d('a_resa')}*{d('acc_resa')}", style="bold")
    M.row("prepay", "Pré-pagamento dos títulos RESA 2033 ao par (fato relevante de 23/11/26)", "R$ mm", d=3000, din=True)
    M.row("px_conv", "Preço de emissão das units", "R$/ação", d=0.25, dfmt=NUM2, din=True)
    M.row("sh_cred", "Ações emitidas aos credores", "milhões", d=lambda: f"={d('claims_a')}*{d('a_units')}/{d('px_conv')}")
    M.row("shell", "Aporte Shell (a R$ 0,25/ação)", "R$ mm", d=3500, din=True)
    M.row("agua", "Aporte Aguassanta (potencial)", "R$ mm", d=500, din=True)
    M.row("sh_ex", "Ações existentes | validar no formulário de referência", "milhões", d=10350, din=True)
    M.row("sh_tot", "Ações totais após o closing", "milhões", d=lambda: f"={d('sh_cred')}+({d('shell')}+{d('agua')})/{d('px_conv')}+{d('sh_ex')}")
    M.row("stake", "Participação dos credores na Raízen S.A.", "%", d=lambda: f"={d('sh_cred')}/{d('sh_tot')}", dfmt=PCT, style="bold")
    M.row("prepay_sa", "% do pré-pagamento RESA pago com caixa da Raízen S.A.", "%", d=0.0, dfmt=PCT, din=True)
    M.row("ns_c", "Dívida não sujeita no closing: Raízen S.A.", "R$ mm", d=2800, din=True)
    M.row("ns_e", "Dívida não sujeita no closing: Raízen Energia", "R$ mm", d=4000, din=True)
    M.sub("6.1b Caixa até o closing: set/26 (RI) → mar/27E (Vision)")
    M.row("cb_set", "Caixa, equivalentes e caixa restrito em set/26 (RI)", "R$ mm", d=lambda: f"={x('b_cash', '1S27')}", dfont=FGREEN)
    M.row("cb_eaj", "(+) EBITDA ajustado do 2S27E (Distribuição + EAB + corporativo)", "R$ mm", d=lambda: f"={x('d_eaj', OPEN)}-{x('d_eaj', '1S27')}")
    M.row("cb_capex", "(-) Capex do 2S27E", "R$ mm",
          d=lambda: f"=-({x('c_capex', OPEN)}-{x('c_capex', '1S27')}+{x('e_capex', OPEN)}-{x('e_capex', '1S27')})")
    M.row("cb_wc", "(+/-) Capital de giro do 2S27E | premissa Vision", "R$ mm", d=0, din=True)
    M.row("cb_tax", "(-) IR/CS caixa do 2S27E", "R$ mm", d=lambda: f"=-MAX(0,{d('cb_eaj')}*{d('tx_r')})")
    M.row("cb_fin", "(+) Receita financeira do 2S27E (CDI sobre o caixa de set/26)", "R$ mm", d=lambda: f"={d('cb_set')}*{x('cdi', OPEN)}/2")
    M.row("cb_deal", "(-) Transação tributária federal (fato relevante de 28/10/2026)", "R$ mm", d=-2500, din=True)
    M.row("cb_shell", "(+) Aporte de capital da Shell no closing", "R$ mm", d=lambda: f"={d('shell')}", dfont=F)
    M.row("cb_acc", "(-) ACCs, FINEM e derivativos fora do plano | premissa (ref. blowout out/26)", "R$ mm", d=-4000, din=True)
    M.row("cb_oth", "(+/-) Outros (desinvestimentos do 2S, Aguassanta) | premissa", "R$ mm", d=0, din=True)
    M.row("cash_cons", "Caixa consolidado no closing, antes do pré-pagamento da RESA", "R$ mm",
          d=lambda: f"=SUM({d('cb_set')}:{d('cb_oth')})", style="bold")
    M.row("cash_bo", "Memo: blowout out/26 (caixa final da safra 26/27)", "R$ mm", d=18100, din=True, style="grey")
    M.row("cash_en_pct", "% do caixa no closing alocado à Raízen Energia, antes do pré-pagamento | divisão não definida no Exhibit 5.4 (ref. blowout: 9,4 ÷ 18,1)",
          "%", d=0.52, dfmt=PCT, din=True)
    M.row("cash_en", "Caixa alocado à Raízen Energia, antes do pré-pagamento", "R$ mm", d=lambda: f"={d('cash_cons')}*{d('cash_en_pct')}")
    M.sub("6.2 Liquidez, cash sweep e refinanciamento")
    for key, lab, unit, v, fmt in [("minc_c", "Caixa mínimo: Raízen S.A.", "R$ mm", 2000, NUM), ("minc_e", "Caixa mínimo: Raízen Energia", "R$ mm", 4000, NUM),
                                   ("sweep_c", "Cash sweep RSA: caixa acima de R$ 3,5 bi corrigido pelo IPCA (Anexo II)", "R$ mm", 3500, NUM),
                                   ("lev_c", "Refinanciamento: dívida bruta máxima / EBITDA (Raízen S.A.)", "x", 3.5, MULT),
                                   ("lev_e", "Refinanciamento: dívida bruta máxima / EBITDA (Raízen Energia)", "x", 2.5, MULT),
                                   ("r_ns_c", "Juros da dívida não sujeita: Raízen S.A.", "% a.a.", 0.09, PCT),
                                   ("r_ns_e", "Juros da dívida não sujeita: Raízen Energia", "% a.a.", 0.06, PCT),
                                   ("asw", "% da venda de ativos destinado a pré-pagar os títulos (Anexos I e II)", "%", 0.75, PCT),
                                   ("minj", "Caixa abaixo do qual os juros dos títulos deixam de ser pagos (inadimplência)", "R$ mm", 0, NUM)]:
        M.row(key, lab, unit, d=v, dfmt=fmt, din=True)

    def waterfall(p, ent):
        c_ = p == "c"
        tit = "RSA" if c_ else "RESA"
        mat1, mat2 = (2032, 2034) if c_ else (2033, 2035)
        w = lambda: f"({d('w_usd')}+{d('w_brl')}+{d('w_eur')})"
        cpn = (lambda c: f"=({d('w_usd')}*{d('c_rsa_usd')}+{d('w_brl')}*({x('cdi', c)}+{d('s_rsa_brl')})+{d('w_eur')}*{d('c_rsa_eur')})/{w()}") if c_ else \
              (lambda c: f"=({d('w_usd')}*{d('c_resa_usd')}+{d('w_brl')}*({x('cdi', c)}+{d('s_resa_brl')})+{d('w_eur')}*{d('c_resa_eur')})/{w()}")
        mc = lambda: d("minc_c" if c_ else "minc_e")
        lev = lambda: d("lev_c" if c_ else "lev_e")
        M.sub(f"6.{3 if c_ else 4} {ent}: cascata dos títulos {tit} e do caixa")
        M.row(f"{p}_cpn", "Cupom médio ponderado por moeda", "% a.a.", vals=on(P, cpn), fmt=PCT2, style="grey")
        M.row(f"{p}_pikf", "PIK no ano (1/0)", "flag", vals=on(P, lambda c: "=0" if c_ else f"=IF(AND({d('pik_on')}=1,{c}<=2030),1,0)"), fmt="0", style="grey")
        M.row(f"{p}_tbop", f"Títulos {tit}: saldo inicial", "R$ mm", vals=on(P, lambda c: f"={xp(p + '_tit', c)}"))
        M.row(f"{p}_pik", "(+) Juros capitalizados (PIK, cupom + prêmio)", "R$ mm",
              vals=on(P, lambda c: f"=IF({x(p + '_pikf', c)}=1,{x(p + '_tbop', c)}*({x(p + '_cpn', c)}+{d('pik_prem')}),0)"))
        M.row(f"{p}_icash", "Juros pagos em caixa", "R$ mm", vals=on(P, lambda c: f"=IF({x(p + '_pikf', c)}=1,0,{x(p + '_tbop', c)}*{x(p + '_cpn', c)})"))
        M.row(f"{p}_due", f"(-) Vencimento programado ({'50% em 2032 e 50% em 2034' if c_ else '50% em 2033 e 50% em 2035'})", "R$ mm",
              vals=on(P, lambda c: (f"=-{0.5 if c == mat1 else 1}*({x(p + '_tbop', c)}+{x(p + '_pik', c)})" if c in (mat1, mat2) else "=0")))
        M.row(f"{p}_asw", "(-) Pré-pagamento obrigatório com venda de ativos (ao par)", "R$ mm",
              vals=on(P, lambda c: f"=-MIN({x(p + '_tbop', c)}+{x(p + '_pik', c)}+{x(p + '_due', c)},{d('asw')}*{x(p + '_sale', c)})"))
        M.row(f"{p}_int_ns", "(-) Juros da dívida não sujeita", "R$ mm", vals=on(P, lambda c: f"=-{xp(p + '_ns', c)}*{d('r_ns_c' if c_ else 'r_ns_e')}"))
        M.row(f"{p}_int_rv", "(-) Juros do refinanciamento", "R$ mm", vals=on(P, lambda c: f"=-{xp(p + '_rv', c)}*{x('rrate', c)}"))
        M.row(f"{p}_fin", "(+) Receita financeira (CDI sobre o caixa inicial)", "R$ mm", vals=on(P, lambda c: f"={xp(p + '_cash', c)}*{x('cdi', c)}"))
        M.row(f"{p}_nspd", "(-) Amortização da dívida não sujeita", "R$ mm", vals=on(P, lambda c: f"=-MIN({xp(p + '_ns', c)},{x(p + '_nsam', c)})"))
        M.row(f"{p}_cb", "Caixa antes de refinanciamento e cash sweep", "R$ mm",
              vals=on(P, lambda c: f"={xp(p + '_cash', c)}+{x(p + '_fcff', c)}-{x(p + '_icash', c)}+{x(p + '_int_ns', c)}+{x(p + '_int_rv', c)}"
                                   f"+{x(p + '_fin', c)}+{x(p + '_nspd', c)}+{x(p + '_due', c)}+{x(p + '_asw', c)}"))
        M.row(f"{p}_draw", "(+) Refinanciamento sacado (dívida bruta ≤ teto × EBITDA)", "R$ mm",
              vals=on(P, lambda c: f"=MIN(MAX(0,{lev()}*{x(p + '_eaj', c)}-({x(p + '_tbop', c)}+{x(p + '_pik', c)}+{x(p + '_due', c)}+{x(p + '_asw', c)})"
                                   f"-({xp(p + '_ns', c)}+{x(p + '_nspd', c)})-{xp(p + '_rv', c)}),MAX(0,{mc()}-{x(p + '_cb', c)}))"))
        M.row(f"{p}_unpaid", "Vencimento não pago por falta de liquidez", "R$ mm",
              vals=on(P, lambda c: f"=MIN(-{x(p + '_due', c)},MAX(0,{mc()}-{x(p + '_cb', c)}-{x(p + '_draw', c)}))"))
        M.row(f"{p}_iunp", "Juros não pagos por falta de liquidez (capitalizados no saldo)", "R$ mm",
              vals=on(P, lambda c: f"=MIN({x(p + '_icash', c)},MAX(0,{d('minj')}-{x(p + '_cb', c)}-{x(p + '_draw', c)}-{x(p + '_unpaid', c)}))"))
        M.row(f"{p}_ipr", "Juros pagos / juros devidos", "%", vals=on(P, lambda c: f"=IFERROR(1-{x(p + '_iunp', c)}/{x(p + '_icash', c)},1)"), fmt=PCT, style="grey")
        M.row(f"{p}_ca", "Caixa após refinanciamento", "R$ mm",
              vals=on(P, lambda c: f"={x(p + '_cb', c)}+{x(p + '_draw', c)}+{x(p + '_unpaid', c)}+{x(p + '_iunp', c)}"))
        if c_:
            M.row("c_thr", "Caixa máximo antes do sweep (R$ 3,5 bi × IPCA + 6 meses de juros)", "R$ mm",
                  vals=on(P, lambda c: f"=MAX({mc()},{d('sweep_c')}*" + "*".join(f"(1+{x('ipca', t)})" for t in range(2028, c + 1)) + f"+0.5*{x('c_icash', c)})"))
        else:
            M.row("e_thr2", "Caixa máximo antes do sweep (Anexo I + 6 meses de juros)", "R$ mm",
                  vals=on(P, lambda c: f"=MAX({mc()},{x('e_thr', c)}+0.5*{x('e_icash', c)})"))
        thr = "c_thr" if c_ else "e_thr2"
        M.row(f"{p}_rvrep", "(-) Amortização do refinanciamento", "R$ mm",
              vals=on(P, lambda c: f"=-MIN({xp(p + '_rv', c)}+{x(p + '_draw', c)},MAX(0,{x(p + '_ca', c)}-{mc()}))"))
        M.row(f"{p}_sweep", "(-) Cash sweep para os títulos (ao par)", "R$ mm",
              vals=on(P, lambda c: f"=-MIN({x(p + '_tbop', c)}+{x(p + '_pik', c)}+{x(p + '_due', c)}+{x(p + '_asw', c)},"
                                   f"MAX(0,{x(p + '_ca', c)}+{x(p + '_rvrep', c)}-{x(thr, c)}))"))
        M.row(f"{p}_tit", f"Títulos {tit}: saldo final", "R$ mm",
              vals=lambda c: ((f"={d('rsa_face')}" if c_ else f"={d('resa_face')}-{d('prepay')}") if c == OPEN else
                              (f"={x(p + '_tbop', c)}+{x(p + '_pik', c)}+{x(p + '_due', c)}+{x(p + '_unpaid', c)}+{x(p + '_asw', c)}+{x(p + '_sweep', c)}+{x(p + '_iunp', c)}" if c in P else None)),
              style="bold")
        M.row(f"{p}_ns", "Dívida não sujeita: saldo final", "R$ mm",
              vals=lambda c: (f"={d('ns_c' if c_ else 'ns_e')}" if c == OPEN else (f"={xp(p + '_ns', c)}+{x(p + '_nspd', c)}" if c in P else None)))
        M.row(f"{p}_rv", "Refinanciamento (revolver): saldo final", "R$ mm",
              vals=lambda c: ("=0" if c == OPEN else (f"={xp(p + '_rv', c)}+{x(p + '_draw', c)}+{x(p + '_rvrep', c)}" if c in P else None)))
        M.row(f"{p}_cash", "Caixa: saldo final", "R$ mm",
              vals=lambda c: ((f"={d('cash_cons')}-{d('cash_en')}-{d('prepay')}*{d('prepay_sa')}" if c_ else f"={d('cash_en')}-{d('prepay')}*(1-{d('prepay_sa')})")
                              if c == OPEN else (f"={x(p + '_ca', c)}+{x(p + '_rvrep', c)}+{x(p + '_sweep', c)}" if c in P else None)), style="bold")
        M.row(f"{p}_flow", f"Fluxo aos detentores dos títulos {tit} (juros + principal)", "R$ mm",
              vals=on(P, lambda c: f"={x(p + '_icash', c)}-{x(p + '_iunp', c)}-{x(p + '_due', c)}-{x(p + '_unpaid', c)}-{x(p + '_asw', c)}-{x(p + '_sweep', c)}"), style="key")
        M.row(f"{p}_prat", "Principal pago no ano / saldo devedor (para o fluxo do papel)", "%",
              vals=on(P, lambda c: f"=IFERROR((-{x(p + '_due', c)}-{x(p + '_unpaid', c)}-{x(p + '_asw', c)}-{x(p + '_sweep', c)})/({x(p + '_tbop', c)}+{x(p + '_pik', c)}),0)"),
              fmt=PCT, style="grey")
        M.row(f"{p}_rf", "Resultado financeiro da entidade (para a DRE)", "R$ mm",
              vals=on(P, lambda c: f"=-{x(p + '_icash', c)}-{x(p + '_pik', c)}+{x(p + '_int_ns', c)}+{x(p + '_int_rv', c)}+{x(p + '_fin', c)}"), style="grey")
        M.row(f"{p}_gap", "Necessidade de liquidez não coberta (caixa negativo)", "R$ mm", vals=on(P, lambda c: f"=MAX(0,-{x(p + '_cash', c)})"))
        M.row(f"{p}_flag", "Alerta: inadimplência (principal ou juros) ou caixa abaixo do mínimo", "",
              vals=on(P, lambda c: f'=IF(OR({x(p + "_unpaid", c)}+{x(p + "_iunp", c)}>0.5,{x(p + "_cash", c)}<{mc()}-0.5),"ALERTA","ok")'), fmt="@", style="grey")

    waterfall("c", "Raízen S.A.")
    waterfall("e", "Raízen Energia")
    M.sub("6.5 Capacidade de pagamento")
    for p, tit in (("c", "RSA"), ("e", "RESA")):
        M.row(f"{p}_svc", f"Serviço dos títulos {tit} (juros em caixa + vencimentos)", "R$ mm",
              vals=on(P, lambda c, p=p: f"={x(p + '_icash', c)}-{x(p + '_due', c)}"))
        M.row(f"{p}_cov", f"FCFF / serviço dos títulos {tit} + dívida não sujeita", "x",
              vals=on(P, lambda c, p=p: f"=IFERROR({x(p + '_fcff', c)}/({x(p + '_svc', c)}-{x(p + '_int_ns', c)}-{x(p + '_nspd', c)}),0)"), fmt=MULT2)
        M.row(f"{p}_lev", f"Dívida líquida / EBITDA ajustado | {'Raízen S.A.' if p == 'c' else 'Raízen Energia'}", "x",
              vals=on(PO, lambda c, p=p: f"=IFERROR(({x(p + '_tit', c)}+{x(p + '_ns', c)}+{x(p + '_rv', c)}-{x(p + '_cash', c)})/{x(p + '_eaj', c)},0)"), fmt=MULT)
        M.row(f"{p}_rvpk", f"Pico do refinanciamento necessário | {tit}", "R$ mm", d=lambda p=p: f"=MAX({rng(p + '_rv', 2028)})", style="bold")
        M.row(f"{p}_unp", f"Principal {tit} não pago no horizonte", "R$ mm", d=lambda p=p: f"=SUM({rng(p + '_unpaid', 2028)})", style="bold")
        M.row(f"{p}_iunpt", f"Juros {tit} não pagos no horizonte", "R$ mm", d=lambda p=p: f"=SUM({rng(p + '_iunp', 2028)})", style="bold")
        M.row(f"{p}_gapmx", f"Maior necessidade de liquidez não coberta | {'Raízen S.A.' if p == 'c' else 'Raízen Energia'}", "R$ mm",
              d=lambda p=p: f"=MAX({rng(p + '_gap', 2028)})")
        M.row(f"{p}_mcov", "Menor cobertura no horizonte", "x", d=lambda p=p: f"=MIN({rng(p + '_cov', 2028)})", dfmt=MULT2)
    M.blank()

    # =========================================================================================== 7. DFC
    M.sec("7. Fluxo de caixa consolidado")
    ra = lambda key: (lambda c: f"={RI.A(key, c)}")
    M.row("f_eaj", "EBITDA ajustado (pré-IFRS 16)", "R$ mm", vals=on(P, lambda c: f"={x('d_eaj', c)}"))
    M.row("f_cred", "(-) Créditos fiscais não caixa (Raízen S.A.)", "R$ mm", vals=on(P, lambda c: f"={x('c_f_cred', c)}"))
    M.row("f_adv", "(-) Efeitos adversos (Raízen Energia)", "R$ mm", vals=on(P, lambda c: f"={x('e_f_cred', c)}"))
    M.row("f_wc", "(-) Capital de giro", "R$ mm", vals=on(P, lambda c: f"={x('c_f_wc', c)}+{x('e_f_wc', c)}"))
    M.row("f_tax", "(-) IR/CS", "R$ mm", vals=on(P, lambda c: f"={x('c_f_tax', c)}+{x('e_f_tax', c)}"))
    M.row("f_cfo", "Fluxo de caixa operacional", "R$ mm",
          vals=lambda c: (ra("f_cfo")(c) if c in HS else (f"={RI.A('f_cfo', '1S27')}+{d('cb_eaj')}+{d('cb_wc')}+{d('cb_tax')}" if c == OPEN else
                          f"=SUM({COL[c]}{M('f_eaj')}:{COL[c]}{M('f_tax')})")), style="bold", vfont=lambda c: FGREEN if c in HS else FB)
    M.row("f_capex", "(-) Capex", "R$ mm",
          vals=lambda c: (ra("f_capex")(c) if c in HS else (f"={RI.A('f_capex', '1S27')}+{d('cb_capex')}" if c == OPEN else
                          f"=-({x('c_capex', c)}+{x('e_capex', c)})")), vfont=g)
    M.row("f_sale", "(+) Venda de ativos, desinvestimentos e outros investimentos", "R$ mm",
          vals=lambda c: (f"={RI.A('f_cfi', c)}-{RI.A('f_capex', c)}" if c in HS else (f"={RI.A('f_cfi', '1S27')}-{RI.A('f_capex', '1S27')}+{d('cb_oth')}" if c == OPEN else
                          f"={x('c_sale', c)}+{x('e_sale', c)}")), vfont=g)
    M.row("f_fcff", "FCFF consolidado", "R$ mm", vals=lambda c: f"={x('f_cfo', c)}+{x('f_capex', c)}+{x('f_sale', c)}", style="key")
    M.row("f_int", "(-) Juros pagos", "R$ mm",
          vals=lambda c: (ra("f_jur")(c) if c in HS else (f"={RI.A('f_jur', '1S27')}" if c == OPEN else
                          f"=-({x('c_icash', c)}-{x('c_iunp', c)}+{x('e_icash', c)}-{x('e_iunp', c)})+{x('c_int_ns', c)}+{x('e_int_ns', c)}+{x('c_int_rv', c)}+{x('e_int_rv', c)}")),
          vfont=g)
    M.row("f_fin", "(+) Receita financeira", "R$ mm", vals=lambda c: (f"={d('cb_fin')}" if c == OPEN else (f"={x('c_fin', c)}+{x('e_fin', c)}" if c in P else None)))
    M.row("f_evt", "(+/-) Ano do evento: transação tributária, aporte da Shell, ACCs/FINEM/derivativos", "R$ mm",
          vals=lambda c: f"={d('cb_deal')}+{d('cb_shell')}+{d('cb_acc')}" if c == OPEN else None)
    M.row("f_pre", "(-) Pré-pagamento RESA e cash sweep", "R$ mm",
          vals=lambda c: (f"=-{d('prepay')}" if c == OPEN else (f"={x('c_sweep', c)}+{x('c_asw', c)}+{x('e_sweep', c)}+{x('e_asw', c)}" if c in P else None)))
    M.row("f_due", "(-) Vencimentos pagos dos títulos", "R$ mm", vals=on(P, lambda c: f"={x('c_due', c)}+{x('c_unpaid', c)}+{x('e_due', c)}+{x('e_unpaid', c)}"))
    M.row("f_ns", "(-) Amortização da dívida não sujeita", "R$ mm", vals=on(P, lambda c: f"={x('c_nspd', c)}+{x('e_nspd', c)}"))
    M.row("f_rv", "(+/-) Refinanciamento, líquido", "R$ mm", vals=on(P, lambda c: f"={x('c_draw', c)}+{x('c_rvrep', c)}+{x('e_draw', c)}+{x('e_rvrep', c)}"))
    M.row("f_ohist", "(+/-) Captações, amortizações, arrendamentos, dividendos e outros (RI)", "R$ mm",
          vals=lambda c: (f"={RI.A('f_cff', c)}-{RI.A('f_jur', c)}" if c in HS else (f"={RI.A('f_cff', '1S27')}-{RI.A('f_jur', '1S27')}" if c == OPEN else None)),
          vfont=FGREEN)
    M.row("f_recon", "(+/-) Variação cambial, caixa restrito e TVM (diferença para o balanço)", "R$ mm",
          vals=lambda c: (f"={x('b_cash', c)}-{x('b_cash', PB[c])}-SUM({COL[c]}{M('f_fcff')}:{COL[c]}{M('f_ohist')})" if c in HS and c != 2023 else
                          (f"={x('f_recon', '1S27')}" if c == OPEN else None)), style="grey")
    M.row("f_dcash", "Variação de caixa", "R$ mm", vals=lambda c: (f"=SUM({COL[c]}{M('f_fcff')}:{COL[c]}{M('f_recon')})"), style="bold")
    M.row("f_cash", "Caixa no fim do período (balanço)", "R$ mm", vals=lambda c: f"={x('b_cash', c)}", style="bold")
    M.row("f_chk", "Check: caixa final − (caixa inicial + variação)", "R$ mm",
          vals=on([2024, 2025, "1S26", 2026, "1S27", OPEN] + P, lambda c: f"=ROUND({x('f_cash', c)}-({x('f_cash', PB[c])}+{x('f_dcash', c)}),1)"), fmt=NUM1, style="grey")
    M.note("1S26A e 1S27A: variação desde o fim do ano-safra anterior (mar). 2027E = 1S27A (RI) + 2S27E (ponte da seção 6.1b) e pré-pagamento de R$ 3 bi da RESA.")
    M.note("Histórico: DFC contábil (IFRS 16; arrendamentos no financiamento; inclui a Argentina). Caixa inclui caixa restrito.")
    M.blank()

    # =========================================================================================== 8. BALANÇO
    M.sec("8. Balanço patrimonial")
    M.sub("8.1 Consolidado (capital empregado; histórico como reportado no RI)")
    M.row("b_cash", "Caixa, equivalentes e caixa restrito", "R$ mm",
          vals=lambda c: (f"={RI.A('b_cash', c)}+{RI.A('b_restr', c)}" if c in HS else f"={x('c_cash', c)}+{x('e_cash', c)}"),
          vfont=lambda c: FGREEN if c in HS else F)
    M.row("b_wc", "Capital de giro operacional (recebíveis + estoques + ativo biológico − fornecedores)", "R$ mm",
          vals=lambda c: (f"={x('h_wc', c)}" if c in HS else f"={x('c_wcb', c)}+{x('e_wcb', c)}"))
    M.row("b_fa", "Imobilizado e intangível", "R$ mm",
          vals=lambda c: (f"={RI.A('b_imob', c)}+{RI.A('b_int', c)}" if c in HS else f"={x('c_fab', c)}+{x('e_fab', c)}"),
          vfont=lambda c: FGREEN if c in HS else F)
    M.row("b_oth", "Tributos a recuperar e outros ativos e passivos operacionais, líquidos", "R$ mm",
          vals=lambda c: (f"=({RI.A('b_at', c)}-{x('b_cash', c)}-({RI.A('b_pt', c)}-{RI.A('b_pl', c)}-{RI.A('b_emp', c)}))-{x('b_wc', c)}-{x('b_fa', c)}" if c in HS else
                          f"={x('c_othb', c)}+{x('e_othb', c)}"))
    M.row("b_ce", "Capital empregado", "R$ mm", vals=lambda c: f"=SUM({COL[c]}{M('b_cash')}:{COL[c]}{M('b_oth')})", style="key")
    M.row("b_loan", "Empréstimos e financiamentos (antes da RE)", "R$ mm",
          vals=lambda c: (f"={RI.A('b_emp', c)}" if c in HS else "=0"), vfont=lambda c: FGREEN if c in HS else F)
    M.row("b_rsa", "Títulos RSA", "R$ mm", vals=on(PO, lambda c: f"={x('c_tit', c)}"))
    M.row("b_resa", "Títulos RESA", "R$ mm", vals=on(PO, lambda c: f"={x('e_tit', c)}"))
    M.row("b_ns", "Dívida não sujeita à RE", "R$ mm", vals=on(PO, lambda c: f"={x('c_ns', c)}+{x('e_ns', c)}"))
    M.row("b_rv", "Refinanciamento (revolver)", "R$ mm", vals=on(PO, lambda c: f"={x('c_rv', c)}+{x('e_rv', c)}"))
    M.row("b_debt", "Dívida bruta", "R$ mm", vals=lambda c: f"=SUM({COL[c]}{M('b_loan')}:{COL[c]}{M('b_rv')})", style="bold")
    M.row("b_pl", "Patrimônio líquido", "R$ mm",
          vals=lambda c: (f"={RI.A('b_pl', c)}" if c in HS else f"={x('c_eq', c)}+{x('e_eq', c)}"), style="bold", vfont=lambda c: FGREEN if c in HS else FB)
    M.row("b_tot", "Dívida + patrimônio líquido", "R$ mm", vals=lambda c: f"={x('b_debt', c)}+{x('b_pl', c)}", style="key")
    M.row("b_chk", "Check: capital empregado − (dívida + PL)", "R$ mm", vals=lambda c: f"=ROUND({x('b_ce', c)}-{x('b_tot', c)},1)", fmt=NUM1, style="grey")
    M.row("b_dlri", "Memo: dívida líquida reportada pelo RI (inclui derivativos de dívida)", "R$ mm", vals=on(HS, lambda c: f"={RI.A('d_dl', c)}"), vfont=FGREEN, style="grey")
    M.sub("8.2 Por entidade (a partir do closing)")
    M.row("al_wc", "Abertura: % do capital de giro de set/26 na Raízen S.A. | PROVISÓRIO", "%", d=0.50, dfmt=PCT, din=True)
    M.row("al_fa", "Abertura: % do imobilizado e intangível de set/26 na Raízen S.A. | PROVISÓRIO", "%", d=0.25, dfmt=PCT, din=True)
    M.row("al_oth", "Abertura: % dos outros ativos líquidos de set/26 na Raízen S.A. | PROVISÓRIO", "%", d=0.60, dfmt=PCT, din=True)
    M.note("A divisão dos ativos operacionais entre as entidades ainda não foi divulgada (plano de segregação): afeta só o PL por entidade, não o caixa nem a dívida.")
    for p, ent in (("c", "Raízen S.A."), ("e", "Raízen Energia")):
        sh = (lambda k: f"{d(k)}") if p == "c" else (lambda k: f"(1-{d(k)})")
        M.row(f"{p}_cashb", f"{ent}: caixa", "R$ mm", vals=on(PO, lambda c, p=p: f"={x(p + '_cash', c)}"))
        M.row(f"{p}_wcb", f"{ent}: capital de giro operacional", "R$ mm",
              vals=lambda c, p=p, sh=sh: (f"={x('b_wc', '1S27')}*{sh('al_wc')}" if c == OPEN else (f"={xp(p + '_wcb', c)}+{x(p + '_wc', c)}" if c in P else None)))
        M.row(f"{p}_fab", f"{ent}: imobilizado e intangível", "R$ mm",
              vals=lambda c, p=p, sh=sh: (f"={x('b_fa', '1S27')}*{sh('al_fa')}" if c == OPEN else
                                          (f"={xp(p + '_fab', c)}+{x(p + '_capex', c)}+{x(p + '_da', c)}-{x(p + '_sale', c)}" +
                                           (f"-{x('c_ifrs15', c)}" if p == "c" else "") if c in P else None)))
        M.row(f"{p}_othb", f"{ent}: tributos a recuperar e outros, líquidos", "R$ mm",
              vals=lambda c, p=p, sh=sh: (f"={x('b_oth', '1S27')}*{sh('al_oth')}" if c == OPEN else
                                          (f"={xp(p + '_othb', c)}+{x('c_cred' if p == 'c' else 'e_adv', c)}" if c in P else None)))
        M.row(f"{p}_ce", f"{ent}: capital empregado", "R$ mm", vals=on(PO, lambda c, p=p: f"=SUM({COL[c]}{M(p + '_cashb')}:{COL[c]}{M(p + '_othb')})"), style="bold")
        M.row(f"{p}_debtb", f"{ent}: dívida bruta (títulos + não sujeita + revolver)", "R$ mm",
              vals=on(PO, lambda c, p=p: f"={x(p + '_tit', c)}+{x(p + '_ns', c)}+{x(p + '_rv', c)}"))
        M.row(f"{p}_eq", f"{ent}: patrimônio líquido", "R$ mm",
              vals=lambda c, p=p: (f"={x(p + '_ce', c)}-{x(p + '_debtb', c)}" if c == OPEN else (f"={xp(p + '_eq', c)}+{x(p + '_ll', c)}" if c in P else None)), style="bold")
        M.row(f"{p}_chk", f"{ent}: check do balanço", "R$ mm", vals=on(P, lambda c, p=p: f"=ROUND({x(p + '_ce', c)}-{x(p + '_debtb', c)}-{x(p + '_eq', c)},1)"),
              fmt=NUM1, style="grey")
    M.note("2027E: balanço pro forma no closing (ativos operacionais de set/26, caixa e dívida do plano); o PL inclui a conversão de 45% dos créditos em units e o aporte da Shell.")
    M.blank()

    # =========================================================================================== 9. INDICADORES
    M.sec("9. Indicadores de crédito")
    M.row("i_nd", "Dívida líquida", "R$ mm", vals=lambda c: f"={x('b_debt', c)}-{x('b_cash', c)}", style="bold")
    M.row("i_lev", "Dívida líquida / EBITDA ajustado", "x", vals=on(HIST + PO, lambda c: f"=IFERROR({x('i_nd', c)}/{x('d_eaj', c)},0)"), fmt=MULT)
    M.row("i_lev_c", "   Raízen S.A.", "x", vals=on(PO, lambda c: f"={x('c_lev', c)}"), fmt=MULT)
    M.row("i_lev_e", "   Raízen Energia", "x", vals=on(PO, lambda c: f"={x('e_lev', c)}"), fmt=MULT)
    M.row("i_cov", "EBITDA ajustado / juros pagos", "x", vals=on(HIST + P, lambda c: f"=IFERROR(-{x('d_eaj', c)}/{x('f_int', c)},0)"), fmt=MULT)
    M.row("i_dlpl", "Dívida líquida / PL", "x", vals=lambda c: f'=IF({x("b_pl", c)}>0,{x("i_nd", c)}/{x("b_pl", c)},"PL<0")', fmt=MULT)
    M.row("i_z", "Altman Z'' (3,25 + 6,56·X1 + 3,26·X2 + 6,72·X3 + 1,05·X4)", "score",
          vals=on(HIST, lambda c: f"=3.25+6.56*({cvm('ac', c)}-{cvm('pc', c)})/{cvm('at', c)}+3.26*({cvm('pl', c)}-{cvm('cap', c)})/{cvm('at', c)}"
                                  f"+6.72*{cvm('ebit', c)}/{cvm('at', c)}+1.05*{cvm('pl', c)}/({cvm('pc', c)}+{cvm('pnc', c)})"), fmt=NUM2, style="bold")
    M.row("i_zz", "Zona (> 2,6 segura · 1,1-2,6 cinzenta · < 1,1 distress)", "",
          vals=on(HIST, lambda c: f'=IF({x("i_z", c)}>2.6,"segura",IF({x("i_z", c)}>1.1,"cinzenta","distress"))'), fmt="@", style="grey")
    M.blank()

    M.sub("9.1 Sanity check: modelo Vision × plano da companhia (blowout mai/26 e out/26)")
    pct_d = lambda a, b: (lambda c: f"=IFERROR({x(a, c)}/{x(b, c)}-1,0)")
    M.row("sc_c", "EBITDA ajustado Distribuição: Vision", "R$ mm", vals=on(PO, lambda c: f"={x('c_eaj', c)}"))
    M.row("sc_c_bo", "EBITDA ajustado Distribuição: plano", "R$ mm", vals=on(PO, lambda c: f"={x('c_eaj_bo', c)}"))
    M.row("sc_c_d", "   Vision / plano − 1", "%", vals=on(PO, pct_d("sc_c", "sc_c_bo")), fmt=PCT, style="grey")
    M.row("sc_e", "EBITDA ajustado EAB: Vision", "R$ mm", vals=on(PO, lambda c: f"={x('e_eaj', c)}"))
    M.row("sc_e_bo", "EBITDA ajustado Energia: plano (inclui a Argentina)", "R$ mm", vals=on(PO, lambda c: f"={x('e_eaj_bo', c)}"))
    M.row("sc_e_d", "   Vision / plano − 1", "%", vals=on(PO, pct_d("sc_e", "sc_e_bo")), fmt=PCT, style="grey")
    M.row("sc_cx", "Capex consolidado: Vision", "R$ mm", vals=on(PO, lambda c: f"={x('c_capex', c)}+{x('e_capex', c)}"))
    M.row("sc_cx_bo", "Capex consolidado: plano", "R$ mm", vals=on(PO, lambda c: f"={x('c_capex_bo', c)}+{x('e_capex_bo', c)}"))
    M.row("sc_cx_d", "   Vision / plano − 1", "%", vals=on(PO, pct_d("sc_cx", "sc_cx_bo")), fmt=PCT, style="grey")
    M.row("sc_fc", "FCFF Raízen S.A.: Vision", "R$ mm", vals=on(P, lambda c: f"={x('c_fcff', c)}"))
    M.row("sc_fc_bo", "FCFF Raízen S.A.: plano (EBITDA − créditos − G&A − capital de giro − capex)", "R$ mm",
          vals=on(P, lambda c: f"={x('c_eaj_bo', c)}-{x('c_cred_bo', c)}-{x('c_ga_bo', c)}-{x('c_wc_bo', c)}-{x('c_capex_bo', c)}"))
    M.row("sc_fe", "FCFF Raízen Energia: Vision", "R$ mm", vals=on(P, lambda c: f"={x('e_fcff', c)}"))
    M.row("sc_fe_bo", "FCFF Raízen Energia: plano (EBITDA − efeitos adversos − capital de giro − IR − capex)", "R$ mm",
          vals=on(P, lambda c: f"={x('e_eaj_bo', c)}-{x('e_adv', c)}-{x('e_wc_bo', c)}-{x('e_tax_bo', c)}-{x('e_capex_bo', c)}"))
    M.row("sc_cash", "Caixa consolidado no closing antes do pré-pagamento: Vision × blowout out/26", "R$ mm",
          d=lambda: f"={d('cash_cons')}-{d('cash_bo')}", vals={OPEN: f"=0"} if False else None, style="bold")
    M.row("sc_e26", "EBITDA ajustado da safra 26/27 (ex-Argentina): Vision × blowout out/26 (R$ 13,1 bi)", "R$ mm", d=lambda: f"={x('d_eaj', OPEN)}-13100", style="bold")
    M.blank()

    # =========================================================================================== 10. VALUATION E RECOVERY
    M.sec("10. Valuation e recovery da Opção A (por R$ 1,00 de crédito, no closing)")
    M.sub("10.1 Taxas exigidas para os títulos novos | premissas Vision")
    for key, lab, v in [("y_rsa_usd", "RSA USD: yield exigido", 0.08), ("ys_rsa_brl", "RSA BRL: spread exigido sobre o CDI", 0.02),
                        ("y_rsa_eur", "RSA EUR: yield exigido", 0.072), ("y_resa_usd", "RESA USD: yield exigido", 0.25),
                        ("y_resa_brl", "RESA BRL: yield exigido", 0.39), ("y_resa_eur", "RESA EUR: yield exigido", 0.24),
                        ("rec_def", "Recovery do principal remanescente no fim do horizonte (2035E)", 0.40)]:
        M.row(key, lab, "%", d=v, dfmt=PCT, din=True)
    M.row("cred_adj", "Excluir créditos fiscais não caixa do EBITDA de valuation (1/0)", "flag", d=0, dfmt="0", din=True)
    M.row("en_cred", "Equity da Raízen Energia para os credores (premissa)", "R$ mm", d=0, din=True)
    M.sub("10.2 Valor presente dos títulos")
    for p, tit in (("c", "RSA"), ("e", "RESA")):
        M.row(f"{p}_term", f"Recovery do principal {tit} remanescente em 2035E", "R$ mm",
              vals=on(P, lambda c, p=p: f"={x(p + '_tit', c)}*{d('rec_def')}" if c == 2035 else "=0"))
        if p == "c":
            ylab = lambda c: (f"=({d('w_usd')}*({d('y_rsa_usd')}+{d('s_y')})+{d('w_brl')}*({x('cdi', c)}+{d('ys_rsa_brl')}+{d('s_y')})"
                              f"+{d('w_eur')}*({d('y_rsa_eur')}+{d('s_y')}))/({d('w_usd')}+{d('w_brl')}+{d('w_eur')})")
        else:
            ylab = lambda c: (f"=({d('w_usd')}*{d('y_resa_usd')}+{d('w_brl')}*{d('y_resa_brl')}+{d('w_eur')}*{d('y_resa_eur')})"
                              f"/({d('w_usd')}+{d('w_brl')}+{d('w_eur')})")
        M.row(f"{p}_y", f"Yield exigido {tit} (ponderado por moeda)", "% a.a.", vals=on(P, ylab), fmt=PCT2, style="grey")
        M.row(f"{p}_df", "Fator de desconto ao closing", "x",
              vals=on(P, lambda c, p=p: (f"=1/(1+{x(p + '_y', c)})" if c == 2028 else f"={xp(p + '_df', c)}/(1+{x(p + '_y', c)})")), fmt=NUM4, style="grey")
        M.row(f"{p}_pv", f"VP dos fluxos {tit}", "R$ mm",
              vals=on(P, lambda c, p=p: f"=({x(p + '_flow', c)}+{x(p + '_term', c)})*{x(p + '_df', c)}"), style="bold")
    M.sub("10.3 Soma das partes")
    M.row("v_rsa", "Títulos RSA: valor (VP, teto na face por serem resgatáveis ao par)", "R$ mm",
          d=lambda: f"=MIN(SUM({rng('c_pv', 2028)}),{x('c_tit', OPEN)})", style="bold")
    M.row("v_rsa_px", "Títulos RSA: preço implícito", "% face", d=lambda: f"={d('v_rsa')}/{x('c_tit', OPEN)}", dfmt=PCT)
    M.row("v_resa", "Títulos RESA: valor (VP dos fluxos, após o pré-pagamento)", "R$ mm", d=lambda: f"=MIN(SUM({rng('e_pv', 2028)}),{x('e_tit', OPEN)})")
    M.row("v_resa_px", "Títulos RESA: preço implícito", "% face", d=lambda: f"={d('v_resa')}/{x('e_tit', OPEN)}", dfmt=PCT)
    M.row("v_resa_t", "Títulos RESA: valor com o pré-pagamento ao par", "R$ mm", d=lambda: f"={d('v_resa')}+{d('prepay')}", style="bold")
    M.row("v_ebitda", "EBITDA ajustado de valuation da Raízen S.A. (2028E)", "R$ mm", d=lambda: f"={x('c_eaj', 2028)}-{d('cred_adj')}*{x('c_cred', 2028)}")
    M.row("v_ev", "EV da Raízen S.A. (múltiplo do cenário)", "R$ mm", d=lambda: f"={d('v_ebitda')}*{d('s_mult')}")
    M.row("v_nd", "Dívida líquida da Raízen S.A. no closing", "R$ mm",
          d=lambda: f"={x('c_tit', OPEN)}+{x('c_ns', OPEN)}+{x('c_rv', OPEN)}-{x('c_cash', OPEN)}")
    M.row("v_eq", "Equity da Raízen S.A.", "R$ mm", d=lambda: f"=MAX(0,{d('v_ev')}-{d('v_nd')})")
    M.row("v_eqc", "Equity da Raízen S.A.: parcela dos credores", "R$ mm", d=lambda: f"={d('v_eq')}*{d('stake')}", style="bold")
    M.row("v_ps", "Valor por ação no closing", "R$/ação", d=lambda: f"={d('v_eq')}/{d('sh_tot')}", dfmt="0.0000")
    M.row("rec_rsa", "Recovery: títulos RSA", "%", d=lambda: f"={d('v_rsa')}/{d('claims_a')}", dfmt=PCT)
    M.row("rec_eq", "Recovery: equity da Raízen S.A.", "%", d=lambda: f"={d('v_eqc')}/{d('claims_a')}", dfmt=PCT)
    M.row("rec_resa", "Recovery: títulos RESA (com o pré-pagamento)", "%", d=lambda: f"={d('v_resa_t')}/{d('claims_a')}", dfmt=PCT)
    M.row("rec_en", "Recovery: equity da Raízen Energia", "%", d=lambda: f"={d('en_cred')}/{d('claims_a')}", dfmt=PCT)
    M.row("rec", "Recovery total da Opção A", "%", d=lambda: f"=SUM({d('rec_rsa')}:{d('rec_en')})",
          dfmt=PCT, style="key")
    M.sub("10.4 DCF de conferência (FCFF por entidade, data-base no closing)")
    for p, ent, wacc in (("c", "Raízen S.A.", 0.15), ("e", "Raízen Energia", 0.161)):
        M.row(f"{p}_wacc", f"WACC {ent} | provisório (beta setorial)", "%", d=wacc, dfmt=PCT, din=True)
        M.row(f"{p}_g", f"Crescimento na perpetuidade {ent}", "%", d=0.045, dfmt=PCT, din=True)
        M.row(f"{p}_dcf_df", "Fator de desconto", "x", vals=on(P, lambda c, p=p: f"=1/(1+{d(p + '_wacc')})^({c}-2027)"), fmt=NUM4, style="grey")
        M.row(f"{p}_ev_dcf", f"EV DCF {ent}", "R$ mm",
              d=lambda p=p: f"=SUMPRODUCT({rng(p + '_fcff', 2028)},{rng(p + '_dcf_df', 2028)})+{x(p + '_fcff', 2035)}*(1+{d(p + '_g')})/({d(p + '_wacc')}-{d(p + '_g')})*{x(p + '_dcf_df', 2035)}",
              style="bold")
    M.row("v_eq_dcf", "Memo: equity da Raízen S.A. pelo DCF (EV DCF − dívida líquida)", "R$ mm", d=lambda: f"=MAX(0,{d('c_ev_dcf')}-{d('v_nd')})")
    M.sub("10.5 Cenários (rodados pelo script no modelo completo) e recovery ponderado")
    M.row("rec_stress", "Recovery se o plano cair (status quo ante) | PROVISÓRIO", "%", d=0.35, dfmt=PCT, din=True)
    M.row("t_wo", "Prazo de resolução se o plano cair", "anos", d=2.0, dfmt=NUM1, din=True)
    heads = ["Recovery", "Títulos RSA", "Equity Raízen S.A.", "Títulos RESA", "TIR II", "TIR I", "MOIC II"]
    M.row("sn_h", "Cenário | coluna D = peso", "", d="Peso", dfmt="@", vals=dict(zip(KEYS[:7], heads)), fmt="@", style="bold")
    weights = [0.20, 0.50, 0.15, 0.10]
    for i, nm_ in enumerate(SCEN):
        snap = snapshots[i] if snapshots else [None] * 7
        M.row(f"sn{i + 1}", nm_, "", d=weights[i], dfmt=PCT, din=True, vals=dict(zip(KEYS[:7], snap)),
              fmt=lambda c: MULT2 if c == 2027 else PCT)
    M.row("sn5", "Plano cai", "", d=0.05, dfmt=PCT, din=True,
          vals=lambda c: {2023: f"={d('rec_stress')}", 2027: f"={d('rec_stress')}/{d('t_px')}",
                          "1S27": f"=({d('rec_stress')}/{d('t_px')})^(1/{d('t_wo')})-1", 2026: f"=({d('rec_stress')}/{d('t_px')})^(1/{d('t_wo')})-1"}.get(c),
          fmt=lambda c: MULT2 if c == 2027 else PCT)
    sn_rng = lambda col: f"{COL[col]}{M('sn1')}:{COL[col]}{M('sn5')}"
    M.row("rec_w", "Recovery ponderado", "%", d=lambda: f"=SUMPRODUCT($D${M('sn1')}:$D${M('sn5')},{sn_rng(2023)})", dfmt=PCT, style="key")
    M.row("moic_w", "MOIC ponderado | Cenário II", "x", d=lambda: f"=SUMPRODUCT($D${M('sn1')}:$D${M('sn5')},{sn_rng(2027)})", dfmt=MULT2)
    M.row("irr_w", "TIR média ponderada | Cenário II", "%", d=lambda: f"=SUMPRODUCT($D${M('sn1')}:$D${M('sn5')},{sn_rng(2026)})", dfmt=PCT, style="bold")
    M.row("w_chk", "Soma dos pesos", "%", d=lambda: f"=SUM($D${M('sn1')}:$D${M('sn5')})", dfmt=PCT, style="grey")
    M.sub("10.6 Sensibilidade: recovery total por margem da Distribuição (linhas) × EV/EBITDA (colunas)")
    mults = [5.0, 5.5, 6.0, 6.5, 7.0]
    mk = KEYS[:5]
    M.row("sm_h", "Margem (R$/m³) \\ EV/EBITDA", "", vals=dict(zip(mk, mults)), fmt=MULT, style="bold")
    for mg in (150, 180, 210, 240, 270, 300):
        M.row(f"sm{mg}", f"R$ {mg}/m³", "", d=mg, dfmt=NUM, dfont=FB,
              vals=on(mk, lambda c, mg=mg: f"=({d('v_rsa')}+{d('v_resa_t')}+{d('en_cred')}+{d('stake')}*MAX(0,({d(f'sm{mg}')}*{x('c_vol', 2028)}"
                                           f"-{d('cred_adj')}*{x('c_cred', 2028)})*{COL[c]}${M('sm_h')}-{d('v_nd')}))/{d('claims_a')}"), fmt=PCT)
    M.note("Sensibilidade com os títulos no valor do cenário ativo; só o equity da Raízen S.A. varia.")
    M.blank()

    # =========================================================================================== 11. PRECIFICAÇÃO DO TÍTULO
    M.sec("11. Precificação do título no secundário (fluxos por R$ 100 de crédito sujeito)")
    M.sub("11.1 Papéis: ANBIMA (nov/26) e Anexo D do plano")
    ph = ["Incentivada (1/0)", "PU PAR (R$)", "PU indicativo (R$)", "Crédito no Anexo D (R$)", "Quantidade em circulação", "Crédito por título (R$)", "Preço / crédito"]
    M.row("pp_h", "Papel | coluna D = emissor", "", d="Emissor", dfmt="@", vals=dict(zip(KEYS[:7], ph)), fmt="@", style="bold")
    pk = KEYS[:7]
    for i, (tk, em, inc, par, ind, anx) in enumerate(PAPERS):
        k = f"pp{i}"
        M.row(k, tk, "", d=em, dfmt="@",
              vals=lambda c, k=k, inc=inc, par=par, ind=ind, anx=anx: {
                  2023: inc, 2024: par, 2025: ind, "1S26": anx, 2026: None,
                  "1S27": f'=IF(N({COL[2026]}{M(k)})>0,{COL["1S26"]}{M(k)}/{COL[2026]}{M(k)},IF(N({COL[2024]}{M(k)})>0,{COL[2024]}{M(k)},"n.d."))',
                  2027: f'=IFERROR({COL[2025]}{M(k)}/{COL["1S27"]}{M(k)},"n.d.")'}.get(c),
              fmt=lambda c: "0" if c == 2023 else (NUM if c == "1S26" else (PCT if c == 2027 else NUM2)), vin=(2023, 2024, 2025, "1S26", 2026))
    p_first, p_last = M_first, M_last = "pp0", f"pp{len(PAPERS) - 1}"
    M.note("Quantidade em circulação: preencher (ANBIMA / escriturador). Sem ela, o crédito por título usa o PU PAR atual como aproximação.")
    M.sub("11.2 Premissas da aquisição")
    M.row("t_sel", "Papel a adquirir", "", d="RAIZ13", dfmt="@", din=True)
    lk = lambda col: f"INDEX({COL[col]}{M(p_first)}:{COL[col]}{M(p_last)},MATCH({d('t_sel')},$B${M(p_first)}:$B${M(p_last)},0))"
    M.row("t_inc", "Debênture incentivada (Lei 12.431): recebe RESA a IPCA + 9%", "(0/1)", d=lambda: f"={lk(2023)}", dfmt="0")
    M.row("t_cred", "Crédito por título na data do pedido", "R$", d=lambda: f"={lk('1S27')}", dfmt=NUM2)
    M.row("t_pmkt", "Preço de mercado (PU indicativo ANBIMA) / crédito", "%", d=lambda: f"={lk(2027)}", dfmt=PCT)
    M.row("t_pin", "Preço de compra informado (% do crédito; vazio = preço de mercado)", "%", d="", dfmt=PCT, din=True)
    M.row("t_px", "Preço de compra (% do crédito)", "%", d=lambda: f"=IF(N({d('t_pin')})>0,{d('t_pin')},{d('t_pmkt')})", dfmt=PCT, style="key")
    M.row("t_buy", "Data de compra", "data", d=date(2026, 11, 30), dfmt=DT, din=True)
    M.row("t_exit", "Ano-safra de saída no Cenário II (venda em 31/03)", "ano", d=2029, dfmt="0", din=True)
    M.row("t_uy", "Ano-safra de venda das units (fim do lock-up de 12 meses; no Cenário II, no máximo o ano de saída)", "ano", d=2028, dfmt="0", din=True)
    M.row("t_yrsa", "Retorno do comprador na saída: títulos RSA (spread sobre o CDI)", "% a.a.", d=lambda: f"={d('ys_rsa_brl')}+{d('s_y')}", dfmt=PCT2)
    M.row("t_yresa", "Retorno do comprador na saída: títulos RESA", "% a.a.", d=lambda: f"={d('y_resa_brl')}", dfmt=PCT)
    M.row("t_target", "TIR-alvo", "% a.a.", d=0.25, dfmt=PCT, din=True)
    M.row("t_base", "Base de cálculo", "R$ de crédito", d=100, din=True)
    M.sub("11.3 Fluxos do papel (por R$ 100 de crédito)")
    TC = ["1S27"] + PO
    tcol = lambda f: (lambda c: f(c) if c in TC else None)
    M.row("t_date", "Data do fluxo", "data", vals=tcol(lambda c: f"={d('t_buy')}" if c == "1S27" else (f"={d('d_close')}" if c == OPEN else f"=DATE({c},3,31)")), fmt=DT, style="bold")
    M.row("t_yr", "Ano-safra", "ano", vals=tcol(lambda c: "=2026" if c == "1S27" else f"={c}"), fmt="0", style="grey")
    # RSA BRL
    M.row("t_rsa_eop", "Títulos RSA (BRL, CDI + 2,75%): saldo final", "R$",
          vals=lambda c: (f"={d('t_base')}*{d('a_rsa')}*((1+{d('cdi_acc')})*(1+{d('s_rsa_brl')}))^{d('yf_acc')}" if c == OPEN else
                          (f"={xp('t_rsa_eop', c)}-{x('t_rsa_prin', c)}+{xp('t_rsa_eop', c)}*({x('cdi', c)}+{d('s_rsa_brl')})*(1-{x('c_ipr', c)})" if c in P else None)), fmt=NUM2, style="bold")
    M.row("t_rsa_int", "   Juros RSA pagos (CDI + 2,75% × % pago pela entidade)", "R$",
          vals=on(P, lambda c: f"={xp('t_rsa_eop', c)}*({x('cdi', c)}+{d('s_rsa_brl')})*{x('c_ipr', c)}"), fmt=NUM2)
    M.row("t_rsa_prin", "   Principal RSA (vencimentos, sweep e pré-pagamentos, pro rata da cascata)", "R$",
          vals=on(P, lambda c: f"={xp('t_rsa_eop', c)}*{x('c_prat', c)}"), fmt=NUM2)
    # RESA
    cp_resa = lambda c: f"IF({d('t_inc')}=1,{d('c_resa_ipca')},{x('cdi', c)}+{d('s_resa_brl')})"
    M.row("t_resa_face", "Títulos RESA: face no closing (IPCA + 9% se incentivada; CDI + 1,25% se não)", "R$",
          vals=lambda c: (f"={d('t_base')}*{d('a_resa')}*IF({d('t_inc')}=1,(1+{d('ipca_acc')})*(1+{d('c_resa_ipca')})^{d('yf_acc')},"
                          f"((1+{d('cdi_acc')})*(1+{d('s_resa_brl')}))^{d('yf_acc')})" if c == OPEN else None), fmt=NUM2)
    M.row("t_resa_pre", "   Pré-pagamento RESA 2033 ao par (pro rata, no closing)", "R$",
          vals=lambda c: (f"={x('t_resa_face', c)}*{d('prepay')}/{d('resa_face')}" if c == OPEN else None), fmt=NUM2)
    M.row("t_resa_idx", "   Correção do principal pelo IPCA (incentivada)", "R$", vals=on(P, lambda c: f"=IF({d('t_inc')}=1,{xp('t_resa_eop', c)}*{x('ipca', c)},0)"), fmt=NUM2)
    M.row("t_resa_pik", "   Juros capitalizados (PIK)", "R$",
          vals=on(P, lambda c: f"=IF({x('e_pikf', c)}=1,({xp('t_resa_eop', c)}+{x('t_resa_idx', c)})*({cp_resa(c)}+{d('pik_prem')}),0)"), fmt=NUM2)
    M.row("t_resa_int", "   Juros RESA em caixa", "R$",
          vals=on(P, lambda c: f"=IF({x('e_pikf', c)}=1,0,({xp('t_resa_eop', c)}+{x('t_resa_idx', c)})*{cp_resa(c)}*{x('e_ipr', c)})"), fmt=NUM2)
    M.row("t_resa_iunp", "   Juros RESA não pagos (capitalizados no saldo)", "R$",
          vals=on(P, lambda c: f"=IF({x('e_pikf', c)}=1,0,({xp('t_resa_eop', c)}+{x('t_resa_idx', c)})*{cp_resa(c)}*(1-{x('e_ipr', c)}))"), fmt=NUM2)
    M.row("t_resa_prin", "   Principal RESA (pro rata da cascata; inadimplência reduz o pagamento)", "R$",
          vals=on(P, lambda c: f"=({xp('t_resa_eop', c)}+{x('t_resa_idx', c)}+{x('t_resa_pik', c)}+{x('t_resa_iunp', c)})*{x('e_prat', c)}"), fmt=NUM2)
    M.row("t_resa_eop", "Títulos RESA: saldo final", "R$",
          vals=lambda c: (f"={x('t_resa_face', c)}-{x('t_resa_pre', c)}" if c == OPEN else
                          (f"={xp('t_resa_eop', c)}+{x('t_resa_idx', c)}+{x('t_resa_pik', c)}+{x('t_resa_iunp', c)}-{x('t_resa_prin', c)}" if c in P else None)), fmt=NUM2, style="bold")
    # units
    M.row("t_sh", "Ações recebidas (units)", "ações", d=lambda: f"={d('t_base')}*{d('a_units')}/{d('px_conv')}", dfmt=NUM1)
    M.row("t_nd", "Dívida líquida da Raízen S.A.", "R$ mm", vals=on(PO, lambda c: f"={x('c_tit', c)}+{x('c_ns', c)}+{x('c_rv', c)}-{x('c_cash', c)}"))
    M.row("t_ps", "Valor por ação (EV/EBITDA do cenário × EBITDA do ano seguinte − dívida líquida)", "R$/ação",
          vals=on(PO, lambda c: f"=MAX(0,{d('s_mult')}*{x('c_eaj', c + 1 if c < 2035 else 2035)}-{x('t_nd', c)})/{d('sh_tot')}"), fmt="0.0000")
    # valor de mercado dos títulos ao fim de cada ano (VP dos fluxos remanescentes às taxas do comprador)
    M.row("t_rsa_y", "Taxa do comprador: RSA (CDI + spread)", "% a.a.", vals=on(P, lambda c: f"={x('cdi', c)}+{d('t_yrsa')}"), fmt=PCT2, style="grey")
    M.row("t_rsa_v", "Valor de mercado do saldo RSA (VP do remanescente)", "R$",
          vals=on(PO, lambda c: (f"={x('t_rsa_eop', c)}*{d('rec_def')}" if c == 2035 else
                                f"=({COL[c + 1]}{M('t_rsa_v')}+{COL[c + 1]}{M('t_rsa_int')}+{COL[c + 1]}{M('t_rsa_prin')})/(1+{COL[c + 1]}{M('t_rsa_y')})")), fmt=NUM2)
    M.row("t_resa_v", "Valor de mercado do saldo RESA (VP do remanescente)", "R$",
          vals=on(PO, lambda c: (f"={x('t_resa_eop', c)}*{d('rec_def')}" if c == 2035 else
                                f"=({COL[c + 1]}{M('t_resa_v')}+{COL[c + 1]}{M('t_resa_int')}+{COL[c + 1]}{M('t_resa_prin')})/(1+{d('t_yresa')})")), fmt=NUM2)
    M.row("t_exitv", "Valor de saída dos títulos: RSA (teto no saldo, resgatável ao par) + RESA", "R$",
          vals=on(P, lambda c: f"=MIN({x('t_rsa_v', c)},{x('t_rsa_eop', c)})+MIN({x('t_resa_v', c)},{x('t_resa_eop', c)})"), fmt=NUM2)
    M.row("t_units", "Valor das units (ações × valor por ação)", "R$", vals=on(P, lambda c: f"={d('t_sh')}*{x('t_ps', c)}"), fmt=NUM2)
    M.sub("11.4 Retorno")
    coup = lambda c: f"{x('t_rsa_int', c)}+{x('t_rsa_prin', c)}+{x('t_resa_int', c)}+{x('t_resa_prin', c)}"
    M.row("t_cf2", "Fluxo | Cenário II: venda dos títulos no ano de saída", "R$",
          vals=tcol(lambda c: (f"=-{d('t_px')}*{d('t_base')}" if c == "1S27" else (f"={x('t_resa_pre', c)}" if c == OPEN else
                               f"=IF({x('t_yr', c)}<={d('t_exit')},{coup(c)},0)+IF({x('t_yr', c)}={d('t_exit')},{x('t_exitv', c)},0)"
                               f"+IF({x('t_yr', c)}=MIN({d('t_uy')},{d('t_exit')}),{x('t_units', c)},0)"))), fmt=NUM2, style="key")
    M.row("t_cf1", "Fluxo | Cenário I: carregar os títulos até o vencimento", "R$",
          vals=tcol(lambda c: (f"=-{d('t_px')}*{d('t_base')}" if c == "1S27" else (f"={x('t_resa_pre', c)}" if c == OPEN else
                               f"={coup(c)}+IF({x('t_yr', c)}={d('t_uy')},{x('t_units', c)},0)" +
                               (f"+({x('t_rsa_eop', c)}+{x('t_resa_eop', c)})*{d('rec_def')}" if c == 2035 else "")))), fmt=NUM2, style="key")
    M.row("t_cf2x", "Fluxo | Cenário II sem a compra (para o preço máximo)", "R$",
          vals=tcol(lambda c: "=0" if c == "1S27" else f"={x('t_cf2', c)}"), fmt=NUM2, style="grey")
    M.row("t_cf1x", "Fluxo | Cenário I sem a compra (para o preço máximo)", "R$",
          vals=tcol(lambda c: "=0" if c == "1S27" else f"={x('t_cf1', c)}"), fmt=NUM2, style="grey")
    M.row("t_irr2", "TIR | Cenário II", "% a.a.", d=lambda: f"=XIRR({rng('t_cf2')},{rng('t_date')})", dfmt=PCT, style="key")
    M.row("t_moic2", "MOIC | Cenário II", "x", d=lambda: f"=SUMIF({rng('t_cf2')},\">0\")/-{x('t_cf2', '1S27')}", dfmt=MULT2)
    M.row("t_spr2", "Spread equivalente sobre o CDI | Cenário II", "% a.a.", d=lambda: f"=(1+{d('t_irr2')})/(1+AVERAGE({COL[2028]}{M('cdi')}:{COL[2029]}{M('cdi')}))-1", dfmt=PCT)
    M.row("t_pmax2", "Preço máximo para a TIR-alvo | Cenário II (% do crédito)", "%", d=lambda: f"=XNPV({d('t_target')},{rng('t_cf2x')},{rng('t_date')})/{d('t_base')}",
          dfmt=PCT, style="bold")
    M.row("t_irr1", "TIR | Cenário I", "% a.a.", d=lambda: f"=XIRR({rng('t_cf1')},{rng('t_date')})", dfmt=PCT, style="key")
    M.row("t_moic1", "MOIC | Cenário I", "x", d=lambda: f"=SUMIF({rng('t_cf1')},\">0\")/-{x('t_cf1', '1S27')}", dfmt=MULT2)
    M.row("t_pmax1", "Preço máximo para a TIR-alvo | Cenário I (% do crédito)", "%", d=lambda: f"=XNPV({d('t_target')},{rng('t_cf1x')},{rng('t_date')})/{d('t_base')}",
          dfmt=PCT, style="bold")
    M.row("t_rec_cl", "Valor do pacote no closing às taxas do comprador (% do crédito)", "%",
          d=lambda: f"=(MIN({x('t_rsa_v', OPEN)},{x('t_rsa_eop', OPEN)})+{x('t_resa_pre', OPEN)}+MIN({x('t_resa_v', OPEN)},{x('t_resa_eop', OPEN)})"
                    f"+{d('t_sh')}*{x('t_ps', OPEN)})/{d('t_base')}", dfmt=PCT)
    M.row("t_ptit", "Preço por título", "R$", d=lambda: f"=IFERROR({d('t_px')}*{d('t_cred')},\"n.d.\")", dfmt=NUM2)
    M.sub("11.5 Sensibilidade da TIR ao preço de compra")
    prices = [0.45, 0.50, 0.55, 0.60, 0.65]
    M.row("ts_h", "Preço de compra (% do crédito)", "", vals=dict(zip(KEYS[:5], prices)), fmt=PCT, style="bold")
    for sc in ("2", "1"):
        for j, pz in enumerate(prices):
            M.row(f"ts{sc}_{j}", f"Fluxo auxiliar | Cenário {'II' if sc == '2' else 'I'} a {int(pz * 100)}%", "R$",
                  vals=tcol(lambda c, sc=sc, pz=pz: (f"=-{pz}*{d('t_base')}" if c == "1S27" else f"={x('t_cf' + sc, c)}")), fmt=NUM2, style="grey")
        M.row(f"ts{sc}", f"TIR | Cenário {'II' if sc == '2' else 'I'}", "% a.a.",
              vals=on(KEYS[:5], lambda c, sc=sc: f"=XIRR({rng('ts' + sc + '_' + str(KEYS.index(c)))},{rng('t_date')})"), fmt=PCT, style="bold")
    M.blank()
    M.note("Fluxos anuais em 31/03 de cada ano-safra; juros semestrais somados no fim do ano (viés conservador na TIR). O papel recebe o mesmo pacote por R$ 1,00 de crédito;")
    M.note("principal dos títulos novos pago pro rata da cascata da seção 6. Saída no Cenário II pelo valor presente do remanescente às taxas do comprador (RSA com teto no saldo).")

    M.build()

    # ---------------- cabeçalho, larguras e validação
    ws["B2"] = "Raízen (RAIZ4) | Modelo integrado: companhia → dívida reestruturada → recovery → título no secundário"
    ws["B2"].font = FTITLE
    ws["B3"] = ("R$ milhões, exceto quando indicado | ano-safra abr-mar | 1S = abr-set (RI, com quebra por segmento) | 2027E = safra 26/27 com closing em 31/03/2027 | "
                "azul = premissa · verde = dado da companhia (abas Dados RI e Dados CVM) · preto = fórmula")
    ws["B3"].font = FI
    for k in KEYS:
        c = ws[f"{COL[k]}5"]
        c.value, c.font, c.alignment = LBL[k], FB, Alignment(horizontal="right")
        c.fill = FILL_SUB
        c2 = ws[f"{COL[k]}6"]
        c2.value, c2.number_format, c2.font, c2.border = ENDD[k], "mmm/yy", FG, Border(bottom=thin)
        ws.column_dimensions[COL[k]].width = 11.5
    ws["B5"], ws["B6"] = "Período", "Fim do período"
    ws["B5"].font, ws["B6"].font = FB, FG
    ws["B5"].fill = FILL_SUB
    ws["C5"].fill = ws["D5"].fill = FILL_SUB
    ws["D5"] = "Premissa"
    ws["D5"].font = FB
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 78
    ws.column_dimensions["C"].width = 11
    ws.column_dimensions["D"].width = 13
    ws.freeze_panes = "E7"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    for k in HIST:
        ws.column_dimensions[COL[k]].outlineLevel = 0
    dv = DataValidation(type="list", formula1=f"=$B${M(p_first)}:$B${M(p_last)}", allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(f"D{M('t_sel')}")
    dv2 = DataValidation(type="whole", operator="between", formula1="1", formula2="4")
    ws.add_data_validation(dv2)
    dv2.add(f"D{M('scn')}")
    return wb, M


# ----------------------------------------------------------------------------------------------- cenários (LibreOffice)
def recalc(path, outdir):
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir, path],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=True, timeout=300)
    return os.path.join(outdir, os.path.basename(path))


def read(path, M):
    ws = load_workbook(path, data_only=True)["Modelo"]
    g = lambda k: ws[f"D{M(k)}"].value
    return [g("rec"), g("rec_rsa"), g("rec_eq"), g("rec_resa"), g("t_irr2"), g("t_irr1"), g("t_moic2")], g("r_chk")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--no-scenarios", action="store_true")
    a = ap.parse_args()
    snaps = None
    if not a.no_scenarios and shutil.which("soffice"):
        snaps, tmp = [], tempfile.mkdtemp()
        for s in (1, 2, 3, 4):
            wb, M = build(scenario=s)
            pth = os.path.join(tmp, f"scn{s}.xlsx")
            wb.save(pth)
            od = os.path.join(tmp, f"o{s}")
            os.makedirs(od, exist_ok=True)
            vals, chk = read(recalc(pth, od), M)
            snaps.append(vals)
            print(f"cenário {s}: recovery={vals[0]:.4f} TIR II={vals[4]:.4f} TIR I={vals[5]:.4f} checks={chk}")
        shutil.rmtree(tmp, ignore_errors=True)
    wb, M = build(scenario=2, snapshots=snaps)
    wb.save(a.out)
    print("ok", a.out)
