"""Vision Brazil - Americanas: modelo integrado (companhia -> dívida da 22ª emissão -> recovery -> debênture no secundário).

Aba única "Modelo", linear e vertical. Colunas: 2021A-2024A anuais · 1T25-4T25 e 2025A · 1T26-3T26 realizados, 4T26E e 2026E · 2027E-2031E.
Fontes (regra do roteiro rev. 2): base contábil = dados abertos da CVM (DFP/ITR; em conflito vale a entrega mais recente, que traz as
reapresentações: fraude de 2021-22 e Hortifruti/Uni.Co como descontinuadas); base gerencial = releases de resultados (receita bruta por canal,
despesas da RJ, eventos extemporâneos, ajustes de EBITDA). Trimestres de 2025-26 = trimestre isolado da ITR mais recente; 4T = ano − 9M.
Projeção calibrada no histórico recente (9M26 contra 9M25 e 4T25); premissas Vision identificadas em azul.

Uso: python3 build_americanas_modelo.py [--out saida.xlsx] [--no-scenarios]
"""
import argparse
import collections
import csv
import os
import shutil
import sys
import tempfile
from datetime import date

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "ferramentas"))
from vision_xlsx import (DT, F, FB, FBLUE, FG, FGREEN, FI, FILL_SUB, FNOTE, FTITLE, MULT, MULT2, NUM, NUM1, NUM2, PCT, PCT2,  # noqa: E402
                         Sheet, recalc, thin)

DADOS = os.path.join(HERE, "..", "dados")
CVM_CSV = os.path.join(DADOS, "americanas_cvm_dfp_itr.csv")
CVM_CONF = os.path.join(DADOS, "americanas_cvm_dfp_itr_conflitos.csv")
REL_CSV = os.path.join(DADOS, "americanas_releases.csv")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_modelo_v1.xlsx")

HA = [2021, 2022, 2023, 2024]
Q25 = ["1T25", "2T25", "3T25", "4T25"]
Q26H = ["1T26", "2T26", "3T26"]
P = [2027, 2028, 2029, 2030, 2031]
KEYS = HA + Q25 + [2025] + Q26H + ["4T26", 2026] + P
HIST = HA + Q25 + [2025] + Q26H                     # colunas com dado realizado
QH = Q25 + Q26H                                       # trimestres realizados
COL = {k: CL(5 + i) for i, k in enumerate(KEYS)}
LBL = {k: (f"{k}A" if isinstance(k, int) and k <= 2025 else (f"{k}E" if isinstance(k, int) else (f"{k}E" if k == "4T26" else k))) for k in KEYS}
ENDD = {2021: date(2021, 12, 31), 2022: date(2022, 12, 31), 2023: date(2023, 12, 31), 2024: date(2024, 12, 31),
        "1T25": date(2025, 3, 31), "2T25": date(2025, 6, 30), "3T25": date(2025, 9, 30), "4T25": date(2025, 12, 31), 2025: date(2025, 12, 31),
        "1T26": date(2026, 3, 31), "2T26": date(2026, 6, 30), "3T26": date(2026, 9, 30), "4T26": date(2026, 12, 31), 2026: date(2026, 12, 31),
        **{y: date(y, 12, 31) for y in P}}
PREV = {2022: 2021, 2023: 2022, 2024: 2023, "1T25": 2024, "2T25": "1T25", "3T25": "2T25", "4T25": "3T25", 2025: 2024,
        "1T26": 2025, "2T26": "1T26", "3T26": "2T26", "4T26": "3T26", 2026: 2025, 2027: 2026, **{y: y - 1 for y in P[1:]}}
QINI = {"1T": ("01-01", "03-31"), "2T": ("04-01", "06-30"), "3T": ("07-01", "09-30")}
YTD = {"1T": "03-31", "2T": "06-30", "3T": "09-30", "4T": "12-31"}

IPCA = {2026: 0.045, 2027: 0.040, 2028: 0.038, 2029: 0.035, 2030: 0.035, 2031: 0.035}
CDI = {2026: 0.149, 2027: 0.135, 2028: 0.122, 2029: 0.115, 2030: 0.110, 2031: 0.105}
SCEN = ["Pessimista", "Base", "Otimista"]


# ----------------------------------------------------------------------------------------------- dados CVM
class CVM:
    def __init__(self):
        self.d, self.desc, self.src = {}, {}, {}
        for r in csv.DictReader(open(CVM_CSV, encoding="utf-8")):
            k = (r["demonstracao"], r["dt_ini"], r["dt_fim"], r["cd_conta"])
            self.d[k] = float(r["valor_rs_mil"]) / 1000.0
            self.desc[k] = r["ds_conta"].lower()
            self.src[k] = r["fonte"]

    @staticmethod
    def _per(p):
        if isinstance(p, int):
            return f"{p}-01-01", f"{p}-12-31"
        q, y = p[:2], "20" + p[2:]
        return f"{y}-{QINI[q][0]}", f"{y}-{QINI[q][1]}"

    def dre(self, cds, p):
        cds = cds if isinstance(cds, list) else [cds]
        if p == "4T25":
            return sum(self.d.get(("DRE_con", "2025-01-01", "2025-12-31", c), 0.0) - self.d.get(("DRE_con", "2025-01-01", "2025-09-30", c), 0.0) for c in cds)
        ini, fim = self._per(p)
        vals = [self.d.get(("DRE_con", ini, fim, c)) for c in cds]
        return None if all(v is None for v in vals) else sum(v or 0.0 for v in vals)

    def bp(self, demo, cds, p):
        fim = self._per(p)[1] if not (isinstance(p, str) and p.startswith("4T")) else f"20{p[2:]}-12-31"
        cds = cds if isinstance(cds, list) else [cds]
        vals = [self.d.get((demo, "", fim, c)) for c in cds]
        return None if all(v is None for v in vals) else sum(v or 0.0 for v in vals)

    def _dfc_ytd(self, prefix, pats, y, mmdd, excl=(), anyp=()):
        """Soma as contas do prefixo cuja descrição casa com os padrões, usando só a entrega mais recente do período
        (os códigos das contas mudam entre entregas; misturar entregas soma a mesma conta duas vezes)."""
        tot, found = 0.0, False
        ks = [k for k in self.d if k[0] == "DFC_MI_con" and k[1] == f"{y}-01-01" and k[2] == f"{y}-{mmdd}"]
        if not ks:
            return None
        last = max((self.src[k] for k in ks), key=lambda f: f.split()[-1])
        for k in ks:
            (demo, ini, fim, cd), v = k, self.d[k]
            if self.src[k] == last and cd.startswith(prefix):
                ds = self.desc[k]
                if all(p in ds for p in pats) and (not anyp or any(a in ds for a in anyp)) and not any(e in ds for e in excl):
                    tot += v
                    found = True
        return tot if found else None

    def dfc(self, prefix, pats, p, excl=(), exact=False, anyp=()):
        """Fluxo do período; trimestres pela diferença dos acumulados (YTD) da entrega mais recente de cada data."""
        if exact:
            g = lambda y, m: self.d.get(("DFC_MI_con", f"{y}-01-01", f"{y}-{m}", prefix))
        else:
            g = lambda y, m: self._dfc_ytd(prefix, pats, y, m, excl, anyp)
        if isinstance(p, int):
            return g(p, "12-31")
        q, y = p[:2], "20" + p[2:]
        cur = g(y, YTD[q])
        if cur is None:
            return None
        if q == "1T":
            return cur
        prv = g(y, YTD[{"2T": "1T", "3T": "2T", "4T": "3T"}[q]])
        return None if prv is None else cur - prv


def load_rel():
    R = {}
    for r in csv.DictReader(open(REL_CSV, encoding="utf-8")):
        R[(r["periodo"], r["item"])] = (float(r["valor_rs_mm"]), r["fonte"] + ", " + r["pagina"])
    return R


# ----------------------------------------------------------------------------------------------- abas de dados
def build_data(wb, cvm, R):
    """Aba 'Dados': uma linha por item, colunas = períodos históricos do modelo. Valores (não fórmulas), com a origem."""
    ws = wb.create_sheet("Dados")
    ws["B2"] = "Dados | CVM (contábil) e releases (gerencial), nos períodos do modelo"
    ws["B2"].font = FTITLE
    ws["B3"] = ("CVM: DFP/ITR consolidados, entrega mais recente de cada período (reapresentações incluídas). Trimestres = 3 meses da ITR; "
                "4T25 = 2025 − 9M25; fluxo de caixa trimestral = diferença dos acumulados. Releases: tabelas 'Resumo Financeiro' (ver coluna Origem).")
    ws["B3"].font = FI
    hk = HIST
    for j, h in enumerate(["Chave", "Item", "Origem"] + [LBL[k] for k in hk]):
        c = ws.cell(5, 2 + j, h)
        c.font, c.fill, c.border = FB, FILL_SUB, Border(bottom=thin)
    dcol = {k: CL(5 + i) for i, k in enumerate(hk)}
    dre = lambda c: (lambda p: cvm.dre(c, p))
    bpa = lambda c: (lambda p: cvm.bp("BPA_con", c, p))
    bpp = lambda c: (lambda p: cvm.bp("BPP_con", c, p))
    rel = lambda it: (lambda p: R.get((str(p), it), (None,))[0])
    items = [
        ("CVM | DRE", None, None),
        ("rl", "Receita operacional líquida", dre("3.01")), ("cpv", "Custo das mercadorias e serviços vendidos", dre("3.02")),
        ("lb", "Lucro bruto", dre("3.03")), ("dv", "Despesas com vendas (com D&A)", dre("3.04.01")),
        ("dga", "Despesas gerais e administrativas (com D&A)", dre("3.04.02")),
        ("oth", "Outras receitas (despesas) operacionais, impairment e equivalência", dre(["3.04.03", "3.04.04", "3.04.05", "3.04.06"])),
        ("ebit", "EBIT", dre("3.05")), ("rf", "Resultado financeiro", dre("3.06")), ("ir", "IR/CS", dre("3.08")),
        ("llc", "Lucro (prejuízo) das operações continuadas", dre("3.09")), ("disc", "Operações descontinuadas", dre("3.10")),
        ("ll", "Lucro (prejuízo) do período", dre("3.11")),
        ("CVM | fluxo de caixa", None, None),
        ("da", "Depreciação e amortização", lambda p: cvm.dfc("6.01", ["deprecia"], p)),
        ("arr_pr", "Pagamento de passivo de arrendamento (principal)", lambda p: cvm.dfc("6.03", ["arrendamento"], p)),
        ("arr_j", "Juros pagos sobre arrendamentos", lambda p: cvm.dfc("6.01", ["juros", "arrendamento"], p)),
        ("capex", "Aquisição de imobilizado e intangível", lambda p: cvm.dfc("6.02", [], p, excl=("venda", "alienação", "descontinuad"), anyp=("imobilizado", "intangível"))),
        ("cfo", "Caixa das atividades operacionais", lambda p: cvm.dfc("6.01", [], p, exact=True)),
        ("cfi", "Caixa das atividades de investimento", lambda p: cvm.dfc("6.02", [], p, exact=True)),
        ("cff", "Caixa das atividades de financiamento", lambda p: cvm.dfc("6.03", [], p, exact=True)),
        ("CVM | balanço", None, None),
        ("cx", "Caixa e equivalentes", bpa("1.01.01")), ("tvm", "Aplicações financeiras (TVM)", bpa("1.01.02")),
        ("cr", "Contas a receber (recebíveis de cartão e clientes)", bpa("1.01.03")), ("est", "Estoques", bpa("1.01.04")),
        ("imob", "Imobilizado (inclui direito de uso)", bpa("1.02.03")), ("intg", "Intangível", bpa("1.02.04")), ("at", "Ativo total", bpa("1")),
        ("forn", "Fornecedores (circulante e não circulante)", bpp(["2.01.02", "2.02.02.02.09", "2.02.02.02.10"])),
        ("rs", "Risco sacado", bpp("2.01.05.02.09")),
        ("emp", "Empréstimos, financiamentos e debêntures (CP + LP)", bpp(["2.01.04", "2.02.01"])),
        ("arrp", "Passivo de arrendamento (CP + LP)", bpp(["2.01.05.02.07", "2.02.02.02.05"])),
        ("pl", "Patrimônio líquido", bpp("2.03")), ("pt", "Passivo total + PL", bpp("2")),
        ("Releases | resumo financeiro", None, None),
        ("rb", "Receita bruta", rel("rb")), ("rb_fis", "   Físico", rel("rb_fis")), ("rb_o2o", "   O2O", rel("rb_o2o")),
        ("rb_3p", "   3P", rel("rb_3p")), ("rb_out", "   Outros", rel("rb_out")),
        ("r_rl", "Receita líquida (release)", rel("rl")), ("r_lb", "Lucro bruto (release)", rel("lb")), ("r_sga", "SG&A sem D&A (release)", rel("sga")),
        ("r_ebitda", "EBITDA (release)", rel("ebitda")), ("rj", "Despesas da RJ e investigação", rel("rj")),
        ("aj_oth", "Outros ajustes do EBITDA (haircuts, impairment, contingências, autorregularização)", rel("aj")),
        ("r_eaj", "EBITDA ajustado (release)", rel("eaj")), ("r_arr", "Pagamento de arrendamento (release)", rel("arr")),
        ("r_x16", "EBITDA ajustado ex-IFRS 16 (release)", rel("eaj_x16")), ("ext", "Eventos extemporâneos (release)", rel("ext")),
        ("gmv", "GMV", rel("gmv")), ("gmv_fis", "   GMV físico", rel("gmv_fis")), ("gmv_dig", "   GMV digital", rel("gmv_dig")),
    ]
    pos, r = {}, 6
    for key, lab, getter in items:
        if lab is None:
            c = ws.cell(r, 2, key)
            c.font, c.fill = FB, FILL_SUB
            r += 1
            continue
        ws.cell(r, 2, key).font = FG
        ws.cell(r, 3, lab).font = F
        ws.cell(r, 4, "CVM" if not key.startswith(("r_", "rb", "rj", "aj", "ext", "gmv")) else "Release").font = FG
        if key.startswith(("r_", "rb", "rj", "aj", "ext", "gmv")):
            fontes = sorted({R[(str(k), key.replace("r_", "") if key not in ("rb", "rj", "ext", "gmv", "gmv_fis", "gmv_dig", "aj_oth") else ("aj" if key == "aj_oth" else key))][1].split(",")[0]
                             for k in hk if (str(k), (key.replace("r_", "") if key not in ("rb", "rj", "ext", "gmv", "gmv_fis", "gmv_dig", "aj_oth") else ("aj" if key == "aj_oth" else key))) in R})
            ws.cell(r, 5 + len(hk), " | ".join(fontes)).font = FG
        for k in hk:
            v = getter(k)
            if v is not None:
                c = ws[f"{dcol[k]}{r}"]
                c.value, c.number_format, c.font = round(v, 2), NUM, FBLUE
        pos[key] = r
        r += 1
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 56
    ws.column_dimensions["D"].width = 9
    for k in hk:
        ws.column_dimensions[dcol[k]].width = 10
    ws.freeze_panes = "E6"
    ws.sheet_view.showGridLines = False
    # conflitos
    wc = wb.create_sheet("Conflitos")
    wc["B2"] = "Conflitos entre fontes (resolvidos pelo documento mais recente)"
    wc["B2"].font = FTITLE
    wc["B3"] = ("CVM: divergências entre entregas (reapresentações da fraude em 2021-22; Hortifruti e Uni.Co como descontinuadas em 2024-25). "
                "Releases: 9M26 do release do 3T26 reclassifica R$ 34 mi do 1S26 entre lucro bruto e outras; 2023 reapresentado de novo na DFP 2024.")
    wc["B3"].font = FI
    heads = ["Demonstração", "Início", "Fim", "Conta", "Descrição", "Fonte usada", "Valor usado (R$ mil)", "Outra fonte", "Valor (R$ mil)", "Diferença (R$ mil)"]
    for j, h in enumerate(heads):
        c = wc.cell(5, 2 + j, h)
        c.font, c.fill = FB, FILL_SUB
    rr = 6
    for row in csv.DictReader(open(CVM_CONF, encoding="utf-8")):
        if row["cd_conta"].count(".") > 2:
            continue
        for j, k in enumerate(["demonstracao", "dt_ini", "dt_fim", "cd_conta", "ds_conta", "fonte_usada", "valor_usado", "outra_fonte", "valor_outra", "diferenca"]):
            v = row[k]
            try:
                v = float(v) if j in (6, 8, 9) else v
            except ValueError:
                pass
            c = wc.cell(rr, 2 + j, v)
            c.font = F
            if isinstance(v, float):
                c.number_format = NUM
        rr += 1
    rr += 1
    c = wc.cell(rr, 2, "Releases: conflitos entre versões (vale o release mais recente)")
    c.font, c.fill = FB, FILL_SUB
    rr += 1
    for row in csv.DictReader(open(os.path.join(DADOS, "americanas_releases_conflitos.csv"), encoding="utf-8")):
        for j, v in enumerate(row.values()):
            try:
                v = float(v)
            except ValueError:
                pass
            c = wc.cell(rr, 2 + j, v)
            c.font = F
            if isinstance(v, float):
                c.number_format = NUM
        rr += 1
    for col, w in zip("BCDEFGHIJK", [11, 11, 11, 10, 46, 16, 14, 16, 14, 14]):
        wc.column_dimensions[col].width = w
    wc.freeze_panes = "B6"
    wc.sheet_view.showGridLines = False
    return lambda key, k: f"Dados!{dcol[k]}{pos[key]}"


# ----------------------------------------------------------------------------------------------- modelo
def build(scenario=2, snapshots=None):
    cvm, R = CVM(), load_rel()
    wb = Workbook()
    ws = wb.active
    ws.title = "Modelo"
    D = build_data(wb, cvm, R)
    M = Sheet(ws, 8, COL)
    x = lambda k, c: f"{COL[c]}{M(k)}"
    xp = lambda k, c: f"{COL[PREV[c]]}{M(k)}"
    d = lambda k: f"$D${M(k)}"
    on = lambda ks, f: (lambda c: f(c) if c in ks else None)
    rng = lambda k, a, b: f"{COL[a]}{M(k)}:{COL[b]}{M(k)}"
    g = lambda c: FGREEN if c in HIST else F
    dv = lambda key: (lambda c: f'=IF(ISNUMBER({D(key, c)}),{D(key, c)},"")' if c in HIST else None)
    QS = lambda c: ["1T26", "2T26", "3T26", "4T26"] if c == 2026 else None
    s26 = lambda k: f"=SUM({COL['1T26']}{M(k)}:{COL['4T26']}{M(k)})"

    # =========================================================================================== RESUMO
    M.sec("Resumo | cenário ativo")
    M.row("r_scn", "Cenário ativo", "", d=lambda: f'=CHOOSE({d("scn")},"Pessimista","Base","Otimista")', dfmt="@", style="bold")
    M.row("r_x16", "EBITDA ajustado ex-IFRS 16 | 2026E · 2028E", "R$ mm", d=lambda: f'=TEXT({x("eaj16", 2026)},"#,##0")&" · "&TEXT({x("eaj16", 2028)},"#,##0")', dfmt="@")
    M.row("r_dl", "Dívida financeira líquida / EBITDA ajustado ex-IFRS 16 (2026E)", "x", d=lambda: f"={x('i_lev', 2026)}", dfmt=MULT)
    M.row("r_unp", "Principal das debêntures não pago no horizonte", "R$ mm", d=lambda: f"={d('dv_unp')}", style="bold")
    M.row("r_gap", "Capital necessário para pagar juros e principal em dia até o vencimento da AMERE2 (2027E-28E) com liquidez mínima", "R$ mm",
          d=lambda: f"=MAX(0,{d('minc')}-{d('rcc')}-({x('cash', 2026)}+" + "+".join(f"SUM({rng(k, 2027, 2028)})" for k in
                    ("fcff", "ofin", "e_sw", "f_sw", "g_sw", "e_due", "f_due", "g_due", "nc_due", "draw", "p_eq")) + f"-SUM({rng('intd', 2027, 2028)})))", style="bold")
    M.row("r_rec", "Recovery da AMERE2 em caso de inadimplência", "%", d=lambda: f"={d('rc_e')}", dfmt=PCT)
    M.row("r_irr", "TIR da AMERE2 ao preço de compra", "% a.a.", d=lambda: f"={d('t_irr')}", dfmt=PCT, style="bold")
    M.row("r_pmax", "Preço máximo da AMERE2 para a TIR-alvo (% do PU par)", "%", d=lambda: f"={d('t_pmax')}", dfmt=PCT, style="bold")
    M.row("r_chk", "Checks: balanço + caixa + conciliação release × CVM (deve ser zero)", "R$ mm",
          d=lambda: f"=SUMPRODUCT(ABS({rng('b_chk', 2027, 2031)}))+SUMPRODUCT(ABS({rng('f_chk', 2027, 2031)}))+SUMPRODUCT(ABS({rng('h_chk', 2021, '3T26')}))",
          dfmt=NUM1, style="bold")
    M.blank()

    # =========================================================================================== 1. PREMISSAS
    M.sec("1. Premissas gerais e cenários")
    M.row("ipca", "IPCA", "% a.a.", vals=on([2026] + P, lambda c: IPCA[c]), fmt=PCT, vin=[2026] + P)
    M.row("cdi", "CDI", "% a.a.", vals=on([2026] + P, lambda c: CDI[c]), fmt=PCT, vin=[2026] + P)
    M.row("fx", "Variação do dólar (AMERG2)", "% a.a.", vals=on(P, lambda c: 0.0), fmt=PCT, vin=P)
    M.note("Curvas: premissa Vision, a substituir pelo DI futuro e pela inflação implícita (ANBIMA) na data da análise.")
    M.row("scn", "Cenário ativo (1 Pessimista · 2 Base · 3 Otimista)", "#", d=scenario, dfmt="0", din=True)
    params = [("s_g", "Crescimento real da receita líquida 2027E+ (acima do IPCA)", "% a.a.", [0.00, 0.03, 0.05], PCT),
              ("s_mb", "Ganho de margem bruta por ano 2027E-29E", "p.p.", [0.0, 0.0, 0.005], PCT2),
              ("s_sga", "Diluição do SG&A (% da receita) por ano 2027E-29E", "p.p.", [0.0, 0.01, 0.015], PCT2),
              ("s_ev", "EV / receita líquida em caso de reestruturação", "x", [0.15, 0.25, 0.35], MULT2)]
    for key, lab, unit, vals, fmt in params:
        for i, v in enumerate(vals):
            M.row(f"{key}{i + 1}", f"{lab} | {SCEN[i]}", unit, d=v, dfmt=fmt, din=True, style="grey")
        M.row(key, f"{lab} | cenário ativo", unit, d=lambda key=key: f"=CHOOSE({d('scn')},{d(key + '1')},{d(key + '2')},{d(key + '3')})", dfmt=fmt, style="bold")
    M.note("Calibração: 9M26 com SG&A −3,3 p.p. da receita contra o 9M25 e margem bruta −1,0 p.p.; receita +8,6% (9M26) com SSS +8,7%.")
    M.blank()

    # =========================================================================================== 2. OPERAÇÃO E DRE
    M.sec("2. Operação e DRE gerencial")
    M.sub("2.1 Receita bruta por canal (releases)")
    M.row("rb", "Receita bruta", "R$ mm", vals=dv("rb"), vfont=FGREEN, style="bold")
    for k, lab in (("rb_fis", "   Físico"), ("rb_o2o", "   O2O"), ("rb_3p", "   3P"), ("rb_out", "   Outros")):
        M.row(k, lab, "R$ mm", vals=dv(k), vfont=FGREEN)
    M.row("gmv", "GMV (série até 2025; a partir de 2026 o release passa a abrir receita bruta por canal)", "R$ mm", vals=dv("gmv"), vfont=FGREEN)
    M.row("gmv_fis", "   GMV físico", "R$ mm", vals=dv("gmv_fis"), vfont=FGREEN)
    M.row("gmv_dig", "   GMV digital", "R$ mm", vals=dv("gmv_dig"), vfont=FGREEN)
    M.sub("2.2 DRE (contábil da CVM; gerencial sem D&A)")
    gr = lambda c: f"(1+{d('g4t')})" if c == "4T26" else f"(1+{x('ipca', c)})*(1+{d('s_g')})"
    M.row("rl", "Receita operacional líquida", "R$ mm",
          vals=lambda c: (f"={D('rl', c)}" if c in HIST else (f"={x('rl', '4T25')}*{gr(c)}" if c == "4T26" else (s26("rl") if c == 2026 else f"={xp('rl', c)}*{gr(c)}"))),
          style="bold", vfont=lambda c: FGREEN if c in HIST else FB)
    M.row("rl_g", "% crescimento (contra o mesmo período do ano anterior)", "%",
          vals=lambda c: {"1T26": f"={x('rl', '1T26')}/{x('rl', '1T25')}-1", "2T26": f"={x('rl', '2T26')}/{x('rl', '2T25')}-1",
                          "3T26": f"={x('rl', '3T26')}/{x('rl', '3T25')}-1", "4T26": f"={x('rl', '4T26')}/{x('rl', '4T25')}-1",
                          2022: f"={x('rl', 2022)}/{x('rl', 2021)}-1", 2023: f"={x('rl', 2023)}/{x('rl', 2022)}-1", 2024: f"={x('rl', 2024)}/{x('rl', 2023)}-1",
                          2025: f"={x('rl', 2025)}/{x('rl', 2024)}-1", 2026: f"={x('rl', 2026)}/{x('rl', 2025)}-1",
                          **{y: f"={x('rl', y)}/{x('rl', y - 1)}-1" for y in P}}.get(c), fmt=PCT, style="grey")
    M.row("g4t", "Crescimento da receita no 4T26E contra o 4T25 = crescimento do 9M26 contra o 9M25", "%",
          d=lambda: f"=SUM({rng('rl', '1T26', '3T26')})/SUM({rng('rl', '1T25', '3T25')})-1", dfmt=PCT, din=True)
    M.row("lb", "Lucro bruto", "R$ mm",
          vals=lambda c: (f"={D('lb', c)}" if c in HIST else (f"={x('rl', c)}*{x('mb', c)}" if c != 2026 else s26("lb"))), style="bold", vfont=lambda c: FGREEN if c in HIST else FB)
    M.row("mb", "Margem bruta", "%",
          vals=lambda c: (f"={x('lb', c)}/{x('rl', c)}" if c in HIST + [2026] else
                          (f"={x('lb', '4T25')}/{x('rl', '4T25')}+{d('dmb4')}" if c == "4T26" else
                           f"={xp('mb', c)}+IF({c}<=2029,{d('s_mb')},0)")), fmt=PCT, style="grey")
    M.row("dmb4", "Variação da margem bruta no 4T26E = variação do 9M26 contra o 9M25", "p.p.",
          d=lambda: f"=SUM({rng('lb', '1T26', '3T26')})/SUM({rng('rl', '1T26', '3T26')})-SUM({rng('lb', '1T25', '3T25')})/SUM({rng('rl', '1T25', '3T25')})", dfmt=PCT2, din=True)
    M.row("sga", "SG&A sem D&A", "R$ mm",
          vals=lambda c: (f"={D('dv', c)}+{D('dga', c)}+{D('da', c)}" if c in HIST else
                          (f"={x('rl', c)}*{x('sgap', c)}" if c != 2026 else s26("sga"))), vfont=g)
    M.row("sgap", "SG&A sem D&A / receita líquida", "%",
          vals=lambda c: (f"={x('sga', c)}/{x('rl', c)}" if c in HIST + [2026] else
                          (f"={x('sga', '4T25')}/{x('rl', '4T25')}+{d('dsga4')}" if c == "4T26" else
                           f"={xp('sgap', c)}+IF({c}<=2029,{d('s_sga')},0)")), fmt=PCT, style="grey")
    M.row("dsga4", "Variação do SG&A / receita no 4T26E = variação do 9M26 contra o 9M25", "p.p.",
          d=lambda: f"=SUM({rng('sga', '1T26', '3T26')})/SUM({rng('rl', '1T26', '3T26')})-SUM({rng('sga', '1T25', '3T25')})/SUM({rng('rl', '1T25', '3T25')})", dfmt=PCT2, din=True)
    M.row("oth", "Outras receitas (despesas) operacionais", "R$ mm",
          vals=lambda c: (f"={D('oth', c)}" if c in HIST else ("=0" if c != 2026 else s26("oth"))), vfont=g)
    M.row("ebitda", "EBITDA", "R$ mm", vals=lambda c: f"={x('lb', c)}+{x('sga', c)}+{x('oth', c)}", style="bold")
    M.row("rj", "(+) Despesas da RJ e investigação", "R$ mm",
          vals=lambda c: (f"=N({D('rj', c)})" if c in HIST else (f"={x('rj', '3T26')}" if c == "4T26" else (s26("rj") if c == 2026 else "=0"))), vfont=g)
    M.row("ajo", "(+) Outros ajustes do EBITDA (haircuts, impairment, contingências, autorregularização, stock options)", "R$ mm",
          vals=lambda c: (f"=N({D('aj_oth', c)})" if c in HIST else ("=0" if c != 2026 else s26("ajo"))), vfont=g)
    M.row("eaj", "EBITDA ajustado", "R$ mm", vals=lambda c: f"={x('ebitda', c)}+{x('rj', c)}+N({x('ajo', c)})", style="bold")
    M.row("arr", "(-) Pagamento de arrendamentos (principal + juros)", "R$ mm",
          vals=lambda c: (f"=IF(ISNUMBER({D('r_arr', c)}),{D('r_arr', c)},-ABS({D('arr_pr', c)})-ABS({D('arr_j', c)}))" if c in HIST else
                          (f"={x('arr', '3T26')}" if c == "4T26" else (s26("arr") if c == 2026 else f"={xp('arr', c)}*(1+{x('ipca', c)})"))), vfont=g)
    M.row("eaj16", "EBITDA ajustado ex-IFRS 16", "R$ mm", vals=lambda c: f"={x('eaj', c)}+{x('arr', c)}", style="key")
    M.row("ext", "(-) Eventos extemporâneos (créditos tributários e depósitos judiciais de anos anteriores)", "R$ mm",
          vals=lambda c: {"1T25": f"=-{d('ext1')}", "2T25": f"=-({d('ext6')}-{d('ext1')})", "3T25": f"={D('ext', '3T25')}", "3T26": f"={D('ext', '3T26')}",
                          "2T26": f"=-{d('ext26')}", 2024: f"={D('ext', 2024)}", 2025: f"=SUM({rng('ext', '1T25', '4T25')})", 2026: s26("ext")}.get(c, "=0" if c in ("4T25", "1T26", "4T26") or c in P else None),
          vfont=lambda c: FGREEN if c in ("3T25", "3T26", 2024) else F)
    M.row("ext1", "Extemporâneos do 1T25 (ponte do release do 1T26: R$ 59 mi entre 1T25 e 1T26)", "R$ mm", d=59, din=True)
    M.row("ext6", "Extemporâneos do 1S25 (9M25 R$ 850 mi − 3T25 R$ 474 mi)", "R$ mm", d=376, din=True)
    M.row("ext26", "Extemporâneos do 1S26 (9M26 R$ 61 mi − 3T26 R$ 16 mi; 1T26 assumido zero)", "R$ mm", d=45, din=True)
    M.note("Extemporâneos: 2024 = VPC de R$ 447 mi + ICMS de R$ 41 mi e R$ 502 mi (release 2025, p. 10); 4T25 sem divulgação (zero); 2021-23 não segregados.")
    M.row("resop", "Resultado operacional (EBITDA ajustado ex-IFRS 16 sem extemporâneos)", "R$ mm", vals=lambda c: f"={x('eaj16', c)}+N({x('ext', c)})", style="bold")
    M.row("da", "(-) Depreciação e amortização (inclui direito de uso)", "R$ mm",
          vals=lambda c: (f"=-ABS({D('da', c)})" if c in HIST else (f"={x('da', '3T26')}" if c == "4T26" else (s26("da") if c == 2026 else f"=-{x('capex', c)}"))), vfont=g)
    M.row("ebit", "EBIT", "R$ mm",
          vals=lambda c: (f"={D('ebit', c)}" if c in HIST else (f"={x('ebitda', c)}+{x('da', c)}" if c in ("4T26", 2026) else f"={x('eaj16', c)}+{x('da', c)}")),
          style="bold", vfont=lambda c: FGREEN if c in HIST else FB)
    M.row("rf", "Resultado financeiro", "R$ mm",
          vals=lambda c: (f"={D('rf', c)}" if c in HIST else (f"={x('rf', '3T26')}" if c == "4T26" else (s26("rf") if c == 2026 else f"={x('dv_rf', c)}"))), vfont=g)
    M.row("ir", "IR/CS", "R$ mm", vals=lambda c: (f"={D('ir', c)}" if c in HIST else ("=0" if c != 2026 else s26("ir"))), vfont=g)
    M.row("disc", "Operações descontinuadas (Hortifruti, Uni.Co)", "R$ mm", vals=lambda c: (f"={D('disc', c)}" if c in HIST else ("=0" if c != 2026 else s26("disc"))), vfont=g)
    M.row("ll", "Lucro (prejuízo) do período", "R$ mm", vals=lambda c: f"={x('ebit', c)}+{x('rf', c)}+{x('ir', c)}+{x('disc', c)}", style="key")
    M.row("h_chk", "Check: EBIT e lucro contra a CVM; EBITDA, EBITDA ajustado e ex-IFRS 16 contra o release", "R$ mm",
          vals=on(HIST, lambda c: (f"=ROUND({x('ll', c)}-{D('ll', c)},0)+ROUND({x('ebitda', c)}-({D('ebit', c)}+ABS({D('da', c)})),0)"
                                   + ("" if c == 2021 else
                                      f"+IF(ISNUMBER({D('r_eaj', c)}),IF(ABS({x('eaj', c)}-{D('r_eaj', c)})<=2,0,{x('eaj', c)}-{D('r_eaj', c)}),0)"
                                      + f"+IF(ISNUMBER({D('r_x16', c)}),IF(ABS({x('eaj16', c)}-{D('r_x16', c)})<=2,0,{x('eaj16', c)}-{D('r_x16', c)}),0)"))), fmt=NUM1, style="grey")
    M.note("2021 (reapresentado): EBITDA pela CVM (EBIT + D&A do fluxo de caixa) = R$ −3.443 mi contra R$ −3.403 mi no release 2022 (D&A R$ 40 mi menor no release); "
           "mantida a CVM, conflito fora do check.")
    M.note("Histórico contábil (IFRS 16). Projeção 2027E+ pré-IFRS 16: arrendamentos dentro do EBITDA ajustado ex-IFRS 16; D&A sem direito de uso = capex.")
    M.note("Diferença de R$ 34 mi entre o 1S26 publicado e o 9M26 (reclassificação entre lucro bruto e outras): trimestres como publicados; ver aba Conflitos.")
    M.blank()

    # =========================================================================================== 3. CAIXA, CAPITAL DE GIRO E PASSIVOS DO PRJ
    M.sec("3. Capital de giro, capex e passivos do plano (premissas de caixa)")
    M.row("wc", "Capital de giro (contas a receber + estoques − fornecedores − risco sacado)", "R$ mm",
          vals=lambda c: (f"={D('cr', c)}+{D('est', c)}-{D('forn', c)}-N({D('rs', c)})" if c in HIST else
                          (f"={d('wc_r')}*{x('rl', 2026)}" if c in ("4T26", 2026) else f"={d('wc_r')}*{x('rl', c)}")), vfont=g)
    M.row("wc_r", "Capital de giro em dez/25 / receita de 2025 (sazonalidade de fim de ano) | aplicado a dez de cada ano", "%",
          d=lambda: f"={x('wc', 2025)}/{x('rl', 2025)}", dfmt=PCT, din=True)
    M.row("capex", "Capex (imobilizado e intangível)", "R$ mm",
          vals=lambda c: (f"=ABS({D('capex', c)})" if c in HIST else (f"={x('capex', '3T26')}" if c == "4T26" else (s26("capex") if c == 2026 else f"={xp('capex', c)}*(1+{x('ipca', c)})"))), vfont=g)
    M.row("p_forn", "Pagamento a fornecedores do PRJ (60 parcelas de abr/24 a mar/29) | premissa (fluxo de 12 meses do release)", "R$ mm",
          vals=on(["4T26"] + P, lambda c: {"4T26": 40, 2027: 162, 2028: 162, 2029: 40}.get(c, 0)), vin=["4T26"] + P)
    M.row("p_trib", "Tributos parcelados | premissa (fluxo de 12 meses do release: R$ 125-148 mi)", "R$ mm",
          vals=on(["4T26"] + P, lambda c: 30 if c == "4T26" else 125), vin=["4T26"] + P)
    M.row("p_upi", "Venda de UPIs: parcelas a receber de Uni.Co e lojas da HNT (R$ 169 mi em set/26; HNT em 24 parcelas) | vão 100% para o cash sweep", "R$ mm",
          vals=on(["4T26"] + P, lambda c: {"4T26": 0, 2027: 140, 2028: 29}.get(c, 0)), vin=["4T26"] + P)
    M.row("p_imo", "Venda de imóveis e outros ativos (R$ 130 mi) | fora do cash sweep: só UPIs e pontos da HNT entram (escritura, cláusula 6.2)", "R$ mm",
          vals=on(["4T26"] + P, lambda c: {"4T26": 0, 2027: 130}.get(c, 0)), vin=["4T26"] + P)
    M.row("p_sale", "Venda de ativos: total", "R$ mm", vals=on(["4T26"] + P, lambda c: f"={x('p_upi', c)}+{x('p_imo', c)}"))
    M.row("p_eq", "Aporte de capital dos acionistas | premissa (zero no caso base: não há compromisso divulgado)", "R$ mm",
          vals=on(P, lambda c: 0), vin=P)
    M.row("p_sw", "% da venda de UPIs para amortização extraordinária obrigatória (escritura 6.2: até R$ 1 bi acumulado, prioritárias primeiro)", "%", d=1.0, dfmt=PCT, din=True)
    M.row("p_dj9", "Juros das debêntures e da nota comercial apropriados no 9M26 (estimativa: saldo × 128% do CDI × 9/12)", "R$ mm",
          d=lambda: f"={D('emp', '3T26')}*{x('cdi', 2026)}*1.28*0.75", dfmt=NUM)
    M.row("p_cx9", "Receita financeira do caixa no 9M26 (estimativa: caixa médio × 90% do CDI × 9/12)", "R$ mm",
          d=lambda: f"=AVERAGE({x('cash', 2025)},{x('cash', '3T26')})*{x('cdi', 2026)}*0.9*0.75", dfmt=NUM)
    M.row("p_ofc", "Referência contábil: resultado financeiro do 9M26 sem juros da dívida e sem receita do caixa / receita (inclui AVP e correções sem caixa)", "%",
          d=lambda: f"=(SUM({rng('rf', '1T26', '3T26')})+{d('p_dj9')}-{d('p_cx9')})/SUM({rng('rl', '1T26', '3T26')})", dfmt=PCT2, style="grey")
    M.row("p_ofin", "Outros resultados financeiros com caixa (custo de antecipação de recebíveis) / receita | premissa", "%", d=-0.005, dfmt=PCT2, din=True)
    M.note("O fluxo de caixa de 12 meses do release do 3T26 (resultado operacional −441, capital de giro +408, capex −162, outros +8 = −187) não tem linha "
           "financeira: a maior parte do resultado financeiro contábil é AVP e correção de passivos do PRJ e de tributos, pagos nas linhas próprias.")
    M.blank()

    # =========================================================================================== 4. DÍVIDA (22ª EMISSÃO)
    M.sec("4. Dívida: 22ª emissão de debêntures e nota comercial (cascata anual)")
    M.note("22ª emissão (PRJ consolidado de 16/07/2024, cl. 6.2.6.3, e minuta da escritura no anexo 6.2.6.3(ii)): AMERE2 = série prioritária em real, 128% do CDI, "
           "bullet no 48º mês (jul/28); AMERF2 = simples em real, 128% do CDI, 60º mês (jul/29); AMERG2 = simples em dólar, USD + 8,35%, 60º mês.")
    M.note("Carência de 24 meses com juros incorporados ao principal; juros trimestrais a partir do 27º mês. Sem covenants financeiros. Falta de pagamento = "
           "vencimento antecipado automático, sem prazo de cura (escritura 7.1(i)); cross-default e cross-acceleration acima de R$ 50 mi.")
    M.row("dv_tot3", "Debêntures em set/26 (CVM: circulante + não circulante, sem a nota comercial)", "R$ mm", d=lambda: f"={D('emp', '3T26')}-100", dfont=FGREEN)
    for k, lab, v in (("e", "AMERE2 (prioritária)", 1322), ("f", "AMERF2", 660), ("g", "AMERG2 (USD + 8,35%)", 170)):
        M.row(f"sh_{k}", f"Participação da {lab} (valores do 2T26: 1.322 / 660 / 170)", "%", d=v / 2152, dfmt=PCT, din=True)
    M.row("nc0", "Nota comercial (3T26)", "R$ mm", d=100, din=True)
    M.row("nc_m", "Ano de vencimento da nota comercial | premissa", "ano", d=2027, dfmt="0", din=True)
    M.row("rcc", "Recebíveis de cartão disponíveis para antecipação (set/26, release 3T26) | liquidez fora do caixa", "R$ mm", d=700, din=True)
    M.row("minc", "Liquidez mínima para pagar principal (caixa + TVM + recebíveis de cartão)", "R$ mm", d=600, din=True)
    M.row("minj", "Liquidez abaixo da qual os juros deixam de ser pagos (caixa + TVM + recebíveis de cartão)", "R$ mm", d=0, din=True)
    M.row("lev", "Refinanciamento: dívida financeira máxima / EBITDA ajustado ex-IFRS 16", "x", d=2.5, dfmt=MULT, din=True)
    M.row("bask", "Cesta de dívida nova permitida pela escritura (R$ 750 mi corrigidos pelo IPCA; sem garantia real) | 7.2(vi)(c)", "R$ mm", d=820, din=True)
    cdi128 = lambda c: f"={x('cdi', c)}*1.28"
    ser = [("e", 2028, cdi128), ("f", 2029, cdi128), ("g", 2029, lambda c: f"=(1+{x('fx', c)})*1.0835-1")]
    for k, mat, rate in ser:
        M.sub(f"4.{'efg'.index(k) + 1} {'AMERE2' if k == 'e' else ('AMERF2' if k == 'f' else 'AMERG2')} (vencimento {mat})")
        M.row(f"{k}_bop", "Saldo inicial", "R$ mm", vals=on(P, lambda c, k=k: f"={xp(k + '_eop', c)}"))
        M.row(f"{k}_r", "Taxa", "% a.a.", vals=on(P, lambda c, rate=rate: rate(c)), fmt=PCT2, style="grey")
        M.row(f"{k}_int", "Juros devidos", "R$ mm", vals=on(P, lambda c, k=k: f"={x(k + '_bop', c)}*{x(k + '_r', c)}"))
        M.row(f"{k}_fx", "Variação cambial do principal", "R$ mm", vals=on(P, lambda c, k=k: f"={x(k + '_bop', c)}*{x('fx', c)}" if k == "g" else "=0"))
        M.row(f"{k}_sw", "(-) Amortização extraordinária (cash sweep da venda de ativos)", "R$ mm",
              vals=on(P, lambda c, k=k: (f"=-MIN({x('e_bop', c)},{x('p_upi', c)}*{d('p_sw')})" if k == "e" else
                                         f"=-MIN({x(k + '_bop', c)},MAX(0,{x('p_upi', c)}*{d('p_sw')}-{x('e_bop', c)})*{x(k + '_bop', c)}/MAX(1,{x('f_bop', c)}+{x('g_bop', c)}))")))
        M.row(f"{k}_due", "(-) Vencimento", "R$ mm", vals=on(P, lambda c, k=k, mat=mat: (f"=-({x(k + '_bop', c)}+{x(k + '_fx', c)}+{x(k + '_sw', c)})" if c == mat else "=0")))
        M.row(f"{k}_eop", "Saldo final", "R$ mm",
              vals=lambda c, k=k: (f"={d('dv_tot3')}*{d('sh_' + k)}" if c == 2026 else
                                   (f"={x(k + '_bop', c)}+{x(k + '_fx', c)}+{x(k + '_sw', c)}+{x(k + '_due', c)}+{x(k + '_unp', c)}+{x(k + '_iunp', c)}" if c in P else None)), style="bold")
    M.sub("4.4 Caixa, refinanciamento e inadimplência")
    M.row("nc_bop", "Nota comercial: saldo inicial", "R$ mm", vals=on(P, lambda c: f"={xp('nc_eop', c)}"))
    M.row("nc_due", "(-) Nota comercial: vencimento", "R$ mm", vals=on(P, lambda c: f"=IF({c}={d('nc_m')},-{x('nc_bop', c)},0)"))
    M.row("nc_eop", "Nota comercial: saldo final", "R$ mm", vals=lambda c: (f"={d('nc0')}" if c == 2026 else (f"={x('nc_bop', c)}+{x('nc_due', c)}" if c in P else None)))
    M.row("rv_bop", "Refinanciamento: saldo inicial", "R$ mm", vals=on(P, lambda c: f"={xp('rv_eop', c)}"))
    M.row("intd", "Juros devidos das debêntures e da nota comercial", "R$ mm",
          vals=on(P, lambda c: f"={x('e_int', c)}+{x('f_int', c)}+{x('g_int', c)}+{x('nc_bop', c)}*{x('cdi', c)}*1.3+{x('rv_bop', c)}*({x('cdi', c)}+0.05)"))
    M.row("fcff", "FCFF (EBITDA ajustado ex-IFRS 16 − capex − capital de giro − passivos do PRJ − tributos parcelados + venda de ativos)", "R$ mm",
          vals=on(P, lambda c: f"={x('eaj16', c)}-{x('capex', c)}-({x('wc', c)}-{xp('wc', c)})-{x('p_forn', c)}-{x('p_trib', c)}+{x('p_sale', c)}"), style="bold")
    M.row("ofin", "Outros resultados financeiros (antecipação de recebíveis, AVP) e receita sobre o caixa", "R$ mm",
          vals=on(P, lambda c: f"={x('rl', c)}*{d('p_ofin')}+MAX(0,{xp('cash', c)})*{x('cdi', c)}*0.9"))
    M.row("cb", "Caixa antes de refinanciamento", "R$ mm",
          vals=on(P, lambda c: f"={xp('cash', c)}+{x('fcff', c)}+{x('ofin', c)}-{x('intd', c)}+{x('p_eq', c)}+{x('e_sw', c)}+{x('f_sw', c)}+{x('g_sw', c)}"
                               f"+{x('e_due', c)}+{x('f_due', c)}+{x('g_due', c)}+{x('nc_due', c)}"))
    M.row("draw", "(+) Refinanciamento sacado (dívida ≤ teto × EBITDA ajustado ex-IFRS 16 e ≤ cesta da escritura)", "R$ mm",
          vals=on(P, lambda c: f"=MIN(MAX(0,{d('lev')}*MAX(0,{x('eaj16', c)})-({x('e_bop', c)}+{x('f_bop', c)}+{x('g_bop', c)}+{x('e_due', c)}+{x('f_due', c)}+{x('g_due', c)}"
                               f"+{x('e_sw', c)}+{x('f_sw', c)}+{x('g_sw', c)})-({x('nc_bop', c)}+{x('nc_due', c)})-{x('rv_bop', c)}),"
                               f"MAX(0,{d('bask')}-({x('nc_bop', c)}+{x('nc_due', c)})-{x('rv_bop', c)}),MAX(0,{d('minc')}-{d('rcc')}-{x('cb', c)}))"))
    for k in "efg":
        M.row(f"{k}_unp", f"Vencimento não pago | {k.upper()}", "R$ mm",
              vals=on(P, lambda c, k=k: f"=MIN(-{x(k + '_due', c)},MAX(0,{d('minc')}-{d('rcc')}-{x('cb', c)}-{x('draw', c)})*(-{x(k + '_due', c)})/MAX(1,-{x('e_due', c)}-{x('f_due', c)}-{x('g_due', c)}))"))
    M.row("iunp", "Juros das debêntures não pagos por falta de liquidez (capitalizados; nota comercial e refinanciamento sempre pagos)", "R$ mm",
          vals=on(P, lambda c: f"=MIN({x('e_int', c)}+{x('f_int', c)}+{x('g_int', c)},MAX(0,{d('minj')}-{d('rcc')}-{x('cb', c)}-{x('draw', c)}-{x('e_unp', c)}-{x('f_unp', c)}-{x('g_unp', c)}))"))
    for k in "efg":
        M.row(f"{k}_iunp", f"Juros não pagos alocados | {k.upper()}", "R$ mm",
              vals=on(P, lambda c, k=k: f"=IFERROR({x('iunp', c)}*{x(k + '_int', c)}/({x('e_int', c)}+{x('f_int', c)}+{x('g_int', c)}),0)"))
    M.row("cash", "Caixa e TVM: saldo final", "R$ mm",
          vals=lambda c: (f"={D('cx', c)}+{D('tvm', c)}" if c in HIST else
                          (f"={x('cash', '3T26')}+{x('cf4', '4T26')}" if c == "4T26" else (f"={x('cash', '4T26')}" if c == 2026 else
                           f"={x('cb', c)}+{x('draw', c)}+{x('e_unp', c)}+{x('f_unp', c)}+{x('g_unp', c)}+{x('iunp', c)}"))), style="bold", vfont=g)
    M.row("cf4", "Fluxo de caixa do 4T26E (EBITDA ajustado ex-IFRS 16 − capex − capital de giro − PRJ − juros ± financeiro)", "R$ mm",
          vals=on(["4T26"], lambda c: f"={x('eaj16', c)}-{x('capex', c)}-({x('wc', c)}-{x('wc', '3T26')})-{x('p_forn', c)}-{x('p_trib', c)}+{x('p_sale', c)}+{x('rf', c)}+{x('arr', c)}*0"))
    M.row("rv_eop", "Refinanciamento: saldo final", "R$ mm", vals=lambda c: ("=0" if c == 2026 else (f"={x('rv_bop', c)}+{x('draw', c)}" if c in P else None)))
    M.row("dv_rf", "Resultado financeiro projetado (juros devidos + outros)", "R$ mm", vals=on(P, lambda c: f"=-{x('intd', c)}+{x('ofin', c)}"))
    M.row("dv_debt", "Dívida financeira total", "R$ mm",
          vals=lambda c: (f"={D('emp', c)}" if c in HIST else (f"={x('e_eop', 2026)}+{x('f_eop', 2026)}+{x('g_eop', 2026)}+{x('nc_eop', 2026)}" if c in ("4T26", 2026) else
                          f"={x('e_eop', c)}+{x('f_eop', c)}+{x('g_eop', c)}+{x('nc_eop', c)}+{x('rv_eop', c)}")), style="bold", vfont=g)
    M.row("dv_unp", "Principal não pago no horizonte (soma)", "R$ mm", d=lambda: f"=SUM({rng('e_unp', 2027, 2031)})+SUM({rng('f_unp', 2027, 2031)})+SUM({rng('g_unp', 2027, 2031)})")
    M.row("dv_flag", "Alerta: inadimplência (principal ou juros)", "",
          vals=on(P, lambda c: f'=IF({x("e_unp", c)}+{x("f_unp", c)}+{x("g_unp", c)}+{x("iunp", c)}>0.5,"ALERTA","ok")'), fmt="@", style="grey")
    M.blank()

    # =========================================================================================== 5. BALANÇO E INDICADORES
    M.sec("5. Balanço (capital empregado), fluxo de caixa e indicadores")
    M.row("b_cash", "Caixa e TVM", "R$ mm", vals=lambda c: f"={x('cash', c)}")
    M.row("b_wc", "Capital de giro", "R$ mm", vals=lambda c: f"={x('wc', c)}")
    M.row("b_oth", "Imobilizado, intangível, direito de uso e outros ativos e passivos, líquidos", "R$ mm",
          vals=lambda c: (f"={D('emp', c)}+{D('pl', c)}-{x('b_cash', c)}-{x('b_wc', c)}" if c in HIST else
                          (f"={x('b_debt', c)}+{x('b_pl', c)}-{x('b_cash', c)}-{x('b_wc', c)}" if c in ("4T26", 2026) else
                           f"={xp('b_oth', c)}+{x('capex', c)}+{x('da', c)}+{x('p_forn', c)}+{x('p_trib', c)}-{x('p_sale', c)}+{x('g_fx', c)}")))
    M.note("Histórico e 2026E: dívida financeira + PL − caixa − capital de giro (por diferença). 2027E+: movimentação por capex, D&A, passivos do PRJ, venda de ativos e câmbio.")
    M.row("b_ce", "Capital empregado", "R$ mm", vals=lambda c: f"={x('b_cash', c)}+{x('b_wc', c)}+{x('b_oth', c)}", style="key")
    M.row("b_debt", "Dívida financeira", "R$ mm", vals=lambda c: f"={x('dv_debt', c)}")
    M.row("b_pl", "Patrimônio líquido", "R$ mm",
          vals=lambda c: (f"={D('pl', c)}" if c in HIST else (f"={x('b_pl', '3T26')}+{x('ll', '4T26')}" if c == "4T26" else
                          (f"={x('b_pl', '4T26')}" if c == 2026 else f"={xp('b_pl', c)}+{x('ll', c)}+{x('p_eq', c)}"))), style="bold", vfont=g)
    M.row("b_chk", "Check: capital empregado − (dívida + PL)", "R$ mm", vals=lambda c: f"=ROUND({x('b_ce', c)}-{x('b_debt', c)}-{x('b_pl', c)},1)", fmt=NUM1, style="grey")
    M.row("f_chk", "Check do caixa: variação do caixa − (FCFF + financeiro − juros + aporte + amortizações + refinanciamento + inadimplência)", "R$ mm",
          vals=on(P, lambda c: f"=ROUND({x('cash', c)}-{xp('cash', c)}-({x('fcff', c)}+{x('ofin', c)}-{x('intd', c)}+{x('p_eq', c)}+{x('e_sw', c)}+{x('f_sw', c)}+{x('g_sw', c)}+{x('e_due', c)}"
                               f"+{x('f_due', c)}+{x('g_due', c)}+{x('nc_due', c)}+{x('draw', c)}+{x('e_unp', c)}+{x('f_unp', c)}+{x('g_unp', c)}+{x('iunp', c)}),1)"), fmt=NUM1, style="grey")
    M.row("i_nd", "Dívida financeira líquida (sem recebíveis de cartão)", "R$ mm", vals=lambda c: f"={x('dv_debt', c)}-{x('cash', c)}", style="bold")
    M.row("i_lev", "Dívida líquida / EBITDA ajustado ex-IFRS 16", "x",
          vals=on(HA + [2025, 2026] + P, lambda c: f'=IF({x("eaj16", c)}>0,{x("i_nd", c)}/{x("eaj16", c)},"n.s.")'), fmt=MULT)
    M.row("i_cov", "EBITDA ajustado ex-IFRS 16 / juros devidos", "x", vals=on(P, lambda c: f"=IFERROR({x('eaj16', c)}/{x('intd', c)},0)"), fmt=MULT2)
    M.row("i_fc", "FCFF − juros (geração para amortizar)", "R$ mm", vals=on(P, lambda c: f"={x('fcff', c)}-{x('intd', c)}"))
    M.blank()

    # =========================================================================================== 6. RECOVERY
    M.sec("6. Recovery das debêntures em caso de inadimplência (ano do default; sem default: vencimento da AMERE2)")
    YRS = "{2027,2028,2029,2030,2031}"
    at = lambda k: f"INDEX({rng(k, 2027, 2031)},MATCH({d('rc_y')},{YRS},0))"
    M.row("rc_dy", "Houve inadimplência no horizonte? (1 = sim)", "#", d=lambda: f"=MAX({rng('t_dc', 2027, 2031)})", dfmt="0")
    M.row("rc_y", "Ano de referência (primeiro ano com juros ou principal não pagos; sem default: 2028)", "ano",
          d=lambda: f"=IFERROR(INDEX({YRS},MATCH(1,{rng('t_dc', 2027, 2031)},0)),2028)", dfmt="0")
    M.row("rc_rl", "Receita líquida do ano", "R$ mm", d=lambda: f"={at('rl')}")
    M.row("rc_ev", "EV (EV/receita do cenário)", "R$ mm", d=lambda: f"={d('rc_rl')}*{d('s_ev')}")
    M.row("rc_pri", "(-) Créditos com preferência: trabalhistas, tributários e custos da reestruturação | premissa", "R$ mm", d=500, din=True)
    M.row("rc_nc", "(-) Nota comercial e refinanciamento (assumidos com garantia)", "R$ mm", d=lambda: f"={at('nc_eop')}+{at('rv_eop')}")
    M.row("rc_res", "Valor para os credores quirografários", "R$ mm", d=lambda: f"=MAX(0,{d('rc_ev')}-{d('rc_pri')}-{d('rc_nc')})")
    M.row("rc_fo", "Fornecedores e outros quirografários (fornecedores de set/26 × receita do ano / receita de 2026) | premissa: concorrem com as debêntures", "R$ mm",
          d=lambda: f"={D('forn', '3T26')}*{d('rc_rl')}/{x('rl', 2026)}")
    M.row("rc_deb", "Debêntures (saldo devedor com juros capitalizados)", "R$ mm",
          d=lambda: f"=IF({d('rc_dy')}=1,{at('e_eop')}+{at('f_eop')}+{at('g_eop')},{at('e_bop')}+{at('f_bop')}+{at('g_bop')})")
    M.row("rc_eb", "   dos quais AMERE2", "R$ mm", d=lambda: f"=IF({d('rc_dy')}=1,{at('e_eop')},{at('e_bop')})")
    M.row("rc_pool", "Valor atribuído às debêntures (pro rata dos quirografários)", "R$ mm",
          d=lambda: f"={d('rc_res')}*{d('rc_deb')}/({d('rc_deb')}+{d('rc_fo')})")
    M.row("rc_col", "Garantia remanescente (ações da SPE HNT com lojas não vendidas; Uni.Co já vendida) | vai primeiro às séries prioritárias", "R$ mm", d=0, din=True)
    M.row("rc_prio", "Prioridade da AMERE2 fora das garantias (0 = pari passu, como na escritura 4.15.2; 1 = absoluta, sensibilidade)", "#", d=0, dfmt="0", din=True)
    M.row("rc_ec", "AMERE2: recebido da garantia", "R$ mm", d=lambda: f"=MIN({d('rc_col')},{d('rc_eb')})")
    M.row("rc_es", "AMERE2: parcela do valor quirografário das debêntures", "R$ mm",
          d=lambda: f"=IF({d('rc_prio')}=1,MIN({d('rc_eb')}-{d('rc_ec')},{d('rc_pool')}),{d('rc_pool')}*({d('rc_eb')}-{d('rc_ec')})/({d('rc_deb')}-{d('rc_ec')}))")
    M.row("rc_e", "Recovery da AMERE2", "%", d=lambda: f"=MIN(1,({d('rc_ec')}+{d('rc_es')})/{d('rc_eb')})", dfmt=PCT, style="key")
    M.row("rc_f", "Recovery de AMERF2 e AMERG2", "%", d=lambda: f"=IFERROR(MIN(1,MAX(0,{d('rc_pool')}-{d('rc_es')})/({d('rc_deb')}-{d('rc_eb')})),0)", dfmt=PCT, style="bold")
    M.row("rc_ab", "Sensibilidade: recovery da AMERE2 com prioridade absoluta sobre F e G", "%",
          d=lambda: f"=MIN(1,({d('rc_ec')}+MIN({d('rc_eb')}-{d('rc_ec')},{d('rc_pool')}))/{d('rc_eb')})", dfmt=PCT, style="grey")
    M.row("rc_pp", "Sensibilidade: recovery da AMERE2 se fornecedores não concorrem (pari passu entre as séries)", "%",
          d=lambda: f"=MIN(1,({d('rc_ec')}+{d('rc_res')}*({d('rc_eb')}-{d('rc_ec')})/({d('rc_deb')}-{d('rc_ec')}))/{d('rc_eb')})", dfmt=PCT, style="grey")
    M.note("Escritura 4.15.2: a prioridade das séries prioritárias vale sobre o produto da excussão das ações das SPEs (Uni.Co e HNT) e no cash sweep e no resgate "
           "facultativo (6.2.1). Fora disso, num default, a AMERE2 concorre pro rata com as séries simples e com os demais quirografários.")
    M.blank()

    # =========================================================================================== 7. PRECIFICAÇÃO
    M.sec("7. Precificação da AMERE2 no secundário (por R$ 100 de saldo devedor em dez/26)")
    M.row("t_buy", "Data de compra", "data", d=date(2026, 12, 1), dfmt=DT, din=True)
    M.row("t_px", "Preço de compra (% do PU par) | preencher com o PU indicativo da ANBIMA", "%", d=0.90, dfmt=PCT, din=True)
    M.row("t_target", "TIR-alvo", "% a.a.", d=0.20, dfmt=PCT, din=True)
    M.row("t_base", "Base", "R$", d=100, din=True)
    M.row("t_k", "Fator: base / saldo da AMERE2 em dez/26", "x", d=lambda: f"={d('t_base')}/{x('e_eop', 2026)}", dfmt="0.0000")
    TC = ["4T26"] + P
    M.row("t_date", "Data do fluxo (no ano do vencimento: 26/07)", "data",
          vals=on(TC, lambda c: f"={d('t_buy')}" if c == "4T26" else (f"=DATE({c},7,26)" if c == 2028 else f"=DATE({c},12,31)")), fmt=DT, style="bold")
    M.row("t_dc", "Inadimplência acumulada (1 a partir do primeiro ano com juros ou principal não pagos)", "#",
          vals=lambda c: ("=0" if c == 2026 else (f"=IF(OR({xp('t_dc', c)}=1,{x('e_unp', c)}+{x('e_iunp', c)}>0.5),1,0)" if c in P else None)), fmt="0", style="grey")
    M.row("t_bal", "Saldo do papel (pro rata da série; zera após a recuperação)", "R$",
          vals=lambda c: (f"={d('t_base')}" if c in ("4T26", 2026) else (f"=IF({xp('t_dc', c)}=1,0,{x('e_eop', c)}*{d('t_k')})" if c in P else None)), fmt=NUM2)
    M.row("t_int", "Juros pagos", "R$", vals=on(P, lambda c: f"=(1-{xp('t_dc', c)})*({x('e_int', c)}-{x('e_iunp', c)})*{d('t_k')}"), fmt=NUM2)
    M.row("t_pr", "Principal pago (sweep e vencimento)", "R$",
          vals=on(P, lambda c: f"=-(1-{xp('t_dc', c)})*({x('e_sw', c)}+{x('e_due', c)}+{x('e_unp', c)})*{d('t_k')}"), fmt=NUM2)
    M.row("t_rec", "Recuperação no ano seguinte ao default (recovery da seção 6 sobre o saldo com juros capitalizados; default em 2031 recebe em 2031)", "R$",
          vals=on(P, lambda c: f"=IF(AND({xp('t_dc', c)}=1,{xp('t_bal', c)}>0),{xp('t_bal', c)}*{d('rc_e')},0)"
                  + (f"+IF(AND({x('t_dc', c)}=1,{xp('t_dc', c)}=0),{x('t_bal', c)}*{d('rc_e')},0)" if c == 2031 else "")), fmt=NUM2)
    M.row("t_cf", "Fluxo do investidor", "R$", vals=on(TC, lambda c: f"=-{d('t_px')}*{d('t_base')}" if c == "4T26" else f"={x('t_int', c)}+{x('t_pr', c)}+{x('t_rec', c)}"),
          fmt=NUM2, style="key")
    M.row("t_cfx", "Fluxo sem a compra (para o preço máximo)", "R$", vals=on(TC, lambda c: "=0" if c == "4T26" else f"={x('t_cf', c)}"), fmt=NUM2, style="grey")
    M.row("t_irr", "TIR ao preço de compra", "% a.a.", d=lambda: f"=XIRR({rng('t_cf', '4T26', 2031)},{rng('t_date', '4T26', 2031)})", dfmt=PCT, style="key")
    M.row("t_spr", "Spread equivalente sobre o CDI", "% a.a.", d=lambda: f"=(1+{d('t_irr')})/(1+AVERAGE({rng('cdi', 2027, 2028)}))-1", dfmt=PCT)
    M.row("t_pmax", "Preço máximo para a TIR-alvo (% do PU par)", "%", d=lambda: f"=XNPV({d('t_target')},{rng('t_cfx', '4T26', 2031)},{rng('t_date', '4T26', 2031)})/{d('t_base')}",
          dfmt=PCT, style="bold")
    M.note("Fluxos anuais (juros trimestrais somados no fim do ano). Juros ou principal não pagos = default: o investidor recebe o recovery sobre o saldo no ano seguinte.")
    M.note("Compra em dez/26 com o cupom do 4T26 já pago (ex-juros): os juros de 2027 incidem sobre o saldo de dez/26.")
    M.blank()
    M.sec("8. Cenários (rodados pelo script)")
    heads = ["Recovery AMERE2", "TIR AMERE2", "Preço máximo", "Principal não pago", "EBITDA aj. ex-IFRS 16 2028E"]
    M.row("sn_h", "Cenário", "", vals=dict(zip(KEYS[:5], heads)), fmt="@", style="bold")
    for i, nm in enumerate(SCEN):
        snap = snapshots[i] if snapshots else [None] * 5
        M.row(f"sn{i + 1}", nm, "", vals=dict(zip(KEYS[:5], snap)), fmt=lambda c: PCT if c in (2021, 2022, 2023) else NUM)
    M.build()

    ws["B2"] = "Americanas (AMER3) | Modelo integrado: companhia → 22ª emissão de debêntures → recovery → AMERE2 no secundário"
    ws["B2"].font = FTITLE
    ws["B3"] = ("R$ milhões | histórico anual 2021-24, trimestral 2025-26 | contábil: CVM (entrega mais recente) · gerencial: releases | "
                "azul = premissa · verde = dado (aba Dados) · preto = fórmula")
    ws["B3"].font = FI
    for k in KEYS:
        c = ws[f"{COL[k]}5"]
        c.value, c.font, c.fill, c.alignment = LBL[k], FB, FILL_SUB, Alignment(horizontal="right")
        c2 = ws[f"{COL[k]}6"]
        c2.value, c2.number_format, c2.font, c2.border = ENDD[k], "mmm/yy", FG, Border(bottom=thin)
        ws.column_dimensions[COL[k]].width = 10.5
    ws["B5"], ws["D5"] = "Período", "Premissa"
    for cc in ("B5", "C5", "D5"):
        ws[cc].font, ws[cc].fill = FB, FILL_SUB
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 82
    ws.column_dimensions["C"].width = 9
    ws.column_dimensions["D"].width = 12
    ws.freeze_panes = "E7"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    return wb, M


def read(path, M):
    ws = load_workbook(path, data_only=True)["Modelo"]
    g = lambda k: ws[f"D{M(k)}"].value
    return [g("rc_e"), g("t_irr"), g("t_pmax"), g("dv_unp"), ws[f"{COL[2028]}{M('eaj16')}"].value], g("r_chk")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--no-scenarios", action="store_true")
    a = ap.parse_args()
    snaps = None
    if not a.no_scenarios and shutil.which("soffice"):
        snaps, tmp = [], tempfile.mkdtemp()
        for s in (1, 2, 3):
            wb, M = build(scenario=s)
            pth = os.path.join(tmp, f"s{s}.xlsx")
            wb.save(pth)
            od = os.path.join(tmp, f"o{s}")
            os.makedirs(od, exist_ok=True)
            vals, chk = read(recalc(pth, od), M)
            snaps.append(vals)
            print(f"cenário {s}: {vals} checks={chk}")
        shutil.rmtree(tmp, ignore_errors=True)
    wb, M = build(scenario=2, snapshots=snaps)
    os.makedirs(os.path.dirname(a.out), exist_ok=True)
    wb.save(a.out)
    print("ok", a.out)
