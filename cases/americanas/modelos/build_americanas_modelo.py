"""Vision Brazil - Americanas: modelo integrado de três demonstrações -> 22ª emissão -> recovery -> AMERE2 no secundário.

Aba "Modelo", linear e vertical. Colunas: 2021A-2024A anuais · 1T25-4T25 e 2025A · 1T26-3T26 realizados, 4T26E e 2026E · 2027E-2031E.
Fontes (roteiro rev. 2; em conflito vale o documento mais recente):
  - DRE e breakdown de receitas e custos: releases de resultados (resumo financeiro, receita por segmento, GMV, receita bruta por canal,
    ajustes do EBITDA, arrendamentos, extemporâneos). 2021 do release 2022 (reapresentado), 2022 do release 2023, 2023 do release 2024,
    2024-25 do release 2025 (HNT e Uni.Co descontinuadas), trimestres dos releases de 2026. Lucro conciliado com a CVM.
  - Balanço e fluxo de caixa: dados abertos da CVM (DFP/ITR), usando para cada data só a entrega mais recente (os códigos das contas mudam
    entre entregas). Fluxo de caixa trimestral = diferença dos acumulados.
Projeção (4T26E em diante) na visão gerencial pré-IFRS 16: arrendamentos pagos dentro do EBITDA ajustado ex-IFRS 16; direito de uso e
passivo de arrendamento constantes (renovações = amortização). Premissas Vision em azul.

Uso: python3 build_americanas_modelo.py [--out saida.xlsx] [--no-scenarios]
"""
import argparse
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
from vision_xlsx import (DT, F, FB, FG, FGREEN, FI, FILL_SUB, FTITLE, MULT, MULT2, NUM, NUM1, NUM2, PCT, PCT2,  # noqa: E402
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
PROJ = ["4T26"] + P                                 # colunas projetadas com fluxo próprio (2026E = soma dos trimestres ou saldo de dez/26)
COL = {k: CL(5 + i) for i, k in enumerate(KEYS)}
LBL = {k: (f"{k}A" if isinstance(k, int) and k <= 2025 else (f"{k}E" if isinstance(k, int) or k == "4T26" else k)) for k in KEYS}
ENDD = {2021: date(2021, 12, 31), 2022: date(2022, 12, 31), 2023: date(2023, 12, 31), 2024: date(2024, 12, 31),
        "1T25": date(2025, 3, 31), "2T25": date(2025, 6, 30), "3T25": date(2025, 9, 30), "4T25": date(2025, 12, 31), 2025: date(2025, 12, 31),
        "1T26": date(2026, 3, 31), "2T26": date(2026, 6, 30), "3T26": date(2026, 9, 30), "4T26": date(2026, 12, 31), 2026: date(2026, 12, 31),
        **{y: date(y, 12, 31) for y in P}}
PREV = {2022: 2021, 2023: 2022, 2024: 2023, "1T25": 2024, "2T25": "1T25", "3T25": "2T25", "4T25": "3T25", 2025: 2024,
        "1T26": 2025, "2T26": "1T26", "3T26": "2T26", "4T26": "3T26", 2026: 2025, 2027: 2026, **{y: y - 1 for y in P[1:]}}
YOY = {"1T26": "1T25", "2T26": "2T25", "3T26": "3T25", "4T26": "4T25", **{y: y - 1 for y in [2022, 2023, 2024, 2025, 2026] + P}}
QINI = {"1T": ("01-01", "03-31"), "2T": ("04-01", "06-30"), "3T": ("07-01", "09-30")}
YTD = {"1T": "03-31", "2T": "06-30", "3T": "09-30", "4T": "12-31"}

IPCA = {2026: 0.045, 2027: 0.040, 2028: 0.038, 2029: 0.035, 2030: 0.035, 2031: 0.035}
CDI = {2026: 0.149, 2027: 0.135, 2028: 0.122, 2029: 0.115, 2030: 0.110, 2031: 0.105}
SCEN = ["Pessimista", "Base", "Otimista"]


# ----------------------------------------------------------------------------------------------- fontes
class CVM:
    """DFP/ITR consolidados. Para cada (demonstração, início, fim) usa só a entrega mais recente (vale o documento mais recente)."""

    def __init__(self):
        rows = list(csv.DictReader(open(CVM_CSV, encoding="utf-8")))
        last = {}
        for r in rows:
            k = (r["demonstracao"], r["dt_ini"], r["dt_fim"])
            if k not in last or r["fonte"].split()[-1] > last[k].split()[-1]:
                last[k] = r["fonte"]
        self.d, self.desc = {}, {}
        for r in rows:
            if r["fonte"] == last[(r["demonstracao"], r["dt_ini"], r["dt_fim"])]:
                k = (r["demonstracao"], r["dt_ini"], r["dt_fim"], r["cd_conta"])
                self.d[k] = float(r["valor_rs_mil"]) / 1000.0
                self.desc[k] = r["ds_conta"].lower()

    @staticmethod
    def end(p):
        return f"{p}-12-31" if isinstance(p, int) else f"20{p[2:]}-{YTD[p[:2]]}"

    def _sum(self, demo, ini, fim, codes=(), prefixes=(), depth=None, anyp=(), excl=()):
        tot, found = 0.0, False
        for (dm, i, f, cd), v in self.d.items():
            if dm != demo or i != ini or f != fim:
                continue
            if cd in codes:
                tot, found = tot + v, True
            elif prefixes and any(cd.startswith(px + ".") for px in prefixes) and (depth is None or cd.count(".") == depth):
                ds = self.desc[(dm, i, f, cd)]
                if (not anyp or any(a in ds for a in anyp)) and not any(e in ds for e in excl):
                    tot, found = tot + v, True
        return tot if found else None

    def bp(self, demo, p, **kw):
        return self._sum(demo, "", p if isinstance(p, str) and "-" in p else self.end(p), **kw)

    def dre(self, codes, p):
        if isinstance(p, int):
            return self._sum("DRE_con", f"{p}-01-01", f"{p}-12-31", codes)
        if p == "4T25":
            a, b = self._sum("DRE_con", "2025-01-01", "2025-12-31", codes), self._sum("DRE_con", "2025-01-01", "2025-09-30", codes)
            return None if a is None or b is None else a - b
        y = "20" + p[2:]
        return self._sum("DRE_con", f"{y}-{QINI[p[:2]][0]}", f"{y}-{QINI[p[:2]][1]}", codes)

    def dfc(self, p, **kw):
        """Fluxo do período; trimestres pela diferença dos acumulados."""
        g = lambda y, m: self._sum("DFC_MI_con", f"{y}-01-01", f"{y}-{m}", **kw)
        if isinstance(p, int):
            return g(p, "12-31")
        q, y = p[:2], "20" + p[2:]
        cur = g(y, YTD[q])
        if cur is None or q == "1T":
            return cur
        prv = g(y, YTD[{"2T": "1T", "3T": "2T", "4T": "3T"}[q]])
        return (cur - prv) if prv is not None else None


def load_rel():
    """Releases em ordem de publicação: o mais recente sobrescreve."""
    R = {}
    for r in csv.DictReader(open(REL_CSV, encoding="utf-8")):
        R[(r["periodo"], r["item"])] = (float(r["valor_rs_mm"]), r["fonte"], r["pagina"])
    return R


# ----------------------------------------------------------------------------------------------- aba Dados
def build_data(wb, cvm, R):
    ws = wb.create_sheet("Dados")
    ws["B2"] = "Dados | releases (DRE e breakdown de receitas e custos) e CVM (balanço e fluxo de caixa), nos períodos do modelo"
    ws["B2"].font = FTITLE
    ws["B3"] = ("Releases: o mais recente prevalece (2021 do release 2022, 2022 do release 2023, 2023 do release 2024, 2024-25 do release 2025). "
                "CVM: entrega mais recente de cada data; 4T25 = 2025 − 9M25; fluxo de caixa trimestral = diferença dos acumulados.")
    ws["B3"].font = FI
    hk = HIST
    for j, h in enumerate(["Chave", "Item", "Fonte"] + [LBL[k] for k in hk] + ["Origem (release e página)"]):
        c = ws.cell(5, 2 + j, h)
        c.font, c.fill, c.border = FB, FILL_SUB, Border(bottom=thin)
    dcol = {k: CL(5 + i) for i, k in enumerate(hk)}
    A, Pp = "BPA_con", "BPP_con"
    s = lambda *vals: None if all(v is None for v in vals) else sum(v or 0 for v in vals)

    def dcx(p):
        cur = cvm.bp(A, p, codes=("1.01.01",))
        prv = cvm.bp(A, "2020-12-31", codes=("1.01.01",)) if p == 2021 else cvm.bp(A, PREV[p], codes=("1.01.01",))
        return None if cur is None or prv is None else cur - prv

    rel = [("Releases | DRE (resumo financeiro)", None),
           ("rl", "Receita líquida"), ("lb", "Lucro bruto"), ("sga", "SG&A sem D&A"), ("oth", "Outras receitas (despesas) operacionais"),
           ("ebitda", "EBITDA"), ("da", "Depreciação e amortização"), ("rf", "Resultado financeiro"), ("ir", "IR/CS"),
           ("disc", "Operações descontinuadas"), ("ll", "Lucro (prejuízo) do período"), ("rj", "Despesas da RJ e investigação"),
           ("aj", "Outros ajustes do EBITDA (haircuts, impairment, contingências, autorregularização, stock options)"), ("eaj", "EBITDA ajustado"),
           ("arr", "Pagamento de arrendamentos"), ("eaj_x16", "EBITDA ajustado ex-IFRS 16"), ("ext", "Eventos extemporâneos"),
           ("Releases | receita", None),
           ("rl_hnt", "Receita líquida HNT (consolidada até 2023)"), ("rl_uni", "Receita líquida Uni.Co (consolidada até 2023)"),
           ("rl_fis", "Receita líquida varejo físico (2021-22)"), ("rl_dig", "Receita líquida varejo digital (2021-22)"),
           ("gmv", "GMV"), ("gmv_fis", "GMV físico"), ("gmv_dig", "GMV digital"), ("gmv_out", "GMV outros"),
           ("rb", "Receita bruta"), ("rb_fis", "Receita bruta físico"), ("rb_o2o", "Receita bruta O2O"), ("rb_3p", "Receita bruta 3P"),
           ("rb_out", "Receita bruta outros"),
           ("Releases | estrutura de capital", None),
           ("rec_cartao", "Recebíveis de cartão"), ("pass_rj_vp", "Passivos remanescentes do PRJ (valor presente)")]
    cv = [("CVM | DRE (conciliação)", None),
          ("c_rl", "Receita líquida (CVM)", lambda p: cvm.dre(["3.01"], p)), ("c_ll", "Lucro (prejuízo) do período (CVM)", lambda p: cvm.dre(["3.11"], p)),
          ("CVM | balanço", None),
          ("cx", "Caixa e equivalentes", lambda p: cvm.bp(A, p, codes=("1.01.01",))),
          ("tvm", "Aplicações financeiras", lambda p: cvm.bp(A, p, codes=("1.01.02",))),
          ("rec", "Contas a receber", lambda p: cvm.bp(A, p, codes=("1.01.03",))), ("est", "Estoques", lambda p: cvm.bp(A, p, codes=("1.01.04",))),
          ("trec", "Tributos a recuperar (CP + LP, inclui IR diferido)",
           lambda p: s(cvm.bp(A, p, codes=("1.01.06", "1.02.01.07")), cvm.bp(A, p, prefixes=("1.02.01.10",), depth=4, anyp=("tributos a recuperar", "impostos a recuperar", "imposto de renda")))),
          ("held", "Ativos mantidos para venda e contas a receber por venda de ativos",
           lambda p: s(cvm.bp(A, p, codes=("1.01.08.02",)), cvm.bp(A, p, prefixes=("1.01.08.03", "1.02.01.10"), depth=4, anyp=("alienação de ativos",)))),
          ("dep", "Depósitos judiciais", lambda p: cvm.bp(A, p, prefixes=("1.02.01.10", "1.01.08.03"), depth=4, anyp=("depósitos judiciais",))),
          ("imob", "Imobilizado (inclui direito de uso), intangível e investimentos", lambda p: cvm.bp(A, p, codes=("1.02.02", "1.02.03", "1.02.04"))),
          ("at", "Ativo total", lambda p: cvm.bp(A, p, codes=("1",))),
          ("forn", "Fornecedores (CP + LP)", lambda p: s(cvm.bp(Pp, p, codes=("2.01.02",)), cvm.bp(Pp, p, prefixes=("2.02.02.02",), depth=4, anyp=("fornecedores",)))),
          ("rs", "Risco sacado", lambda p: cvm.bp(Pp, p, prefixes=("2.01.05.02",), depth=4, anyp=("risco sacado",))),
          ("emp", "Empréstimos, financiamentos e debêntures (CP + LP)", lambda p: cvm.bp(Pp, p, codes=("2.01.04", "2.02.01"))),
          ("arrp", "Passivo de arrendamento (CP + LP)", lambda p: cvm.bp(Pp, p, prefixes=("2.01.05.02", "2.02.02.02"), depth=4, anyp=("arrendamento",))),
          ("fisc", "Obrigações fiscais e tributos parcelados (CP + LP)",
           lambda p: s(cvm.bp(Pp, p, codes=("2.01.03",)), cvm.bp(Pp, p, prefixes=("2.02.02.02",), depth=4, anyp=("tributos a recolher",)))),
          ("prov", "Provisões (fiscais, trabalhistas, cíveis)", lambda p: cvm.bp(Pp, p, codes=("2.01.06", "2.02.04"))),
          ("pdisc", "Passivos de operações descontinuadas", lambda p: cvm.bp(Pp, p, codes=("2.01.07", "2.02.05"))),
          ("pl", "Patrimônio líquido", lambda p: cvm.bp(Pp, p, codes=("2.03",))), ("pt", "Passivo total + PL", lambda p: cvm.bp(Pp, p, codes=("2",))),
          ("CVM | fluxo de caixa", None),
          ("cfo_g", "Caixa gerado nas operações (antes do capital de giro)", lambda p: cvm.dfc(p, codes=("6.01.01",))),
          ("cfo_w", "Variações nos ativos e passivos", lambda p: cvm.dfc(p, codes=("6.01.02",))),
          ("cfo", "Caixa das atividades operacionais", lambda p: cvm.dfc(p, codes=("6.01",))),
          ("capex", "Aquisição de imobilizado e intangível",
           lambda p: cvm.dfc(p, prefixes=("6.02",), depth=2, anyp=("imobilizado", "intangível"), excl=("venda", "alienação", "descontinuad"))),
          ("f_tvm", "Aplicações financeiras (TVM e FIDC)",
           lambda p: cvm.dfc(p, prefixes=("6.02",), depth=2, anyp=("títulos e valores", "aplicações financeiras", "fidc"), excl=("descontinuad",))),
          ("f_sale", "Venda de ativos e controladas",
           lambda p: cvm.dfc(p, prefixes=("6.02",), depth=2, anyp=("alienação", "venda de controladas", "venda de ativos"), excl=("descontinuad",))),
          ("cfi", "Caixa das atividades de investimento", lambda p: cvm.dfc(p, codes=("6.02",))),
          ("f_capt", "Captações de dívida", lambda p: cvm.dfc(p, prefixes=("6.03",), depth=2, anyp=("captaç",))),
          ("f_liq", "Pagamentos e amortizações de dívida", lambda p: cvm.dfc(p, prefixes=("6.03",), depth=2, anyp=("liquidaç", "amortização"), excl=("arrendamento",))),
          ("f_arr", "Pagamento de arrendamentos", lambda p: cvm.dfc(p, prefixes=("6.03",), depth=2, anyp=("arrendamento",))),
          ("f_cap", "Aumento de capital", lambda p: cvm.dfc(p, prefixes=("6.03",), depth=2, anyp=("aumento de capital",))),
          ("cff", "Caixa das atividades de financiamento", lambda p: cvm.dfc(p, codes=("6.03",))),
          ("f_fx", "Variação cambial sobre o caixa", lambda p: cvm.dfc(p, codes=("6.04",))),
          ("dcx", "Aumento (redução) de caixa e equivalentes (DFC)", lambda p: cvm.dfc(p, codes=("6.05",))),
          ("dcx_bp", "Variação do caixa e equivalentes no balanço", dcx)]
    pos, r = {}, 6
    for it in rel + cv:
        if it[1] is None:
            c = ws.cell(r, 2, it[0])
            c.font, c.fill = FB, FILL_SUB
            r += 1
            continue
        key, lab = it[0], it[1]
        is_rel = len(it) == 2
        ws.cell(r, 2, key).font = FG
        ws.cell(r, 3, lab).font = F
        ws.cell(r, 4, "Release" if is_rel else "CVM").font = FG
        for k in hk:
            v = R.get((str(k), key), (None,))[0] if is_rel else it[2](k)
            if v is not None:
                c = ws[f"{dcol[k]}{r}"]
                c.value, c.number_format, c.font = round(v, 2), NUM, FGREEN
        if is_rel:
            orig = []
            for k in hk:
                if (str(k), key) in R:
                    o = R[(str(k), key)][1].split(" (")[0] + " " + R[(str(k), key)][2].split(" ")[0]
                    if o not in orig:
                        orig.append(o)
            ws.cell(r, 5 + len(hk), " | ".join(orig)).font = FG
        pos[key] = r
        r += 1
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 9
    ws.column_dimensions["C"].width = 60
    ws.column_dimensions["D"].width = 8
    for k in hk:
        ws.column_dimensions[dcol[k]].width = 9.5
    ws.column_dimensions[CL(5 + len(hk))].width = 70
    ws.freeze_panes = "E6"
    ws.sheet_view.showGridLines = False

    wc = wb.create_sheet("Conflitos")
    wc["B2"] = "Conflitos entre fontes (resolvidos pelo documento mais recente)"
    wc["B2"].font = FTITLE
    wc["B3"] = ("CVM: divergências entre entregas (reapresentações da fraude em 2021-22; HNT e Uni.Co descontinuadas em 2024-25). "
                "Releases: versões diferentes do mesmo período (vale o release mais recente).")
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
    dz = lambda key, c: f"N({D(key, c)})"
    dv = lambda key: (lambda c: f'=IF(ISNUMBER({D(key, c)}),{D(key, c)},"")' if c in HIST else None)
    s26 = lambda k: f"=SUM({COL['1T26']}{M(k)}:{COL['4T26']}{M(k)})"
    Y26 = lambda c: c == 2026

    # =========================================================================================== RESUMO
    M.sec("Resumo | cenário ativo")
    M.row("r_scn", "Cenário ativo", "", d=lambda: f'=CHOOSE({d("scn")},"Pessimista","Base","Otimista")', dfmt="@", style="bold")
    M.row("r_x16", "EBITDA ajustado ex-IFRS 16 | 2025A · 2026E · 2028E", "R$ mm",
          d=lambda: f'=TEXT({x("eaj16", 2025)},"#,##0")&" · "&TEXT({x("eaj16", 2026)},"#,##0")&" · "&TEXT({x("eaj16", 2028)},"#,##0")', dfmt="@")
    M.row("r_liq", "Liquidez em dez/26E: caixa + aplicações + recebíveis de cartão", "R$ mm", d=lambda: f"={x('b_cash', 2026)}+{d('rcc')}")
    M.row("r_unp", "Principal das debêntures não pago no horizonte", "R$ mm", d=lambda: f"={d('dv_unp')}", style="bold")
    M.row("r_gap", "Capital necessário para pagar juros e principal em dia até o vencimento da AMERE2 (2027E-28E) com liquidez mínima", "R$ mm",
          d=lambda: f"=MAX(0,{d('minc')}-{d('rcc')}-({x('b_cash', 2026)}+SUM({rng('fcfu', 2027, 2028)})-SUM({rng('intd', 2027, 2028)})"
                    + "".join(f"+SUM({rng(k, 2027, 2028)})" for k in ("e_sw", "f_sw", "g_sw", "e_due", "f_due", "g_due", "nc_due", "draw", "p_eq")) + "))",
          style="bold")
    M.row("r_rec", "Recovery da AMERE2 em caso de inadimplência", "%", d=lambda: f"={d('rc_e')}", dfmt=PCT)
    M.row("r_irr", "TIR da AMERE2 ao preço de compra", "% a.a.", d=lambda: f"={d('t_irr')}", dfmt=PCT, style="bold")
    M.row("r_pmax", "Preço máximo da AMERE2 para a TIR-alvo (% do PU par)", "%", d=lambda: f"={d('t_pmax')}", dfmt=PCT, style="bold")
    M.row("r_chk", "Checks: balanço + conciliação release × CVM (deve ser zero)", "R$ mm",
          d=lambda: f"=SUMPRODUCT(ABS({rng('b_chk', 2021, 2031)}))+SUMPRODUCT(ABS({rng('h_chk', 2021, '3T26')}))", dfmt=NUM1, style="bold")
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

    # =========================================================================================== 2. DRE
    M.sec("2. DRE gerencial (releases) | histórico IFRS 16; projeção pré-IFRS 16")
    M.sub("2.1 Receita (releases)")
    M.row("gmv", "GMV", "R$ mm", vals=dv("gmv"), vfont=FGREEN, style="bold")
    for k, lab in (("gmv_fis", "   GMV físico"), ("gmv_dig", "   GMV digital"), ("gmv_out", "   GMV outros")):
        M.row(k, lab, "R$ mm", vals=dv(k), vfont=FGREEN)
    M.row("rb", "Receita bruta (abertura por canal a partir de 2025)", "R$ mm", vals=dv("rb"), vfont=FGREEN, style="bold")
    for k, lab in (("rb_fis", "   Físico"), ("rb_o2o", "   O2O"), ("rb_3p", "   3P"), ("rb_out", "   Outros")):
        M.row(k, lab, "R$ mm", vals=dv(k), vfont=FGREEN)
    gr = lambda c: f"(1+{d('g4t')})" if c == "4T26" else f"(1+{x('ipca', c)})*(1+{d('s_g')})"
    M.row("rl", "Receita líquida", "R$ mm",
          vals=lambda c: (f"={D('rl', c)}" if c in HIST else (f"={x('rl', '4T25')}*{gr(c)}" if c == "4T26" else (s26("rl") if Y26(c) else f"={xp('rl', c)}*{gr(c)}"))),
          style="bold", vfont=lambda c: FGREEN if c in HIST else FB)
    M.row("rl_hnt", "   HNT (consolidada até 2023; em 2024 fora da receita reapresentada)", "R$ mm", vals=dv("rl_hnt"), vfont=FGREEN)
    M.row("rl_uni", "   Uni.Co (consolidada até 2023; em 2024 fora da receita reapresentada)", "R$ mm", vals=dv("rl_uni"), vfont=FGREEN)
    M.row("rl_var", "   Varejo (físico + digital + AME, com eliminações): perímetro comparável", "R$ mm",
          vals=lambda c: (f"={x('rl', c)}-N({x('rl_hnt', c)})-N({x('rl_uni', c)})" if c in (2021, 2022, 2023) else f"={x('rl', c)}"), style="bold")
    M.row("rl_fis", "      varejo físico (2021-22, antes das eliminações)", "R$ mm", vals=dv("rl_fis"), vfont=FGREEN)
    M.row("rl_dig", "      varejo digital (2021-22, antes das eliminações)", "R$ mm", vals=dv("rl_dig"), vfont=FGREEN)
    M.row("rl_g", "% crescimento do varejo comparável (contra o mesmo período do ano anterior)", "%",
          vals=lambda c: f"={x('rl_var', c)}/{x('rl_var', YOY[c])}-1" if c in YOY else None, fmt=PCT, style="grey")
    M.row("g4t", "Crescimento da receita no 4T26E contra o 4T25 = crescimento do 9M26 contra o 9M25", "%",
          d=lambda: f"=SUM({rng('rl', '1T26', '3T26')})/SUM({rng('rl', '1T25', '3T25')})-1", dfmt=PCT, din=True)
    M.note("2024: o release 2025 reapresenta a receita sem HNT e Uni.Co (R$ 12.452 mi; o release 2024 trazia R$ 14.349 mi consolidados, varejo R$ 12.317 mi).")
    M.sub("2.2 Custos, despesas e EBITDA (releases)")
    M.row("cmv", "Custo das mercadorias e serviços vendidos", "R$ mm", vals=lambda c: f"={x('lb', c)}-{x('rl', c)}")
    M.row("lb", "Lucro bruto", "R$ mm",
          vals=lambda c: (f"={D('lb', c)}" if c in HIST else (f"={x('rl', c)}*{x('mb', c)}" if not Y26(c) else s26("lb"))), style="bold",
          vfont=lambda c: FGREEN if c in HIST else FB)
    M.row("mb", "Margem bruta", "%",
          vals=lambda c: (f"={x('lb', c)}/{x('rl', c)}" if c in HIST + [2026] else
                          (f"={x('lb', '4T25')}/{x('rl', '4T25')}+{d('dmb4')}" if c == "4T26" else f"={xp('mb', c)}+IF({c}<=2029,{d('s_mb')},0)")),
          fmt=PCT, style="grey")
    M.row("dmb4", "Variação da margem bruta no 4T26E = variação do 9M26 contra o 9M25", "p.p.",
          d=lambda: f"=SUM({rng('lb', '1T26', '3T26')})/SUM({rng('rl', '1T26', '3T26')})-SUM({rng('lb', '1T25', '3T25')})/SUM({rng('rl', '1T25', '3T25')})",
          dfmt=PCT2, din=True)
    M.row("sga", "SG&A sem D&A (vendas + gerais e administrativas)", "R$ mm",
          vals=lambda c: (f"={D('sga', c)}" if c in HIST else (f"={x('rl', c)}*{x('sgap', c)}" if not Y26(c) else s26("sga"))), vfont=g)
    M.row("sgap", "SG&A sem D&A / receita líquida", "%",
          vals=lambda c: (f"={x('sga', c)}/{x('rl', c)}" if c in HIST + [2026] else
                          (f"={x('sga', '4T25')}/{x('rl', '4T25')}+{d('dsga4')}" if c == "4T26" else f"={xp('sgap', c)}+IF({c}<=2029,{d('s_sga')},0)")),
          fmt=PCT, style="grey")
    M.row("dsga4", "Variação do SG&A / receita no 4T26E = variação do 9M26 contra o 9M25", "p.p.",
          d=lambda: f"=SUM({rng('sga', '1T26', '3T26')})/SUM({rng('rl', '1T26', '3T26')})-SUM({rng('sga', '1T25', '3T25')})/SUM({rng('rl', '1T25', '3T25')})",
          dfmt=PCT2, din=True)
    M.row("oth", "Outras receitas (despesas) operacionais (inclui extemporâneos, haircuts e impairment)", "R$ mm",
          vals=lambda c: (f"={D('oth', c)}" if c in HIST else ("=0" if not Y26(c) else s26("oth"))), vfont=g)
    M.row("ebitda", "EBITDA (IFRS 16)", "R$ mm", vals=lambda c: f"={x('lb', c)}+{x('sga', c)}+{x('oth', c)}", style="bold")
    M.row("rj", "(+) Despesas da RJ e investigação", "R$ mm",
          vals=lambda c: (f"={dz('rj', c)}" if c in HIST else (f"={x('rj', '3T26')}" if c == "4T26" else (s26("rj") if Y26(c) else "=0"))), vfont=g)
    M.row("ajo", "(+) Outros ajustes do EBITDA (haircuts, impairment, contingências, autorregularização, stock options)", "R$ mm",
          vals=lambda c: (f"={dz('aj', c)}" if c in HIST else ("=0" if not Y26(c) else s26("ajo"))), vfont=g)
    M.row("eaj", "EBITDA ajustado", "R$ mm", vals=lambda c: f"={x('ebitda', c)}+{x('rj', c)}+{x('ajo', c)}", style="bold")
    M.row("arr", "(-) Pagamento de arrendamentos (principal + juros)", "R$ mm",
          vals=lambda c: (f"={D('arr', c)}" if c in HIST else (f"={x('arr', '3T26')}" if c == "4T26" else (s26("arr") if Y26(c) else f"={xp('arr', c)}*(1+{x('ipca', c)})"))),
          vfont=g)
    M.row("eaj16", "EBITDA ajustado ex-IFRS 16", "R$ mm", vals=lambda c: f"={x('eaj', c)}+{x('arr', c)}", style="key")
    M.row("ext", "(-) Eventos extemporâneos (créditos tributários e depósitos judiciais de anos anteriores)", "R$ mm",
          vals=lambda c: {"1T25": f"=-{d('ext1')}", "2T25": f"=-({d('ext6')}-{d('ext1')})", "3T25": f"={D('ext', '3T25')}", "3T26": f"={D('ext', '3T26')}",
                          "2T26": f"=-{d('ext26')}", 2024: f"={D('ext', 2024)}", 2025: f"=SUM({rng('ext', '1T25', '4T25')})", 2026: s26("ext")}.get(
              c, "=0" if c in ("4T25", "1T26", "4T26") or c in P else None),
          vfont=lambda c: FGREEN if c in ("3T25", "3T26", 2024) else F)
    M.row("ext1", "Extemporâneos do 1T25 (ponte do release do 1T26)", "R$ mm", d=59, din=True)
    M.row("ext6", "Extemporâneos do 1S25 (9M25 R$ 850 mi − 3T25 R$ 474 mi)", "R$ mm", d=376, din=True)
    M.row("ext26", "Extemporâneos do 1S26 (9M26 R$ 61 mi − 3T26 R$ 16 mi; 1T26 assumido zero)", "R$ mm", d=45, din=True)
    M.row("resop", "Resultado operacional recorrente (EBITDA ajustado ex-IFRS 16 sem extemporâneos)", "R$ mm",
          vals=lambda c: f"={x('eaj16', c)}+{x('ext', c)}", style="bold")
    M.note("Extemporâneos: 2024 = VPC + ICMS (release 2025, p. 10); 4T25 sem divulgação (zero); 2021-23 não segregados.")
    M.sub("2.3 Do EBITDA ao lucro")
    M.row("da", "(-) Depreciação e amortização (histórico com direito de uso; projeção = capex)", "R$ mm",
          vals=lambda c: (f"={D('da', c)}" if c in HIST else (s26("da") if Y26(c) else f"=-{x('capex', c)}")), vfont=g)
    M.row("ebit", "EBIT (projeção: EBITDA − arrendamentos pagos − D&A sem direito de uso)", "R$ mm",
          vals=lambda c: (f"={x('ebitda', c)}+{x('da', c)}" if c in HIST else (s26("ebit") if Y26(c) else f"={x('ebitda', c)}+{x('arr', c)}+{x('da', c)}")),
          style="bold")
    M.row("rf", "Resultado financeiro", "R$ mm",
          vals=lambda c: (f"={D('rf', c)}" if c in HIST else (s26("rf") if Y26(c) else f"=-{x('intd', c)}-N({x('g_fx', c)})+{x('ofin', c)}")), vfont=g)
    M.row("ir", "IR/CS", "R$ mm", vals=lambda c: (f"={D('ir', c)}" if c in HIST else ("=0" if not Y26(c) else s26("ir"))), vfont=g)
    M.row("disc", "Operações descontinuadas (HNT, Uni.Co)", "R$ mm",
          vals=lambda c: (f"={dz('disc', c)}" if c in HIST else ("=0" if not Y26(c) else s26("disc"))), vfont=g)
    M.row("ll", "Lucro (prejuízo) do período", "R$ mm", vals=lambda c: f"={x('ebit', c)}+{x('rf', c)}+{x('ir', c)}+{x('disc', c)}", style="key")
    M.row("ll_cvm", "Memo: lucro (prejuízo) na CVM", "R$ mm", vals=dv("c_ll"), vfont=FGREEN, style="grey")
    M.row("h_chk", "Check: lucro × release e × CVM; EBITDA, EBITDA ajustado e ex-IFRS 16 × release (tolerância de R$ 2 mi)", "R$ mm",
          vals=on(HIST, lambda c: "=" + "+".join(f"IF(ISNUMBER({D(r_, c)}),IF(ABS({x(m_, c)}-{D(r_, c)})<=2,0,{x(m_, c)}-{D(r_, c)}),0)"
                                                   for m_, r_ in (("ll", "ll"), ("ll", "c_ll"), ("ebitda", "ebitda"), ("eaj", "eaj"), ("eaj16", "eaj_x16")))),
          fmt=NUM1, style="grey")
    M.note("2026E = 9M26 publicado (IFRS 16) + 4T26E (pré-IFRS 16).")
    M.blank()

    # =========================================================================================== 3. PREMISSAS DE BALANÇO E CAIXA
    M.sec("3. Premissas de balanço e caixa")
    M.row("wr_rec", "Contas a receber / receita do ano (dez/25)", "%", d=lambda: f"={x('b_rec', 2025)}/{x('rl', 2025)}", dfmt=PCT, din=True)
    M.row("wr_est", "Estoques / receita do ano (dez/25)", "%", d=lambda: f"={x('b_est', 2025)}/{x('rl', 2025)}", dfmt=PCT, din=True)
    M.row("wr_forn", "Fornecedores / receita do ano (dez/25)", "%", d=lambda: f"={x('b_forn', 2025)}/{x('rl', 2025)}", dfmt=PCT, din=True)
    M.row("wr_rs", "Risco sacado / receita do ano (dez/25)", "%", d=lambda: f"={x('b_rs', 2025)}/{x('rl', 2025)}", dfmt=PCT, din=True)
    M.note("Saldos de dezembro (o 4T concentra recebíveis e fornecedores), aplicados a dez/26 e a dezembro de cada ano projetado.")
    M.row("capex", "Capex (imobilizado e intangível)", "R$ mm",
          vals=lambda c: (f"=-{D('capex', c)}" if c in HIST else (f"={x('capex', '3T26')}" if c == "4T26" else (s26("capex") if Y26(c) else f"={xp('capex', c)}*(1+{x('ipca', c)})"))),
          vfont=g)
    M.row("p_forn", "Pagamento dos passivos remanescentes do PRJ (R$ 377 mi a valor presente em set/26; fornecedores em 60 parcelas até mar/29)", "R$ mm",
          vals=on(PROJ, lambda c: {"4T26": 40, 2027: 160, 2028: 160, 2029: 17}.get(c, 0)), vin=PROJ)
    M.row("p_trib", "Pagamento de tributos parcelados (obrigações fiscais em set/26: R$ 270 mi)", "R$ mm",
          vals=on(PROJ, lambda c: {"4T26": 30, 2027: 125, 2028: 115}.get(c, 0)), vin=PROJ)
    M.row("p_tmon", "Monetização de tributos a recuperar (restituição em caixa) | upside, zero no caso base", "R$ mm", vals=on(PROJ, lambda c: 0), vin=PROJ)
    M.row("p_upi", "Venda de UPIs: parcelas a receber de Uni.Co e lojas da HNT (R$ 169 mi em set/26) | 100% para o cash sweep", "R$ mm",
          vals=on(PROJ, lambda c: {2027: 140, 2028: 29}.get(c, 0)), vin=PROJ)
    M.row("p_imo", "Venda de imóveis e outros ativos (R$ 130 mi) | fora do cash sweep (escritura, cláusula 6.2)", "R$ mm",
          vals=on(PROJ, lambda c: {2027: 130}.get(c, 0)), vin=PROJ)
    M.row("p_sale", "Venda de ativos: total", "R$ mm", vals=on(PROJ, lambda c: f"={x('p_upi', c)}+{x('p_imo', c)}"))
    M.row("p_eq", "Aporte de capital dos acionistas | zero no caso base (não há compromisso divulgado)", "R$ mm", vals=on(PROJ, lambda c: 0), vin=PROJ)
    M.row("p_sw", "% da venda de UPIs para amortização extraordinária obrigatória (escritura 6.2: prioritárias primeiro)", "%", d=1.0, dfmt=PCT, din=True)
    M.row("p_ofin", "Outros resultados financeiros com caixa (custo de antecipação de recebíveis) / receita", "%", d=-0.005, dfmt=PCT2, din=True)
    M.note("Fluxo de 12 meses do release do 3T26: resultado operacional −441, capital de giro +408, capex −162, outros +8 = −187, sem linha financeira; "
           "o resultado financeiro contábil além dos juros é quase todo AVP e correção de passivos.")
    M.row("rcc", "Recebíveis de cartão disponíveis para antecipação (set/26, release 3T26) | liquidez fora do caixa", "R$ mm", d=700, din=True)
    M.row("minc", "Liquidez mínima para pagar principal (caixa + aplicações + recebíveis de cartão)", "R$ mm", d=600, din=True)
    M.row("minj", "Liquidez abaixo da qual os juros deixam de ser pagos", "R$ mm", d=0, din=True)
    M.blank()

    # =========================================================================================== 4. BALANÇO
    M.sec("4. Balanço patrimonial (CVM; projeção integrada)")
    yr_rl = lambda c: x("rl", 2026) if c == "4T26" else x("rl", c)

    def brow(k, lab, key, proj, **kw):
        M.row(k, lab, "R$ mm", vals=lambda c: (f"={D(key, c)}" if c in HIST and key else (f"={x(k, '4T26')}" if Y26(c) else (proj(c) if c in PROJ or c in HIST else None))),
              vfont=g, **kw)

    A_ = ("b_cash", "b_rec", "b_est", "b_trec", "b_held", "b_dep", "b_imob", "b_oa")
    L_ = ("b_forn", "b_rs", "b_debt", "b_arr", "b_fisc", "b_prj", "b_prov", "b_pdisc", "b_op")
    M.sub("Ativo")
    brow("b_cash", "Caixa, equivalentes e aplicações financeiras", None,
         lambda c: (f"={D('cx', c)}+{D('tvm', c)}" if c in HIST else f"={xp('b_cash', c)}+{x('dcash', c)}"), style="bold")
    brow("b_rec", "Contas a receber (inclui recebíveis de cartão)", "rec", lambda c: f"={d('wr_rec')}*{yr_rl(c)}")
    brow("b_est", "Estoques", "est", lambda c: f"={d('wr_est')}*{yr_rl(c)}")
    brow("b_trec", "Tributos a recuperar (CP + LP, inclui IR diferido)", "trec", lambda c: f"={xp('b_trec', c)}-{x('p_tmon', c)}")
    brow("b_held", "Ativos mantidos para venda e recebíveis por venda de ativos (HNT, Uni.Co, imóveis)", "held",
         lambda c: f"=MAX(0,{xp('b_held', c)}-{x('p_sale', c)})")
    brow("b_dep", "Depósitos judiciais", "dep", lambda c: f"={xp('b_dep', c)}")
    brow("b_imob", "Imobilizado (inclui direito de uso), intangível e investimentos", "imob", lambda c: f"={xp('b_imob', c)}+{x('capex', c)}+{x('da', c)}")
    M.row("b_oa", "Outros ativos", "R$ mm",
          vals=lambda c: (f"={D('at', c)}-" + "-".join(x(k, c) for k in A_[:-1]) if c in HIST else (f"={x('b_oa', '4T26')}" if Y26(c) else f"={xp('b_oa', c)}")))
    M.row("b_at", "Ativo total", "R$ mm", vals=lambda c: "=" + "+".join(x(k, c) for k in A_), style="key")
    M.sub("Passivo e patrimônio líquido")
    brow("b_forn", "Fornecedores (CP + LP)", "forn", lambda c: f"={d('wr_forn')}*{yr_rl(c)}")
    brow("b_rs", "Risco sacado", "rs", lambda c: f"={d('wr_rs')}*{yr_rl(c)}")
    M.row("b_debt", "Empréstimos, financiamentos e debêntures", "R$ mm", vals=lambda c: f"={x('dv_debt', c)}", style="bold")
    brow("b_arr", "Passivo de arrendamento (constante na projeção)", "arrp", lambda c: f"={xp('b_arr', c)}")
    brow("b_fisc", "Obrigações fiscais e tributos parcelados", "fisc", lambda c: f"={xp('b_fisc', c)}-{x('p_trib', c)}")
    M.row("b_prj", "Passivos remanescentes do PRJ (release do 3T26; na CVM dentro de fornecedores e outras obrigações)", "R$ mm",
          vals=lambda c: (f"={D('pass_rj_vp', c)}" if c == "3T26" else (f"={x('b_prj', '4T26')}" if Y26(c) else (f"={xp('b_prj', c)}-{x('p_forn', c)}" if c in PROJ else None))),
          vfont=g)
    brow("b_prov", "Provisões (fiscais, trabalhistas, cíveis)", "prov", lambda c: f"={xp('b_prov', c)}")
    brow("b_pdisc", "Passivos de operações descontinuadas", "pdisc", lambda c: f"={xp('b_pdisc', c)}")
    M.row("b_op", "Outros passivos", "R$ mm",
          vals=lambda c: (f"={D('pt', c)}-{D('pl', c)}-" + "-".join(f"N({x(k, c)})" for k in L_[:-1]) if c in HIST else
                          (f"={x('b_op', '4T26')}" if Y26(c) else f"={xp('b_op', c)}")))
    M.row("b_pas", "Passivo total", "R$ mm", vals=lambda c: "=" + "+".join(f"N({x(k, c)})" for k in L_), style="bold")
    brow("b_pl", "Patrimônio líquido", "pl", lambda c: f"={xp('b_pl', c)}+{x('ll', c)}+{x('p_eq', c)}", style="bold")
    M.row("b_tot", "Passivo total + patrimônio líquido", "R$ mm", vals=lambda c: f"={x('b_pas', c)}+{x('b_pl', c)}", style="key")
    M.row("b_chk", "Check: ativo − (passivo + PL); histórico: ativo total do modelo − CVM", "R$ mm",
          vals=lambda c: (f"=ROUND({x('b_at', c)}-{x('b_tot', c)},1)+ROUND({x('b_at', c)}-{D('pt', c)},1)" if c in HIST else f"=ROUND({x('b_at', c)}-{x('b_tot', c)},1)"),
          fmt=NUM1, style="grey")
    M.note("Histórico: linhas da CVM; 'outros' por diferença do total publicado. 2021-23: dívida e risco sacado concursais (RJ de jan/23) e PL negativo após "
           "a reapresentação; 2024: capitalização do plano. Projeção: capital de giro pela receita; demais saldos constantes, salvo os fluxos das premissas.")
    M.sub("Indicadores")
    M.row("i_wc", "Capital de giro (contas a receber + estoques − fornecedores − risco sacado)", "R$ mm",
          vals=lambda c: f"={x('b_rec', c)}+{x('b_est', c)}-{x('b_forn', c)}-{x('b_rs', c)}")
    M.row("i_nd", "Dívida financeira líquida (sem recebíveis de cartão)", "R$ mm", vals=lambda c: f"={x('b_debt', c)}-{x('b_cash', c)}", style="bold")
    M.row("i_ndrs", "Dívida líquida + risco sacado", "R$ mm", vals=lambda c: f"={x('i_nd', c)}+{x('b_rs', c)}")
    M.row("i_lev", "Dívida líquida / EBITDA ajustado ex-IFRS 16", "x",
          vals=on(HA + [2025, 2026] + P, lambda c: f'=IF({x("eaj16", c)}>0,{x("i_nd", c)}/{x("eaj16", c)},"n.s.")'), fmt=MULT)
    M.row("i_cov", "EBITDA ajustado ex-IFRS 16 / juros devidos", "x", vals=on(P, lambda c: f"=IFERROR({x('eaj16', c)}/{x('intd', c)},0)"), fmt=MULT2)
    M.blank()

    # =========================================================================================== 5. FLUXO DE CAIXA
    M.sec("5. Fluxo de caixa")
    M.sub("5.1 Histórico (CVM, como publicado)")
    hrow = lambda k, lab, key, **kw: M.row(k, lab, "R$ mm", vals=lambda c: (f"={dz(key, c)}" if c in HIST else None), vfont=FGREEN, **kw)
    hrow("h_cfog", "Caixa gerado nas operações (antes do capital de giro)", "cfo_g")
    hrow("h_cfow", "Variações nos ativos e passivos", "cfo_w")
    hrow("h_cfo", "Caixa das atividades operacionais", "cfo", style="bold")
    M.row("h_capex", "   Capex", "R$ mm", vals=lambda c: (f"=-{x('capex', c)}" if c in HIST else None))
    hrow("h_tvm", "   Aplicações financeiras (TVM e FIDC)", "f_tvm")
    hrow("h_sale", "   Venda de ativos e controladas", "f_sale")
    M.row("h_cfio", "   Outros (aquisições, descontinuadas, caixa incorporado)", "R$ mm",
          vals=lambda c: (f"={dz('cfi', c)}-{x('h_capex', c)}-{x('h_tvm', c)}-{x('h_sale', c)}" if c in HIST else None))
    hrow("h_cfi", "Caixa das atividades de investimento", "cfi", style="bold")
    hrow("h_capt", "   Captações de dívida", "f_capt")
    hrow("h_liq", "   Pagamentos e amortizações de dívida", "f_liq")
    hrow("h_arr", "   Pagamento de arrendamentos", "f_arr")
    hrow("h_cap", "   Aumento de capital", "f_cap")
    M.row("h_cffo", "   Outros (risco sacado, ações em tesouraria, descontinuadas)", "R$ mm",
          vals=lambda c: (f"={dz('cff', c)}-" + "-".join(x(k, c) for k in ("h_capt", "h_liq", "h_arr", "h_cap")) if c in HIST else None))
    hrow("h_cff", "Caixa das atividades de financiamento", "cff", style="bold")
    hrow("h_fx", "Variação cambial sobre o caixa", "f_fx")
    hrow("h_dcx", "Aumento (redução) de caixa e equivalentes", "dcx", style="key")
    M.row("h_fcf", "Fluxo de caixa livre após arrendamentos (operacional − capex − arrendamentos)", "R$ mm",
          vals=lambda c: (f"={x('h_cfo', c)}+{x('h_capex', c)}+{x('h_arr', c)}" if c in HIST else None), style="bold")
    M.row("h_dbp", "Memo: variação do caixa e equivalentes no balanço (diferença = caixa de descontinuadas e reclassificações)", "R$ mm",
          vals=dv("dcx_bp"), vfont=FGREEN, style="grey")
    M.note("Caixa do modelo = caixa e equivalentes + aplicações financeiras; o fluxo da CVM explica só caixa e equivalentes (aplicações ficam no investimento).")

    M.sub("5.2 Projetado (método indireto; caixa = caixa + aplicações)")
    pr = lambda k, lab, f, **kw: M.row(k, lab, "R$ mm", vals=lambda c: (f(c) if c in PROJ else (s26(k) if Y26(c) else None)), **kw)
    pr("c_ll", "Lucro (prejuízo) do período", lambda c: f"={x('ll', c)}")
    pr("c_da", "(+) Depreciação e amortização", lambda c: f"=-{x('da', c)}")
    pr("c_nc", "(+) Juros capitalizados não pagos e variação cambial da dívida", lambda c: f"={x('iunp', c)}+N({x('g_fx', c)})")
    pr("c_wc", "(-) Variação do capital de giro", lambda c: f"=-({x('i_wc', c)}-{xp('i_wc', c)})")
    pr("c_prj", "(-) Pagamento dos passivos do PRJ", lambda c: f"=-{x('p_forn', c)}")
    pr("c_trib", "(-) Tributos parcelados e (+) monetização de tributos a recuperar", lambda c: f"=-{x('p_trib', c)}+{x('p_tmon', c)}")
    pr("c_cfo", "Caixa das atividades operacionais", lambda c: "=" + "+".join(x(k, c) for k in ("c_ll", "c_da", "c_nc", "c_wc", "c_prj", "c_trib")), style="bold")
    pr("c_capex", "(-) Capex", lambda c: f"=-{x('capex', c)}")
    pr("c_sale", "(+) Venda de ativos (mantidos para venda e recebíveis)", lambda c: f"={xp('b_held', c)}-{x('b_held', c)}")
    pr("c_cfi", "Caixa das atividades de investimento", lambda c: f"={x('c_capex', c)}+{x('c_sale', c)}", style="bold")
    pr("c_amort", "(-) Amortizações das debêntures pagas (cash sweep e vencimento)", lambda c: (
        "=0" if c == "4T26" else f"={x('e_sw', c)}+{x('f_sw', c)}+{x('g_sw', c)}+{x('e_due', c)}+{x('f_due', c)}+{x('g_due', c)}+{x('e_unp', c)}+{x('f_unp', c)}+{x('g_unp', c)}"))
    pr("c_ncp", "(-) Nota comercial", lambda c: "=0" if c == "4T26" else f"={x('nc_due', c)}")
    pr("c_draw", "(+) Refinanciamento", lambda c: "=0" if c == "4T26" else f"={x('draw', c)}")
    pr("c_eq", "(+) Aporte de capital", lambda c: f"={x('p_eq', c)}")
    pr("c_cff", "Caixa das atividades de financiamento", lambda c: "=" + "+".join(x(k, c) for k in ("c_amort", "c_ncp", "c_draw", "c_eq")), style="bold")
    M.row("dcash", "Variação do caixa + aplicações", "R$ mm",
          vals=lambda c: (f"={x('b_cash', c)}-{xp('b_cash', c)}" if c in HIST and c != 2021 else
                          (f"={x('c_cfo', c)}+{x('c_cfi', c)}+{x('c_cff', c)}" if c in PROJ else (s26("dcash") if Y26(c) else None))), style="key")
    pr("fcfu", "Memo: fluxo antes do serviço da dívida (operacional sem juros + investimento)", lambda c: "=" + "+".join(x(k, c) for k in ("c_ll", "c_da", "c_wc", "c_prj", "c_trib", "intd", "c_cfi")) + f"+N({x('g_fx', c)})",
       style="grey")
    M.blank()

    # =========================================================================================== 6. DÍVIDA
    M.sec("6. Dívida: 22ª emissão de debêntures e nota comercial")
    M.note("PRJ consolidado (16/07/2024, cl. 6.2.6.3) e minuta da escritura (anexo 6.2.6.3(ii)): AMERE2 = prioritária em real, 128% do CDI, bullet no 48º mês (jul/28); "
           "AMERF2 = simples em real, 128% do CDI, 60º mês (jul/29); AMERG2 = simples em dólar, USD + 8,35%, 60º mês.")
    M.note("Carência de 24 meses (juros incorporados) até 26/07/2026; juros trimestrais a partir do 27º mês. Sem covenants financeiros. Falta de pagamento = "
           "vencimento antecipado automático, sem cura (escritura 7.1(i)); cross-default acima de R$ 50 mi; dívida nova limitada a R$ 750 mi + IPCA, sem garantia real.")
    M.row("dv_tot3", "Debêntures em set/26 (CVM: dívida total − nota comercial)", "R$ mm", d=lambda: f"={D('emp', '3T26')}-{d('nc0')}", dfont=FGREEN)
    for k, lab, v in (("e", "AMERE2 (prioritária)", 1322), ("f", "AMERF2", 660), ("g", "AMERG2 (USD + 8,35%)", 170)):
        M.row(f"sh_{k}", f"Participação da {lab} (valores do 2T26: 1.322 / 660 / 170)", "%", d=v / 2152, dfmt=PCT, din=True)
    M.row("nc0", "Nota comercial (emitida no 3T26)", "R$ mm", d=100, din=True)
    M.row("nc_m", "Ano de vencimento da nota comercial | premissa", "ano", d=2027, dfmt="0", din=True)
    M.row("lev", "Refinanciamento: dívida financeira máxima / EBITDA ajustado ex-IFRS 16", "x", d=2.5, dfmt=MULT, din=True)
    M.row("bask", "Cesta de dívida nova da escritura (R$ 750 mi + IPCA; sem garantia real) | 7.2(vi)(c)", "R$ mm", d=820, din=True)
    cdi128 = lambda c: f"={x('cdi', c)}*1.28"
    ser = [("e", 2028, cdi128), ("f", 2029, cdi128), ("g", 2029, lambda c: f"=(1+{x('fx', c)})*1.0835-1")]
    for k, mat, rate in ser:
        M.sub(f"6.{'efg'.index(k) + 1} {'AMERE2' if k == 'e' else ('AMERF2' if k == 'f' else 'AMERG2')} (vencimento {mat})")
        M.row(f"{k}_bop", "Saldo inicial", "R$ mm", vals=on(P, lambda c, k=k: f"={xp(k + '_eop', c)}"))
        M.row(f"{k}_r", "Taxa", "% a.a.", vals=on(P, lambda c, rate=rate: rate(c)), fmt=PCT2, style="grey")
        M.row(f"{k}_int", "Juros devidos", "R$ mm", vals=on(P, lambda c, k=k: f"={x(k + '_bop', c)}*{x(k + '_r', c)}"))
        M.row(f"{k}_fx", "Variação cambial do principal", "R$ mm", vals=on(P, lambda c, k=k: f"={x(k + '_bop', c)}*{x('fx', c)}" if k == "g" else "=0"))
        M.row(f"{k}_sw", "(-) Amortização extraordinária (cash sweep das UPIs)", "R$ mm",
              vals=on(P, lambda c, k=k: (f"=-MIN({x('e_bop', c)},{x('p_upi', c)}*{d('p_sw')})" if k == "e" else
                                         f"=-MIN({x(k + '_bop', c)},MAX(0,{x('p_upi', c)}*{d('p_sw')}-{x('e_bop', c)})*{x(k + '_bop', c)}/MAX(1,{x('f_bop', c)}+{x('g_bop', c)}))")))
        M.row(f"{k}_due", "(-) Vencimento", "R$ mm", vals=on(P, lambda c, k=k, mat=mat: (f"=-({x(k + '_bop', c)}+{x(k + '_fx', c)}+{x(k + '_sw', c)})" if c == mat else "=0")))
        M.row(f"{k}_eop", "Saldo final", "R$ mm",
              vals=lambda c, k=k: (f"={d('dv_tot3')}*{d('sh_' + k)}" if c == 2026 else
                                   (f"={x(k + '_bop', c)}+{x(k + '_fx', c)}+{x(k + '_sw', c)}+{x(k + '_due', c)}+{x(k + '_unp', c)}+{x(k + '_iunp', c)}" if c in P else None)),
              style="bold")
    M.sub("6.4 Juros, liquidez, refinanciamento e inadimplência")
    M.row("nc_bop", "Nota comercial: saldo inicial", "R$ mm", vals=on(P, lambda c: f"={xp('nc_eop', c)}"))
    M.row("nc_due", "(-) Nota comercial: vencimento", "R$ mm", vals=on(P, lambda c: f"=IF({c}={d('nc_m')},-{x('nc_bop', c)},0)"))
    M.row("nc_eop", "Nota comercial: saldo final", "R$ mm", vals=lambda c: (f"={d('nc0')}" if c == 2026 else (f"={x('nc_bop', c)}+{x('nc_due', c)}" if c in P else None)))
    M.row("rv_bop", "Refinanciamento: saldo inicial", "R$ mm", vals=on(P, lambda c: f"={xp('rv_eop', c)}"))
    M.row("intd", "Juros devidos (debêntures, nota comercial e refinanciamento)", "R$ mm",
          vals=lambda c: (f"=({d('dv_tot3')}*{x('cdi', 2026)}*1.28+{d('nc0')}*{x('cdi', 2026)}*1.3)/4" if c == "4T26" else
                          (f"={x('e_int', c)}+{x('f_int', c)}+{x('g_int', c)}+{x('nc_bop', c)}*{x('cdi', c)}*1.3+{x('rv_bop', c)}*({x('cdi', c)}+0.05)" if c in P else
                           (s26("intd") if False else None))))
    M.row("ofin", "Outros resultados financeiros (antecipação de recebíveis) e receita sobre o caixa", "R$ mm",
          vals=lambda c: (f"={x('rl', c)}*{d('p_ofin')}+MAX(0,{x('b_cash', '3T26')})*{x('cdi', 2026)}*0.9/4" if c == "4T26" else
                          (f"={x('rl', c)}*{d('p_ofin')}+MAX(0,{xp('b_cash', c)})*{x('cdi', c)}*0.9" if c in P else None)))
    M.row("cb", "Caixa antes de refinanciamento e inadimplência", "R$ mm",
          vals=on(P, lambda c: f"={xp('b_cash', c)}+{x('fcfu', c)}-{x('intd', c)}+{x('p_eq', c)}+{x('e_sw', c)}+{x('f_sw', c)}+{x('g_sw', c)}"
                               f"+{x('e_due', c)}+{x('f_due', c)}+{x('g_due', c)}+{x('nc_due', c)}"))
    M.row("draw", "(+) Refinanciamento sacado (≤ teto × EBITDA ajustado ex-IFRS 16 e ≤ cesta da escritura)", "R$ mm",
          vals=on(P, lambda c: f"=MIN(MAX(0,{d('lev')}*MAX(0,{x('eaj16', c)})-({x('e_bop', c)}+{x('f_bop', c)}+{x('g_bop', c)}+{x('e_due', c)}+{x('f_due', c)}+{x('g_due', c)}"
                               f"+{x('e_sw', c)}+{x('f_sw', c)}+{x('g_sw', c)})-({x('nc_bop', c)}+{x('nc_due', c)})-{x('rv_bop', c)}),"
                               f"MAX(0,{d('bask')}-({x('nc_bop', c)}+{x('nc_due', c)})-{x('rv_bop', c)}),MAX(0,{d('minc')}-{d('rcc')}-{x('cb', c)}))"))
    for k in "efg":
        M.row(f"{k}_unp", f"Vencimento não pago | {k.upper()}", "R$ mm",
              vals=on(P, lambda c, k=k: f"=MIN(-{x(k + '_due', c)},MAX(0,{d('minc')}-{d('rcc')}-{x('cb', c)}-{x('draw', c)})*(-{x(k + '_due', c)})/MAX(1,-{x('e_due', c)}-{x('f_due', c)}-{x('g_due', c)}))"))
    M.row("iunp", "Juros das debêntures não pagos por falta de liquidez (capitalizados)", "R$ mm",
          vals=lambda c: ("=0" if c == "4T26" else
                          (f"=MIN({x('e_int', c)}+{x('f_int', c)}+{x('g_int', c)},MAX(0,{d('minj')}-{d('rcc')}-{x('cb', c)}-{x('draw', c)}-{x('e_unp', c)}-{x('f_unp', c)}-{x('g_unp', c)}))"
                           if c in P else None)))
    for k in "efg":
        M.row(f"{k}_iunp", f"Juros não pagos alocados | {k.upper()}", "R$ mm",
              vals=on(P, lambda c, k=k: f"=IFERROR({x('iunp', c)}*{x(k + '_int', c)}/({x('e_int', c)}+{x('f_int', c)}+{x('g_int', c)}),0)"))
    M.row("rv_eop", "Refinanciamento: saldo final", "R$ mm", vals=lambda c: ("=0" if c == 2026 else (f"={x('rv_bop', c)}+{x('draw', c)}" if c in P else None)))
    M.row("dv_debt", "Dívida financeira total", "R$ mm",
          vals=lambda c: (f"={D('emp', c)}" if c in HIST else (f"={x('e_eop', 2026)}+{x('f_eop', 2026)}+{x('g_eop', 2026)}+{x('nc_eop', 2026)}" if c in ("4T26", 2026) else
                          f"={x('e_eop', c)}+{x('f_eop', c)}+{x('g_eop', c)}+{x('nc_eop', c)}+{x('rv_eop', c)}")), style="bold", vfont=g)
    M.row("dv_unp", "Principal não pago no horizonte (soma)", "R$ mm", d=lambda: f"=SUM({rng('e_unp', 2027, 2031)})+SUM({rng('f_unp', 2027, 2031)})+SUM({rng('g_unp', 2027, 2031)})")
    M.row("dv_flag", "Alerta: inadimplência (principal ou juros)", "",
          vals=on(P, lambda c: f'=IF({x("e_unp", c)}+{x("f_unp", c)}+{x("g_unp", c)}+{x("iunp", c)}>0.5,"ALERTA","ok")'), fmt="@", style="grey")
    M.blank()

    # =========================================================================================== 7. RECOVERY
    M.sec("7. Recovery das debêntures em caso de inadimplência (ano do default; sem default: vencimento da AMERE2)")
    YRS = "{2027,2028,2029,2030,2031}"
    at = lambda k: f"INDEX({rng(k, 2027, 2031)},MATCH({d('rc_y')},{YRS},0))"
    M.row("rc_dy", "Houve inadimplência no horizonte? (1 = sim)", "#", d=lambda: f"=MAX({rng('t_dc', 2027, 2031)})", dfmt="0")
    M.row("rc_y", "Ano de referência (primeiro ano com juros ou principal não pagos; sem default: 2028)", "ano",
          d=lambda: f"=IFERROR(INDEX({YRS},MATCH(1,{rng('t_dc', 2027, 2031)},0)),2028)", dfmt="0")
    M.row("rc_rl", "Receita líquida do ano", "R$ mm", d=lambda: f"={at('rl')}")
    M.row("rc_ev", "EV (EV/receita do cenário)", "R$ mm", d=lambda: f"={d('rc_rl')}*{d('s_ev')}")
    M.row("rc_pri", "(-) Créditos com preferência: trabalhistas, tributários e custos da reestruturação | premissa", "R$ mm", d=500, din=True)
    M.row("rc_nc", "(-) Nota comercial e refinanciamento (assumidos com preferência)", "R$ mm", d=lambda: f"={at('nc_eop')}+{at('rv_eop')}")
    M.row("rc_res", "Valor para os credores quirografários", "R$ mm", d=lambda: f"=MAX(0,{d('rc_ev')}-{d('rc_pri')}-{d('rc_nc')})")
    M.row("rc_fo", "Fornecedores e risco sacado (saldo do ano no balanço projetado)", "R$ mm", d=lambda: f"={at('b_forn')}+{at('b_rs')}")
    M.row("rc_deb", "Debêntures (saldo devedor com juros capitalizados)", "R$ mm",
          d=lambda: f"=IF({d('rc_dy')}=1,{at('e_eop')}+{at('f_eop')}+{at('g_eop')},{at('e_bop')}+{at('f_bop')}+{at('g_bop')})")
    M.row("rc_eb", "   dos quais AMERE2", "R$ mm", d=lambda: f"=IF({d('rc_dy')}=1,{at('e_eop')},{at('e_bop')})")
    M.row("rc_pool", "Valor atribuído às debêntures (pro rata dos quirografários)", "R$ mm",
          d=lambda: f"={d('rc_res')}*{d('rc_deb')}/({d('rc_deb')}+{d('rc_fo')})")
    M.row("rc_col", "Garantia remanescente (ações da SPE HNT com lojas não vendidas; Uni.Co já vendida) | vai primeiro às prioritárias", "R$ mm", d=0, din=True)
    M.row("rc_prio", "Prioridade da AMERE2 fora das garantias (0 = pari passu, escritura 4.15.2; 1 = absoluta, sensibilidade)", "#", d=0, dfmt="0", din=True)
    M.row("rc_ec", "AMERE2: recebido da garantia", "R$ mm", d=lambda: f"=MIN({d('rc_col')},{d('rc_eb')})")
    M.row("rc_es", "AMERE2: parcela do valor quirografário das debêntures", "R$ mm",
          d=lambda: f"=IF({d('rc_prio')}=1,MIN({d('rc_eb')}-{d('rc_ec')},{d('rc_pool')}),{d('rc_pool')}*({d('rc_eb')}-{d('rc_ec')})/({d('rc_deb')}-{d('rc_ec')}))")
    M.row("rc_e", "Recovery da AMERE2", "%", d=lambda: f"=MIN(1,({d('rc_ec')}+{d('rc_es')})/{d('rc_eb')})", dfmt=PCT, style="key")
    M.row("rc_f", "Recovery de AMERF2 e AMERG2", "%", d=lambda: f"=IFERROR(MIN(1,MAX(0,{d('rc_pool')}-{d('rc_es')})/({d('rc_deb')}-{d('rc_eb')})),0)", dfmt=PCT, style="bold")
    M.row("rc_ab", "Sensibilidade: recovery da AMERE2 com prioridade absoluta sobre F e G", "%",
          d=lambda: f"=MIN(1,({d('rc_ec')}+MIN({d('rc_eb')}-{d('rc_ec')},{d('rc_pool')}))/{d('rc_eb')})", dfmt=PCT, style="grey")
    M.row("rc_pp", "Sensibilidade: recovery da AMERE2 se fornecedores e risco sacado não concorrem", "%",
          d=lambda: f"=MIN(1,({d('rc_ec')}+{d('rc_res')}*({d('rc_eb')}-{d('rc_ec')})/({d('rc_deb')}-{d('rc_ec')}))/{d('rc_eb')})", dfmt=PCT, style="grey")
    M.note("Escritura 4.15.2: a prioridade das séries prioritárias vale sobre o produto da excussão das ações das SPEs (Uni.Co e HNT), no cash sweep e no resgate "
           "facultativo (6.2.1). Num default, fora disso, a AMERE2 concorre pro rata com as séries simples e com os demais quirografários.")
    M.blank()

    # =========================================================================================== 8. PRECIFICAÇÃO
    M.sec("8. Precificação da AMERE2 no secundário (por R$ 100 de saldo devedor em dez/26)")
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
    M.row("t_rec", "Recuperação no ano seguinte ao default (recovery da seção 7; default em 2031 recebe em 2031)", "R$",
          vals=on(P, lambda c: f"=IF(AND({xp('t_dc', c)}=1,{xp('t_bal', c)}>0),{xp('t_bal', c)}*{d('rc_e')},0)"
                  + (f"+IF(AND({x('t_dc', c)}=1,{xp('t_dc', c)}=0),{x('t_bal', c)}*{d('rc_e')},0)" if c == 2031 else "")), fmt=NUM2)
    M.row("t_cf", "Fluxo do investidor", "R$", vals=on(TC, lambda c: f"=-{d('t_px')}*{d('t_base')}" if c == "4T26" else f"={x('t_int', c)}+{x('t_pr', c)}+{x('t_rec', c)}"),
          fmt=NUM2, style="key")
    M.row("t_cfx", "Fluxo sem a compra (para o preço máximo)", "R$", vals=on(TC, lambda c: "=0" if c == "4T26" else f"={x('t_cf', c)}"), fmt=NUM2, style="grey")
    M.row("t_irr", "TIR ao preço de compra", "% a.a.", d=lambda: f"=XIRR({rng('t_cf', '4T26', 2031)},{rng('t_date', '4T26', 2031)})", dfmt=PCT, style="key")
    M.row("t_spr", "Spread equivalente sobre o CDI", "% a.a.", d=lambda: f"=(1+{d('t_irr')})/(1+AVERAGE({rng('cdi', 2027, 2028)}))-1", dfmt=PCT)
    M.row("t_pmax", "Preço máximo para a TIR-alvo (% do PU par)", "%",
          d=lambda: f"=XNPV({d('t_target')},{rng('t_cfx', '4T26', 2031)},{rng('t_date', '4T26', 2031)})/{d('t_base')}", dfmt=PCT, style="bold")
    M.note("Fluxos anuais (juros trimestrais somados no fim do ano). Juros ou principal não pagos = default: o investidor recebe o recovery no ano seguinte.")
    M.blank()
    M.sec("9. Cenários (rodados pelo script)")
    heads = ["Recovery AMERE2", "TIR AMERE2", "Preço máximo", "Principal não pago", "EBITDA aj. ex-IFRS 16 2028E"]
    M.row("sn_h", "Cenário", "", vals=dict(zip(KEYS[:5], heads)), fmt="@", style="bold")
    for i, nm in enumerate(SCEN):
        snap = snapshots[i] if snapshots else [None] * 5
        M.row(f"sn{i + 1}", nm, "", vals=dict(zip(KEYS[:5], snap)), fmt=lambda c: PCT if c in (2021, 2022, 2023) else NUM)
    M.build()

    ws["B2"] = "Americanas (AMER3) | Modelo integrado: DRE, balanço e fluxo de caixa → 22ª emissão → recovery → AMERE2 no secundário"
    ws["B2"].font = FTITLE
    ws["B3"] = ("R$ milhões | anual 2021-24, trimestral 2025-26 | DRE e receitas: releases · balanço e fluxo de caixa: CVM | "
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
    gv = lambda k: ws[f"D{M(k)}"].value
    return [gv("rc_e"), gv("t_irr"), gv("t_pmax"), gv("dv_unp"), ws[f"{COL[2028]}{M('eaj16')}"].value], gv("r_chk")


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
