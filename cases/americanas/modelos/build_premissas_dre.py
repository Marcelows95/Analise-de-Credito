"""Americanas: seção de premissas e projeções da DRE, em cima das três demonstrações históricas (modelo ajustado pelo usuário).

Base: modelos/base/Americanas_3_demonstracoes_ajustado.xlsx (DRE, balanço e fluxo de caixa históricos, colunas 2021A-3T26).
Dinâmica inspirada no modelo da Oncoclínicas (linha de valor + linha de premissa logo abaixo; histórico calculado, projeção em azul com
fundo amarelo), adaptada ao breakdown da Americanas:
  receita bruta por canal (releases: físico, O2O, 3P, outros; líquida de devoluções) → tributos sobre vendas → receita líquida;
  CMV pela margem bruta; SG&A por natureza (notas: pessoal, operações comerciais, outras, D&A) e repartição em vendas e G&A;
  resultado financeiro por natureza (notas) sobre saldos de referência; IR/CS com compensação de prejuízo fiscal.
Colunas: 2021A-2025A · 1T26-3T26 (realizado) · 4T26E · 2026E (= 1T-4T) · 2027E-2031E.

Uso: python3 build_premissas_dre.py [--out saida.xlsx]
"""
import argparse
import copy
import csv
import os
import shutil
import sys
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "ferramentas"))
from vision_xlsx import recalc  # noqa: E402

BASE = os.path.join(HERE, "base", "Americanas_3_demonstracoes_ajustado.xlsx")
NOTAS = os.path.join(HERE, "..", "dados", "americanas_notas_dre.csv")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_modelo_v2.xlsx")

# ----------------------------------------------------------------------------------------------- colunas
HIST = ["2021", "2022", "2023", "2024", "2025", "1T26", "2T26", "3T26"]
Q = ["1T26", "2T26", "3T26", "4T26"]
P = ["2027", "2028", "2029", "2030", "2031"]
KEYS = HIST + ["4T26", "2026"] + P
COL = {k: chr(ord("D") + i) for i, k in enumerate(KEYS)}           # D..R
LBL = {**{k: k + "A" for k in HIST[:5]}, **{k: k for k in Q[:3]}, "4T26": "4T26E", "2026": "2026E", **{y: y + "E" for y in P}}
PREV = {"2022": "2021", "2023": "2022", "2024": "2023", "2025": "2024", "1T26": "2025", "2T26": "1T26", "3T26": "2T26", "4T26": "3T26",
        "2026": "2025", "2027": "2026", **{y: str(int(y) - 1) for y in P[1:]}}
PROJ = ["4T26"] + P                                                 # colunas com fórmula de projeção própria
ANNUAL_P = P                                                        # anos projetados
IPCA = {"2026": 0.045, "2027": 0.040, "2028": 0.038, "2029": 0.035, "2030": 0.035, "2031": 0.035}
CDI = {"2026": 0.149, "2027": 0.135, "2028": 0.122, "2029": 0.115, "2030": 0.110, "2031": 0.105}

# ----------------------------------------------------------------------------------------------- estilo (padrão do arquivo base)
FN = "Calibri"
F = Font(name=FN, size=10, color="FF000000")
FB = Font(name=FN, size=10, bold=True, color="FF000000")
FG = Font(name=FN, size=10, italic=True, color="FF7F7F7F")
FI = Font(name=FN, size=10, italic=True, color="FF000000")
FBLUE = Font(name=FN, size=10, color="FF0000FF")
FBLUEI = Font(name=FN, size=10, italic=True, color="FF0000FF")
FSEC = Font(name=FN, size=10, bold=True, color="FFFFFFFF")
FNOTE = Font(name=FN, size=9, italic=True, color="FF404040")
FILL_SEC = PatternFill("solid", fgColor="FF0C2842")
FILL_SUB = PatternFill("solid", fgColor="FFDCEBF7")
FILL_IN = PatternFill("solid", fgColor="FFFFFCCB")
FILL_PROJ = PatternFill("solid", fgColor="FFF2F2F2")
NUM = '#,##0;\\(#,##0\\);\\-'
PCT = '0.0%;\\(0.0%\\);\\-'
thin = Side(style="thin", color="FF000000")


def load_notas():
    d = {}
    for r in csv.DictReader(open(NOTAS, encoding="utf-8")):
        d[(r["item"], r["periodo"])] = float(r["valor_rs_mm"])
    return d


# ----------------------------------------------------------------------------------------------- motor de linhas (2 passadas)
class Block:
    def __init__(self, r0):
        self.r0, self.spec, self.R = r0, [], {}

    def sec(self, t):
        self.spec.append(("sec", t))

    def sub(self, t):
        self.spec.append(("sub", t))

    def note(self, t):
        self.spec.append(("note", t))

    def blank(self):
        self.spec.append(("blank",))

    def row(self, key, label, unit="", vals=None, fmt=NUM, style="line", inp=(), data=()):
        """vals(col) -> valor/fórmula/None; inp = colunas de premissa (azul + amarelo); data = colunas com dado digitado (azul)."""
        self.spec.append(("row", key, label, unit, vals, fmt, style, tuple(inp), tuple(data)))

    def layout(self):
        r = self.r0
        for it in self.spec:
            if it[0] == "row":
                self.R[it[1]] = r
            r += 1
        self.end = r
        return self

    def __call__(self, k):
        return self.R[k]

    def write(self, ws, ncol_last):
        r = self.r0
        for it in self.spec:
            if it[0] == "sec":
                for c in range(2, ncol_last + 1):
                    ws.cell(r, c).fill = FILL_SEC
                ws.cell(r, 2, it[1]).font = FSEC
            elif it[0] == "sub":
                for c in range(2, ncol_last + 1):
                    ws.cell(r, c).fill = FILL_SUB
                ws.cell(r, 2, it[1]).font = FB
            elif it[0] == "note":
                ws.cell(r, 2, it[1]).font = FNOTE
            elif it[0] == "row":
                _, key, label, unit, vals, fmt, style, inp, data = it
                ws.cell(r, 2, label).font = {"line": F, "bold": FB, "grey": FG, "key": FB}[style]
                if unit:
                    ws.cell(r, 3, unit).font = FG
                for k in KEYS:
                    v = vals(k) if vals else None
                    if v is None:
                        continue
                    c = ws[f"{COL[k]}{r}"]
                    c.value, c.number_format = v, fmt
                    if k in inp:
                        c.font, c.fill = (FBLUEI if style == "grey" else FBLUE), FILL_IN
                    elif k in data:
                        c.font = FBLUE
                    else:
                        c.font = {"line": F, "bold": FB, "grey": FI, "key": FB}[style]
                if style == "key":
                    for c in range(2, ncol_last + 1):
                        ws.cell(r, c).border = Border(top=thin)
            r += 1


# ----------------------------------------------------------------------------------------------- premissas
def premissas(N, base_row, off):
    """Monta a seção de premissas e projeções. base_row(k) = linha da DRE/balanço no arquivo base (deslocada por off)."""
    M = Block(5)
    x = lambda k, c: f"{COL[c]}{M(k)}"
    xp = lambda k, c: f"{COL[PREV[c]]}{M(k)}"
    b = lambda r, c: f"{COL[c]}{r + off}"                           # célula do bloco histórico deslocado
    s26 = lambda k: f"=SUM({COL['1T26']}{M(k)}:{COL['4T26']}{M(k)})"
    s9 = lambda k: f"SUM({COL['1T26']}{M(k)}:{COL['3T26']}{M(k)})"
    nd = lambda item: (lambda c: N.get((item, c)))
    dat = lambda item: tuple(c for c in HIST if (item, c) in N)
    annual_ratio = lambda num, den: (lambda c: f"=IFERROR({x(num, c)}/{x(den, c)},0)")

    M.sec("Premissas e projeções | DRE")
    M.note("Azul com fundo amarelo = premissa editável · azul = dado histórico (notas explicativas e releases) · preto = fórmula. "
           "Projeção: 4T26E trimestral, 2026E = 1T26 a 4T26E, 2027E-2031E anuais.")
    M.blank()

    # ------------------------------------------------------------------ macro
    M.sub("Macro")
    M.row("ipca", "IPCA", "% a.a.", vals=lambda c: IPCA.get(c), fmt=PCT, inp=["2026"] + P)
    M.row("cdi", "CDI", "% a.a.", vals=lambda c: CDI.get(c), fmt=PCT, inp=["2026"] + P)
    M.note("Curvas: premissa Vision, a substituir pelo DI futuro e pela inflação implícita (ANBIMA) na data da análise.")
    M.blank()

    # ------------------------------------------------------------------ receita por canal
    M.sub("Receita bruta por canal (releases; líquida de devoluções)")
    M.note("Abertura por canal divulgada a partir de 2025 (trimestres de 2025 como comparativo nos releases de 2026). 4T26E: receita líquida do 4T25 "
           "× crescimento; canais pelo mix do 9M26. 2027E+: canal do ano anterior × (1 + IPCA) × (1 + crescimento real).")
    chans = [("rb_fis", "Físico (lojas)", 0.02), ("rb_o2o", "O2O (venda digital retirada ou entregue pela loja)", 0.10),
             ("rb_3p", "3P (comissões do marketplace)", 0.00), ("rb_out", "Outros (serviços, financeiros e demais)", 0.05)]
    for k, lab, g in chans:
        M.row(k, lab, "R$ mm",
              vals=lambda c, k=k: (N.get((k, c)) if c in HIST else
                                   (f"={x('rb', '4T26')}*{s9(k)}/{s9('rb')}" if c == "4T26" else
                                    (s26(k) if c == "2026" else f"={xp(k, c)}*(1+{x('ipca', c)})*(1+{x(k + '_g', c)})"))),
              data=dat(k))
        M.row(k + "_g", "   crescimento nominal a/a (histórico) | crescimento real (projeção)", "%",
              vals=lambda c, k=k, g=g: ((N[(k, c)] / N[(k, c.replace('26', '25'))] - 1) if c in Q[:3] and (k, c) in N else (g if c in P else None)),
              fmt=PCT, style="grey", inp=P)
    M.row("rb", "Receita bruta (líquida de devoluções)", "R$ mm",
          vals=lambda c: ((N[("rb_bruta", c)] + N[("devol", c)]) if (("rb_bruta", c) in N) else
                          (f"={x('rl', '4T26')}/(1-{x('trib_p', '4T26')})" if c == "4T26" else
                           (s26("rb") if c == "2026" else ("=" + "+".join(x(k, c) for k, *_ in chans) if c in P else None)))),
          style="bold", data=[c for c in HIST if ("rb_bruta", c) in N])
    M.row("rb_g", "   % crescimento", "%", vals=lambda c: (f"=IFERROR({x('rb', c)}/{xp('rb', c)}-1,0)" if c in ("2022", "2023", "2027", "2028", "2029", "2030", "2031") else None),
          fmt=PCT, style="grey")
    M.row("devp", "   Memo: devoluções e descontos / receita bruta antes das devoluções (notas)", "%",
          vals=lambda c: (-N[("devol", c)] / N[("rb_bruta", c)] if ("devol", c) in N else None), fmt=PCT, style="grey", data=dat("devol"))
    M.row("trib", "(-) Tributos sobre vendas e serviços", "R$ mm",
          vals=lambda c: (N.get(("trib", c)) if c in HIST else
                          (f"={x('rl', '4T26')}-{x('rb', '4T26')}" if c == "4T26" else (s26("trib") if c == "2026" else f"=-{x('rb', c)}*{x('trib_p', c)}"))),
          data=dat("trib"))
    M.row("trib_p", "   % da receita bruta", "%",
          vals=lambda c: (f"=IFERROR(-{x('trib', c)}/{x('rb', c)},0)" if (c in HIST and ("trib", c) in N) or c == "2026" else
                          (f"=-{s9('trib')}/{s9('rb')}" if c == "4T26" else (f"={xp('trib_p', c)}" if c in P else None))),
          fmt=PCT, style="grey", inp=PROJ)
    M.row("rl", "Receita líquida", "R$ mm",
          vals=lambda c: (f"={b(base_row['rl'], c)}" if c in HIST else
                          (f"={x('rl_c', '4T26')}*(1+{x('rl_g', '4T26')})" if c == "4T26" else (s26("rl") if c == "2026" else f"={x('rb', c)}+{x('trib', c)}"))),
          style="key")
    M.row("rl_c", "   Receita líquida do mesmo trimestre do ano anterior (2025)", "R$ mm",
          vals=lambda c: N.get(("rl_comp", c.replace("26", "25"))) if c in Q else None, style="grey", data=Q)
    M.row("rl_g", "   % crescimento (trimestre: a/a; 4T26E = 9M26 contra 9M25)", "%",
          vals=lambda c: (f"=IFERROR({x('rl', c)}/{x('rl_c', c)}-1,0)" if c in Q[:3] else
                          (f"={s9('rl')}/{s9('rl_c')}-1" if c == "4T26" else
                           (f"=IFERROR({x('rl', c)}/{xp('rl', c)}-1,0)" if c in ("2022", "2023", "2024", "2025", "2026") + tuple(P) else None))),
          fmt=PCT, style="grey", inp=["4T26"])
    M.row("rl_chk", "   Check: receita bruta − tributos − receita líquida da DRE (histórico)", "R$ mm",
          vals=lambda c: (f"=ROUND({x('rb', c)}+{x('trib', c)}-{x('rl', c)},0)" if ("rb_bruta", c) in N else None), style="grey")
    M.blank()

    # ------------------------------------------------------------------ CMV
    M.sub("Custo das mercadorias vendidas")
    M.row("cmv", "Custo das mercadorias vendidas e serviços prestados", "R$ mm",
          vals=lambda c: (f"={b(base_row['cmv'], c)}" if c in HIST else (s26("cmv") if c == "2026" else f"=-{x('rl', c)}*(1-{x('mb', c)})")))
    M.row("mb", "   Margem bruta", "%",
          vals=lambda c: (f"=IFERROR(1+{x('cmv', c)}/{x('rl', c)},0)" if c in HIST + ["2026"] else
                          (f"={s9('mb_lb')}/{s9('rl')}-({x('mb_9m25', '4T26')}-{x('mb_4t25', '4T26')})" if c == "4T26" else f"={xp('mb', c)}")),
          fmt=PCT, style="grey", inp=PROJ)
    M.row("mb_lb", "   Memo: lucro bruto", "R$ mm", vals=lambda c: (f"={x('rl', c)}+{x('cmv', c)}" if c in HIST else None), style="grey")
    M.row("mb_9m25", "   Memo: margem bruta do 9M25 (ITR 3T26, comparativo)", "%", vals=lambda c: (N[("lb_comp", "9M25")] / 8616 if c == "4T26" else None),
          fmt=PCT, style="grey", data=["4T26"])
    M.row("mb_4t25", "   Memo: margem bruta do 4T25 (DFP 2025 − 9M25)", "%", vals=lambda c: (N[("lb_comp", "4T25")] / N[("rl_comp", "4T25")] if c == "4T26" else None),
          fmt=PCT, style="grey", data=["4T26"])
    M.note("4T26E: margem do 9M26 menos a diferença sazonal do ano anterior (9M25 − 4T25: Black Friday e Natal com margem menor). 2027E+: margem do ano anterior.")
    M.blank()

    # ------------------------------------------------------------------ SG&A por natureza
    M.sub("Despesas com vendas, gerais e administrativas (por natureza, notas explicativas)")
    M.note("2024 e 2025: notas não disponíveis no perímetro reapresentado (DFP 2024 traz o consolidado com HNT; DFP 2025 não enviada). "
           "4T26E: despesas fixas = 3T26; variáveis pelo % da receita do 9M26.")
    for k, lab, g in (("pessoal", "Despesas com pessoal", 0.0), ("outras_desp", "Outras despesas (honorários, assessoria, indenizações)", 0.0)):
        M.row(k, lab, "R$ mm",
              vals=lambda c, k=k: (N.get((k, c)) if c in HIST else
                                   (f"={x(k, '3T26')}*(1+{x(k + '_g', '4T26')})" if c == "4T26" else
                                    (s26(k) if c == "2026" else f"={xp(k, c)}*(1+{x('ipca', c)})*(1+{x(k + '_g', c)})"))),
              data=dat(k))
        M.row(k + "_g", "   variação nominal (histórico) | 4T26E contra 3T26 | crescimento real (2027E+)", "%",
              vals=lambda c, k=k, g=g: (f"=IFERROR({x(k, c)}/{xp(k, c)}-1,0)" if c in ("2022", "2023", "2T26", "3T26") else
                                        (0.0 if c == "4T26" else (g if c in P else None))),
              fmt=PCT, style="grey", inp=PROJ)
        M.row(k + "_p", "   % da receita líquida", "%",
              vals=lambda c, k=k: (f"=IFERROR(-{x(k, c)}/{x('rl', c)},0)" if (k, c) in N or c in PROJ + ["2026"] else None), fmt=PCT, style="grey")
    M.row("comerciais", "Despesas e serviços com operações comerciais (mídia, ocupação, fretes, tarifas, atendimento)", "R$ mm",
          vals=lambda c: (N.get(("comerciais", c)) if c in HIST else (s26("comerciais") if c == "2026" else f"=-{x('rl', c)}*{x('comerciais_p', c)}")),
          data=dat("comerciais"))
    M.row("comerciais_p", "   % da receita líquida", "%",
          vals=lambda c: (f"=IFERROR(-{x('comerciais', c)}/{x('rl', c)},0)" if ("comerciais", c) in N or c == "2026" else
                          (f"=-{s9('comerciais')}/{s9('rl')}" if c == "4T26" else (f"={xp('comerciais_p', c)}" if c in P else None))),
          fmt=PCT, style="grey", inp=PROJ)
    M.row("sga_x", "SG&A sem D&A", "R$ mm",
          vals=lambda c: (f"={x('pessoal', c)}+{x('comerciais', c)}+{x('outras_desp', c)}" if (("pessoal", c) in N) or c not in HIST else None), style="bold")
    M.row("sga_x_p", "   % da receita líquida", "%", vals=lambda c: (f"=IFERROR(-{x('sga_x', c)}/{x('rl', c)},0)" if (("pessoal", c) in N) or c not in HIST else None),
          fmt=PCT, style="grey")
    M.row("da", "Depreciação e amortização (nas despesas)", "R$ mm",
          vals=lambda c: (N.get(("da_nat", c)) if c in HIST else
                          (f"={x('da', '3T26')}" if c == "4T26" else (s26("da") if c == "2026" else f"=-{x('rl', c)}*{x('da_p', c)}"))),
          data=dat("da_nat"))
    M.row("da_p", "   % da receita líquida (provisório até o cronograma de capex e imobilizado)", "%",
          vals=lambda c: (f"=IFERROR(-{x('da', c)}/{x('rl', c)},0)" if ("da_nat", c) in N or c in ("4T26", "2026") else (f"={xp('da_p', c)}" if c in P else None)),
          fmt=PCT, style="grey", inp=P)
    M.row("sga", "Despesas com vendas, gerais e administrativas", "R$ mm",
          vals=lambda c: (f"={x('sga_x', c)}+{x('da', c)}" if (("pessoal", c) in N) or c not in HIST else
                          f"={b(base_row['vend'], c)}+{b(base_row['ga'], c)}"), style="bold")
    M.row("vend_p", "   Despesas com vendas / total", "%",
          vals=lambda c: (f"=IFERROR({b(base_row['vend'], c)}/({b(base_row['vend'], c)}+{b(base_row['ga'], c)}),0)" if c in HIST else
                          (f"=SUM({b(base_row['vend'], '1T26')}:{b(base_row['vend'], '3T26')})/(SUM({b(base_row['vend'], '1T26')}:{b(base_row['vend'], '3T26')})"
                           f"+SUM({b(base_row['ga'], '1T26')}:{b(base_row['ga'], '3T26')}))" if c == "4T26" else
                           (f"=IFERROR({x('vend', c)}/{x('sga', c)},0)" if c == "2026" else f"={xp('vend_p', c)}"))),
          fmt=PCT, style="grey", inp=PROJ)
    M.row("vend", "   Despesas com vendas", "R$ mm",
          vals=lambda c: (f"={b(base_row['vend'], c)}" if c in HIST else (s26("vend") if c == "2026" else f"={x('sga', c)}*{x('vend_p', c)}")))
    M.row("ga", "   Despesas gerais e administrativas", "R$ mm",
          vals=lambda c: (f"={b(base_row['ga'], c)}" if c in HIST else (s26("ga") if c == "2026" else f"={x('sga', c)}-{x('vend', c)}")))
    M.row("sga_chk", "   Check: natureza − função (histórico)", "R$ mm",
          vals=lambda c: (f"=ROUND({x('sga', c)}-{x('vend', c)}-{x('ga', c)},0)" if ("pessoal", c) in N else None), style="grey")
    M.blank()

    # ------------------------------------------------------------------ outras e equivalência
    M.sub("Outras receitas (despesas) operacionais e equivalência")
    M.row("oth", "Outras receitas (despesas) operacionais", "R$ mm",
          vals=lambda c: (f"={b(base_row['oth'], c)}" if c in HIST else (s26("oth") if c == "2026" else 0.0)), inp=PROJ)
    M.note("Histórico com eventos não recorrentes (haircut de fornecedores, créditos fiscais extemporâneos, impairment). Projeção: zero, salvo premissa.")
    M.row("eq", "Resultado de equivalência patrimonial", "R$ mm",
          vals=lambda c: (f"={b(base_row['eq'], c)}" if c in HIST else (s26("eq") if c == "2026" else 0.0)), inp=PROJ)
    M.blank()

    # ------------------------------------------------------------------ resultado financeiro
    M.sub("Resultado financeiro (por natureza, notas explicativas)")
    M.note("Saldos de referência: balanço histórico; na projeção, mantidos no último realizado até a projeção do balanço (provisório). "
           "Trimestres: taxa anual ÷ 4.")
    M.row("s_cx", "Caixa, equivalentes e aplicações (saldo de referência, início do período)", "R$ mm",
          vals=lambda c: (f"={b(base_row['cx'], c)}+{b(base_row['tvm'], c)}+{b(base_row['tvml'], c)}" if c in HIST else
                          (f"={x('s_cx', '3T26')}" if c in ("4T26", "2026") else f"={xp('s_cx', c)}")), style="grey")
    M.row("s_div", "Dívida bruta (saldo de referência)", "R$ mm",
          vals=lambda c: (f"={b(base_row['div'], c)}" if c in HIST else (f"={x('s_div', '3T26')}" if c in ("4T26", "2026") else f"={xp('s_div', c)}")), style="grey")
    M.row("s_arr", "Passivo de arrendamento (saldo de referência)", "R$ mm",
          vals=lambda c: (f"={b(base_row['arr'], c)}" if c in HIST else (f"={x('s_arr', '3T26')}" if c in ("4T26", "2026") else f"={xp('s_arr', c)}")),
          style="grey")
    fq = lambda c: "/4" if c == "4T26" else ""
    M.row("rf_tvm", "Rendimento de caixa e aplicações", "R$ mm",
          vals=lambda c: (N.get(("rf_tvm", c)) if c in HIST else
                          (s26("rf_tvm") if c == "2026" else f"={xp('s_cx', c)}*{x('cdi', '2026' if c == '4T26' else c)}*{x('rf_tvm_p', c)}{fq(c)}")),
          data=dat("rf_tvm"))
    M.row("rf_tvm_p", "   % do CDI", "%", vals=lambda c: (1.0 if c in PROJ else None), fmt=PCT, style="grey", inp=PROJ)
    for k, lab in (("rf_desc", "Descontos financeiros obtidos e atualização monetária"), ("rf_outras", "Outras receitas financeiras (variação cambial, AVP, haircut)")):
        M.row(k, lab, "R$ mm",
              vals=lambda c, k=k: (N.get((k, c)) if c in HIST else (s26(k) if c == "2026" else f"={x('rl', c)}*{x(k + '_p', c)}")), data=dat(k))
        M.row(k + "_p", "   % da receita líquida", "%",
              vals=lambda c, k=k: (f"=IFERROR({x(k, c)}/{x('rl', c)},0)" if (k, c) in N or c == "2026" else
                                   (f"={s9(k)}/{s9('rl')}" if c == "4T26" else (f"={xp(k + '_p', c)}" if c in P else None))),
              fmt=PCT, style="grey", inp=PROJ)
    M.row("recf", "Receitas financeiras", "R$ mm",
          vals=lambda c: (f"={x('rf_tvm', c)}+{x('rf_desc', c)}+{x('rf_outras', c)}" if ("rf_tvm", c) in N or c not in HIST else f"={b(base_row['recf'], c)}"),
          style="bold")
    M.row("df_juros", "Juros de empréstimos, debêntures, risco sacado e antecipação de recebíveis", "R$ mm",
          vals=lambda c: (N.get(("df_juros", c)) if c in HIST else
                          (s26("df_juros") if c == "2026" else f"=-{xp('s_div', c)}*{x('cdi', '2026' if c == '4T26' else c)}*{x('df_juros_p', c)}{fq(c)}")),
          data=dat("df_juros"))
    M.row("df_juros_p", "   custo da dívida, % do CDI (histórico: juros ÷ dívida de referência ÷ CDI não calculado)", "%",
          vals=lambda c: (1.28 if c in PROJ else None), fmt=PCT, style="grey", inp=PROJ)
    M.row("df_arr", "Encargos de arrendamento", "R$ mm",
          vals=lambda c: (N.get(("df_arr", c)) if c in HIST else
                          (s26("df_arr") if c == "2026" else f"=-{xp('s_arr', c)}*{x('df_arr_p', c)}{fq(c)}")),
          data=dat("df_arr"))
    M.row("df_arr_p", "   taxa implícita sobre o passivo de arrendamento (% a.a.)", "%",
          vals=lambda c: (f"=IFERROR(-{x('df_arr', c)}*{4 if c in Q else 1}/{xp('s_arr', c)},0)" if ("df_arr", c) in N and c != "2021" else
                          (f"=-{s9('df_arr')}*4/3/{x('s_arr', '2025')}" if c == "4T26" else
                           (f"=IFERROR(-{x('df_arr', c)}/{x('s_arr', '2025')},0)" if c == "2026" else (f"={xp('df_arr_p', c)}" if c in P else None)))),
          fmt=PCT, style="grey", inp=PROJ)
    M.row("df_outras", "Outras despesas financeiras (AVP, seguro garantia e fianças, impostos, outras)", "R$ mm",
          vals=lambda c: (N.get(("df_outras", c)) if c in HIST else (s26("df_outras") if c == "2026" else f"=-{x('rl', c)}*{x('df_outras_p', c)}")),
          data=dat("df_outras"))
    M.row("df_outras_p", "   % da receita líquida", "%",
          vals=lambda c: (f"=IFERROR(-{x('df_outras', c)}/{x('rl', c)},0)" if ("df_outras", c) in N or c == "2026" else
                          (f"=-{s9('df_outras')}/{s9('rl')}" if c == "4T26" else (f"={xp('df_outras_p', c)}" if c in P else None))),
          fmt=PCT, style="grey", inp=PROJ)
    M.row("despf", "Despesas financeiras", "R$ mm",
          vals=lambda c: (f"={x('df_juros', c)}+{x('df_arr', c)}+{x('df_outras', c)}" if ("df_juros", c) in N or c not in HIST else f"={b(base_row['despf'], c)}"),
          style="bold")
    M.row("rf_chk", "   Check: receitas e despesas financeiras × DRE (histórico)", "R$ mm",
          vals=lambda c: (f"=ROUND({x('recf', c)}-{b(base_row['recf'], c)},0)+ROUND({x('despf', c)}-{b(base_row['despf'], c)},0)" if c in HIST else None), style="grey")
    M.blank()

    # ------------------------------------------------------------------ IR/CS e descontinuadas
    M.sub("IR/CS e operações descontinuadas")
    M.row("lair", "Lucro (prejuízo) antes do IR/CS (DRE)", "R$ mm", vals=lambda c: f"={b(base_row['lair'], c)}", style="grey")
    M.row("irc", "IR/CS corrente", "R$ mm",
          vals=lambda c: (f"={b(base_row['irc'], c)}" if c in HIST else (s26("irc") if c == "2026" else f"=IF({x('lair', c)}>0,-{x('lair', c)}*{x('ir_p', c)},0)")))
    M.row("ir_p", "   alíquota efetiva: 34% × (1 − 30%), com compensação de prejuízo fiscal limitada a 30% do lucro", "%",
          vals=lambda c: (f"=IFERROR(-({x('irc', c)}+{x('ird', c)})/{x('lair', c)},0)" if c in HIST else (0.34 * 0.7 if c in PROJ else None)),
          fmt=PCT, style="grey", inp=PROJ)
    M.row("ird", "IR/CS diferido", "R$ mm", vals=lambda c: (f"={b(base_row['ird'], c)}" if c in HIST else (s26("ird") if c == "2026" else 0.0)), inp=PROJ)
    M.row("disc", "Resultado das operações descontinuadas (HNT, Uni.Co)", "R$ mm",
          vals=lambda c: (f"={b(base_row['disc'], c)}" if c in HIST else (s26("disc") if c == "2026" else 0.0)), inp=PROJ)
    M.blank()
    return M.layout()


# ----------------------------------------------------------------------------------------------- montagem
def build(out):
    N = load_notas()
    bw = load_workbook(BASE)
    bs = bw.active
    base_row = {"rl": 7, "cmv": 8, "lb": 9, "mb": 10, "vend": 11, "ga": 12, "eq": 13, "oth": 14, "ebit": 15, "recf": 16, "despf": 17, "rf": 18,
                "lair": 19, "irc": 20, "ird": 21, "llc": 22, "disc": 23, "ll": 24, "da": 26, "ebitda": 27,
                "cx": 34, "tvm": 35, "tvml": 46, "div": 105, "arr": 107}
    # 1ª passada: tamanho da seção de premissas para saber o deslocamento
    probe = premissas(N, base_row, 0)
    off = probe.end + 1 - 5
    M = premissas(N, base_row, off)

    wb = Workbook()
    ws = wb.active
    ws.title = bs.title
    last_col = 4 + len(KEYS) - 1                                   # R

    # cabeçalho (linhas 1-4) e bloco histórico deslocado
    for row in bs.iter_rows(min_row=1, max_row=bs.max_row):
        for c in row:
            if c.value is None and not c.has_style:
                continue
            r = c.row if c.row <= 4 else c.row + off
            nc = ws.cell(r, c.column)
            v = c.value
            if isinstance(v, str) and v.startswith("=") and c.row > 4:
                v = Translator(v, origin=c.coordinate).translate_formula(f"{c.column_letter}{r}")
            nc.value = v
            if c.has_style:
                nc.font, nc.fill, nc.border = copy.copy(c.font), copy.copy(c.fill), copy.copy(c.border)
                nc.number_format, nc.alignment = c.number_format, copy.copy(c.alignment)
    for r in (1, 2, 3):                                               # faixa do cabeçalho estendida às colunas projetadas
        src = bs.cell(r, 11)
        for k in ("4T26", "2026") + tuple(P):
            h = ws[f"{COL[k]}{r}"]
            h.fill, h.font, h.alignment = copy.copy(src.fill), copy.copy(src.font), copy.copy(src.alignment)
            if r == 3:
                h.value = LBL[k]
    ws["B4"] = "Realizado: 2021A-3T26 · Projetado: 4T26E-2031E (fundo cinza)"
    ws["B4"].font = FNOTE
    # faixas de seção do bloco histórico estendidas até a última coluna
    for r in range(5 + off, bs.max_row + off + 1):
        fill = ws.cell(r, 2).fill
        if fill is not None and fill.fill_type == "solid" and fill.fgColor.rgb in ("FF0C2842", "FFDCEBF7"):
            for cc in range(12, last_col + 1):
                ws.cell(r, cc).fill = copy.copy(fill)

    # seção de premissas
    M.write(ws, last_col)

    # DRE histórica: colunas projetadas ligadas às premissas
    br = lambda k: base_row[k] + off
    x = lambda k, c: f"{COL[c]}{M(k)}"
    dre_links = {"rl": "rl", "cmv": "cmv", "vend": "vend", "ga": "ga", "eq": "eq", "oth": "oth", "recf": "recf", "despf": "despf",
                 "irc": "irc", "ird": "ird", "disc": "disc"}
    for k in ("4T26", "2026") + tuple(P):
        c = COL[k]
        f = lambda key: f"{c}{br(key)}"
        cells = {
            "rl": f"={x('rl', k)}", "cmv": f"={x('cmv', k)}", "lb": f"={f('rl')}+{f('cmv')}", "mb": f"=IFERROR({f('lb')}/{f('rl')},0)",
            "vend": f"={x('vend', k)}", "ga": f"={x('ga', k)}", "eq": f"={x('eq', k)}", "oth": f"={x('oth', k)}",
            "ebit": f"={f('lb')}+{f('vend')}+{f('ga')}+{f('eq')}+{f('oth')}", "recf": f"={x('recf', k)}", "despf": f"={x('despf', k)}",
            "rf": f"={f('recf')}+{f('despf')}", "lair": f"={f('ebit')}+{f('rf')}", "irc": f"={x('irc', k)}", "ird": f"={x('ird', k)}",
            "llc": f"={f('lair')}+{f('irc')}+{f('ird')}", "disc": f"={x('disc', k)}", "ll": f"={f('llc')}+{f('disc')}",
            "da": f"=-{x('da', k)}", "ebitda": f"={f('ebit')}+{f('da')}"}
        for key, formula in cells.items():
            src = bs.cell(base_row[key], 11)                          # estilo da coluna 3T26 do arquivo base
            cell = ws[f"{c}{br(key)}"]
            cell.value = formula
            cell.number_format = src.number_format
            cell.font = Font(name=FN, size=10, bold=bool(src.font.b), italic=bool(src.font.i), color="FF000000")
    # fundo cinza nas colunas projetadas das linhas com valor
    for r in range(5, ws.max_row + 1):
        for k in PROJ + ["2026"]:
            cell = ws[f"{COL[k]}{r}"]
            if cell.value is not None and (cell.fill is None or cell.fill.fill_type is None):
                cell.fill = FILL_PROJ

    # colunas, painéis
    ws.column_dimensions["A"].width = 3.8
    ws.column_dimensions["B"].width = 78
    ws.column_dimensions["C"].width = 8
    for k in KEYS:
        ws.column_dimensions[COL[k]].width = 11
    ws.freeze_panes = "D5"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 80
    ws.row_dimensions[2].height = 18
    wb.save(out)
    if shutil.which("soffice"):
        tmp = tempfile.mkdtemp()
        shutil.copy(recalc(out, tmp), out)
        shutil.rmtree(tmp, ignore_errors=True)
    return out, M, off


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    p, M, off = build(a.out)
    print("ok", p, "| linhas de premissas:", M.end - 5, "| deslocamento do histórico:", off)
