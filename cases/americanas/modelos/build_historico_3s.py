"""Americanas: base histórica em formato de três demonstrações (DRE, balanço, fluxo de caixa), consolidado, R$ milhões.

Colunas: 2021A-2025A anuais · 1T26, 2T26, 3T26 trimestrais · 9M26.
Fonte de cada período = documento mais recente que o traz (vale a reapresentação):
  2021 DFP 2022 · 2022 DFP 2023 · 2023 DFP 2024 · 2024 DFP 2025 (HNT e Uni.Co descontinuadas) · 2025 balanço do ITR 3T26, DRE e fluxo da DFP 2025 ·
  2026 ITRs (DRE do trimestre como publicado; fluxo do trimestre = diferença dos acumulados; 9M26 do ITR 3T26).
Entrada: ../dados/americanas_3s_bruto.csv (gerado por ../dados/extrair_3s.py). Linhas mapeadas para um modelo único; o que não se encaixa vai para
"outros" da própria seção (os totais publicados conferem nas linhas de check).

Uso: python3 build_historico_3s.py [--out saida.xlsx]
"""
import argparse
import collections
import csv
import os
import re
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "ferramentas"))
from vision_xlsx import (F, FB, FG, FGREEN, FI, FILL_KEY, FILL_SEC, FILL_SUB, FSEC, FTITLE, NUM, NUM1, PCT, recalc, thin)  # noqa: E402

BRUTO = os.path.join(HERE, "..", "dados", "americanas_3s_bruto.csv")
OUT = os.path.join(HERE, "Americanas_historico_3_demonstracoes.xlsx")

COLS = ["2021", "2022", "2023", "2024", "2025", "1T26", "2T26", "3T26", "9M26"]
LBL = {"2021": "2021A", "2022": "2022A", "2023": "2023A", "2024": "2024A", "2025": "2025A", "1T26": "1T26", "2T26": "2T26", "3T26": "3T26", "9M26": "9M26"}
DFC_YTD = {"1T26": ("3M26", None), "2T26": ("6M26", "3M26"), "3T26": ("9M26", "6M26"), "9M26": ("9M26", None)}

# ----------------------------------------------------------------------------------------------- modelo de linhas
# (chave, rótulo, seção, padrões no rótulo publicado, prefixos de código CVM)
DRE = [("rl", "Receita operacional líquida", [r"^receita (operacional líquida|de venda)"], ["3.01"]),
       ("cmv", "Custo das mercadorias vendidas e serviços prestados", [r"custo"], ["3.02"]),
       ("vend", "Despesas com vendas", [r"^vendas$", r"despesas com vendas"], ["3.04.01"]),
       ("ga", "Despesas gerais e administrativas", [r"gerais e administrativas"], ["3.04.02"]),
       ("eq", "Resultado de equivalência patrimonial", [r"equivalência"], ["3.04.06"]),
       ("oth", "Outras receitas (despesas) operacionais", [r"^outras (receitas|despesas|\(despesas\))"], ["3.04.03", "3.04.04", "3.04.05"]),
       ("recf", "Receitas financeiras", [r"^receitas financeiras"], ["3.06.01"]),
       ("despf", "Despesas financeiras", [r"^despesas financeiras"], ["3.06.02"]),
       ("irc", "IR/CS corrente", [r"^correntes?$"], ["3.08.01"]),
       ("ird", "IR/CS diferido", [r"^diferidos?$"], ["3.08.02"]),
       ("disc", "Resultado das operações descontinuadas", [r"descontinuadas"], ["3.10.01"])]
DRE_REP = {"ebit": ([r"operacional antes do resultado financeiro"], ["3.05"]),
           "ll": ([r"^(lucro líquido \(prejuízo\)|prejuízo|lucro \(prejuízo\)|lucro líquido|lucro líquido \(prejuízo\))( do (exercício|período))?$"], ["3.11"])}

BPA = {"AC": [("cx", "Caixa e equivalentes de caixa", [r"^caixa e equivalentes"], ["1.01.01"]),
              ("tvm", "Títulos e valores mobiliários", [r"títulos e valores", r"aplicações financeiras"], ["1.01.02"]),
              ("cr", "Contas a receber de clientes", [r"contas a receber de clientes", r"^clientes$"], ["1.01.03.01"]),
              ("cra", "Contas a receber por alienação de ativos", [r"alienação de ativos"], []),
              ("est", "Estoques", [r"^estoques"], ["1.01.04"]),
              ("trec", "Tributos a recuperar", [r"^(impostos|tributos) a recuperar"], ["1.01.06.01.01"]),
              ("irr", "IR/CS a recuperar", [r"^imposto de renda e contribuição social$"], ["1.01.06.01.02"]),
              ("dant", "Despesas antecipadas", [r"despesas antecipadas"], ["1.01.07"]),
              ("held", "Ativos mantidos para venda (operações descontinuadas)", [r"mantidos para venda", r"operações descontinuadas"], ["1.01.08.02"]),
              ("oac", "Outros ativos circulantes", [], [])],
       "ANC": [("tvml", "Títulos e valores mobiliários", [r"títulos e valores", r"aplicações financeiras"], ["1.02.01.03", "1.02.01.01", "1.02.01.02"]),
               ("trecl", "Tributos a recuperar", [r"^(impostos|tributos) a recuperar"], []),
               ("cral", "Contas a receber por alienação de ativos", [r"alienação de ativos"], []),
               ("irrl", "IR/CS a recuperar", [r"^imposto de renda e contribuição social$"], []),
               ("irdif", "IR/CS diferidos", [r"diferidos?$"], ["1.02.01.07"]),
               ("dep", "Depósitos judiciais", [r"^depósitos? judiciais"], []),
               ("dantl", "Despesas antecipadas", [r"despesas antecipadas"], ["1.02.01.08"]),
               ("inv", "Investimentos", [r"^investimentos", r"coligadas"], ["1.02.02"]),
               ("imob", "Imobilizado", [r"^imobilizado"], ["1.02.03.01"]),
               ("intg", "Intangível", [r"^intangível"], ["1.02.04"]),
               ("rou", "Ativo de direito de uso", [r"direito de uso"], ["1.02.03.02"]),
               ("oanc", "Outros ativos não circulantes", [], [])]}
BPP = {"PC": [("forn", "Fornecedores", [r"^fornecedores"], ["2.01.02"]),
              ("rs", "Risco sacado", [r"risco sacado"], []),
              ("emp", "Empréstimos e financiamentos", [r"^empréstimos", r"^em moeda"], ["2.01.04.01"]),
              ("deb", "Debêntures", [r"^debêntures"], ["2.01.04.02"]),
              ("sal", "Salários, provisões e contribuições sociais", [r"salários"], ["2.01.01"]),
              ("trib", "Tributos a recolher", [r"tributos a recolher", r"^imposto sobre", r"^pis", r"parcelamento", r"^outros$"], ["2.01.03.01.02", "2.01.03.01.03",
                                                                                                                                 "2.01.03.01.04", "2.01.03.01.05", "2.01.03.01.06",
                                                                                                                                 "2.01.03.02", "2.01.03.03"]),
              ("irp", "IR/CS a pagar", [r"^imposto de renda e contribuição social( a pagar)?$"], ["2.01.03.01.01"]),
              ("prov", "Provisão para processos judiciais e contingências", [r"^provis"], ["2.01.06"]),
              ("adc", "Adiantamento recebido de clientes", [r"adiantamento recebido"], []),
              ("arr", "Passivo de arrendamento", [r"arrendamento"], []),
              ("divp", "Dividendos e participações propostos", [r"dividendos"], []),
              ("comb", "Contas a pagar por combinação de negócios", [r"combinaç"], []),
              ("pdisc", "Passivos associados a ativos mantidos para venda", [r"mantidos para venda", r"descontinuadas"], ["2.01.07"]),
              ("opc", "Outros passivos circulantes", [], [])],
       "PNC": [("fornl", "Fornecedores", [r"^fornecedores"], []),
               ("rsl", "Risco sacado", [r"risco sacado"], []),
               ("empl", "Empréstimos e financiamentos", [r"^empréstimos", r"^em moeda"], ["2.02.01.01"]),
               ("debl", "Debêntures", [r"^debêntures"], ["2.02.01.02"]),
               ("tribl", "Tributos a recolher", [r"tributos a recolher"], []),
               ("irdp", "IR/CS diferidos", [r"diferidos?$"], ["2.02.03"]),
               ("provl", "Provisão para processos judiciais e contingências", [r"^provisão para processos", r"^provisões"], ["2.02.04"]),
               ("arrl", "Passivo de arrendamento", [r"arrendamento"], []),
               ("plano", "Plano de assistência médica", [r"assistência médica"], []),
               ("combl", "Contas a pagar por combinação de negócios", [r"combinaç"], []),
               ("opnc", "Outros passivos não circulantes", [], [])],
       "PL": [("cap", "Capital social", [r"^capital social"], ["2.03.01"]),
              ("afac", "Adiantamento para futuro aumento de capital", [r"futuro aumento"], []),
              ("rcap", "Reservas de capital", [r"^reservas? de capital"], ["2.03.02"]),
              ("rluc", "Reservas de lucros", [r"^reservas? de lucro"], ["2.03.04"]),
              ("teso", "Ações em tesouraria", [r"tesouraria"], []),
              ("ora", "Outros resultados abrangentes", [r"outros resultados abrangentes"], ["2.03.06", "2.03.07", "2.03.08"]),
              ("pac", "Prejuízos acumulados", [r"prejuízos acumulados", r"lucros/prejuízos"], ["2.03.05"]),
              ("nci", "Participação de não controladores", [r"não controladores"], ["2.03.09"]),
              ("opl", "Outros", [], [])]}
BP_REP = {"tac": ([r"^total do ativo circulante"], ["1.01"]), "tat": ([r"^total do ativo$"], ["1"]),
          "tpc": ([r"^total do passivo circulante"], ["2.01"]), "tpnc": ([r"^total do passivo não circulante"], ["2.02"]),
          "tpl": ([r"^total do patrimônio líquido"], ["2.03"]), "tpt": ([r"^total do passivo e do patrimônio"], ["2"])}

DFC = {"OP": [("llc", "Lucro (prejuízo) das operações continuadas", [r"^(lucro|prejuízo|lucro líquido)\b(?!.*descontinuad)"], ["6.01.01.01"]),
              ("lld", "Resultado das operações descontinuadas", [r"^(lucro|prejuízo|ajuste ao resultado).*descontinuadas"], ["6.01.01.02"]),
              ("da", "Depreciação e amortização", [r"^depreciação"], []),
              ("irx", "IR/CS corrente e diferido", [r"^imposto de renda e contribuição social (corrente|diferido)"], []),
              ("jur", "Juros, variações monetárias e cambiais", [r"^juros(,| e) variações"], []),
              ("eqx", "Equivalência patrimonial", [r"equivalência"], []),
              ("pcon", "Constituição de provisão para contingências", [r"^constituição de provisão"], []),
              ("prev", "Reversão de provisão para contingências", [r"^reversão de provisão"], []),
              ("avp", "Ajuste a valor presente", [r"valor presente"], []),
              ("imp", "Impairment", [r"impairment"], []),
              ("pest", "Provisão para perdas nos estoques", [r"perdas nos estoques"], []),
              ("hair", "Haircut (reestruturação da dívida)", [r"haircut"], []),
              ("vj", "Ajuste a valor justo (combinação de negócios)", [r"valor justo"], []),
              ("aout", "Outros ajustes", [r"^outros$"], []),
              ("w_cr", "(Aumento) redução de contas a receber", [r"^contas a receber( de clientes)?$"], []),
              ("w_est", "(Aumento) redução de estoques", [r"^estoques"], []),
              ("w_trec", "(Aumento) redução de tributos a recuperar", [r"(impostos|tributos) a recuperar"], []),
              ("w_dant", "(Aumento) redução de despesas antecipadas", [r"despesas antecipadas"], []),
              ("w_dep", "(Aumento) redução de depósitos judiciais", [r"depósitos judiciais"], []),
              ("w_ocr", "(Aumento) redução de outras contas a receber", [r"outras contas a receber", r"demais contas a receber"], []),
              ("w_forn", "Aumento (redução) de fornecedores", [r"^fornecedores"], []),
              ("w_rs", "Aumento (redução) de risco sacado", [r"risco sacado"], []),
              ("w_sal", "Aumento (redução) de salários e encargos", [r"salários"], []),
              ("w_trib", "Aumento (redução) de tributos a recolher", [r"tributos a recolher", r"impostos, taxas e contribuições"], []),
              ("w_pr", "Partes relacionadas", [r"partes relacionadas", r"empresas ligadas"], []),
              ("w_oob", "Aumento (redução) de outras obrigações", [r"outras obrigações", r"demais contas a pagar"], []),
              ("cont", "Pagamento de contingências", [r"pagamento de contingências"], []),
              ("jpe", "Juros pagos sobre empréstimos e debêntures", [r"juros pagos sobre empréstimos", r"liquidação de juros sobre empréstimos"], []),
              ("jpa", "Juros pagos sobre arrendamentos", [r"juros pagos sobre arrendamentos", r"liquidação de juros sobre arrendamentos"], []),
              ("irpg", "IR/CS pagos", [r"imposto de renda.*pagos"], []),
              ("opd", "Atividades operacionais das operações descontinuadas", [r"^atividades operacionais.*descontinuadas"], []),
              ("oop", "Outros (não classificados)", [], [])],
       "INV": [("i_tvm", "Títulos e valores mobiliários e FIDC", [r"títulos e valores"], []),
               ("capex", "Aquisição de imobilizado e intangível", [r"aquisição de (imobilizado|intangível)", r"^imobilizado$", r"^intangível$"], []),
               ("i_cap", "Aumento de capital em controladas", [r"aumento de capital em (control|coligad)"], []),
               ("i_aq", "Aquisições de participações e combinações de negócios", [r"aquisições de participações", r"combinaç", r"ajuste de preço",
                                                                                   r"valor pago pelas aquisições"], []),
               ("i_alien", "Venda de ativos e controladas", [r"alienação", r"venda de controladas"], []),
               ("i_inc", "Caixa líquido incorporado", [r"caixa líquido incorporado"], []),
               ("i_div", "Dividendos recebidos", [r"dividendos recebidos"], []),
               ("i_disc", "Atividades de investimento das operações descontinuadas", [r"descontinuadas"], []),
               ("oinv", "Outros (não classificados)", [], [])],
       "FIN": [("f_capt", "Captações de empréstimos, financiamentos e debêntures", [r"captaç"], []),
               ("f_liq", "Liquidações e amortizações de dívida", [r"liquidaç", r"amortização extraordinária"], []),
               ("f_rs", "Risco sacado", [r"risco sacado"], []),
               ("f_arr", "Pagamentos de passivo de arrendamento", [r"arrendamento"], []),
               ("f_cap", "Aumento de capital e adiantamentos", [r"aumento de capital", r"futuro aumento"], []),
               ("f_teso", "Ações em tesouraria e plano de ações", [r"tesouraria", r"plano de ações"], []),
               ("f_div", "Dividendos pagos", [r"dividendos"], []),
               ("f_disc", "Atividades de financiamento das operações descontinuadas", [r"descontinuadas"], []),
               ("ofin", "Outros (não classificados)", [], [])]}
DFC_REP = {"cfo": ([r"^caixa líquido.*operaciona(?!.*continuadas)"], ["6.01"]), "cfi": ([r"^caixa líquido.*investimento(?!.*continuadas)"], ["6.02"]),
           "cff": ([r"^caixa líquido.*financiamento(?!.*continuadas)"], ["6.03"]),
           "dcx": ([r"^(aumento|redução|aumento \(redução\)) (de|em) caixa(?!.*descontinuad)"], ["6.05"]),
           "cxi": ([r"^saldo inicial"], ["6.05.01"]), "cxf": ([r"^saldo final"], ["6.05.02"]),
           "dcxd": ([r"caixa.*descontinuadas$"], [])}
SUBTOTAL = re.compile(r"^(total|caixa líquido (gerado|aplicado)|lucro bruto|resultado financeiro|lucro \(prejuízo\) antes|prejuízo antes|lucro antes|prejuízo ajustado|"
                      r"resultado bruto|resultado antes|resultado líquido|despesas/receitas|lucro \(prejuízo\) operacional|prejuízo operacional|"
                      r"atribuível|atribuído|prejuízo por ação|lucro.*por ação|demais rubricas|lucro/prejuízo consolidado|$)")
SUBTOTAL_DRE = re.compile(r"(operações continuadas|do exercício|do período)$")


def norm(s):
    return re.sub(r"\s+", " ", s.strip().lower())


def match(spec, label, code):
    """-> chave da linha do modelo (ou None)."""
    lab = norm(label)
    if code:
        for key, _, pats, cods in spec:
            if any(code == c or code.startswith(c + ".") for c in cods):
                return key
    for key, _, pats, cods in spec:
        if any(re.search(p, lab) for p in pats):
            return key
    return None


def rep_match(reps, label, code):
    lab = norm(label)
    for k, (pats, cods) in reps.items():
        if code and code in cods:
            return k
        if not code and any(re.search(p, lab) for p in pats):
            return k
    return None


# ----------------------------------------------------------------------------------------------- dados
def load():
    rows = list(csv.DictReader(open(BRUTO, encoding="utf-8")))
    src = collections.defaultdict(list)                       # (quadro, período) -> fontes
    for r in rows:
        if "original" in r["fonte"]:
            continue
        k = (r["quadro"], r["periodo"])
        if (r["fonte"], r["data_doc"]) not in src[k]:
            src[k].append((r["fonte"], r["data_doc"]))
    best = {k: max(v, key=lambda t: t[1])[0] for k, v in src.items()}
    vals = collections.defaultdict(float)                       # (quadro, período, chave) -> valor, fonte escolhida
    rep = {}                                                    # (quadro, período, total) -> valor publicado
    alt = collections.defaultdict(lambda: collections.defaultdict(float))  # (quadro, período, chave) -> {fonte: valor}
    unm = []
    for r in rows:
        q, per, lab, cd = r["quadro"], r["periodo"], r["linha"], r["codigo"]
        v = float(r["valor_rs_mm"])
        is_cvm = bool(cd)
        if is_cvm and r["folha"] != "1" and not ("original" in r["fonte"]):
            # contas não folha: só totais publicados
            reps = DRE_REP if q == "DRE" else (BP_REP if q in ("BPA", "BPP") else DFC_REP)
            k = rep_match(reps, lab, cd)
            if k and r["fonte"] == best.get((q, per)):
                rep[(q, per, k)] = v
            continue
        if q == "DRE":
            spec, reps = DRE, DRE_REP
        elif q == "BPA":
            spec, reps = BPA.get(r["secao"], []), BP_REP
        elif q == "BPP":
            spec, reps = BPP.get(r["secao"], []), BP_REP
        else:
            spec, reps = DFC.get(r["secao"], []), DFC_REP
        k_rep = rep_match(reps, lab, cd) if not is_cvm or cd in sum((c for _, c in reps.values()), []) else None
        if "original" in r["fonte"]:
            alt[(q, per, "orig:" + cd)][r["fonte"]] = v
            continue
        if k_rep:
            if r["fonte"] == best.get((q, per)):
                rep[(q, per, k_rep)] = v
            continue
        coded = is_cvm and any(cd == c or cd.startswith(c + ".") for _, _, _, cods in spec for c in cods)
        if not coded and (SUBTOTAL.match(norm(lab)) or (q == "DRE" and SUBTOTAL_DRE.search(norm(lab)) and "descontinuad" not in norm(lab))):
            continue
        if q == "DFC" and r["secao"] == "CX":
            continue
        key = match(spec, lab, cd)
        if key is None and q == "DRE":
            if abs(v) > 0.5 and r["fonte"] == best.get((q, per)):
                unm.append((r["fonte"], q, r["secao"], per, lab, v, "não usada"))
            continue
        if key is None:
            key = spec[-1][0] if spec else None
            if key is None:
                continue
            if abs(v) > 0.5 and r["fonte"] == best.get((q, per)) and not norm(lab).startswith(("outros", "outras obrigações", "outro")):
                unm.append((r["fonte"], q, r["secao"], per, lab, v, spec[-1][1]))
        alt[(q, per, key)][r["fonte"]] += v
        if r["fonte"] == best.get((q, per)):
            vals[(q, per, key)] += v
    return vals, rep, alt, best, unm


def per_value(vals, q, col, key):
    """Valor do período da coluna; fluxo trimestral de 2026 pela diferença dos acumulados."""
    if q == "DFC" and col in DFC_YTD:
        a, b = DFC_YTD[col]
        return vals.get((q, a, key), 0.0) - (vals.get((q, b, key), 0.0) if b else 0.0)
    return vals.get((q, col, key), 0.0)


def per_rep(rep, q, col, key):
    if q == "DFC" and col in DFC_YTD and key in ("cfo", "cfi", "cff", "dcx", "dcxd"):
        a, b = DFC_YTD[col]
        va = rep.get((q, a, key))
        return None if va is None else va - (rep.get((q, b, key), 0.0) if b else 0.0)
    if q == "DFC" and col in DFC_YTD and key == "cxi":
        a, b = DFC_YTD[col]
        return rep.get((q, b, "cxf")) if b else rep.get((q, a, "cxi"))
    if q == "DFC" and col in DFC_YTD and key == "cxf":
        return rep.get((q, DFC_YTD[col][0], "cxf"))
    return rep.get((q, col, key))


# ----------------------------------------------------------------------------------------------- planilha
def build(out):
    vals, rep, alt, best, unm = load()
    wb = Workbook()
    ws = wb.active
    ws.title = "3 Demonstrações"
    C = {c: CL(4 + i) for i, c in enumerate(COLS)}
    R = {}
    r = [7]

    def put(c, v, fmt=NUM, font=F):
        cell = ws[f"{C[c]}{r[0]}"]
        cell.value, cell.number_format, cell.font = v, fmt, font

    def sec(t):
        for cc in range(2, 4 + len(COLS)):
            ws.cell(r[0], cc).fill = FILL_SEC
        ws.cell(r[0], 2, t).font = FSEC
        r[0] += 1

    def sub(t):
        for cc in range(2, 4 + len(COLS)):
            ws.cell(r[0], cc).fill = FILL_SUB
        ws.cell(r[0], 2, t).font = FB
        r[0] += 1

    def line(key, lab, q, cols=COLS, style=F):
        R[key] = r[0]
        ws.cell(r[0], 2, lab).font = style
        for c in cols:
            v = per_value(vals, q, c, key)
            put(c, round(v, 1), font=FGREEN)
        r[0] += 1

    def formula(key, lab, f, style="bold", fmt=NUM, cols=COLS):
        R[key] = r[0]
        ws.cell(r[0], 2, lab).font = FB if style in ("bold", "key") else (FG if style == "grey" else F)
        for c in cols:
            put(c, f(c), fmt=fmt, font=FB if style in ("bold", "key") else (FI if style == "grey" else F))
        if style == "key":
            for cc in range(2, 4 + len(COLS)):
                ws.cell(r[0], cc).fill = FILL_KEY
                ws.cell(r[0], cc).border = Border(top=thin)
        r[0] += 1

    def check(key, lab, f, cols=COLS):
        formula(key, lab, f, style="grey", fmt=NUM1, cols=cols)

    x = lambda k, c: f"{C[c]}{R[k]}"
    ssum = lambda keys, c: "=" + "+".join(x(k, c) for k in keys)
    pub = lambda q, k, c: per_rep(rep, q, c, k)

    def published(key, lab, q, rk):
        R[key] = r[0]
        ws.cell(r[0], 2, lab).font = FG
        for c in COLS:
            v = pub(q, rk, c)
            if v is not None:
                put(c, round(v, 1), font=FGREEN)
        r[0] += 1

    # ------------------------------------------------------------------- DRE
    sec("1. Demonstração do resultado (consolidado)")
    line("rl", "Receita operacional líquida", "DRE", style=FB)
    line("cmv", "Custo das mercadorias vendidas e serviços prestados", "DRE")
    formula("lb", "Lucro bruto", lambda c: ssum(["rl", "cmv"], c))
    formula("mb", "   Margem bruta", lambda c: f"=IFERROR({x('lb', c)}/{x('rl', c)},0)", style="grey", fmt=PCT)
    line("vend", "Despesas com vendas", "DRE")
    line("ga", "Despesas gerais e administrativas", "DRE")
    line("eq", "Resultado de equivalência patrimonial", "DRE")
    line("oth", "Outras receitas (despesas) operacionais", "DRE")
    formula("ebit", "Lucro (prejuízo) operacional antes do resultado financeiro (EBIT)", lambda c: ssum(["lb", "vend", "ga", "eq", "oth"], c))
    line("recf", "Receitas financeiras", "DRE")
    line("despf", "Despesas financeiras", "DRE")
    formula("rf", "Resultado financeiro", lambda c: ssum(["recf", "despf"], c))
    formula("lair", "Lucro (prejuízo) antes do IR/CS", lambda c: ssum(["ebit", "rf"], c))
    line("irc", "IR/CS corrente", "DRE")
    line("ird", "IR/CS diferido", "DRE")
    formula("llc", "Lucro (prejuízo) das operações continuadas", lambda c: ssum(["lair", "irc", "ird"], c))
    line("disc", "Resultado das operações descontinuadas", "DRE")
    formula("ll", "Lucro líquido (prejuízo) do período", lambda c: ssum(["llc", "disc"], c), style="key")
    sub("Memo")
    formula("m_da", "Depreciação e amortização (fluxo de caixa)", lambda c: f"={x('da', c)}" if False else "=0", style="grey")
    formula("m_ebitda", "EBITDA (EBIT + D&A)", lambda c: "=0", style="bold")
    published("p_ebit", "EBIT publicado", "DRE", "ebit")
    published("p_ll", "Lucro líquido publicado", "DRE", "ll")
    check("k_dre", "Check: EBIT e lucro × publicados", lambda c: f"=ROUND(N({x('ebit', c)})-N({x('p_ebit', c)}),0)+ROUND({x('ll', c)}-N({x('p_ll', c)}),0)")
    r[0] += 1

    # ------------------------------------------------------------------- BALANÇO
    sec("2. Balanço patrimonial (consolidado, fim do período)")
    BPC = [c for c in COLS if c != "9M26"]
    sub("Ativo circulante")
    for k, lab, _, _ in BPA["AC"]:
        line(k, lab, "BPA", cols=BPC)
    formula("tac", "Total do ativo circulante", lambda c: ssum([k for k, *_ in BPA["AC"]], c), cols=BPC)
    sub("Ativo não circulante")
    for k, lab, _, _ in BPA["ANC"]:
        line(k, lab, "BPA", cols=BPC)
    formula("tanc", "Total do ativo não circulante", lambda c: ssum([k for k, *_ in BPA["ANC"]], c), cols=BPC)
    formula("tat", "TOTAL DO ATIVO", lambda c: ssum(["tac", "tanc"], c), style="key", cols=BPC)
    sub("Passivo circulante")
    for k, lab, _, _ in BPP["PC"]:
        line(k, lab, "BPP", cols=BPC)
    formula("tpc", "Total do passivo circulante", lambda c: ssum([k for k, *_ in BPP["PC"]], c), cols=BPC)
    sub("Passivo não circulante")
    for k, lab, _, _ in BPP["PNC"]:
        line(k, lab, "BPP", cols=BPC)
    formula("tpnc", "Total do passivo não circulante", lambda c: ssum([k for k, *_ in BPP["PNC"]], c), cols=BPC)
    sub("Patrimônio líquido")
    for k, lab, _, _ in BPP["PL"]:
        line(k, lab, "BPP", cols=BPC)
    formula("tpl", "Total do patrimônio líquido", lambda c: ssum([k for k, *_ in BPP["PL"]], c), cols=BPC)
    formula("tpt", "TOTAL DO PASSIVO E DO PATRIMÔNIO LÍQUIDO", lambda c: ssum(["tpc", "tpnc", "tpl"], c), style="key", cols=BPC)
    published("p_tat", "Ativo total publicado", "BPA", "tat")
    check("k_bp", "Check: ativo − (passivo + PL) e ativo × publicado", lambda c: f"=ROUND({x('tat', c)}-{x('tpt', c)},0)+ROUND({x('tat', c)}-N({x('p_tat', c)}),0)",
          cols=BPC)
    sub("Memo")
    formula("m_div", "Dívida bruta (empréstimos + debêntures, CP + LP)", lambda c: ssum(["emp", "deb", "empl", "debl"], c), cols=BPC)
    formula("m_dl", "Dívida líquida (dívida bruta − caixa − TVM)", lambda c: f"={x('m_div', c)}-{x('cx', c)}-{x('tvm', c)}-{x('tvml', c)}", cols=BPC)
    formula("m_arr", "Passivo de arrendamento (CP + LP)", lambda c: ssum(["arr", "arrl"], c), style="line", cols=BPC)
    formula("m_rs", "Risco sacado (CP + LP)", lambda c: ssum(["rs", "rsl"], c), style="line", cols=BPC)
    formula("m_wc", "Capital de giro (clientes + estoques − fornecedores − risco sacado)",
            lambda c: f"={x('cr', c)}+{x('est', c)}-{x('forn', c)}-{x('fornl', c)}-{x('m_rs', c)}", style="line", cols=BPC)
    r[0] += 1

    # ------------------------------------------------------------------- DFC
    sec("3. Demonstração dos fluxos de caixa (consolidado; 2026 trimestral = diferença dos acumulados)")
    sub("Atividades operacionais")
    for k, lab, _, _ in DFC["OP"]:
        line(k, lab, "DFC")
    formula("cfo", "Caixa líquido das atividades operacionais", lambda c: ssum([k for k, *_ in DFC["OP"]], c))
    sub("Atividades de investimento")
    for k, lab, _, _ in DFC["INV"]:
        line(k, lab, "DFC")
    formula("cfi", "Caixa líquido das atividades de investimento", lambda c: ssum([k for k, *_ in DFC["INV"]], c))
    sub("Atividades de financiamento")
    for k, lab, _, _ in DFC["FIN"]:
        line(k, lab, "DFC")
    formula("cff", "Caixa líquido das atividades de financiamento", lambda c: ssum([k for k, *_ in DFC["FIN"]], c))
    formula("dcx", "Aumento (redução) de caixa e equivalentes", lambda c: ssum(["cfo", "cfi", "cff"], c), style="key")
    published("p_cxi", "Saldo inicial de caixa e equivalentes", "DFC", "cxi")
    published("p_cxf", "Saldo final de caixa e equivalentes", "DFC", "cxf")
    published("p_dcxd", "Variação de caixa das operações descontinuadas (fora do saldo)", "DFC", "dcxd")
    published("p_cfo", "Caixa operacional publicado", "DFC", "cfo")
    published("p_cfi", "Caixa de investimento publicado", "DFC", "cfi")
    published("p_cff", "Caixa de financiamento publicado", "DFC", "cff")
    check("k_dfc", "Check: atividades × publicadas", lambda c: "=" + "+".join(f"ROUND({x(a, c)}-N({x('p_' + a, c)}),0)" for a in ("cfo", "cfi", "cff")))
    sub("Memo")
    formula("m_fcf", "Fluxo de caixa livre após arrendamentos (operacional + capex + arrendamentos pagos)",
            lambda c: f"={x('cfo', c)}+{x('capex', c)}+{x('f_arr', c)}", style="bold")
    # memo de D&A e EBITDA na DRE
    for c in COLS:
        ws[f"{C[c]}{R['m_da']}"].value = f"={x('da', c)}"
        ws[f"{C[c]}{R['m_ebitda']}"].value = f"={x('ebit', c)}+{x('m_da', c)}"
    r[0] += 1
    R["chk"] = r[0]
    ws.cell(r[0], 2, "Soma dos checks (deve ser zero)").font = FB
    ws.cell(r[0], 3).value = "=" + "+".join(f"SUMPRODUCT(ABS({C[COLS[0]]}{R[k]}:{C[COLS[-1]]}{R[k]}))" for k in ("k_dre", "k_bp", "k_dfc"))
    ws.cell(r[0], 3).number_format, ws.cell(r[0], 3).font = NUM1, FB

    # cabeçalho
    ws["B2"] = "Americanas S.A. | Base histórica em três demonstrações (consolidado, R$ milhões)"
    ws["B2"].font = FTITLE
    ws["B3"] = ("Fonte de cada coluna: documento mais recente que traz o período (vale a reapresentação). Linhas como publicadas, agrupadas num modelo único; "
                "verde = dado, preto = fórmula. Ver abas Fontes, Conflitos e Não classificados.")
    ws["B3"].font = FI
    srcs = {c: (best.get(("DRE", c)) or best.get(("BPA", c)) or "") for c in COLS}
    srcs.update({"1T26": "ITR 1T26 (PDF)", "2T26": "ITR 2T26 (PDF)", "3T26": "ITR 3T26 (PDF)", "9M26": "ITR 3T26 (PDF)",
                 "2025": "BP: ITR 3T26 · DRE/DFC: DFP 2025 (CVM)"})
    for c in COLS:
        h = ws[f"{C[c]}5"]
        h.value, h.font, h.fill, h.alignment = LBL[c], FB, FILL_SUB, Alignment(horizontal="right")
        s = ws[f"{C[c]}6"]
        s.value, s.font, s.alignment = srcs[c].replace(" (PDF)", "").replace(" (CVM)", "*"), FG, Alignment(horizontal="right", wrap_text=True)
        ws.column_dimensions[C[c]].width = 12
    ws.row_dimensions[6].height = 30
    ws["B5"], ws["B6"] = "R$ milhões", "Fonte (* = dados abertos da CVM; PDF não enviado)"
    ws["B5"].font, ws["B6"].font = FB, FG
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 72
    ws.column_dimensions["C"].width = 8
    ws.freeze_panes = "D7"
    ws.sheet_view.showGridLines = False

    # Fontes
    wf = wb.create_sheet("Fontes")
    wf["B2"], wf["B2"].font = "Fonte usada por demonstração e período", FTITLE
    hdr = ["Demonstração", "Período", "Fonte usada", "Outras fontes com o mesmo período"]
    for j, h in enumerate(hdr):
        cc = wf.cell(4, 2 + j, h)
        cc.font, cc.fill = FB, FILL_SUB
    rr = 5
    allsrc = collections.defaultdict(set)
    for (q, per, k), d in alt.items():
        for f in d:
            allsrc[(q, per)].add(f)
    for (q, per), f in sorted(best.items()):
        wf.cell(rr, 2, q).font = F
        wf.cell(rr, 3, per).font = F
        wf.cell(rr, 4, f).font = F
        wf.cell(rr, 5, " | ".join(sorted(allsrc[(q, per)] - {f}))).font = FG
        rr += 1
    rr += 1
    notes = ["DFP 2022 (PDF): 2021 reapresentado (fraude); valores publicados em R$ mil, convertidos para R$ milhões.",
             "DFP 2021 (PDF) enviada é a versão original, anterior à reapresentação: usada só na aba Conflitos.",
             "2024: a DFP 2025 reapresenta a DRE e o fluxo sem HNT e Uni.Co (operações descontinuadas); a DFP 2024 (PDF) trazia o consolidado anterior.",
             "2025: balanço de dez/25 do ITR 3T26 (mais recente); DRE e fluxo de 2025 da DFP 2025 pelos dados abertos da CVM (PDF da DFP 2025 não enviado).",
             "2026: DRE trimestral como publicada em cada ITR; 9M26 do ITR 3T26 (a soma dos trimestres pode diferir por reclassificações); fluxo trimestral = "
             "diferença dos acumulados de 3M, 6M e 9M."]
    for n in notes:
        wf.cell(rr, 2, n).font = FI
        rr += 1
    for col, w in zip("BCDE", [14, 10, 34, 80]):
        wf.column_dimensions[col].width = w

    # Conflitos
    wc = wb.create_sheet("Conflitos")
    wc["B2"], wc["B2"].font = "Mesmo período em documentos diferentes (vale o mais recente)", FTITLE
    hdr = ["Demonstração", "Período", "Linha", "Fonte usada", "Valor usado", "Outra fonte", "Valor", "Diferença"]
    for j, h in enumerate(hdr):
        cc = wc.cell(4, 2 + j, h)
        cc.font, cc.fill = FB, FILL_SUB
    names = {k: lab for spec in [DRE] + list(BPA.values()) + list(BPP.values()) + list(DFC.values()) for k, lab, *_ in spec}
    rr = 5
    for (q, per, k), d in sorted(alt.items()):
        if k.startswith("orig:"):
            continue
        b = best.get((q, per))
        if b not in d:
            continue
        for f, v in d.items():
            if f != b and abs(v - d[b]) > 0.5:
                for j, vv in enumerate([q, per, names.get(k, k), b, round(d[b], 1), f, round(v, 1), round(d[b] - v, 1)]):
                    cc = wc.cell(rr, 2 + j, vv)
                    cc.font = F
                    if isinstance(vv, float):
                        cc.number_format = NUM
                rr += 1
    rr += 1
    cc = wc.cell(rr, 2, "2021: DFP original (mar/22, antes da reapresentação) × DFP 2022 reapresentada (nov/23)")
    cc.font, cc.fill = FB, FILL_SUB
    rr += 1
    orig = {k[2][5:]: list(d.values())[0] for k, d in alt.items() if k[2].startswith("orig:")}
    comp = [("Ativo total", "1", lambda: per_rep(rep, "BPA", "2021", "tat")),
            ("Empréstimos, financiamentos e debêntures (CP)", "2.01.04", lambda: vals[("BPP", "2021", "emp")] + vals[("BPP", "2021", "deb")]),
            ("Patrimônio líquido", "2.03", lambda: per_rep(rep, "BPP", "2021", "tpl")),
            ("Receita líquida", "3.01", lambda: vals[("DRE", "2021", "rl")]),
            ("EBIT", "3.05", lambda: per_rep(rep, "DRE", "2021", "ebit")),
            ("Lucro líquido", "3.11", lambda: per_rep(rep, "DRE", "2021", "ll")),
            ("Caixa operacional", "6.01", lambda: per_rep(rep, "DFC", "2021", "cfo"))]
    for j, h in enumerate(["Item", "Original", "Reapresentado", "Diferença"]):
        c2 = wc.cell(rr, 2 + j, h)
        c2.font = FB
    rr += 1
    for lab, cd, f in comp:
        o, n = orig.get(cd), f()
        for j, vv in enumerate([lab, o, n, (n - o) if (o is not None and n is not None) else None]):
            c2 = wc.cell(rr, 2 + j, round(vv, 1) if isinstance(vv, float) else vv)
            c2.font = F
            c2.number_format = NUM
        rr += 1
    for col, w in zip("BCDEFGHI", [12, 10, 50, 22, 12, 26, 12, 12]):
        wc.column_dimensions[col].width = w

    # Não classificados
    wn = wb.create_sheet("Não classificados")
    wn["B2"], wn["B2"].font = "Linhas publicadas que caíram em 'outros' da seção (para revisão)", FTITLE
    for j, h in enumerate(["Fonte", "Demonstração", "Seção", "Período", "Linha publicada", "Valor", "Alocada em"]):
        cc = wn.cell(4, 2 + j, h)
        cc.font, cc.fill = FB, FILL_SUB
    for i, u in enumerate(unm):
        for j, vv in enumerate(u):
            wn.cell(5 + i, 2 + j, vv).font = F
    for col, w in zip("BCDEFGH", [26, 12, 8, 8, 60, 10, 34]):
        wn.column_dimensions[col].width = w
    wb.save(out)
    return out, unm


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    p, unm = build(a.out)
    import shutil
    import tempfile
    if shutil.which("soffice"):                       # grava com os valores calculados (pré-visualização e leitura sem Excel)
        tmp = tempfile.mkdtemp()
        shutil.copy(recalc(p, tmp), p)
        shutil.rmtree(tmp, ignore_errors=True)
    print("ok", p, "| não classificados:", len(unm))
