"""Série trimestral resolvida da Raízen a partir das planilhas do RI.

Regra de precedência (conflito entre fontes): vale a planilha do trimestre mais recente.
    ITR2T27 (fundamentos 2T26/27) > HIST26 (série histórica até 4T26) > HIST25 (série histórica até 4T25)
A CVM (DFP) fica só para conciliação.

Ajuste de base: a planilha do 2T27 reapresenta 1T26 e 2T26 sem a Argentina (vendida em set/26, operação
descontinuada). Nos trimestres que vêm da série histórica, o consolidado inclui a Argentina; as linhas
"ex-Argentina" (prefixo x_) subtraem o segmento Argentina desses trimestres, para que o histórico fique na
mesma base da projeção.
"""
import csv
import collections
import os
import re
import unicodedata

HERE = os.path.dirname(os.path.abspath(__file__))
CSV = os.path.join(HERE, "raizen_ri_series_trimestrais.csv")
PRIORITY = ["ITR2T27", "HIST26", "HIST25"]
QUARTERS = [f"{q}T{y}" for y in range(23, 28) for q in (1, 2, 3, 4)][:-2]   # 1T23 .. 2T27

R, DIS, DISV, EAB, EABV, AGR, ARG, ARGV, OUT, INV, BP, DFC, DIV = (
    "RAÍZEN S.A", "DISTRIBUIÇÃO COMBUSTÍVEIS BR", "VOLUMES DISTRIBUIÇÃO COMBS BR", "ETANOL, AÇÚCAR E BIOENERGIA", "VOLUMES E PREÇOS EAB",
    "DADOS AGROINDUSTRIAIS", "DISTRIBUIÇÃO COMBUSTÍVEIS ARG", "VOLUMES DISTRIBUIÇÃO COMBS ARG", "OUTROS SEGMENTOS", "INVESTIMENTOS",
    "BP RAÍZEN S.A", "DFC CONSOLIDADO", "DÍVIDA LÍQUIDA")

# chave: (rótulo, unidade, tipo, {fonte: (aba, [linhas], sinal)})
# tipo: f = fluxo (soma), s = saldo (fim do período), a = média (ponderada no modelo)
def it(label, unit, kind, h26, itr=None, sign_itr=1):
    m = {"HIST26": (h26[0], h26[1] if isinstance(h26[1], list) else [h26[1]], 1)}
    if itr:
        m["ITR2T27"] = (itr[0], itr[1] if isinstance(itr[1], list) else [itr[1]], sign_itr)
    return (label, unit, kind, m)


ITEMS = collections.OrderedDict([
    # consolidado (como reportado)
    ("rev", it("Receita operacional líquida", "R$ mm", "f", (R, 8), (R, 8))),
    ("cpv", it("Custo dos produtos vendidos", "R$ mm", "f", (R, 9), (R, 9))),
    ("sell", it("Despesas com vendas", "R$ mm", "f", (R, 12), (R, 12))),
    ("ga", it("Despesas gerais e administrativas", "R$ mm", "f", (R, 13), (R, 13))),
    ("oth", it("Outras receitas (despesas) operacionais", "R$ mm", "f", (R, 14), (R, 14))),
    ("eq", it("Resultado de equivalência patrimonial", "R$ mm", "f", (R, 18), (R, 15))),
    ("rf", it("Resultado financeiro", "R$ mm", "f", (R, 16), (R, 16))),
    ("ir", it("IR/CS", "R$ mm", "f", (R, 19), (R, 17))),
    ("nci", it("Participação de não controladores", "R$ mm", "f", (R, 20))),
    ("disc", it("Operação descontinuada (Argentina)", "R$ mm", "f", (R, 999), (R, 19))),   # HIST26 não tem a linha: zero abaixo
    ("ll", it("Lucro (prejuízo) líquido", "R$ mm", "f", (R, 21), (R, 20))),
    ("da", it("Depreciação e amortização", "R$ mm", "f", (R, 30), (R, 30), -1)),
    ("ebit", it("EBIT", "R$ mm", "f", (R, 34), (R, 28))),
    ("ebitda", it("EBITDA", "R$ mm", "f", (R, 36), (R, 34))),
    ("ifrs15", it("IFRS 15 - ativos de contratos com clientes", "R$ mm", "f", (R, 38), (R, 35))),
    ("ifrs16", it("IFRS 16 - arrendamento", "R$ mm", "f", (R, 39), (R, 36))),
    ("bio", it("Efeitos do ativo biológico", "R$ mm", "f", (R, 40), (R, 37))),
    ("pont", it("Outros efeitos", "R$ mm", "f", (R, 41), (R, 38))),
    ("eaj", it("EBITDA ajustado", "R$ mm", "f", (R, 42), (R, 39))),
    # Distribuição BR
    ("c_vol", it("Volume vendido Brasil", "mi litros", "f", (DISV, 8), (DIS, 8))),
    ("c_v_et", it("Etanol", "mi litros", "f", (DISV, 9), (DIS, 9))),
    ("c_v_ga", it("Gasolina", "mi litros", "f", (DISV, 10), (DIS, 10))),
    ("c_v_di", it("Diesel", "mi litros", "f", (DISV, 11), (DIS, 11))),
    ("c_v_av", it("Aviação", "mi litros", "f", (DISV, 12), (DIS, 12))),
    ("c_v_ou", it("Outros produtos", "mi litros", "f", (DISV, 13), (DIS, 13))),
    ("c_postos", it("Postos Shell", "#", "s", (DISV, 14), (DIS, 14))),
    ("c_rev", it("Receita operacional líquida", "R$ mm", "f", (DIS, 8), (DIS, 19))),
    ("c_cpv", it("Custo do produto vendido", "R$ mm", "f", (DIS, 9), (DIS, 20))),
    ("c_sell", it("Despesas com vendas", "R$ mm", "f", (DIS, 11), (DIS, 22))),
    ("c_ga", it("Despesas gerais e administrativas", "R$ mm", "f", (DIS, 12), (DIS, 23))),
    ("c_oth", it("Outras receitas (despesas) operacionais", "R$ mm", "f", (DIS, 13), (DIS, 24))),
    ("c_eq", it("Equivalência patrimonial", "R$ mm", "f", (DIS, 14), (DIS, 25))),
    ("c_da", it("Depreciação e amortização", "R$ mm", "f", (DIS, 19), (DIS, 30), -1)),
    ("c_da_cpv", it("D&A no CPV", "R$ mm", "f", (DIS, 20), (DIS, 31), -1)),
    ("c_da_sell", it("D&A em vendas", "R$ mm", "f", (DIS, 21), (DIS, 32), -1)),
    ("c_da_ga", it("D&A em G&A", "R$ mm", "f", (DIS, 22), (DIS, 33), -1)),
    ("c_ebit", it("EBIT", "R$ mm", "f", (DIS, 23), (DIS, 34))),
    ("c_ebitda", it("EBITDA", "R$ mm", "f", (DIS, 25), (DIS, 36))),
    ("c_ifrs15", it("IFRS 15", "R$ mm", "f", (DIS, 26), (DIS, 37))),
    ("c_pont", it("Efeitos pontuais", "R$ mm", "f", (DIS, 27), (DIS, 38))),
    ("c_eaj", it("EBITDA ajustado", "R$ mm", "f", (DIS, 28), (DIS, 39))),
    # EAB
    ("e_cana", it("Cana moída", "mil t", "f", (AGR, 8), (EAB, 8))),
    ("e_canap", it("Cana moída própria", "mil t", "f", (AGR, 9), (EAB, 9))),
    ("e_canat", it("Cana moída de terceiros", "mil t", "f", (AGR, 10), (EAB, 10))),
    ("e_atr", it("ATR", "kg/t", "a", (AGR, 11), (EAB, 11))),
    ("e_tch", it("TCH cana própria", "t/ha", "a", (AGR, 12), (EAB, 12))),
    ("e_mix", it("Mix de produção: açúcar", "%", "a", (AGR, 14), (EAB, 14))),
    ("e_p_ac", it("Produção de açúcar", "mil t", "f", (AGR, 19), (EAB, 19))),
    ("e_p_et", it("Produção de etanol", "mil m³", "f", (AGR, 20), (EAB, 20))),
    ("e_p_e2g", it("Produção de E2G", "mil m³", "f", (AGR, 21), (EAB, 21))),
    ("e_p_aeq", it("Produção em açúcar equivalente", "mil t", "f", (AGR, 22), (EAB, 22))),
    ("e_v_ac", it("Venda de açúcar próprio", "mil t", "f", (EABV, 8), (EAB, 28))),
    ("e_v_et", it("Venda de etanol próprio", "mil m³", "f", (EABV, 9), (EAB, 29))),
    ("e_v_cg", it("Venda de energia própria", "mil MWh", "f", (EABV, 10), (EAB, 30))),
    ("e_v_aeq", it("Venda própria em açúcar equivalente", "mil t", "f", (EABV, 11), (EAB, 31))),
    ("e_x_ac", it("Preço médio do açúcar próprio", "R$/t", "a", (EABV, 13), (EAB, 33))),
    ("e_x_et", it("Preço médio do etanol próprio", "R$/m³", "a", (EABV, 14), (EAB, 34))),
    ("e_x_en", it("Preço médio da energia própria", "R$/MWh", "a", (EABV, 15), (EAB, 35))),
    ("e_rev", it("Receita operacional líquida", "R$ mm", "f", (EAB, 8), (EAB, 44))),
    ("e_r_ac", it("Receita de açúcar", "R$ mm", "f", (EAB, 9))),
    ("e_r_et", it("Receita de etanol", "R$ mm", "f", (EAB, 10))),
    ("e_r_en", it("Receita de energia elétrica", "R$ mm", "f", (EAB, 11))),
    ("e_r_ou", it("Outros produtos e serviços", "R$ mm", "f", (EAB, 12))),
    ("e_cpv", it("Custo dos produtos vendidos", "R$ mm", "f", (EAB, 13), (EAB, 49))),
    ("e_cc", it("Custo caixa por t de açúcar equivalente", "R$/t", "a", (EAB, 18), (EAB, 55))),
    ("e_sell", it("Despesas com vendas", "R$ mm", "f", (EAB, 20), (EAB, 57))),
    ("e_ga", it("Despesas gerais e administrativas", "R$ mm", "f", (EAB, 21), (EAB, 58))),
    ("e_oth", it("Outras receitas (despesas) operacionais", "R$ mm", "f", (EAB, 22), (EAB, 59))),
    ("e_eq", it("Equivalência patrimonial", "R$ mm", "f", (EAB, 23), (EAB, 60))),
    ("e_da", it("Depreciação e amortização", "R$ mm", "f", (EAB, 28), (EAB, 65), -1)),
    ("e_da_cpv", it("D&A no CPV", "R$ mm", "f", (EAB, 29), (EAB, 66), -1)),
    ("e_da_sga", it("D&A em vendas e G&A", "R$ mm", "f", (EAB, [30, 31]), (EAB, 67), -1)),
    ("e_ebit", it("EBIT", "R$ mm", "f", (EAB, 32), (EAB, 68))),
    ("e_ebitda", it("EBITDA", "R$ mm", "f", (EAB, 34), (EAB, 70))),
    ("e_ifrs16", it("IFRS 16 - arrendamento", "R$ mm", "f", (EAB, 35), (EAB, 71))),
    ("e_bio", it("Efeitos do ativo biológico", "R$ mm", "f", (EAB, 36), (EAB, 72))),
    ("e_pont", it("Efeitos pontuais", "R$ mm", "f", (EAB, 37), (EAB, 73))),
    ("e_eaj", it("EBITDA ajustado", "R$ mm", "f", (EAB, 38), (EAB, 74))),
    # Argentina (só série histórica; vendida em set/26)
    ("a_vol", it("Volume vendido Argentina", "mi litros", "f", (ARGV, 8))),
    ("a_rev", it("Receita operacional líquida", "R$ mm", "f", (ARG, 8))),
    ("a_cpv", it("Custo do produto vendido", "R$ mm", "f", (ARG, 9))),
    ("a_sell", it("Despesas com vendas", "R$ mm", "f", (ARG, 11))),
    ("a_ga", it("Despesas gerais e administrativas", "R$ mm", "f", (ARG, 12))),
    ("a_oth", it("Outras receitas (despesas) operacionais", "R$ mm", "f", (ARG, 13))),
    ("a_eq", it("Equivalência patrimonial", "R$ mm", "f", (ARG, 14))),
    ("a_da", it("Depreciação e amortização", "R$ mm", "f", (ARG, 19))),
    ("a_ebit", it("EBIT", "R$ mm", "f", (ARG, 23))),
    ("a_ebitda", it("EBITDA", "R$ mm", "f", (ARG, 25))),
    ("a_ifrs15", it("IFRS 15", "R$ mm", "f", (ARG, 26))),
    ("a_eaj", it("EBITDA ajustado", "R$ mm", "f", (ARG, 28))),
    # corporativo (série a partir do 1T24)
    ("k_gacorp", it("G&A corporativo", "R$ mm", "f", (OUT, 10))),
    ("k_eaj", it("EBITDA ajustado: outros segmentos e corporativo", "R$ mm", "f", (OUT, 16))),
    # investimentos
    ("i_tot", it("Capex consolidado", "R$ mm", "f", (INV, 8), (INV, 8))),
    ("i_e", it("Capex EAB", "R$ mm", "f", (INV, 12), (INV, 10))),
    ("i_e_rec", it("EAB: recorrente", "R$ mm", "f", (INV, 13), (INV, 11))),
    ("i_e_plant", it("EAB: plantio e tratos", "R$ mm", "f", (INV, 14), (INV, 12))),
    ("i_e_entr", it("EAB: entressafra", "R$ mm", "f", (INV, 15), (INV, 13))),
    ("i_e_agro", it("EAB: agroindustrial e SSMA", "R$ mm", "f", (INV, 16), (INV, 14))),
    ("i_e_exp", it("EAB: expansão e projetos", "R$ mm", "f", (INV, 17), (INV, 15))),
    ("i_c", it("Capex Distribuição BR", "R$ mm", "f", (INV, 22), (INV, 20))),
    ("i_c_rec", it("Distribuição: recorrente", "R$ mm", "f", (INV, 23), (INV, 21))),
    ("i_c_exp", it("Distribuição: expansão", "R$ mm", "f", (INV, 24), (INV, 22))),
    ("i_a", it("Capex Argentina", "R$ mm", "f", (INV, 26))),
    # balanço consolidado
    ("b_cash", it("Caixa e equivalentes (inclui TVM)", "R$ mm", "s", (BP, 9), (BP, 9))),
    ("b_restr", it("Caixa restrito", "R$ mm", "s", (BP, 10), (BP, 10))),
    ("b_cr", it("Duplicatas a receber (CP + LP)", "R$ mm", "s", (BP, [11, 21]), (BP, [11, 20]))),
    ("b_der", it("Derivativos ativos (CP + LP)", "R$ mm", "s", (BP, [12, 22]), (BP, [12, 21]))),
    ("b_est", it("Estoques", "R$ mm", "s", (BP, 13), (BP, 13))),
    ("b_bio", it("Ativos biológicos", "R$ mm", "s", (BP, 14), (BP, 14))),
    ("b_imp", it("Impostos e IR/CS a recuperar (CP + LP)", "R$ mm", "s", (BP, [15, 16, 23, 25]), (BP, [15, 16, 22, 24]))),
    ("b_pr", it("Partes relacionadas ativas (CP + LP)", "R$ mm", "s", (BP, [17, 24]), (BP, [17, 23]))),
    ("b_inv", it("Investimentos", "R$ mm", "s", (BP, 27), (BP, 26))),
    ("b_imob", it("Imobilizado", "R$ mm", "s", (BP, 28), (BP, 27))),
    ("b_int", it("Intangível", "R$ mm", "s", (BP, 29), (BP, 28))),
    ("b_at", it("Total do ativo", "R$ mm", "s", (BP, 32), (BP, 31))),
    ("b_forn", it("Fornecedores", "R$ mm", "s", (BP, 35), (BP, 34))),
    ("b_emp", it("Empréstimos e financiamentos (CP + LP)", "R$ mm", "s", (BP, [36, 44]), (BP, [35, 43]))),
    ("b_derp", it("Derivativos passivos (CP + LP)", "R$ mm", "s", (BP, [38, 45]), (BP, [37, 44]))),
    ("b_pl", it("Patrimônio líquido", "R$ mm", "s", (BP, 50), (BP, 49))),
    ("b_pt", it("Total do passivo e PL", "R$ mm", "s", (BP, 52), (BP, 51))),
    # fluxo de caixa
    ("f_cfo", it("Fluxo de caixa operacional", "R$ mm", "f", (DFC, 27), (DFC, 29))),
    ("f_wc", it("Variação de ativos e passivos (capital de giro)", "R$ mm", "f", (DFC, 25), (DFC, 25))),
    ("f_irp", it("IR e CS pagos", "R$ mm", "f", (DFC, 26), (DFC, 26))),
    ("f_capex", it("Capex", "R$ mm", "f", (DFC, 28), (DFC, 30))),
    ("f_sale", it("Venda de ativos", "R$ mm", "f", (DFC, 31), (DFC, 31))),
    ("f_cfi", it("Fluxo de caixa de investimento", "R$ mm", "f", (DFC, 33), (DFC, 35))),
    ("f_capt", it("Captação de dívida", "R$ mm", "f", (DFC, 34), (DFC, 36))),
    ("f_amort", it("Amortização de principal", "R$ mm", "f", (DFC, 35), (DFC, 37))),
    ("f_jur", it("Juros pagos", "R$ mm", "f", (DFC, 36), (DFC, 38))),
    ("f_divd", it("Dividendos e JCP", "R$ mm", "f", (DFC, 37), (DFC, 39))),
    ("f_arr", it("Arrendamentos pagos", "R$ mm", "f", (DFC, 39), (DFC, 40))),
    ("f_cff", it("Fluxo de caixa de financiamento", "R$ mm", "f", (DFC, 41), (DFC, 44))),
    ("f_mov", it("Variação de caixa", "R$ mm", "f", (DFC, 42), (DFC, 46))),
    # dívida
    ("d_me", it("Dívida em moeda estrangeira", "R$ mm", "s", (DIV, 8), (DIV, 8))),
    ("d_ml", it("Dívida em moeda local", "R$ mm", "s", (DIV, 21), (DIV, 20))),
    ("d_bruta", it("Dívida bruta", "R$ mm", "s", (DIV, 31), (DIV, 28))),
    ("d_caixa", it("Caixa e TVM (dívida líquida)", "R$ mm", "s", (DIV, 34), (DIV, 31))),
    ("d_derv", it("Derivativos de dívida e outros", "R$ mm", "s", (DIV, 35), (DIV, 32))),
    ("d_dl", it("Dívida líquida (RI)", "R$ mm", "s", (DIV, 36), (DIV, 33))),
])
ARG_OF = {"rev": "a_rev", "cpv": "a_cpv", "sell": "a_sell", "ga": "a_ga", "oth": "a_oth", "eq": "a_eq", "da": "a_da",
          "ebit": "a_ebit", "ebitda": "a_ebitda", "ifrs15": "a_ifrs15", "eaj": "a_eaj"}


def norm(s):
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9%/]+", " ", re.sub(r"[¹²³⁴]|\d$", "", s)).strip()


def load():
    raw = collections.defaultdict(dict)
    labels = {}
    for r in csv.DictReader(open(CSV, encoding="utf-8")):
        raw[(r["fonte"], r["aba"], int(r["linha"]))][r["periodo"]] = float(r["valor"])
        labels[(r["fonte"], r["aba"], int(r["linha"]))] = r["rotulo"]
    return raw, labels


def resolve():
    """Devolve (valores[item][trimestre], fonte[item][trimestre], conflitos)."""
    raw, labels = load()
    val, src, conf = collections.defaultdict(dict), collections.defaultdict(dict), []
    for key, (label, unit, kind, m) in ITEMS.items():
        per_src = {}
        for fonte, (aba, linhas, sg) in m.items():
            for q in QUARTERS:
                vs = [raw[(fonte, aba, ln)].get(q) for ln in linhas]
                if all(v is not None for v in vs):
                    per_src.setdefault(fonte, {})[q] = sg * sum(vs)
        for q in QUARTERS:
            cands = [(f, per_src[f][q]) for f in PRIORITY if f in per_src and q in per_src[f]]
            if not cands:
                continue
            val[key][q], src[key][q] = cands[0][1], cands[0][0]
            for f, v in cands[1:]:
                if abs(v - cands[0][1]) > max(0.5, 0.005 * abs(cands[0][1])):
                    conf.append((key, label, q, cands[0][0], cands[0][1], f, v))
    # HIST26 não tem a linha de operação descontinuada: zero nos trimestres da série histórica
    for q in QUARTERS:
        if q not in val["disc"] and q in val["ll"]:
            val["disc"][q], src["disc"][q] = 0.0, src["ll"][q]
    # linhas ex-Argentina do consolidado (x_): nos trimestres da série histórica, subtrai o segmento Argentina
    for k, ak in ARG_OF.items():
        for q in val[k]:
            if src[k][q] == "ITR2T27":
                val["x_" + k][q], src["x_" + k][q] = val[k][q], "ITR2T27"
            else:
                val["x_" + k][q] = val[k][q] - val[ak].get(q, 0.0)
                src["x_" + k][q] = src[k][q] + " − ARG"
    # não controladores: a planilha do 2T27 não abre a linha (já está no lucro reapresentado) -> zero nesses trimestres
    for q in val["ll"]:
        if src["ll"][q] == "ITR2T27":
            val["nci"][q], src["nci"][q] = 0.0, "ITR2T27"
    # EBIT da Argentina nos trimestres em que ela está dentro do consolidado (série histórica); no 2T27 ela vai para "descontinuada"
    for q in val["ebit"]:
        val["x_arg_ebit"][q] = val["a_ebit"].get(q, 0.0) if src["ebit"][q] != "ITR2T27" else 0.0
        src["x_arg_ebit"][q] = "HIST26" if src["ebit"][q] != "ITR2T27" else "ITR2T27 (em descontinuada)"
    # conflitos com a série FY24/25 (HIST25): comparação por rótulo, só para registro
    hist25 = collections.defaultdict(list)
    for (f, aba, ln), lab in labels.items():
        if f == "HIST25":
            hist25[norm(lab)].append((aba, ln))
    for key, (label, unit, kind, m) in ITEMS.items():
        aba, linhas, _ = m["HIST26"]
        if len(linhas) != 1:
            continue
        lab26 = norm(labels.get(("HIST26", aba, linhas[0]), ""))
        fam = aba.split()[0][:5]
        for (aba25, ln25) in hist25.get(lab26, []):
            if not aba25.startswith(fam) and not (fam == "VOLUM" and "DISTRIB" in aba25):
                continue
            for q, v25 in raw[("HIST25", aba25, ln25)].items():
                v = val[key].get(q)
                if v is not None and src[key].get(q) != "HIST25" and abs(v - v25) > max(0.5, 0.005 * abs(v)):
                    conf.append((key, label, q, src[key][q], v, "HIST25", v25))
            break
    return val, src, conf


if __name__ == "__main__":
    val, src, conf = resolve()
    print(len(val), "itens;", len(conf), "conflitos")
    by = collections.Counter((c[3], c[5]) for c in conf)
    print(by)
    for c in conf[:60]:
        print(c)
