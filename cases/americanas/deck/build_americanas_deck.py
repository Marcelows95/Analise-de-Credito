"""Deck de comitê da Americanas (debêntures da 22ª emissão) no padrão Vision Brazil (decks Oncoclínicas / Raízen).

Foco nas debêntures e nos preços de aquisição, não no balanço. Roteiro:
  1. Overview da companhia  2. Overview da RJ  3. Plano (classe III e novas debêntures)  4. Causas da crise e momento atual
  5. Debêntures emitidas e secundário  6. Recovery do credor pré-RJ  7. Precificação e retorno (AMERE2 e AMERF2)
  Anexo: DRE, balanço e fluxo de caixa históricos; metodologia e fontes.

Uso:
    PPTX_SKILL=<dir do skill pptx> python3 build_americanas_deck.py [--px <precificação v3 ajustada.xlsx>] [--out deck.pptx]

Reaproveita as classes de slide do deck da Raízen (cases/raizen/deck/build_raizen_deck.py) e o template Alliança v5 (fora do git).
Os números de recovery e precificação vêm dos valores calculados (cache do Excel) da planilha de precificação v3 ajustada pelo usuário.
"""
import argparse
import csv
import importlib.util
import os
import tempfile

import openpyxl
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.text import PP_ALIGN

HERE = os.path.dirname(os.path.abspath(__file__))
CASE = os.path.abspath(os.path.join(HERE, ".."))
ROOT = os.path.abspath(os.path.join(CASE, "..", ".."))

_spec = importlib.util.spec_from_file_location("rz", os.path.join(ROOT, "cases", "raizen", "deck", "build_raizen_deck.py"))
rz = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(rz)
Deck, structure, br = rz.Deck, rz.structure, rz.br
NAVY, GREY, TXT, LIGHT, LBLUE, MID, GREEN, RED, WHITE = rz.NAVY, rz.GREY, rz.TXT, rz.LIGHT, rz.LBLUE, rz.MID, rz.GREEN, rz.RED, rz.WHITE
PALE = RGBColor(0xA9, 0xC4, 0xE0)
L, C = PP_ALIGN.LEFT, PP_ALIGN.CENTER

PX = os.path.join(CASE, "modelos", "base", "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v3_ajustado.xlsx")
H3S = os.path.join(CASE, "modelos", "Americanas_historico_3_demonstracoes.xlsx")
REL = os.path.join(CASE, "dados", "americanas_releases.csv")
EVT = os.path.join(CASE, "dados", "americanas_22a_eventos.csv")


def low(gf):
    gf.chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    return gf


def pct(v, d=1):
    return br(v, d, pct=True)


def load(px):
    D = {}
    wb = openpyxl.load_workbook(px, data_only=True)
    D["res"] = wb["Resumo"]
    D["E"], D["F"], D["rec"] = wb["Model AMERE2"], wb["Model AMERF2"], wb["Recovery RJ"]
    h = openpyxl.load_workbook(H3S, data_only=True)["3 Demonstrações"]
    cols = {h.cell(5, c).value: c for c in range(4, 13) if h.cell(5, c).value}
    lab = {}
    for r in range(8, h.max_row + 1):
        v = h.cell(r, 2).value
        if v and v not in lab:
            lab[v] = r
        elif v:
            lab[v + "#2"] = r
    D["h"], D["hcols"], D["hrows"] = h, cols, lab
    rel = {}
    for r in csv.DictReader(open(REL, encoding="utf-8")):
        rel[(r["item"], r["periodo"])] = float(r["valor_rs_mm"])
    D["rel"] = rel
    D["evt"] = list(csv.DictReader(open(EVT, encoding="utf-8")))
    return D


def build(template, px, out):
    D = load(px)
    res, E, F, rec, rel = D["res"], D["E"], D["F"], D["rec"], D["rel"]
    R = lambda r, c=3: res.cell(r, c).value          # Resumo: C = AMERE2, D = AMERF2
    RC = lambda r, c: rec.cell(r, c).value           # Recovery RJ
    N_CONTENT, N_APP = 15, 4
    work = tempfile.mkdtemp()
    base = structure(template, N_CONTENT, N_APP, work)
    prs = Presentation(base)
    dk = Deck(prs)
    slides = list(prs.slides)
    cover, content, app_content = slides[0], slides[1:1 + N_CONTENT], slides[2 + N_CONTENT:2 + N_CONTENT + N_APP]
    it = iter(content + app_content)

    # ------------------------------------------------------------------ capa
    for sh in cover.shapes:
        if sh.name == "CaixaDeTexto 7":
            runs = [r for p in sh.text_frame.paragraphs for r in p.runs]
            texts = ["Americanas", "Debêntures da 22ª emissão: recovery e precificação"]
            for i, r in enumerate(runs):
                r.text = texts[i] if i < len(texts) else ""
        if sh.name == "CaixaDeTexto 2":
            rr = [r for p in sh.text_frame.paragraphs for r in p.runs]
            for i, r in enumerate(rr):
                r.text = "Dez/2026" if i == 0 else ""
    dk.n = 1

    pE, pF = R(21, 3), R(21, 4)
    # ------------------------------------------------------------------ sumário executivo
    s = dk.prep(next(it), "Sumário executivo",
                f"A {pct(pE, 0)} do PU PAR, as debêntures pagam a TIR-alvo mesmo com 50% de chance de default; o risco é a geração de caixa da companhia até 2028-29",
                "Fontes | Vision, precificação da 22ª emissão v3 (abas Resumo, Model e Recovery RJ); ITR 3T26; Plano de RJ (16/07/2024); SND/B3.")
    kp = [(pct(R(31, 3)), "TIR esperada AMERE2"), (pct(R(31, 4)), "TIR esperada AMERF2"),
          (pct(R(38, 3)), "Preço máx. AMERE2 (TIR 20%)"), (pct(R(38, 4)), "Preço máx. AMERF2 (TIR 20%)"),
          (pct(RC(22, 3)), "Recovery pré-RJ só debêntures"), (pct(RC(62, 3)), "Recovery pré-RJ pacote II")]
    for i, (v, l) in enumerate(kp):
        dk.kpi(s, 0.53 + i * 2.07, 1.55, 1.92, v, l)
    dk.card(s, 0.53, 2.8, 6.05, 3.95, "Tese", [
        "RJ encerrada em 19/10/2026. A Americanas saiu com dívida bruta de R$ 2,3 bi, quase toda nas debêntures da 22ª emissão (128% do CDI; AMERE2 em jul/28 e AMERF2 em jul/29).",
        "Carência acabou em jul/26: o 1º cupom (R$ 88 mi) foi pago em 26/10/2026. A partir daí são ~R$ 85 mi por trimestre de juros com EBITDA ajustado de R$ 213 mi em 9M26 e caixa de ~R$ 0,45 bi (mais R$ 0,7 bi de recebíveis de cartão).",
        "AMERE2 tem prioridade no cash sweep das UPIs e nas garantias (ações de Uni.Co e HNT) e já recebeu R$ 1,83/deb em amortizações extraordinárias. Fora disso, concorre pari passu com a AMERF2.",
        f"Para o credor pré-RJ que ficou só com debêntures, o recovery foi de {pct(RC(22, 3), 0)}-{pct(RC(22, 4), 0)} do crédito na entrega (IPCA + 20%). Com o pacote da Opção II (ações + debêntures), foi de {pct(RC(62, 3), 0)}.",
    ], size=10.5)
    dk.card(s, 6.78, 2.8, 6.0, 3.95, "Recomendação (preliminar)", [
        [("Preço-teto de ~65% do PU PAR ", {"bold": True}), (f"para as duas séries (TIR esperada de 20% com 50% de default em jul/27 e recovery de 50%; ref.: {pct(R(38, 3), 0)} e {pct(R(38, 4), 0)}).", {})],
        [("Preferência pela AMERE2: ", {"bold": True}), ("prazo menor (jul/28), prioridade no sweep e nas garantias; a AMERF2 só compensa com desconto maior.", {})],
        [("Preço de referência: ", {"bold": True}), (f"{pct(pE, 0)} do PU PAR (R$ {br(R(22, 3), 2)} e R$ {br(R(22, 4), 2)} por debênture) é premissa da planilha, a confirmar com os negócios do secundário (seção 5).", {})],
        [("Monitorar: ", {"bold": True}), ("cupons trimestrais (jan/abr/jul/out), cash sweep da venda da HNT e recebíveis da Uni.Co, cesta de dívida nova (R$ 750 mi) e cross-default acima de R$ 50 mi.", {})],
    ], size=10.5)

    # ------------------------------------------------------------------ 1. overview da companhia
    s = dk.prep(next(it), "1. Overview da Companhia | Americanas",
                "Varejista de 95 anos que perdeu dois terços do GMV desde a fraude e hoje é, essencialmente, uma rede de lojas físicas",
                "Fontes | ITR 3T26 (nota 1); releases de resultados 2022-3T26; CVM (DFP/ITR, reapresentados). EBITDA ajustado conforme release (com IFRS 16).")
    dk.text(s, "AMERICANAS S.A. | AMER3", 0.53, 1.5, 5.9, 0.3, 16, NAVY, bold=True)
    dk.bullets(s, [
        "Varejo multicanal: Lojas Americanas e Americanas Express, e-commerce (1P e marketplace) e programa de fidelidade. Controlada por Lemann, Telles e Sicupira (acionistas de referência).",
        "~1.450 lojas em ~800 municípios, 8 centros de distribuição, ~27 mil colaboradores e ~40 milhões de clientes ativos.",
        "Desinvestimentos do plano: Uni.Co (Imaginarium/Puket) vendida em 2026; HNT (Hortifruti Natural da Terra) em venda por lojas ao Oba; Ame e Digital como UPIs.",
        "RJ pedida em 19/01/2023 (~R$ 43 bi), plano homologado em 26/02/2024 e processo encerrado em 19/10/2026.",
    ], 0.53, 1.95, 5.9, 2.9, 10.5)
    dk.text(s, "Destaques | 9M26 (jan-set/26)", 0.53, 4.95, 5.9, 0.25, 12, NAVY, bold=True)
    for i, (v, l) in enumerate([("R$ 9,4 bi", "Receita líquida"), ("R$ 213 mi", "EBITDA ajustado"),
                                ("R$ 2,3 bi", "Dívida bruta"), ("R$ 0,45 bi", "Caixa e TVM")]):
        dk.kpi(s, 0.53 + i * 1.5, 5.3, 1.4, v, l, h=0.9, vsize=14)
    yrs = ["2021", "2022", "2023", "2024", "2025"]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs,
             [("Receita líquida", [rel[("rl", y)] / 1000 for y in yrs])],
             6.75, 1.45, 6.0, 2.7, title="Receita líquida | R$ bi", fmt='#,##0.0', label_pos=XL_LABEL_POSITION.OUTSIDE_END)
    gm = [("GMV total", [rel[("gmv", "2021PF")] / 1000] + [rel[("gmv", y)] / 1000 for y in yrs[1:]])]
    low(dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs, [("EBITDA ajustado", [rel[("eaj", y)] / 1000 for y in yrs])],
             6.75, 4.25, 2.95, 2.6, title="EBITDA ajustado | R$ bi", fmt='#,##0.0;(#,##0.0)', colors=[MID]))
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2021PF", "2022", "2023", "2024", "2025"], gm,
             9.8, 4.25, 2.95, 2.6, title="GMV | R$ bi", fmt='#,##0', colors=[PALE])

    # ------------------------------------------------------------------ 2. overview da RJ
    s = dk.prep(next(it), "2. Overview da RJ",
                "Do fato relevante ao encerramento em 3 anos e 9 meses: plano aprovado por 97% do valor e implementado em jul/24",
                "Fontes | Fatos relevantes (CVM/IPE); DFP 2023 (estimativa dos créditos do PRJ); DFP 2024 (nota 1.1); ITR 3T26 (nota 1).")
    dk.text(s, "Processo 0803087-20.2023.8.19.0001 | 4ª Vara Empresarial da Comarca do Rio de Janeiro", 0.53, 1.5, 12.2, 0.3, 12, NAVY, bold=True)
    steps = [("Fato relevante (~R$ 20 bi)", "11/01/23"), ("Pedido de RJ", "19/01/23"), ("1º plano", "mar/23"), ("Acordo com bancos (PSA)", "nov/23"),
             ("AGC aprova", "19/12/23"), ("Homologação", "26/02/24"), ("Capitalização e closing", "25-26/07/24"), ("RJ encerrada", "19/10/26")]
    dk.timeline(s, steps, 1.0, 2.0, 11.2, 7)
    rows = [["Créditos do PRJ (R$ mi, DFP 2023)", "Valor", "Haircut est.", "Valor justo"],
            ["Classe I (trabalhistas)", "83", "–", "83"],
            ["Classe III (quirografários)", "42.122", "13.033", "28.515"],
            ["   Financeiros (empréstimos e debêntures)", "36.637", "12.176", "24.119"],
            ["   Fornecedores", "5.485", "857", "4.396"],
            ["Classe IV (ME e EPP)", "180", "–", "180"],
            ["Total", "42.385", "13.033", "28.778"]]
    dk.table(s, rows, 0.53, 3.5, [3.3, 0.9, 1.0, 0.95], rowh=0.3, size=9.5, styles=["h", "n", "b", "n", "n", "n", "t"])
    dk.text(s, "Valor justo após haircut e AVP estimados pela companhia em dez/23. Classe II (garantia real) sem créditos relevantes.",
            0.53, 5.65, 6.1, 0.4, 8.5, GREY)
    dk.card(s, 6.75, 3.5, 6.0, 3.2, "AGC e implementação", [
        "AGC de 19/12/2023: ~91,1% dos credores presentes por cabeça e ~97,2% por valor.",
        "Jul/24: aumento de capital de R$ 24,5 bi a R$ 1,30/ação (R$ 12 bi dos acionistas de referência e R$ 12 bi em créditos capitalizados); leilão reverso de R$ 2,0 bi; recompra de R$ 0,9 bi; 22ª emissão de debêntures de R$ 1,87 bi.",
        "Haircut contábil de R$ 12,2 bi em 2024 (lucro de R$ 8,3 bi no ano). Grupamento de 100:1 em 26/08/2024.",
        "Sentença de encerramento: obrigações com vencimento em até 2 anos da homologação cumpridas.",
    ], size=10)

    # ------------------------------------------------------------------ 3a. plano: opções da classe III
    s = dk.prep(next(it), "3. Plano de RJ | Opções da Classe III",
                "Os credores financeiros que não litigaram foram para a Opção II: ações, debêntures novas e recompra em dinheiro",
                "Fonte | Plano de RJ consolidado (16/07/2024), cl. 6.2.2 a 6.2.11.")
    rows = [["Opção", "Quem", "Termos"],
            ["Até R$ 12 mil (6.2.3 / 6.2.4)", "Todos", "Pagamento à vista de até R$ 12 mil, sem deságio, em 30 dias da homologação (R$ 40 mi para créditos acima de R$ 12 mil)"],
            ["Leilão reverso (6.2.2)", "Quirografários", "R$ 2,0 bi (IPCA) para quitar créditos com desconto mínimo de 70%; antes do pacote da Opção II"],
            ["Opção de Reestruturação I (6.2.5)", "Quirografários", "Deságio de 70%; bullet em jan/2039; TR (R$) ou sem juros (US$); pré-pagamento só após quitar as debêntures"],
            ["Opção de Reestruturação II (6.2.6)", "Credores financeiros com compromisso de não litigar", "Pacote: novas ações (capitalização de créditos) + debêntures da 22ª emissão (R$ 1 de debênture por R$ 1 de crédito) + recompra em dinheiro (até R$ 6,7 bi × IPCA)"],
            ["Fornecedores (6.2.8 / 6.2.9)", "Fornecedores", "Deságio de 50% e 48 parcelas mensais com IPCA; colaboradores: R$ 3,7 bi reservados"],
            ["Pagamento Geral (6.2.11)", "Quem não elege ou litiga", "Deságio de 80%; bullet em jan/2044; TR (R$) ou sem juros (US$)"]]
    dk.table(s, rows, 0.53, 1.55, [2.9, 2.6, 6.75], rowh=0.55, size=10, styles=["h", "n", "n", "n", "b", "n", "n"],
             aligns=[L, L, L], hl={(4, 0): "DCEBF7", (4, 1): "DCEBF7", (4, 2): "DCEBF7"})
    rows = [["Opção II na prática (DFP 2024, nota 1.1)", "R$ mi"],
            ["Créditos capitalizados em ações (credores)", "12.007"],
            ["Créditos convertidos em debêntures da 22ª emissão", "1.841"],
            ["Leilão reverso pago", "2.037"],
            ["Recompra paga", "933"],
            ["Haircut reconhecido", "12.203"]]
    dk.table(s, rows, 0.53, 5.5, [4.4, 1.2], rowh=0.25, size=9.5)
    dk.text(s, [[("Leitura: ", {"bold": True, "color": NAVY}),
                 ("para cada R$ 1,00 que foi ao pacote (sem leilão reverso e sem recompra), ~87% virou ações e ~13% virou debênture. "
                  "As ações vieram a R$ 1,30 (R$ 130 após o grupamento) com 1 bônus de subscrição a cada 3 ações (R$ 0,01) e lock-up.", {})]],
            6.6, 5.55, 6.15, 1.2, 10.5)

    # ------------------------------------------------------------------ 3b. plano: novas debêntures
    s = dk.prep(next(it), "3. Plano de RJ | Debêntures da 22ª emissão",
                "Dívida nova de longo prazo, sem covenants financeiros: carência de 24 meses com juros capitalizados e bullet em 2028-29",
                "Fontes | Plano de RJ, cl. 6.2.6.3 e minuta da escritura (anexo 6.2.6.3(ii)); SND/B3; ITR 3T26, nota 20.")
    rows = [["", "AMERE2 (prioritária R$)", "AMERF2 (simples R$)", "AMERG2 (simples US$)"],
            ["Remuneração", "128% do CDI", "128% do CDI", "PTAX + 8,35% a.a."],
            ["Emissão / início da rentabilidade", "26/07/2024 / 25/09/2024", "26/07/2024 / 25/09/2024", "26/07/2024 / 25/09/2024"],
            ["Carência", "24 meses, juros incorporados", "24 meses, juros incorporados", "24 meses, juros incorporados"],
            ["Juros", "Trimestrais (dia 26 de jan/abr/jul/out) desde 26/10/2026", "Idem", "Idem"],
            ["Amortização", "Bullet em 26/07/2028 (48 meses)", "Bullet em 26/07/2029 (60 meses)", "Bullet em 26/07/2029"],
            ["Quem recebeu", "Bancos (no lugar da simples, até R$ 1,39 bi)", "Demais credores financeiros", "Credores em US$"],
            ["Prioridade", "Cash sweep das UPIs e garantias (ações Uni.Co e HNT)", "Pari passu fora das garantias", "Pari passu"],
            ["Quantidade em circulação", "12.442.937", "4.827.464", "1.404.158"],
            ["Saldo em 30/09/2026 (R$ mi)", "1.363", "689", "174"]]
    dk.table(s, rows, 0.53, 1.55, [2.6, 3.4, 3.1, 3.15], rowh=0.37, size=10, aligns=[L, L, L, L],
             styles=["h"] + ["n"] * 8 + ["t"])
    dk.card(s, 0.53, 5.4, 12.25, 1.45, "Proteções e restrições da escritura (minuta)", [
        "Vencimento antecipado automático por falta de pagamento (sem cura), cross-default acima de R$ 50 mi e novo pedido de RJ/RE. Sem covenants financeiros.",
        "Dívida nova limitada a R$ 750 mi (IPCA), sem garantia real, fora antecipação de recebíveis; ônus até R$ 200 mi; sem dividendos. Cash sweep da venda de UPIs (até R$ 1 bi acumulado).",
    ], size=10)

    # ------------------------------------------------------------------ 4a. causas da crise
    s = dk.prep(next(it), "4. Causas da crise",
                "Fraude contábil: dívida bancária de risco sacado fora do balanço e verbas de fornecedores fictícias inflavam o resultado",
                "Fontes | Fatos relevantes de 11/01/2023 e 13/06/2023; DFP 2022 (reapresentação de 2021); releases 2022-2025.")
    ev = [("11/01/23", "Inconsistências de ~R$ 20 bi", "Novo CEO revela lançamentos em fornecedores que não refletiam operações de risco sacado (dívida com bancos)."),
          ("19/01/23", "Corrida dos bancos", "Vencimento antecipado e bloqueios de caixa; pedido de RJ com ~R$ 43 bi oito dias depois."),
          ("13/06/23", "Fraude confirmada", "Comitê independente: VPC (verbas de propaganda cooperada) fictícias e risco sacado ocultado pela antiga diretoria."),
          ("2021 refeito", "PL de +R$ 15,9 bi para −R$ 12,6 bi", "EBIT de +R$ 0,8 bi para −R$ 4,5 bi; lucro de +R$ 0,5 bi para −R$ 6,2 bi (DFP 2022)."),
          ("2022-23", "Perda de crédito de fornecedores", "Sem prazo de fornecedores e sem risco sacado, o capital de giro encolhe: estoques de R$ 5,3 bi para R$ 2,0 bi."),
          ("2021-25", "Digital desmonta", "GMV de R$ 55 bi (2021PF) para R$ 17 bi (2025); digital 1P de R$ 24,8 bi (2022) para R$ 1,0 bi.")]
    for i, (d, hd, t) in enumerate(ev):
        col, row = i % 2, i // 2
        x, y = 0.53 + col * 6.2, 1.5 + row * 1.28
        dk.box(s, x, y, 6.0, 1.15, LIGHT)
        dk.box(s, x + 0.15, y + 0.15, 1.15, 0.32, NAVY)
        dk.text(s, d, x + 0.15, y + 0.2, 1.15, 0.25, 9.5, WHITE, bold=True, align=C)
        dk.text(s, hd, x + 1.45, y + 0.17, 4.4, 0.3, 11.5, NAVY, bold=True)
        dk.text(s, t, x + 0.15, y + 0.56, 5.7, 0.55, 10, TXT)
    rs = [rel[("risco_sacado", y)] / 1000 for y in ("2021", "2022", "2023", "2024")]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2021", "2022", "2023", "2024"], [("Risco sacado", rs)],
             0.53, 5.35, 6.0, 1.65, title="Risco sacado no balanço reapresentado | R$ bi", fmt='#,##0.0', colors=[RED], size=8)
    pl = [D["h"].cell(D["hrows"]["Total do patrimônio líquido"], D["hcols"][c]).value / 1000 for c in ("2021A", "2022A", "2023A", "2024A", "2025A")]
    low(dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2021", "2022", "2023", "2024", "2025"], [("PL", pl)],
             6.73, 5.35, 6.0, 1.65, title="Patrimônio líquido | R$ bi", fmt='#,##0.0;(#,##0.0)', colors=[NAVY], size=8))

    # ------------------------------------------------------------------ 4b. momento atual
    s = dk.prep(next(it), "4. Momento atual",
                "Fora da RJ, com balanço limpo mas sem geração de caixa: o fluxo livre de 9M26 foi de −R$ 0,75 bi antes dos juros das debêntures",
                "Fontes | ITR 3T26 e release 3T26; release 2025; base histórica em três demonstrações (CVM). Caixa = caixa + TVM.")
    q = ["1T25", "2T25", "3T25", "4T25", "1T26", "2T26", "3T26"]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, q, [("Receita líquida", [rel[("rl", k)] / 1000 for k in q])],
             0.53, 1.5, 6.0, 2.55, title="Receita líquida trimestral | R$ bi", fmt='#,##0.0', label_pos=XL_LABEL_POSITION.OUTSIDE_END)
    low(dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, q, [("EBITDA ajustado", [rel[("eaj", k)] for k in q])],
             0.53, 4.15, 6.0, 2.55, title="EBITDA ajustado trimestral | R$ mi", fmt='#,##0;(#,##0)', colors=[MID]))
    rows = [["R$ mi", "9M25", "9M26", "Var."],
            ["Receita líquida", "8.616", "9.356", "+8,6%"],
            ["Margem bruta", "28,2%", "27,2%", "−1,0 p.p."],
            ["EBITDA ajustado", "830", "213", "−74%"],
            ["Lucro líquido", "(227)", "(955)", ""],
            ["Caixa operacional", "n.d.", "(353)", ""],
            ["FCL após arrendamentos", "n.d.", "(751)", ""]]
    dk.table(s, rows, 6.75, 1.55, [2.6, 1.1, 1.1, 1.2], rowh=0.29, size=10, styles=["h", "n", "n", "b", "n", "n", "t"])
    dk.card(s, 6.75, 3.75, 6.0, 3.0, "Leitura para o credor", [
        "Set/26: dívida bruta de R$ 2,3 bi (debêntures + nota comercial de R$ 100 mi); caixa e TVM de R$ 0,45 bi e R$ 0,7 bi de recebíveis de cartão.",
        "Juros anuais de ~R$ 0,34 bi (128% do CDI) contra EBITDA ajustado de R$ 0,2-0,3 bi: o serviço da dívida depende de venda de ativos (HNT, imóveis) e de antecipar recebíveis.",
        "Modelo Vision v1 (base): caixa não cobre os juros de 2027 sem aporte; capital para pagar tudo até jul/28 de ~R$ 3,6 bi. Daí a probabilidade de default de 50% nos cenários.",
    ], size=10)

    # ------------------------------------------------------------------ 5a. debêntures emitidas
    s = dk.prep(next(it), "5. Debêntures emitidas | 22ª emissão",
                "R$ 1,64 bi entregues em set/24 viraram R$ 2,23 bi com a carência; AMERE2 já recebe o cash sweep",
                "Fontes | SND/B3 (PU de eventos, PU histórico e agenda); ITR 3T26, nota 20; planilha de precificação v3 (aba Resumo).")
    vn0 = {"AMERE2": (79.462165, 12442937), "AMERF2": (102.189090, 4827464), "AMERG2": (111.272378, 1404158)}
    rows = [["Série", "VN em 25/09/24 (R$)", "Saldo inicial (R$ mi)", "Saldo 30/09/26 (R$ mi)", "VNU na aquisição (R$)", "PU PAR em 03/12/26 (R$)", "Juros pagos 26/10/26 (R$/deb)"]]
    for k, sal, vnu, par, cup in (("AMERE2", "1.363", R(12, 3), R(13, 3), R(16, 3)), ("AMERF2", "689", R(12, 4), R(13, 4), R(16, 4)),
                                  ("AMERG2", "174", None, None, 2.462284)):
        v, q_ = vn0[k]
        rows.append([k, br(v, 2), br(v * q_ / 1e6, 0), sal, br(vnu, 2) if vnu else "US$", br(par, 2) if par else "US$", br(cup, 4)])
    rows.append(["Total", "", br(sum(a * b for a, b in vn0.values()) / 1e6, 0), "2.226", "", "", ""])
    dk.table(s, rows, 0.53, 1.55, [1.3, 1.65, 1.75, 1.85, 1.85, 1.85, 2.0], rowh=0.33, size=10, styles=["h", "n", "n", "n", "t"])
    rows = [["Data", "Série", "Evento", "R$/deb"]]
    for e in D["evt"]:
        if e["status"] == "previsto" or e["papel"] == "AMERG2":
            continue
        d = e["data"][8:10] + "/" + e["data"][5:7] + "/" + e["data"][2:4]
        ev_ = e["evento"].split(" (R$")[0].replace("Amortização extraordinária obrigatória", "Amort. extraordinária (cash sweep)")
        rows.append([d, e["papel"], ev_, br(float(e["pu_evento_rs"]), 4)])
    dk.table(s, rows, 0.53, 3.35, [0.95, 1.0, 3.65, 0.9], rowh=0.255, size=8.5, aligns=[L, L, L, PP_ALIGN.RIGHT])
    dk.card(s, 7.25, 3.35, 5.5, 3.45, "Leitura", [
        "Na carência os juros foram incorporados ao VNU: a AMERF2 passou de R$ 102,19 para R$ 138,50 (×1,355), igual ao recovery bruto do credor por R$ 1,00.",
        "A AMERE2 recebeu R$ 1,83/deb (R$ 22,8 mi) em 8 amortizações extraordinárias desde dez/25: recebíveis de Uni.Co/HNT e venda de imóveis.",
        "1º cupom pago em 26/10/2026 nas três séries (R$ 87,7 mi), em linha com o modelo (diferença < 1%).",
        "Próximos cupons: 26/01, 26/04, 26/07 e 26/10 de cada ano até o vencimento.",
    ], size=10)

    # ------------------------------------------------------------------ 5b. secundário (placeholder)
    s = dk.prep(next(it), "5. Negociação no secundário",
                "A preencher com os negócios e indicativos recebidos (preço, volume e taxa por série)",
                "Fontes | A definir: negócios B3/ANBIMA (REUNE), indicativos de mesas e PU ANBIMA.")
    rows = [["Data", "Série", "PU negociado (R$)", "% do PU PAR", "Quantidade", "Volume (R$ mi)", "Taxa implícita", "Fonte"]] + \
           [["", "AMERE2" if i % 2 == 0 else "AMERF2", "", "", "", "", "", ""] for i in range(8)]
    dk.table(s, rows, 0.53, 1.55, [1.2, 1.2, 1.7, 1.4, 1.4, 1.5, 1.6, 2.25], rowh=0.33, size=10)
    dk.box(s, 0.53, 4.75, 12.25, 1.95, LBLUE)
    dk.text(s, "Pendente", 0.73, 4.9, 3, 0.3, 12, NAVY, bold=True)
    dk.bullets(s, [
        f"A precificação usa {pct(pE, 0)} do PU PAR para as duas séries (R$ {br(R(22, 3), 2)} AMERE2 e R$ {br(R(22, 4), 2)} AMERF2). Com os números do secundário, atualizar o input D35 de cada aba Model e regerar este deck.",
        "Gráfico sugerido: histórico de PU negociado × PU PAR desde set/24, com os marcos (fim da carência, 1º cupom, encerramento da RJ, amortizações extraordinárias).",
    ], 0.73, 5.3, 11.8, 1.3, 10.5)

    # ------------------------------------------------------------------ 6a. recovery só debêntures
    s = dk.prep(next(it), "6. Recovery do credor pré-RJ | só debêntures",
                f"R$ 1,00 de crédito virou R$ 1,00 de debênture: vale {pct(RC(22, 3), 0)} (AMERE2) e {pct(RC(22, 4), 0)} (AMERF2) na entrega, descontado a IPCA + 20%",
                "Fonte | Precificação v3, aba Recovery RJ. Cenário conservador: fluxo contratual (CDI realizado e curva DI), sem cash sweep, ações ou recompra.")
    for i, (v, l) in enumerate([(pct(RC(22, 3)), "AMERE2 | VP em 25/09/24"), (pct(RC(22, 4)), "AMERF2 | VP em 25/09/24"),
                                (pct(RC(23, 3)), "AMERE2 | VP no pedido (19/01/23)"), (pct(RC(23, 4)), "AMERF2 | VP no pedido"),
                                (br(RC(26, 3), 2, x=True), "Principal após carência"), (pct(RC(29, 3)), "TIR real (IPCA +)")]):
        dk.kpi(s, 0.53 + i * 2.07, 1.5, 1.92, v, l)
    rows = [["Por R$ 1,00 de crédito", "AMERE2", "AMERF2"],
            ["Fluxo nominal total (sem desconto)", br(RC(24, 3), 2), br(RC(24, 4), 2)],
            ["   Juros pagos", br(RC(25, 3), 2), br(RC(25, 4), 2)],
            ["   Principal (com juros da carência)", br(RC(26, 3), 2), br(RC(26, 4), 2)],
            ["TIR nominal do fluxo", pct(RC(27, 3)), pct(RC(27, 4))],
            ["IPCA médio até o vencimento", pct(RC(28, 3)), pct(RC(28, 4))],
            ["TIR real", pct(RC(29, 3)), pct(RC(29, 4))],
            ["Recovery na entrega (IPCA + 20%)", pct(RC(22, 3)), pct(RC(22, 4))],
            ["Recovery na data do pedido", pct(RC(23, 3)), pct(RC(23, 4))]]
    dk.table(s, rows, 0.53, 2.75, [3.5, 1.2, 1.2], rowh=0.33, size=10, styles=["h", "b", "n", "n", "n", "n", "n", "t", "t"])
    taxas = [RC(r, 2) for r in range(36, 42)]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["IPCA + " + pct(t, 0) for t in taxas],
             [("AMERE2", [RC(r, 3) for r in range(36, 42)]), ("AMERF2", [RC(r, 4) for r in range(36, 42)])],
             6.6, 2.7, 6.15, 3.0, title="Recovery na entrega × taxa real de desconto", fmt='0%')
    dk.text(s, [[("Leitura: ", {"bold": True, "color": NAVY}),
                 ("o fluxo contratual paga ~IPCA + 12,6%: só com desconto abaixo dessa taxa o credor recupera o valor de face. Ao custo de capital de distressed (20%+), "
                  "a troca por debênture já embutia perda de 20-25% na entrega, sem contar o risco de default.", {})]],
            0.53, 5.9, 12.2, 0.9, 10.5)

    # ------------------------------------------------------------------ 6b. recovery do pacote
    s = dk.prep(next(it), "6. Recovery do credor pré-RJ | pacote da Opção II",
                f"Com ~87% do crédito em ações, o recovery do pacote foi de {pct(RC(62, 3), 0)} na entrega e cai para ~{pct(RC(64, 3), 0)} ao preço atual da ação",
                "Fontes | Precificação v3, aba Recovery RJ; DFP 2024 (nota 1.1); B3 (AMER3). Sem leilão reverso e sem recompra em dinheiro.")
    rows = [["Por R$ 1,00 de crédito", "AMERE2", "AMERF2"],
            ["% em ações / % em debêntures", f"{pct(RC(47, 4), 0)} / {pct(RC(48, 4), 0)}", f"{pct(RC(47, 4), 0)} / {pct(RC(48, 4), 0)}"],
            ["Ações recebidas (pós-grupamento)", br(RC(58, 3), 4), br(RC(58, 4), 4)],
            [f"Valor das ações (R$ {br(RC(52, 4) / 100, 2)} pré-grupamento × {pct(RC(53, 4), 0)})", br(RC(59, 3), 3), br(RC(59, 4), 3)],
            ["Valor dos bônus de subscrição", br(RC(60, 3), 3), br(RC(60, 4), 3)],
            ["Valor das debêntures (IPCA + 20%)", br(RC(61, 3), 3), br(RC(61, 4), 3)],
            ["Recovery do pacote na entrega", pct(RC(62, 3)), pct(RC(62, 4))],
            ["Recovery na data do pedido", pct(RC(63, 3)), pct(RC(63, 4))],
            [f"Memória: ações a R$ {br(RC(55, 4), 2)} (preço atual)", pct(RC(64, 3)), pct(RC(64, 4))]]
    dk.table(s, rows, 0.53, 1.55, [3.7, 1.2, 1.2], rowh=0.33, size=10, styles=["h", "n", "n", "n", "n", "n", "t", "b", "g"])
    rows = [["AMERE2 | preço de ref. (R$/ação pré-grup.) × % do preço", "25%", "50%", "75%", "100%"]]
    notas = {5: "mínima, 26/08/24", 14: "15/08/24", 33: "14/08/24 (base)", 69: "12/07/24", 130: "emissão"}
    for r in range(68, 73):
        v = float(str(rec.cell(r, 2).value).split(" ")[0])
        rows.append([f"R$ {br(v / 100, 2)} ({notas.get(int(v), '')})", *[pct(rec.cell(r, c).value) for c in range(3, 7)]])
    dk.table(s, rows, 6.6, 1.55, [3.15, 0.75, 0.75, 0.75, 0.75], rowh=0.33, size=10, aligns=[L, C, C, C, C],
             hl={(3, 4): "DCEBF7"})
    dk.card(s, 6.6, 3.75, 6.15, 3.0, "Leitura", [
        "Base: R$ 0,33/ação em 14/08/24, primeiro pregão sem bloqueio após a entrega. A ação caiu a R$ 0,05 nos dias seguintes (venda dos credores).",
        "Pela mínima, o pacote valeu ~11-15% do crédito; ao preço de emissão (R$ 1,30), ~126%. O valor dependeu de quando o credor vendeu.",
        "Credores que ficaram com as debêntures (13% do pacote) carregam hoje o crédito mais sênior da estrutura: o que analisamos na seção 7.",
    ], size=10)

    # ------------------------------------------------------------------ 7a. precificação: resumo
    s = dk.prep(next(it), "7. Precificação | AMERE2 e AMERF2",
                f"A {pct(pE, 0)} do PU PAR, ambas pagam mais de 50% a.a. esperado; o preço-teto para 20% a.a. é ~{pct(R(38, 4), 0)}-{pct(R(38, 3), 0)}",
                "Fonte | Precificação v3 (abas Resumo e Model). CDI pela curva DI × pré; default em 26/07/2027 com recovery de 50% recebido em 24 meses; saída a CDI + 10%.")
    rows = [["", "AMERE2", "AMERF2"],
            ["Vencimento", R(9, 3).strftime("%d/%m/%Y"), R(9, 4).strftime("%d/%m/%Y")],
            ["PU PAR em 03/12/2026 (R$)", br(R(13, 3), 2), br(R(13, 4), 2)],
            ["Preço de aquisição (% do PU PAR)", pct(R(21, 3)), pct(R(21, 4))],
            ["Preço por debênture (R$)", br(R(22, 3), 2), br(R(22, 4), 2)],
            ["TIR adimplente até o vencimento", pct(R(26, 3)), pct(R(26, 4))],
            ["   Spread sobre o CDI", pct(R(27, 3)), pct(R(27, 4))],
            ["TIR com saída no secundário (jan/28)", pct(R(28, 3)), pct(R(28, 4))],
            ["TIR no cenário de inadimplência", pct(R(30, 3)), pct(R(30, 4))],
            ["TIR esperada (50% de default)", pct(R(31, 3)), pct(R(31, 4))],
            ["MOIC esperado", br(R(32, 3), 2, x=True), br(R(32, 4), 2, x=True)],
            ["Preço máximo para TIR de 20%: adimplente", pct(R(36, 3)), pct(R(36, 4))],
            ["Preço máximo: inadimplência", pct(R(37, 3)), pct(R(37, 4))],
            ["Preço máximo: esperado", pct(R(38, 3)), pct(R(38, 4))]]
    dk.table(s, rows, 0.53, 1.5, [3.6, 1.3, 1.3], rowh=0.33, size=10,
             styles=["h", "n", "n", "b", "n", "n", "n", "n", "n", "t", "n", "n", "n", "t"])
    sc = ["Com saída", "Adimplente", "Inadimplência", "Esperado"]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, sc,
             [("AMERE2", [E.cell(45, c).value for c in range(7, 11)]), ("AMERF2", [F.cell(45, c).value for c in range(7, 11)])],
             6.85, 1.45, 5.9, 2.9, title=f"TIR por cenário a {pct(pE, 0)} do PU PAR", fmt='0%')
    dk.card(s, 6.85, 4.45, 5.9, 2.35, "Leitura", [
        "O desconto domina o retorno: a 40% do par, o default com 50% de recovery ainda dá 18% a.a. (o recovery cobre o preço).",
        "AMERE2 é mais curta (jul/28) e recebe o sweep primeiro: TIR adimplente maior e menos exposição a um default tardio.",
        "Cada 10 p.p. a mais no preço tira ~10-25 p.p. da TIR esperada (próxima página).",
    ], size=10)

    # ------------------------------------------------------------------ 7b. sensibilidade TIR esperada
    s = dk.prep(next(it), "7. Precificação | Sensibilidade da TIR",
                "TIR esperada por preço e probabilidade de default: até ~60% do PU PAR, as duas séries superam 20% a.a. mesmo com 50% de chance de default",
                "Fonte | Precificação v3, tabelas de dados das abas Model (recovery de 50% em 24 meses; default em jul/27).")

    def grid(ws, r0, r1, c0, c1, head, row_lab, fmt_row, fmt_cell, x, y, title, target=None):
        dk.text(s, title, x, y, 6.0, 0.3, 12, NAVY, bold=True)
        hdr = [head] + [fmt_row(ws.cell(r0, c).value) for c in range(c0, c1 + 1)]
        rows = [hdr]
        hl = {}
        for i, r in enumerate(range(r0 + 1, r1 + 1)):
            vals = [ws.cell(r, c).value for c in range(c0, c1 + 1)]
            rows.append([row_lab(ws.cell(r, 7).value)] + [fmt_cell(v) for v in vals])
            for j, v in enumerate(vals):
                if target is not None and isinstance(v, (int, float)):
                    hl[(i + 1, j + 1)] = "D5F0DC" if v >= target else "F8D7D3"
        dk.table(s, rows, x, y + 0.38, [1.4] + [0.76] * (c1 - c0 + 1), rowh=0.27, size=9, aligns=[L] + [C] * (c1 - c0 + 1), hl=hl)

    grid(E, 60, 67, 8, 13, "Preço \\ PD", lambda v: pct(v, 0), lambda v: pct(v, 0), lambda v: pct(v, 0), 0.53, 1.5,
         "AMERE2 | TIR esperada (% a.a.)", target=0.2)
    grid(F, 60, 67, 8, 13, "Preço \\ PD", lambda v: pct(v, 0), lambda v: pct(v, 0), lambda v: pct(v, 0), 6.75, 1.5,
         "AMERF2 | TIR esperada (% a.a.)", target=0.2)
    grid(E, 91, 98, 8, 13, "Preço \\ Recovery", lambda v: pct(v, 0), lambda v: pct(v, 0), lambda v: pct(v, 0), 0.53, 4.2,
         "Cenário de inadimplência | TIR (igual nas duas séries)", target=0.0)
    dk.card(s, 6.75, 4.2, 6.0, 2.55, "Como ler", [
        "Verde: TIR ≥ 20% a.a. (hurdle). Vermelho: abaixo. PD = probabilidade de default até o vencimento.",
        "No default, as duas séries são iguais: credor quirografário pari passu, recovery sobre principal + juros na data do default.",
        "A 40% do par, o credor só perde dinheiro no default com recovery abaixo de ~32%.",
    ], size=10)

    # ------------------------------------------------------------------ 7c. preço máximo
    s = dk.prep(next(it), "7. Precificação | Preço máximo para a TIR-alvo de 20%",
                "O preço-teto fica entre 60% e 70% do PU PAR na maior parte dos cenários; só cai abaixo de 55% com default provável e recovery baixo",
                "Fonte | Precificação v3, tabelas de dados das abas Model; TIR com saída: saída no secundário à taxa do comprador.")
    grid(E, 71, 78, 8, 13, "Recov. \\ PD", lambda v: pct(v, 0), lambda v: pct(v, 0), lambda v: pct(v, 0), 0.53, 1.5,
         "AMERE2 | preço máximo (% do PU PAR)")
    grid(F, 71, 78, 8, 13, "Recov. \\ PD", lambda v: pct(v, 0), lambda v: pct(v, 0), lambda v: pct(v, 0), 6.75, 1.5,
         "AMERF2 | preço máximo (% do PU PAR)")
    rows = [["TIR com saída (preço 40%)", "jun/27", "dez/27", "jun/28", "dez/28", "jun/29"]]
    for ws, nm in ((E, "AMERE2"), (F, "AMERF2")):
        for r in (83, 87, 88):
            rows.append([f"{nm} | comprador a CDI + {pct(ws.cell(r, 7).value, 0)}"] + [pct(ws.cell(r, c).value, 0) for c in range(8, 13)])
    dk.table(s, rows, 0.53, 4.4, [3.0, 0.8, 0.8, 0.8, 0.8, 0.8], rowh=0.3, size=9.5, aligns=[L, C, C, C, C, C])
    dk.card(s, 8.0, 4.4, 4.75, 2.4, "Leitura", [
        "Com 50% de default e recovery de 50%: teto de 68% (AMERE2) e 68% (AMERF2).",
        "Saída cedo maximiza a TIR anual, mas depende de um comprador que precifique o crédito como adimplente.",
        "Depois do vencimento da AMERE2 (jul/28) a tabela repete a TIR até o vencimento.",
    ], size=10)

    # ------------------------------------------------------------------ conclusão e próximos passos
    s = dk.prep(next(it), "Conclusão e próximos passos",
                "Comprar abaixo de ~60-65% do PU PAR, priorizando a AMERE2; dimensionar a posição para o risco de um novo default em 2027",
                "Fonte | Vision.")
    dk.card(s, 0.53, 1.5, 6.05, 5.2, "Riscos", [
        "Geração de caixa insuficiente: EBITDA ajustado de R$ 213 mi em 9M26 contra ~R$ 340 mi/ano de juros; o cupom depende de venda de ativos e de recebíveis.",
        "Novo default: vencimento antecipado automático sem cura; o recovery numa nova reestruturação depende do EV (0,15-0,35x a receita) e da concorrência com fornecedores.",
        "Refinanciamento de R$ 2,2 bi em 2028-29 com acesso a crédito limitado pela escritura (R$ 750 mi de dívida nova).",
        "Liquidez do papel: lotes pequenos e poucos negócios; a saída no secundário não é garantida.",
        "Suporte dos acionistas de referência: aportaram R$ 12 bi em 2024, mas não há compromisso de novo aporte.",
    ], size=10.5)
    dk.card(s, 6.78, 1.5, 6.0, 5.2, "Próximos passos", [
        "Receber os negócios do secundário (seção 5) e reprecificar as duas séries.",
        "Escritura assinada e aditamentos: prioridade da AMERE2, eventos de vencimento antecipado e cesta de dívida.",
        "Cronograma do cash sweep: HNT (Oba), recebíveis da Uni.Co, imóveis em leilão (Laranjeiras e Tijuca).",
        "Calibrar probabilidade de default e recovery no modelo da companhia (v3) com o 4T26.",
        "Definir tamanho da posição e limite de concentração por série.",
    ], size=10.5)

    # ------------------------------------------------------------------ anexo: DRE, BP, DFC
    h, hc, hr = D["h"], D["hcols"], D["hrows"]
    per = ["2021A", "2022A", "2023A", "2024A", "2025A", "9M26"]
    perb = ["2021A", "2022A", "2023A", "2024A", "2025A", "3T26"]

    def hv(lab, c):
        v = h.cell(hr[lab], hc[c]).value
        return br(v, 0)

    def stmt(title, sub, labs, cols, totals):
        s = dk.prep(next(it), title, sub, "Fonte | CVM (DFP/ITR consolidados, vale a reapresentação mais recente); base histórica em três demonstrações.")
        rows = [["R$ milhões"] + [c.replace("A", "") for c in cols]]
        st = ["h"]
        for lab in labs:
            nm = lab if isinstance(lab, str) else lab[0]
            key = lab if isinstance(lab, str) else lab[1]
            rows.append([nm] + [hv(key, c) for c in cols])
            st.append("t" if key in totals else "n")
        dk.table(s, rows, 0.53, 1.5, [5.0] + [1.2] * len(cols), rowh=0.3, size=9.5, styles=st)

    stmt("Anexo | Demonstração do resultado", "Histórico consolidado (R$ milhões); 2021 reapresentado", [
        "Receita operacional líquida", "Custo das mercadorias vendidas e serviços prestados", "Lucro bruto", "Despesas com vendas",
        "Despesas gerais e administrativas", "Outras receitas (despesas) operacionais",
        ("EBIT", "Lucro (prejuízo) operacional antes do resultado financeiro (EBIT)"), "Depreciação e amortização (fluxo de caixa)",
        "EBITDA (EBIT + D&A)", "Resultado financeiro", "Lucro (prejuízo) antes do IR/CS", "Resultado das operações descontinuadas",
        "Lucro líquido (prejuízo) do período"], per,
        {"Lucro bruto", "Lucro (prejuízo) operacional antes do resultado financeiro (EBIT)", "EBITDA (EBIT + D&A)", "Lucro líquido (prejuízo) do período"})
    stmt("Anexo | Balanço patrimonial", "Histórico consolidado (R$ milhões, fim do período)", [
        "Caixa e equivalentes de caixa", "Contas a receber de clientes", "Estoques", "Ativos mantidos para venda (operações descontinuadas)",
        "Total do ativo circulante", "Imobilizado", "Ativo de direito de uso", "TOTAL DO ATIVO",
        ("Fornecedores (CP)", "Fornecedores"), ("Risco sacado", "Risco sacado (CP + LP)"),
        ("Dívida bruta (empréstimos + debêntures)", "Dívida bruta (empréstimos + debêntures, CP + LP)"),
        ("Dívida líquida", "Dívida líquida (dívida bruta − caixa − TVM)"), ("Arrendamentos (CP + LP)", "Passivo de arrendamento (CP + LP)"),
        "Total do patrimônio líquido"], perb,
        {"TOTAL DO ATIVO", "Total do ativo circulante", "Total do patrimônio líquido", "Dívida líquida (dívida bruta − caixa − TVM)"})
    stmt("Anexo | Fluxo de caixa", "Histórico consolidado (R$ milhões)", [
        "Caixa líquido das atividades operacionais", "Juros pagos sobre empréstimos e debêntures", "Aquisição de imobilizado e intangível",
        "Títulos e valores mobiliários e FIDC", "Caixa líquido das atividades de investimento",
        "Captações de empréstimos, financiamentos e debêntures", "Liquidações e amortizações de dívida", ("Risco sacado (financiamento)", "Risco sacado#2"),
        "Pagamentos de passivo de arrendamento", "Aumento de capital e adiantamentos", "Caixa líquido das atividades de financiamento",
        "Aumento (redução) de caixa e equivalentes",
        ("FCL após arrendamentos", "Fluxo de caixa livre após arrendamentos (operacional + capex + arrendamentos pagos)")], per,
        {"Caixa líquido das atividades operacionais", "Caixa líquido das atividades de investimento", "Caixa líquido das atividades de financiamento",
         "Fluxo de caixa livre após arrendamentos (operacional + capex + arrendamentos pagos)"})

    s = dk.prep(next(it), "Anexo | Metodologia e fontes",
                "Roteiro de análise Vision aplicado ao caso Americanas", "Fonte | Repositório Análise de Crédito: cases/americanas.")
    dk.bullets(s, [
        "Precificação da 22ª emissão v3 (padrão Oncoclínicas, template CRI Itaú): timeline mensal em dias úteis, VNU após eventos pagos (SND/B3), PU PAR = VNU + juros desde o último cupom; cenários adimplente, saída no secundário e inadimplência; TIR, MOIC, preço máximo e tabelas de dados.",
        "Recovery pré-RJ: R$ 1,00 de crédito = R$ 1,00 de debênture (cl. 6.2.6.3) com CDI realizado (BCB, SGS 12) e curva DI, descontado a IPCA (SGS 433) + taxa real; pacote da Opção II pela proporção ações/debêntures da DFP 2024 e preço de referência da AMER3 (B3).",
        "Eventos das debêntures: SND/B3 (PU de eventos, PU histórico, agenda), conciliados com o ITR 3T26 e fatos relevantes. Agente fiduciário: Vórtx.",
        "Dados da companhia: releases de resultados (2021-3T26) e CVM (DFP 2021-2025, ITR 1T26-3T26), sempre pela versão mais recente (reapresentações).",
        "Documentos: Plano de RJ consolidado (16/07/2024) e minuta da escritura; DFP 2023 (créditos do PRJ); DFP 2024 (implementação); ITR 3T26 (encerramento da RJ).",
        "Premissas a validar: preço de aquisição (secundário), probabilidade de default (50%) e recovery (50%), data do default (jul/27), retorno do comprador (CDI + 10%).",
    ], 0.53, 1.55, 12.2, 5.2, 11)
    prs.save(out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=rz.TEMPLATE)
    ap.add_argument("--px", default=PX)
    ap.add_argument("--out", default=os.path.join(HERE, "VisionBrazil_Americanas_v1.pptx"))
    a = ap.parse_args()
    if not rz.SKILL:
        raise SystemExit("Defina PPTX_SKILL com o diretório do skill pptx (scripts add_slide.py e clean.py).")
    print("ok", build(a.template, a.px, a.out))
