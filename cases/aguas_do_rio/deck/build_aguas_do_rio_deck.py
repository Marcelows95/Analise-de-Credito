"""Deck de comitê da Águas do Rio (debêntures das SPEs Águas do Rio 1 e 4) no padrão Vision Brazil.

Roteiro (top-down):
  1. Setor de saneamento  2. Marco regulatório  3. Leilão da CEDAE  4. Aegea (holding)
  5. Águas do Rio  6. Análise financeira  7. Debêntures  8. Cenários   (5-8: próximas versões)

Uso:
    PPTX_SKILL=<dir do skill pptx> python3 build_aguas_do_rio_deck.py [--out deck.pptx]

Reaproveita as classes de slide do deck da Raízen (cases/raizen/deck/build_raizen_deck.py) e o template Alliança v5 (fora do git):
capa, slide de conteúdo (duplicado do slide 11), divisor de seção (duplicado do slide 17) e disclaimers.
Os números da Aegea vêm da planilha de fundamentos 3T26 (dados/aegea_fundamentos_e_planilhas_3t26.xlsx).
"""
import argparse
import importlib.util
import os
import subprocess
import sys
import tempfile
import warnings
import zipfile

import openpyxl
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt, Emu

warnings.filterwarnings("ignore")
HERE = os.path.dirname(os.path.abspath(__file__))
CASE = os.path.abspath(os.path.join(HERE, ".."))
ROOT = os.path.abspath(os.path.join(CASE, "..", ".."))
TEMPLATE = os.path.join(ROOT, "referencias", "privado", "templates", "VisionBrazil_Allianca_v5.pptx")
FUND = os.path.join(CASE, "dados", "aegea_fundamentos_e_planilhas_3t26.xlsx")
SKILL = os.environ.get("PPTX_SKILL", "")

_spec = importlib.util.spec_from_file_location("rz", os.path.join(ROOT, "cases", "raizen", "deck", "build_raizen_deck.py"))
rz = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(rz)
Deck, br = rz.Deck, rz.br
NAVY, GREY, TXT, LIGHT, LBLUE, MID, GREEN, RED, WHITE = rz.NAVY, rz.GREY, rz.TXT, rz.LIGHT, rz.LBLUE, rz.MID, rz.GREEN, rz.RED, rz.WHITE
PALE = RGBColor(0xA9, 0xC4, 0xE0)
OGREEN = RGBColor(0x1E, 0x8E, 0x4E)
SKY = RGBColor(0x5B, 0x9B, 0xD5)
AMBER = RGBColor(0xC9, 0x8A, 0x10)
L, C = PP_ALIGN.LEFT, PP_ALIGN.CENTER

SECOES = ["Setor de saneamento", "Marco regulatório", "Leilão da CEDAE", "Aegea (holding)",
          "Águas do Rio", "Análise financeira", "Debêntures", "Cenários"]
PRONTAS = 4  # seções já montadas nesta versão


# ------------------------------------------------------------------------------------------------ estrutura
def structure(template, kinds, workdir):
    """kinds: lista de 'c' (conteúdo, duplica o slide 11) e ('d', título) (divisor, duplica o slide 17).
    Ordem final: capa, kinds..., disclaimers."""
    add = os.path.join(SKILL, "scripts", "add_slide.py")
    clean = os.path.join(SKILL, "scripts", "clean.py")
    unp = os.path.join(workdir, "unp")
    zipfile.ZipFile(template).extractall(unp)
    created = []
    for k in kinds:
        src = "slide11.xml" if k == "c" else "slide17.xml"
        out = subprocess.run([sys.executable, add, unp, src], capture_output=True, text=True, check=True).stdout
        created.append(out.strip().split("ppt/slides/")[-1].split(" ")[0])
    pres = os.path.join(unp, "ppt", "presentation.xml")
    rels = os.path.join(unp, "ppt", "_rels", "presentation.xml.rels")
    rid_of = {r.get("Target").split("/")[-1]: r.get("Id") for r in etree.parse(rels).getroot()}
    px = etree.parse(pres)
    ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"}
    lst = px.getroot().find("p:sldIdLst", ns)
    by_rid = {s.get(qn("r:id")): s for s in lst}
    keep = [by_rid[rid_of[s]] for s in ["slide1.xml"] + created + ["slide21.xml"]]
    for s in list(lst):
        lst.remove(s)
    for s in keep:
        lst.append(s)
    px.write(pres, xml_declaration=True, encoding="UTF-8", standalone=True)
    subprocess.run([sys.executable, clean, unp], check=True, capture_output=True)
    out = os.path.join(workdir, "base.pptx")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for root, _, files in os.walk(unp):
            for fn in files:
                full = os.path.join(root, fn)
                z.write(full, os.path.relpath(full, unp))
    return out


def arrow(s, x0, y0, x1, y1, color=NAVY, w=1.5, dash=False):
    ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x0), Inches(y0), Inches(x1), Inches(y1))
    ln.line.color.rgb = color
    ln.line.width = Pt(w)
    if dash:
        from pptx.enum.dml import MSO_LINE
        ln.line.dash_style = MSO_LINE.DASH
    ln.line._get_or_add_ln().append(etree.fromstring(
        '<a:tailEnd xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" type="triangle"/>'))
    return ln


def line(s, x0, y0, x1, y1, color=NAVY, w=1.0):
    ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x0), Inches(y0), Inches(x1), Inches(y1))
    ln.line.color.rgb = color
    ln.line.width = Pt(w)
    return ln


def node(dk, s, x, y, w, h, head, sub=None, fill=NAVY, fg=WHITE, size=10.5, subsize=8.5):
    dk.box(s, x, y, w, h, fill, rounded=True)
    if sub:
        dk.text(s, head, x + 0.05, y + 0.07, w - 0.1, 0.25, size, fg, bold=True, align=C)
        dk.text(s, sub, x + 0.05, y + 0.33, w - 0.1, h - 0.36, subsize, fg, align=C)
    else:
        dk.text(s, head, x + 0.05, y, w - 0.1, h, size, fg, bold=True, align=C, anchor=MSO_ANCHOR.MIDDLE)


def divider(slide, title, num):
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip() == "Apêndice":
            rr = [r for p in sh.text_frame.paragraphs for r in p.runs]
            rr[0].text = f"{num}. {title}"
            for r in rr[1:]:
                r.text = ""


# ------------------------------------------------------------------------------------------------ dados (planilha de fundamentos Aegea 3T26)
def load():
    wb = openpyxl.load_workbook(FUND, data_only=True)
    D = {}
    eco = wb["Aegea Eco"]
    D["eco_q"] = ["1T25", "2T25", "3T25", "1T26", "2T26", "3T26"]
    D["eco_ebitda"] = [eco.cell(69, c).value / 1e6 for c in range(6, 12)]
    D["eco_dl"] = [eco.cell(70, c).value / 1e6 for c in range(6, 12)]
    D["eco_lev"] = [eco.cell(73, c).value for c in range(6, 12)]
    D["eco_econ"] = eco.cell(8, 11).value
    hold = wb["Holding"]
    D["hold_years"] = [2020, 2021, 2022, 2023, 2024, 2025, "9M26"]
    vals = {}
    for c in range(1, 30):
        v = hold.cell(23, c).value
        if v in (2020, 2021, 2022, 2023, 2024, 2025, "9M26") and v not in vals:
            vals[v] = hold.cell(24, c).value / 1e6
    # 2025 e 9M26 aparecem duas vezes (trimestral e anual); a primeira ocorrência de 2025 é o 4T25 (mesmo saldo)
    D["hold_dl"] = [vals[y] for y in D["hold_years"]]
    va = wb["Visão Geral dos Ativos"]
    D["ativos"] = []
    for c in range(5, 13):
        D["ativos"].append(dict(nome=va.cell(4, c).value, uf=va.cell(5, c).value, pop=va.cell(7, c).value / 1e3,
                                inicio=va.cell(8, c).value, ua=va.cell(9, c).value, ue=va.cell(10, c).value,
                                fim=va.cell(11, c).value))
    dv = wb["Dividendos"]
    D["div_pagos"] = [dv.cell(13, c).value / 1e6 for c in (3, 4, 5)]
    D["div_receb"] = [dv.cell(24, c).value / 1e6 for c in (3, 4, 5)]
    en = wb["Endividamento"]
    debt = {}
    for r in range(6, 21):
        mod, v = en.cell(r, 2).value, en.cell(r, 9).value
        if not isinstance(v, (int, float)):
            continue
        enc = str(en.cell(r, 3).value)
        if mod == "Debêntures" and enc.startswith("CDI"):
            k = "Debêntures CDI"
        elif mod == "Debêntures":
            k = "Debêntures IPCA e pré"
        elif "USD" in enc or "Sofr" in enc:
            k = "Bonds e empréstimos em US$"
        else:
            k = "Bancos de fomento e multilaterais"
        debt[k] = debt.get(k, 0) + v / 1e6
    D["debt"] = debt
    D["debt_tot"] = sum(debt.values())
    return D


# ------------------------------------------------------------------------------------------------ conteúdo
def build(template, out):
    D = load()
    plano = []  # ordem dos slides
    plano += ["c"]                                   # agenda
    plano += [("d", SECOES[0]), "c", "c"]            # setor
    plano += [("d", SECOES[1]), "c", "c"]            # marco
    plano += [("d", SECOES[2]), "c", "c"]            # leilão
    plano += [("d", SECOES[3]), "c", "c", "c", "c"]  # Aegea
    kinds = ["c" if k == "c" else "d" for k in plano]
    work = tempfile.mkdtemp()
    prs = Presentation(structure(template, kinds, work))
    dk = Deck(prs)
    slides = list(prs.slides)
    cover, body = slides[0], slides[1:-1]
    for sh in cover.shapes:
        if sh.name == "CaixaDeTexto 7":
            runs = [r for p in sh.text_frame.paragraphs for r in p.runs]
            texts = ["Águas do Rio", "Setor, Aegea e debêntures das SPEs Águas do Rio 1 e 4"]
            for i, r in enumerate(runs):
                r.text = texts[i] if i < len(texts) else ""
        if sh.name == "CaixaDeTexto 2":
            rr = [r for p in sh.text_frame.paragraphs for r in p.runs]
            for i, r in enumerate(rr):
                r.text = "Dez/2026" if i == 0 else ""
    dk.n = 1
    seq = iter(zip(plano, body))
    secn = [0]

    def nxt():
        k, s = next(seq)
        if k != "c":
            secn[0] += 1
            dk.n += 1
            divider(s, k[1], secn[0])
            k, s = next(seq)
        return s

    # ------------------------------------------------------------------ agenda
    s = dk.prep(nxt(), "Agenda", "Análise top-down: do setor e da regulação ao crédito das SPEs",
                "Nota | Seções 5 a 8 entram nas próximas versões do deck.")
    for i, sec in enumerate(SECOES):
        col, row = i // 4, i % 4
        x, y = 0.9 + col * 6.1, 1.75 + row * 1.2
        pronta = i < PRONTAS
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(0.6), Inches(0.6))
        c.fill.solid()
        c.fill.fore_color.rgb = NAVY if pronta else WHITE
        c.line.color.rgb = NAVY
        c.shadow.inherit = False
        dk.text(s, str(i + 1), x, y, 0.6, 0.6, 16, WHITE if pronta else NAVY, bold=True, align=C, anchor=MSO_ANCHOR.MIDDLE)
        dk.text(s, sec, x + 0.8, y + 0.02, 4.8, 0.3, 15, NAVY, bold=True)
        desc = ["Cobertura, déficit, modelo de negócio e prestadores",
                "Lei 14.026/2020: metas de 2033, licitação, regionalização e ANA",
                "Blocos, outorgas e o modelo CEDAE produtora × concessionárias",
                "Portfólio, acionistas, alavancagem e capacidade de suporte",
                "Blocos 1 e 4: área, metas, operação e regulação",
                "Histórico 2021-9M26, modelo Vision, XP e edital",
                "Emissões, garantias, covenants e cross default",
                "Base, stress e funding; recuperação em extinção ou RJ"][i]
        dk.text(s, desc, x + 0.8, y + 0.33, 4.9, 0.3, 10.5, GREY)

    # ------------------------------------------------------------------ 1. setor: cobertura e déficit
    s = dk.prep(nxt(), "Setor de Saneamento | Cobertura e déficit",
                "Água está perto da universalização; esgoto, não: metade do esgoto gerado não é tratada e as perdas são de quase 40%",
                "Fontes | SNIS 2022 (Ministério das Cidades), compilado pelo Instituto Trata Brasil; SINISA 2024 (ano-base 2023); ABCON/KPMG (2020); Lei 14.026/2020.")
    for i, (v, l) in enumerate([("84,9%", "População com água"), ("56,0%", "População com coleta de esgoto"),
                                ("52,2%", "Esgoto gerado que é tratado"), ("37,8%", "Perdas na distribuição")]):
        dk.kpi(s, 0.53 + i * 3.08, 1.5, 2.93, v, l, h=0.95, vsize=22)
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["Água", "Coleta de esgoto", "Tratamento de esgoto"],
             [("Atual (2022)", (84.9, 56.0, 52.2)), ("Meta 2033", (99.0, 90.0, 90.0))],
             0.53, 2.7, 6.1, 3.9, title="Cobertura atual × meta legal | % da população", colors=[NAVY, PALE], fmt='0.0"%"')
    dk.card(s, 6.85, 2.7, 5.95, 3.9, "Leitura para o crédito", [
        [("~32 mi de pessoas sem água tratada e ~90 mi sem coleta de esgoto: ", {"bold": True}),
         ("o crescimento do setor é de esgoto, com capex concentrado até 2033.", {})],
        [("Necessidade de investimento de ~R$ 890 bi até 2033 ", {"bold": True}),
         ("(ABCON/KPMG), contra ~R$ 20-25 bi/ano investidos historicamente: a conta não fecha sem capital privado e dívida de longo prazo.", {})],
        [("Perdas de ~38% ", {"bold": True}), ("são a principal alavanca de margem: cada ponto de perda recuperado vira receita sem nova captação de água.", {})],
        [("SINISA 2024 ", {"bold": True}), ("(nova base oficial): 93,4% da população urbana com água e 49,0% do esgoto gerado tratado.", {})],
    ], size=10.5)

    # ------------------------------------------------------------------ 1. setor: modelo de negócio e prestadores
    s = dk.prep(nxt(), "Setor de Saneamento | Negócio e prestadores",
                "Monopólio natural regulado, com contratos de 30-35 anos e capex antecipado; a participação privada acelerou depois de 2020",
                "Fontes | Lei 11.445/2007 e Lei 14.026/2020; editais e comunicados dos leilões (B3); fatos relevantes de Sabesp e Aegea. Valores de outorga nominais.")
    dk.card(s, 0.53, 1.5, 4.0, 5.1, "Como a concessionária ganha dinheiro", [
        [("Receita = volume faturado × tarifa ", {"bold": True}), ("(água e esgoto, com paridade do esgoto definida no contrato).", {})],
        [("Tarifa regulada: ", {"bold": True}), ("reajuste anual por índice ou cesta de custos e revisão periódica (4-5 anos).", {})],
        [("Equilíbrio econômico-financeiro ", {"bold": True}), ("contratual: eventos fora do risco do concessionário dão direito a reequilíbrio (tarifa, prazo ou capex).", {})],
        [("Capex antecipado ", {"bold": True}), ("para cumprir metas; ativo reversível ao poder concedente com indenização do não amortizado.", {})],
        [("Riscos típicos: ", {"bold": True}), ("inadimplência, perdas, cadastro, custo de energia e de água bruta, e risco político na revisão tarifária.", {})],
    ], size=10.5)
    rows = [["Transação", "Ano", "Vencedor", "Valor"],
            ["Casal (AL), Bloco A", "2020", "BRK", "R$ 2,0 bi"],
            ["CEDAE (RJ), Blocos 1, 2 e 4", "2021", "Aegea e Iguá", "R$ 22,7 bi"],
            ["CEDAE (RJ), Bloco 3", "2021", "Águas do Brasil", "R$ 2,2 bi"],
            ["Amapá (estado)", "2021", "Equatorial", "R$ 0,9 bi"],
            ["Corsan (RS), privatização", "2022", "Aegea", "R$ 4,2 bi"],
            ["Piauí (rural e interior)", "2024", "Aegea", "R$ 1,0 bi"],
            ["Sabesp (SP), privatização", "2024", "Equatorial (15%)", "R$ 14,8 bi¹"],
            ["Pará, Blocos A-D", "2025", "Aegea", "R$ 1,8 bi"]]
    dk.text(s, "Principais desestatizações após o marco legal", 4.75, 1.5, 8.0, 0.3, 12, NAVY, bold=True)
    dk.table(s, rows, 4.75, 1.88, [3.3, 0.8, 2.15, 1.8], rowh=0.33, size=10,
             aligns=[L, C, L, PP_ALIGN.RIGHT], hl={(2, 0): "DCEBF7", (2, 1): "DCEBF7", (2, 2): "DCEBF7", (2, 3): "DCEBF7"})
    dk.box(s, 4.75, 5.05, 8.05, 1.25, LIGHT)
    dk.bullets(s, [
        [("Antes de 2020, ", {"bold": True}), ("companhias estaduais (CESBs) atendiam ~70% da população por contratos de programa, sem licitação nem metas.", {})],
        [("A Aegea é a maior compradora do ciclo: ", {"bold": True}), ("CEDAE, Corsan, Piauí e Pará somam ~R$ 22 bi em outorgas e aquisições.", {})],
    ], 4.9, 5.17, 7.8, 1.1, 10.5, gap=4)
    dk.text(s, "¹ Oferta pública total (follow-on de jul/24); a Equatorial entrou como acionista de referência.", 4.75, 6.4, 8.0, 0.2, 8, GREY)

    # ------------------------------------------------------------------ 2. marco: pilares
    s = dk.prep(nxt(), "Marco Regulatório | Lei 14.026/2020",
                "O novo marco trocou contratos de programa por licitação com metas, empurrou a regionalização e deu à ANA o papel de padronizar a regulação",
                "Fontes | Lei 14.026/2020 (altera a Lei 11.445/2007); Decreto 10.710/2021; Decreto 11.598/2023; STF, ADI 1.842 (regiões metropolitanas).")
    cards = [
        ("Metas de universalização", ["99% da população com água e 90% com coleta e tratamento de esgoto até 31/12/2033.",
                                       "Prazo pode ir a 2040 se estudo mostrar inviabilidade, com anuência do regulador.",
                                       "Metas de perdas, intermitência e qualidade obrigatórias nos contratos."]),
        ("Licitação obrigatória", ["Vedados novos contratos de programa: delegação só por concessão licitada.",
                                    "Contratos existentes só seguem se a estatal comprovar capacidade econômico-financeira (Decreto 10.710/21).",
                                    "Abriu espaço para concessões e privatizações estaduais."]),
        ("Regionalização", ["Blocos, unidades regionais e microrregiões para ganho de escala e subsídio cruzado.",
                             "Em regiões metropolitanas, titularidade compartilhada entre Estado e municípios (STF, ADI 1.842).",
                             "Base jurídica da modelagem da CEDAE (Região Metropolitana do Rio)."]),
        ("ANA e regulação", ["ANA edita normas de referência (tarifa, metas, indenização, contabilidade regulatória).",
                              "Acesso a recursos federais condicionado à adesão às normas.",
                              "Regulação continua com agências subnacionais (no RJ, a Agenersa)."]),
    ]
    for i, (h, b) in enumerate(cards):
        dk.card(s, 0.53 + i * 3.08, 1.5, 2.93, 3.85, h, b, size=11.5, head_fill=NAVY)
    dk.box(s, 0.53, 5.55, 12.27, 1.05, LBLUE)
    dk.text(s, "Implicação para o crédito", 0.7, 5.63, 4.0, 0.25, 11.5, NAVY, bold=True)
    dk.text(s, "As metas de 2033 viram obrigação contratual: atrasar é risco de multa, perda de reequilíbrio e, no limite, caducidade. "
               "Por isso o capex das concessões novas se concentra na primeira década e é financiado com dívida longa (debêntures incentivadas e BNDES), "
               "pagável só com a receita que a própria expansão gera.", 0.7, 5.9, 11.9, 0.65, 10.5)

    # ------------------------------------------------------------------ 2. marco: linha do tempo
    s = dk.prep(nxt(), "Marco Regulatório | Linha do tempo",
                "Da lei de 2007 à universalização de 2033: o leilão da CEDAE foi o primeiro grande teste do novo marco",
                "Fontes | Lei 11.445/2007; Lei 14.026/2020; Decretos 10.710/2021, 11.466/2023, 11.467/2023 e 11.598/2023; editais dos leilões (B3).")
    steps = [("Lei 11.445", "jan/07"), ("Lei 14.026", "jul/20"), ("Leilão CEDAE", "abr/21"), ("Decreto 10.710", "mai/21"),
             ("Corsan", "dez/22"), ("Decretos 2023", "abr-jul/23"), ("Sabesp", "jul/24"), ("Universalização", "2033")]
    dk.timeline(s, steps, 0.95, 1.7, 11.4, 6)
    ev = [("2007", "Lei 11.445: diretrizes nacionais do saneamento, mas manteve os contratos de programa sem licitação."),
          ("2020", "Lei 14.026: metas de 2033, licitação obrigatória, regionalização e normas de referência da ANA."),
          ("2021", "CEDAE: R$ 22,7 bi em outorgas (abr/21) e Bloco 3 relicitado (dez/21). Decreto 10.710 define a prova de capacidade das estatais."),
          ("2022", "Privatização da Corsan, comprada pela Aegea; avanço dos blocos regionais em AL, AP, CE e MS."),
          ("2023", "Decretos 11.466 e 11.467 flexibilizaram regras para estatais; trechos derrubados no Congresso e regra consolidada no Decreto 11.598. Metas mantidas."),
          ("2024-26", "Privatização da Sabesp (jul/24); leilões do Piauí (2024) e do Pará (2025); primeira revisão quinquenal da Águas do Rio (nov/26).")]
    rows = [["Ano", "Evento"]] + [[a, b] for a, b in ev]
    dk.table(s, rows, 0.53, 3.15, [1.1, 11.17], rowh=0.48, size=10.5, aligns=[C, L])

    # ------------------------------------------------------------------ 3. leilão: resultado
    pmin = {"1": 8.2 / 2.0313, "2": 7.286 / 2.2968, "3": 2.201 / 1.90, "4": 7.203 / 2.8775}
    s = dk.prep(nxt(), "Leilão da CEDAE | Modelagem e resultado",
                "R$ 22,7 bi em abr/21 (ágio de 114% sobre a outorga mínima de R$ 10,6 bi) e mais R$ 2,2 bi no Bloco 3 em dez/21; a Aegea levou os Blocos 1 e 4",
                "Fontes | Edital de Concorrência Internacional (Estado do RJ/BNDES); resultado do leilão (B3, 30/04/2021 e 29/12/2021); Aegea, planilha de fundamentos 3T26; "
                "Plano de Negócios Referencial dos Blocos 1 e 4. Outorga mínima implícita no ágio divulgado.")
    rows = [["Bloco", "Área atendida", "Vencedor", "Outorga mínima", "Lance", "Ágio"],
            ["1", "Zona Sul do Rio + 18 municípios (São Gonçalo, Itaboraí, Maricá, Magé...)", "Aegea", "R$ " + br(pmin["1"], 1) + " bi", "R$ 8,2 bi", "103%"],
            ["2", "Barra e Jacarepaguá + Miguel Pereira e Paty do Alferes", "Iguá", "R$ " + br(pmin["2"], 1) + " bi", "R$ 7,3 bi", "130%"],
            ["3", "Zona Oeste do Rio + municípios do interior (relicitado em dez/21)", "Águas do Brasil", "R$ " + br(pmin["3"], 1) + " bi", "R$ 2,2 bi", "90%"],
            ["4", "Centro e Zona Norte do Rio + 8 municípios da Baixada Fluminense", "Aegea", "R$ " + br(pmin["4"], 1) + " bi", "R$ 7,2 bi", "188%"],
            ["Total", "", "", "R$ " + br(sum(pmin.values()), 1) + " bi", "R$ 24,9 bi", br((24.89 / sum(pmin.values()) - 1) * 100, 0) + "%"]]
    hl = {(r, c): "DCEBF7" for r in (1, 4) for c in range(6)}
    dk.table(s, rows, 0.53, 1.5, [0.7, 5.6, 1.6, 1.55, 1.35, 1.0], rowh=0.42, size=10.5, styles=["h", "n", "n", "n", "n", "t"],
             aligns=[C, L, L, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT], hl=hl)
    for i, (v, l) in enumerate([("R$ 15,4 bi", "Outorga Aegea (Blocos 1 + 4)"), ("9,1 mi", "População atendida (27 municípios)"),
                                ("R$ 26,7 bi", "Capex de referência B1+B4 (R$ 2018)"), ("2056", "Fim das concessões (35 anos)")]):
        dk.kpi(s, 0.53 + i * 3.08, 4.25, 2.93, v, l, h=0.95, vsize=20)
    dk.box(s, 0.53, 5.4, 12.27, 1.2, LIGHT)
    dk.bullets(s, [
        [("Ágio alto = premissas agressivas: ", {"bold": True}), ("o Bloco 4 saiu por 2,9x a outorga mínima. O plano do Estado partia do cadastro da CEDAE, "
                                                                 "com perdas e inadimplência subestimadas (ver Análise financeira).", {})],
        [("Outorga paga com dívida e capital: ", {"bold": True}), ("65% na assinatura (ago/21) e o restante até 2024; R$ 15,6 bi pagos no total, com correção.", {})],
    ], 0.68, 5.5, 12.0, 1.05, 10.5, gap=4)

    # ------------------------------------------------------------------ 3. leilão: modelo pós-leilão
    s = dk.prep(nxt(), "Leilão da CEDAE | Modelo pós-leilão",
                "A CEDAE continua produzindo e vende água tratada às concessionárias; a Águas do Rio distribui, coleta e trata esgoto e cobra do usuário",
                "Fontes | Contrato de Concessão (minuta padrão Blocos 1-4); Contrato de Interdependência; Aegea, planilha de fundamentos 3T26 (Visão Geral dos Ativos); DFs 2025 e ITR 3T26 das SPEs.")
    node(dk, s, 0.6, 1.65, 2.6, 0.95, "CEDAE (estatal)", "Captação e tratamento (Guandu, Imunana-Laranjal)", fill=MID)
    node(dk, s, 4.3, 1.65, 3.0, 0.95, "Águas do Rio 1 e 4", "Distribuição de água, coleta e tratamento de esgoto", fill=NAVY)
    node(dk, s, 8.4, 1.65, 2.4, 0.95, "Usuários", "~9,1 mi de pessoas em 27 municípios", fill=OGREEN)
    node(dk, s, 4.3, 3.35, 3.0, 0.85, "Estado do RJ + municípios", "Poder concedente (Região Metropolitana)", fill=GREY)
    node(dk, s, 8.4, 3.35, 2.4, 0.85, "Agenersa", "Agência reguladora estadual", fill=GREY)
    arrow(s, 3.2, 2.0, 4.3, 2.0)
    dk.text(s, "água tratada", 3.2, 1.72, 1.1, 0.25, 9, GREY, italic=True, align=C)
    arrow(s, 4.3, 2.35, 3.2, 2.35, color=AMBER)
    dk.text(s, "R$/m³", 3.2, 2.4, 1.1, 0.25, 9, AMBER, italic=True, align=C)
    arrow(s, 7.3, 2.0, 8.4, 2.0)
    dk.text(s, "serviço", 7.3, 1.72, 1.1, 0.25, 9, GREY, italic=True, align=C)
    arrow(s, 8.4, 2.35, 7.3, 2.35, color=AMBER)
    dk.text(s, "tarifa", 7.3, 2.4, 1.1, 0.25, 9, AMBER, italic=True, align=C)
    arrow(s, 5.8, 3.35, 5.8, 2.6, color=GREY, dash=True)
    dk.text(s, "contrato e metas", 5.85, 2.85, 1.5, 0.25, 9, GREY, italic=True)
    arrow(s, 8.4, 3.78, 7.3, 3.78, color=GREY, dash=True)
    dk.text(s, "regula", 7.4, 3.5, 0.9, 0.25, 9, GREY, italic=True, align=C)
    dk.card(s, 11.0, 1.5, 1.8, 2.85, "Metas", ["Água 99%: 2031", "Esgoto 90%: 2033", "Perdas 25%: ~10 anos"], size=10)
    rows = [["Termo", "Condição", "Por que importa"],
            ["Compra de água", "Take-or-pay de ~1,0 bi m³/ano até 2027; R$ 2,26/m³ corrigido pelo IPCA",
             "Maior custo da SPE; o take-or-pay acaba em 2027"],
            ["Desconto CEDAE", "24,13% sobre o preço da água, aplicado até abr/26; contestado pela CEDAE no TJRJ",
             "Sem ele, a margem cai vários pontos (ver cenários)"],
            ["Tarifa", "Reajuste anual por cesta (IRC: mão de obra, energia, IPCA, água CEDAE e INCC); revisão a cada 5 anos (1ª em nov/26)",
             "Repasse do custo da água à tarifa com defasagem"],
            ["Esgoto", "Paridade de 100% com a tarifa de água onde há serviço", "Expansão de esgoto dobra a receita por economia"],
            ["Caixa mínimo", "R$ 120 mi (Bloco 1) e R$ 180 mi (Bloco 4)", "Recurso preso na SPE"]]
    dk.table(s, rows, 0.53, 4.5, [1.8, 6.6, 3.87], rowh=0.36, size=9.5, aligns=[L, L, L])

    # ------------------------------------------------------------------ 4. Aegea: visão geral
    at = D["ativos"]
    pop_tot = sum(a["pop"] for a in at)
    s = dk.prep(nxt(), "Aegea | Visão geral",
                "Maior operadora privada de saneamento do Brasil: ~28 mi de pessoas atendidas, e a Águas do Rio é o maior ativo do grupo",
                "Fontes | Aegea, planilha de fundamentos 3T26 (abas Visão Geral dos Ativos, Aegea Eco e Endividamento). Visão Ecossistema = Aegea consolidada + Águas do Rio e Parsan (não consolidadas).")
    dk.text(s, "AEGEA SANEAMENTO E PARTICIPAÇÕES S.A.", 0.53, 1.45, 6.5, 0.3, 14, NAVY, bold=True)
    dk.bullets(s, [
        "Fundada em 2010 pela Equipav; hoje com GIC (Singapura) e Itaúsa como sócios relevantes.",
        "Concessões e PPPs em 15 estados; os oito principais ativos somam " + br(pop_tot, 1) + " mi de pessoas.",
        "Cresceu por leilões do novo marco: CEDAE (2021), Corsan (2022), Piauí (2024) e Pará (2025).",
    ], 0.53, 1.85, 6.2, 1.35, 10.5, gap=4)
    dk.text(s, "Ecossistema Aegea | 3T26", 0.53, 3.15, 6.2, 0.25, 11, NAVY, bold=True)
    for i, (v, l) in enumerate([(br(D["eco_econ"] / 1e6, 1) + " mi", "Economias"),
                                ("R$ " + br(D["eco_ebitda"][-1], 1) + " bi", "EBITDA 12m"),
                                ("R$ " + br(D["eco_dl"][-1], 1) + " bi", "Dívida líquida"),
                                (br(D["eco_lev"][-1], 2) + "x", "DL / EBITDA")]):
        dk.kpi(s, 0.53 + i * 1.57, 3.45, 1.47, v, l, h=0.85, vsize=15)
    rows = [["Ativo", "UF", "Início", "Univers. (água/esgoto)", "Fim"]]
    for a in at:
        ini = a["inicio"].year if hasattr(a["inicio"], "year") else a["inicio"]
        uf = {"Rio de Janeiro": "RJ", "Rio Grande do Sul": "RS", "Mato Grosso do Sul": "MS", "Amazonas": "AM", "Piauí": "PI", "Pará": "PA"}[a["uf"]]
        rows.append([a["nome"].replace(" (Blocos 1 e 4)", " (B1 e B4)"), uf, str(ini), f"{a['ua']} / {a['ue']}", str(a["fim"])])
    dk.table(s, rows, 0.53, 4.5, [2.4, 0.5, 0.75, 1.6, 0.75], rowh=0.24, size=9, aligns=[L, C, C, C, C],
             hl={(1, c): "DCEBF7" for c in range(5)})
    srt = sorted(at, key=lambda a: -a["pop"])
    dk.chart(s, XL_CHART_TYPE.BAR_CLUSTERED, [a["nome"].replace(" (Blocos 1 e 4)", "") for a in srt][::-1],
             [("População", [a["pop"] for a in srt][::-1])], 6.95, 1.45, 5.85, 5.2,
             title="População atendida por ativo | milhões", colors=[NAVY], fmt='0.0', gap=45)

    # ------------------------------------------------------------------ 4. Aegea: estrutura societária
    s = dk.prep(nxt(), "Aegea | Estrutura societária",
                "A Aegea tem 74,9% da Águas do Rio, mas a registra por equivalência: a dívida das SPEs fica fora do balanço societário da holding",
                "Fontes | Relatório XP (31/07/2026), tabela 03 e gráficos 10-11; FRE 2026 da Águas do Rio 1 (item 6.1); comunicados do aumento de capital de 2026 (participação pós-aumento a confirmar).")
    for i, (n, p) in enumerate([("Equipav", "50,3%"), ("GIC", "35,7%"), ("Itaúsa", "14,0%")]):
        node(dk, s, 2.2 + i * 2.2, 1.45, 1.9, 0.6, n, "capital total: " + p, fill=MID, size=10.5, subsize=8.5)
        line(s, 3.15 + i * 2.2, 2.05, 3.15 + i * 2.2, 2.25)
    line(s, 3.15, 2.25, 7.55, 2.25)
    arrow(s, 5.35, 2.25, 5.35, 2.5)
    node(dk, s, 3.9, 2.5, 2.9, 0.7, "Aegea Saneamento", "holding (societário)", fill=NAVY, size=12)
    line(s, 5.35, 3.2, 5.35, 3.45)
    subs = ["Corsan", "Guariroba", "Prolagos", "Manaus", "Teresina", "Pará A-D", "Piauí"]
    line(s, 1.03, 3.45, 9.6, 3.45)
    for i, n in enumerate(subs):
        x = 0.53 + i * 1.12
        arrow(s, x + 0.5, 3.45, x + 0.5, 3.7)
        node(dk, s, x, 3.7, 1.0, 0.5, n, fill=LBLUE, fg=NAVY, size=9.5)
    dk.text(s, "consolidadas (participações variam por ativo)", 0.53, 4.25, 7.7, 0.25, 8.5, GREY, italic=True, align=C)
    # Águas do Rio
    arrow(s, 9.6, 3.45, 9.6, 3.7)
    dk.text(s, "74,9%", 9.65, 3.47, 0.7, 0.22, 9, NAVY, bold=True)
    node(dk, s, 8.6, 3.7, 2.0, 0.75, "Águas do Rio Investimentos", "equivalência patrimonial", fill=NAVY, size=10, subsize=8.5)
    co = [("GIC (Colibri Verde FIP)", "17,8%"), ("Itaúsa", "4,8%"), ("Angelo Investment", "2,6%")]
    for i, (n, p) in enumerate(co):
        dk.text(s, f"{n}: {p}", 10.85, 3.65 + i * 0.27, 2.0, 0.25, 9, TXT)
    line(s, 10.6, 4.07, 10.8, 4.07, color=GREY)
    line(s, 9.6, 4.45, 9.6, 4.65)
    line(s, 8.95, 4.65, 10.25, 4.65)
    for i, n in enumerate(["Águas do Rio 1", "Águas do Rio 4"]):
        x = 8.35 + i * 1.3
        arrow(s, x + 0.6, 4.65, x + 0.6, 4.85)
        node(dk, s, x, 4.85, 1.2, 0.55, n, "100%", fill=OGREEN, size=9.5, subsize=8)
    dk.box(s, 0.53, 5.65, 12.27, 0.95, LIGHT)
    dk.bullets(s, [
        [("Classes de ações da Rio Investimentos: ", {"bold": True}), ("a Aegea tem 100% das ON e 49,8% do capital votante; GIC e Itaúsa entram via PNA (voto e 15% do lucro). "
                                                                        "As PNB (3% fixo) ganham voto se ficarem três exercícios sem dividendo.", {})],
        [("Duas visões: ", {"bold": True}), ("Aegea societária (consolida 100% de Corsan e demais) e Ecossistema (soma Águas do Rio e Parsan). O covenant da Aegea usa a societária.", {})],
    ], 0.68, 5.72, 12.0, 0.9, 10, gap=3)

    # ------------------------------------------------------------------ 4. Aegea: endividamento
    s = dk.prep(nxt(), "Aegea | Endividamento e alavancagem",
                "Alavancagem de 4,3x no Ecossistema e dívida da holding multiplicada por 19x desde 2020; a resposta em 2026 foi corte de dividendos e aumento de capital",
                "Fontes | Aegea, planilha de fundamentos 3T26 (abas Aegea Eco, Holding, Endividamento e Dividendos); FRE 2026 da Águas do Rio 1 (covenant da Aegea); comunicados de 2026.")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [str(y) for y in D["hold_years"]], [("Dívida líquida da holding", D["hold_dl"])],
             0.53, 1.45, 4.1, 3.0, title="Dívida líquida da holding | R$ bi", colors=[NAVY], fmt='0.0', gap=50)
    gf = dk.chart(s, XL_CHART_TYPE.LINE_MARKERS, D["eco_q"], [("DL/EBITDA Ecossistema", D["eco_lev"])],
                  4.75, 1.45, 4.0, 3.0, title="DL / EBITDA 12m (Ecossistema) | x", colors=[NAVY], fmt='0.00"x"',
                  label_pos=XL_LABEL_POSITION.ABOVE)
    va = gf.chart.value_axis
    va.minimum_scale, va.maximum_scale = 3.0, 5.0
    dd = D["debt"]
    order = ["Debêntures CDI", "Debêntures IPCA e pré", "Bonds e empréstimos em US$", "Bancos de fomento e multilaterais"]
    rows = [["Dívida bruta consolidada (3T26)", "R$ bi", "%"]] + [[k, br(dd[k], 1), br(dd[k] / D["debt_tot"] * 100, 0) + "%"] for k in order] + \
           [["Total (societário)", br(D["debt_tot"], 1), "100%"]]
    dk.table(s, rows, 8.9, 1.5, [2.6, 0.7, 0.6], rowh=0.36, size=9.5, styles=["h", "n", "n", "n", "n", "t"])
    dk.text(s, "Sem Águas do Rio (R$ ~16 bi nas SPEs, fora do societário).", 8.9, 3.75, 3.9, 0.4, 8.5, GREY, italic=True)
    rows = [["Holding (R$ bi)", "2024", "2025", "9M26"],
            ["Dividendos pagos aos acionistas"] + [br(v, 2) for v in D["div_pagos"]],
            ["Recebido de subsidiárias e Parsan"] + [br(v, 2) for v in D["div_receb"]]]
    dk.table(s, rows, 0.53, 4.7, [3.2, 0.9, 0.9, 0.9], rowh=0.33, size=9.5)
    dk.card(s, 6.6, 4.35, 6.2, 2.25, "Leitura", [
        [("Covenant da Aegea: ", {"bold": True}), ("dívida financeira líquida / EBITDA ≤ 4,5x (societário; 3,78x em dez/25).", {})],
        [("2026: ", {"bold": True}), ("dividendos praticamente zerados no 9M26 e aumento de capital de até R$ 2,1 bi liderado por GIC e Itaúsa.", {})],
        [("Exposição cambial relevante ", {"bold": True}), ("(~31% da dívida em US$, com hedge parcial por derivativos).", {})],
    ], size=10)
    dk.text(s, "Covenant e aumento de capital: FRE 2026 e comunicados ao mercado.", 0.53, 5.85, 5.8, 0.3, 8.5, GREY, italic=True)

    # ------------------------------------------------------------------ 4. Aegea: implicações
    s = dk.prep(nxt(), "Aegea | O que a holding significa para a Águas do Rio",
                "O crédito das SPEs depende do suporte da Aegea até a universalização, e um evento na Aegea contamina as debêntures da Águas do Rio",
                "Fontes | FRE 2026 da Águas do Rio 1 (garantias, ESA e vencimento antecipado); relatório XP (31/07/2026); modelo Vision v1 (aba XP x Modelo); notas do caso.")
    cards = [
        ("Suporte (positivo)", OGREEN, [
            "Equity Support Agreement (ESA) da Aegea e da Rio Investimentos: aporte para manter o ICSD ≥ 1,05x até a universalização.",
            "Acionistas com capacidade financeira (GIC, Itaúsa) e histórico de aportes; aumento de capital em 2026.",
            "Ativo estratégico: maior concessão do grupo e vitrine do novo marco."]),
        ("Contágio (negativo)", RED, [
            "Pedido de RJ/RE da Aegea ou da Rio Investimentos é evento de vencimento antecipado das debêntures e do BNDES das SPEs.",
            "Garantias compartilhadas: ações da Rio Investimentos, recebíveis e contas das SPEs.",
            "Holding alavancada concorre por caixa com Corsan, Pará (aportes mínimos de R$ 2,0 bi até 2032) e novos leilões."]),
        ("Quanto suporte será preciso", NAVY, [
            "XP (base): aportes de R$ 2,3 bi até 2029; stress: R$ 6,0 bi.",
            "Modelo Vision v1: necessidade de funding de ~R$ 9,5 bi até 2035 (aportes ou dívida nova).",
            "A pergunta do crédito é a capacidade e a disposição da Aegea de aportar 4x o que o mercado precifica."]),
    ]
    for i, (h, col, b) in enumerate(cards):
        dk.card(s, 0.53 + i * 4.12, 1.5, 3.97, 4.0, h, b, size=12, head_fill=col)
    dk.box(s, 0.53, 5.7, 12.27, 0.9, LBLUE)
    dk.text(s, "Próximo passo: entrar na Águas do Rio (seção 5) e medir, com o histórico e o modelo, quanto do serviço da dívida as SPEs pagam sozinhas "
               "e quanto depende da Aegea.", 0.7, 5.85, 11.9, 0.6, 11, NAVY, bold=True)

    prs.save(out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=TEMPLATE)
    ap.add_argument("--out", default=os.path.join(HERE, "VisionBrazil_AguasDoRio_v1.pptx"))
    a = ap.parse_args()
    if not SKILL:
        raise SystemExit("Defina PPTX_SKILL com o diretório do skill pptx (scripts add_slide.py e clean.py).")
    print("ok", build(a.template, a.out))
