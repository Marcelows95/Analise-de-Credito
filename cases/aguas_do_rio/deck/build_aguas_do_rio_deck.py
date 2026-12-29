"""Deck de comitê da Águas do Rio (debêntures das SPEs Águas do Rio 1 e 4) no padrão Vision Brazil.

Roteiro (formato de slides do deck da Oncoclínicas, sem agenda): 1. setor; 2. Aegea; 3. Águas do Rio;
4. o que aconteceu; 5. edital × realizado; 6. debêntures e endividamento; 7. oportunidade no secundário e cenários;
8. projeções financeiras, com divisórias numeradas. A ordem é dada por ORDEM.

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
from datetime import date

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
br = rz.br
NAVY, GREY, TXT, LBLUE, MID, GREEN, RED, WHITE = rz.NAVY, rz.GREY, rz.TXT, rz.LBLUE, rz.MID, rz.GREEN, rz.RED, rz.WHITE
# Layout das apresentações Vision de dez/26 (FIDC Distressed, Multi-Strategy Pipeline e Special Situations)
LIGHT = RGBColor(0xEE, 0xF3, 0xF8)    # faixa de KPIs / painéis
BORDER = RGBColor(0xD9, 0xD9, 0xD9)   # contorno dos cards
DOT = RGBColor(0x0F, 0x39, 0x64)      # marcador dos bullets
SUB = RGBColor(0x1A, 0x1A, 0x1A)      # subtítulo
SRCC = RGBColor(0x59, 0x59, 0x59)     # fonte
DIV2 = RGBColor(0x17, 0x59, 0x9E)     # segunda faixa da divisória
_SHADOW = ('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:outerShdw blurRad="50800" dist="19050" '
           'dir="5400000" algn="t" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="20000"/></a:srgbClr></a:outerShdw></a:effectLst>')


class Deck(rz.Deck):
    """Componentes no padrão novo: cards brancos com contorno, sombra e badge numerado; KPIs em faixa clara (valor em cima)."""

    def prep(self, slide, title, subtitle=None, source=None):
        self.ncard = 0
        super().prep(slide, title, None, None)
        if subtitle:
            self.text(slide, subtitle, 0.53, 1.01, 12.1, 0.33, 12, SUB)
        if source:
            self.text(slide, source, 0.32, 7.03, 9.5, 0.3, 8, SRCC)
        return slide

    def shadow(self, shp):
        sp = shp._element.spPr
        for e in sp.findall(qn("a:effectLst")):
            sp.remove(e)
        anchor = sp.find(qn("a:ln"))
        if anchor is None:
            anchor = sp.find(qn("a:solidFill"))
        anchor.addnext(etree.fromstring(_SHADOW))
        return shp

    def panel(self, slide, x, y, w, h, fill=WHITE):
        b = self.box(slide, x, y, w, h, fill, line=BORDER)
        b.adjustments[0] = 0.04
        b.line.width = Pt(1)
        return self.shadow(b)

    def badge(self, slide, x, y, txt, fill=NAVY, w=0.42, h=0.34, size=13):
        b = self.box(slide, x, y, w, h, fill)
        b.adjustments[0] = 0.12
        self.text(slide, txt, x, y, w, h, size, WHITE, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        return b

    def kpi(self, slide, x, y, w, value, label, h=0.95, vsize=20, fill=None, vcolor=NAVY):
        b = self.box(slide, x, y, w, h, LIGHT if fill is None or fill == rz.LIGHT else fill, line=BORDER)
        b.line.width = Pt(1)
        self.text(slide, value, x + 0.12, y + 0.1, w - 0.24, 0.42, vsize, vcolor, bold=True, align=PP_ALIGN.CENTER)
        self.text(slide, label, x + 0.1, y + h - 0.36, w - 0.2, 0.3, 9, GREY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    def card(self, slide, x, y, w, h, head, body, fill=None, size=10.5, head_fill=None):
        self.ncard = getattr(self, "ncard", 0) + 1
        if fill is None or fill in (rz.LIGHT, LIGHT):
            self.panel(slide, x, y, w, h)
        else:
            self.panel(slide, x, y, w, h, fill)
        self.badge(slide, x + 0.15, y + 0.12, str(self.ncard), head_fill or NAVY)
        self.text(slide, head, x + 0.68, y + 0.12, w - 0.83, 0.34, 12, NAVY, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        if isinstance(body, list):
            self.bullets(slide, body, x + 0.15, y + 0.56, w - 0.3, h - 0.62, size)
        else:
            self.text(slide, body, x + 0.15, y + 0.56, w - 0.3, h - 0.62, size)

    def bullets(self, slide, items, x, y, w, h, size=11, color=TXT, gap=6):
        tb = super().bullets(slide, items, x, y, w, h, size, color, gap)
        for p_ in tb.text_frame.paragraphs:
            pPr = p_._p.get_or_add_pPr()
            bu = pPr.find(qn("a:buChar"))
            if bu is not None and pPr.find(qn("a:buClr")) is None:
                clr = etree.SubElement(pPr, qn("a:buClr"))
                etree.SubElement(clr, qn("a:srgbClr")).set("val", "0F3964")
                bu.addprevious(clr)
                sz = etree.Element(qn("a:buSzPct")); sz.set("val", "120000")
                bu.addprevious(sz)
        return tb


PALE = RGBColor(0xA9, 0xC4, 0xE0)
OGREEN = RGBColor(0x1E, 0x8E, 0x4E)
SKY = RGBColor(0x5B, 0x9B, 0xD5)
AMBER = RGBColor(0xC9, 0x8A, 0x10)
L, C = PP_ALIGN.LEFT, PP_ALIGN.CENTER

N_CONTEUDO = 70  # slides de conteúdo criados no template; os não usados são removidos no fim
# Ordem final: prefixos de título, por seção do roteiro; "DIVn" = divisória da seção n. Slides fora da lista são removidos.
SECOES = ['Setor de saneamento', 'Aegea', 'Águas do Rio', 'O que aconteceu', 'Edital × realizado', 'Debêntures e endividamento', 'Oportunidade no secundário e cenários', 'Projeções financeiras']
ORDEM = [
    # 1. Setor
    "DIV1",
    "Setor de Saneamento | Cobertura", "Setor de Saneamento | Negócio", "Marco Regulatório | Lei", "Marco Regulatório | Linha do tempo",
    "Análise de concorrentes",
    # 2. Aegea
    "DIV2",
    "Overview | Aegea", "Estrutura acionária", "Águas do Rio no portfólio", "Aegea | Endividamento", "Aegea | O que a holding",
    # 3. Águas do Rio
    "DIV3",
    "Overview | Águas do Rio", "Leilão da CEDAE | Modelagem", "Leilão da CEDAE | Modelo pós-leilão", "Águas do Rio | Ficha",
    "Metas e obrigações", "Águas do Rio | Metas contratuais",
    # 4. O que aconteceu
    "DIV4",
    "Trajetória da companhia", "Águas do Rio | Cadastro", "Águas do Rio | Regulação", "Financials | Histórico", "Financials | Resultado trimestral",
    # 5. Edital × realizado
    "DIV5",
    "Edital × realizado | Economias de água", "Edital × realizado | Economias de esgoto", "Edital × realizado | Receita",
    "Edital × realizado | Capex", "Edital × realizado | Perdas", "Edital × realizado | Inadimplência", "Edital × realizado | Margem",
    # 6. Debêntures e endividamento
    "DIV6",
    "Debêntures | Emissões em circulação", "Debêntures | 2ª emissão", "Debêntures | 3ª emissão", "Debêntures | 4ª emissão",
    "Debêntures | Estrutura de dívida", "Financials | Dívida e amortização", "Debêntures | Covenants",
    # 7. Oportunidade no secundário e cenários
    "DIV7",
    "Debêntures | Preço no mercado", "Cenários | Base Vision", "Cenários | De onde vem", "Cenários | Quanto vale",
    "Cenários | Recuperação na extinção", "Cenários | Retorno do debenturista",
    "Sensibilidade de aquisição | Retorno", "Sensibilidade de aquisição | TIR",
    # 8. Projeções financeiras
    "DIV8",
    "Financials | Premissas Vision", "DRE | Premissas", "Fluxo de caixa | Premissas", "Valuation | Premissas", "Balanço patrimonial",
    "Indicadores financeiros", "Financials | Vision Brazil × XP",
]


def reorder(prs, reg, divs, conteudo):
    """Reordena os slides pela lista ORDEM, remove os slides de conteúdo não usados e renumera as páginas."""
    slides = list(prs.slides)
    cover, disc = slides[0], slides[-1]
    final, usados = [cover], set()
    for pre in ORDEM:
        if pre.startswith("DIV"):
            final.append(divs[int(pre[3:]) - 1])
            continue
        hit = [t for t in reg if t.startswith(pre)]
        if len(hit) != 1:
            raise SystemExit(f"ORDEM: prefixo {pre!r} casa com {hit}")
        final.append(reg[hit[0]])
        usados.add(hit[0])
    sobra = set(reg) - usados
    if sobra:
        raise SystemExit(f"Slides sem lugar na ORDEM: {sorted(sobra)}")
    final.append(disc)
    lst = prs.slides._sldIdLst
    by_id = {sid.get("id"): sid for sid in lst}
    sid_of = {id(sl): by_id[str(sl.slide_id)] for sl in slides}
    keep = {id(x) for x in final}
    for sl in slides:
        if id(sl) not in keep:
            sid = sid_of[id(sl)]
            lst.remove(sid)
            prs.part.drop_rel(sid.get(qn("r:id")))
    for sid in list(lst):
        lst.remove(sid)
    for i, sl in enumerate(final):
        lst.append(sid_of[id(sl)])
        for sh in sl.shapes:
            if sh.name == "Slide Number Placeholder 5" and sh.has_text_frame and sh.text_frame.paragraphs[0].runs:
                sh.text_frame.paragraphs[0].runs[0].text = str(i + 1)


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
    """Divisória no padrão novo: duas faixas sobrepostas (seção e título), sangrando à esquerda."""
    for sh in list(slide.shapes):
        if sh.name in ("Rectangle: Rounded Corners 2", "TextBox 3"):
            sh._element.getparent().remove(sh._element)
    for k, (x, y, fill, txt) in enumerate([(-0.32, 3.28, NAVY, f"Seção {num}"), (-0.14, 4.03, DIV2, title)]):
        b = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(9.14), Inches(0.95))
        b.fill.solid()
        b.fill.fore_color.rgb = fill
        b.line.fill.background()
        b.shadow.inherit = False
        tb = slide.shapes.add_textbox(Inches(x + 0.56), Inches(y + 0.16), Inches(8.4), Inches(0.62))
        tf = tb.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.word_wrap = True
        tf.paragraphs[0].alignment = PP_ALIGN.LEFT
        r = tf.paragraphs[0].add_run()
        r.text = txt
        r.font.size, r.font.bold, r.font.name = Pt(28), True, "Arial"
        r.font.color.rgb = WHITE


# ------------------------------------------------------------------------------------------------ dados (planilha de fundamentos Aegea 3T26)
# Modelo Vision v1 (aba Rio 1+4 recalculada; R$ mil ÷ 1.000 = R$ mi), 2026-2040
MODELO = dict(
    rol=[6195, 7089, 7392, 8085, 8690, 9322, 10025, 10810, 11669, 12552, 13496, 14513, 15555, 16678, 17883],
    ebitda=[1972, 2435, 2470, 2848, 3161, 3478, 3833, 4152, 4518, 4878, 5254, 5674, 6082, 6525, 7004],
    capex=[1482, 1697, 1770, 1936, 2082, 2235, 2404, 2594, 2329, 2000, 1605, 1140, 594, 636, 682],
    fcff=[323, 550, 552, 723, 898, 1067, 1254, 1379, 1834, 2466, 3173, 3947, 4815, 5234, 5536],
    juros=[1512, 1616, 1624, 1701, 1729, 1732, 1725, 1711, 1706, 1720, 1752, 1784, 1851, 1743, 1616],
    amort=[34, 137, 443, 572, 881, 1055, 1229, 1298, 1138, 764, 798, 845, 2407, 2551, 2704],
    funding=[0, 338, 920, 1593, 1756, 1764, 1744, 1674, 1054, 78, 0, 0, 0, 0, 0],
    lev=[8.23, 7.07, 7.57, 6.73, 6.11, 5.55, 5.01, 4.60, 4.22, 3.98, 3.72, 3.37, 2.92, 2.69, 2.27],
    icsd=[0.42, 0.48, 0.36, 0.37, 0.39, 0.43, 0.47, 0.50, 0.69, 1.04, 1.30, 1.56, 1.19, 1.28, 1.31],
)
# Valuation do modelo v1 (aba Valuation, R$ mi): EV do FCFF 2027-56 a WACC nominal de 16,2%, sem perpetuidade
VAL = dict(ev=8505, db=17843, cx=1610, dl=16233, ebitda27=2435, ebitda_ltm=2555, wacc=16.2, comps_med=8.2)
IPCA = {2021: 10.06, 2022: 5.78, 2023: 4.62, 2024: 4.83, 2025: 4.26, 2026: 5.25}  # IBGE até 2025; 2026E da XP
# Plano de Negócios Referencial: receita de água e esgoto, Blocos 1 + 4, R$ mi correntes, 2026-2033 (aba Plano x Modelo)
EDITAL_REC = [9995, 10753, 11570, 12202, 12802, 13428, 14397, 15710]
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "modelos"))
from xp_dados import XP_BASE, XP_STRESS, YEARS as XP_YEARS  # noqa: E402
from plano_referencial_dados import PLANO  # noqa: E402
from deck_modelo_dados import M as MM  # noqa: E402
from concorrentes_dados import CONC  # noqa: E402

# Realizado 2022-25 por SPE (aba Plano x Modelo do modelo v1, a partir das abas Rio 1 e Rio 4 da planilha de fundamentos):
# economias faturadas (mil), receita de água + esgoto, capex e EBITDA ex-margem de construção (R$ mi), perdas SNIS (%)
REAL = {
    "Rio 1": dict(eco_a=[840.8, 906.4, 664.7, 674.8], eco_e=[347.8, 362.2, 347.8, 357.9], rec=[1533.4, 1949.2, 1703.3, 1971.5],
                  capex=[420.7, 495.7, 459.3, 454.3], ebitda=[508.3, 648.0, 668.9, 601.3], perdas=[65.3, 49.7, 48.0, 42.8]),
    "Rio 4": dict(eco_a=[1941.0, 2190.4, 1355.9, 1362.4], eco_e=[1064.0, 1101.1, 941.5, 956.6], rec=[4133.2, 4792.2, 3791.8, 4284.6],
                  capex=[702.3, 1075.7, 988.8, 877.0], ebitda=[907.9, 1306.8, 1300.2, 1073.0], perdas=[70.4, 53.2, 48.0, 47.9]),
}
IPCA_IDX = [1.2694, 1.3280, 1.3922, 1.4515]  # IPCA acumulado de dez/2018 ao fim de 2022-25 (plano em R$ de dez/2018)


# Debêntures em circulação: SND/debentures.com.br (características, VNA em 28/12/2026) e ANBIMA
# (arquivo db261224.txt, PU e % do PU par; taxa indicativa não divulgada para as séries da Águas do Rio).
# (ticker, SPE, emissão/série, emissão, qtd emitida (mi), VNA unitário, taxa IPCA+, 1ª amort., nº parcelas, vencimento, último juros, % PU par)
DEBS = [
    ("RISP12", "Rio 1", "2ª / 1ª", "jul/23", 166.991706, 11.636983, 6.90, date(2027, 7, 15), 14, "jan/34", date(2026, 7, 15), 63.8917),
    ("RISP22", "Rio 1", "2ª / 2ª", "jul/23", 182.217294, 11.636983, 7.20, date(2034, 7, 15), 16, "jan/42", date(2026, 7, 15), 56.4270),
    ("RISP13", "Rio 1", "3ª / única", "set/23", 0.795, 1157.98598, 6.71, None, 47, "out/51", None, None),
    ("RISP14", "Rio 1", "4ª / 1ª", "mar/24", 615.440144, 1.130013, 7.3591, date(2028, 3, 15), 14, "set/34", date(2026, 9, 15), 65.1692),
    ("RISP24", "Rio 1", "4ª / 2ª", "mar/24", 671.5546, 1.130013, 7.692, date(2035, 3, 15), 16, "set/42", date(2026, 9, 15), 56.6831),
    ("RIS412", "Rio 4", "2ª / 1ª", "jul/23", 98.074494, 11.636983, 6.90, date(2027, 7, 15), 14, "jan/34", date(2026, 7, 15), 63.5756),
    ("RIS422", "Rio 4", "2ª / 2ª", "jul/23", 107.016506, 11.636983, 7.20, date(2034, 7, 15), 16, "jan/42", date(2026, 7, 15), 55.5641),
    ("RIS413", "Rio 4", "3ª / única", "set/23", 1.27, 1157.98598, 6.71, None, 47, "out/51", None, None),
    ("RIS414", "Rio 4", "4ª / 1ª", "mar/24", 1022.239856, 1.130013, 7.3591, date(2028, 3, 15), 14, "set/34", date(2026, 9, 15), 66.4997),
    ("RIS424", "Rio 4", "4ª / 2ª", "mar/24", 1115.4454, 1.130013, 7.692, date(2035, 3, 15), 16, "set/42", date(2026, 9, 15), 56.1516),
]
D_PRECO = date(2026, 12, 24)
NTNB = {2031: 7.15, 2033: 7.31, 2035: 7.33, 2037: 7.33}  # ANBIMA ms261224, taxa indicativa (% a.a. real)


def implied(c, first_amort, n, last_coupon, pct):
    """Taxa real implícita no % do PU par, supondo amortização linear (1/n do VNA) e juros semestrais."""
    ds, y, m = [], last_coupon.year, last_coupon.month
    while len(ds) < 80:
        m += 6
        if m > 12:
            m, y = m - 12, y + 1
        ds.append(date(y, m, 15))
    out, k, cf = 1.0, 0, []
    for d in ds:
        a = 0.0
        if d >= first_amort and k < n:
            a, k = 1.0 / n, k + 1
        cf.append(((d - D_PRECO).days / 365.25, out * ((1 + c) ** 0.5 - 1) + a))
        out -= a
        if out <= 1e-9:
            break
    price = pct * (1 + c) ** ((D_PRECO - last_coupon).days / 365.25)
    f = lambda r: sum(v / (1 + r) ** t for t, v in cf) - price
    lo, hi = -0.5, 2.0
    for _ in range(200):
        mid = (lo + hi) / 2
        lo, hi = (lo, mid) if f(lo) * f(mid) <= 0 else (mid, hi)
    r = (lo + hi) / 2
    pv = [v / (1 + r) ** t for t, v in cf]
    return r, sum(t * x for (t, _), x in zip(cf, pv)) / sum(pv)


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
    # Águas do Rio (1+4) e SPEs
    rr = wb["Rio (1+4)"]

    def rv(row, hdr, lab):
        for c in range(1, rr.max_column + 1):
            h = rr.cell(hdr, c).value
            if h == lab or (isinstance(h, str) and h.strip() == str(lab)):
                return rr.cell(row, c).value
        raise KeyError((row, hdr, lab))
    D["adr_eco_a"] = [rv(6, 4, k) / 1e6 for k in ("4T21", "4T22", "4T23", "2024", "2025", "3T26")]
    D["adr_eco_e"] = [rv(7, 4, k) / 1e6 for k in ("4T21", "4T22", "4T23", "2024", "2025", "3T26")]
    D["adr_perdas"] = [rv(29, 27, y) * 100 for y in (2022, 2023, 2024, 2025)] + [rv(29, 27, "3T26") * 100]
    D["adr_pecld"] = [rv(68, 61, y) / 1e6 for y in (2022, 2023, 2024, 2025)] + [rv(68, 61, "9M26") / 1e6]
    D["adr_recdir"] = [rv(44, 41, y) / 1e6 for y in (2022, 2023, 2024, 2025)] + [rv(44, 41, "9M26") / 1e6]
    D["adr_ebitda12"] = rv(104, 102, "3T26") / 1e6
    D["adr_dl"] = rv(105, 102, "3T26") / 1e6
    D["adr_lev"] = rv(108, 102, "3T26")
    spe = {}
    for n, sh, cap in (("Rio 1", "Rio 1 ", 111), ("Rio 4", "Rio 4 ", 113)):
        w = wb[sh]
        hdr = [w.cell(4, c).value for c in range(1, 25)]
        col = lambda lab: hdr.index(lab) + 1
        spe[n] = dict(eco_a=w.cell(6, col("3T26")).value, eco_e=w.cell(7, col("3T26")).value,
                      perdas=w.cell(28, col("3T26")).value, cob_e=w.cell(18, col(2025)).value,
                      rol=w.cell(66, col("9M26")).value / 1e6, ebitda=w.cell(80, col("9M26")).value / 1e6,
                      capex=w.cell(cap, col("9M26")).value / 1e6)
    for n, r in (("Rio 1", 29), ("Rio 4", 37)):
        spe[n]["divb"] = en.cell(r, 7).value / 1e6
    D["spe"] = spe
    # histórico consolidado (R$ bi): anos 2022-25, 9M25, 9M26 e trimestres
    H = {}
    for k, row in (("rol", 78), ("ebitda", 92), ("pecld", 68), ("capex", 124), ("lucro", 97), ("resfin", 55),
                   ("despfin", 57), ("dl", 105), ("db", 106), ("cx", 107)):
        H[k] = {lab: (rv(row, 77, lab) or 0) / 1e6 for lab in (2022, 2023, 2024, 2025, "9M25", "9M26")}
        H[k]["LTM"] = H[k][2025] - H[k]["9M25"] + H[k]["9M26"]
    for k in ("dl", "db", "cx"):
        H[k]["LTM"] = H[k]["9M26"]
    H["q"] = ["1T25", "2T25", "3T25", "4T25", "1T26", "2T26", "3T26"]
    for k, row in (("qrol", 78), ("qebitda", 92), ("qpecld", 68)):
        H[k] = [rv(row, 4, q) / 1e6 for q in H["q"]]
    D["H"] = H
    D["inad"] = [rv(33, 32, y) * 100 for y in (2022, 2023, 2024, 2025)]
    D["capex_hist"] = {y: rv(124, 77, y) / 1e6 for y in (2021, 2022, 2023, 2024, 2025)}
    am = wb["Amortizações"]
    D["amort_lab"] = ["out/26-set/27", "out-dez/27"] + [str(y) for y in range(2028, 2038)] + ["2038+"]
    D["cap"] = {n: [(en.cell(r, 2).value, en.cell(r, 5).value / 1e3, en.cell(r, 6).value / 1e3, en.cell(r, 7).value / 1e3)
                    for r in rows] for n, rows in (("Rio 1", range(25, 29)), ("Rio 4", range(33, 37)))}
    D["amort"] = [(am.cell(11, c).value + am.cell(12, c).value) / 1e3 for c in range(3, 16)]
    return D


# ------------------------------------------------------------------------------------------------ conteúdo
def build(template, out):
    D = load()
    plano = ["c"] * N_CONTEUDO + [("d", t) for t in SECOES]  # a ordem final é dada por ORDEM (reordenação no fim)
    kinds = ["c" if k == "c" else "d" for k in plano]
    work = tempfile.mkdtemp()
    prs = Presentation(structure(template, kinds, work))
    dk = Deck(prs)
    slides = list(prs.slides)
    cover, body = slides[0], slides[1:-1]
    for sh in cover.shapes:
        if sh.name == "CaixaDeTexto 7":
            runs = [r for p in sh.text_frame.paragraphs for r in p.runs]
            texts = ["Águas do Rio", "Visão geral da companhia e das debêntures"]
            for i, r in enumerate(runs):
                r.text = texts[i] if i < len(texts) else ""
        if sh.name == "CaixaDeTexto 2":
            rr = [r for p in sh.text_frame.paragraphs for r in p.runs]
            for i, r in enumerate(rr):
                r.text = "Dez/2026" if i == 0 else ""
    dk.n = 1
    conteudo = [sl for k, sl in zip(plano, body) if k == "c"]
    divs = [sl for k, sl in zip(plano, body) if k != "c"]
    for i, (sl, t) in enumerate(zip(divs, SECOES), 1):
        divider(sl, t, i)
    seq = iter(conteudo)
    reg = {}
    _prep = dk.prep

    def prep(slide, title, *a, **kw):
        reg[title] = slide
        return _prep(slide, title, *a, **kw)
    dk.prep = prep

    def nxt():
        return next(seq)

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

    # ------------------------------------------------------------------ 3. Aegea: visão geral
    at = D["ativos"]
    pop_tot = sum(a["pop"] for a in at)
    s = dk.prep(nxt(), "Overview | Aegea",
                "Maior operadora privada de saneamento do Brasil: +39 mi de pessoas em 893 cidades de 15 estados; a Águas do Rio é o maior ativo do grupo",
                "Fontes | Aegea, planilha de fundamentos 3T26 (abas Visão Geral dos Ativos, Aegea Eco e Endividamento). Aegea, apresentação institucional (nov/26). Visão Ecossistema = Aegea consolidada + Águas do Rio e Parsan (não consolidadas).")
    dk.text(s, "AEGEA SANEAMENTO E PARTICIPAÇÕES S.A.", 0.53, 1.45, 6.5, 0.3, 14, NAVY, bold=True)
    dk.bullets(s, [
        "+370 contratos de concessão e PPP com prazo médio de 31 anos; os oito principais ativos somam " + br(pop_tot, 1) + " mi de pessoas.",
        "Acionistas: Equipav (50% do capital, 65% do votante), GIC (36%) e Itaúsa (14%); R$ 10,4 bi de aportes em 5 anos.",
        "Fundada em 2010; cresceu nos leilões do novo marco: CEDAE (2021), Corsan (2022), Piauí (2024) e Pará (2025).",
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

    # ------------------------------------------------------------------ 3. Aegea: estrutura societária
    s = dk.prep(nxt(), "Estrutura acionária | Aegea e Águas do Rio",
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

    # ------------------------------------------------------------------ 3. Aegea: endividamento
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
        [("Covenant da Aegea: ", {"bold": True}), ("dívida financeira líquida / EBITDA ≤ 4,0x nas dívidas da holding e ≤ 4,5x nas das SPEs (3,78x em dez/25).", {})],
        [("2026: ", {"bold": True}), ("dividendos praticamente zerados no 9M26 e aumento de capital de até R$ 2,1 bi liderado por GIC e Itaúsa.", {})],
        [("Exposição cambial relevante ", {"bold": True}), ("(~31% da dívida em US$, com hedge parcial por derivativos).", {})],
    ], size=10)
    dk.text(s, "Covenant e aumento de capital: FRE 2026 e comunicados ao mercado.", 0.53, 5.85, 5.8, 0.3, 8.5, GREY, italic=True)

    # ------------------------------------------------------------------ 3. Aegea: implicações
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
    dk.text(s, "Próximo passo: medir, com o histórico e o modelo, quanto do serviço da dívida as SPEs pagam sozinhas "
               "e quanto depende da Aegea.", 0.7, 5.85, 11.9, 0.6, 11, NAVY, bold=True)

    # ------------------------------------------------------------------ 4. leilão: resultado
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
                                                                 "com perdas e inadimplência subestimadas (ver Edital × realizado).", {})],
        [("Outorga paga com dívida e capital: ", {"bold": True}), ("65% na assinatura (ago/21) e o restante até 2024; R$ 15,6 bi pagos no total, com correção.", {})],
    ], 0.68, 5.5, 12.0, 1.05, 10.5, gap=4)

    # ------------------------------------------------------------------ 4. leilão: modelo pós-leilão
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

    # ------------------------------------------------------------------ 5. Águas do Rio: visão geral
    sp = D["spe"]
    s = dk.prep(nxt(), "Águas do Rio | Ficha das concessões",
                "Duas concessões, uma operação: ~9 mi de pessoas no Rio e em 26 municípios; o Bloco 4 é maior e o Bloco 1 tem margem melhor",
                "Fontes | Aegea, planilha de fundamentos 3T26 (abas Rio 1, Rio 4, Rio (1+4) e Endividamento); relatório XP (31/07/2026) para a cobertura de água por bloco. "
                "EBITDA CVM 156 ex-receita de construção.")
    for i, (v, l) in enumerate([("9,1 mi", "População atendida"), (br(D["adr_eco_a"][-1], 2) + " mi", "Economias água 3T26"),
                                (br(D["adr_eco_e"][-1], 2) + " mi", "Economias esgoto 3T26"),
                                ("R$ " + br(D["adr_ebitda12"], 2) + " bi", "EBITDA 12m (3T26)"),
                                ("R$ " + br(D["adr_dl"], 1) + " bi", "Dívida líquida (3T26)"), (br(D["adr_lev"], 1) + "x", "DL / EBITDA 12m")]):
        dk.kpi(s, 0.53 + i * 2.07, 1.45, 1.92, v, l, h=0.9, vsize=18)
    pct = lambda v: br(v * 100, 0) + "%"
    rows = [["", "Águas do Rio 1 (Bloco 1)", "Águas do Rio 4 (Bloco 4)"],
            ["Área", "Zona Sul do Rio + 18 municípios (7 na Região Metropolitana, 11 no interior)", "Centro e Zona Norte do Rio + 8 municípios da Baixada"],
            ["Outorga paga no leilão", "R$ 8,2 bi (ágio de 103%)", "R$ 7,2 bi (ágio de 188%)"],
            ["Economias de água / esgoto (3T26)", f"{br(sp['Rio 1']['eco_a'] / 1e3, 0)} mil / {br(sp['Rio 1']['eco_e'] / 1e3, 0)} mil",
             f"{br(sp['Rio 4']['eco_a'] / 1e3, 0)} mil / {br(sp['Rio 4']['eco_e'] / 1e3, 0)} mil"],
            ["Cobertura de água / esgoto", f"~88% / {pct(sp['Rio 1']['cob_e'])}", f"~92% / {pct(sp['Rio 4']['cob_e'])}"],
            ["Perdas na distribuição (3T26)", pct(sp["Rio 1"]["perdas"]), pct(sp["Rio 4"]["perdas"])],
            ["ROL ex-construção / EBITDA (9M26)", f"R$ {br(sp['Rio 1']['rol'], 2)} bi / R$ {br(sp['Rio 1']['ebitda'], 2)} bi ({pct(sp['Rio 1']['ebitda'] / sp['Rio 1']['rol'])})",
             f"R$ {br(sp['Rio 4']['rol'], 2)} bi / R$ {br(sp['Rio 4']['ebitda'], 2)} bi ({pct(sp['Rio 4']['ebitda'] / sp['Rio 4']['rol'])})"],
            ["Capex (9M26)", f"R$ {br(sp['Rio 1']['capex'], 2)} bi", f"R$ {br(sp['Rio 4']['capex'], 2)} bi"],
            ["Dívida bruta (3T26)", f"R$ {br(sp['Rio 1']['divb'], 1)} bi", f"R$ {br(sp['Rio 4']['divb'], 1)} bi"],
            ["Caixa mínimo contratual", "R$ 120 mi", "R$ 180 mi"],
            ["Metas de atendimento e fim", "Água 99% e esgoto 90% (prazo por município); até 2056", "Água 99% e esgoto 90% (prazo por município); até 2056"]]
    dk.table(s, rows, 0.53, 2.6, [3.3, 4.5, 4.47], rowh=0.33, size=10, aligns=[L, C, C])
    dk.text(s, "Operação desde nov/21 (assunção plena em fev/22). Regulador: Agenersa. Produção de água tratada fica com a CEDAE (Guandu, Imunana-Laranjal, Acari e Lajes); "
               "a Águas do Rio produz só onde esses sistemas não chegam (interior do Bloco 1).", 0.53, 6.3, 12.27, 0.4, 9.5, GREY, italic=True)

    # ------------------------------------------------------------------ overview Águas do Rio
    Hh = D["H"]
    ysh = [2022, 2023, 2024, 2025, "LTM"]
    s = dk.prep(nxt(), "Overview | Águas do Rio",
                "A maior concessão de saneamento do Brasil, controlada pela Aegea, com R$ 12,7 bi em debêntures incentivadas negociando a ~60% do par",
                "Fontes | FRE 2026 da Águas do Rio 1 e da Águas do Rio 4 (item 1.1); Aegea, release e apresentação institucional 3T26; planilha de fundamentos 3T26 (aba Rio (1+4)); "
                "SND e ANBIMA (24/12/2026). EBITDA CVM 156 ex-construção; LTM = 2025 − 9M25 + 9M26.")
    dk.text(s, "ÁGUAS DO RIO 1 E 4 | RISP e RIS4", 0.53, 1.45, 6.2, 0.3, 14, NAVY, bold=True)
    dk.bullets(s, [
        "Concessões dos Blocos 1 e 4 da CEDAE, leiloadas em abr/21: ~9,5 mi de pessoas na capital (Zona Sul, Centro e Zona Norte) e em 27 municípios.",
        "Operação desde nov/21 e contrato até 2056; a CEDAE vende água tratada no atacado e a SPE distribui, cobra e trata o esgoto.",
        "Outorga de R$ 15,4 bi, paga em três parcelas (65%, 15% e 20%, a última em out/24); investimento de universalização previsto de R$ 24,4 bi.",
        "Aegea tem 75% do capital (Equipav, GIC e Itaúsa completam); financiamento de R$ 25,5 bi contratado, R$ 15,8 bi desembolsados.",
    ], 0.53, 1.85, 6.2, 2.5, 10.5, gap=5)
    dk.text(s, "Destaques | 3T26", 0.53, 4.45, 6.2, 0.25, 11, NAVY, bold=True)
    for i, (v, l) in enumerate([("R$ " + br(Hh["db"]["9M26"], 1) + " bi", "Dívida bruta"), ("R$ " + br(Hh["rol"]["LTM"], 1) + " bi", "Receita líquida LTM"),
                                ("R$ " + br(Hh["ebitda"]["LTM"], 1) + " bi", "EBITDA LTM"), ("R$ " + br(-Hh["cx"]["9M26"], 1) + " bi", "Caixa")]):
        dk.kpi(s, 0.53 + i * 1.57, 4.75, 1.47, v, l, h=0.85, vsize=15)
    dk.text(s, "Debêntures: ~60% do par (ANBIMA), taxa implícita de IPCA + 16-25%.", 0.53, 5.75, 6.2, 0.3, 10, RED, bold=True)
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2022", "2023", "2024", "2025", "LTM 3T26"],
             [("Receita líquida", [Hh["rol"][y] for y in ysh]), ("EBITDA", [Hh["ebitda"][y] for y in ysh])],
             6.95, 1.45, 5.85, 2.9, title="Receita, EBITDA (R$ bi) e DL / EBITDA", colors=[PALE, NAVY], fmt='0.0', gap=50)
    dk.table(s, [["DL / EBITDA"] + ["n.d." if not Hh["dl"][y] else br(Hh["dl"][y] / Hh["ebitda"][y], 1) + "x" for y in ysh]],
             6.95, 4.35, [1.35] + [0.9] * 5, rowh=0.3, size=9.5, styles=["b"], aligns=[L, C, C, C, C, C])
    dk.text(s, "Escala operacional | 3T26", 6.95, 4.8, 5.85, 0.25, 11, NAVY, bold=True)
    for i, (v, l) in enumerate([("27 + capital", "Municípios"), ("3,36 mi", "Economias faturadas"),
                                (br(D["adr_perdas"][-1], 0) + "%", "Perdas na distribuição"), ("538 mil", "Economias cortadas")]):
        dk.kpi(s, 6.95 + i * 1.47, 5.1, 1.38, v, l, h=0.85, vsize=14)

    # ------------------------------------------------------------------ trajetória
    s = dk.prep(nxt(), "Trajetória da companhia",
                "Ágio alto no leilão, outorga paga com dívida e uma base pagante menor que a do edital levaram ao reequilíbrio de 2026 e ao desconto das debêntures",
                "Fontes | FRE 2026 da Águas do Rio 1 e 4 (item 1.1); Aegea, release 3T26 (04/11/2026) e apresentação institucional (nov/26); DFP 2025 das SPEs; "
                "Termo de Conciliação (jan/26); ANBIMA. Reajuste de nov/26 sujeito à validação da Agenersa.")
    ev = [("abr/21", "Leilão da CEDAE", "Aegea vence os Blocos 1 e 4 com R$ 15,4 bi de outorga (ágios de 103% e 188%)."),
          ("ago-nov/21", "Contrato e início da operação", "65% da outorga na assinatura e 15% no início antecipado da operação, em 01/11/2021."),
          ("2023-24", "Financiamento de longo prazo", "Três emissões de debêntures incentivadas (R$ 11,0 bi), BNDES (R$ 11,5 bi) e IDB Invest."),
          ("out/24", "Última parcela da outorga", "R$ 3,6 bi (20%) pagos com dívida: a despesa financeira passa de R$ 2 bi por ano."),
          ("2025", "Reapresentação contábil", "Receita de inadimplentes passa a ser reconhecida no caixa: economias de água −27% (B1) e −38% (B4)."),
          ("set/25-abr/26", "Desconto na água da CEDAE", "24,13% de desconto na compra de água como medida de reequilíbrio."),
          ("dez/25-jan/26", "Reajuste e Termo de Conciliação", "Reajuste de 9,75% (B1) e 8,09% (B4); termo reconhece desvios de cobertura e de tarifa social."),
          ("ago/26", "Aporte na Aegea", "Acionistas aportam R$ 2,1 bi na holding (R$ 7,3 bi no quinquênio)."),
          ("nov/26", "Desconto vira tarifa", "Reajuste anual com Tarifa Social e reequilíbrio de cobertura (14,24% B1, 12,97% B4); fianças do BNDES contratadas."),
          ("dez/26", "Debêntures a ~60% do par", "Séries curtas e longas no mesmo preço: o mercado precifica recuperação.")]
    xm = 6.665
    line(s, xm, 1.5, xm, 6.95, color=PALE, w=2)
    for i, (dt, h, t) in enumerate(ev):
        y = 1.5 + i * 0.545
        left = i % 2 == 0
        bx = 0.53 if left else 7.0
        col = RED if dt in ("out/24", "2025", "dez/26") else (OGREEN if dt in ("set/25-abr/26", "nov/26", "ago/26") else NAVY)
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(xm - 0.09), Inches(y + 0.16), Inches(0.18), Inches(0.18))
        c.fill.solid(); c.fill.fore_color.rgb = col; c.line.fill.background()
        line(s, bx + 5.8 if left else xm + 0.09, y + 0.25, xm - 0.09 if left else bx, y + 0.25, color=PALE)
        dk.box(s, bx, y, 5.8, 0.5, LIGHT)
        dk.box(s, bx + 0.08, y + 0.08, 1.15, 0.34, col, rounded=True)
        dk.text(s, dt, bx + 0.08, y + 0.08, 1.15, 0.34, 9, WHITE, bold=True, align=C, anchor=MSO_ANCHOR.MIDDLE)
        dk.text(s, h, bx + 1.35, y + 0.04, 4.35, 0.2, 9.5, NAVY, bold=True)
        dk.text(s, t, bx + 1.35, y + 0.24, 4.35, 0.25, 8.5, TXT)

    # ------------------------------------------------------------------ 5. metas e desafio
    s = dk.prep(nxt(), "Águas do Rio | Metas contratuais",
                "A água está perto da meta; o esgoto precisa quase dobrar a cobertura e as perdas têm de cair de ~42% para 25%",
                "Fontes | Contrato de Concessão (metas); Aegea, planilha de fundamentos 3T26 (perdas SNIS e cobertura de esgoto de 2025); relatório XP (31/07/2026) para a cobertura de água por bloco.")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["Água B1", "Água B4", "Esgoto B1", "Esgoto B4"],
             [("Atual", (88, 92, sp["Rio 1"]["cob_e"] * 100, sp["Rio 4"]["cob_e"] * 100)), ("Meta", (99, 99, 90, 90))],
             0.53, 1.45, 6.0, 3.6, title="Cobertura atual × meta | % da população", colors=[NAVY, PALE], fmt='0"%"')
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2022", "2023", "2024", "2025", "3T26", "Meta"],
             [("Perdas", D["adr_perdas"] + [25.0])], 6.8, 1.45, 6.0, 3.6,
             title="Índice de perdas na distribuição (Rio 1 + 4) | %", colors=[NAVY], fmt='0.0"%"', gap=45)
    dk.card(s, 0.53, 5.25, 6.0, 1.4, "Esgoto é a expansão (e a receita nova)", [
        "Paridade de 100%: cada economia ligada ao esgoto dobra a receita por cliente. Cobertura de 38% (B1) e 50% (B4) para 90%, com prazo por município (ver Metas e obrigações).",
    ], size=10.5)
    dk.card(s, 6.8, 5.25, 6.0, 1.4, "Perdas são a alavanca de margem", [
        "A SPE compra água pelo volume produzido: de 64% (2022) para ~42% (3T26) já cortou o custo por m³ faturado; a meta é 25%.",
    ], size=10.5)

    # ------------------------------------------------------------------ 5. cadastro e inadimplência
    pecld_pct = [a / b * 100 for a, b in zip(D["adr_pecld"], D["adr_recdir"])]
    s = dk.prep(nxt(), "Águas do Rio | Cadastro e inadimplência",
                "A base pagante era um terço menor que o cadastro herdado da CEDAE: desde 2024, só conta economia com cadastro em dia e sem atraso acima de 6 meses",
                "Fontes | Aegea, planilha de fundamentos 3T26 (aba Rio (1+4); série reapresentada a partir de 2024); DFP 2025 das SPEs (mudança de reconhecimento de receita); relatório XP (31/07/2026).")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["4T21", "4T22", "4T23", "2024", "2025", "3T26"],
             [("Água", D["adr_eco_a"]), ("Esgoto", D["adr_eco_e"])], 0.53, 1.45, 6.2, 3.4,
             title="Economias faturadas (Rio 1 + 4) | milhões", colors=[NAVY, PALE], fmt='0.00', gap=50)
    dk.text(s, "2024 em diante: série reapresentada", 3.6, 1.85, 3.0, 0.25, 9, RED, italic=True, align=C)
    rows = [["PECLD", "2022", "2023", "2024", "2025", "9M26"],
            ["R$ mi"] + [br(v * 1e3, 0) for v in D["adr_pecld"]],
            ["% da receita direta"] + [br(v, 1) + "%" for v in pecld_pct]]
    dk.table(s, rows, 0.53, 5.05, [1.9, 0.86, 0.86, 0.86, 0.86, 0.86], rowh=0.32, size=10)
    dk.text(s, "2024: efeito da mudança de metodologia (receita de inadimplentes passou a ser reconhecida no pagamento).", 0.53, 6.1, 6.2, 0.4, 8.5, GREY, italic=True)
    dk.card(s, 6.95, 1.45, 5.85, 5.15, "O que aconteceu", [
        [("Reapresentação (DFP 2025): ", {"bold": True}), ("economias de água −27% (B1) e −38% (B4); volume faturado −20% e −25%. A receita de inadimplentes > 6 meses e de cadastro incompleto passou a ser reconhecida no caixa.", {})],
        [("Concentração: ", {"bold": True}), ("~10 mil economias das categorias A e B (alta renda e comércio) respondem por ~60% do faturamento bruto (XP).", {})],
        [("Tarifa social: ", {"bold": True}), ("o contrato previa até 5% da população; a demanda real é de 25-30%. O reajuste tem componente que compensa o excesso a partir do ano 3.", {})],
        [("Estratégia: ", {"bold": True}), ("regularizar quem já tem rede (fraudes e ligações informais em bairros de renda alta) e expandir com 'licença social' nas comunidades; Tarifa 5 (R$ 5/mês durante as obras, desde mar/26).", {})],
        [("Desde a reapresentação, ", {"bold": True}), ("a base de água está estável em ~2,03 mi: crescimento de menos de 1% a.a.", {})],
    ], size=10.5)

    # ------------------------------------------------------------------ 5. regulação e reequilíbrio
    s = dk.prep(nxt(), "Águas do Rio | Regulação, reajustes e reequilíbrio",
                "O contrato tem mecanismo de reequilíbrio e ele já foi usado: o desvio de cobertura e de tarifa social virou reajuste extra e desconto na água da CEDAE",
                "Fontes | Contrato de Concessão; Termo de Conciliação (out/25, homologado em jan/26); ITR 3T26 das SPEs (desconto até abr/26 e reajuste de 01/11/2026); relatório XP (31/07/2026).")
    steps = [("Contrato", "ago/21"), ("Início", "nov/21"), ("Outorga quitada", "out/24"), ("Pleito", "3T25"),
             ("Conciliação", "out/25-jan/26"), ("Contestação", "1T26"), ("Revisão", "nov/26"), ("Fim take-or-pay", "2027")]
    dk.timeline(s, steps, 0.95, 1.6, 11.4, 6)
    dk.card(s, 0.53, 3.05, 4.0, 3.55, "Regra tarifária", [
        "Tarifa máxima com reajuste anual em novembro pelo IRC (cesta: mão de obra, energia, IPCA, água CEDAE e INCC).",
        "A partir do ano 3, multiplicada por indicadores de desempenho (IDG) e de tarifa social (ITS).",
        "Revisão ordinária a cada 5 anos (1ª em nov/26) e extraordinária para eventos relevantes.",
        "Reajustes de ~10-13% a.a. em 2022-25, acima do IPCA, pelo peso da água CEDAE na cesta.",
    ], size=10.5)
    dk.card(s, 4.67, 3.05, 4.0, 3.55, "Termo de Conciliação (jan/26)", [
        "Reconhece desequilíbrio por desvio de cobertura de esgoto (B1 e B4) e excesso de tarifa social (B4).",
        "Reajuste adicional de 2,59% (B1) e 2,40% (B4) sobre o anual de 9,75% e 8,09%.",
        "Desconto de 24,13% na compra de água da CEDAE enquanto durar o desequilíbrio; fluxo de caixa dos dois blocos analisado em conjunto.",
    ], size=10.5)
    dk.card(s, 8.81, 3.05, 4.0, 3.55, "Onde está o risco", [
        [("Desconto contestado ", {"bold": True}), ("pela CEDAE e no TJRJ desde o 1T26; pelo ITR 3T26, aplicado até abr/26.", {})],
        [("Reajuste de 01/11/2026: ", {"bold": True}), ("14,24% (B1) e 12,97% (B4), recompondo a margem pela tarifa; sujeito à Agenersa.", {})],
        [("Agenersa: ", {"bold": True}), ("regulador de qualidade intermediária (XP), com histórico de judicialização e morosidade.", {})],
        [("Modicidade: ", {"bold": True}), ("tarifa sobe ~2x o IPCA em base de baixa renda; limite político ao repasse.", {})],
    ], size=10.5)

    # ------------------------------------------------------------------ 6. metas e obrigações
    s = dk.prep(nxt(), "Metas e obrigações da concessão",
                "Metas físicas (cobertura, perdas, tempo seco, favelas) e garantias; atraso nas metas reduz a tarifa via IDG e, no limite, leva à caducidade",
                "Fontes | Contrato de Concessão (cl. 11, 12, 13, 16, 17, 26, 29, 36 e 42); Planos de Negócios Referenciais dos Blocos 1 e 4 (tabelas 8, 11 e 12; anos contados do início "
                "do contrato); Aegea, planilha de fundamentos 3T26; relatório XP (31/07/2026). Metas oficiais no Anexo III, não disponível: confirmar.")
    rows = [["Obrigação", "Previsto", "Situação (3T26)"],
            ["Cobertura de água", "99% em todos os municípios, até os anos 12-14 (evolução linear)", "~88% (B1) e ~92% (B4)"],
            ["Cobertura de esgoto", "90%, até o ano 20 (Rio de Janeiro já em 90% no início); Lei 14.026: 2033, prorrogável até 2040",
             f"{br(sp['Rio 1']['cob_e'] * 100, 0)}% (B1) e {br(sp['Rio 4']['cob_e'] * 100, 0)}% (B4)"],
            ["Perdas na distribuição", "25% em 10 anos, com redução linear desde as perdas de 2018", f"{br(D['adr_perdas'][-1], 0)}% (Rio 1 + 4)"],
            ["Coletores de tempo seco", "Nos 5 primeiros anos (Baía de Guanabara); teto de R$ 719 mi no B1; adia a rede de esgoto nesses municípios", "Cronograma por ciclo de 4 anos: n.d."],
            ["Áreas irregulares (favelas)", "Plano de Ação por ciclo de 4 anos, priorizando esgoto; verificado pela Agenersa", "Plano de Ação em execução; sem métrica pública"],
            ["Indicadores de desempenho", "IDG multiplica a tarifa a partir do ano 3 (redutor); IDG abaixo do mínimo permite caducidade (42.2.2)", "n.d. (verificador independente)"],
            ["Outorga fixa e variável", "R$ 15,4 bi (B1 + B4) corrigidos pelo IPCA; variável mensal sobre a receita tarifária a municípios e fundo metropolitano", "Fixa paga: 65% na assinatura, 15% no início e 20% em out/24"],
            ["Capital social mínimo", "R$ 1,34 bi (B1) e R$ 1,92 bi (B4), integralizado por cronograma", "A confirmar"],
            ["Garantia de execução", "R$ 267 mi (B1) e R$ 401 mi (B4) nos anos 1-5, decrescente", "Anos 6-10: R$ 169 mi (B1) e R$ 254 mi (B4)"]]
    dk.table(s, rows, 0.53, 1.45, [2.6, 6.9, 2.77], rowh=0.48, size=9.5, styles=["h"] + ["n"] * 9, aligns=[L, L, L])

    # ------------------------------------------------------------------ 6. edital × realizado por KPI
    yrs4 = ["2022", "2023", "2024", "2025"]
    def pl(spe, k, real=True):
        ks = k if isinstance(k, tuple) else (k,)
        return [sum(PLANO[spe][kk][i] for kk in ks) / 1e3 * (IPCA_IDX[i] if real else 1) for i in range(4)]
    tot = lambda a, b: [x + y for x, y in zip(a, b)]
    pct = lambda a, b: [br(x / y * 100, 0) + "%" for x, y in zip(a, b)]
    SRC = ("Fontes | Plano de Negócios Referencial dos Blocos 1 e 4 (anexos 4.1-4.4, R$ de dez/2018 levados a preços correntes pelo IPCA; ano 1 = 2022); "
           "Aegea, planilha de fundamentos 3T26 (abas Rio 1 e Rio 4). ")

    def kpi_slide(title, sub, k_pl, k_re, unit, fmt, leitura=None, note="", real=True, **_):
        """Slide só com o gráfico plano × realizado em tela cheia (leitura mantida no código como nota, não exibida)."""
        p1, p4 = pl("Rio 1", k_pl, real), pl("Rio 4", k_pl, real)
        r1, r4 = REAL["Rio 1"][k_re], REAL["Rio 4"][k_re]
        s = dk.prep(nxt(), "Edital × realizado | " + title, sub, SRC + note)
        dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs4, [("Plano (edital)", tot(p1, p4)), ("Realizado", tot(r1, r4))],
                 0.53, 1.45, 12.27, 5.5, title=f"{title} (Rio 1 + 4) | {unit}", colors=[PALE, NAVY], fmt=fmt, gap=60, size=11)
        return s

    s = kpi_slide("Economias de água",
                  "O plano contava 3,3 mi de economias pagantes em 2025; só 2,0 mi pagam. O cadastro herdado da CEDAE tinha ~1,3 mi de clientes que não pagavam",
                  "eco_a", "eco_a", "mil economias", '#,##0', None,
                  note="Realizado de 2024 em diante na série reapresentada (DFP 2025). PECLD: planilha de fundamentos 3T26.", real=False, ch=2.95, rh=0.33)
    kpi_slide("Economias de esgoto", "No esgoto o Bloco 1 fica perto do plano e o Bloco 4 acima: diferença de critério (economia atendida × coletada e tratada) e da base de 2018",
              "eco_e", "eco_e", "mil economias", '#,##0', [
                  "O plano previa ~1,1 mi de economias de esgoto em 2022-25, crescendo devagar até o fim dos coletores de tempo seco (ano 5) e acelerando depois.",
                  "O realizado (1,3 mi) está acima, mas a cobertura medida é de 38% (B1) e 50% (B4): o Termo de Conciliação reconhece desvio de cobertura de esgoto entre edital e campo.",
              ], real=False)
    kpi_slide("Receita de água e esgoto", "A receita chegou a bater o plano em 2022-23; com a mudança de reconhecimento, roda a ~70% do previsto desde 2024",
              ("rec_a", "rec_e"), "rec", "R$ mi nominais", '#,##0', [
                  "O plano usava a base cadastral da CEDAE; o realizado de 2024+ exclui clientes com atraso acima de 6 meses ou cadastro incompleto, que só geram receita quando pagam.",
                  "Mesmo ajustando o critério, a diferença é estrutural: base pagante menor e mais economias na tarifa social que o previsto (reconhecido no Termo de Conciliação de 2026).",
              ], note="Plano: receita de água + esgoto (anexos 4.1-4.4).")
    kpi_slide("Capex", "Investimento de 49% (B1) e 66% (B4) do previsto em 2022-25: R$ 5,5 bi contra R$ 9,2 bi; a universalização ficou para depois",
              "capex", "capex", "R$ mi nominais", '#,##0', [
                  "O plano subia para R$ 2,9-3,4 bi por ano em 2024-25 (os dois blocos, a preços correntes); o realizado ficou em R$ 1,1-1,6 bi por ano desde 2022.",
                  "Com receita menor e outorga financiada com dívida, o caixa foi para juros. O atraso aumenta o capex futuro para cumprir as metas (ou exige novo reequilíbrio).",
              ])

    # perdas
    s = dk.prep(nxt(), "Edital × realizado | Perdas na distribuição",
                "O plano partia de 35% de perdas no Rio e chegaria a 25% no ano 10; a medição da concessionária começou em 65-70% e está em ~42%",
                "Fontes | Planos de Negócios Referenciais (tabela 8: perdas de 2018 por município, redução linear até 25% em 10 anos); Aegea, planilha de fundamentos 3T26 (índice SNIS IN049).")
    plp = [35 - 1.0 * (i + 1) for i in range(4)]
    dk.chart(s, XL_CHART_TYPE.LINE_MARKERS, yrs4, [("Plano (Rio, 35% → 25%)", plp), ("Bloco 1 realizado", REAL["Rio 1"]["perdas"]), ("Bloco 4 realizado", REAL["Rio 4"]["perdas"])],
             0.53, 1.45, 12.27, 5.5, title="Índice de perdas na distribuição | %", colors=[GREY, PALE, NAVY], fmt='0"%"', size=11)
    # inadimplência
    pecld_pct = [a / b * 100 for a, b in zip(D["adr_pecld"], D["adr_recdir"])][:4]
    s = dk.prep(nxt(), "Edital × realizado | Inadimplência",
                "O plano já previa inadimplência alta (23% no Rio, até 69% na Baixada, 10% no ano 15); o erro foi reconhecer receita de quem não pagava",
                "Fontes | Planos de Negócios Referenciais (seção 3.1.1 e projeção 4.5 por município); Aegea, planilha de fundamentos 3T26 (inadimplência pela nova metodologia; PECLD).")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs4,
             [("Plano: Rio (B1 e B4)", [23, 22, 21, 20]), ("Plano: Baixada (média simples)", [56, 53, 50, 46]),
              ("Realizado: inadimplência", D["inad"]), ("Realizado: PECLD / receita direta", pecld_pct)],
             0.53, 1.45, 12.27, 5.5, title="Inadimplência prevista × realizada | %", colors=[PALE, SKY, NAVY, RED], fmt='0"%"', gap=50, size=11)
    # margem EBITDA
    m1 = [e / r * 100 for e, r in zip(REAL["Rio 1"]["ebitda"], REAL["Rio 1"]["rec"])]
    m4 = [e / r * 100 for e, r in zip(REAL["Rio 4"]["ebitda"], REAL["Rio 4"]["rec"])]
    s = dk.prep(nxt(), "Edital × realizado | Margem EBITDA",
                "O plano embutia margem média de 45% (B1) e 37% (B4) sobre a receita de água e esgoto em 35 anos; o realizado roda 10-12 pontos abaixo",
                "Fontes | Planos de Negócios Referenciais (tabela 6: EBITDA e receita totais de 35 anos, R$ de dez/2018); Aegea, planilha de fundamentos 3T26. "
                "EBITDA ex-margem de construção ÷ receita de água + esgoto. O plano só publica a margem média da concessão, não a anual.")
    mp1 = PLANO["Rio 1"]["ebitda"] / PLANO["Rio 1"]["receita"] * 100
    mp4 = PLANO["Rio 4"]["ebitda"] / PLANO["Rio 4"]["receita"] * 100
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs4,
             [("Bloco 1: plano (média 35 anos)", [mp1] * 4), ("Bloco 1: realizado", m1), ("Bloco 4: plano (média 35 anos)", [mp4] * 4), ("Bloco 4: realizado", m4)],
             0.53, 1.45, 12.27, 5.5, title="Margem EBITDA plano × realizado | % da receita de água + esgoto", colors=[PALE, NAVY, SKY, RED], fmt='0"%"', gap=50, size=11)
    # ------------------------------------------------------------------ 6. histórico
    H = D["H"]
    ys = [2022, 2023, 2024, 2025, "LTM"]
    yl = ["2022", "2023", "2024", "2025", "LTM 3T26"]
    s = dk.prep(nxt(), "Financials | Histórico 2022-3T26",
                "O EBITDA cresceu, mas não paga os juros: desde 2024 o resultado financeiro passa de R$ 1,8 bi por ano e o lucro é negativo",
                "Fontes | Aegea, planilha de fundamentos 3T26 (aba Rio (1+4), soma das SPEs sem eliminações). ROL e EBITDA (CVM 156) sem receita e custo de construção. "
                "LTM = 2025 − 9M25 + 9M26.")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yl, [("ROL ex-construção", [H["rol"][y] for y in ys]), ("EBITDA", [H["ebitda"][y] for y in ys])],
             0.53, 1.45, 5.9, 3.5, title="Receita e EBITDA (Rio 1 + 4) | R$ bi", colors=[PALE, NAVY], fmt='0.0', gap=50)
    f1 = lambda v: br(v, 2)
    rows = [["R$ bi", "2022", "2023", "2024", "2025", "LTM 3T26"],
            ["Margem EBITDA"] + [br(H["ebitda"][y] / H["rol"][y] * 100, 0) + "%" for y in ys],
            ["PECLD"] + [f1(H["pecld"][y]) for y in ys],
            ["Resultado financeiro"] + [f1(H["resfin"][y]) for y in ys],
            ["Lucro líquido"] + [f1(H["lucro"][y]) for y in ys],
            ["Capex"] + [f1(H["capex"][y]) for y in ys],
            ["Dívida líquida"] + [br(H["dl"][y], 1) for y in ys],
            ["DL / EBITDA"] + [br(H["dl"][y] / H["ebitda"][y], 1) + "x" for y in ys]]
    dk.table(s, rows, 6.75, 1.5, [1.9, 0.82, 0.82, 0.82, 0.82, 0.88], rowh=0.37, size=10, styles=["h", "n", "n", "n", "b", "n", "n", "b"])
    dk.card(s, 0.53, 5.15, 4.0, 1.45, "Receita", [
        "Queda em 2024 é a reapresentação (−30% de economias), não perda de clientes; desde então cresce com tarifa (~+10% a.a.).",
    ], size=10.5)
    dk.card(s, 4.67, 5.15, 4.0, 1.45, "Margem", [
        "Oscila com PECLD (R$ 0,1-1,2 bi por ano) e com o custo da água CEDAE. LTM de 41% inclui o desconto de 24% até abr/26.",
    ], size=10.5)
    dk.card(s, 8.81, 5.15, 4.0, 1.45, "Estrutura de capital", [
        "Parcela final da outorga (R$ 3,6 bi, out/24) paga com dívida: DL de R$ 8,1 bi para 13,3 bi e despesa financeira de R$ 0,6 bi para 2,3 bi.",
    ], size=10.5)

    # ------------------------------------------------------------------ 6. trimestral
    qm = [e / r * 100 for e, r in zip(H["qebitda"], H["qrol"])]
    s = dk.prep(nxt(), "Financials | Resultado trimestral",
                "O desconto na água da CEDAE (set/25-abr/26) sustentou a margem; no 3T26, sem ele, o EBITDA voltou a R$ 0,42 bi (27%), ritmo de R$ 1,7 bi por ano",
                "Fontes | Aegea, planilha de fundamentos 3T26 (abas Rio 1, Rio 4 e Rio (1+4)); ITR 3T26 das SPEs (desconto até abr/26). EBITDA CVM 156 ex-construção.")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, H["q"], [("ROL ex-construção", H["qrol"]), ("EBITDA", H["qebitda"]), ("PECLD", H["qpecld"])],
             0.53, 1.45, 7.6, 3.7, title="Trimestral (Rio 1 + 4) | R$ bi", colors=[PALE, NAVY, RED], fmt='0.00', gap=60)
    dk.table(s, [["Margem EBITDA"] + H["q"], [""] + [br(abs(v) if abs(v) < 0.5 else v, 0) + "%" for v in qm]], 0.53, 5.3, [1.5] + [0.87] * 7, rowh=0.32, size=10)
    dk.card(s, 8.4, 1.45, 4.4, 5.15, "Leitura", [
        [("1T25: ", {"bold": True}), ("PECLD de R$ 0,53 bi na revisão do cadastro; EBITDA praticamente zero.", {})],
        [("3T25-4T25: ", {"bold": True}), ("desconto de 24,13% na água da CEDAE desde set/25 e PECLD perto de zero: EBITDA de R$ 0,47 e 0,87 bi.", {})],
        [("1T26-2T26: ", {"bold": True}), ("desconto ainda vigente (até abr/26) e reajuste extra de jan/26: margem de 40-43%.", {})],
        [("3T26: ", {"bold": True}), ("primeiro trimestre cheio sem desconto: EBITDA de R$ 0,42 bi e margem de 27%.", {})],
        [("Daqui em diante: ", {"bold": True}), ("o reajuste de 14,24% (B1) e 12,97% (B4) em 01/11/2026 é o que recompõe a margem. Nosso 2026e (R$ 1,97 bi) implica 4T26 de R$ 0,26 bi: conservador frente ao 3T26.", {})],
    ], size=10.5)

    # ------------------------------------------------------------------ 6. dívida e cronograma
    s = dk.prep(nxt(), "Financials | Dívida e amortização",
                "Pouca amortização até 2027, mas a despesa financeira já supera o EBITDA; o perfil é longo, o problema é o custo",
                "Fontes | Aegea, planilha de fundamentos 3T26 (abas Rio (1+4) e Amortizações, cronograma pró-forma de principal); FRE 2026 da Águas do Rio 1 (covenants).")
    for i, (v, l) in enumerate([("R$ " + br(H["db"]["9M26"], 1) + " bi", "Dívida bruta (3T26)"), ("R$ " + br(-H["cx"]["9M26"], 1) + " bi", "Caixa e aplicações"),
                                ("R$ " + br(-H["despfin"]["9M26"], 2) + " bi", "Despesa financeira 9M26"), ("R$ " + br(H["ebitda"]["9M26"], 2) + " bi", "EBITDA 9M26"),
                                ("1,05x", "ICSD mínimo (1,12x dez/25)"), ("4,0x", "DFL/EBITDA Aegea (3,78x)")]):
        dk.kpi(s, 0.53 + i * 2.07, 1.45, 1.92, v, l, h=0.9, vsize=18)
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, D["amort_lab"], [("Principal", D["amort"])], 0.53, 2.55, 7.9, 3.0,
             title="Cronograma de principal (Rio 1 + 4, pró-forma 3T26) | R$ bi", colors=[NAVY], fmt='0.0', gap=40)
    dk.chart(s, XL_CHART_TYPE.LINE_MARKERS, yl, [("DL / EBITDA", [H["dl"][y] / H["ebitda"][y] for y in ys])], 8.6, 2.55, 4.2, 3.0,
             title="DL / EBITDA | x", colors=[RED], fmt='0.0"x"')
    dk.text(s, f"R$ {br(sum(D['amort'][:6]), 1)} bi vencem até 2031 e R$ {br(D['amort'][-1], 1)} bi depois de 2037. Os covenants (ICSD consolidado de Rio Investimentos + Rio 1 + Rio 4, "
               "semestral) são o gatilho mais próximo: o ICSD é curado com aporte da Aegea na Conta Complementação, o que torna o suporte do acionista parte da estrutura.",
            0.53, 5.75, 12.27, 0.7, 10.5, TXT)

    # ------------------------------------------------------------------ 6. projeção Vision
    M = MODELO
    yy = list(range(2026, 2041))
    s = dk.prep(nxt(), "Financials | Premissas Vision Brazil",
                "No nosso caso base, o FCFF só cobre os juros em 2034 e o serviço da dívida em 2036: até lá, ~R$ 10,9 bi de funding novo e alavancagem acima de 4,5x até 2033",
                "Fontes | Modelo Vision Brazil (Vision_Brazil_-_Aguas_do_Rio_1_e_4_modelo_v1.xlsx, aba Rio 1+4). Premissas: base de economias da reapresentação, desconto CEDAE só até abr/26, "
                "reajuste pelo IRC, perdas para 25% em 2033, capex de universalização. FCFF após arrendamentos.")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [str(y) for y in yy],
             [("FCFF", [v / 1e3 for v in M["fcff"]]), ("Juros + amortização", [(a + b) / 1e3 for a, b in zip(M["juros"], M["amort"])])],
             0.53, 1.45, 7.6, 3.3, title="Geração de caixa × serviço da dívida | R$ bi", colors=[NAVY, PALE], fmt='0.0', gap=50, size=8)
    sel = [2026, 2027, 2028, 2030, 2033, 2035, 2040]
    ix = [yy.index(y) for y in sel]
    g = lambda k, d=0, scale=1e3: [br(M[k][i] / scale, d) for i in ix]
    rows = [["R$ bi"] + [str(y) for y in sel],
            ["ROL ex-construção"] + g("rol", 1), ["EBITDA"] + g("ebitda", 1),
            ["Margem"] + [br(M["ebitda"][i] / M["rol"][i] * 100, 0) + "%" for i in ix],
            ["Capex"] + g("capex", 1), ["Funding no ano"] + g("funding", 1),
            ["DL / EBITDA"] + [br(M["lev"][i], 1) + "x" for i in ix], ["ICSD"] + [br(M["icsd"][i], 2) + "x" for i in ix]]
    dk.table(s, rows, 0.53, 4.9, [1.8] + [0.83] * 7, rowh=0.21, size=9, styles=["h", "n", "b", "n", "n", "b", "b", "n"])
    dk.card(s, 8.4, 1.45, 4.4, 5.15, "O que o modelo diz", [
        "EBITDA dobra até 2033 (R$ 2,0 → 4,2 bi) com tarifa, ligação de esgoto e perdas caindo; a margem sobe de 32% para 38%.",
        "Juros de ~R$ 1,6-1,7 bi por ano consomem todo o FCFF até 2033: o ICSD fica entre 0,4x e 0,7x até 2034, abaixo do covenant de 1,05x.",
        f"Funding acumulado de R$ {br(sum(M['funding']) / 1e3, 1)} bi em 2027-35, a maior parte para pagar juros, não capex.",
        "DL/EBITDA abaixo de 4,5x só em 2034 e abaixo de 3x em 2038; dividendos a partir de 2038.",
        "Sem crescimento de base acima da reapresentação, a concessão depende do acionista (ou de reperfilamento) por quase uma década.",
    ], size=10.5)

    # ------------------------------------------------------------------ 6. Vision × XP × edital
    xy = list(range(2026, 2034))
    xi = [XP_YEARS.index(y) for y in xy]
    mi = [yy.index(y) for y in xy]
    s = dk.prep(nxt(), "Financials | Vision Brazil × XP × edital",
                "A XP projeta o plano do edital: economias de água saltando de 2,0 para 3,8 mi e margem de 56%; nós projetamos a base atual e chegamos à metade do EBITDA",
                "Fontes | XP Credit Research, início de cobertura de 31/07/2026 (cenário base); modelo Vision Brazil; Plano de Negócios Referencial (receita bruta de água e esgoto, "
                "R$ correntes). XP e Vision: ROL ex-construção (base comparável).")
    dk.chart(s, XL_CHART_TYPE.LINE_MARKERS, [str(y) for y in xy],
             [("Vision", [MODELO["rol"][i] / 1e3 for i in mi]), ("XP", [XP_BASE["rol"][i] / 1e3 for i in xi]), ("Edital (receita bruta)", [v / 1e3 for v in EDITAL_REC])],
             0.53, 1.45, 6.0, 3.0, title="Receita | R$ bi", colors=[NAVY, AMBER, GREY], fmt='0.0', size=8)
    dk.chart(s, XL_CHART_TYPE.LINE_MARKERS, [str(y) for y in xy],
             [("Vision", [MODELO["ebitda"][i] / 1e3 for i in mi]), ("XP base", [XP_BASE["ebitda"][i] / 1e3 for i in xi])],
             6.8, 1.45, 6.0, 3.0, title="EBITDA | R$ bi", colors=[NAVY, AMBER], fmt='0.0', size=8)
    rows = [["", "2026", "2027", "2028", "2029", "2030", "2031", "2032", "2033"],
            ["Margem EBITDA Vision"] + [br(MODELO["ebitda"][i] / MODELO["rol"][i] * 100, 0) + "%" for i in mi],
            ["Margem EBITDA XP"] + [br(XP_BASE["ebitda"][i] / XP_BASE["rol"][i] * 100, 0) + "%" for i in xi],
            ["Economias de água XP (mi)"] + [br(XP_BASE["eco_a"][i] / 1e3, 1) for i in xi],
            ["DL / EBITDA Vision"] + [br(MODELO["lev"][i], 1) + "x" for i in mi],
            ["DL / EBITDA XP"] + [br(XP_BASE["lev"][i], 1) + "x" for i in xi]]
    dk.table(s, rows, 0.53, 4.6, [2.1] + [0.6] * 8, rowh=0.3, size=9.5, styles=["h", "b", "n", "n", "b", "n"])
    dk.card(s, 7.65, 4.6, 5.15, 2.0, "Por que a diferença", [
        "XP: +1,8 mi de economias de água até 2031 (recadastro e regularização) e margem de 45% já em 2026; aporte de R$ 2,3 bi.",
        "Vision: base estável (+0,4% a.a.), margem de 32-38% e R$ 10,9 bi de funding. A receita da XP em 2033 supera a do próprio edital.",
    ], size=10)

    # ------------------------------------------------------------------ demonstrações projetadas (modelo Vision)
    MC = ["2022", "2023", "2024", "2025", "2026e", "2027e", "2028e", "2029e", "2030e", "2031e"]
    MCL = ["2022", "2023", "2024", "2025", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
    SRCM = ("Fontes | Modelo Vision Brazil v1 (abas Rio 1 e Rio 4, soma sem eliminações; histórico das DFs e ITRs das SPEs, via planilha de fundamentos 3T26). "
            "R$ milhões. ")

    def fm(v, d=0):
        if v is None:
            return "-"
        if abs(v) < 0.5 and d == 0:
            return "-"
        return br(v, d) if v >= 0 else "(" + br(-v, d) + ")"

    def mrow(lab, k, sign=1, cols=MC):
        return [lab] + [fm(None if MM[k].get(c) is None else sign * MM[k][c]) for c in cols]

    def prow(lab, num, den, cols=MC):
        out = [lab]
        for c in cols:
            a, b = MM[num].get(c), MM[den].get(c)
            out.append("-" if not a or not b else br(a / b * 100, 1) + "%")
        return out

    def grow(lab, k, cols=MC):
        out, prev = [lab], None
        for c in cols:
            v = MM[k].get(c)
            out.append("-" if prev in (None, 0) or v is None else br((v / prev - 1) * 100, 1) + "%")
            prev = v
        return out

    s = dk.prep(nxt(), "DRE | Premissas Vision Brazil",
                "O EBITDA dobra até 2031 com tarifa, esgoto e perdas menores, mas o resultado financeiro mantém o lucro negativo até o fim da década",
                SRCM + "ROL e EBITDA sem receita e custo de construção (ICPC 01).")
    rows = [["DRE (R$ mi)"] + MCL,
            mrow("Receita líquida ex-construção", "rol"), grow("% crescimento", "rol"),
            mrow("(−) Custos e despesas operacionais", "custos"), prow("% da receita", "custos", "rol"),
            mrow("EBITDA ex-margem de construção", "ebitda"), prow("Margem EBITDA", "ebitda", "rol"),
            mrow("(−) Depreciação e amortização", "da"), mrow("EBIT", "ebit"),
            mrow("Receitas financeiras", "recfin"), mrow("Despesas financeiras", "despfin"), mrow("Resultado financeiro", "resfin"),
            mrow("Resultado antes de IR/CS", "lair"), mrow("IR/CS (corrente + diferido)", "ir"),
            mrow("Lucro (prejuízo) líquido", "lucro"), prow("Margem líquida", "lucro", "rol")]
    st = ["h", "b", "g", "n", "g", "t", "g", "n", "b", "n", "n", "b", "n", "n", "t", "g"]
    dk.table(s, rows, 0.53, 1.5, [3.07] + [0.92] * 10, rowh=0.3, size=9, styles=st, aligns=[L] + [PP_ALIGN.RIGHT] * 10)
    dk.text(s, "Histórico (2022-25) | Projeção Vision (2026E+): 2026E inclui o 9M26 realizado; desconto CEDAE até abr/26 e reajuste de nov/26.", 0.53, 6.45, 12.27, 0.3, 9, GREY, italic=True)

    s = dk.prep(nxt(), "Fluxo de caixa | Premissas Vision Brazil",
                "O FCFF fica positivo, mas não cobre os juros: a diferença foi coberta por aportes até 2026 e, na projeção, exige R$ 10,9 bi de funding novo até 2035",
                SRCM + "FCFF após arrendamentos; 2024 inclui a última parcela da outorga. Funding = aporte ou dívida nova para manter o caixa mínimo contratual.")
    rows = [["Fluxo de caixa (R$ mi)"] + MCL,
            mrow("EBITDA ex-margem de construção", "ebitda"), mrow("(−) Variação do capital de giro", "wc"), mrow("(+/−) Itens não caixa e outros", "naocaixa"),
            mrow("(−) Capex", "capex"), mrow("(−) Outorga", "outorga"), mrow("(−) Arrendamentos", "arrend"),
            mrow("FCFF", "fcff"),
            mrow("(+) Receitas financeiras", "jurosrec"), mrow("(−) Juros pagos", "juros"), mrow("(−) Outras despesas financeiras", "outfin"),
            mrow("(+) Captações", "captacoes"), mrow("(−) Amortizações", "amort"),
            mrow("Fluxo de caixa antes de aportes", "fc_antes"),
            mrow("(+) Aportes de capital", "aportes"), mrow("(+) Funding necessário (projeção)", "funding"),
            mrow("Caixa e aplicações (fim do período)", "caixa")]
    st = ["h", "b", "n", "n", "n", "n", "n", "t", "n", "n", "n", "n", "n", "t", "n", "b", "t"]
    dk.table(s, rows, 0.53, 1.5, [3.07] + [0.92] * 10, rowh=0.285, size=9, styles=st, aligns=[L] + [PP_ALIGN.RIGHT] * 10)

    # valuation
    VC = ["2027e", "2028e", "2029e", "2030e", "2031e", "2032e", "2033e"]
    late = [c for c in MM["v_pv"] if int(c[:4]) >= 2034]
    vp = MM["v_ponte"]
    s = dk.prep(nxt(), "Valuation | Premissas Vision Brazil",
                f"O FCFF de 2027-56 vale R$ {br(vp['ev'] / 1e3, 1)} bi a WACC de {br(vp['wacc'] * 100, 1)}%, menos da metade da dívida bruta; "
                f"{br(sum(MM['v_pv'][c] for c in late) / vp['ev'] * 100, 0)}% do valor vem de 2034 em diante",
                SRCM + "Sem perpetuidade (fim da concessão em 2056) e sem indenização de ativos não amortizados. WACC nominal em R$ (aba WACC). Data-base 31/12/2026.")

    def vrow(lab, k, sign=1):
        return [lab] + [fm(sign * MM[k][c]) for c in VC] + [fm(sign * sum(MM[k][c] for c in late))]
    rows = [["Valuation (R$ mi)"] + [c[:4] + "E" for c in VC] + ["2034-56"],
            vrow("EBIT ex-margem de construção", "v_ebit"), vrow("(−) IR/CS sobre o EBIT", "v_ir"), vrow("NOPAT", "v_nopat"),
            vrow("(+) Depreciação e amortização", "v_da"), vrow("(−) Variação do capital de giro", "v_wc"), vrow("(−) Capex", "v_capex"),
            vrow("(−) Arrendamentos", "v_arrend"), vrow("FCFF desalavancado", "v_fcff"),
            ["Fator de desconto"] + [br(MM["v_fator"][c], 2) for c in VC] + [""],
            vrow("Valor presente do FCFF", "v_pv")]
    dk.table(s, rows, 0.53, 1.5, [2.75] + [0.8] * 7 + [0.95], rowh=0.32, size=9, styles=["h", "n", "n", "b", "n", "n", "n", "n", "t", "g", "t"],
             aligns=[L] + [PP_ALIGN.RIGHT] * 8)
    rows = [["Ponte (R$ mi)", "Rio 1 + 4"],
            ["Enterprise value", fm(vp["ev"])], ["(−) Dívida bruta dez/26E", fm(-vp["db"])], ["(+) Caixa dez/26E", fm(vp["cx"])],
            ["Equity value", fm(vp["eq"])], ["PL contábil dez/26E", fm(vp["pl"])],
            ["WACC nominal", br(vp["wacc"] * 100, 1) + "%"], ["EV / EBITDA 2027E", br(vp["ev"] / MM["ebitda"]["2027e"], 1) + "x"],
            ["EV / dívida bruta", br(vp["ev"] / vp["db"] * 100, 0) + "%"]]
    dk.table(s, rows, 10.25, 1.5, [1.65, 0.9], rowh=0.32, size=9, styles=["h", "b", "n", "n", "t", "g", "n", "n", "b"], aligns=[L, PP_ALIGN.RIGHT])
    dk.card(s, 0.53, 5.2, 12.27, 1.4, "Leitura", [
        "O valor depende do longo prazo: o FCFF desalavancado só passa de R$ 1 bi em 2035, quando o capex de universalização acaba e os juros já caíram. A WACC de 16% pesa sobre esses fluxos distantes.",
        "Equity negativo no nosso caso base: o acionista só tem valor se a base pagante crescer acima da reapresentação (cenário XP) ou se a dívida for reperfilada.",
    ], size=10.5)

    # balanço
    BC = ["2024", "2025", "9M26", "2026e", "2027e", "2028e"]
    BCL = ["2024", "2025", "3T26", "2026E", "2027E", "2028E"]
    s = dk.prep(nxt(), "Balanço patrimonial",
                "O ativo é quase todo intangível da concessão (outorga + obras); do outro lado, dívida de R$ 17,8 bi contra PL de R$ 6,4 bi, que encolhe com os prejuízos",
                SRCM + "Balanço gerencial agregado (Rio 1 + Rio 4, sem eliminações); outros ativos e passivos mantidos constantes na projeção.")
    ra = [["Ativo (R$ mi)"] + BCL] + [mrow(l, k, cols=BC) for l, k in (
        ("Caixa e aplicações", "caixa"), ("Contas a receber", "receber"), ("Tributos a recuperar", "tributos"), ("IR/CS diferido líquido", "irdif"),
        ("Intangível + ativo de contrato", "intang"), ("Imobilizado", "imob"), ("Outros ativos", "outros_at"), ("Ativo total", "ativo"))]
    rp = [["Passivo e PL (R$ mi)"] + BCL] + [mrow(l, k, cols=BC) for l, k in (
        ("Fornecedores", "fornec"), ("Empréstimos, financiamentos e debêntures", "divida"), ("Outros passivos", "outros_pas"),
        ("Patrimônio líquido", "pl"))]
    tp = [round(sum(MM[k][c] for k in ("fornec", "divida", "outros_pas", "pl")), 1) for c in BC]
    rp.append(["Passivo total + PL"] + [fm(v) for v in tp])
    dk.table(s, ra, 0.53, 1.5, [2.4] + [0.6] * 6, rowh=0.36, size=9, styles=["h"] + ["n"] * 7 + ["t"], aligns=[L] + [PP_ALIGN.RIGHT] * 6)
    dk.table(s, rp, 6.75, 1.5, [2.45] + [0.6] * 6, rowh=0.36, size=9, styles=["h", "n", "b", "n", "n", "t"], aligns=[L] + [PP_ALIGN.RIGHT] * 6)
    dk.card(s, 6.75, 3.85, 6.05, 1.5, "Leitura", [
        "Dívida / PL de " + br(MM["divida"]["9M26"] / MM["pl"]["9M26"], 1) + "x no 3T26. O PL só não caiu mais por causa dos aportes (R$ 3,4 bi em 2022-25).",
        "O IR diferido sobre prejuízo fiscal (R$ " + br(MM["irdif"]["9M26"] / 1e3, 1) + " bi) só vira caixa quando houver lucro tributável.",
    ], size=10)

    # indicadores
    IC = ["2022", "2023", "2024", "2025", "2026e", "2027e", "2028e", "2030e", "2033e"]
    ICL = ["2022", "2023", "2024", "2025", "2026E", "2027E", "2028E", "2030E", "2033E"]
    s = dk.prep(nxt(), "Indicadores financeiros",
                "Alavancagem acima de 8x e EBITDA que mal cobre os juros pagos: os indicadores só entram em zona confortável depois de 2033",
                SRCM + "Dívida líquida = dívida bruta − caixa e aplicações. ICSD (definição Vision) = (FCFF + receitas financeiras) ÷ (juros + amortizações); "
                "a escritura usa definição própria (1,12x em dez/25).")

    def irow(lab, f):
        out = [lab]
        for c in IC:
            try:
                out.append(f(c))
            except (TypeError, ZeroDivisionError, KeyError):
                out.append("n.d.")
        return out
    g_ = lambda k, c: MM[k][c]
    rows = [["Indicadores"] + ICL,
            irow("Receita líquida (R$ mi)", lambda c: br(g_("rol", c), 0)),
            irow("EBITDA (R$ mi)", lambda c: br(g_("ebitda", c), 0)),
            irow("Margem EBITDA", lambda c: br(g_("ebitda", c) / g_("rol", c) * 100, 1) + "%"),
            irow("Capex / receita", lambda c: br(-g_("capex", c) / g_("rol", c) * 100, 0) + "%"),
            irow("Caixa (R$ mi)", lambda c: br(g_("caixa", c), 0)),
            irow("Dívida bruta (R$ mi)", lambda c: br(g_("divida", c), 0)),
            irow("Dívida líquida (R$ mi)", lambda c: br(g_("divida", c) - g_("caixa", c), 0)),
            irow("Dívida líquida / EBITDA", lambda c: br((g_("divida", c) - g_("caixa", c)) / g_("ebitda", c), 1) + "x"),
            irow("EBITDA / juros pagos", lambda c: br(g_("ebitda", c) / -g_("juros", c), 2) + "x"),
            irow("ICSD (definição Vision)", lambda c: br((g_("fcff", c) + g_("jurosrec", c)) / (-g_("juros", c) - g_("amort", c)), 2) + "x"),
            irow("Dívida bruta / PL", lambda c: br(g_("divida", c) / g_("pl", c), 1) + "x")]
    dk.table(s, rows, 0.53, 1.5, [2.67] + [1.07] * 9, rowh=0.36, size=9.5, styles=["h", "n", "n", "b", "n", "n", "n", "n", "t", "b", "b", "n"],
             aligns=[L] + [C] * 9)
    dk.text(s, "2022-23: balanço não disponível na série do modelo (n.d.). 2024: ICSD distorcido pela parcela final da outorga.", 0.53, 6.0, 12.27, 0.3, 9, GREY, italic=True)

    # ------------------------------------------------------------------ 7. emissões
    deb = []
    for t, spe, ser, em, q, vna, c, fa, n, ven, lc, pct in DEBS:
        y = dur = None
        if pct:
            y, dur = implied(c / 100, fa, n, lc, pct / 100)
        deb.append(dict(t=t, spe=spe, ser=ser, em=em, vol=q * (10 if vna > 5 and vna < 100 else (1000 if vna > 100 else 1)), saldo=q * vna,
                        c=c, ven=ven, n=n, fa=fa, pct=pct, y=y, dur=dur))
    tot_vol, tot_saldo = sum(d["vol"] for d in deb), sum(d["saldo"] for d in deb)
    pr = [d for d in deb if d["pct"]]
    pmed = sum(d["pct"] * d["saldo"] for d in pr) / sum(d["saldo"] for d in pr)
    s = dk.prep(nxt(), "Debêntures | Emissões em circulação",
                "R$ 11,0 bi emitidos em três emissões incentivadas (Lei 12.431) com garantia real; o saldo atualizado é de R$ 12,7 bi e a primeira amortização é em jul/27",
                "Fontes | SND (debentures.com.br): características e VNA em 28/12/2026; ANBIMA, mercado secundário de debêntures de 24/12/2026 (% do PU par). "
                "A 3ª emissão não tem preço ANBIMA. Amortizações semestrais em percentuais variáveis do VNA.")
    for i, (v, l) in enumerate([("R$ " + br(tot_vol / 1e3, 1) + " bi", "Volume emitido"), ("R$ " + br(tot_saldo / 1e3, 1) + " bi", "VNA atualizado (dez/26)"),
                                ("IPCA+6,7-7,7%", "Taxa de emissão"), ("2034-2051", "Vencimentos"),
                                (br(pmed, 0) + "% do par", "Preço médio ANBIMA"), ("Real + fiança", "Garantia")]):
        dk.kpi(s, 0.53 + i * 2.07, 1.45, 1.92, v, l, h=0.9, vsize=17)
    rows = [["Ticker", "SPE", "Emissão / série", "Data", "Emitido (R$ mi)", "VNA (R$ mi)", "Taxa", "Amortização", "Venc.", "% do par"]]
    for d in deb:
        am = f"{d['n']} parc. semestrais desde {d['fa'].strftime('%m/%y')}" if d["fa"] else "47 parc. semestrais desde out/28"
        rows.append([d["t"], d["spe"], d["ser"], d["em"], br(d["vol"], 0), br(d["saldo"], 0), "IPCA + " + br(d["c"], 2) + "%", am, d["ven"],
                     br(d["pct"], 1) + "%" if d["pct"] else "n.d."])
    rows.append(["Total", "", "", "", br(tot_vol, 0), br(tot_saldo, 0), "", "", "", br(pmed, 1) + "%"])
    dk.table(s, rows, 0.53, 2.55, [0.95, 0.7, 1.2, 0.75, 1.25, 1.1, 1.35, 2.9, 0.8, 1.27], rowh=0.3, size=9.5,
             styles=["h"] + ["n"] * 5 + ["s"] * 5 + ["t"], aligns=[L, C, C, C, C, C, C, L, C, C])

    # ------------------------------------------------------------------ 7. estrutura de capital e garantias
    cap = D["cap"]
    labs = ["Debêntures", "BNDES", "IDB Invest", "Saneamento para Todos"]
    order = {"Debêntures": 0, "Projeto BNDES": 1, "Empréstimo IDB": 2}
    def bym(n):
        v = [0.0] * 4
        for mod, contr, capt, sal in cap[n]:
            v[order.get(mod, 3)] += sal
        return v
    v1, v4 = bym("Rio 1"), bym("Rio 4")
    bnd_nd = sum(contr - capt for n in cap for mod, contr, capt, sal in cap[n] if mod == "Projeto BNDES")
    s = dk.prep(nxt(), "Debêntures | Estrutura de dívida e garantias",
                "Toda a dívida é sênior e pari passu, com o mesmo pacote de garantias; o BNDES tem R$ " + br(bnd_nd / 1e3, 1) +
                " bi contratados e não desembolsados",
                "Fontes | Aegea, planilha de fundamentos 3T26 (aba Endividamento, saldo contábil em 30/09/2026); FRE 2026 da Águas do Rio 1, itens 2.1, 12.3 e 12.9 "
                "(a Rio 4 tem estrutura espelhada).")
    dk.chart(s, XL_CHART_TYPE.BAR_CLUSTERED, labs, [("Rio 1", [x / 1e3 for x in v1]), ("Rio 4", [x / 1e3 for x in v4])],
             0.53, 1.45, 5.6, 3.2, title="Dívida bruta por instrumento (3T26) | R$ bi", colors=[PALE, NAVY], fmt='0.0', gap=40)
    rows = [["Instrumento", "Custo", "Saldo 3T26 (R$ bi)"],
            ["Debêntures (2ª, 3ª e 4ª)", "IPCA + 6,7-7,7%", br((v1[0] + v4[0]) / 1e3, 1)],
            ["BNDES (contr. R$ 11,5 bi)", "IPCA + 7,97%", br((v1[1] + v4[1]) / 1e3, 1)],
            ["IDB Invest", "CDI + 3,5%", br((v1[2] + v4[2]) / 1e3, 1)],
            ["Saneamento para Todos", "TR + 8,2%", br((v1[3] + v4[3]) / 1e3, 1)],
            ["Total", "", br((sum(v1) + sum(v4)) / 1e3, 1)]]
    dk.table(s, rows, 0.53, 4.85, [2.6, 1.6, 1.4], rowh=0.29, size=9.5, styles=["h", "n", "n", "n", "n", "t"], aligns=[L, C, C])
    dk.card(s, 6.4, 1.45, 3.1, 5.15, "Garantias (compartilhadas)", [
        "Alienação fiduciária de 100% das ações das SPEs e da Rio Investimentos.",
        "Cessão fiduciária da receita da concessão, dos direitos do contrato e das contas.",
        "Cessão dos mútuos subordinados da Aegea (contrato de aporte sob condição suspensiva).",
        "Fiança corporativa da Aegea e fiança bancária (R$ 441 mi na 2ª emissão da Rio 1).",
        "Conta reserva na 4ª emissão.",
    ], size=10)
    dk.card(s, 9.7, 1.45, 3.1, 5.15, "Suporte do acionista", [
        "Equity Support Agreement de Aegea e Rio Investimentos em todas as debêntures, IDB e SpT: aporte para manter o ICSD consolidado em 1,05x até a universalização.",
        "Na extinção da concessão, a indenização dos bens reversíveis pode ser paga direto aos financiadores (cl. 42.8).",
        "O valor do suporte depende da Aegea: holding a DI + 7,3-7,4% e 84-85% do par nas séries longas (AEGPB3, AEGPB5).",
    ], size=10)

    # ------------------------------------------------------------------ 7. covenants
    s = dk.prep(nxt(), "Debêntures | Covenants e gatilhos",
                "O único covenant que acelera a dívida das SPEs é o ICSD consolidado de 1,05x, e ele é curável com aporte; os demais travam dividendos",
                "Fontes | FRE 2026 da Águas do Rio 1 (itens 2.1 e 12.9); relatório XP (31/07/2026, p. 19); Itaú BBA via Seu Dinheiro (2026) sobre a alavancagem da Aegea. "
                "Definições de ICSD e de Distribuições Permitidas a confirmar nas escrituras.")
    rows = [["Nível", "Indicador", "Limite", "Último", "Consequência do descumprimento"],
            ["Aegea consolidada", "DFL / EBITDA", "≤ 4,5x (SPEs); ≤ 4,0x (dívida da Aegea)", "3,78x (dez/25); 3,83x (3T26)", "Vencimento antecipado; folga de 0,2x no limite da própria Aegea"],
            ["Rio Investimentos + Rio 1 + Rio 4", "ICSD (LTM, semestral)", "≥ 1,05x", "1,12x (dez/25)", "Vencimento antecipado, curável com depósito na Conta Complementação ICSD"],
            ["Rio Investimentos", "DL / EBITDA", "4,0x (2025-26) → 3,0x (2030)", "~6x", "Só restringe distribuição aos acionistas"],
            ["Águas do Rio 1", "ICSD", "≥ 1,4x", "n.d.", "Só restringe dividendos"],
            ["Águas do Rio 4", "ICSD", "≥ 1,8x", "n.d.", "Só restringe dividendos"]]
    dk.table(s, rows, 0.53, 1.5, [2.6, 1.7, 2.1, 1.4, 4.47], rowh=0.42, size=10, styles=["h", "n", "b", "n", "n", "n"], aligns=[L, L, C, C, L])
    dk.card(s, 0.53, 4.3, 6.05, 2.3, "Eventos de vencimento antecipado não automático", [
        "Cross default e cross acceleration com dívidas da emissora e da controladora.",
        "Pedido de recuperação judicial ou extrajudicial da SPE, da Rio Investimentos ou da Aegea.",
        "Atraso na divulgação das demonstrações financeiras (relevante após a reapresentação de 2025).",
        "Nova dívida, troca de controle e venda de ativos acima de R$ 15 mi sem anuência.",
    ], size=10)
    dk.card(s, 6.75, 4.3, 6.05, 2.3, "Leitura", [
        "Na nossa definição, o ICSD fica em 0,4-0,7x até 2034: a cura exige aportes de R$ 1-2 bi por ano. O 1,12x reportado sugere definição mais favorável na escritura.",
        "O risco de aceleração é, na prática, o risco de a Aegea parar de aportar; o RJ/RE da holding também acelera as SPEs.",
    ], size=10)

    # ------------------------------------------------------------------ 7. preço de mercado
    s = dk.prep(nxt(), "Debêntures | Preço no mercado secundário",
                "Séries curtas e longas negociam no mesmo preço (55-66% do par): o mercado precifica recuperação, não fluxo; a taxa implícita vai de IPCA + 16% a 25%",
                f"Fontes | ANBIMA, mercado secundário de debêntures e de títulos públicos de 24/12/2026 (taxa indicativa das séries da Águas do Rio não divulgada); SND. "
                "Taxa e duration implícitas calculadas pela Vision supondo amortização linear. XP: spread de 378 bps sobre NTN-B em 31/07/2026.")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [d["t"] for d in pr], [("% do par", [d["pct"] for d in pr])], 0.53, 1.45, 7.0, 3.3,
             title="Preço ANBIMA | % do PU par (24/12/2026)", colors=[NAVY], fmt='0.0"%"', gap=50)
    nt = lambda dur: NTNB[2031] if dur < 3.5 else (NTNB[2033] if dur < 5 else NTNB[2035])
    rows = [["Série", "% do par", "Taxa implícita", "Duration (anos)", "Spread s/ NTN-B"]]
    for t in ("RISP12", "RISP14", "RISP22", "RISP24", "RIS412", "RIS414", "RIS422", "RIS424"):
        d = next(x for x in pr if x["t"] == t)
        rows.append([t, br(d["pct"], 1) + "%", "IPCA + " + br(d["y"] * 100, 1) + "%", br(d["dur"], 1), br((d["y"] * 100 - nt(d["dur"])) * 100, 0) + " bps"])
    dk.table(s, rows, 7.75, 1.5, [1.0, 0.9, 1.35, 0.95, 0.85], rowh=0.33, size=9.5, aligns=[L, C, C, C, C])
    dk.card(s, 0.53, 4.95, 6.05, 1.65, "O que o preço diz", [
        "Em jul/26 a XP via spread de 378 bps; desde então a Justiça derrubou o desconto da CEDAE (ago/26) e o reajuste de nov/26 saiu abaixo do pedido (imprensa).",
        "Preço igual entre séries de prazos diferentes é sinal de crédito tratado como distressed.",
    ], size=10)
    dk.card(s, 6.75, 4.95, 6.05, 1.65, "Pergunta de investimento", [
        "A ~60% do par, a tese depende do valor recuperado: indenização de bens reversíveis, venda da concessão ou reestruturação. É o tema dos cenários.",
        "Comprar a 60% e receber o par em fluxo pleno equivale a IPCA + 16-25%; o risco é a perda além disso.",
    ], size=10)

    # ------------------------------------------------------------------ 8. cenários
    s = dk.prep(nxt(), "Cenários | Base Vision × XP base × XP stress",
                "Os três cenários concordam que a SPE precisa de dinheiro novo; discordam no tamanho: R$ 2,3 bi (XP base), R$ 6,0 bi (XP stress) ou R$ 10,9 bi (Vision)",
                "Fontes | Modelo Vision Brazil v1 (aba Rio 1+4); XP Credit Research, 31/07/2026 (cenários base e stress, pp. 22-28). "
                "Funding Vision = aporte ou dívida nova para manter o caixa mínimo; XP = aportes dos acionistas antes de captações.")
    i30, x30 = yy.index(2030), XP_YEARS.index(2030)
    first = lambda lev, ys: next((str(y) for y, v in zip(ys, lev) if v <= 4.5), "após 2040")
    rows = [["", "Base Vision", "XP base", "XP stress"],
            ["Premissa central", "Base de clientes da reapresentação (+0,4% a.a.)", "Economias de água 2,0 → 3,8 mi até 2031", "Base XP sem desconto CEDAE e capex +39%"],
            ["EBITDA 2030 (R$ bi)", br(MODELO["ebitda"][i30] / 1e3, 1), br(XP_BASE["ebitda"][x30] / 1e3, 1), br(XP_STRESS["ebitda"][x30] / 1e3, 1)],
            ["Margem EBITDA 2030", br(MODELO["ebitda"][i30] / MODELO["rol"][i30] * 100, 0) + "%", br(XP_BASE["ebitda"][x30] / XP_BASE["rol"][x30] * 100, 0) + "%",
             br(XP_STRESS["ebitda"][x30] / XP_BASE["rol"][x30] * 100, 0) + "%"],
            ["DL / EBITDA 2030", br(MODELO["lev"][i30], 1) + "x", br(XP_BASE["lev"][x30], 1) + "x", br(XP_STRESS["lev"][x30], 1) + "x"],
            ["ICSD 2030", br(MODELO["icsd"][i30], 2) + "x", br(XP_BASE["icsd"][x30], 1) + "x", br(XP_STRESS["icsd"][x30], 1) + "x"],
            ["Ano com DL/EBITDA ≤ 4,5x", first(MODELO["lev"], yy), first(XP_BASE["lev"], XP_YEARS), first(XP_STRESS["lev"], XP_YEARS)],
            ["Dinheiro novo acumulado (R$ bi)", br(sum(MODELO["funding"]) / 1e3, 1), br(sum(XP_BASE["aporte"]) / 1e3, 1), br(sum(XP_STRESS["aporte"]) / 1e3, 1)],
            ["Leitura para o credor", "Depende de aporte por ~9 anos", "Crédito se paga sozinho a partir de 2029", "Aperto até 2029, depois desalavanca"]]
    dk.table(s, rows, 0.53, 1.5, [3.0, 3.1, 3.1, 3.07], rowh=0.42, size=10, styles=["h", "n", "b", "n", "b", "n", "n", "b", "g"], aligns=[L, C, C, C])
    dk.card(s, 0.53, 5.4, 12.27, 1.2, "A variável que decide", [
        "Não é custo nem capex: é a base pagante. A XP assume que o recadastro devolve ~1,8 mi de economias de água em cinco anos; desde a reapresentação a base está parada em ~2,03 mi. "
        "Cada 100 mil economias de água valem ~R$ 0,3 bi de receita por ano (água + esgoto).",
    ], size=10.5)

    # ------------------------------------------------------------------ 8. funding
    fy = [y for y in yy if MODELO["funding"][yy.index(y)] > 0]
    s = dk.prep(nxt(), "Cenários | De onde vem o dinheiro novo",
                "O BNDES não desembolsado cobre o capex, mas não os juros; o que falta é equity, e o equity depende de uma Aegea que também negocia com desconto",
                "Fontes | Modelo Vision Brazil v1; Aegea, planilha de fundamentos 3T26 (aba Endividamento: BNDES contratado × captado); FRE 2026 (condições precedentes do BNDES, ESA); "
                "ANBIMA 24/12/2026 (AEGPB3, AEGPB5). Aumento de capital da Aegea de 2026 a validar.")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [str(y) for y in fy], [("Funding necessário", [MODELO["funding"][yy.index(y)] / 1e3 for y in fy])],
             0.53, 1.45, 6.6, 3.4, title="Necessidade de funding, caso base Vision | R$ bi", colors=[RED], fmt='0.0', gap=50)
    rows = [["Fonte potencial", "R$ bi", "Restrição"],
            ["BNDES contratado e não desembolsado", br(bnd_nd / 1e3, 1), "Só capex; condições precedentes; é dívida (piora DL/EBITDA)"],
            ["Caixa e aplicações (3T26)", br(-H["cx"]["9M26"], 1), "Inclui caixa mínimo (R$ 0,3 bi) e contas reserva"],
            ["Aporte da Aegea (ESA)", "?", "Holding a DI + 7,3% nas séries longas; disciplina de capital"],
            ["Aumento de capital Aegea 2026", "até 2,1", "Equipav, GIC e Itaúsa; não é todo para o Rio"],
            ["Necessidade 2027-35 (Vision)", br(sum(MODELO["funding"]) / 1e3, 1), "Juros e amortização acima do FCFF"]]
    dk.table(s, rows, 7.35, 1.5, [2.5, 0.65, 2.3], rowh=0.5, size=9.5, styles=["h", "n", "n", "n", "n", "t"], aligns=[L, C, L])
    dk.card(s, 0.53, 5.05, 12.27, 1.55, "Implicação", [
        "Se a Aegea aporta, o debenturista recebe o fluxo contratado e o preço de 60% é uma oportunidade (IPCA + 16-25%).",
        "Se não aporta, o ICSD consolidado rompe 1,05x sem cura: vencimento antecipado e negociação. A recuperação passa a depender do valor da concessão (próximos slides).",
    ], size=10.5)

    # ------------------------------------------------------------------ 8. valor da concessão
    db = H["db"]["9M26"]
    mults = [4.0, 5.0, 6.0, 7.0, VAL["comps_med"]]
    evs = [("DCF Vision (WACC 16,2%)", VAL["ev"] / 1e3)] + [(br(m, 1) + "x EBITDA 2027E", m * VAL["ebitda27"] / 1e3) for m in mults]
    s = dk.prep(nxt(), "Cenários | Quanto vale a concessão (going concern)",
                "Pelo DCF a concessão vale R$ 8,5 bi, menos da metade da dívida; o preço de 60% equivale a ~4,4x o EBITDA 2027E (comparáveis: 8,2x)",
                "Fontes | Modelo Vision Brazil v1 (abas Valuation e Comps: FCFF 2027-56 sem perpetuidade; Sabesp, Copasa e Sanepar, LTM set/26). "
                "Recuperação = EV ÷ dívida bruta de 3T26 (R$ 17,8 bi), toda sênior e pari passu, antes de custos de reestruturação.")
    dk.chart(s, XL_CHART_TYPE.BAR_CLUSTERED, [e[0] for e in evs][::-1], [("Recuperação", [min(e[1] / db * 100, 100) for e in evs][::-1])],
             0.53, 1.45, 6.4, 3.9, title="Recuperação implícita da dívida sênior | % do saldo", colors=[NAVY], fmt='0"%"', gap=40)
    mkt = pmed / 100 * db
    rows = [["Referência", "EV (R$ bi)", "EV / EBITDA 27E", "Recuperação"]]
    for n_, ev in evs:
        rows.append([n_, br(ev, 1), br(ev / (VAL["ebitda27"] / 1e3), 1) + "x", br(min(ev / db, 1) * 100, 0) + "%"])
    rows.append(["Preço das debêntures (" + br(pmed, 0) + "%)", br(mkt, 1), br(mkt / (VAL["ebitda27"] / 1e3), 1) + "x", br(pmed, 0) + "%"])
    dk.table(s, rows, 7.15, 1.5, [2.45, 0.95, 1.15, 1.1], rowh=0.36, size=9.5, styles=["h", "b", "n", "n", "n", "n", "n", "t"], aligns=[L, C, C, C])
    dk.card(s, 0.53, 5.5, 12.27, 1.1, "Leitura", [
        "Um comprador estratégico pagaria pelo potencial de base e de esgoto, não pelo nosso caso base: a 6x (R$ " + br(6 * VAL["ebitda27"] / 1e3, 1) +
        " bi) a recuperação é de ~" + br(6 * VAL["ebitda27"] / 1e3 / db * 100, 0) + "%; nosso DCF (sem perpetuidade e a WACC de 16%) é o piso de going concern.",
    ], size=10.5)

    # ------------------------------------------------------------------ 8. extinção
    ind_b = ind_l = 0.0
    capex_y = dict(D["capex_hist"]); capex_y[2026] = MODELO["capex"][0] / 1e3
    for y, c in capex_y.items():
        corr = 1.0
        for z in range(y, 2027):
            corr *= 1 + IPCA[z] / 100 * (0.5 if z == y else 1)
        rem = (2056.85 - 2027.0) / (2056.85 - (y + 0.5))
        ind_b += c * corr
        ind_l += c * corr * rem
    s = dk.prep(nxt(), "Cenários | Recuperação na extinção da concessão",
                f"Na caducidade, o credor recebe a indenização dos investimentos não amortizados (~R$ {br(ind_l, 1)} bi), não a outorga: ~{br(ind_l / db * 100, 0)}% da dívida antes de multas",
                "Fontes | Contrato de Concessão, cl. 40.3-40.5, 42.7-42.8, 45 e 15.4/20.5/20.10; notas/recuperacao_judicial_extrajudicial.md; Aegea, planilha de fundamentos 3T26 (capex 2021-9M26). "
                "Estimativa Vision: capex 2021-26 corrigido pelo IPCA e amortizado linearmente até 2056; a outorga (R$ 15,4 bi) não é bem reversível.")
    steps = [("Capex 2021-26 (nominal)", sum(capex_y.values())), ("+ correção IPCA", ind_b - sum(capex_y.values())), ("− amortização até 2026", ind_l - ind_b),
             ("Indenização estimada", ind_l)]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [a for a, _ in steps], [("R$ bi", [v for _, v in steps])], 0.53, 1.45, 6.0, 3.2,
             title="Indenização por bens reversíveis (estimativa) | R$ bi", colors=[NAVY], fmt='0.0', gap=60)
    rows = [["Caminho", "Quem recebe", "Recuperação (% da dívida)"],
            ["Caducidade (cl. 42)", "Financiadores direto (42.8), menos multas", br(ind_l / db * 0.8 * 100, 0) + "-" + br(ind_l / db * 100, 0) + "%"],
            ["Falência (cl. 39.1.6 e 45)", "Massa falida (credores concorrem)", "< " + br(ind_l / db * 100, 0) + "%"],
            ["Step-in dos financiadores", "Credores assumem e vendem", "Valor de venda: " + br(VAL["ev"] / 1e3 / db * 100, 0) + "-" + br(6 * VAL["ebitda27"] / 1e3 / db * 100, 0) + "%"],
            ["RJ / RE (não regulada no contrato)", "Plano de credores; bens reversíveis impenhoráveis", "Reperfilamento + aporte"]]
    dk.table(s, rows, 6.75, 1.5, [2.3, 2.6, 1.15], rowh=0.55, size=9.5, aligns=[L, L, C])
    dk.card(s, 0.53, 4.85, 12.27, 1.75, "Leitura", [
        "A extinção é o pior caminho para o credor: a maior parte da dívida financiou a outorga, que não volta. O Estado também não quer: teria de indenizar e reassumir a operação.",
        "Por isso o desfecho provável de um rompimento é negociado (step-in, venda da concessão ou reperfilamento com aporte), com recuperação entre o DCF e o valor estratégico.",
    ], size=10.5)

    # ------------------------------------------------------------------ 8. retorno por cenário
    p0 = pmed / 100
    sc = [("Fluxo pleno (Aegea aporta)", None, None),
          ("Venda / step-in a 6x EBITDA", min(6 * VAL["ebitda27"] / 1e3 / db, 1), 3),
          ("Reestruturação a 5x EBITDA", min(5 * VAL["ebitda27"] / 1e3 / db, 1), 3),
          ("Going concern pelo DCF Vision", VAL["ev"] / 1e3 / db, 3),
          ("Caducidade (indenização − 20%)", ind_l / db * 0.8, 4)]
    s = dk.prep(nxt(), "Cenários | Retorno do debenturista a " + br(pmed, 0) + "% do par",
                "A assimetria depende do aporte da Aegea: com fluxo pleno o retorno é de IPCA + 16-25%; sem ele, só a venda da concessão a 5-6x devolve o preço pago",
                "Fontes | Cálculos Vision (financials, debêntures e cenários). Retorno real anual = (recuperação ÷ preço)^(1/prazo) − 1, sem cupons no período de negociação; fluxo pleno: taxas implícitas no preço ANBIMA. "
                "Prazos de resolução ilustrativos.")
    rows = [["Cenário", "Recuperação (% do par)", "Prazo (anos)", "Retorno real a.a.", "O que precisa acontecer"]]
    need = ["Aegea cura o ICSD até 2034 (R$ 1-2 bi por ano)", "Comprador estratégico; Estado aceita a transferência",
            "Credores trocam dívida por ativo / alongam", "Valor sem crescimento de base", "Estado declara caducidade"]
    for (n_, rec, t), nd in zip(sc, need):
        if rec is None:
            rows.append([n_, "100%", "7-15", "IPCA + 16-25%", nd])
        else:
            rows.append([n_, br(rec * 100, 0) + "%", str(t), br(((rec / p0) ** (1 / t) - 1) * 100, 1) + "%", nd])
    dk.table(s, rows, 0.53, 1.5, [3.1, 1.9, 1.2, 1.7, 4.37], rowh=0.45, size=10.5, styles=["h", "b", "n", "n", "n", "n"], aligns=[L, C, C, C, L])
    dk.card(s, 0.53, 4.4, 6.05, 2.2, "Conclusão preliminar", [
        "O preço de " + br(pmed, 0) + "% embute recuperação perto do valor de venda a ~4,4x EBITDA: não é barato num cenário de extinção, é barato se a Aegea aportar.",
        "A tese é, portanto, um crédito na Aegea com colateral da concessão: o próximo passo é a capacidade de aporte da holding (caixa, dividendos de Corsan/Prolagos, aumento de capital).",
    ], size=10)
    dk.card(s, 6.75, 4.4, 6.05, 2.2, "Pontos a validar antes do comitê", [
        "Definição de ICSD e de Distribuições Permitidas nas escrituras (o 1,12x de dez/25 contra 0,4-0,7x no nosso modelo).",
        "Reajuste de nov/26 aprovado pela Agenersa e situação judicial do desconto CEDAE.",
        "Se o gatilho de alavancagem da Aegea foi retirado (Itaú BBA) e se houve AGD recente.",
        "Valor do pleito de reequilíbrio (cobertura de esgoto e tarifa social) e seu efeito na indenização.",
    ], size=10)

    # ------------------------------------------------------------------ sensibilidade de aquisição
    def fluxos(c, fa, n, lc):
        ds, y, m = [], lc.year, lc.month
        while len(ds) < 80:
            m += 6
            if m > 12:
                m, y = m - 12, y + 1
            ds.append(date(y, m, 15))
        out, k, cf = 1.0, 0, []
        for d in ds:
            a = 0.0
            if d >= fa and k < n:
                a, k = 1.0 / n, k + 1
            cf.append((d, out * ((1 + c) ** 0.5 - 1), a))
            out -= a
            if out <= 1e-9:
                break
        return cf

    def tir(flows):
        f = lambda r: sum(v / (1 + r) ** ((d - D_PRECO).days / 365.25) for d, v in flows)
        lo, hi = -0.95, 3.0
        if f(lo) * f(hi) > 0:
            return None
        for _ in range(120):
            mid = (lo + hi) / 2
            lo, hi = (lo, mid) if f(lo) * f(mid) <= 0 else (mid, hi)
        return (lo + hi) / 2

    REP = next(x for x in DEBS if x[0] == "RIS414")
    rc, rfa, rn, rlc = REP[6] / 100, REP[7], REP[8], REP[10]
    CF = fluxos(rc, rfa, rn, rlc)
    accr = (1 + rc) ** ((D_PRECO - rlc).days / 365.25)

    def retorno(pct, saida, ysai):
        fl = [(D_PRECO, -pct * accr)]
        fl += [(d, j + a) for d, j, a in CF if D_PRECO < d <= saida]
        px = sum((j + a) / (1 + ysai) ** ((d - saida).days / 365.25) for d, j, a in CF if d > saida)
        fl.append((saida, px))
        return tir(fl)
    precos = [0.40, 0.45, 0.50, 0.55, 0.60, 0.65, 0.70, 0.75, 0.80]
    taxas = [0.08, 0.10, 0.12, 0.14, 0.16, 0.18, 0.20]
    saidas = [date(2027, 12, 31), date(2028, 6, 30), date(2028, 12, 31), date(2029, 12, 31), date(2030, 12, 31), date(2031, 12, 31)]
    S_BASE, Y_BASE, P_BASE = date(2028, 12, 31), 0.12, 0.65
    neg, bas = "F8D7DA", "DCEBF7"
    s = dk.prep(nxt(), "Sensibilidade de aquisição | Retorno",
                f"Compra a 65% do par e venda em dez/28 a IPCA + 12%: retorno real de ~{br(retorno(P_BASE, S_BASE, Y_BASE) * 100, 0)}% a.a., se a Aegea mantiver o fluxo até a saída",
                "Fontes | Cálculos Vision Brazil. Série de referência RIS414 (4ª emissão, 1ª série, Águas do Rio 4): IPCA + 7,3591%, juros semestrais, 14 amortizações semestrais "
                "a partir de mar/28 (linear, premissa), vencimento set/34. Retornos reais (acima do IPCA), sem impostos; preço de saída = fluxo remanescente descontado à taxa de saída.")
    dk.card(s, 0.53, 1.45, 2.85, 5.2, "Principais premissas", [
        "Ativo: RIS414, R$ " + br(REP[4] * REP[5], 0) + " mi de VNA",
        "Remuneração: IPCA + 7,36% a.a.",
        "Amortização: 14 parcelas semestrais de mar/28 a set/34",
        "Preço ANBIMA (24/12/26): " + br(REP[11], 1) + "% do par",
        "Compra: 31/12/2026, preço em % do PU par",
        "Fluxo pleno até a saída (Aegea mantém o ICSD)",
        "Saída: venda no secundário à taxa IPCA + X%",
        "Caso destacado: compra a 65%, saída em dez/28 a IPCA + 12%",
    ], size=9.5)
    dk.text(s, "Retorno real a.a. | data de venda dez/28 (linhas: taxa de saída IPCA +; colunas: preço de compra, % do par)", 3.6, 1.45, 9.2, 0.25, 10, NAVY, bold=True)
    rows = [["Saída \\ Compra"] + [br(p * 100, 0) + "%" for p in precos]]
    hl = {}
    for i, ysai in enumerate(taxas):
        row = [br(ysai * 100, 0) + "%"]
        for j, p in enumerate(precos):
            r = retorno(p, S_BASE, ysai)
            row.append(br(r * 100, 1) + "%")
            if r < 0:
                hl[(i + 1, j + 1)] = neg
            if abs(ysai - Y_BASE) < 1e-9 and abs(p - P_BASE) < 1e-9:
                hl[(i + 1, j + 1)] = bas
        rows.append(row)
    dk.table(s, rows, 3.6, 1.75, [1.2] + [0.88] * 9, rowh=0.29, size=9, aligns=[C] * 10, hl=hl)
    dk.text(s, "Retorno real a.a. | taxa de saída IPCA + 12% (linhas: data de venda; colunas: preço de compra, % do par)", 3.6, 4.25, 9.2, 0.25, 10, NAVY, bold=True)
    rows = [["Venda \\ Compra"] + [br(p * 100, 0) + "%" for p in precos]]
    hl = {}
    for i, sd in enumerate(saidas):
        row = [sd.strftime("%m/%Y")]
        for j, p in enumerate(precos):
            r = retorno(p, sd, Y_BASE)
            row.append(br(r * 100, 1) + "%")
            if r < 0:
                hl[(i + 1, j + 1)] = neg
            if sd == S_BASE and abs(p - P_BASE) < 1e-9:
                hl[(i + 1, j + 1)] = bas
        rows.append(row)
    dk.table(s, rows, 3.6, 4.55, [1.2] + [0.88] * 9, rowh=0.29, size=9, aligns=[C] * 10, hl=hl)

    pg = [x / 100 for x in range(30, 101, 5)]
    tm = [tir([(D_PRECO, -p * accr)] + [(d, j + a) for d, j, a in CF if d > D_PRECO]) for p in pg]
    s = dk.prep(nxt(), "Sensibilidade de aquisição | TIR até o vencimento",
                f"Carregando até o vencimento com fluxo pleno, o preço de {br(REP[11], 0)}% do par rende IPCA + "
                f"{br(tir([(D_PRECO, -REP[11] / 100 * accr)] + [(d, j + a) for d, j, a in CF if d > D_PRECO]) * 100, 0)}%; o risco não é o carrego, é a recuperação se o fluxo parar",
                "Fontes | Cálculos Vision Brazil. RIS414 com fluxo contratual integral (juros semestrais e 14 amortizações a partir de mar/28, premissa linear). TIR real (acima do IPCA), sem impostos. "
                "Recuperações por cenário no slide Cenários | Retorno do debenturista.")
    dk.chart(s, XL_CHART_TYPE.LINE_MARKERS, [br(p * 100, 0) + "%" for p in pg], [("TIR real a.a.", [t * 100 for t in tm])], 0.53, 1.45, 8.3, 4.2,
             title="TIR real até o vencimento × preço de compra (% do PU par) | RIS414", colors=[NAVY], fmt='0.0"%"')
    rows = [["Preço (% par)", "TIR real", "Breakeven de recuperação*"]]
    for p in (0.40, 0.50, 0.60, 0.65, 0.70, 0.80, 1.00):
        t_ = tir([(D_PRECO, -p * accr)] + [(d, j + a) for d, j, a in CF if d > D_PRECO])
        rows.append([br(p * 100, 0) + "%", "IPCA + " + br(t_ * 100, 1) + "%", br(p * 100, 0) + "% do par"])
    dk.table(s, rows, 9.05, 1.5, [1.15, 1.35, 1.25], rowh=0.36, size=9.5, aligns=[C, C, C], hl={(4, 0): bas, (4, 1): bas, (4, 2): bas})
    dk.text(s, "* Recuperação mínima, em valor presente, para não perder dinheiro.", 9.05, 4.5, 3.75, 0.4, 8.5, GREY, italic=True)
    dk.card(s, 0.53, 5.8, 12.27, 0.85, "Leitura", [
        "Abaixo de 60% do par a TIR com fluxo pleno passa de IPCA + 20%. Pelas recuperações estimadas (DCF 48%, venda a 6x 82%, caducidade 34-43%), o preço atual cobre a venda negociada, não a caducidade.",
    ], size=10)

    # ------------------------------------------------------------------ apêndice: emissões
    grupos = [("2ª emissão", ["RISP12", "RISP22", "RIS412", "RIS422"], "jul/23", "1ª série IPCA + 6,90% (jan/34), 2ª IPCA + 7,20% (jan/42)"),
              ("3ª emissão", ["RISP13", "RIS413"], "set/23", "Série única, IPCA + 6,71%, 47 amortizações semestrais até out/51"),
              ("4ª emissão", ["RISP14", "RISP24", "RIS414", "RIS424"], "mar/24", "1ª série IPCA + 7,36% (set/34), 2ª IPCA + 7,69% (set/42)")]
    dmap = {d["t"]: d for d in deb}
    for nome, tks, dt, desc in grupos:
        ann = {}
        for t in tks:
            x = next(z for z in DEBS if z[0] == t)
            fa_ = x[7] or date(2028, 10, 15)
            lc_ = x[10] or date(2026, 10, 15)
            for d, j, a in fluxos(x[6] / 100, fa_, x[8], lc_):
                if d > D_PRECO:
                    yv = ann.setdefault(d.year, [0.0, 0.0])
                    yv[0] += j * x[4] * x[5]
                    yv[1] += a * x[4] * x[5]
        yrs_ = sorted(ann)
        sal = sum(dmap[t]["saldo"] for t in tks)
        vol = sum(dmap[t]["vol"] for t in tks)
        px = [dmap[t] for t in tks if dmap[t]["pct"]]
        s = dk.prep(nxt(), f"Debêntures | {nome}",
                    f"{', '.join(tks)}. {desc}; R$ {br(sal, 0)} mi de VNA" + (f", negociadas a {br(min(d['pct'] for d in px), 0)}-{br(max(d['pct'] for d in px), 0)}% do par" if px else ", sem preço ANBIMA"),
                    "Fontes | SND (debentures.com.br): características e VNA em 28/12/2026; ANBIMA, 24/12/2026. Fluxo projetado pela Vision em R$ constantes de dez/26 (sem IPCA futuro), "
                    "supondo amortização linear nas parcelas previstas; fluxos reais dependem dos percentuais da escritura.")
        info = [f"Emissoras: Águas do Rio 1 e Águas do Rio 4 (termos idênticos)",
                f"Data de emissão: {dt}",
                f"Volume emitido: R$ {br(vol, 0)} mi",
                f"VNA atualizado: R$ {br(sal, 0)} mi",
                "Incentivadas (Lei 12.431), garantia real e fiança",
                "Covenant: ICSD consolidado ≥ 1,05x (curável com aporte)"]
        dk.card(s, 0.53, 1.45, 4.3, 2.85, nome, info, size=9.5)
        rows = [["Ticker", "SPE", "VNA (R$ mi)", "Taxa", "% par", "Taxa implícita"]]
        for t in tks:
            d = dmap[t]
            rows.append([t, d["spe"], br(d["saldo"], 0), "IPCA + " + br(d["c"], 2) + "%", br(d["pct"], 1) + "%" if d["pct"] else "n.d.",
                         "IPCA + " + br(d["y"] * 100, 1) + "%" if d["y"] else "n.d."])
        dk.table(s, rows, 0.53, 4.45, [0.72, 0.45, 0.72, 1.0, 0.55, 0.9], rowh=0.33, size=8, aligns=[L, C, C, C, C, C])
        dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, [str(y) for y in yrs_], [("Juros", [ann[y][0] for y in yrs_]), ("Amortização", [ann[y][1] for y in yrs_])],
                 5.05, 1.45, 7.75, 5.2, title=f"Fluxo projetado da {nome} (Rio 1 + 4) | R$ mi de dez/26", colors=[PALE, NAVY], fmt='#,##0', gap=40,
                 size=7, labels=False)

    # ------------------------------------------------------------------ apêndice: concorrentes
    # Formato do slide de concorrentes do deck da Oncoclínicas: uma coluna por empresa, três linhas de gráficos
    YS = ["2022", "2023", "2024", "2025", "LTM"]
    hk = lambda y: int(y) if y != "LTM" else y
    adr = {y: dict(rev=Hh["rol"][hk(y)], ebitda=Hh["ebitda"][hk(y)], dl=Hh["dl"][hk(y)]) for y in YS}
    cias = [("Águas do Rio", "SPEs Rio 1 + Rio 4 | Concessão em turnaround, debêntures a ~60% do par", adr, NAVY, WHITE),
            ("Aegea", "Holding (societário) | Maior operadora privada; consolida Corsan e Guariroba", CONC["Aegea"], RGBColor(0x0F, 0x39, 0x64), WHITE),
            ("Sabesp", "SBSP3 | Maior empresa do setor, privatizada em jul/24", CONC["Sabesp"], RGBColor(0x17, 0x59, 0x9E), WHITE),
            ("Copasa", "CSMG3 | Estatal mineira, em processo de privatização", CONC["Copasa"], RGBColor(0x59, 0x86, 0xC5), WHITE),
            ("Sanepar", "SAPR11 | Estatal paranaense, listada; balanço individual", CONC["Sanepar"], RGBColor(0x8F, 0xAA, 0xDC), NAVY)]
    lev = {n: d["LTM"]["dl"] / d["LTM"]["ebitda"] for n, _, d, _, _ in cias}
    s = dk.prep(nxt(), "Análise de concorrentes",
                f"A Águas do Rio tem a maior alavancagem ({br(lev['Águas do Rio'], 1)}x LTM, contra {br(lev['Aegea'], 1)}x da Aegea e "
                f"{br(lev['Sabesp'], 1)}x da Sabesp) e ainda a menor receita do grupo",
                "Fontes | CVM, dados abertos (DFP 2023 e 2025, ITR 3T26); Águas do Rio: planilha de fundamentos 3T26 (sem construção). Demais: receita com construção "
                "(ICPC 01), EBITDA = EBIT + D&A, como reportado (Sabesp 2024 com efeitos da privatização); Sanepar individual. LTM = 2025 + 9M26 − 9M25.")
    x0, cw = 1.85, 2.19
    dk.box(s, x0 - 0.06, 1.38, cw - 0.02, 5.62, LIGHT)
    rows_y = [(2.42, 1.3, "Dívida líquida / EBITDA"), (3.8, 1.3, "Receita líquida (R$ bi)"), (5.6, 1.33, "EBITDA (R$ bi) e margem EBITDA (%)")]
    dk.text(s, "Descrição", 0.45, 1.85, 1.3, 0.3, 9.5, NAVY, bold=True, align=C)
    for yy, hh, lab in rows_y:
        dk.text(s, lab, 0.45, yy + 0.3, 1.3, hh - 0.4, 9.5, NAVY, bold=True, align=C, anchor=MSO_ANCHOR.MIDDLE)
    cats = YS
    for k, (nome, desc, d, col, fg) in enumerate(cias):
        x = x0 + k * cw
        dk.text(s, nome, x, 1.42, cw - 0.15, 0.38, 17, col if k else NAVY, bold=True)
        dk.bullets(s, [desc], x, 1.85, cw - 0.15, 0.55, 8.5, gap=0)
        vals_lev = [d[y]["dl"] / d[y]["ebitda"] if d.get(y) and d[y]["ebitda"] > 0 else None for y in YS]
        dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats, [("DL/EBITDA", vals_lev)], x - 0.05, rows_y[0][0], cw - 0.1, rows_y[0][1],
                 colors=[col], fmt='0.0"x"', gap=45, size=7, legend=False)
        dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats, [("Receita", [d[y]["rev"] for y in YS])], x - 0.05, rows_y[1][0], cw - 0.1, rows_y[1][1],
                 colors=[col], fmt='0.0', gap=45, size=7, legend=False)
        dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats, [("EBITDA", [d[y]["ebitda"] for y in YS])], x - 0.05, rows_y[2][0], cw - 0.1, rows_y[2][1],
                 colors=[col], fmt='0.0', gap=45, size=7, legend=False)
        inner = cw - 0.1 - 0.2
        for j, y in enumerate(YS):
            cx = x - 0.05 + 0.1 + (j + 0.5) * inner / len(YS)
            o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.17), Inches(rows_y[2][0] - 0.36), Inches(0.34), Inches(0.3))
            o.fill.solid(); o.fill.fore_color.rgb = col; o.line.fill.background(); o.shadow.inherit = False
            dk.text(s, br(d[y]["ebitda"] / d[y]["rev"] * 100, 0) + "%", cx - 0.2, rows_y[2][0] - 0.36, 0.4, 0.3, 7, fg, bold=True, align=C,
                    anchor=MSO_ANCHOR.MIDDLE)

    # ------------------------------------------------------------------ apêndice: portfólio Aegea
    s = dk.prep(nxt(), "Águas do Rio no portfólio Aegea",
                "Os ativos maduros mostram o ponto de chegada (margem de 70-78%, perdas de 20-26%); a Águas do Rio é o maior turnaround, com 31% da receita",
                "Fontes | Aegea, apresentação institucional de nov/26 (portfólio 3T26 UDM e turnarounds); release 3T26. Cobertura conforme a companhia; Piauí e Pará conforme a licitação.")
    rows = [["3T26 UDM", "Guariroba", "Prolagos", "Teresina", "Manaus", "Águas do Rio", "Corsan", "Piauí", "Pará", "Outros", "Total"],
            ["Receita líquida (% do total)", "5%", "3%", "3%", "5%", "31%", "26%", "<0%", "<0%", "27%", "100%"],
            ["População atendida", "898 mil", "425 mil", "866 mil", "2,1 mi", "9,1 mi", "7,3 mi", "1,9 mi", "5,6 mi", "1,8 mil-2,4 mi", "39 mi"],
            ["Início das operações", "2005", "2006", "2017", "2018", "2021", "2023", "2025/26", "2025/26", "2015-25", "2005-26"],
            ["Prazo remanescente (anos)", "35", "16", "28", "20", "31", "35", "35", "40", "32", "30"],
            ["Cobertura de água", "99%", "99%", "99%", "99%", "91%", "99%", "88%", "64%", "97%", "91%"],
            ["Cobertura de esgoto", "98%", "90%", "59%", "40%", "47%", "28%", "13%", "9%", "67%", "49%"],
            ["Margem EBITDA", "78%", "70%", "65%", "57%", "41%", "67%", "18%", "n.a.", "56%", "60%"]]
    hlp = {(i, 5): bas for i in range(1, 8)}
    dk.table(s, rows, 0.53, 1.5, [2.17] + [1.01] * 10, rowh=0.33, size=9, aligns=[L] + [C] * 10, hl=hlp)
    rows = [["Turnarounds (início → 3T26)", "Guariroba", "Prolagos", "Teresina", "Manaus", "Águas do Rio"],
            ["Perdas de água", "57% → 20%", "50% → 26%", "53% → 27%", "75% → 62%", f"65-70% → {br(D['adr_perdas'][-1], 0)}%"],
            ["Cobertura de esgoto", "27% → 98%", "46% → 90%", "19% → 60%", "19% → 40%", "~40% → 47%"],
            ["Margem EBITDA", "45% → 78%", "43% → 70%", "17% → 65%", "30% → 57%", "29% → 41%"],
            ["Anos de operação", "21", "19", "9", "8", "5"]]
    dk.table(s, rows, 0.53, 4.35, [2.37, 1.6, 1.6, 1.6, 1.6, 1.9], rowh=0.33, size=9, aligns=[L] + [C] * 5, hl={(i, 5): bas for i in range(1, 5)})
    dk.text(s, "Águas do Rio: perdas SNIS de 2022 e 3T26; margem EBITDA de 2022 e LTM 3T26 (ex-construção); cobertura de esgoto inicial aproximada.", 0.53, 6.15, 12.27, 0.3, 8.5, GREY, italic=True)

    reorder(prs, reg, divs, conteudo)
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
