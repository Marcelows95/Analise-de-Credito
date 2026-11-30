"""Deck de comitê da Raízen no padrão Vision Brazil (decks Oncoclínicas v6 / Alliança v5).

Uso:
    python3 build_raizen_deck.py --fin <financial model recalculado.xlsx> --px <precificação recalculada.xlsx> [--out deck.pptx]

O template (deck Alliança v5, fora do git) fornece capa, master, logo, marcador de título, divisor de apêndice e disclaimers.
Os números vêm dos modelos (recalcular no LibreOffice/Excel antes) e de precificacao_cenarios.json (cenários rodados no
modelo de precificação).
"""
import argparse
import copy
import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

import openpyxl
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt, Emu

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
TEMPLATE = os.path.join(ROOT, "referencias", "privado", "templates", "VisionBrazil_Allianca_v5.pptx")
SKILL = os.environ.get("PPTX_SKILL", "")

NAVY = RGBColor(0x0A, 0x22, 0x3C)
NAVY2 = RGBColor(0x0C, 0x28, 0x40)
GREY = RGBColor(0x66, 0x72, 0x7F)
SRC = RGBColor(0x40, 0x54, 0x6A)
TXT = RGBColor(0x2C, 0x36, 0x40)
LIGHT = RGBColor(0xF2, 0xF4, 0xF6)
LBLUE = RGBColor(0xDC, 0xEB, 0xF7)
MID = RGBColor(0x5B, 0x7D, 0xA8)
GREEN = RGBColor(0x27, 0xB2, 0x52)
RED = RGBColor(0xC0, 0x39, 0x2B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def br(v, d=1, pct=False, x=False, paren=True):
    """Formato brasileiro: milhar com ponto, decimal com vírgula, negativos entre parênteses."""
    if v is None or v == "":
        return "–"
    if isinstance(v, str):
        return v
    if pct:
        v = v * 100
    neg = v < 0
    s = f"{abs(v):,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    if pct:
        s += "%"
    if x:
        s += "x"
    return f"({s})" if (neg and paren) else (("-" + s) if neg else s)


# ------------------------------------------------------------------------------------------------ dados
def load(fin, px, scen_json):
    F = openpyxl.load_workbook(fin, data_only=True)
    fm, dcf, cp, rc = F["Fin model"], F["DCF"], F["Capacidade de pagamento"], F["Recovery"]
    fy = lambda r, y: fm.cell(r, 5 + (y - 2023)).value
    py = lambda ws, r, y: ws.cell(r, 5 + (y - 2028)).value
    D = {"fy": fy, "py": py, "fm": fm, "dcf": dcf, "cp": cp, "rc": rc}
    P = openpyxl.load_workbook(px, data_only=True)["Model A"]
    D["px"] = P
    D["scen"] = json.load(open(scen_json))
    return D


# ------------------------------------------------------------------------------------------------ helpers de slide
class Deck:
    def __init__(self, prs):
        self.prs = prs
        self.n = 0

    @staticmethod
    def shape(slide, name):
        for sh in slide.shapes:
            if sh.name == name:
                return sh
        return None

    def prep(self, slide, title, subtitle=None, source=None):
        self.n += 1
        for sh in list(slide.shapes):
            if sh.has_table:
                sh._element.getparent().remove(sh._element)
        t = self.shape(slide, "CaixaDeTexto 3")
        r = t.text_frame.paragraphs[0].runs
        r[0].text = title
        for extra in r[1:]:
            extra.text = ""
        num = self.shape(slide, "Slide Number Placeholder 5")
        if num is not None:
            num.text_frame.paragraphs[0].runs[0].text = str(self.n)
        if subtitle:
            self.text(slide, subtitle, 0.53, 1.01, 12.1, 0.33, 12, GREY)
        if source:
            self.text(slide, source, 0.53, 7.11, 9.3, 0.2, 8, SRC)
        return slide

    def text(self, slide, txt, x, y, w, h, size=11, color=TXT, bold=False, align=PP_ALIGN.LEFT, italic=False, anchor=MSO_ANCHOR.TOP, wrap=True):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = wrap
        tf.margin_left = tf.margin_right = Emu(0)
        tf.margin_top = tf.margin_bottom = Emu(0)
        tf.vertical_anchor = anchor
        lines = txt if isinstance(txt, list) else [txt]
        for i, ln in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            runs = ln if isinstance(ln, list) else [(ln, {})]
            for seg, opt in runs:
                rr = p.add_run()
                rr.text = seg
                f = rr.font
                f.name = "Arial"
                f.size = Pt(opt.get("size", size))
                f.bold = opt.get("bold", bold)
                f.italic = opt.get("italic", italic)
                f.color.rgb = opt.get("color", color)
            if len(lines) > 1:
                p.space_after = Pt(4)
        return tb

    def bullets(self, slide, items, x, y, w, h, size=11, color=TXT, gap=6):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(0)
        for i, it in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(Emu(Inches(0.18))))
            pPr.set("indent", str(-Emu(Inches(0.18))))
            bu = etree.SubElement(pPr, qn("a:buChar"))
            bu.set("char", "•")
            p.space_after = Pt(gap)
            segs = it if isinstance(it, list) else [(it, {})]
            for seg, opt in segs:
                r = p.add_run()
                r.text = seg
                r.font.name = "Arial"
                r.font.size = Pt(opt.get("size", size))
                r.font.bold = opt.get("bold", False)
                r.font.color.rgb = opt.get("color", color)
        return tb

    def box(self, slide, x, y, w, h, fill=LIGHT, line=None, rounded=True):
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
                                     Inches(x), Inches(y), Inches(w), Inches(h))
        if rounded:
            shp.adjustments[0] = 0.06
        shp.fill.solid()
        shp.fill.fore_color.rgb = fill
        if line is None:
            shp.line.fill.background()
        else:
            shp.line.color.rgb = line
            shp.line.width = Pt(0.75)
        shp.shadow.inherit = False
        return shp

    def kpi(self, slide, x, y, w, value, label, h=0.95, vsize=20, fill=LIGHT, vcolor=NAVY):
        self.box(slide, x, y, w, h, fill)
        self.text(slide, label.upper(), x + 0.15, y + 0.12, w - 0.3, 0.2, 8.5, GREY)
        self.text(slide, value, x + 0.15, y + 0.36, w - 0.3, 0.45, vsize, vcolor, bold=True)

    def card(self, slide, x, y, w, h, head, body, fill=LIGHT, size=10.5, head_fill=None):
        self.box(slide, x, y, w, h, fill)
        if head_fill is not None:
            hb = self.box(slide, x, y, w, 0.42, head_fill)
            self.text(slide, head, x + 0.15, y + 0.1, w - 0.3, 0.25, 11.5, WHITE, bold=True)
        else:
            self.text(slide, head, x + 0.15, y + 0.12, w - 0.3, 0.3, 11.5, NAVY, bold=True)
        if isinstance(body, list):
            self.bullets(slide, body, x + 0.15, y + 0.52, w - 0.3, h - 0.6, size)
        else:
            self.text(slide, body, x + 0.15, y + 0.52, w - 0.3, h - 0.6, size)

    def table(self, slide, rows, x, y, colw, rowh=0.25, size=9.5, styles=None, aligns=None, hl=None, header=True):
        """rows: lista de listas de strings. styles[i] in {'h','n','b','t','g','s'} (header, normal, bold, total, grey-italic, sub-header)."""
        nr, nc = len(rows), len(rows[0])
        gs = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(sum(colw)), Inches(rowh * nr))
        tbl = gs.table
        tblPr = tbl._tbl.tblPr
        for ch in list(tblPr):
            tblPr.remove(ch)
        for a in ("firstRow", "bandRow"):
            if a in tblPr.attrib:
                del tblPr.attrib[a]
        for j, w in enumerate(colw):
            tbl.columns[j].width = Inches(w)
        styles = styles or (["h"] + ["n"] * (nr - 1) if header else ["n"] * nr)
        hl = hl or {}
        for i in range(nr):
            tbl.rows[i].height = Inches(rowh)
            st = styles[i]
            for j in range(nc):
                c = tbl.cell(i, j)
                c.margin_left = Inches(0.06) if j == 0 else Inches(0.03)
                c.margin_right = Inches(0.06)
                c.margin_top = c.margin_bottom = Emu(9000)
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = c.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = ""
                r = p.add_run()
                r.text = str(rows[i][j])
                f = r.font
                f.name = "Arial"
                f.size = Pt(size)
                al = (aligns[j] if aligns else (PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT))
                if st == "h":
                    al = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER if not aligns else aligns[j]
                p.alignment = al
                tcPr = c._tc.get_or_add_tcPr()
                for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                    ln = etree.SubElement(tcPr, qn(tag))
                    if st == "t" and tag in ("a:lnT", "a:lnB"):
                        ln.set("w", "12700")
                        sf = etree.SubElement(ln, qn("a:solidFill"))
                        etree.SubElement(sf, qn("a:schemeClr")).set("val", "tx1")
                    else:
                        etree.SubElement(ln, qn("a:noFill"))
                fill_hex = None
                if st == "h":
                    sf = etree.SubElement(tcPr, qn("a:solidFill"))
                    etree.SubElement(sf, qn("a:schemeClr")).set("val", "tx2")
                    f.bold, f.color.rgb = True, WHITE
                elif st == "s":
                    fill_hex = "DCEBF7"
                    f.bold, f.color.rgb = True, NAVY
                elif st == "t":
                    fill_hex = "F2F2F2"
                    f.bold, f.color.rgb = True, RGBColor(0, 0, 0)
                elif st == "b":
                    f.bold, f.color.rgb = True, RGBColor(0, 0, 0)
                elif st == "g":
                    f.italic, f.color.rgb = True, RGBColor(0x7F, 0x7F, 0x7F)
                else:
                    f.color.rgb = RGBColor(0, 0, 0)
                if (i, j) in hl:
                    fill_hex = hl[(i, j)]
                    f.bold = True
                if fill_hex and st != "h":
                    sf = etree.SubElement(tcPr, qn("a:solidFill"))
                    etree.SubElement(sf, qn("a:srgbClr")).set("val", fill_hex)
                elif st != "h":
                    etree.SubElement(tcPr, qn("a:noFill"))
        return gs

    def chart(self, slide, ctype, cats, series, x, y, w, h, title=None, colors=None, fmt='#,##0', legend=True, labels=True,
              label_pos=None, gap=60, overlap=None, size=9):
        cd = CategoryChartData()
        cd.categories = cats
        for name, vals in series:
            cd.add_series(name, vals)
        gf = slide.shapes.add_chart(ctype, Inches(x), Inches(y), Inches(w), Inches(h), cd)
        ch = gf.chart
        ch.font.name = "Arial"
        ch.font.size = Pt(size)
        ch.font.color.rgb = TXT
        ch.has_title = bool(title)
        if title:
            ch.chart_title.text_frame.text = title
            tp = ch.chart_title.text_frame.paragraphs[0]
            tp.runs[0].font.size = Pt(11)
            tp.runs[0].font.bold = True
            tp.runs[0].font.color.rgb = TXT
        ch.has_legend = legend and len(series) > 1
        if ch.has_legend:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM
            ch.legend.include_in_layout = False
            ch.legend.font.size = Pt(size)
        colors = colors or [NAVY, MID, RGBColor(0xA9, 0xC4, 0xE0), GREEN]
        plot = ch.plots[0]
        if hasattr(plot, "gap_width"):
            plot.gap_width = gap
        if overlap is not None:
            plot.overlap = overlap
        for i, s in enumerate(plot.series):
            fmt_ = s.format
            if ctype in (XL_CHART_TYPE.LINE_MARKERS, XL_CHART_TYPE.LINE):
                fmt_.line.color.rgb = colors[i % len(colors)]
                fmt_.line.width = Pt(2.25)
                s.smooth = False
            else:
                fmt_.fill.solid()
                fmt_.fill.fore_color.rgb = colors[i % len(colors)]
        if labels:
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.number_format = fmt
            dl.number_format_is_linked = False
            dl.font.size = Pt(size - 0.5)
            dl.font.color.rgb = TXT
            if label_pos is not None:
                dl.position = label_pos
        va = ch.value_axis
        va.visible = False
        va.has_major_gridlines = False
        ca = ch.category_axis
        ca.format.line.color.rgb = RGBColor(0xBF, 0xBF, 0xBF)
        ca.tick_labels.font.size = Pt(size)
        ca.has_major_gridlines = False
        return gf

    def timeline(self, slide, steps, x, y, w, done_upto):
        n = len(steps)
        step = w / (n - 1)
        ln = slide.shapes.add_connector(1, Inches(x), Inches(y + 0.17), Inches(x + w), Inches(y + 0.17))
        ln.line.color.rgb = RGBColor(0xBF, 0xBF, 0xBF)
        ln.line.width = Pt(1.5)
        for i, (lab, dt) in enumerate(steps):
            cx = x + i * step
            c = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.17), Inches(y), Inches(0.34), Inches(0.34))
            c.fill.solid()
            c.fill.fore_color.rgb = NAVY if i <= done_upto else WHITE
            c.line.color.rgb = NAVY
            c.shadow.inherit = False
            tf = c.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(0)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(i + 1)
            r.font.size, r.font.bold, r.font.name = Pt(10), True, "Arial"
            r.font.color.rgb = WHITE if i <= done_upto else NAVY
            self.text(slide, lab, cx - 0.62, y + 0.45, 1.24, 0.5, 9.5, NAVY, bold=True, align=PP_ALIGN.CENTER)
            self.text(slide, dt, cx - 0.62, y + 0.92, 1.24, 0.25, 9, GREY, align=PP_ALIGN.CENTER)


# ------------------------------------------------------------------------------------------------ estrutura (duplicar slides)
def structure(template, n_content, n_appendix, workdir):
    """Duplica o slide-base (DRE da Alliança, slide 11) e monta a ordem: capa, conteúdo, apêndice, conteúdo do apêndice, disclaimers."""
    add = os.path.join(SKILL, "scripts", "add_slide.py")
    clean = os.path.join(SKILL, "scripts", "clean.py")
    unp = os.path.join(workdir, "unp")
    zipfile.ZipFile(template).extractall(unp)
    created = []
    for _ in range(n_content + n_appendix):
        out = subprocess.run([sys.executable, add, unp, "slide11.xml"], capture_output=True, text=True, check=True).stdout
        created.append(out.strip().split("ppt/slides/")[-1].split(" ")[0])
    pres = os.path.join(unp, "ppt", "presentation.xml")
    rels = os.path.join(unp, "ppt", "_rels", "presentation.xml.rels")
    rx = etree.parse(rels)
    rid_of = {}
    for r in rx.getroot():
        t = r.get("Target").split("/")[-1]
        rid_of[t] = r.get("Id")
    px = etree.parse(pres)
    ns = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    lst = px.getroot().find("p:sldIdLst", ns)
    by_rid = {s.get(qn("r:id")): s for s in lst}
    order = ["slide1.xml"] + created[:n_content] + ["slide17.xml"] + created[n_content:] + ["slide21.xml"]
    keep = [by_rid[rid_of[s]] for s in order]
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


# ------------------------------------------------------------------------------------------------ conteúdo
def build(template, fin, px, scen_json, out):
    D = load(fin, px, scen_json)
    fy, py, fm, dcf, cp, rc, P, SC = D["fy"], D["py"], D["fm"], D["dcf"], D["cp"], D["rc"], D["px"], D["scen"]
    N_CONTENT, N_APP = 18, 4
    work = tempfile.mkdtemp()
    base = structure(template, N_CONTENT, N_APP, work)
    prs = Presentation(base)
    dk = Deck(prs)
    slides = list(prs.slides)
    cover, content, appx, app_content, disc = slides[0], slides[1:1 + N_CONTENT], slides[1 + N_CONTENT], slides[2 + N_CONTENT:2 + N_CONTENT + N_APP], slides[-1]
    it = iter(content + app_content)

    rec = lambda k: rc.cell(k, 4).value
    scen = lambda name, p: SC[f"{name}|{p}"]

    # ------------------------------------------------------------------ capa
    for sh in cover.shapes:
        if sh.name == "CaixaDeTexto 7":
            ps = sh.text_frame.paragraphs
            runs = [r for p in ps for r in p.runs]
            texts = ["Raízen", "Visão geral da companhia e Recuperação Extrajudicial"]
            for i, r in enumerate(runs):
                r.text = texts[i] if i < len(texts) else ""
        if sh.name == "CaixaDeTexto 2":
            rr = [r for p in sh.text_frame.paragraphs for r in p.runs]
            for i, r in enumerate(rr):
                r.text = "Nov/2026" if i == 0 else ""
    dk.n = 1

    # ------------------------------------------------------------------ 2. sumário executivo
    s = dk.prep(next(it), "Sumário executivo",
                "A Opção A entrega ~71% do crédito no caso-base contra preço de ~57%: assimetria positiva, mas dependente de refinanciamento e do múltiplo",
                "Fontes | Modelos Vision (financial model v1 e precificação Opção A v1); ANBIMA nov/26; Plano de RE de 05/06/2026.")
    b = scen("Base", 0.5733)
    w_m = {}
    for p in (0.5, 0.55, 0.5733, 0.6, 0.65):
        w_m[p] = (0.2 * scen("Pessimista", p)["moic"] + 0.5 * scen("Base", p)["moic"] + 0.15 * scen("Otimista", p)["moic"]
                  + 0.1 * scen("Plano Cia.", p)["moic"] + 0.05 * (rec(28) / p))
    horizon = 2.33
    w_irr = {p: m ** (1 / horizon) - 1 for p, m in w_m.items()}
    kp = [(br(rec(64), 1, pct=True), "Recovery base (Vision)"), (br(rec(85), 1, pct=True), "Recovery ponderado"),
          ("57,3%", "Preço RAIZ13 / crédito"), (br(b["tir"], 1, pct=True), "TIR base (saída mar/29)"),
          (br(w_irr[0.5733], 0, pct=True), "TIR ponderada"), ("~52%", "Preço-teto (TIR pond. 25%)")]
    for i, (v, l) in enumerate(kp):
        dk.kpi(s, 0.53 + i * 2.07, 1.55, 1.92, v, l)
    dk.card(s, 0.53, 2.8, 6.05, 3.6, "Tese", [
        "RE homologada em 30/07/26 com 81,6% de adesão; closing até 31/03/27. Por R$ 1,00 de crédito: R$ 0,374 em títulos RSA, R$ 0,176 em títulos RESA e R$ 0,45 em units da Raízen S.A.",
        "Títulos RSA (Distribuição) valem o par: crédito money-good, mas que depende de refinanciar ~R$ 23 bi em 2032-34.",
        "Equity da Raízen S.A. (credores com ~82%) vale ~21% do crédito a 6,0x EBITDA de R$ 6,35 bi; pelo DCF, quase nada.",
        "Títulos RESA (Energia) valem 20-45% da face: a Energia não gera caixa para pagar os vencimentos de 2033-35.",
    ], size=11.5)
    dk.card(s, 6.78, 2.8, 6.0, 3.6, "Recomendação", [
        [("Comprar com preço-teto de ~55% do crédito ", {"bold": True}), ("(TIR ponderada ≥ ~22%; base ≥ 35%).", {})],
        [("Papéis preferidos: ", {"bold": True}), ("RAIZ23 (53,3% do PU PAR) e RESA15 (52,5%), incentivados: RESA a IPCA + 9%.", {})],
        [("Eleger a Opção A ", {"bold": True}), ("no prazo (desde 02/11/26); a Opção B padrão vale ~2% do crédito.", {})],
        [("Pendente: ", {"bold": True}), ("quantidade em circulação de cada papel para converter o Anexo D em crédito por título; se o crédito real for menor que o PU PAR, o preço efetivo sobe.", {})],
    ], size=11.5)

    # ------------------------------------------------------------------ 3. overview
    s = dk.prep(next(it), "Overview | Raízen",
                "Uma das três maiores distribuidoras de combustíveis do Brasil (marca Shell) e um negócio de açúcar, etanol e bioenergia que consumiu o balanço",
                "Fontes | RI Raízen (fundamentos 2T26/27); CVM (DFP/ITR). EBITDA ajustado por segmento conforme divulgado pela companhia.")
    dk.text(s, "RAÍZEN S.A. | RAIZ4", 0.89, 1.55, 5.8, 0.3, 16, NAVY, bold=True)
    dk.bullets(s, [
        "Joint venture de Shell e Cosan criada em 2011; distribuição de combustíveis (Brasil e Argentina, esta vendida em set/26) e produção de açúcar, etanol, E2G e cogeração.",
        "Distribuição: ~6,8 mil postos Shell, 68 aeroportos, ~70 terminais; volume de 14,8 mi m³ no 1S26/27.",
        "Energia: 44,3 mi t de cana moída no 1S26/27; capex de manutenção de ~R$ 5 bi/ano (plantio e tratos).",
        "Pedido de RE em 11/03/2026 sobre R$ 65,1 bi de créditos sujeitos; plano homologado em 30/07/2026.",
    ], 0.89, 2.05, 5.6, 2.6, 11)
    dk.text(s, "Destaques | 1S26/27 (abr-set/26)", 0.89, 4.85, 5.9, 0.25, 12, NAVY, bold=True)
    for i, (v, l) in enumerate([("R$ 105,0 bi", "Receita líquida"), ("R$ 8,2 bi", "EBITDA ajustado"),
                                ("R$ 55,7 bi", "Dívida líquida"), ("R$ 15,4 bi", "Caixa")]):
        dk.kpi(s, 0.89 + i * 1.47, 5.2, 1.37, v, l, h=0.9, vsize=14)
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["1T26", "2T26", "1T27", "2T27"],
             [("Distribuição Brasil", (959, 1357, 3541, 3618)), ("Etanol, açúcar e bioenergia", (814, 1808, 301, 754))],
             6.95, 1.45, 5.9, 3.4, title="EBITDA ajustado por segmento | R$ mi")
    dk.text(s, "Margem EBITDA da Distribuição | R$/m³", 7.43, 5.0, 5.3, 0.25, 12, TXT, bold=True)
    for i, (v, l) in enumerate([("142", "1T26"), ("182", "2T26"), ("493", "1T27"), ("473", "2T27")]):
        dk.kpi(s, 7.43 + i * 1.35, 5.35, 1.25, v, l, h=0.85, vsize=16)

    # ------------------------------------------------------------------ 4. trajetória
    s = dk.prep(next(it), "Trajetória da crise",
                "A Energia triplicou a dívida em três anos; a perda de financiamento de fornecedores e clientes transformou alavancagem em crise de liquidez",
                "Fontes | Fatos relevantes (CVM/IPE), sentença de homologação (30/07/2026), blowout (mai/26 e out/26), fato relevante de 23/11/2026.")
    ev = [("2023-25", "Capex e dívida da Energia", "Dívida líquida da Raízen Energia sobe de R$ 14,9 bi para R$ 48,1 bi (mar/23-mar/26), com E2G e juros > 12% a.a."),
          ("FY25-26", "Run-off de passivos operacionais", "Convênios com fornecedores (−R$ 9,5 bi em FY26) e adiantamentos de clientes (−R$ 8,5 bi) se desfazem após rebaixamentos."),
          ("FY26", "Prejuízo de R$ 27,1 bi", "Impairments de R$ 12,5 bi, baixa do IR diferido; PL negativo; dívida reclassificada para o curto prazo."),
          ("11/03/26", "Pedido de RE", "RE sobre R$ 65,1 bi de créditos sujeitos (debêntures, CRAs e bonds); adesão inicial de ~47%."),
          ("05/06/26", "Plano protocolado", "Shell aporta R$ 3,5 bi a R$ 0,25/ação; 45% dos créditos viram units e 55% viram dívida nova; cisão até dez/27."),
          ("30/07/26", "Homologação", "81,6% de adesão, sem impugnações (3ª Vara de Falências e RJ de SP)."),
          ("28/10/26", "Transação tributária", "R$ 22,4 bi de contingências federais encerrados com R$ 2,5 bi em caixa (desconto de ~85%)."),
          ("23/11/26", "Pré-pagamento RESA", "R$ 3 bi dos títulos RESA 2033 pré-pagos ao par logo após o crédito dos títulos.")]
    for i, (d, h, t) in enumerate(ev):
        col, row = i % 2, i // 2
        x, y = 0.53 + col * 6.2, 1.55 + row * 1.35
        dk.box(s, x, y, 6.0, 1.2, LIGHT)
        badge = dk.box(s, x + 0.15, y + 0.15, 1.05, 0.32, NAVY)
        dk.text(s, d, x + 0.15, y + 0.2, 1.05, 0.25, 9.5, WHITE, bold=True, align=PP_ALIGN.CENTER)
        dk.text(s, h, x + 1.35, y + 0.17, 4.5, 0.3, 11.5, NAVY, bold=True)
        dk.text(s, t, x + 0.15, y + 0.58, 5.7, 0.6, 10, TXT)

    # ------------------------------------------------------------------ 5. análise de balanço
    s = dk.prep(next(it), "Análise de balanço",
                "Alavancagem saltou de 2,3x para 8,2x; o Z'' só acusou distress em 2026A porque o capital de giro financiado por fornecedores inflava a liquidez",
                "Fontes | CVM (DFP/ITR consolidados); financial model v1, aba Fin model. EBITDA recorrente pré-IFRS 16 = EBIT + D&A + impairments − ganhos não recorrentes − arrendamentos pagos.")
    cats = ["2023A", "2024A", "2025A", "2026A"]
    nd = [fy(194, y) / 1000 for y in (2023, 2024, 2025, 2026)]
    eb = [fy(136, y) / 1000 for y in (2023, 2024, 2025, 2026)]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats, [("Dívida líquida", nd), ("EBITDA recorrente pré-IFRS 16", eb)],
             0.53, 1.5, 6.1, 3.2, title="Dívida líquida e EBITDA | R$ bi", fmt='#,##0.0')
    forn = [fy(206, y) / 1000 for y in (2023, 2024, 2025, 2026)]
    pl = [fy(161, y) / 1000 for y in (2023, 2024, 2025, 2026)]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats, [("Fornecedores (inclui risco sacado)", forn), ("Patrimônio líquido", pl)],
             6.75, 1.5, 6.1, 3.2, title="Fornecedores e patrimônio líquido | R$ bi", fmt='#,##0.0;(#,##0.0)', colors=[MID, NAVY]
             ).chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    rows = [["Indicador", "2023A", "2024A", "2025A", "2026A"],
            ["Dívida líquida / EBITDA"] + [br(fy(195, y), 1, x=True) for y in (2023, 2024, 2025, 2026)],
            ["Liquidez corrente"] + [br(fy(202, y), 2) for y in (2023, 2024, 2025, 2026)],
            ["Fluxo de convênios com fornecedores (R$ bi)"] + [br((fy(207, y) or 0) / 1000, 1) for y in (2023, 2024, 2025, 2026)],
            ["Altman Z''"] + [br(fy(213, y), 1) for y in (2023, 2024, 2025, 2026)]]
    zone = {(4, 4): "F8CBAD"}
    dk.table(s, rows, 0.53, 4.95, [3.2, 0.72, 0.72, 0.72, 0.72], rowh=0.29, size=9.5, hl=zone)
    dk.bullets(s, [
        "Crise de liquidez antes de solvência: ~R$ 20 bi de passivos operacionais que funcionavam como dívida saíram em FY25-26.",
        "PL de +R$ 18,2 bi para −R$ 8,3 bi em FY26 (−R$ 11,5 bi em set/26).",
        "Créditos tributários de ~R$ 11,6 bi viraram o principal ativo não operacional (e parte do EBITDA da Distribuição).",
    ], 6.95, 5.0, 5.8, 1.9, 10.5)

    # ------------------------------------------------------------------ 6. processo
    s = dk.prep(next(it), "Cenário da recuperação extrajudicial",
                "Plano homologado sem impugnações; transação tributária cumprida; faltam eleição, segregação e closing até o longstop de 31/03/2027",
                "Fontes | Sentença (30/07/2026), Plano de RE (cl. 9.4), fatos relevantes; RI 2T26/27 (dívida por instrumento).")
    dk.text(s, "Processo 4037759-13.2026.8.26.0100 | 3ª Vara de Falências e Recuperações Judiciais de São Paulo", 0.53, 1.5, 12.2, 0.3, 12, NAVY, bold=True)
    steps = [("Pedido de RE", "11/03/26"), ("Plano protocolado", "05/06/26"), ("Homologação", "30/07/26"), ("Transação tributária", "28/10/26"),
             ("AGE e eleição", "30/10-nov/26"), ("Crédito dos títulos", "dez/26"), ("Closing", "até 31/03/27"), ("Cisão", "até 31/12/27")]
    dk.timeline(s, steps, 1.0, 2.05, 11.2, 4)
    rows = [["Créditos sujeitos (R$ bi)", "Valor", "% do total"],
            ["Bonds e term loans (moeda estrangeira)", "≈ 44,7", "≈ 69%"],
            ["CRAs", "7,3", "11%"], ["Debêntures", "7,6", "12%"], ["CPR-F, notas de crédito e outros", "≈ 5,5", "≈ 8%"],
            ["Total de créditos sujeitos", "65,1", "100%"]]
    dk.table(s, rows, 0.53, 3.55, [3.6, 1.1, 1.1], rowh=0.3, size=10, styles=["h", "n", "n", "n", "n", "t"])
    dk.text(s, "Composição aproximada a partir do Anexo D (CRAs e debêntures somados por emissão) e do RI; intercompany de R$ 33,5 bi fora do pool.",
            0.53, 5.45, 5.8, 0.5, 8.5, GREY)
    dk.card(s, 6.75, 3.55, 6.0, 3.0, "Condições e riscos do processo", [
        "Condições suspensivas: transação tributária (cumprida), acordo de reembolso Shell/Cosan, planos de segregação e de desinvestimento.",
        "Longstop em 31/03/2027 (+6 meses só para uma condição); se não cumprido, o plano é resolvido e os créditos voltam ao status quo ante.",
        "Lock-up de até 12 meses para credores e acionistas; governança com 4 conselheiros indicados pelos credores e 3 pela Shell.",
    ], size=10)

    # ------------------------------------------------------------------ 7. opções
    s = dk.prep(next(it), "Opções de pagamento do PRE",
                "A Opção A troca o crédito por dívida nova das duas companhias e 45% em equity; quem não elege cai na Opção B",
                "Fontes | Plano de RE de 05/06/2026, cl. 3.2 a 3.4 e Anexos I-IV (term sheets).")
    rows = [["Opção", "Termos", "Leitura Vision"],
            ["Opção A", "R$ 0,374 em títulos RSA + R$ 0,176 em títulos RESA + R$ 0,45 em units (1 ON + 1 PN) a R$ 0,25/ação; face dos títulos com juros desde o pedido", "Opção de referência"],
            ["Opção B (padrão)", "Deságio de 80%; parcela única em 31/03/2047; TR para créditos em BRL, sem correção para USD/EUR", "VP de ~2% do crédito: nunca deixar cair"],
            ["Opção C", "Menor entre 75% do crédito e R$ 9.750, à vista até o closing; teto global de R$ 150 mi, rateado dos menores para os maiores", "Arbitragem só para lotes pequenos"]]
    dk.table(s, rows, 0.53, 1.6, [1.7, 7.6, 2.9], rowh=0.75, size=10.5, styles=["h", "b", "n", "n"],
             aligns=[PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.LEFT], hl={(1, 0): "DCEBF7", (1, 1): "DCEBF7", (1, 2): "DCEBF7"})
    for i, (v, l) in enumerate([("37,4%", "títulos RSA por R$ 1,00"), ("17,6%", "títulos RESA por R$ 1,00"), ("45,0%", "units por R$ 1,00"), ("1,8", "ações por R$ 1,00 de crédito")]):
        dk.kpi(s, 0.53 + i * 3.1, 5.1, 2.9, v, l)

    # ------------------------------------------------------------------ 8. termos dos títulos novos
    s = dk.prep(next(it), "Termos dos títulos novos",
                "RSA com garantias e cash sweep agressivo; RESA com PIK, garantia em usinas e sweep por venda de ativos. Ambos resgatáveis ao par sem prêmio",
                "Fontes | Anexos do plano: term sheets RSA/RESA em USD e BRL, Anexo I (cash sweep) e Exhibit 5.4 (segregação).")
    rows = [["", "Títulos RSA (Raízen S.A. / Distribuição)", "Títulos RESA (Raízen Energia)"],
            ["Por R$ 1,00 de crédito", "R$ 0,374 (~68% da dívida nova)", "R$ 0,176 (~32% da dívida nova)"],
            ["Remuneração", "8,50% (USD) · 7,65% (EUR) · CDI + 2,75% (BRL)", "7,00% (USD) · 6,15% (EUR) · CDI + 1,25% (BRL) · IPCA + 9% (incentivadas)"],
            ["Vencimento", "50% em 31/03/2032 e 50% em 31/03/2034", "50% em 31/03/2033 e 50% em 31/03/2035"],
            ["PIK", "Não", "Opcional nos 3 primeiros anos, cupom + 2%"],
            ["Garantias", "Ações da planta de lubrificantes e de tancagem; conta de recebíveis de postos (cash trap até R$ 1 bi)", "Ações das SPVs das usinas; ativos liberados da transação tributária"],
            ["Cash sweep", "Caixa acima de R$ 3,5 bi (IPCA) + 6 meses de serviço, semestral", "Caixa acima de R$ 11,0 bi (dez/27) a R$ 6,2 bi (2030+)"],
            ["Venda de ativos", "75% de vendas > R$ 100 mi pré-pagam ao par", "75% da venda de usinas pré-paga ao par"],
            ["Dividendos", "Só com dívida líquida/EBITDA ≤ 3,0x", "Vedados (exceto mínimo de 1%)"],
            ["Resgate", "Ao par, a qualquer momento, sem make-whole", "Ao par, a qualquer momento, sem make-whole"]]
    dk.table(s, rows, 0.53, 1.6, [2.3, 5.0, 5.0], rowh=0.48, size=10, styles=["h"] + ["n"] * 9,
             aligns=[PP_ALIGN.LEFT] * 3)

    # ------------------------------------------------------------------ 9. papéis
    s = dk.prep(next(it), "Debêntures e CRAs",
                "Todos os papéis recebem o mesmo pacote por R$ 1,00 de crédito: compra-se o mais barato por real de crédito; incentivados levam RESA a IPCA + 9%",
                "Fontes | ANBIMA (PU PAR e PU indicativo, nov/26); Plano de RE, Anexo D (crédito total por emissão, PTAX 03/06/26).")
    papers = [("RAIZ13", "Raízen S.A.", "IPCA + 6,49%", "set/34", 1101.32, 631.35, 958.7, "Sim"),
              ("RAIZ23", "Raízen S.A.", "IPCA + 6,48%", "set/39", 1101.28, 586.45, 692.3, "Sim"),
              ("RAIZ14", "Raízen S.A.", "DI + 1,30%", "jul/30", 1022.54, 631.50, 868.6, "Não"),
              ("RESA14", "Raízen Energia", "IPCA + 3,54%", "nov/29", 1439.26, 799.74, 1294.7, "Sim"),
              ("RESA15", "Raízen Energia", "IPCA + 5,80%", "jun/30", 1424.20, 747.28, 241.3, "Sim"),
              ("RESA17", "Raízen Energia", "IPCA + 5,92%", "mar/29", 1252.92, 712.17, 961.8, "Sim"),
              ("RESA27", "Raízen Energia", "IPCA + 5,96%", "mar/32", 1253.42, 678.28, 536.9, "Sim")]
    rows = [["Papel", "Emissor", "Remuneração", "Vencimento", "Incentivada", "PU PAR", "PU indicativo", "% PU PAR", "Crédito no Anexo D (R$ mi)"]]
    hl = {}
    for i, (p, e, r, v, par, ind, cr, inc) in enumerate(papers, start=1):
        rows.append([p, e, r, v, inc, br(par, 2), br(ind, 2), br(ind / par, 1, pct=True), br(cr, 1)])
        if p in ("RAIZ23", "RESA15"):
            for j in range(9):
                hl[(i, j)] = "DCEBF7"
    rows.append(["CRAs (10 séries)", "Raízen Energia", "IPCA + 3,6% a 6,7% / DI / pré", "2027-2037", "Não", "n.d.", "588 a 808", "n.d.", "7.338,4"])
    dk.table(s, rows, 0.53, 1.6, [1.45, 1.45, 2.3, 1.05, 1.05, 1.1, 1.2, 1.0, 1.65], rowh=0.36, size=10, hl=hl,
             aligns=[PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.CENTER] + [PP_ALIGN.RIGHT] * 4)
    dk.text(s, [[("Leitura: ", {"bold": True}), ("o crédito do plano foi fixado na data do pedido (10/03/26). O PU PAR atual da ANBIMA é uma aproximação do crédito por título; "
                                                 "a conversão exata exige a quantidade em circulação de cada série (Anexo D ÷ quantidade). Destacados: os papéis mais baratos.", {})]],
            0.53, 5.4, 12.2, 0.8, 10.5, TXT)

    # ------------------------------------------------------------------ 10. setor
    s = dk.prep(next(it), "Setor",
                "A margem da Distribuição triplicou com crack spread e combate à informalidade; o caso Vision normaliza para R$ 210/m³",
                "Fontes | RI Raízen (margem EBITDA ajustada por m³); blowout mai/26 (margem do mercado 20/21-24/25, informalidade e plano da companhia).")
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["Mercado 20/21-24/25 (média)", "1T26", "2T26", "1T27", "2T27", "Vision (normalizada)"],
             [("Margem EBITDA ajustada (R$/m³)", (140, 142, 182, 493, 473, 210))], 0.53, 1.5, 6.6, 3.6,
             title="Distribuição | margem EBITDA ajustada (R$/m³)", legend=False)
    dk.card(s, 7.35, 1.55, 5.45, 2.45, "Distribuição de combustíveis", [
        "Margem EBITDA do mercado de R$ 96/m³ (20/21) a R$ 178/m³ (24/25); ~20% do volume ainda com agentes irregulares (blowout).",
        "Crack spread alto e subvenção do diesel nacional elevaram as margens; o ciclo deve normalizar.",
        "Normalização Vision em R$ 210/m³, em linha com o plano da companhia para 2028E (R$ 206/m³).",
    ], size=10)
    dk.card(s, 7.35, 4.15, 5.45, 2.45, "Etanol, açúcar e bioenergia", [
        "Preço médio do açúcar próprio caiu 23% a/a no 1S26/27 (R$ 1.921/t).",
        "Excedente de etanol de milho pressiona preços; capex de canavial é rígido.",
        "EBITDA ajustado de R$ 1,1 bi no 1S26/27, contra R$ 2,6 bi um ano antes.",
    ], size=10)
    dk.text(s, "Cada R$ 30/m³ de margem muda o recovery em ~7 p.p. (aba Recovery, sensibilidade margem × múltiplo).", 0.53, 5.4, 6.6, 0.5, 10.5, NAVY, bold=True)

    # ------------------------------------------------------------------ 11. premissas e projeções
    s = dk.prep(next(it), "Financials | Premissas Vision Brazil",
                "Caso Vision: Distribuição a R$ 210/m³ e Energia 20% abaixo do plano da companhia (Argentina vendida e safra pior)",
                "Fontes | Financial model v1 (aba Fin model); plano da companhia conforme blowout de mai/26.")
    yrs = list(range(2028, 2036))
    cats = [f"{y}E" for y in yrs]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats,
             [("Vision", [fy(16, y) / 1000 for y in yrs]), ("Plano da companhia", [fy(15, y) / 1000 for y in yrs])],
             0.53, 1.5, 6.1, 3.4, title="EBITDA Raízen S.A. (Distribuição) | R$ bi", fmt='#,##0.0', colors=[NAVY, RGBColor(0xA9, 0xC4, 0xE0)])
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats,
             [("Vision", [fy(32, y) / 1000 for y in yrs]), ("Plano da companhia", [fy(30, y) / 1000 for y in yrs])],
             6.75, 1.5, 6.1, 3.4, title="EBITDA Raízen Energia | R$ bi", fmt='#,##0.0', colors=[NAVY, RGBColor(0xA9, 0xC4, 0xE0)])
    rows = [["Premissa", "Vision (base)", "Fonte"],
            ["Volume Distribuição", "+2% a.a. sobre 29,6 mi m³ (2027E)", "RI 1S26/27 × 2"],
            ["Margem Distribuição", "R$ 210/m³ (2028E+); R$ 230/m³ no 2S26/27", "Premissa Vision; blowout mai/26 e out/26"],
            ["Créditos fiscais não caixa / G&A / capex", "Plano da companhia", "Blowout mai/26"],
            ["EBITDA Energia", "Plano da companhia −20%", "Premissa Vision"],
            ["CDI / IPCA", "Curvas de mercado (DI futuro, ETTJ ANBIMA)", "Aba Macro"]]
    dk.table(s, rows, 0.53, 5.05, [3.5, 4.4, 2.6], rowh=0.3, size=9.5, aligns=[PP_ALIGN.LEFT] * 3)

    # ------------------------------------------------------------------ 12. DRE e indicadores
    s = dk.prep(next(it), "DRE e alavancagem | Cenário Vision",
                "Histórico contábil (CVM) e projeção gerencial pré-IFRS 16; 2027E é o ano do evento (RE e closing)",
                "Fonte | Financial model v1, aba Fin model (R$ milhões).")
    ys = [2023, 2024, 2025, 2026, 2027, 2028, 2029, 2030, 2031, 2032, 2033, 2034, 2035]
    hdr = ["R$ milhões"] + [f"{y}{'A' if y <= 2026 else 'E'}" for y in ys]
    def line(lab, r, d=0, pct=False, x=False, scale=1):
        return [lab] + [br(fy(r, y) * scale if isinstance(fy(r, y), (int, float)) else fy(r, y), d, pct=pct, x=x) if fy(r, y) is not None else "–" for y in ys]
    rows = [hdr, line("Receita líquida", 130), line("EBITDA ajustado (pré-IFRS 16)", 136), line("  Raízen S.A.", 134), line("  Raízen Energia", 135),
            line("  Margem EBITDA", 137, 1, pct=True), line("EBIT", 140), line("Resultado financeiro", 141), line("Lucro (prejuízo) líquido", 145),
            line("Dívida bruta", 192), line("Caixa", 193), line("Dívida líquida", 194), line("Dívida líquida / EBITDA", 195, 1, x=True),
            line("  DL/EBITDA Raízen S.A.", 196, 1, x=True), line("  DL/EBITDA Raízen Energia", 197, 1, x=True)]
    st = ["h", "b", "t", "n", "n", "g", "b", "n", "t", "n", "n", "b", "t", "n", "n"]
    dk.table(s, rows, 0.4, 1.5, [2.65] + [0.75] * 13, rowh=0.33, size=9, styles=st)

    # ------------------------------------------------------------------ 13. capacidade de pagamento
    s = dk.prep(next(it), "Capacidade de pagamento | títulos do plano",
                "A Distribuição paga a RSA, mas com refinanciamento; a Energia não gera caixa para os vencimentos da RESA",
                "Fonte | Financial model v1, aba Capacidade de pagamento (R$ milhões). Refinanciamento limitado a dívida bruta/EBITDA de 3,5x (RSA) e 2,5x (RESA).")
    def cl(lab, r, d=0, x=False):
        vals = [cp.cell(r, 5 + i).value for i in range(8)]
        return [lab] + [(br(v, d, x=x) if isinstance(v, (int, float)) else (v or "–")) for v in vals]
    hdr = ["R$ milhões"] + [f"{y}E" for y in yrs]
    rows = [hdr, ["Raízen S.A. (títulos RSA)"] + [""] * 8, cl("FCFF", 10), cl("(-) Juros dos títulos RSA", 11), cl("(-) Vencimentos RSA", 13),
            cl("Cobertura do serviço total (x)", 18, 2, x=True), cl("Refinanciamento sacado", 20), cl("Cash sweep pago", 21),
            ["Raízen Energia (títulos RESA)"] + [""] * 8, cl("FCFF", 26), cl("Juros capitalizados (PIK)", 28), cl("(-) Vencimentos RESA", 29),
            cl("Refinanciamento sacado", 36), cl("Vencimento não pago", 38), cl("Caixa EoP", 39)]
    st = ["h", "s", "b", "n", "n", "t", "n", "n", "s", "b", "g", "n", "n", "t", "n"]
    dk.table(s, rows, 0.53, 1.5, [3.2] + [1.1] * 8, rowh=0.3, size=9.5, styles=st)
    k = lambda r: cp.cell(r, 4).value
    for i, (v, l) in enumerate([(br(k(46) / 1000, 1), "RSA: refinanciamento (R$ bi)"), (br(k(44), 2, x=True), "RSA: menor cobertura"),
                                (br(k(53) / 1000, 1), "RESA: não pago (R$ bi)"), (br(k(49) / 1000, 1), "Energia: FCFF 2028-35 (R$ bi)")]):
        dk.kpi(s, 0.53 + i * 3.1, 6.15, 2.9, v, l, h=0.85, vsize=16)

    # ------------------------------------------------------------------ 14. valuation
    s = dk.prep(next(it), "Valuation | DCF × múltiplo",
                "O múltiplo de 6x sustenta equity para os credores; o DCF, não: só 27-41% do EBITDA da Distribuição vira caixa",
                "Fontes | Financial model v1, abas DCF e WACC. WACC com beta desalavancado provisório (comparáveis a preencher).")
    dv = lambda r: dcf.cell(r, 4).value
    rows = [["R$ milhões", "Raízen S.A.", "Raízen Energia"],
            ["WACC", br(dv(79), 1, pct=True), br(dv(100), 1, pct=True)],
            ["Crescimento na perpetuidade", br(dv(81), 1, pct=True), br(dv(102), 1, pct=True)],
            ["Soma do FCFF descontado (2028-35E)", br(dv(83)), br(dv(104))],
            ["VP do valor terminal", br(dv(84)), br(dv(105))],
            ["EV DCF (31/03/2027)", br(dv(85)), br(dv(106))],
            ["EV por múltiplo (6,0x / 5,0x EBITDA 2028E)", br(dv(86)), br(dv(107))],
            ["Dívida líquida no closing", br(rec(52)), "–"],
            ["Equity pelo múltiplo", br(rec(53)), "0 (premissa)"],
            ["Equity pelo DCF", br(rec(56)), "0"]]
    dk.table(s, rows, 0.53, 1.6, [4.3, 1.6, 1.6], rowh=0.36, size=10.5, styles=["h", "n", "n", "n", "n", "t", "b", "n", "t", "n"])
    conv = [dcf.cell(87, 5 + i).value for i in range(8)]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats, [("Conversão FCFF / EBITDA", conv)], 8.3, 1.55, 4.55, 3.0,
             title="Raízen S.A. | conversão FCFF/EBITDA", fmt='0%', legend=False)
    dk.text(s, [[("Por que o DCF é tão menor: ", {"bold": True}), ("créditos fiscais não caixa de R$ 1,6-2,1 bi/ano dentro do EBITDA, capital de giro e capex consomem 60-70% do EBITDA. "
                                                                 "Excluir os créditos do EBITDA de valuation reduz o recovery em ~12 p.p.", {})]],
            8.3, 4.75, 4.55, 1.6, 10.5, TXT)

    # ------------------------------------------------------------------ 15. recovery
    s = dk.prep(next(it), "Recovery | soma das partes da Opção A",
                "Caso-base de 70,8% do crédito; a referência de mercado (Polo, 75,0%) fica acima pela RESA, que a Vision marca com inadimplência no vencimento",
                "Fonte | Financial model v1, aba Recovery. Referência de mercado (só comparação): carta Polo Capital (nov/26).")
    comps = [("Títulos RSA", rec(60), 0.430), ("Equity Raízen S.A.", rec(61), 0.237), ("Títulos RESA", rec(62), 0.083)]
    ch = dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, ["Vision (base)", "Ref. de mercado (Polo)"],
                  [(n, (v * 100, p * 100)) for n, v, p in comps], 0.53, 1.5, 5.2, 4.6, title="Recovery por componente | % do crédito",
                  fmt='0.0', label_pos=XL_LABEL_POSITION.CENTER, colors=[NAVY, MID, RGBColor(0xA9, 0xC4, 0xE0)], gap=80, overlap=100)
    ch.chart.plots[0].data_labels.font.color.rgb = WHITE
    ch.chart.plots[0].data_labels.font.bold = True
    rows = [["Cenário", "Pessimista", "Base", "Otimista", "Plano Cia.", "Plano cai"],
            ["Peso"] + [br(rc.cell(76, c).value, 0, pct=True) for c in (5, 6, 7, 8)] + [br(rc.cell(76, 4).value, 0, pct=True)],
            ["Recovery total"] + [br(rc.cell(77, c).value, 1, pct=True) for c in (5, 6, 7, 8)] + [br(rc.cell(77, 4).value, 1, pct=True)],
            ["  Títulos RSA"] + [br(rc.cell(78, c).value, 1, pct=True) for c in (5, 6, 7, 8)] + ["–"],
            ["  Equity Raízen S.A."] + [br(rc.cell(79, c).value, 1, pct=True) for c in (5, 6, 7, 8)] + ["–"],
            ["  Títulos RESA"] + [br(rc.cell(80, c).value, 1, pct=True) for c in (5, 6, 7, 8)] + ["–"],
            ["Preço RESA (% da face)"] + [br(rc.cell(82, c).value, 0, pct=True) for c in (5, 6, 7, 8)] + ["–"],
            ["Recovery ponderado", "", br(rec(85), 1, pct=True), "", "", ""]]
    dk.table(s, rows, 6.0, 1.6, [2.3, 0.9, 0.9, 0.9, 0.95, 0.85], rowh=0.34, size=10, styles=["h", "g", "t", "n", "n", "n", "n", "t"],
             hl={(7, 2): "DCEBF7"})
    dk.text(s, "Pessimista: R$ 150/m³ e 5,0x; Otimista: R$ 240/m³ e 6,5x; Plano Cia.: trajetória do blowout; Plano cai: recovery provisório de 35%.",
            6.0, 4.55, 6.8, 0.5, 9.5, GREY)
    sens = [[rc.cell(r, c).value for c in range(5, 10)] for r in range(91, 97)]
    rows = [["Margem \\ EV/EBITDA", "5,0x", "5,5x", "6,0x", "6,5x", "7,0x"]] + \
           [[f"R$ {m}/m³"] + [br(v, 0, pct=True) for v in row] for m, row in zip((150, 180, 210, 240, 270, 300), sens)]
    dk.table(s, rows[:5], 6.0, 5.1, [1.6, 0.9, 0.9, 0.9, 0.9, 0.9], rowh=0.28, size=9.5, hl={(3, 3): "DCEBF7"})

    # ------------------------------------------------------------------ 16. cenário I e II
    s = dk.prep(next(it), "Aquisição de debêntures | Cenários I e II",
                "RAIZ13 a 57,3% do crédito: TIR de 28% até o vencimento (Cenário I) e de 32% vendendo em mar/29 (Cenário II), no caso-base",
                "Fonte | Modelo de precificação Opção A v1 (padrão CRI Itaú), recalculado. Crédito por título = PU PAR atual (aproximação).")
    rows = [["Preço de compra (% do crédito)", "50,0%", "55,0%", "57,3%", "60,0%", "65,0%"]]
    for name in ("Pessimista", "Base", "Otimista", "Plano Cia."):
        rows.append([f"{name} | Cenário II (saída mar/29)"] + [br(scen(name, p)["tir"], 1, pct=True) for p in (0.5, 0.55, 0.5733, 0.6, 0.65)])
    rows.append(["Base | Cenário I (até o vencimento)"] + [br(scen("Base", p)["hold"], 1, pct=True) for p in (0.5, 0.55, 0.5733, 0.6, 0.65)])
    rows.append(["TIR ponderada (com 5% de plano cai)"] + [br(w_irr[p], 1, pct=True) for p in (0.5, 0.55, 0.5733, 0.6, 0.65)])
    dk.table(s, rows, 0.53, 1.6, [3.9, 1.1, 1.1, 1.1, 1.1, 1.1], rowh=0.36, size=10.5, styles=["h", "n", "b", "n", "n", "b", "t"],
             hl={(2, 3): "DCEBF7", (6, 1): "DCEBF7"})
    for i, (v, l) in enumerate([(br(b["moic"], 2, x=True), "MOIC base (saída mar/29)"), ("CDI + " + br(P["G100"].value, 1, pct=True), "Spread base sobre CDI"),
                                (br(P["G98"].value, 1) + " ano", "Duration base"), (br(P["D58"].value, 0, pct=True), "Saída implícita (% do crédito)")]):
        dk.kpi(s, 0.53 + i * 2.2, 4.5, 2.05, v, l, h=0.9, vsize=16)
    dk.card(s, 9.45, 4.5, 3.35, 2.3, "Mecânica", [
        "4 séries de títulos e units, mês a mês; RSA a CDI + 2,75%, RESA a IPCA + 9% (incentivadas) com PIK.",
        "Saída: RSA no par; RESA ao retorno do comprador (39%).",
    ], size=9.5)
    dk.text(s, "Sensibilidade-chave: preço por ação. A R$ 0,25 (emissão), a TIR até o vencimento sobe para 42,9%; a R$ 0,117 (equity Vision), 28,3%.",
            0.53, 5.65, 8.7, 0.6, 10.5, NAVY, bold=True)

    # ------------------------------------------------------------------ 17. riscos
    s = dk.prep(next(it), "Riscos e mitigantes",
                "Os riscos dominantes são de refinanciamento e de valor do equity, não de cumprimento do plano",
                "Fontes | Financial model v1; Plano de RE e anexos.")
    rows = [["Risco", "Impacto", "Mitigante / monitoramento"],
            ["Normalização mais rápida da margem da Distribuição", "R$ 150/m³ a 5,0x: recovery de 51%", "Preço-teto com cauda ponderada; margem trimestral por m³"],
            ["Refinanciamento de 2032-34 (RSA) e 2033-35 (RESA)", "RSA: ~R$ 23 bi; RESA: R$ 20 bi não pagos no base", "Cash sweep e dividendos travados; saída antes dos vencimentos"],
            ["Divisão do caixa na segregação (Exhibit 5.4 não define)", "Cada R$ 1 bi move ~1,3 p.p. de recovery", "Comitê de transição dos credores; acompanhar plano de segregação"],
            ["Valor do equity (lock-up de 12 meses, múltiplo)", "DCF não sustenta equity; preço por ação muda a TIR em ±15 p.p.", "Processo competitivo por investidor na Raízen Combustíveis"],
            ["PIK e queima de caixa da Energia", "RESA a 20-37% da face", "Sweep de 75% da venda de usinas ao par; venda da Energia"],
            ["Não fechamento até 31/03/2027", "Status quo ante; recovery provisório de 35%", "Transação tributária já cumprida; restam condições societárias"],
            ["Crédito por título (Anexo D × PU PAR)", "Preço efetivo por R$ de crédito pode ser maior", "Obter quantidade em circulação antes da compra"]]
    dk.table(s, rows, 0.53, 1.6, [4.3, 3.9, 4.1], rowh=0.6, size=10, aligns=[PP_ALIGN.LEFT] * 3)

    # ------------------------------------------------------------------ 18. recomendação
    s = dk.prep(next(it), "Recomendação",
                "Comprar até ~55% do crédito, priorizando papéis incentivados mais baratos; tamanho limitado pela cauda de refinanciamento",
                "Fontes | Modelos Vision (financial model v1 e precificação Opção A v1).")
    for i, (v, l) in enumerate([("~55%", "Preço-teto (% do crédito)"), ("RAIZ23 · RESA15", "Papéis preferidos"),
                                ("Opção A", "Eleição"), ("~20% / ~32%", "TIR ponderada / base a 57%")]):
        dk.kpi(s, 0.53 + i * 3.1, 1.55, 2.9, v, l, vsize=18)
    dk.card(s, 0.53, 2.75, 6.05, 3.95, "O que precisa ser verdade", [
        "Margem da Distribuição ≥ R$ 180/m³ no médio prazo (recovery ≥ 64% a 6,0x).",
        "Closing até 31/03/2027 e segregação sem drenar caixa da Raízen S.A.",
        "Mercado de dívida aberto para refinanciar a Distribuição a ~3x de alavancagem em 2032-34.",
        "Equity da Raízen S.A. negociado acima de R$ 0,10 por ação após o lock-up.",
    ], size=10.5, head_fill=NAVY)
    dk.card(s, 6.78, 2.75, 6.0, 3.95, "Gatilhos de monitoramento", [
        "Margem EBITDA por m³ trimestral (3T e 4T26/27).",
        "Crédito dos títulos, pré-pagamento da RESA e closing.",
        "Plano de segregação: divisão do caixa e da dívida não sujeita.",
        "Processo competitivo por investidor na Raízen Combustíveis; venda de usinas.",
        "Preços no secundário dos títulos novos e das units após o closing.",
    ], size=10.5, head_fill=NAVY)

    # ------------------------------------------------------------------ 19. próximos passos
    s = dk.prep(next(it), "Próximos passos",
                "Itens para fechar antes da execução",
                "Fonte | Pendências registradas nos modelos (abas de premissas e notas).")
    steps = [("1", "Quantidade em circulação por papel", "Converter o Anexo D em crédito por título e refazer o preço por R$ de crédito (aba Papéis)."),
             ("2", "Cenário 'plano cai'", "Substituir o recovery provisório de 35% pela cascata de liquidação/RJ por entidade."),
             ("3", "WACC com comparáveis", "Preencher betas, market cap e dívida de Vibra, Ultrapar, Cosan, São Martinho e Jalles."),
             ("4", "Projeção da Energia", "Separar a Argentina do EBITDA do plano e modelar a venda de usinas (sweep de 75%)."),
             ("5", "Curvas de mercado", "Atualizar DI futuro, ETTJ e T-Bond (template de ago-out/26)."),
             ("6", "Opções B e C", "Incluir no modelo de precificação para lotes pequenos (Opção C).")]
    for i, (n, h, t) in enumerate(steps):
        col, row = i % 2, i // 2
        x, y = 0.53 + col * 6.2, 1.6 + row * 1.7
        dk.box(s, x, y, 6.0, 1.5, LIGHT)
        c = dk.box(s, x + 0.2, y + 0.25, 0.55, 0.55, NAVY)
        dk.text(s, n, x + 0.2, y + 0.37, 0.55, 0.3, 14, WHITE, bold=True, align=PP_ALIGN.CENTER)
        dk.text(s, h, x + 0.95, y + 0.22, 4.9, 0.3, 12, NAVY, bold=True)
        dk.text(s, t, x + 0.95, y + 0.6, 4.9, 0.8, 10.5, TXT)

    # ------------------------------------------------------------------ apêndice
    dk.n += 1  # divisor do apêndice
    # ------------------------------------------------------------------ 20. (conteúdo) termos do plano / governança -> já cobertos; slide extra de fluxos FY27
    s = dk.prep(next(it), "Safra 26/27 e balanço de abertura",
                "O caixa da safra 26/27 (R$ 18,1 bi) e a divisão entre as companhias definem a dívida líquida da Raízen S.A. no closing",
                "Fontes | Blowout out/26 (fluxo 26/27 ex-Argentina); financial model v1 (aba DCF, balanço de abertura).")
    rows = [["Fluxo da safra 26/27 (R$ bi)", "Valor"], ["EBITDA ajustado", "13,1"], ["Capital de giro, OA/OL e impostos", "(6,1)"],
            ["Fluxo de caixa operacional", "7,0"], ["Capex", "(5,9)"], ["Desinvestimentos (Argentina, Caarapó)", "6,2"],
            ["Fluxo de caixa livre para a firma", "7,3"], ["ACCs, FINEM e derivativos", "(4,0)"], ["Transação tributária", "(2,5)"],
            ["Aporte Shell", "3,5"], ["Receita financeira e outros", "1,2"], ["Caixa final", "18,1"]]
    dk.table(s, rows, 0.53, 1.6, [4.2, 1.3], rowh=0.33, size=10.5, styles=["h", "n", "n", "b", "n", "n", "t", "n", "n", "n", "n", "t"])
    rows = [["Closing (R$ bi)", "Raízen S.A.", "Raízen Energia"],
            ["Títulos novos (face)", br(fy(91, 2027) / 1000, 1), br(fy(113, 2027) / 1000, 1)],
            ["Dívida não sujeita", br(fy(92, 2027) / 1000, 1), br(fy(114, 2027) / 1000, 1)],
            ["Caixa", br(fy(94, 2027) / 1000, 1), br(fy(116, 2027) / 1000, 1)],
            ["Dívida líquida", br((fy(91, 2027) + fy(92, 2027) - fy(94, 2027)) / 1000, 1), br((fy(113, 2027) + fy(114, 2027) - fy(116, 2027)) / 1000, 1)]]
    dk.table(s, rows, 6.4, 1.6, [2.8, 1.6, 1.6], rowh=0.36, size=10.5, styles=["h", "n", "n", "n", "t"])
    dk.text(s, [[("Premissa: ", {"bold": True}), ("a Energia fica com o caixa do plano da companhia (R$ 9,4 bi, inclui a Argentina) e paga o pré-pagamento de R$ 3 bi da RESA; "
                                                  "o excedente da margem de pico fica na Raízen S.A. Cada R$ 1 bi a menos na Raízen S.A. reduz o recovery em ~1,3 p.p.", {})]],
            6.4, 3.65, 6.4, 1.2, 10.5, TXT)

    s = dk.prep(next(it), "Balanço patrimonial consolidado",
                "Histórico CVM (R$ milhões)", "Fonte | CVM, DFP/ITR consolidados da Raízen S.A.")
    bp = openpyxl.load_workbook(fin, data_only=True)["BP"]
    labels = [r for r in range(6, bp.max_row + 1) if bp.cell(r, 2).value]
    rows = [["R$ milhões", "mar/23", "mar/24", "mar/25", "mar/26", "set/26"]]
    keep = ["Total do ativo", "Caixa e equivalentes de caixa", "Contas a receber", "Estoques", "Ativos biológicos", "Tributos a recuperar (CP)",
            "Tributos a recuperar (LP)", "IR/CS diferido ativo", "Imobilizado", "Intangível", "Fornecedores (inclui convênios / risco sacado)",
            "Empréstimos e financiamentos (CP)", "Empréstimos e financiamentos (LP)", "Outras obrigações (CP)", "Patrimônio líquido consolidado"]
    st = ["h"]
    for r in labels:
        lab = bp.cell(r, 2).value
        if lab in keep:
            rows.append([lab] + [br(bp.cell(r, c).value, 0) for c in range(3, 8)])
            st.append("t" if lab in ("Total do ativo", "Patrimônio líquido consolidado") else "n")
    dk.table(s, rows, 0.53, 1.5, [4.6, 1.3, 1.3, 1.3, 1.3, 1.3], rowh=0.33, size=10, styles=st)

    s = dk.prep(next(it), "Referência de mercado | Polo Capital",
                "Comparação com o que o mercado pratica; nenhum número do modelo vem da carta", "Fontes | Financial model v1. Referência de mercado: carta Polo Capital (nov/26).")
    rows = [["Componente", "Ref. Polo", "Vision", "Por que difere"],
            ["Títulos RSA", "43,0%", br(rec(60), 1, pct=True), "Face com juros desde o pedido; teto no par (resgatável sem prêmio)"],
            ["Equity Raízen S.A.", "23,7%", br(rec(61), 1, pct=True), "Dívida líquida de R$ 21,4 bi no closing × R$ 19,3 bi no fim de 2027"],
            ["Títulos RESA", "8,3%", br(rec(62), 1, pct=True), "Pré-pagamento ao par + PIK; inadimplência no vencimento no caso-base"],
            ["Equity Raízen Energia", "0,0%", "0,0%", "Conservador nas duas análises"],
            ["Total", "75,0%", br(rec(64), 1, pct=True), "Réplica da Polo no modelo: 75,1%"]]
    dk.table(s, rows, 0.53, 1.6, [2.6, 1.0, 1.0, 7.6], rowh=0.45, size=10.5, styles=["h", "n", "n", "n", "n", "t"],
             aligns=[PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.LEFT])

    s = dk.prep(next(it), "Metodologia e fontes",
                "Roteiro de análise Vision aplicado (E0-E10)", "Fonte | Repositório Análise de Crédito: docs/02_roteiro_analise.md e cases/raizen.")
    dk.bullets(s, [
        "Financial model v1 (padrão Oncoclínicas/Alliança): histórico CVM 2023A-2026A, safra 26/27 e closing pro forma, projeção 2028E-2035E por entidade com cascata dos títulos, cash sweep, PIK e refinanciamento.",
        "Recovery: títulos pelo valor presente dos fluxos projetados às taxas exigidas (RSA: CDI + 2%; RESA: 39% a.a.), teto no par; equity pelo múltiplo de 6,0x com DCF de conferência.",
        "Precificação Opção A v1 (padrão CRI Itaú): fluxo mensal por série, saída pelo retorno do comprador e retorno até o vencimento.",
        "Documentos: Plano de RE e anexos (05/06/2026), sentença (30/07/2026), blowout (mai/26 e out/26), RI 2T26/27, fatos relevantes (CVM), ANBIMA, BCB. Cartas de gestoras (ex.: Polo Capital) só como referência de mercado, nunca como fonte.",
    ], 0.53, 1.6, 12.2, 4.5, 12)
    prs.save(out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=TEMPLATE)
    ap.add_argument("--fin", required=True)
    ap.add_argument("--px", required=True)
    ap.add_argument("--scen", default=os.path.join(HERE, "precificacao_cenarios.json"))
    ap.add_argument("--out", default=os.path.join(HERE, "VisionBrazil_Raizen_v1.pptx"))
    a = ap.parse_args()
    if not SKILL:
        raise SystemExit("Defina PPTX_SKILL com o diretório do skill pptx (scripts add_slide.py e clean.py).")
    print("ok", build(a.template, a.fin, a.px, a.scen, a.out))
