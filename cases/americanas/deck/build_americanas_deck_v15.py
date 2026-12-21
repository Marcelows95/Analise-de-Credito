"""Deck v15 da Americanas: deck v14 + dois slides de aquisição no formato exato da Oncoclínicas (deck v6, slides 19 e 20).

- Cenário I: compra a D35 do PU PAR e carrega a dívida reestruturada até o vencimento (gráfico de bolhas da TIR por preço,
  com a TIR em IPCA + nas bolhas até o caso base).
- Cenário II: compra a D35 e venda no secundário. Sensibilidade da TIR e do PU de saída implícito por taxa de saída (IPCA +)
  × data de saída, com o caso base (jul/29, IPCA + 20%) destacado na mesma posição da Oncoclínicas.
Os slides são copiados do deck da Oncoclínicas (referencias/privado/templates, fora do git): mesmo layout, caixas, gráfico e
tabelas; só textos e números mudam. Números da precificação v15 (abas Model, linhas 107+), recalculada.

Uso:
    python3 build_americanas_deck_v15.py --calc <precificação v15 recalculada> [--src v14.pptx] [--onco onco_v6.pptx] [--out v15.pptx]
"""
import argparse
import copy
import os

import openpyxl
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml import parse_xml

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
SRC = os.path.join(HERE, "VisionBrazil_Americanas_v14.pptx")
ONCO = os.path.join(ROOT, "referencias", "privado", "templates", "VisionBrazil_Oncoclinicas_v6.pptx")
OUT = os.path.join(HERE, "VisionBrazil_Americanas_v15.pptx")
NS = {"p": "http://schemas.openxmlformats.org/presentationml/2006/main",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
A, C, R = (f"{{{NS[k]}}}" for k in ("a", "c", "r"))
MES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]
IPCA_ATE = 0.40          # bolhas com a TIR em IPCA + até o caso base (como na Oncoclínicas)


def pct(v, d=1):
    return f"{v * 100:.{d}f}%".replace(".", ",")


def mes(d):
    return f"{MES[d.month - 1]}/{d.strftime('%y')}"


def model(path, sheet="Model AMERF2"):
    ws = openpyxl.load_workbook(path, data_only=True)[sheet]
    v = lambda r, c: ws.cell(r, c).value
    grid = lambda top: [[v(r, c) for c in range(9, 18)] for r in range(top + 2, top + 11)]
    return {
        "preco": v(35, 4), "saida": v(126, 4), "taxa": v(127, 4),
        "tir1": v(121, 4), "tir1_real": v(122, 4), "tir2": v(133, 4), "pu2": v(132, 4),
        "precos": [v(r, 8) for r in range(143, 163)],
        "tir_p": [v(r, 9) for r in range(143, 163)], "tir_p_real": [v(r, 15) for r in range(143, 163)],
        "datas": [v(166, c) for c in range(9, 18)], "taxas": [v(r, 8) for r in range(167, 176)],
        "tir_grid": grid(165), "pu_grid": grid(177),
    }


def onco_slide(onco, n):
    return onco.slides[n - 1]


def runs(sp):
    return sp.findall(f".//{A}r")


def by_name(tree, name):
    return [e for e in tree if e.find(f".//{{{NS['p']}}}cNvPr") is not None
            and e.find(f".//{{{NS['p']}}}cNvPr").get("name") == name][0]


def new_slide(prs, layout, src_slide, after):
    """Slide novo com a árvore de formas do slide da Oncoclínicas, inserido depois do slide `after` (1-based)."""
    s = prs.slides.add_slide(layout)
    tree = s.shapes._spTree
    for e in list(tree):
        tree.remove(e)
    for e in src_slide.shapes._spTree:
        tree.append(copy.deepcopy(e))
    lst = prs.slides._sldIdLst
    el = lst[-1]
    lst.remove(el)
    lst.insert(after, el)
    return s


def subtitle(tree, preco, parts):
    """parts: textos dos runs depois de 'Adquirindo os papéis a x% ' e 'PU PAR e '."""
    rr = runs(by_name(tree, "TextBox 8"))
    rr[0].find(f"{A}t").text = f"Adquirindo os papéis a {pct(preco)} "
    while len(rr) < 1 + len(parts):                      # run extra sem sublinhado (cópia de 'PU PAR e ')
        x = copy.deepcopy(rr[1])
        rr[-1].addnext(x)
        rr.append(x)
    for r, t in zip(rr[1:], parts):
        r.find(f"{A}t").text = t
    for r in rr[1 + len(parts):]:
        r.getparent().remove(r)


def title(tree, text):
    rr = runs(by_name(tree, "CaixaDeTexto 3"))
    rr[0].find(f"{A}t").text = text


def chart_xml(onco_chart, cats, vals, tops, base_idx, base_preco, ext_rid):
    cs = etree.fromstring(etree.tostring(onco_chart))
    ser = cs.find(f".//{C}ser")
    # pontos: só o caso base em destaque (mesma cor da Oncoclínicas)
    dpts = ser.findall(f"{C}dPt")
    base_dpt = [d for d in dpts if d.find(f"{C}idx").get("val") == "2"][0]
    for d in dpts:
        ser.remove(d)
    base_dpt.find(f"{C}idx").set("val", str(base_idx))
    ser.find(f"{C}marker").addnext(base_dpt)
    # rótulos: texto fixo (TIR em IPCA + em cima, TIR nominal embaixo), sem campos ligados a células
    dl = ser.find(f"{C}dLbls")
    for d in dl.findall(f"{C}dLbl"):
        dl.remove(d)
    for e in dl.findall(f"{C}extLst"):
        dl.remove(e)
    for i, (v, top) in enumerate(zip(vals, tops)):
        ps = ""
        if top:
            b = "1" if i == base_idx else "0"
            ps += f'<a:p><a:r><a:rPr lang="pt-BR" sz="800" b="{b}"/><a:t>{top}</a:t></a:r></a:p>'
        ps += f'<a:p><a:r><a:rPr lang="pt-BR"/><a:t>{pct(v, 0)}</a:t></a:r></a:p>'
        x = (f'<c:dLbl xmlns:c="{NS["c"]}" xmlns:a="{NS["a"]}"><c:idx val="{i}"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/>{ps}'
             f'</c:rich></c:tx><c:dLblPos val="ctr"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/>'
             f'<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl>')
        dl.insert(i, etree.fromstring(x))
    for e in ser.findall(f"{C}extLst"):
        ser.remove(e)
    # dados (planilha embutida do python-pptx: categorias em A, valores em B)
    for tag, ref, data, fmt in (("cat", "Sheet1!$A$2:$A$%d", cats, "0%"), ("val", "Sheet1!$B$2:$B$%d", vals, "0.0%")):
        nr = ser.find(f"{C}{tag}/{C}numRef")
        nr.find(f"{C}f").text = ref % (len(data) + 1)
        cache = nr.find(f"{C}numCache")
        for e in list(cache):
            cache.remove(e)
        etree.SubElement(cache, f"{C}formatCode").text = fmt
        etree.SubElement(cache, f"{C}ptCount").set("val", str(len(data)))
        for i, v in enumerate(data):
            pt = etree.SubElement(cache, f"{C}pt", idx=str(i))
            etree.SubElement(pt, f"{C}v").text = repr(float(v))
    cs.find(f".//{C}catAx//{A}t").text = f"Preço pago em % PAR (cenário base {pct(base_preco)})"
    ext = cs.find(f"{C}externalData")
    ext.set(f"{R}id", ext_rid)
    return cs


def slide_cenario1(prs, layout, onco, m, after):
    s = new_slide(prs, layout, onco_slide(onco, 19), after)
    tree = s.shapes._spTree
    title(tree, "Aquisição de Debêntures | Cenário I")
    subtitle(tree, m["preco"], ["PU PAR e ", "s", "egurando", " os papéis até o fim do vencimento",
                                " (dívida reestruturada, bullet em jul/34)"])
    gf_onco = by_name(tree, "Chart 6")
    off, ext = gf_onco.find(f".//{A}off"), [e for e in gf_onco.iter(f"{A}ext") if e.get("cx")][0]
    keep = [(p, t, v) for p, t, v in zip(m["precos"], m["tir_p"], m["tir_p_real"]) if p >= 0.099]   # 10% a 100%
    cats, vals = [k[0] for k in keep], [k[1] for k in keep]
    tops = [f"IPCA+ {pct(k[2])}" if k[0] <= IPCA_ATE + 1e-9 else None for k in keep]
    base_idx = min(range(len(cats)), key=lambda i: abs(cats[i] - m["preco"]))
    cd = CategoryChartData(number_format="0%")
    cd.categories = cats
    cd.add_series("TIR", vals, number_format="0.0%")
    gf = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, int(off.get("x")), int(off.get("y")),
                            int(ext.get("cx")), int(ext.get("cy")), cd)
    part = gf.chart_part
    rid = gf._element.xpath(".//c:chart/@r:id")[0]
    ext_rid = part._element.find(f"{C}externalData").get(f"{R}id")
    onco_part = onco_slide(onco, 19).shapes[[sh.name for sh in onco_slide(onco, 19).shapes].index("Chart 6")].chart_part
    part._element = parse_xml(etree.tostring(chart_xml(onco_part._element, cats, vals, tops, base_idx, m["preco"], ext_rid)))
    # o quadro do gráfico da Oncoclínicas (posição, nome) aponta para o gráfico novo
    gf_onco.find(f".//{C}chart").set(f"{R}id", rid)
    tree.remove(gf._element)
    return s


def fill_table(gf, header, corner, datas, taxas, grid):
    rows = gf.findall(f".//{A}tr")
    t = lambda tc: tc.find(f".//{A}t")
    t(rows[0].findall(f"{A}tc")[1]).text = header
    hdr = rows[2].findall(f"{A}tc")
    t(hdr[1]).text = corner
    for tc, d in zip(hdr[2:], datas):
        t(tc).text = mes(d)
    for tr, tx, line in zip(rows[3:], taxas, grid):
        tcs = tr.findall(f"{A}tc")
        t(tcs[1]).text = f"IPCA+ {pct(tx)}"
        for tc, v in zip(tcs[2:], line):
            t(tc).text = pct(v)


def slide_cenario2(prs, layout, onco, m, after):
    s = new_slide(prs, layout, onco_slide(onco, 20), after)
    tree = s.shapes._spTree
    title(tree, "Aquisição de Debêntures | Cenário II")
    subtitle(tree, m["preco"], ["PU PAR e ", "vendendo", " os papéis no mercado secundário",
                                f" (base: venda em {mes(m['saida'])} a IPCA+ {pct(m['taxa'])})"])
    fill_table(by_name(tree, "Table 12"), f"Sensibilidade de retorno (% a.a.) - Preço de compra em {pct(m['preco'])}",
               pct(m["tir2"]), m["datas"], m["taxas"], m["tir_grid"])
    fill_table(by_name(tree, "Table 14"), "Sensibilidade do PU de saída implícito (% PU)",
               pct(m["pu2"]), m["datas"], m["taxas"], m["pu_grid"])
    return s


def build(src, onco_path, calc, out):
    m = model(calc)
    prs, onco = Presentation(src), Presentation(onco_path)
    titles = [next((sh.text_frame.text for sh in s.shapes if sh.name == "CaixaDeTexto 3"), "") for s in prs.slides]
    after = [i for i, t in enumerate(titles, 1) if t.startswith("Preço de entrada")][0]
    layout = prs.slides[after - 1].slide_layout
    slide_cenario1(prs, layout, onco, m, after)
    slide_cenario2(prs, layout, onco, m, after + 1)
    for i, s in enumerate(prs.slides, 1):                 # números de página (texto fixo no template)
        for sh in s.shapes:
            if sh.name.startswith("Slide Number Placeholder") and sh.text_frame.text.strip().isdigit():
                rr = [r for p in sh.text_frame.paragraphs for r in p.runs]
                rr[0].text = str(i)
                for r in rr[1:]:
                    r.text = ""
    prs.save(out)
    print("ok", out, "| slides novos:", after + 1, after + 2)
    return m


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--calc", required=True)
    ap.add_argument("--src", default=SRC)
    ap.add_argument("--onco", default=ONCO)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    build(a.src, a.onco, a.calc, a.out)


if __name__ == "__main__":
    main()
