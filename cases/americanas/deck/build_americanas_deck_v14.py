"""Deck v14 da Americanas: deck v13 (a partir do v12 editado pelo usuário) com a TIR-alvo em IPCA + 20% a.a. (precificação v14).

Atualiza os preços-teto e rótulos dos slides 16 (cenários de haircut), 17 (preço-teto por taxa de venda × haircut e por TIR-alvo),
18 (premissas) e 19 (subtítulo e títulos das grades), e as fontes para a precificação v14.

Uso:
    PPTX_SKILL=<dir do skill pptx> python3 build_americanas_deck_v14.py --calc <precificação v14 recalculada> [--src v12_usuario.pptx] [--out v14.pptx]
"""
import argparse
import os
import re
import shutil
import sys
import tempfile

import openpyxl
from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_americanas_deck_v10 as v10  # noqa: E402
import build_americanas_deck_v13 as v13  # noqa: E402

p = v10.p
set_text, set_cell = v10.set_text, v10.set_text_cell
OUT = os.path.join(HERE, "VisionBrazil_Americanas_v14.pptx")


def model(path):
    ws = openpyxl.load_workbook(path, data_only=True)["Model AMERE2"]
    v = lambda r, c: ws.cell(r, c).value
    return {
        "alvo": v(51, 4), "alvo_nom": v(69, 4), "teto": v(49, 10),
        "hc": [v(80, c) for c in range(27, 31)], "tx": [v(r, 26) for r in range(81, 86)],
        "teto_grid": [[v(r, c) for c in range(27, 31)] for r in range(81, 86)],       # taxa × haircut
        "hu": [v(r, 26) for r in range(90, 94)], "teto_hu": [[v(r, c) for c in range(27, 31)] for r in range(90, 94)],
    }


def shape(s, name):
    return [sh for sh in s.shapes if sh.name == name][0]


def by_title(prs, start):
    out = [s for s in prs.slides if any(sh.name == "CaixaDeTexto 3" and sh.text_frame.text.startswith(start) for sh in s.shapes)]
    assert len(out) == 1, start
    return out[0]


def fonte(s, old, new, extra=None):
    tb = shape(s, "TextBox 72")
    txt = tb.text_frame.text.replace("Precificação v12", "Precificação v14").replace("Precificação v13", "Precificação v14")
    if old:
        assert old in txt, old
        txt = txt.replace(old, new)
    set_text(tb, txt)


def ipca(t):
    return f"IPCA + {round(t * 100):.0f}%"


def update(prs, M):
    tx, hc, g = M["tx"], M["hc"], M["teto_grid"]
    i30 = tx.index(0.30)
    nom = p(M["alvo_nom"])
    alvo = ipca(M["alvo"])
    # slide 16: cenários de haircut
    s = by_title(prs, "Cenário de Saída | Reestruturação")
    t = shape(s, "Table 77").table
    assert t.cell(0, 4).text.startswith("Preço-teto")
    set_cell(t.cell(0, 4), f"Preço-teto p/ {alvo}")
    for i in range(1, len(t.rows)):
        h = float(t.cell(i, 0).text.strip("%")) / 100
        set_cell(t.cell(i, 4), p(g[i30][hc.index(h)]))
    fonte(s, None, None)
    # slide 17: preço-teto
    s = by_title(prs, "Cenário de Saída | Taxa")
    set_text(shape(s, "TextBox 77"), f"Preço-teto para TIR de {alvo} a.a. no default (% do PU PAR)")
    t = shape(s, "Table 78").table
    for i in range(1, len(t.rows)):
        h = float(t.cell(i, 0).text.strip("%")) / 100
        for j in range(1, len(t.columns)):
            tt = float(re.search(r"(\d+)%", t.cell(0, j).text).group(1)) / 100
            set_cell(t.cell(i, j), p(g[tx.index(tt)][hc.index(h)]))
    set_text(shape(s, "TextBox 79"), "Preço-teto por TIR-alvo no default (% do PU PAR) | venda a IPCA + 30%")
    t = shape(s, "Table 80").table
    set_cell(t.cell(0, 0), "TIR-alvo \\ haircut")
    for i, (hu, row) in enumerate(zip(M["hu"], M["teto_hu"]), start=1):
        set_cell(t.cell(i, 0), ipca(hu))
        for j in range(1, len(t.columns)):
            h = float(t.cell(0, j).text.strip("%")) / 100
            set_cell(t.cell(i, j), p(row[hc.index(h)]))
    fonte(s, "igual à TIR-alvo.", f"igual à TIR-alvo de {alvo} a.a. ({nom} nominais pela inflação implícita até jul/29).")
    # slide 18: premissas
    s = by_title(prs, "Precificação | Linha do Tempo")
    t = shape(s, "Table 111").table
    r = [i for i in range(len(t.rows)) if t.cell(i, 0).text.startswith("TIR-alvo")][0]
    set_cell(t.cell(r, 1), f"{alvo} a.a. | {p(M['teto'])} do PU PAR")
    set_cell(t.cell(r, 2), f"{ipca(M['hu'][0])} a {round(M['hu'][-1] * 100):.0f}%")
    fonte(s, None, None)
    # slide 19: preço de entrada
    s = by_title(prs, "Preço de entrada")
    set_text(shape(s, "TextBox 71"),
             f"Venda a IPCA + 30%: para {alvo} a.a. no default, preço de até {p(g[i30][0], 0)} do PU PAR sem haircut e "
             f"{p(g[i30][-1], 0)} com haircut de 30%; a 40%, TIR de 13% a −1%")
    for sh in s.shapes:
        if sh.has_text_frame and "preço-teto a IPCA + 30%:" in sh.text_frame.text:
            h = float(re.search(r"haircut de (\d+)%", sh.text_frame.text).group(1)) / 100
            set_text(sh, re.sub(r"preço-teto a IPCA \+ 30%: [\d,]+%", f"preço-teto a IPCA + 30%: {p(g[i30][hc.index(h)])}", sh.text_frame.text))
    fonte(s, "Verde: TIR ≥ 20% a.a.; azul: caso base (40% do PU PAR, IPCA + 30%).",
          f"Preço-teto para TIR-alvo de {alvo} a.a. ({nom} nominais).")


def build(src, calc_path, out):
    work = tempfile.mkdtemp()
    tmp = os.path.join(work, "v13.pptx")
    v13.build(src, calc_path, tmp)
    prs = Presentation(tmp)
    update(prs, model(calc_path))
    prs.save(out)
    shutil.rmtree(work, ignore_errors=True)
    print("ok", out)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default=v13.SRC)
    ap.add_argument("--calc", required=True)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    build(a.src, a.calc, a.out)
