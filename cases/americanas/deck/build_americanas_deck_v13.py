"""Deck v13 da Americanas: parte do v12 editado pelo usuário (VisionBrazil_Americanas_v12_usuario.pptx) e insere, depois do slide 17
(Cenário de Saída | Taxa de Venda e Haircut), um slide com a linha do tempo da precificação no default e as principais premissas.
Valores da precificação v13 (cópia recalculada). Corrige o título do slide 8 ('Fepois' → 'Depois') e renumera as páginas.

Uso:
    PPTX_SKILL=<dir do skill pptx> python3 build_americanas_deck_v13.py --calc <precificação v13 recalculada> [--src v12_usuario.pptx] [--out v13.pptx]
"""
import argparse
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

import openpyxl
from pptx import Presentation
from pptx.enum.text import PP_ALIGN

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_americanas_deck as base  # noqa: E402
import build_americanas_deck_v10 as v10  # noqa: E402

Deck, NAVY, GREY = v10.Deck, v10.NAVY, base.GREY
L, C = PP_ALIGN.LEFT, PP_ALIGN.CENTER
n, p = v10.n, v10.p
SRC = os.path.join(HERE, "VisionBrazil_Americanas_v12_usuario.pptx")
OUT = os.path.join(HERE, "VisionBrazil_Americanas_v13.pptx")
AFTER = "Cenário de Saída | Taxa de Venda e Haircut"


def mo(v):
    return f"{v:.2f}x".replace(".", ",")


def calc(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for s in ("AMERE2", "AMERF2"):
        ws = wb[f"Model {s}"]
        g = lambda a: ws[a].value
        flows = [(ws.cell(3, c).value, ws.cell(29, c).value) for c in range(9, 75) if ws.cell(29, c).value]
        out[s] = {k: g(a) for k, a in dict(pu="D23", px="D43", preco="D35", cred="D52", saida="D61", dflt="D47", rees="D50",
                                               venc="D15", hc="D48", pct="D56", dur="D57", taxa="D58", cdi="D62", inf="D65",
                                               cup="D64", cup_ipca="D66", pxn="D59", rec="D60", tir="J45", moic="J46", teto="J49",
                                               hurdle="D51", meses="D49", aq="D34").items()}
        out[s]["flows"] = flows
    return out


def slide_timeline(dk, s, P):
    E, F = P["AMERE2"], P["AMERF2"]
    cup = [(d, e, f) for (d, e), (_, f) in zip(E["flows"], F["flows"]) if d < E["dflt"]]
    assert len(cup) == 2 and abs(E["flows"][-1][1] - E["saida"]) < 1e-6
    fim = E["rees"].replace(year=E["rees"].year + int(E["dur"]))
    dk.prep(s, "Precificação | Linha do Tempo e Premissas",
            f"Compra em dez/26, dois cupons até o default em jul/27 e venda da dívida reestruturada em jul/29: TIR de {p(E['tir'])} a.a. "
            f"e MOIC de {mo(E['moic'])} a {p(E['preco'], 0)} do PU PAR",
            "Fonte | Precificação v13 (abas Model e Resumo). Cupons pelas datas da agenda (SND/B3), com CDI da curva DI × pré; no default, o cupom de jul/27 "
            "não é pago e o crédito (principal + juros) vira dívida nova. AMERE2 e AMERF2 têm a mesma TIR no default.")
    steps = [("Aquisição", "03/12/2026"), ("1º cupom", "26/01/2027"), ("2º cupom", "26/04/2027"), ("Default", "26/07/2027"),
             ("Vencimento original AMERE2", "26/07/2028"), ("Reestruturação e venda", "26/07/2029"), ("Vencimento da dívida nova", f"26/07/{fim.year}")]
    x0, w = 0.95, 11.4
    base.otl(dk, s, steps, x0, 2.05, w, ["now", "f", "f", "f", "f", "f", "f"])
    st = w / (len(steps) - 1)
    base.bracket(s, x0, x0 + 3 * st, 1.72, "Fluxo até o default: 2 cupons de 128% do CDI")
    base.bracket(s, x0 + 3 * st, x0 + 5 * st, 1.72, f"{E['meses']} meses sem fluxo até a reestruturação")
    base.bracket(s, x0 + 5 * st, x0 + 6 * st, 1.72, "Dívida nova vendida a IPCA + 30%")

    # fluxo por debênture no default
    y = 3.55
    dk.text(s, "Fluxo por debênture no cenário de default (R$)", 0.53, y, 6.2, 0.3, 12, NAVY, bold=True)
    m2 = lambda v: n(v, 2)
    rows = [["Data", "Evento", "AMERE2", "AMERF2"],
            ["03/12/2026", f"Aquisição a {p(E['preco'], 0)} do PU PAR", m2(-E["px"]), m2(-F["px"])],
            ["26/01/2027", "Cupom (128% do CDI)", m2(cup[0][1]), m2(cup[0][2])],
            ["26/04/2027", "Cupom (128% do CDI)", m2(cup[1][1]), m2(cup[1][2])],
            ["26/07/2027", "Default: crédito (principal + juros) vira dívida nova", f"({m2(E['cred'])})", f"({m2(F['cred'])})"],
            ["26/07/2029", f"Venda da dívida nova a {p(E['rec'])} do crédito", m2(E["saida"]), m2(F["saida"])],
            ["", "Total recebido | MOIC", f"{m2(cup[0][1] + cup[1][1] + E['saida'])} | {mo(E['moic'])}",
             f"{m2(cup[0][2] + cup[1][2] + F['saida'])} | {mo(F['moic'])}"],
            ["", "TIR no default", p(E["tir"]), p(F["tir"])]]
    dk.table(s, rows, 0.53, y + 0.36, [0.95, 3.15, 1.05, 1.05], rowh=0.33, size=9.5,
             styles=["h", "n", "n", "n", "g", "n", "t", "b"], aligns=[C, L, C, C])

    # premissas
    x = 7.05
    dk.text(s, "Principais premissas", x, y, 5.8, 0.3, 12, NAVY, bold=True)
    rows2 = [["Premissa", "Caso base", "Sensibilidade"],
             ["Preço de entrada", f"{p(E['preco'], 0)} do PU PAR", "10% a 40%"],
             ["Default", "jul/27 (após o cupom de abr/27)", "–"],
             ["Prazo até reestruturar e vender", f"{E['meses']} meses", "–"],
             ["Haircut de face", p(E["hc"], 0), "10%, 20% e 30%"],
             ["Dívida nova", f"128% do CDI, {E['dur']:.0f} anos, bullet", "–"],
             ["CDI | inflação fwd (jul/29-34)", f"{p(E['cdi'])} | {p(E['inf'])}", "ETTJ ANBIMA"],
             ["Taxa de venda da dívida nova", f"IPCA + {p(E['taxa'], 0)}", "IPCA + 20% a 40%"],
             ["Preço da dívida nova", f"{p(E['pxn'])} da face", "–"],
             ["TIR-alvo | preço-teto", f"{p(E['hurdle'], 0)} a.a. | {p(E['teto'])} do PU PAR", "15% a 30% a.a."]]
    dk.table(s, rows2, x, y + 0.36, [2.15, 2.25, 1.4], rowh=0.29, size=9, aligns=[L, C, C], hl={(9, 1): "DCEBF7"})


def build(src, calc_path, out):
    P = calc(calc_path)
    skill = os.environ.get("PPTX_SKILL")
    if not skill:
        raise SystemExit("defina PPTX_SKILL com o diretório do skill pptx (scripts/add_slide.py)")
    work = tempfile.mkdtemp()
    un = os.path.join(work, "un")
    zipfile.ZipFile(src).extractall(un)
    prs0 = Presentation(src)
    order = v10.slide_order(un)
    idx = [i for i, s in enumerate(prs0.slides) if any(sh.has_text_frame and sh.text_frame.text.startswith("Cenário de Saída | ")
                                                        and "Haircut" in sh.text_frame.text and "Venda" in sh.text_frame.text for sh in s.shapes)]
    assert len(idx) == 1, idx
    tgt = order[idx[0]]
    r = subprocess.run([sys.executable, os.path.join(skill, "scripts", "add_slide.py"), un, tgt, "--after", tgt],
                       capture_output=True, text=True, check=True)
    made = [w_ for w_ in r.stdout.split() if w_.startswith("ppt/slides/slide")][0].split("/")[-1]
    order = v10.slide_order(un)
    struct = os.path.join(work, "struct.pptx")
    with zipfile.ZipFile(struct, "w", zipfile.ZIP_DEFLATED) as z:
        for root, _, files in os.walk(un):
            for fn in files:
                full = os.path.join(root, fn)
                z.write(full, os.path.relpath(full, un))
    prs = Presentation(struct)
    parts = dict(zip(order, prs.slides))
    s = parts[made]
    v10.clear(s)
    dk = Deck(prs)
    slide_timeline(dk, s, P)
    for sl in prs.slides:                                  # erro de digitação no título do slide de passivo
        for sh in sl.shapes:
            if sh.name == "CaixaDeTexto 3":
                for para in sh.text_frame.paragraphs:
                    for run in para.runs:
                        if "Fepois" in run.text:
                            run.text = run.text.replace("Fepois", "Depois")
    for i, sl in enumerate(prs.slides, start=1):
        for sh in sl.shapes:
            if sh.name == "Slide Number Placeholder 5":
                v10.set_text(sh, str(i))
    prs.save(out)
    shutil.rmtree(work, ignore_errors=True)
    print("ok", out, "| novo:", made, "após", tgt)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default=SRC)
    ap.add_argument("--calc", required=True)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    build(a.src, a.calc, a.out)
