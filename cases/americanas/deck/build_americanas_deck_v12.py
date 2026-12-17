"""Deck v12 da Americanas: deck v11 + slide de geração de caixa trimestral (FCO e FCFF, 1T22 a 3T26) no bloco antes e depois da RJ;
o slide anual de geração de caixa (Momento atual) passa a usar a mesma definição (caixa operacional sem risco sacado).

Dados: dados/americanas_fco_fcff_trimestral.csv (gerado por dados/extrair_fco_fcff_trimestral.py a partir da DFC da CVM).

Uso:
    PPTX_SKILL=<dir do skill pptx> python3 build_americanas_deck_v12.py --calc <v12 recalculada, haircut 0>
        --cen <v12 haircut 10%> <20%> <30%> --adimp <preço 10%> ... <40%> [--src v5.pptx] [--out v12.pptx]
"""
import argparse
import csv
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_americanas_deck_v10 as v10  # noqa: E402
import build_americanas_deck_v11 as v11  # noqa: E402

Deck, NAVY, RED, GREEN, TXT = v10.Deck, v10.NAVY, v10.RED, v10.GREEN, v10.TXT
L, C = v11.L, v11.C
n = v10.n
OUT = os.path.join(HERE, "VisionBrazil_Americanas_v12.pptx")
FCF = os.path.join(v10.CASE, "dados", "americanas_fco_fcff_trimestral.csv")


def structure(src, work):
    """Como no v10, com um slide a mais no bloco antes e depois (sete cópias do slide 9: quatro após o 5, três após o 12)."""
    skill = os.environ.get("PPTX_SKILL")
    if not skill:
        raise SystemExit("defina PPTX_SKILL com o diretório do skill pptx (scripts/add_slide.py)")
    un = os.path.join(work, "un")
    zipfile.ZipFile(src).extractall(un)
    add = os.path.join(skill, "scripts", "add_slide.py")
    made = []
    for after in ("slide5.xml", None, None, None, "slide12.xml", None, None):
        tgt = after if after else made[-1]
        r = subprocess.run([sys.executable, add, un, "slide9.xml", "--after", tgt], capture_output=True, text=True, check=True)
        made.append([w for w in r.stdout.split() if w.startswith("ppt/slides/slide")][0].split("/")[-1])
    order = v10.slide_order(un)
    out = os.path.join(work, "struct.pptx")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for root, _, files in os.walk(un):
            for fn in files:
                full = os.path.join(root, fn)
                z.write(full, os.path.relpath(full, un))
    return out, made, order


def load_fcf():
    rows = list(csv.DictReader(open(FCF, encoding="utf-8")))
    for r in rows:
        for k in r:
            if k not in ("trimestre", "doc_ref"):
                r[k] = float(r[k])
    return rows


def bi(v):
    return n(v / 1000, 1).replace("(", "−").replace(")", "")


def slide_caixa(dk, s):
    Q = load_fcf()
    cats = [r["trimestre"] for r in Q]
    per = [("2022", "22"), ("2023", "23"), ("2024", "24"), ("2025", "25"), ("9M26", "26")]
    sm = lambda suf, k: sum(r[k] for r in Q if r["trimestre"].endswith(suf))
    ltm = sum(r["fcff"] for r in Q[-4:])
    dk.prep(s, "Antes e depois da RJ | geração de caixa",
            f"A companhia ainda não gera caixa: FCFF de R$ {bi(sm('26', 'fcff'))} bi no 9M26 e R$ {bi(ltm)} bi em 12 meses, contra caixa de "
            "R$ 0,45 bi; desde 2025, só o 4º trimestre (sazonal) tem FCFF positivo",
            "Fonte | CVM, DFC consolidada (ITR e DFP, versão mais recente; trimestre = acumulado − acumulado anterior; 1T-3T25 reapresentados no ITR 2026, "
            "4T25 = DFP 2025 − 9M25 original). FCO ex-risco sacado (dívida bancária). FCFF = FCO + juros pagos de dívida − capex − arrendamentos (principal).")

    def bars(title, key, y, h):
        vals = [round(r[key] / 1000, 1) + 0 for r in Q]
        gf = dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats, [(title, vals)], 0.53, y, 8.0, h, title=title, colors=[NAVY],
                      fmt='#,##0.0;-#,##0.0', legend=False, label_pos=XL_LABEL_POSITION.OUTSIDE_END, gap=45, size=8)
        ser = gf.chart.plots[0].series[0]
        for i, v in enumerate(vals):
            if v < 0:
                pt = ser.points[i]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = RED
        ser.invert_if_negative = False
        ax = gf.chart.category_axis
        ax.tick_labels.font.size = Pt(8)
        from pptx.enum.chart import XL_TICK_LABEL_POSITION
        ax.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        return gf

    bars("FCO ex-risco sacado por trimestre | R$ bilhões", "fco_ex_rs", 1.5, 2.75)
    bars("FCFF por trimestre | R$ bilhões", "fcff", 4.25, 2.75)

    x = 8.7
    dk.text(s, "Do FCO ao FCFF | R$ milhões", x, 1.5, 4.1, 0.3, 12, NAVY, bold=True)
    head = ["R$ milhões"] + [p for p, _ in per]
    lines = [("FCO reportado", "fco", 1), ("(−) Risco sacado", "rs_op", -1), ("FCO ex-risco sacado", "fco_ex_rs", 1),
             ("(+) Juros pagos de dívida", "jur_emp", -1), ("(−) Capex", "capex", 1), ("(−) Arrendamentos", "arr", 1),
             ("FCFF", "fcff", 1), ("Memo: juros de arrend. no FCO", "jur_arr", 1)]
    rows = [head]
    for lab, k, sg in lines:
        rows.append([lab] + [n(sg * sm(suf, k)) for _, suf in per])
    for _, suf in per:                                               # conferência da ponte
        assert abs(sm(suf, "fco_ex_rs") - sm(suf, "jur_emp") + sm(suf, "capex") + sm(suf, "arr") - sm(suf, "fcff")) < 1
    st = ["h", "n", "n", "b", "n", "n", "n", "t", "g"]
    dk.table(s, rows, x, 1.85, [1.6, 0.5, 0.5, 0.5, 0.5, 0.5], rowh=0.3, size=8, styles=st, aligns=[L] + [C] * 5)
    dk.card(s, x, 4.75, 4.1, 2.25, "Leitura", [
        "2022: FCFF de −R$ 7,8 bi, financiado com risco sacado e dívida",
        "2023-24: pagamentos do plano (fornecedores no 1T24, risco sacado no 3T24) e efeitos da RJ no capital de giro",
        "2025-26: FCO perto de zero; arrendamentos de ~R$ 0,8 bi/ano (principal + juros) e capex levam o FCFF ao negativo"], size=9)


def upd_caixa_anual(s):
    """Slide 'Momento atual | geração de caixa': caixa operacional sem risco sacado e FCFF na mesma definição do slide trimestral."""
    from pptx.chart.data import CategoryChartData
    Q = {r["trimestre"]: r for r in load_fcf()}
    cols = {"2022": ["1T22", "2T22", "3T22", "4T22"], "2023": ["1T23", "2T23", "3T23", "4T23"], "2024": ["1T24", "2T24", "3T24", "4T24"],
            "2025": ["1T25", "2T25", "3T25", "4T25"], "1T26": ["1T26"], "2T26": ["2T26"], "3T26": ["3T26"], "9M26": ["1T26", "2T26", "3T26"]}
    sm = lambda per, k: sum(Q[q][k] for q in cols[per])
    t = v11.by_name(s, "Table 73").table
    head = [c.text for c in t.rows[0].cells]
    labs = {t.cell(r, 0).text.strip(): r for r in range(len(t.rows))}
    chk = {"(+) Juros de dívida pagos": ("jur_emp", -1), "(−) Capex": ("capex", 1), "(−) Arrendamentos pagos (principal)": ("arr", 1)}
    for lab, (k, sg) in chk.items():                      # as demais linhas da ponte já batem com a série trimestral
        for j, per in enumerate(head[1:], start=1):
            assert t.cell(labs[lab], j).text == n(sg * sm(per, k)), (lab, per, t.cell(labs[lab], j).text, sg * sm(per, k))
    r_fco, r_ff = labs["Caixa operacional"], labs["FCFF"]
    v11.set_text_cell(t.cell(r_fco, 0), "Caixa operacional ex-risco sacado")
    for j, per in enumerate(head[1:], start=1):
        v11.set_text_cell(t.cell(r_fco, j), n(sm(per, "fco_ex_rs")))
        v11.set_text_cell(t.cell(r_ff, j), n(sm(per, "fcff")))
    tb = v11.by_name(s, "TextBox 72")
    txt = tb.text_frame.text
    old = "FCFF = caixa operacional + juros de dívida pagos − capex − arrendamentos pagos."
    assert old in txt
    txt = txt.replace("; base histórica em três demonstrações.", ".")
    v11.set_text(tb, txt.replace(old, "FCFF = caixa operacional sem risco sacado + juros de dívida pagos − capex − arrendamentos pagos; "
                                      "2025 = soma dos trimestres (1T-3T25 reapresentados)."))
    gf = v11.by_name(s, "Chart 74")
    plot = gf.chart.plots[0]
    cats, vals = list(plot.categories), list(plot.series[0].values)
    new = [sm(c, "fcff") if c in cols else v for c, v in zip(cats, vals)]
    cd = CategoryChartData()
    cd.categories = cats
    cd.add_series(plot.series[0].name, new)
    gf.chart.replace_data(cd)
    return new


def build(src, calc_path, cen_paths, adi_paths, out):
    P = v11.calc(calc_path)
    CEN = [P] + [v11.calc(c) for c in cen_paths]
    assert [c["AMERE2"]["haircut"] for c in CEN] == [0, 0.1, 0.2, 0.3]
    ADI = [(c["AMERE2"]["preco"], c["AMERE2"]["tir_ad"]) for c in map(v10.calc, adi_paths)]
    H, R = v10.h3s(), v10.releases()
    work = tempfile.mkdtemp()
    struct, made, order = structure(src, work)
    prs = Presentation(struct)
    dk = Deck(prs)
    parts = dict(zip(order, prs.slides))
    new = [parts[m] for m in made]
    for s in new:
        v10.clear(s)
    v10.slide_nova(dk, new[0], H, R)
    v10.slide_tamanho(dk, new[1], H, R)
    v10.slide_passivo(dk, new[2], H)
    slide_caixa(dk, new[3])
    v11.slide_saida(dk, new[4], P, CEN)
    v11.slide_sens_saida(dk, new[5], P)
    v11.slide_preco(dk, new[6], P, CEN)
    v10.slide_recovery(dk, parts["slide12.xml"])
    v11.upd_preco(parts["slide13.xml"], P, CEN)
    v10.upd_sens_rec(parts["slide14.xml"], P)
    v10.upd_sens_adimp(parts["slide14.xml"], P, ADI)
    s14 = v11.by_name(parts["slide14.xml"], "TextBox 72")
    v11.set_text(s14, s14.text_frame.text.replace("Precificação v11", v11.FONTE))
    s5 = [sh for sh in new[2].shapes if sh.has_text_frame and sh.text_frame.text.startswith("Fontes")][0]
    v11.set_text(s5, s5.text_frame.text.replace("precificação v11", "precificação v12"))
    upd_caixa_anual([x for x in prs.slides if any(sh.has_text_frame and sh.text_frame.text.startswith("Momento atual | geração de caixa")
                                                  for sh in x.shapes)][0])
    v11.drop_slide(prs, parts["slide15.xml"])
    v11.upd_anexo([s for s in prs.slides if any(sh.has_text_frame and "Metodologia e fontes" in sh.text_frame.text for sh in s.shapes)][0])
    for i, s in enumerate(prs.slides, start=1):
        for sh in s.shapes:
            if sh.name == "Slide Number Placeholder 5":
                v11.set_text(sh, str(i))
    prs.save(out)
    shutil.rmtree(work, ignore_errors=True)
    print("ok", out, "| novos:", made)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default=v10.SRC)
    ap.add_argument("--calc", required=True)
    ap.add_argument("--cen", nargs="+", required=True)
    ap.add_argument("--adimp", nargs="+", required=True)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    build(a.src, a.calc, a.cen, a.adimp, a.out)
