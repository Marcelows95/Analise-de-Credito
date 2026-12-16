"""Deck v11 da Americanas: decisão de preço pelo retorno no default (o retorno esperado sai da análise). Precificação v12.

Parte do v5 (editado pelo usuário), com a mesma estrutura do v10 (build_americanas_deck_v10.py), e
  1. cenário de saída: tabela de haircut com TIR, MOIC e preço-teto no default (sem TIR esperada);
  2. sensibilidade à taxa de venda: recovery, TIR no default a 40% do PU PAR, preço-teto para 20% a.a. (taxa × haircut) e
     preço-teto por TIR-alvo × haircut;
  3. preço de entrada: TIR no default, preço (10%-40% do PU PAR) × taxa de venda, para haircut de 0%, 10%, 20% e 30%;
  4. precificação: TIR no default, MOIC no default e preço-teto; gráfico da TIR no default por preço de entrada;
  5. tira o slide de sensibilidade da TIR esperada à probabilidade de default; atualiza a nota de premissas do anexo.

Uso:
    PPTX_SKILL=<dir do skill pptx> python3 build_americanas_deck_v11.py --calc <v12 recalculada, haircut 0>
        --cen <v12 haircut 10%> <20%> <30%> --adimp <v11/v12 com preço 10%> ... <40%> [--src v5.pptx] [--out v11.pptx]

--calc e --cen: cópias da precificação v12 recalculadas (LibreOffice ou Excel), com D48 = haircut do cenário;
os blocos Y70 (TIR no default, preço × taxa) de cada cópia dão as grades por haircut.
"""
import argparse
import os
import shutil
import sys
import tempfile

import openpyxl
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.text import PP_ALIGN

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_americanas_deck_v10 as v10  # noqa: E402

Deck, NAVY, RED = v10.Deck, v10.NAVY, v10.RED
L, C = PP_ALIGN.LEFT, PP_ALIGN.CENTER
p, n, fmt0, fmt1 = v10.p, v10.n, v10.fmt0, v10.fmt1
set_text, set_text_cell, by_name = v10.set_text, v10.set_text_cell, v10.by_name
OUT = os.path.join(HERE, "VisionBrazil_Americanas_v11.pptx")
BLUE, OK = "DCEBF7", "D5F0DC"          # destaque do caso base | TIR no default ≥ TIR-alvo
FONTE = "Precificação v12"


def calc(path):
    out = v10.calc(path)
    wb = openpyxl.load_workbook(path, data_only=True)
    for s in ("AMERE2", "AMERF2"):
        ws = wb[f"Model {s}"]
        v = lambda r, c: ws.cell(r, c).value
        out[s].update({
            "moic_def": v(46, 10), "hurdle": v(51, 4),
            "t_hc": [v(80, c) for c in range(27, 31)], "t_tx": [v(r, 26) for r in range(81, 86)],
            "teto": [[v(r, c) for c in range(27, 31)] for r in range(81, 86)],          # taxa × haircut
            "h_hu": [v(r, 26) for r in range(90, 94)],
            "teto_hu": [[v(r, c) for c in range(27, 31)] for r in range(90, 94)],     # TIR-alvo × haircut
            "moic_grid": [[v(r, c) for c in range(27, 34)] for r in range(98, 103)],  # taxa × preço
        })
    return out


def mo(v):
    return f"{v:.2f}x".replace(".", ",")


def p0(v):
    return "0%" if round(v * 100) == 0 else p(v, 0)


def tx_lab(t):
    return f"IPCA + {int(round(t * 100))}%"


# ---------------------------------------------------------------------------------------------- slides novos
def slide_saida(dk, s, P, CEN):
    """Mesmo slide do v10 (gráfico de destino do crédito e premissas); a tabela de cenários passa a ser só do default."""
    v10.slide_saida(dk, s, P, CEN)
    tbl = [sh for sh in s.shapes if sh.has_table][-1]
    tbl._element.getparent().remove(tbl._element)
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith("Cenários de haircut"):
            set_text(sh, "Cenários de haircut | compra a 40% do PU PAR, venda a IPCA + 30%")
        if sh.has_text_frame and sh.text_frame.text.startswith("Fonte"):
            set_text(sh, sh.text_frame.text.replace("Precificação v11", FONTE))
    rows = [["Haircut", "Recovery", "TIR no default", "MOIC no default", "Preço-teto p/ 20% a.a."]]
    for c in CEN:
        e = c["AMERE2"]
        rows.append([p(e["haircut"], 0), p(e["rec_saida"]), p(e["tir_def"]), f"{e['moic_def']:.2f}x".replace(".", ","), p(e["max_def"])])
    dk.table(s, rows, 7.05, 4.98, [0.85, 0.95, 1.15, 1.2, 1.55], rowh=0.3, size=9, aligns=[C] * 5,
             hl={(1, k): BLUE for k in range(5)})


def slide_sens_saida(dk, s, P):
    E = P["AMERE2"]
    tx, hc = E["s_tx"], E["s_hc"]
    i0, j0 = hc.index(0), tx.index(0.30)
    teto = E["teto"]                                         # linhas = taxa, colunas = haircut
    ti, hj = E["t_tx"].index(0.30), E["t_hc"].index(0)
    dk.prep(s, "Cenário de saída | taxa de venda e haircut",
            f"Para 20% a.a. no default, o preço-teto vai de {p(teto[0][0], 0)} do PU PAR (IPCA + 20%, sem haircut) a {p(teto[-1][-1], 0)} "
            f"(IPCA + 40%, haircut de 30%); no caso base, {p(teto[ti][hj], 0)}",
            f"Fonte | {FONTE}, abas Model (Q61:W73 e Y79:AD93, tabelas de dados). Default em 26/07/2027; dívida nova a 128% do CDI por {E['dur']} anos, "
            "vendida em 26/07/2029. Preço-teto = preço de compra que dá TIR no default igual à TIR-alvo. Destaque: caso base (sem haircut, IPCA + 30%).")
    head = lambda lab: [lab] + [tx_lab(t) for t in tx]
    hl = {(i0 + 1, j0 + 1): BLUE}

    def grid(title, data, x, y, d=1):
        dk.text(s, title, x, y, 6.0, 0.3, 12, NAVY, bold=True)
        rows = [head("Haircut \\ taxa de venda")] + [[p(h, 0)] + [p(v, d) for v in r] for h, r in zip(hc, data)]
        dk.table(s, rows, x, y + 0.38, [1.6] + [0.9] * len(tx), rowh=0.34, size=10, aligns=[L] + [C] * len(tx), hl=hl)

    grid("Recovery de saída (% do crédito no default)", E["s_rec"], 0.53, 1.55)
    grid("TIR no default a 40% do PU PAR", E["s_def"], 6.85, 1.55)
    # preço-teto taxa × haircut, transposto para haircut × taxa (mesma orientação das grades de cima)
    assert E["t_tx"] == tx and E["t_hc"] == hc
    grid("Preço-teto para TIR de 20% a.a. no default (% do PU PAR)", [[teto[i][j] for i in range(len(tx))] for j in range(len(hc))], 0.53, 4.2)
    x, y = 6.85, 4.2
    dk.text(s, "Preço-teto por TIR-alvo no default (% do PU PAR) | IPCA + 30%", x, y, 6.1, 0.3, 12, NAVY, bold=True)
    rows = [["TIR-alvo \\ haircut"] + [p(h, 0) for h in E["t_hc"]]]
    rows += [[p(hu, 0) + " a.a."] + [p(v) for v in r] for hu, r in zip(E["h_hu"], E["teto_hu"])]
    k0 = E["h_hu"].index(0.20)
    dk.table(s, rows, x, y + 0.38, [1.6] + [1.125] * 4, rowh=0.34, size=10, aligns=[L] + [C] * 4, hl={(k0 + 1, 1): BLUE})


def slide_preco(dk, s, P, CEN):
    """TIR no default, preço de entrada × taxa de venda, uma grade por haircut (blocos Y70 das rodadas do modelo)."""
    E = P["AMERE2"]
    pr, tx = E["p_pr"], E["p_tx"]
    j0, i0 = pr.index(0.40), tx.index(0.30)
    hu = E["hurdle"]
    tet = [c["AMERE2"]["max_def"] for c in CEN]
    d40 = [c["AMERE2"]["p_def"][i0][j0] for c in CEN]
    dk.prep(s, "Preço de entrada | TIR no default até 40% do PU PAR",
            f"Venda a IPCA + 30%: 20% a.a. no default pede preço de até {p(tet[0], 0)} do PU PAR sem haircut e {p(tet[-1], 0)} com haircut de 30%; "
            f"a 40%, a TIR vai de {p(d40[0], 0)} a {p(d40[-1], 0).replace('(', '−').replace(')', '')}",
            f"Fonte | {FONTE}, abas Model (Y70:AG76, tabela de dados, rodando o modelo com haircut de 0%, 10%, 20% e 30%). Default em 26/07/2027; dívida nova "
            f"a 128% do CDI por {E['dur']} anos, vendida em 26/07/2029. AMERE2 e AMERF2 têm a mesma TIR no default. Verde: TIR ≥ {p(hu, 0)} a.a.; "
            "azul: caso base (40% do PU PAR, IPCA + 30%).")
    pos = [(0.53, 1.5), (6.85, 1.5), (0.53, 4.2), (6.85, 4.2)]
    for c, (x, y) in zip(CEN, pos):
        e = c["AMERE2"]
        assert e["p_pr"] == pr and e["p_tx"] == tx
        dk.text(s, f"TIR no default | haircut de {p(e['haircut'], 0)} (preço-teto a IPCA + 30%: {p(e['max_def'])})", x, y, 6.1, 0.3, 12, NAVY, bold=True)
        rows = [["Taxa \\ preço"] + [fmt0(q) for q in pr]] + [[tx_lab(t)] + [p0(v) for v in r] for t, r in zip(tx, e["p_def"])]
        hl = {(i + 1, j + 1): OK for i, r in enumerate(e["p_def"]) for j, v in enumerate(r) if v >= hu - 1e-12}
        hl[(i0 + 1, j0 + 1)] = BLUE
        dk.table(s, rows, x, y + 0.36, [1.32] + [0.68] * len(pr), rowh=0.29, size=9.5, aligns=[L] + [C] * len(pr), hl=hl)


# ---------------------------------------------------------------------------------------------- slides de precificação
def upd_preco(s, P, CEN):
    E, F = P["AMERE2"], P["AMERF2"]
    set_text(by_name(s, "TextBox 71"),
             f"A 40% do PU PAR, a TIR no default é de {p(E['tir_def'], 0)} a.a. (MOIC de {mo(E['moic_def'])}); o preço-teto para 20% a.a. é "
             f"{p(E['max_def'], 0)} sem haircut e {p(CEN[-1]['AMERE2']['max_def'], 0)} com haircut de 30%")
    set_text(by_name(s, "TextBox 72"),
             f"Fonte | {FONTE} (abas Resumo e Model). CDI pela curva DI × pré; default em 26/07/2027; dívida só alongada (sem haircut), 128% do CDI e "
             f"duration de {E['dur']} anos, vendida a IPCA + 30% em 26/07/2029 ({p(E['rec_saida'])} do crédito). Gráfico: venda a IPCA + 30%.")
    i0 = E["p_tx"].index(0.30)
    pr = E["p_pr"][2:]                                        # 20% a 40% do PU PAR
    gf = by_name(s, "Chart 74")
    cd = CategoryChartData()
    cd.categories = [fmt0(q) for q in pr]
    cd.add_series("Sem haircut", CEN[0]["AMERE2"]["p_def"][i0][2:])
    cd.add_series("Haircut de 30%", CEN[-1]["AMERE2"]["p_def"][i0][2:])
    gf.chart.replace_data(cd)
    gf.chart.chart_title.text_frame.text = "TIR no default por preço de entrada (% do PU PAR)"
    t = by_name(s, "Table 73").table
    new = {"TIR no cenário de inadimplência": ("TIR no default", p(E["tir_def"]), p(F["tir_def"])),
           "TIR esperada (50% de default)": ("MOIC no default", mo(E["moic_def"]), mo(F["moic_def"])),
           "MOIC esperado": ("Preço-teto p/ 20% a.a. no default", p(E["max_def"]), p(F["max_def"]))}
    seen = set()
    for r in range(len(t.rows)):
        lab = t.cell(r, 0).text.strip()
        if lab in new:
            for j, v in enumerate(new[lab]):
                set_text_cell(t.cell(r, j), v)
            seen.add(lab)
    assert seen == set(new), f"linhas não encontradas: {set(new) - seen}"


def upd_anexo(s):
    for sh in s.shapes:
        if sh.has_text_frame and "Premissas a validar" in sh.text_frame.text:
            for para in sh.text_frame.paragraphs:
                for r in para.runs:
                    if "Premissas a validar" in r.text:
                        r.text = r.text.split("Premissas a validar")[0] + (
                            "Premissas a validar: data do default (jul/27), prazo até a reestruturação e venda (24 meses), haircut, "
                            "taxa de venda da dívida nova (IPCA + 30%) e TIR-alvo no default (20% a.a.).")
                        return
    raise AssertionError("nota de premissas não encontrada no anexo")


def drop_slide(prs, slide):
    lst = prs.slides._sldIdLst
    for sid in list(lst):
        if prs.part.related_part(sid.rId) is slide.part:
            prs.part.drop_rel(sid.rId)
            lst.remove(sid)
            return
    raise AssertionError("slide não encontrado")


# ---------------------------------------------------------------------------------------------- main
def build(src, calc_path, cen_paths, adi_paths, out):
    P = calc(calc_path)
    CEN = [P] + [calc(c) for c in cen_paths]
    assert [c["AMERE2"]["haircut"] for c in CEN] == [0, 0.1, 0.2, 0.3]
    ADI = [(c["AMERE2"]["preco"], c["AMERE2"]["tir_ad"]) for c in map(v10.calc, adi_paths)]
    H, R = v10.h3s(), v10.releases()
    work = tempfile.mkdtemp()
    struct, made, order = v10.structure(src, work)
    prs = Presentation(struct)
    dk = Deck(prs)
    parts = dict(zip(order, prs.slides))
    new = [parts[m] for m in made]
    for s in new:
        v10.clear(s)
    v10.slide_nova(dk, new[0], H, R)
    v10.slide_tamanho(dk, new[1], H, R)
    v10.slide_passivo(dk, new[2], H)
    slide_saida(dk, new[3], P, CEN)
    slide_sens_saida(dk, new[4], P)
    slide_preco(dk, new[5], P, CEN)
    v10.slide_recovery(dk, parts["slide12.xml"])
    upd_preco(parts["slide13.xml"], P, CEN)
    v10.upd_sens_rec(parts["slide14.xml"], P)
    v10.upd_sens_adimp(parts["slide14.xml"], P, ADI)
    s14 = by_name(parts["slide14.xml"], "TextBox 72")
    set_text(s14, s14.text_frame.text.replace("Precificação v11", FONTE))
    s5 = [sh for sh in new[2].shapes if sh.has_text_frame and sh.text_frame.text.startswith("Fontes")][0]
    set_text(s5, s5.text_frame.text.replace("precificação v11", "precificação v12"))
    drop_slide(prs, parts["slide15.xml"])                    # TIR esperada × probabilidade de default
    upd_anexo([s for s in prs.slides if any(sh.has_text_frame and "Metodologia e fontes" in sh.text_frame.text for sh in s.shapes)][0])
    for i, s in enumerate(prs.slides, start=1):              # renumeração
        for sh in s.shapes:
            if sh.name == "Slide Number Placeholder 5":
                set_text(sh, str(i))
    prs.save(out)
    shutil.rmtree(work, ignore_errors=True)
    print("ok", out, "| novos:", made)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default=v10.SRC)
    ap.add_argument("--calc", required=True)
    ap.add_argument("--cen", nargs="+", required=True, help="cópias da v12 recalculadas com haircut de 10%, 20% e 30%")
    ap.add_argument("--adimp", nargs="+", required=True, help="cópias recalculadas com preço de 10% a 40% (TIR adimplente)")
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    build(a.src, a.calc, a.cen, a.adimp, a.out)
