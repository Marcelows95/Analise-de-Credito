"""Deck v10 da Americanas: sensibilidade ao preço de entrada até 40% do PU PAR (precificação v11): slide novo de preço × taxa de saída
e tabelas de sensibilidade com preços de 10% a 40%. Base: deck v9 (duration de 5 anos, taxa de saída × haircut).
Base: deck v8 (nova RJ só alonga a dívida a 128% do CDI, cenários de haircut de 10%, 20% e 30%).

Parte do v5 (editado pelo usuário) e
  1. insere três slides de antes × depois da RJ (a nova Americanas, tamanho e passivo) depois do slide de opções da Classe III;
  2. insere um slide do novo cenário de saída (reestruturação com haircut, 128% do CDI, duration de 5 anos,
     vendida a IPCA + 30% no dia seguinte) antes da precificação;
  3. atualiza os slides de precificação e sensibilidades com a precificação v11;
  4. renumera as páginas.

Uso:
    PPTX_SKILL=<dir do skill pptx> python3 build_americanas_deck_v10.py --calc <v11 recalculada> --cen <h10> <h20> <h30> [--src v5.pptx] [--out v8.pptx]

--calc: cópia da precificação v11 recalculada (LibreOffice ou Excel), pois a v8 salva pelo openpyxl não traz valores em cache.
"""
import argparse
import copy
import csv
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

import openpyxl
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_americanas_deck as base  # noqa: E402  (classes do deck Raízen e paleta)

rz, Deck = base.rz, base.Deck
NAVY, GREY, TXT, MID, GREEN, RED, WHITE, PALE = base.NAVY, base.GREY, base.TXT, base.MID, base.GREEN, base.RED, base.WHITE, base.PALE
L, C = PP_ALIGN.LEFT, PP_ALIGN.CENTER
CASE = base.CASE
SRC = os.path.join(HERE, "VisionBrazil_Americanas_v5.pptx")
OUT = os.path.join(HERE, "VisionBrazil_Americanas_v10.pptx")
KEEP = {"Agrupar 12", "CaixaDeTexto 3", "Agrupar 1", "Slide Number Placeholder 5"}


def n(v, d=0):
    """Número no padrão brasileiro, negativos entre parênteses."""
    s = f"{abs(v):,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"({s})" if v < 0 else s


def p(v, d=1):
    s = f"{abs(v) * 100:.{d}f}".replace(".", ",") + "%"
    return f"({s})" if v < 0 else s


def h3s():
    wb = openpyxl.load_workbook(base.H3S, data_only=True)
    ws = wb["3 Demonstrações"]
    cols = {ws.cell(5, c).value: c for c in range(4, 13)}
    out = {}
    for r in range(7, ws.max_row + 1):
        lab = ws.cell(r, 2).value
        if not lab:
            continue
        key = lab.strip()
        k = key
        i = 2
        while k in out:                     # rótulos repetidos (CP e NC): sufixo _2
            k = f"{key}_{i}"
            i += 1
        out[k] = {per: ws.cell(r, c).value for per, c in cols.items()}
    return out


def releases():
    d = {}
    with open(base.REL, encoding="utf-8") as f:
        for row in csv.DictReader(f):
            k = (row["periodo"], row["item"])
            if k not in d or row["data_publicacao"] > d[k][0]:
                d[k] = (row["data_publicacao"], float(row["valor_rs_mm"]))
    return {k: v[1] for k, v in d.items()}


def calc(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    out = {}
    for s in ("AMERE2", "AMERF2"):
        ws = wb[f"Model {s}"]
        g = lambda a: ws[a].value
        out[s] = {
            "cred": g("D52"), "haircut": g("D48"), "dur": g("D57"),
            "s_rec": [[ws.cell(r, c).value for c in range(19, 24)] for r in range(63, 67)],
            "s_def": [[ws.cell(r, c).value for c in range(19, 24)] for r in range(70, 74)],
            "s_esp": [[ws.cell(r, c).value for c in range(19, 24)] for r in range(77, 81)],
            "s_tx": [ws.cell(62, c).value for c in range(19, 24)], "s_hc": [ws.cell(r, 18).value for r in range(63, 67)],
            "p_pr": [ws.cell(62, c).value for c in range(27, 34)], "p_tx": [ws.cell(r, 26).value for r in range(63, 68)],
            "p_esp": [[ws.cell(r, c).value for c in range(27, 34)] for r in range(63, 68)],
            "p_def": [[ws.cell(r, c).value for c in range(27, 34)] for r in range(72, 77)],
            "tetos": (g("J49"), g("K49")), "taxa": g("D58"), "preco": g("D35"), "saida": g("D61"), "px": g("D59"), "rec_saida": g("D60"), "pct_cdi": g("D56"),
            "cdi_fwd": g("D62"), "real_fwd": g("D63"), "cup": g("D64"), "inf": g("D65"), "cup_ipca": g("D66"),
            "tir_ad": g("I45"), "tir_def": g("J45"), "tir_esp": g("K45"),
            "max_ad": g("I49"), "max_def": g("J49"), "max_esp": g("K49"),
            "rec_grid": [[ws.cell(r, c).value for c in range(9, 16)] for r in range(63, 71)],
            "rec_rows": [ws.cell(r, 8).value for r in range(63, 71)],
            "pd_grid": [[ws.cell(r, c).value for c in range(9, 16)] for r in range(74, 79)],
            "pd_rows": [ws.cell(r, 8).value for r in range(74, 79)],
        }
    res = wb["Resumo"]
    out["AMERE2"]["moic"], out["AMERF2"]["moic"] = res["C32"].value, res["D32"].value
    return out


# ---------------------------------------------------------------------------------------------- estrutura
def structure(src, work):
    """Duplica o slide 9 (moldura de conteúdo) seis vezes: três após o slide 5 e três após o slide 12."""
    skill = os.environ.get("PPTX_SKILL")
    if not skill:
        raise SystemExit("defina PPTX_SKILL com o diretório do skill pptx (scripts/add_slide.py)")
    un = os.path.join(work, "un")
    zipfile.ZipFile(src).extractall(un)
    add = os.path.join(skill, "scripts", "add_slide.py")
    made = []
    for after in ("slide5.xml", None, None, "slide12.xml", None, None):
        tgt = after if after else made[-1]
        r = subprocess.run([sys.executable, add, un, "slide9.xml", "--after", tgt], capture_output=True, text=True, check=True)
        name = [w for w in r.stdout.split() if w.startswith("ppt/slides/slide")][0].split("/")[-1]
        made.append(name)
    order = slide_order(un)
    out = os.path.join(work, "struct.pptx")
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for root, _, files in os.walk(un):
            for fn in files:
                full = os.path.join(root, fn)
                z.write(full, os.path.relpath(full, un))
    return out, made, order


def slide_order(un):
    """Nomes originais dos arquivos de slide na ordem do <p:sldIdLst> (o python-pptx renomeia as partes ao abrir)."""
    import re
    pres = open(os.path.join(un, "ppt", "presentation.xml"), encoding="utf-8").read()
    rels = open(os.path.join(un, "ppt", "_rels", "presentation.xml.rels"), encoding="utf-8").read()
    tgt = {}
    for m in re.finditer(r"<Relationship\b[^>]*>", rels):
        tag = m.group(0)
        i, t = re.search(r'Id="([^"]+)"', tag).group(1), re.search(r'Target="([^"]+)"', tag).group(1)
        tgt[i] = t.split("/")[-1]
    lst = re.search(r"<p:sldIdLst>(.*?)</p:sldIdLst>", pres, re.S).group(1)
    return [tgt[r] for r in re.findall(r'r:id="([^"]+)"', lst)]


def clear(slide):
    for sh in list(slide.shapes):
        if sh.name not in KEEP:
            sh._element.getparent().remove(sh._element)


def set_text(shape, txt):
    runs = [r for para in shape.text_frame.paragraphs for r in para.runs]
    runs[0].text = txt
    for r in runs[1:]:
        r.text = ""


def by_name(slide, name):
    return [sh for sh in slide.shapes if sh.name == name][0]


def color_labels(gf, colors, fmt="#,##0.0;;;", size=9, bold=False):
    for s, col in zip(gf.chart.plots[0].series, colors):
        dl = s.data_labels
        dl.show_value = True
        dl.number_format = fmt
        dl.number_format_is_linked = False
        dl.position = XL_LABEL_POSITION.CENTER
        dl.font.color.rgb = col
        dl.font.size = Pt(size)
        dl.font.bold = bold


# ---------------------------------------------------------------------------------------------- slides novos
def slide_nova(dk, s, H, R):
    dk.prep(s, "A nova Americanas | antes e depois da RJ",
            "Metade do tamanho e um décimo do passivo: a companhia saiu da RJ como uma rede de lojas físicas, com R$ 2,3 bi de dívida bruta",
            "Fontes | CVM (DFP/ITR) e releases (GMV por canal: release 2023/6M24 para 2022; release 4T25 para 2025). Fluxos de 2025 e 9M26; "
            "saldos de dez/22, dez/25 e set/26. Fornecedores = circulante + não circulante. EBITDA ajustado conforme release.")
    g = lambda k, per: H[k][per]
    forn = lambda per: g("Fornecedores", per) + (H["Fornecedores_2"][per] or 0) + g("Risco sacado", per) + (H["Risco sacado_2"][per] or 0)
    desp = lambda per: g("Despesas com vendas", per) + g("Despesas gerais e administrativas", per)
    var = lambda a, b: "–" if a <= 0 or b <= 0 else p(b / a - 1, 0).replace("(", "−").replace(")", "")
    rows = [["R$ milhões", "Antes (2022)", "Depois (2025)", "9M26 | set/26", "Var. 2022 →"]]
    gmv22, gmv25 = R[("2022", "gmv")], R[("2025", "gmv")]
    fis22, fis25 = R[("2022", "gmv_fis")], R[("2025", "gmv_fis")]
    dig22, dig25 = R[("2022", "gmv_dig")], R[("2025", "gmv_dig")]
    rl = "Receita operacional líquida"
    mb22, mb25, mb9 = (H["Margem bruta"][k] for k in ("2022A", "2025A", "9M26"))
    rows += [
        ["Receita líquida", n(g(rl, "2022A")), n(g(rl, "2025A")), n(g(rl, "9M26")), var(g(rl, "2022A"), g(rl, "2025A"))],
        ["GMV", n(gmv22), n(gmv25), "–", var(gmv22, gmv25)],
        ["   Lojas físicas", n(fis22), n(fis25), "–", "+" + p(fis25 / fis22 - 1, 0)],
        ["   Digital (1P + 3P)", n(dig22), n(dig25), "–", var(dig22, dig25)],
        ["Margem bruta", p(mb22), p(mb25), p(mb9), "+" + f"{(mb25 - mb22) * 100:.1f}".replace(".", ",") + " p.p."],
        ["Despesas com vendas e G&A", n(desp("2022A")), n(desp("2025A")), n(desp("9M26")), var(-desp("2022A"), -desp("2025A"))],
        ["EBITDA ajustado", n(-3265), n(1106), n(213), "virou positivo"],
        ["Ativo total", n(g("TOTAL DO ATIVO", "2022A")), n(g("TOTAL DO ATIVO", "2025A")), n(g("TOTAL DO ATIVO", "3T26")),
         var(g("TOTAL DO ATIVO", "2022A"), g("TOTAL DO ATIVO", "3T26"))],
        ["Fornecedores e risco sacado", n(forn("2022A")), n(forn("2025A")), n(forn("3T26")), var(forn("2022A"), forn("3T26"))],
        ["Dívida bruta", n(22749), n(1995), n(2328), var(22749, 2328)],
        ["Dívida líquida", n(16630), n(941), n(1874), var(16630, 1874)],
        ["Patrimônio líquido", n(-26670), n(4759), n(3804), "virou positivo"],
    ]
    st = ["h", "n", "n", "g", "g", "n", "n", "b", "n", "n", "b", "n", "b"]
    dk.table(s, rows, 0.53, 1.55, [2.45, 1.2, 1.2, 1.2, 1.25], rowh=0.39, size=10, styles=st,
             aligns=[L, C, C, C, C], hl={(7, 2): "D5F0DC", (12, 2): "D5F0DC", (10, 2): "D5F0DC", (10, 3): "D5F0DC"})
    x, w = 8.15, 4.6
    dk.card(s, x, 1.55, w, 1.62, "O que ficou", [
        "~1.450 lojas (Americanas e Express) em ~800 municípios",
        "GMV das lojas de R$ 15,8 bi em 2025, acima de 2022",
        "Margem bruta de 27%, ante 20% antes da RJ"], size=10)
    dk.card(s, x, 3.27, w, 1.62, "O que saiu", [
        "Digital: GMV caiu 96%, de R$ 24,8 bi para R$ 1,0 bi",
        "Uni.Co vendida; HNT em venda ao Oba; Ame e Digital em UPIs",
        "R$ 12 bi de créditos capitalizados e R$ 12 bi de deságio"], size=10)
    dk.card(s, x, 4.99, w, 1.62, "O que ainda pesa", [
        "EBITDA ex-IFRS 16 de R$ 277 mi (2025) e −R$ 388 mi (9M26)",
        "Juros das debêntures de ~R$ 340 mi/ano a partir de 2027",
        "Dívida líquida voltou a subir: R$ 0,6 bi → R$ 1,9 bi"], size=10, fill=RGBColor(0xFB, 0xEC, 0xEA))


def slide_tamanho(dk, s, H, R):
    dk.prep(s, "Antes e depois da RJ | tamanho",
            "A receita caiu à metade com o fim do digital, mas as lojas físicas mantiveram o GMV e a companhia passou a gerar EBITDA ajustado",
            "Fontes | CVM (DFP/ITR) e releases. EBITDA ajustado conforme release (2021 pró-forma combinado não usado: receita e EBITDA de 2021 "
            "reapresentados na DFP 2022). GMV por canal: releases 2023/6M24, 4T24 e 4T25; 'outros' inclui Hortifruti e demais canais.")
    rl = H["Receita operacional líquida"]
    yrs = ["2021", "2022", "2023", "2024", "2025"]
    eaj = [-1780, -3265, -2342, 991, 1106]
    gf = dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs,
                  [("Receita líquida", [rl[y + "A"] for y in yrs]), ("EBITDA ajustado", eaj)],
                  0.53, 1.5, 6.0, 5.45, title="Receita líquida e EBITDA ajustado | R$ milhões",
                  colors=[NAVY, GREEN], fmt='#,##0;(#,##0)', label_pos=XL_LABEL_POSITION.OUTSIDE_END, gap=70, overlap=-10)
    for i, v in enumerate(eaj):
        if v < 0:
            pt = gf.chart.plots[0].series[1].points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = RED
    gy = ["2022", "2023", "2024", "2025"]
    ser = [("Lojas físicas", [R[(y, "gmv_fis")] / 1000 for y in gy]),
           ("Digital (1P + 3P)", [R[(y, "gmv_dig")] / 1000 for y in gy]),
           ("Outros", [R[(y, "gmv_out")] / 1000 for y in gy])]
    tot = [sum(v[i] for _, v in ser) for i in range(len(gy))]
    cats = [f"{y}\nR$ {n(t, 1)} bi" for y, t in zip(gy, tot)]
    gf2 = dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, cats, ser, 6.8, 1.5, 6.0, 5.45,
                   title="GMV por canal | R$ bilhões", colors=[NAVY, PALE, MID], fmt='#,##0.0;;;',
                   label_pos=XL_LABEL_POSITION.CENTER, gap=55, overlap=100)
    color_labels(gf2, [WHITE, TXT, WHITE], fmt='[<0.6]"";#,##0.0')


def slide_passivo(dk, s, H):
    dk.prep(s, "Antes e depois da RJ | passivo",
            "Dívida, risco sacado e fornecedores caíram de R$ 45 bi para R$ 5 bi; o PL voltou a ser positivo e os juros caíram de R$ 1,6 bi para ~R$ 0,3 bi ao ano",
            "Fontes | CVM (DFP/ITR). Saldos de fim de período; fornecedores = circulante + não circulante; dívida bruta = empréstimos + debêntures "
            "(ex-arrendamentos: R$ 6,1 bi em 2022 e R$ 3,4 bi em set/26). Juros pagos de 2022 pela DFC; 2027E: debêntures AMERE2, AMERF2 e AMERG2 "
            "(precificação v11 e cupom de out/26).")
    pers = [("2021A", "2021"), ("2022A", "2022"), ("2023A", "2023"), ("2024A", "2024"), ("2025A", "2025"), ("3T26", "set/26")]
    s0 = lambda k, per: (H[k][per] or 0)
    div = [s0("Empréstimos e financiamentos", k) + s0("Debêntures", k) + s0("Empréstimos e financiamentos_2", k) + s0("Debêntures_2", k) for k, _ in pers]
    rs = [s0("Risco sacado", k) + s0("Risco sacado_2", k) for k, _ in pers]
    fo = [s0("Fornecedores", k) + s0("Fornecedores_2", k) for k, _ in pers]
    tot = [a + b + c for a, b, c in zip(div, rs, fo)]
    cats = [f"{lab}\nR$ {n(t / 1000, 1)} bi" for (_, lab), t in zip(pers, tot)]
    gf = dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, cats,
                  [("Dívida bruta", [v / 1000 for v in div]), ("Risco sacado", [v / 1000 for v in rs]), ("Fornecedores", [v / 1000 for v in fo])],
                  0.53, 1.5, 7.55, 5.45, title="Dívida bruta, risco sacado e fornecedores | R$ bilhões",
                  colors=[NAVY, MID, PALE], fmt='#,##0.0;;;', label_pos=XL_LABEL_POSITION.CENTER, gap=50, overlap=100)
    color_labels(gf, [WHITE, WHITE, TXT], fmt='[<0.6]"";#,##0.0')
    x, w, y = 8.35, 4.4, 1.5
    items = [
        ("Dívida, risco sacado e fornecedores", f"R$ {n(tot[1] / 1000, 1)} bi → R$ {n(tot[-1] / 1000, 1)} bi"),
        ("Dívida líquida", "R$ 16,6 bi → R$ 1,9 bi"),
        ("Patrimônio líquido", "−R$ 26,7 bi → +R$ 3,8 bi"),
        ("Juros de dívida | 2022 → 2027E", "R$ 1,6 bi → ~R$ 0,34 bi"),
        ("Dívida financeira remanescente", f"Debêntures da 22ª: R$ {n(div[-1] / 1000, 1)} bi"),
    ]
    for lab, val in items:
        dk.kpi(s, x, y, w, val, lab, h=0.95, vsize=17)
        y += 1.1


def slide_saida(dk, s, P, CEN):
    E, F = P["AMERE2"], P["AMERF2"]
    px = E["px"]
    hs = [c["AMERE2"]["haircut"] for c in CEN]
    dk.prep(s, "Cenário de saída | reestruturação da dívida",
            f"Só alongada ({E['dur']} anos, 128% do CDI) e vendida a IPCA + 30%, a dívida vale {p(px, 0)} da face: recovery de "
            f"{p(CEN[0]['AMERE2']['rec_saida'], 0)} sem haircut e {p(CEN[-1]['AMERE2']['rec_saida'], 0)} com haircut de {p(hs[-1], 0)}",
            "Fonte | Precificação v11 (Model, linhas 46 a 66; cenários com D48 = haircut). Dívida nova = (1 − haircut) × crédito no default, 128% do CDI, "
            f"bullet em {E['dur']} anos; CDI e inflação forward (ETTJ ANBIMA, jul/29-jul/{29 + E['dur']}). Preço = ((1 + cupom) ÷ ((1 + inflação fwd) × 1,30))^{E['dur']}.")
    cats = ["Sem haircut\n(base)"] + [f"Haircut\nde {p(h, 0)}" for h in hs[1:]]
    val = [c["AMERE2"]["rec_saida"] * 100 for c in CEN]
    desc = [(1 - h) * (1 - px) * 100 for h in hs]
    hc = [h * 100 for h in hs]
    gf = dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, cats, [("Valor de saída", val), ("Desconto a IPCA + 30%", desc), ("Haircut", hc)],
                  0.53, 1.5, 6.3, 5.45, title="Destino de R$ 100 de crédito no default | R$", colors=[GREEN, PALE, RED],
                  fmt='#,##0.0;;;', label_pos=XL_LABEL_POSITION.CENTER, gap=45, overlap=100)
    color_labels(gf, [WHITE, TXT, WHITE], fmt='[<0.5]"";#,##0.0', size=10, bold=True)

    x = 7.05
    dk.text(s, "Premissas e valores por debênture (caso base)", x, 1.5, 5.7, 0.3, 12, NAVY, bold=True)
    rows = [["", "AMERE2", "AMERF2"],
            ["Default → reestruturação e venda", "jul/27 → jul/29", "jul/27 → jul/29"],
            ["Crédito no default (R$/deb.)", n(E["cred"], 2), n(F["cred"], 2)],
            ["Dívida nova: haircut | prazo", f"0% | {E['dur']} anos", f"0% | {F['dur']} anos"],
            ["Remuneração (cupom efetivo)", f"128% do CDI ({p(E['cup'])})", f"128% do CDI ({p(F['cup'])})"],
            [f"CDI fwd | inflação fwd (jul/29-jul/{29 + E['dur']})", f"{p(E['cdi_fwd'])} | {p(E['inf'])}", f"{p(F['cdi_fwd'])} | {p(F['inf'])}"],
            ["Cupom equivalente | taxa de venda", f"IPCA + {p(E['cup_ipca'])} | 30%", f"IPCA + {p(F['cup_ipca'])} | 30%"],
            ["Preço da dívida nova (% da face)", p(px), p(F["px"])],
            ["Recovery de saída (% do crédito)", p(E["rec_saida"]), p(F["rec_saida"])],
            ["Valor recebido na saída (R$/deb.)", n(E["saida"], 2), n(F["saida"], 2)]]
    st = ["h"] + ["n"] * 6 + ["n", "t", "b"]
    dk.table(s, rows, x, 1.85, [2.65, 1.52, 1.52], rowh=0.26, size=9, styles=st, aligns=[L, C, C])
    dk.text(s, "Cenários de haircut | compra a 40% do PU PAR", x, 4.62, 5.7, 0.3, 12, NAVY, bold=True)
    rows2 = [["Haircut", "Recovery", "TIR no default", "TIR esperada E2", "TIR esperada F2"]]
    for c in CEN:
        e, f_ = c["AMERE2"], c["AMERF2"]
        rows2.append([p(e["haircut"], 0), p(e["rec_saida"]), p(e["tir_def"]), p(e["tir_esp"]), p(f_["tir_esp"])])
    dk.table(s, rows2, x, 4.98, [0.95, 1.05, 1.2, 1.25, 1.25], rowh=0.3, size=9, aligns=[C] * 5,
             hl={(1, k): "DCEBF7" for k in range(5)})


def slide_sens_saida(dk, s, P):
    E, F = P["AMERE2"], P["AMERF2"]
    tx, hc = E["s_tx"], E["s_hc"]
    i0, j0 = hc.index(0), tx.index(0.30)
    dk.prep(s, "Cenário de saída | sensibilidade à taxa de venda",
            f"A taxa de venda pesa mais que o haircut: sem haircut, o recovery vai de {p(E['s_rec'][i0][-1], 0)} a {p(E['s_rec'][i0][0], 0)}; "
            f"a TIR esperada a 40% do PU PAR fica acima de {p(min(min(r) for r in F['s_esp']), 0)} em todos os cenários",
            f"Fonte | Precificação v11, abas Model (Q61:W80; TIR no default e esperada por tabelas de dados). Compra a 40% do PU PAR; default em 26/07/2027 "
            f"e PD de 50%; dívida nova a 128% do CDI por {E['dur']} anos, vendida em 26/07/2029. Destaque: caso base (sem haircut, IPCA + 30%).")
    head = lambda lab: [lab] + [f"IPCA + {int(t * 100)}%" for t in tx]
    hl = {(i0 + 1, j0 + 1): "DCEBF7"}

    def grid(title, data, x, y):
        dk.text(s, title, x, y, 6.0, 0.3, 12, NAVY, bold=True)
        rows = [head("Haircut \\ taxa de venda")] + [[p(h, 0)] + [p(v) for v in r] for h, r in zip(hc, data)]
        dk.table(s, rows, x, y + 0.38, [1.6] + [0.9] * len(tx), rowh=0.34, size=10, aligns=[L] + [C] * len(tx), hl=hl)

    grid("Recovery de saída (% do crédito no default)", E["s_rec"], 0.53, 1.55)
    grid("TIR no default (AMERE2 e AMERF2)", E["s_def"], 6.85, 1.55)
    grid("TIR esperada | AMERE2", E["s_esp"], 0.53, 4.2)
    grid("TIR esperada | AMERF2", F["s_esp"], 6.85, 4.2)


def slide_preco(dk, s, P, TET, ADI):
    """Preço de entrada (até 40% do PU PAR) × taxa de saída, sem haircut; preço-teto por taxa de saída (rodando o modelo)."""
    E, F = P["AMERE2"], P["AMERF2"]
    pr, tx = E["p_pr"], E["p_tx"]
    j0, i0 = pr.index(0.40), tx.index(0.30)
    minF = min(min(r) for r in F["p_esp"])
    neg = [(t, q) for t, row in zip(tx, E["p_def"]) for q, v in zip(pr, row) if v < 0]
    dk.prep(s, "Preço de entrada | sensibilidade até 40% do PU PAR",
            f"Pagando até 40% do PU PAR, a TIR esperada fica acima de {p(minF, 0)} com qualquer taxa de venda; no default, só fica negativa "
            + (f"a {p(neg[0][1], 0)} com venda a IPCA + {int(neg[0][0] * 100)}%" if len(neg) == 1 else "em poucos cenários"),
            "Fonte | Precificação v11, abas Model (Y61:AG76, tabelas de dados; preço-teto rodando o modelo para cada taxa de saída). Sem haircut; dívida nova a "
            f"128% do CDI por {E['dur']} anos, vendida em 26/07/2029; default em 26/07/2027 e PD de 50%. Destaque: caso base (40% do PU PAR, IPCA + 30%).")
    hl = {(i0 + 1, j0 + 1): "DCEBF7"}

    def grid(title, data, x, y):
        dk.text(s, title, x, y, 6.1, 0.3, 12, NAVY, bold=True)
        rows = [["Taxa \\ preço"] + [fmt0(q) for q in pr]] + [[f"IPCA + {int(t * 100)}%"] + [p(v, 0) for v in r] for t, r in zip(tx, data)]
        dk.table(s, rows, x, y + 0.36, [1.32] + [0.68] * len(pr), rowh=0.29, size=9.5, aligns=[L] + [C] * len(pr), hl=hl)

    grid("TIR esperada | AMERE2", E["p_esp"], 0.53, 1.5)
    grid("TIR esperada | AMERF2", F["p_esp"], 6.85, 1.5)
    grid("TIR no default (AMERE2 e AMERF2)", E["p_def"], 0.53, 4.2)
    x, y = 6.85, 4.2
    dk.text(s, "Preço-teto para TIR de 20% a.a. (% do PU PAR)", x, y, 6.1, 0.3, 12, NAVY, bold=True)
    rows = [["Taxa de venda", "Esperado E2", "Esperado F2", "Default E2 e F2"]]
    hl2 = {}
    for k, c in enumerate(TET):
        e, f_ = c["AMERE2"], c["AMERF2"]
        rows.append([f"IPCA + {int(e['taxa'] * 100)}%", p(e["tetos"][1]), p(f_["tetos"][1]), p(e["tetos"][0])])
        if abs(e["taxa"] - 0.30) < 1e-9:
            hl2.update({(k + 1, j): "DCEBF7" for j in range(4)})
    dk.table(s, rows, x, y + 0.36, [1.6, 1.5, 1.5, 1.5], rowh=0.29, size=9.5, aligns=[L, C, C, C], hl=hl2)


# ---------------------------------------------------------------------------------------------- slides de precificação
def upd_preco(s, P):
    E, F = P["AMERE2"], P["AMERF2"]
    set_text(by_name(s, "TextBox 71"),
             f"A 40% do PU PAR, a TIR esperada é de {p(E['tir_esp'], 0)} (AMERE2) e {p(F['tir_esp'], 0)} (AMERF2); o preço-teto para 20% a.a. "
             + (f"é ~{p(E['max_esp'], 0)} do PU PAR" if p(F['max_esp'], 0) == p(E['max_esp'], 0) else f"é ~{p(F['max_esp'], 0)}-{p(E['max_esp'], 0)} do PU PAR"))
    set_text(by_name(s, "TextBox 72"),
             "Fonte | Precificação v11 (abas Resumo e Model). CDI pela curva DI × pré; default em 26/07/2027 e PD de 50%; dívida só alongada (sem haircut), "
             f"128% do CDI e duration de {E['dur']} anos, vendida a IPCA + 30% em 26/07/2029 ({p(E['rec_saida'])} do crédito). Adimplente até o vencimento.")
    gf = by_name(s, "Chart 74")
    cd = CategoryChartData()
    cd.categories = ["Adimplente", "Inadimplência", "Esperado"]
    cd.add_series("AMERE2", [E["tir_ad"], E["tir_def"], E["tir_esp"]])
    cd.add_series("AMERF2", [F["tir_ad"], F["tir_def"], F["tir_esp"]])
    gf.chart.replace_data(cd)
    t = by_name(s, "Table 73").table
    new = {"TIR no cenário de inadimplência": (p(E["tir_def"]), p(F["tir_def"])),
           "TIR esperada (50% de default)": (p(E["tir_esp"]), p(F["tir_esp"])),
           "MOIC esperado": (f"{E['moic']:.2f}x".replace(".", ","), f"{F['moic']:.2f}x".replace(".", ","))}
    seen = set()
    for r in range(len(t.rows)):
        lab = t.cell(r, 0).text.strip()
        if lab in new:
            for j, v in enumerate(new[lab], start=1):
                set_text_cell(t.cell(r, j), v)
            seen.add(lab)
    assert seen == set(new), f"linhas não encontradas: {set(new) - seen}"


def set_text_cell(cell, txt):
    runs = [r for para in cell.text_frame.paragraphs for r in para.runs]
    runs[0].text = txt
    for r in runs[1:]:
        r.text = ""


def fmt0(v):
    return f"{round(v * 100) + 0:.0f}%"


def fmt1(v):
    return f"{v * 100:.1f}%"


def move_highlight(t, src_row, dst_row, cols):
    """Troca a formatação (preenchimento e fonte) das células de duas linhas da tabela, mantendo o texto de cada uma."""
    for j in cols:
        a, b = t.cell(src_row, j)._tc, t.cell(dst_row, j)._tc
        ca, cb = copy.deepcopy(a), copy.deepcopy(b)
        par = a.getparent()
        par.replace(a, cb)
        b.getparent().replace(b, ca)


def swap_fmt(t, a, b):
    """Troca a formatação de duas células (a e b = (linha, coluna)), mantendo o texto de cada uma."""
    ta, tb = t.cell(*a)._tc, t.cell(*b)._tc
    ca, cb = copy.deepcopy(ta), copy.deepcopy(tb)
    ta.getparent().replace(ta, cb)
    tb.getparent().replace(tb, ca)


def upd_sens_adimp(s, P, ADI):
    """Tabela do cenário adimplente (slide de sensibilidades i/ii): preços de 10% a 40% do PU PAR, TIR rodando o modelo a cada preço."""
    t = by_name(s, "Table 5").table
    swap_fmt(t, (2, 5), (2, 7))                     # destaque de 40%: coluna 5 (grade 20%-50%) → coluna 7 (grade 10%-40%)
    for j, (q, v) in enumerate(ADI, start=1):
        set_text_cell(t.cell(1, j), fmt0(q))
        set_text_cell(t.cell(2, j), fmt1(v))


def upd_sens_rec(s, P):
    E = P["AMERE2"]
    set_text(by_name(s, "TextBox 8"), f"Cenário com default em jul/27, alongamento com haircut em jul/29 ({E['dur']} anos, 128% do CDI) e venda da dívida nova a IPCA + 30%")
    set_text(by_name(s, "TextBox 72"),
             "Fonte | Precificação v11, tabelas de dados das abas Model (adimplente: linha 59; default: linhas 63 a 70). Haircut = redução de face "
             f"na reestruturação; dívida nova a 128% do CDI, duration de {E['dur']} anos, vendida a IPCA + 30% ({p(E['px'])} da face) em 26/07/2029.")
    t = by_name(s, "Table 10").table
    set_text_cell(t.cell(0, 0), "TIR (% a.a.) com default em 2027")
    set_text_cell(t.cell(1, 1), fmt1(E["tir_def"]))
    set_text_cell(t.cell(2, 0), "Haircut na reestruturação")
    move_highlight(t, src_row=4, dst_row=2, cols=range(1, len(t.columns)))  # destaque do caso base: 30% de recovery (v5) → haircut 0%
    for r in range(3, len(t.rows)):                 # destaque de 40%: coluna 6 (grade 20%-50%) → coluna 8 (grade 10%-40%)
        swap_fmt(t, (r, 6), (r, 8))
    for j, q in enumerate(E["p_pr"], start=2):
        set_text_cell(t.cell(1, j), fmt0(q))
    for i, row in enumerate(E["rec_grid"]):
        set_text_cell(t.cell(2 + i, 1), fmt0(E["rec_rows"][i]))
        for j, v in enumerate(row):
            set_text_cell(t.cell(2 + i, 2 + j), fmt0(v))


def upd_sens_pd(s, P):
    E = P["AMERE2"]
    set_text(by_name(s, "TextBox 72"),
             "Fonte | Precificação v11, tabela de dados da aba Model AMERE2 (linhas 74 a 78). Default em 26/07/2027; recovery de saída de "
             f"{p(E['rec_saida'])} do crédito (dívida só alongada, sem haircut, a 128% do CDI por {E['dur']} anos, vendida a IPCA + 30%) recebido em 26/07/2029.")
    t = by_name(s, "Table 9").table
    set_text_cell(t.cell(1, 1), fmt1(E["tir_esp"]))
    for r in range(2, len(t.rows)):
        swap_fmt(t, (r, 6), (r, 8))
    for j, q in enumerate(E["p_pr"], start=2):
        set_text_cell(t.cell(1, j), fmt0(q))
    for i, row in enumerate(E["pd_grid"]):
        assert abs(float(t.cell(2 + i, 1).text.strip("%")) / 100 - E["pd_rows"][i]) < 1e-9
        for j, v in enumerate(row):
            set_text_cell(t.cell(2 + i, 2 + j), fmt1(v))


# ---------------------------------------------------------------------------------------------- recovery pré-RJ (refeito)
MEMO = os.path.join(CASE, "modelos", "Vision_Brazil_-_Americanas_memoria_recovery_RJ_2023.xlsx")


def slide_recovery(dk, s):
    """Recovery do credor pré-RJ na Opção II a preços de mercado na entrega (memória de cálculo da RJ de 2023),
    com o preço do plano ao lado: tabela componente a componente e ponte de R$ 1,00 até o recovery."""
    ws = openpyxl.load_workbook(MEMO, data_only=True).worksheets[0]
    D = lambda r, c=4: ws.cell(r, c).value
    f_sh, f_db, f_ca, f_ds = D(22), D(23), D(24), D(25)
    p_em, p_lk, bon, p_ex = D(29), D(30), D(31), D(32)
    pct_pu, deb_mkt = D(35), D(36)
    n_sh = D(40)
    v_sh, v_bn, v_db, v_ca, rec = D(41, 5), D(42, 5), D(43, 5), D(44, 5), D(45, 5)
    rec_plano = D(45)
    n_bn = n_sh * bon
    assert abs(n_sh * p_lk - v_sh) < 1e-6 and abs(n_bn * (p_lk - p_ex) - v_bn) < 1e-6 and abs(f_db * deb_mkt - v_db) < 1e-6
    assert abs(v_sh + v_bn + v_db + v_ca - rec) < 1e-9
    rv = lambda v: "R$ " + n(v, 3)
    r2 = lambda v: "R$ " + n(v, 2)
    clear(s)
    dk.prep(s, "Recovery do credor pré-RJ | pacote da Opção II",
            f"O plano anunciava {p(rec_plano)} de recovery, mas a mercado cada R$ 1,00 de crédito valia {rv(rec)} na entrega: "
            f"{rv(f_ds)} de deságio e {rv(f_sh - v_sh)} na queda da ação",
            "Fontes | Plano de RJ (cl. 5.1.2 e 6.2.6); DFP 2024, nota 1.1; B3 (AMER3 em 14/08/24; AMERF2 no balcão em 24/01/25); memória de cálculo do recovery "
            f"da RJ. Opção II estimada em R$ {n(D(18) / 1000, 1)} bi de créditos. Ação antes do grupamento de 100:1. AMERE2 sem negócio no início: preço da AMERF2.")
    rows = [["Por R$ 1,00 de crédito", "Face recebida", "Quantidade recebida", "Preço do plano", "× Preço de mercado na entrega", "= Valor a mercado"],
            ["Ações", rv(f_sh), f"{n(n_sh, 3)} ação ({rv(f_sh)} ÷ R$ 1,30)", "R$ 1,30", "R$ 0,33 (1º pregão após o lock-up, 14/08/24)", rv(v_sh)],
            ["Bônus de subscrição", "–", f"{n(n_bn, 3)} bônus (1 por 3 ações)", "–", "R$ 0,32 (R$ 0,33 − exercício de R$ 0,01)", rv(v_bn)],
            ["Debêntures (22ª emissão)", rv(f_db), f"{rv(f_db)} de VN (1 para 1)", "ao par",
             f"{r2(deb_mkt)} por R$ 1 de VN ({p(pct_pu)} do PU, 1º negócio, 24/01/25)", rv(v_db)],
            ["Dinheiro (recompra pro rata)", rv(f_ca), rv(f_ca), "R$ 1,00", "R$ 1,00", rv(v_ca)],
            ["Deságio", rv(f_ds), "–", "zero", "zero", "–"],
            ["Total = recovery", "R$ 1,000", "", f"{rv(rec_plano)} ({p(rec_plano)})", "", f"{rv(rec)} ({p(rec)})"]]
    dk.table(s, rows, 0.53, 1.5, [2.3, 1.1, 2.4, 1.45, 3.55, 1.45], rowh=0.34, size=9.5,
             styles=["h", "n", "n", "n", "n", "g", "t"], aligns=[L, C, C, C, C, C], hl={(6, 5): "DCEBF7"})
    # ponte
    vals = [1.0, f_ds, f_sh - v_sh, v_bn, f_db - v_db, rec]
    sign = ["", "−", "−", "+", "−", ""]
    small = [False, False, False, True, True, False]
    lev2 = 1 - f_ds - (f_sh - v_sh)
    base_ = [0, 1 - f_ds, lev2, lev2, rec, 0]
    cats = ["Crédito", "Deságio", "Ação: R$ 1,30\n→ R$ 0,33", "Bônus de\nsubscrição", "Debênture:\npar → R$ 0,41", "Recovery\na mercado"]
    cats = [c + (f"\n{sign[k]}R$ {n(vals[k], 3)}" if small[k] else "") for k, c in enumerate(cats)]
    gf = dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, cats, [("base", base_), ("valor", vals)], 0.53, 4.05, 7.5, 2.95,
                  title=f"De R$ 1,00 de crédito a {rv(rec)} de valor a mercado", colors=[WHITE, NAVY], fmt="0.00",
                  label_pos=XL_LABEL_POSITION.CENTER, gap=40, overlap=100, legend=False)
    sb, sv = gf.chart.plots[0].series
    sb.format.fill.background()
    color_labels(gf, [WHITE, WHITE], fmt='0.00', size=10, bold=True)
    sb.data_labels.number_format = ";;;"
    for k, col in enumerate([NAVY, RED, RED, GREEN, RED, MID]):
        pt = sv.points[k]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = col
        tf = pt.data_label.text_frame              # rótulo em texto: formato brasileiro e vazio nas barras pequenas
        tf.text = " " if small[k] else f"{sign[k]}R$ {n(vals[k], 3)}"
        for para in tf.paragraphs:
            for r in para.runs:
                r.font.size, r.font.bold, r.font.color.rgb = Pt(10), True, WHITE
        pt.data_label.position = XL_LABEL_POSITION.CENTER
    dk.card(s, 8.25, 4.15, 4.5, 2.85, "Como o valor foi calculado", [
        f"Pro rata da Opção II: {p(f_sh)} do crédito em ações, {p(f_db)} em debêntures e {p(f_ca)} em dinheiro; {p(f_ds)} de deságio",
        f"Ação subscrita a R$ 1,30 e vendável a R$ 0,33 após o lock-up: perda de {rv(f_sh - v_sh)}",
        f"Debênture pelo 1º negócio no secundário: {p(pct_pu)} do PU × PU ÷ VN inicial = {r2(deb_mkt)} por R$ 1 de face",
        f"Preço do plano (ação a R$ 1,30 e debênture ao par) = {p(rec_plano)}: é o recovery 'de face' que o plano anunciava"], size=9.5)


# ---------------------------------------------------------------------------------------------- main
def build(src, calc_path, cen_paths, tet_paths, adi_paths, out):
    P = calc(calc_path)
    CEN = [P] + [calc(c) for c in cen_paths]
    TET = [calc(c) for c in tet_paths]
    ADI = [(c["AMERE2"]["preco"], c["AMERE2"]["tir_ad"]) for c in map(calc, adi_paths)]
    H, R = h3s(), releases()
    work = tempfile.mkdtemp()
    struct, made, order = structure(src, work)
    prs = Presentation(struct)
    dk = Deck(prs)
    parts = dict(zip(order, prs.slides))
    new = [parts[m] for m in made]
    for s in new:
        clear(s)
    slide_nova(dk, new[0], H, R)
    slide_tamanho(dk, new[1], H, R)
    slide_passivo(dk, new[2], H)
    slide_saida(dk, new[3], P, CEN)
    slide_sens_saida(dk, new[4], P)
    slide_preco(dk, new[5], P, TET, ADI)
    slide_recovery(dk, parts["slide12.xml"])
    upd_preco(parts["slide13.xml"], P)
    upd_sens_rec(parts["slide14.xml"], P)
    upd_sens_adimp(parts["slide14.xml"], P, ADI)
    upd_sens_pd(parts["slide15.xml"], P)
    for i, s in enumerate(prs.slides, start=1):          # renumeração
        for sh in s.shapes:
            if sh.name == "Slide Number Placeholder 5":
                set_text(sh, str(i))
    prs.save(out)
    shutil.rmtree(work, ignore_errors=True)
    print("ok", out, "| novos:", made)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default=SRC)
    ap.add_argument("--calc", required=True)
    ap.add_argument("--cen", nargs="+", required=True, help="cópias recalculadas com haircut de 10%, 20% e 30%")
    ap.add_argument("--tetos", nargs="+", required=True, help="cópias recalculadas com taxa de saída de 20% a 40% (preço-teto)")
    ap.add_argument("--adimp", nargs="+", required=True, help="cópias recalculadas com preço de 10% a 40% (TIR adimplente)")
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    build(a.src, a.calc, a.cen, a.tetos, a.adimp, a.out)
