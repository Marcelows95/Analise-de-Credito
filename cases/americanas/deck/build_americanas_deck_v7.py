"""Deck v7 da Americanas: igual ao v6, com a dívida reestruturada a 128% do CDI (precificação v8) em vez de IPCA + 20%.

Parte do v5 (editado pelo usuário) e
  1. insere três slides de antes × depois da RJ (a nova Americanas, tamanho e passivo) depois do slide de opções da Classe III;
  2. insere um slide do novo cenário de saída (reestruturação a 30% de recovery, 128% do CDI, duration de 7 anos,
     vendida a IPCA + 30% no dia seguinte) antes da precificação;
  3. atualiza os slides de precificação e sensibilidades com a precificação v8;
  4. renumera as páginas.

Uso:
    PPTX_SKILL=<dir do skill pptx> python3 build_americanas_deck_v7.py --calc <v8 recalculada.xlsx> [--src v5.pptx] [--out v7.pptx]

--calc: cópia da precificação v8 recalculada (LibreOffice ou Excel), pois a v8 salva pelo openpyxl não traz valores em cache.
"""
import argparse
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
OUT = os.path.join(HERE, "VisionBrazil_Americanas_v7.pptx")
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
            "cred": g("D52"), "saida": g("D61"), "px": g("D59"), "rec_saida": g("D60"), "pct_cdi": g("D56"),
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
    """Duplica o slide 9 (moldura de conteúdo) quatro vezes: três após o slide 5 e um após o slide 12."""
    skill = os.environ.get("PPTX_SKILL")
    if not skill:
        raise SystemExit("defina PPTX_SKILL com o diretório do skill pptx (scripts/add_slide.py)")
    un = os.path.join(work, "un")
    zipfile.ZipFile(src).extractall(un)
    add = os.path.join(skill, "scripts", "add_slide.py")
    made = []
    for after in ("slide5.xml", None, None, "slide12.xml"):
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
            "(precificação v8 e cupom de out/26).")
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


def slide_saida(dk, s, P):
    E, F = P["AMERE2"], P["AMERF2"]
    px = E["px"]
    dk.prep(s, "Cenário de saída | reestruturação da dívida",
            f"Dívida nova de 30% do crédito a 128% do CDI (≈ IPCA + {p(E['cup_ipca'], 1)}) e 7 anos; vendida a IPCA + 30%, vale "
            f"{p(px, 0)} da face: {p(E['rec_saida'], 1)} do crédito",
            "Fonte | Precificação v8 (abas Model, linhas 46 a 66). Crédito no default = PU PAR em 26/07/2027 (principal + juros). Dívida nova com juros "
            "capitalizados e bullet; CDI e inflação forward de jul/29 a jul/36 pelas ETTJ pré e IPCA da ANBIMA (aba IPCA). Preço = ((1 + cupom) ÷ "
            "((1 + inflação fwd) × 1,30))^7. Venda na data da reestruturação (default + 24 meses).")
    # cascata por R$ 100 de crédito
    face = 0.30 * 100
    val = face * px
    cats = ["Crédito no\ndefault", "Deságio\nda RJ", "Face da\ndívida nova", "Desconto a\nIPCA + 30%", "Valor de\nsaída"]
    vis = [100, 100 - face, face, face - val, val]
    inv = [0, face, 0, val, 0]
    gf = dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, cats, [("base", inv), ("valor", vis)], 0.53, 1.5, 6.3, 5.45,
                  title="Por R$ 100 de crédito no default | R$", colors=[WHITE, NAVY], fmt='#,##0.0;;;',
                  label_pos=XL_LABEL_POSITION.INSIDE_END, gap=45, overlap=100, legend=False)
    sb, sv = gf.chart.plots[0].series
    sb.format.fill.background()
    color_labels(gf, [WHITE, WHITE], fmt="#,##0.0;;;", size=11, bold=True)
    sb.data_labels.number_format = ";;;"
    for i, col in enumerate([NAVY, RED, MID, RED, GREEN]):
        pt = sv.points[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = col

    x = 7.05
    dk.text(s, "Premissas e valores por debênture", x, 1.5, 5.7, 0.3, 12, NAVY, bold=True)
    rows = [["", "AMERE2", "AMERF2"],
            ["Data do default", "26/07/2027", "26/07/2027"],
            ["Reestruturação e venda (+24 meses)", "26/07/2029", "26/07/2029"],
            ["Crédito no default (R$/deb.)", n(E["cred"], 2), n(F["cred"], 2)],
            ["Recovery: face da dívida nova", "30,0%", "30,0%"],
            ["Remuneração | duration", "128% do CDI | 7 anos", "128% do CDI | 7 anos"],
            ["CDI fwd | inflação fwd (jul/29-jul/36)", f"{p(E['cdi_fwd'])} | {p(E['inf'])}", f"{p(F['cdi_fwd'])} | {p(F['inf'])}"],
            ["Cupom efetivo (equivalente IPCA +)", f"{p(E['cup'])} ({p(E['cup_ipca'])})", f"{p(F['cup'])} ({p(F['cup_ipca'])})"],
            ["Taxa de venda no dia seguinte", "IPCA + 30%", "IPCA + 30%"],
            ["Preço da dívida nova (% da face)", p(px), p(F["px"])],
            ["Recovery de saída (% do crédito)", p(E["rec_saida"]), p(F["rec_saida"])],
            ["Valor recebido na saída (R$/deb.)", n(E["saida"], 2), n(F["saida"], 2)],
            ["TIR no default (compra a 40%)", p(E["tir_def"]), p(F["tir_def"])]]
    st = ["h"] + ["n"] * 8 + ["n", "t", "b", "b"]
    dk.table(s, rows, x, 1.85, [2.75, 1.47, 1.47], rowh=0.26, size=9, styles=st, aligns=[L, C, C])
    dk.text(s, "Recovery de saída (% do crédito) | taxa de venda × remuneração", x, 5.42, 5.7, 0.3, 12, NAVY, bold=True)
    taxas, pcts = [0.25, 0.30, 0.35], [1.10, 1.28, 1.50]
    cdi_d = (1 + E["cdi_fwd"]) ** (1 / 252) - 1
    rows2 = [["Taxa de venda \\ remuneração"] + [f"{round(k * 100)}% do CDI" for k in pcts]]
    hl = {}
    for i, t in enumerate(taxas):
        rows2.append([f"IPCA + {int(t * 100)}%"] + [p(0.30 * (((1 + k * cdi_d) ** 252) / ((1 + E["inf"]) * (1 + t))) ** 7) for k in pcts])
        if t == 0.30:
            hl[(i + 1, 2)] = "DCEBF7"
    dk.table(s, rows2, x, 5.78, [2.75, 0.98, 0.98, 0.98], rowh=0.26, size=9, aligns=[L, C, C, C], hl=hl)


# ---------------------------------------------------------------------------------------------- slides de precificação
def upd_preco(s, P):
    E, F = P["AMERE2"], P["AMERF2"]
    set_text(by_name(s, "TextBox 71"),
             f"A 40% do PU PAR, a TIR esperada é de {p(E['tir_esp'], 0)} (AMERE2) e {p(F['tir_esp'], 0)} (AMERF2); o preço-teto para 20% a.a. "
             + (f"é ~{p(E['max_esp'], 0)} do PU PAR" if p(F['max_esp'], 0) == p(E['max_esp'], 0) else f"é ~{p(F['max_esp'], 0)}-{p(E['max_esp'], 0)} do PU PAR"))
    set_text(by_name(s, "TextBox 72"),
             "Fonte | Precificação v8 (abas Resumo e Model). CDI pela curva DI × pré; default em 26/07/2027 e PD de 50%; dívida reestruturada com face de "
             f"30% do crédito, 128% do CDI e duration de 7 anos, vendida a IPCA + 30% em 26/07/2029 ({p(E['rec_saida'])} do crédito). Adimplente até o vencimento.")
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


def upd_sens_rec(s, P):
    E = P["AMERE2"]
    set_text(by_name(s, "TextBox 8"), "Cenário com default em jul/27, reestruturação em jul/29 e venda da dívida nova a IPCA + 30%")
    set_text(by_name(s, "TextBox 72"),
             "Fonte | Precificação v8, tabelas de dados das abas Model (adimplente: linha 59; default: linhas 63 a 70). Recovery = face da dívida nova ÷ "
             f"crédito no default; dívida nova a 128% do CDI, duration de 7 anos, vendida a IPCA + 30% ({p(E['px'])} da face) em 26/07/2029.")
    t = by_name(s, "Table 10").table
    set_text_cell(t.cell(0, 0), "TIR (% a.a.) com default em 2027")
    set_text_cell(t.cell(1, 1), fmt1(E["tir_def"]))
    set_text_cell(t.cell(2, 0), "Recovery (face da dívida nova)")
    for i, row in enumerate(E["rec_grid"]):
        assert abs(float(t.cell(2 + i, 1).text.strip("%")) / 100 - E["rec_rows"][i]) < 1e-9
        for j, v in enumerate(row):
            set_text_cell(t.cell(2 + i, 2 + j), fmt0(v))


def upd_sens_pd(s, P):
    E = P["AMERE2"]
    set_text(by_name(s, "TextBox 72"),
             "Fonte | Precificação v8, tabela de dados da aba Model AMERE2 (linhas 74 a 78). Default em 26/07/2027; recovery de saída de "
             f"{p(E['rec_saida'])} do crédito (face de 30% a 128% do CDI, duration de 7 anos, vendida a IPCA + 30%) recebido em 26/07/2029.")
    t = by_name(s, "Table 9").table
    set_text_cell(t.cell(1, 1), fmt1(E["tir_esp"]))
    for i, row in enumerate(E["pd_grid"]):
        assert abs(float(t.cell(2 + i, 1).text.strip("%")) / 100 - E["pd_rows"][i]) < 1e-9
        for j, v in enumerate(row):
            set_text_cell(t.cell(2 + i, 2 + j), fmt1(v))


# ---------------------------------------------------------------------------------------------- recovery pré-RJ (refeito)
PX5 = os.path.join(CASE, "modelos", "base", "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v5_ajustado.xlsx")


def slide_recovery(dk, s):
    """Recovery do credor pré-RJ na Opção II: memória de cálculo componente a componente e ponte de R$ 1,00 até o recovery."""
    ws = openpyxl.load_workbook(PX5, data_only=True)["Recovery RJ"]
    RC = lambda r, c=3: ws.cell(r, c).value
    f_sh, f_db, f_ca, f_ds = RC(61), RC(62), RC(63), RC(64)
    p_em, p_lk, p_ex, bon = RC(55, 4) / 100, RC(58, 4) / 100, RC(57, 4) / 100, RC(56, 4)
    n_sh = f_sh / p_em
    n_bn = n_sh * bon
    dbE, dbF = RC(22, 3), RC(22, 4)
    v_sh, v_bn, v_dE, v_dF, v_ca = RC(66), RC(67), RC(68, 3), RC(68, 4), RC(69)
    recE, recF = RC(70, 3), RC(70, 4)
    assert abs(n_sh * p_lk - v_sh) < 1e-6 and abs(n_bn * (p_lk - p_ex) - v_bn) < 1e-6 and abs(f_db * dbE - v_dE) < 1e-6
    r2 = lambda v: "R$ " + n(v, 2)
    rv = lambda v: "R$ " + n(v, 3)          # valores por R$ 1,00 de crédito com três casas (diferença entre as séries)
    r3 = lambda v: n(v, 3)
    clear(s)
    dk.prep(s, "Recovery do credor pré-RJ | pacote da Opção II",
            f"Cada R$ 1,00 de crédito virou ações, bônus, debêntures e dinheiro que valiam {r2(recE)} na entrega: perdeu {r2(f_ds)} no deságio "
            f"e {r2(f_sh - v_sh)} na queda da ação",
            "Fontes | Plano de RJ (cl. 5.1.2 e 6.2.6.1 a 6.2.6.4); DFP 2024, nota 1.1; B3 (AMER3, 14/08/2024); Precificação v5, aba Recovery RJ. "
            f"Créditos da Opção II estimados em R$ {n(RC(54, 4) / 1000, 1)} bi pela movimentação da dívida (leilão reverso a 70% de desconto). "
            "Preços da ação antes do grupamento de 100:1.")
    rows = [["Por R$ 1,00 de crédito", "Face recebida", "Quantidade recebida", "× Preço na entrega", "= Banco (AMERE2)", "= Debenturista (AMERF2)"],
            ["Ações", rv(f_sh), f"{r3(n_sh)} ação ({rv(f_sh)} ÷ R$ 1,30)", f"R$ 0,33 (1º pregão pós lock-up)", rv(v_sh), rv(v_sh)],
            ["Bônus de subscrição", "–", f"{r3(n_bn)} bônus (1 por 3 ações)", f"R$ 0,32 (R$ 0,33 − exercício R$ 0,01)", rv(v_bn), rv(v_bn)],
            ["Debêntures (22ª emissão)", rv(f_db), f"{rv(f_db)} de VN (1 para 1)", f"{r2(dbE)} / {r2(dbF)} por R$ 1 de VN (IPCA + 20%)", rv(v_dE), rv(v_dF)],
            ["Dinheiro (recompra pro rata)", rv(f_ca), rv(f_ca), "R$ 1,00", rv(v_ca), rv(v_ca)],
            ["Deságio", rv(f_ds), "–", "zero", "–", "–"],
            ["Total = recovery na entrega", "R$ 1,000", "", "", f"{rv(recE)} ({p(recE)})", f"{rv(recF)} ({p(recF)})"]]
    dk.table(s, rows, 0.53, 1.5, [2.45, 1.15, 2.45, 3.0, 1.5, 1.7], rowh=0.34, size=9.5,
             styles=["h", "n", "n", "n", "n", "g", "t"], aligns=[L, C, C, C, C, C])
    # ponte (banco)
    lev = [1.0, 1 - f_ds]
    lev.append(lev[-1] - (f_sh - v_sh))
    lev.append(lev[-1] + v_bn)
    lev.append(lev[-1] - (f_db - v_dE))
    small = [False, False, False, True, True, False]
    sign = ["", "−", "−", "+", "−", ""]
    vals = [1.0, f_ds, f_sh - v_sh, v_bn, f_db - v_dE, recE]
    cats = ["Crédito", "Deságio", "Ação: R$ 1,30\n→ R$ 0,33", "Bônus de\nsubscrição", "Debênture a\nIPCA + 20%", "Recovery\n(banco)"]
    cats = [c + (f"\n{sign[i]}R$ {n(vals[i], 3)}" if small[i] else "") for i, c in enumerate(cats)]
    base_ = [0, lev[1], lev[2], lev[2], lev[4], 0]
    vis = [1.0, f_ds, f_sh - v_sh, v_bn, f_db - v_dE, recE]
    gf = dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, cats, [("base", base_), ("valor", vis)], 0.53, 4.05, 7.5, 2.95,
                  title=f"De R$ 1,00 de crédito a {rv(recE)} de valor | banco (AMERE2)", colors=[WHITE, NAVY], fmt="0.00",
                  label_pos=XL_LABEL_POSITION.CENTER, gap=40, overlap=100, legend=False)
    sb, sv = gf.chart.plots[0].series
    sb.format.fill.background()
    color_labels(gf, [WHITE, WHITE], fmt='"R$ "0.00', size=10, bold=True)
    sb.data_labels.number_format = ";;;"
    for i, col in enumerate([NAVY, RED, RED, GREEN, RED, MID]):
        pt = sv.points[i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = col
        tf = pt.data_label.text_frame              # rótulo em texto: formato brasileiro e vazio nas barras pequenas
        tf.text = " " if small[i] else f"{sign[i]}R$ {n(vals[i], 3)}"
        for para in tf.paragraphs:
            for r in para.runs:
                r.font.size, r.font.bold, r.font.color.rgb = Pt(10), True, WHITE
        pt.data_label.position = XL_LABEL_POSITION.CENTER
    dk.card(s, 8.25, 4.15, 4.5, 2.85, "Como o valor foi calculado", [
        f"Pro rata da Opção II: {p(f_sh)} do crédito em ações, {p(f_db)} em debêntures e {p(f_ca)} em dinheiro; {p(f_ds)} de deságio",
        f"Ação subscrita a R$ 1,30 e vendável a R$ 0,33 após o lock-up: perda de {r2(f_sh - v_sh)}",
        f"Debênture: fluxo contratual (128% do CDI) a IPCA + 20%; R$ 1 vale {r2(dbE)} na prioritária e {r2(dbF)} na simples",
        "Única diferença entre as colunas: bancos receberam a AMERE2; debenturistas e bondholders, a AMERF2"], size=9.5)


# ---------------------------------------------------------------------------------------------- main
def build(src, calc_path, out):
    P = calc(calc_path)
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
    slide_saida(dk, new[3], P)
    slide_recovery(dk, parts["slide12.xml"])
    upd_preco(parts["slide13.xml"], P)
    upd_sens_rec(parts["slide14.xml"], P)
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
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    build(a.src, a.calc, a.out)
