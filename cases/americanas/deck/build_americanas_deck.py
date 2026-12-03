"""Deck de comitê da Americanas (debêntures da 22ª emissão) no padrão Vision Brazil (decks Oncoclínicas / Raízen).

Foco nas debêntures e nos preços de aquisição, não no balanço. Roteiro:
  1. Overview da companhia  2. Overview da RJ  3. Plano (classe III e novas debêntures)  4. Causas da crise e momento atual
  5. Debêntures emitidas e secundário  6. Recovery do credor pré-RJ  7. Precificação e retorno (AMERE2 e AMERF2)
  Anexo: DRE, balanço e fluxo de caixa históricos; metodologia e fontes.

Uso:
    PPTX_SKILL=<dir do skill pptx> python3 build_americanas_deck.py [--px <precificação v3 ajustada.xlsx>] [--out deck.pptx]

Reaproveita as classes de slide do deck da Raízen (cases/raizen/deck/build_raizen_deck.py) e o template Alliança v5 (fora do git).
Os números de recovery e precificação vêm dos valores calculados (cache do Excel) da planilha de precificação v3 ajustada pelo usuário.
"""
import argparse
import csv
import datetime as dt
import importlib.util
import os
import tempfile

import openpyxl
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
from pptx.chart.data import BubbleChartData
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu

HERE = os.path.dirname(os.path.abspath(__file__))
CASE = os.path.abspath(os.path.join(HERE, ".."))
ROOT = os.path.abspath(os.path.join(CASE, "..", ".."))

_spec = importlib.util.spec_from_file_location("rz", os.path.join(ROOT, "cases", "raizen", "deck", "build_raizen_deck.py"))
rz = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(rz)
Deck, structure, br = rz.Deck, rz.structure, rz.br
NAVY, GREY, TXT, LIGHT, LBLUE, MID, GREEN, RED, WHITE = rz.NAVY, rz.GREY, rz.TXT, rz.LIGHT, rz.LBLUE, rz.MID, rz.GREEN, rz.RED, rz.WHITE
PALE = RGBColor(0xA9, 0xC4, 0xE0)
L, C = PP_ALIGN.LEFT, PP_ALIGN.CENTER

PX = os.path.join(CASE, "modelos", "base", "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v3_ajustado.xlsx")
H3S = os.path.join(CASE, "modelos", "Americanas_historico_3_demonstracoes.xlsx")
REL = os.path.join(CASE, "dados", "americanas_releases.csv")
EVT = os.path.join(CASE, "dados", "americanas_22a_eventos.csv")
NEG = os.path.join(CASE, "dados", "americanas_22a_negocios_secundario.csv")


BAND = RGBColor(0xF2, 0xF2, 0xF2)
SKY = RGBColor(0x5B, 0x9B, 0xD5)
OGREEN = RGBColor(0x1E, 0x8E, 0x4E)
MESES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]
CDI_CSV = os.path.join(CASE, "dados", "bcb_cdi_ptax_diario.csv")
VN0 = {"AMERE2": (79.462165, 12442937), "AMERF2": (102.189090, 4827464)}


def mlab(d):
    return f"{MESES[d.month - 1]}/{str(d.year)[2:]}"


def otl(dk, s, steps, x, y, w, states):
    """Linha do tempo no padrão Oncoclínicas: d = realizado (navy), now = etapa atual (verde, data em destaque), f = futuro (azul)."""
    n = len(steps)
    step = w / (n - 1)
    ln = s.shapes.add_connector(1, Inches(x), Inches(y + 0.17), Inches(x + w + 0.35), Inches(y + 0.17))
    ln.line.color.rgb = NAVY
    ln.line.width = Pt(1.5)
    ln.line._get_or_add_ln().append(etree.fromstring('<a:tailEnd xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" type="triangle"/>'))
    for i, ((lab, dt), st) in enumerate(zip(steps, states)):
        cx = x + i * step
        col = {"d": NAVY, "now": OGREEN, "f": SKY}[st]
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.17), Inches(y), Inches(0.34), Inches(0.34))
        c.fill.solid()
        c.fill.fore_color.rgb = col
        c.line.fill.background()
        c.shadow.inherit = False
        tf = c.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(0)
        p = tf.paragraphs[0]
        p.alignment = C
        r = p.add_run()
        r.text = str(i + 1)
        r.font.size, r.font.bold, r.font.name = Pt(10), True, "Arial"
        r.font.color.rgb = WHITE
        dk.text(s, lab, cx - 0.72, y + 0.45, 1.44, 0.45, 9.5, NAVY, bold=True, align=C)
        if st == "now":
            b = dk.box(s, cx - 0.68, y + 0.9, 1.36, 0.3, RGBColor(0xEA, 0xF6, 0xEE), line=OGREEN)
        dk.text(s, dt, cx - 0.72, y + 0.95, 1.44, 0.25, 9, TXT, align=C)


def bracket(s, x0, x1, y, label):
    """Colchete tracejado acima da linha do tempo ligando duas etapas (padrão Oncoclínicas)."""
    for (a, b, c_, d) in ((x0, y, x1, y), (x0, y, x0, 3.05 if y > 2.0 else 2.05), (x1, y, x1, 3.05 if y > 2.0 else 2.05)):
        ln = s.shapes.add_connector(1, Inches(a), Inches(b), Inches(c_), Inches(d))
        ln.line.color.rgb = NAVY
        ln.line.width = Pt(1)
        ln.line.dash_style = MSO_LINE.DASH
    tb = s.shapes.add_textbox(Inches(x0 + 0.1), Inches(y - 0.27), Inches(x1 - x0 - 0.2), Inches(0.25))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(0)
    p = tf.paragraphs[0]
    p.alignment = C
    r = p.add_run()
    r.text = label
    r.font.size, r.font.name, r.font.italic = Pt(9), "Arial", True
    r.font.color.rgb = GREY


def deb_hist(evt):
    """PU (VNU + juros) por debênture pelo CDI diário (128%) desde o início da rentabilidade, menos os eventos liquidados."""
    cdi = {}
    for r in csv.DictReader(open(CDI_CSV, encoding="utf-8")):
        if r["cdi_pct_ad"]:
            cdi[r["data"]] = float(r["cdi_pct_ad"])
    ev = {}
    for e in evt:
        if e["status"] == "liquidado":
            ev[(e["papel"], e["data"])] = ev.get((e["papel"], e["data"]), 0) + float(e["pu_evento_rs"])
    out = {}
    for p, (v, q) in VN0.items():
        path = {}
        for d in sorted(cdi):
            if d <= "2024-09-25":
                continue
            v *= 1 + 1.28 * cdi[d] / 100
            v -= ev.get((p, d), 0)
            path[d] = v
        out[p] = path
    return out


def wl(gf, idx, fmt="#,##0;;;"):
    """Rótulos brancos e centralizados nas séries escuras de um gráfico empilhado."""
    for i in idx:
        dl = gf.chart.plots[0].series[i].data_labels
        dl.show_value = True
        dl.number_format = fmt
        dl.number_format_is_linked = False
        dl.font.size = Pt(8)
        dl.font.color.rgb = WHITE
        dl.position = XL_LABEL_POSITION.CENTER
    return gf


def low(gf):
    gf.chart.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
    return gf


def pct(v, d=1):
    return br(v, d, pct=True)


def load(px):
    D = {}
    wb = openpyxl.load_workbook(px, data_only=True)
    D["res"] = wb["Resumo"]
    D["E"], D["F"], D["rec"] = wb["Model AMERE2"], wb["Model AMERF2"], wb["Recovery RJ"]
    h = openpyxl.load_workbook(H3S, data_only=True)["3 Demonstrações"]
    cols = {h.cell(5, c).value: c for c in range(4, 13) if h.cell(5, c).value}
    lab = {}
    for r in range(8, h.max_row + 1):
        v = h.cell(r, 2).value
        if v and v not in lab:
            lab[v] = r
        elif v:
            lab[v + "#2"] = r
    D["h"], D["hcols"], D["hrows"] = h, cols, lab
    rel = {}
    for r in csv.DictReader(open(REL, encoding="utf-8")):
        rel[(r["item"], r["periodo"])] = float(r["valor_rs_mm"])
    D["rel"] = rel
    D["evt"] = list(csv.DictReader(open(EVT, encoding="utf-8")))
    # ---- debêntures: histórico de PU, saldo, pagamentos realizados e projetados
    H = deb_hist(D["evt"])
    days = sorted(H["AMERE2"])
    me = {}
    for d in days:
        me[d[:7]] = d
    pu = [("set/24", 79.462165, 102.189090)]
    for k in sorted(me):
        if k == "2024-09":
            continue
        d = me[k]
        dd = dt.date(int(d[:4]), int(d[5:7]), int(d[8:]))
        pu.append((mlab(dd) if dd.month in (3, 6, 9, 12) else " " * dd.month, H["AMERE2"][d], H["AMERF2"][d]))
    D["pu"] = pu
    sq = [("set/24", 79.462165 * VN0["AMERE2"][1] / 1e6, 102.189090 * VN0["AMERF2"][1] / 1e6)]
    for k in sorted(me):
        if (k[5:7] in ("12", "03", "06", "09") or k == max(me)) and k != "2024-09":
            d = me[k]
            dd = dt.date(int(d[:4]), int(d[5:7]), int(d[8:]))
            sq.append((mlab(dd), H["AMERE2"][d] * VN0["AMERE2"][1] / 1e6, H["AMERF2"][d] * VN0["AMERF2"][1] / 1e6))
    D["saldo_q"] = sq
    D["saldo_hoje"] = sq[-1][1] + sq[-1][2]
    D["vnu_pc"] = {p: H[p]["2026-07-24"] for p in VN0}
    tri = lambda d: f"{(d.month - 1) // 3 + 1}T{str(d.year)[2:]}"
    pag, tot, jinc = {}, {p: {"am": 0.0, "jr": 0.0} for p in VN0}, {p: 0.0 for p in VN0}
    for e in D["evt"]:
        if e["papel"] not in VN0 or e["status"] == "previsto":
            continue
        d = dt.date.fromisoformat(e["data"])
        v = float(e["pu_evento_rs"])
        if e["tipo"] == "juros_incorporado":
            jinc[e["papel"]] += v
            continue
        k = "am" if e["tipo"] == "amort_extra" else "jr"
        mm = v * VN0[e["papel"]][1] / 1e6
        tot[e["papel"]][k] += mm
        pag.setdefault(tri(d), {"am": 0.0, "jr": 0.0, "jp": 0.0, "o": d})[k] += mm
    princ = {}
    for p, ws in (("AMERE2", D["E"]), ("AMERF2", D["F"])):
        q = VN0[p][1]
        for c in range(7, ws.max_column + 1):
            d = ws.cell(3, c).value
            if d is None:
                continue
            j = -(ws.cell(23, c).value or 0) * q / 1e5 / 1e6
            a = -(ws.cell(19, c).value or 0) * q / 1e5 / 1e6
            if a:
                princ[p] = a
            if j and d.date() > dt.date(2026, 12, 3):
                pag.setdefault(tri(d), {"am": 0.0, "jr": 0.0, "jp": 0.0, "o": d.date()})["jp"] += j
    D["pag"] = [(k, v) for k, v in sorted(pag.items(), key=lambda kv: kv[1]["o"])]
    D["tot"], D["jinc"], D["princ"] = tot, jinc, princ
    # ---- FCFF (base em três demonstrações + releases)
    h, hc, hr = D["h"], D["hcols"], D["hrows"]
    cols = ["2022A", "2023A", "2024A", "2025A", "1T26", "2T26", "3T26", "9M26"]
    relk = {"2022A": "2022", "2023A": "2023", "2024A": "2024", "2025A": "2025", "1T26": "1T26", "2T26": "2T26", "3T26": "3T26", "9M26": "9M26"}
    g = lambda lab, c: h.cell(hr[lab], hc[c]).value if c in hc and h.cell(hr[lab], hc[c]).value is not None else None
    fc = {k: {} for k in ("rl", "eaj", "arr", "ex16", "cfo", "jur", "capex", "lease", "fcff", "caixa", "div", "dl")}
    for c in cols:
        rk = relk[c]
        fc["rl"][c] = br(g("Receita operacional líquida", c), 0)
        fc["eaj"][c] = br(rel.get(("eaj", rk)), 0)
        fc["arr"][c] = br(rel.get(("arr", rk)), 0)
        fc["ex16"][c] = br(rel.get(("eaj_x16", rk)), 0)
        cfo, jur = g("Caixa líquido das atividades operacionais", c), g("Juros pagos sobre empréstimos e debêntures", c)
        capex, lease = g("Aquisição de imobilizado e intangível", c), g("Pagamentos de passivo de arrendamento", c)
        fc["cfo"][c], fc["jur"][c], fc["capex"][c], fc["lease"][c] = br(cfo, 0), br(-jur, 0), br(capex, 0), br(lease, 0)
        f = cfo - jur + capex + lease
        fc["fcff"][c] = br(f, 0)
        bpc = "3T26" if c == "9M26" else c
        cx = (g("Caixa e equivalentes de caixa", bpc) or 0) + (g("Títulos e valores mobiliários", bpc) or 0) + (g("Títulos e valores mobiliários#2", bpc) or 0)
        dv = g("Dívida bruta (empréstimos + debêntures, CP + LP)", bpc)
        fc["caixa"][c], fc["div"][c], fc["dl"][c] = br(cx, 0), br(dv, 0), br(dv - cx, 0)
    D["fc"], D["fc_cols"] = fc, cols
    D["fc_rows"] = [("Receita líquida", "rl", "n"), ("EBITDA ajustado", "eaj", "b"), ("(−) Arrendamentos", "arr", "n"),
                    ("EBITDA ajustado ex-IFRS 16", "ex16", "b"), ("Caixa operacional", "cfo", "n"), ("(+) Juros de dívida pagos", "jur", "n"),
                    ("(−) Capex", "capex", "n"), ("(−) Arrendamentos pagos (principal)", "lease", "n"), ("FCFF", "fcff", "t"),
                    ("Caixa e TVM (fim do período)", "caixa", "n"), ("Dívida bruta", "div", "n"), ("Dívida líquida", "dl", "t")]
    j27 = sum(v["jp"] for k, v in D["pag"] if k.endswith("27")) + 2.462284 * 1404158 * 4 / 1e6
    D["j27"] = j27
    D["fcff_chart"] = [(c.replace("A", ""), float(fc["fcff"][c].replace(".", "").replace("(", "-").replace(")", ""))) for c in ("2022A", "2023A", "2024A", "2025A", "9M26")] + \
                      [("Juros 2027E", -j27)]
    # ---- pacote da Opção II por preço da ação (AMERE2)
    rc = D["rec"]
    sh, bon, ex, deb = rc.cell(58, 3).value, rc.cell(50, 4).value, rc.cell(51, 4).value, rc.cell(61, 3).value
    pk = []
    for lab, pr in ((f"Hoje R$ {br(rc.cell(55, 4).value / 100, 3)}", rc.cell(55, 4).value), ("R$ 0,05 (mín. 26/08/24)", 5), ("R$ 0,14 (15/08/24)", 14),
                    ("R$ 0,33 (14/08/24, base)", 33), ("R$ 0,69 (12/07/24)", 69), ("R$ 1,30 (emissão)", 130)):
        pk.append((lab, sh * pr, max(0.0, sh * bon * (pr - ex)), deb))
    D["pacote"] = pk
    # ---- negócios no secundário (B3, arquivo Historico_AMERF2_AMERE2.xlsx)
    sec = {}
    for r in csv.DictReader(open(NEG, encoding="utf-8")):
        sec.setdefault(r["papel"], []).append(r)
    D["sec"] = {}
    for p_, rr in sec.items():
        months = [dt.date(2025 + i // 12, i % 12 + 1, 1) for i in range(24)]
        m = {k: [0, 0, 0.0, 0.0, 9.0, 0.0] for k in months}
        tr = []
        for r in rr:
            d = dt.date.fromisoformat(r["data"])
            q, v, pu_, pc = int(r["quantidade"]), float(r["volume_rs"]), float(r["pu_dia_rs"]), float(r["pct_pu"])
            a = m[dt.date(d.year, d.month, 1)]
            a[0] += 1; a[1] += q; a[2] += v; a[3] += q * pu_; a[4] = min(a[4], pc); a[5] = max(a[5], pc)
            tr.append((d, q, pc, v))
        yr = {}
        for k, a in m.items():
            y_ = yr.setdefault(k.year, [0, 0, 0.0, 0.0])
            for i in range(4):
                y_[i] += a[i]
        last_d = max(t[0] for t in tr)
        ld = [t for t in tr if t[0] == last_d]
        D["sec"][p_] = {"m": [(mlab(k), a[1], (a[2] / a[3]) if a[3] else None) for k, a in m.items()], "tr": tr,
                        "y": {k: (v[0], v[1], v[2], v[2] / v[3] if v[3] else None) for k, v in yr.items()},
                        "last": (last_d, sum(t[3] for t in ld) / sum(t[1] * t[3] / t[2] / t[1] for t in ld) if ld else None,
                                 sum(t[1] for t in ld), sum(t[3] for t in ld)),
                        "min": min(t[2] for t in tr), "max": max(t[2] for t in tr), "n": len(tr)}
    return D


def build(template, px, out):
    D = load(px)
    SE, SF = D["sec"]["AMERE2"], D["sec"]["AMERF2"]
    res, E, F, rec, rel = D["res"], D["E"], D["F"], D["rec"], D["rel"]
    R = lambda r, c=3: res.cell(r, c).value          # Resumo: C = AMERE2, D = AMERF2
    RC = lambda r, c: rec.cell(r, c).value           # Recovery RJ
    N_CONTENT, N_APP = 19, 4
    work = tempfile.mkdtemp()
    base = structure(template, N_CONTENT, N_APP, work)
    prs = Presentation(base)
    dk = Deck(prs)
    slides = list(prs.slides)
    cover, content, app_content = slides[0], slides[1:1 + N_CONTENT], slides[2 + N_CONTENT:2 + N_CONTENT + N_APP]
    it = iter(content + app_content)

    # ------------------------------------------------------------------ capa
    for sh in cover.shapes:
        if sh.name == "CaixaDeTexto 7":
            runs = [r for p in sh.text_frame.paragraphs for r in p.runs]
            texts = ["Americanas", "Debêntures da 22ª emissão: recovery e precificação"]
            for i, r in enumerate(runs):
                r.text = texts[i] if i < len(texts) else ""
        if sh.name == "CaixaDeTexto 2":
            rr = [r for p in sh.text_frame.paragraphs for r in p.runs]
            for i, r in enumerate(rr):
                r.text = "Dez/2026" if i == 0 else ""
    dk.n = 1

    pE, pF = R(21, 3), R(21, 4)
    S = [None]

    def grid(ws, r0, r1, c0, c1, head, row_lab, fmt_row, fmt_cell, x, y, title, target=None):
        dk.text(S[0], title, x, y, 6.0, 0.3, 12, NAVY, bold=True)
        hdr = [head] + [fmt_row(ws.cell(r0, c).value) for c in range(c0, c1 + 1)]
        rows = [hdr]
        hl = {}
        for i, r in enumerate(range(r0 + 1, r1 + 1)):
            vals = [ws.cell(r, c).value for c in range(c0, c1 + 1)]
            rows.append([row_lab(ws.cell(r, 7).value)] + [fmt_cell(v) for v in vals])
            for j, v in enumerate(vals):
                if target is not None and isinstance(v, (int, float)):
                    hl[(i + 1, j + 1)] = "D5F0DC" if v >= target else "F8D7D3"
        dk.table(S[0], rows, x, y + 0.38, [1.4] + [0.76] * (c1 - c0 + 1), rowh=0.27, size=9, aligns=[L] + [C] * (c1 - c0 + 1), hl=hl)

    # ------------------------------------------------------------------ sumário executivo
    s = dk.prep(next(it), "Sumário executivo",
                f"A {pct(pE, 0)} do PU PAR, as debêntures pagam a TIR-alvo mesmo com 50% de chance de default; o risco é a geração de caixa da companhia até 2028-29",
                "Fontes | Vision, precificação da 22ª emissão v3 (abas Resumo, Model e Recovery RJ); ITR 3T26; Plano de RJ (16/07/2024); SND/B3.")
    kp = [(pct(R(31, 3)), "TIR esperada AMERE2"), (pct(R(31, 4)), "TIR esperada AMERF2"),
          (pct(R(38, 3)), "Preço máx. AMERE2 (TIR 20%)"), (pct(R(38, 4)), "Preço máx. AMERF2 (TIR 20%)"),
          (pct(RC(22, 3)), "Recovery pré-RJ só debêntures"), (pct(RC(62, 3)), "Recovery pré-RJ pacote II")]
    for i, (v, l) in enumerate(kp):
        dk.kpi(s, 0.53 + i * 2.07, 1.55, 1.92, v, l)
    dk.card(s, 0.53, 2.8, 6.05, 3.95, "Tese", [
        "RJ encerrada em 19/10/2026. A Americanas saiu com dívida bruta de R$ 2,3 bi, quase toda nas debêntures da 22ª emissão (128% do CDI; AMERE2 em jul/28 e AMERF2 em jul/29).",
        "Carência acabou em jul/26: o 1º cupom (R$ 88 mi) foi pago em 26/10/2026. A partir daí são ~R$ 85 mi por trimestre de juros com EBITDA ajustado de R$ 213 mi em 9M26 e caixa de ~R$ 0,45 bi (mais R$ 0,7 bi de recebíveis de cartão).",
        "AMERE2 tem prioridade no cash sweep das UPIs e nas garantias (ações de Uni.Co e HNT) e já recebeu R$ 1,83/deb em amortizações extraordinárias. Fora disso, concorre pari passu com a AMERF2.",
        f"Para o credor pré-RJ que ficou só com debêntures, o recovery foi de {pct(RC(22, 3), 0)}-{pct(RC(22, 4), 0)} do crédito na entrega (IPCA + 20%). Com o pacote da Opção II (ações + debêntures), foi de {pct(RC(62, 3), 0)}.",
    ], size=10.5)
    dk.card(s, 6.78, 2.8, 6.0, 3.95, "Recomendação (preliminar)", [
        [("Preço-teto de ~65% do PU PAR ", {"bold": True}), (f"para as duas séries (TIR esperada de 20% com 50% de default em jul/27 e recovery de 50%; ref.: {pct(R(38, 3), 0)} e {pct(R(38, 4), 0)}).", {})],
        [("Preferência pela AMERE2: ", {"bold": True}), ("prazo menor (jul/28), prioridade no sweep e nas garantias; a AMERF2 só compensa com desconto maior.", {})],
        [("Preço de referência: ", {"bold": True}), (f"{pct(pE, 0)} do PU PAR (R$ {br(R(22, 3), 2)} e R$ {br(R(22, 4), 2)} por debênture) é confirmado pelo secundário: em 03/12/2026 a AMERF2 negociou 436 mil debêntures a 40,0% do PU (R$ 24,6 mi); em set-out/26 chegou a 12-20%. A AMERE2 não tem liquidez e é precificada por analogia.", {})],
        [("Monitorar: ", {"bold": True}), ("cupons trimestrais (jan/abr/jul/out), cash sweep da venda da HNT e recebíveis da Uni.Co, cesta de dívida nova (R$ 750 mi) e cross-default acima de R$ 50 mi.", {})],
    ], size=10.5)

    # ------------------------------------------------------------------ 1. overview da companhia
    s = dk.prep(next(it), "Overview | Americanas",
                "Varejista de 95 anos que perdeu dois terços do GMV desde a fraude e hoje é, essencialmente, uma rede de lojas físicas",
                "Fontes | ITR 3T26 (nota 1); releases de resultados 2022-3T26; CVM (DFP/ITR, reapresentados). EBITDA ajustado conforme release (com IFRS 16).")
    dk.text(s, "AMERICANAS S.A. | AMER3", 0.53, 1.5, 5.9, 0.3, 16, NAVY, bold=True)
    dk.bullets(s, [
        "Varejo multicanal: Lojas Americanas e Americanas Express, e-commerce (1P e marketplace) e programa de fidelidade. Controlada por Lemann, Telles e Sicupira (acionistas de referência).",
        "~1.450 lojas em ~800 municípios, 8 centros de distribuição, ~27 mil colaboradores e ~40 milhões de clientes ativos.",
        "Desinvestimentos do plano: Uni.Co (Imaginarium/Puket) vendida em 2026; HNT (Hortifruti Natural da Terra) em venda por lojas ao Oba; Ame e Digital como UPIs.",
        "RJ pedida em 19/01/2023 (~R$ 43 bi), plano homologado em 26/02/2024 e processo encerrado em 19/10/2026.",
    ], 0.53, 1.95, 5.9, 2.9, 10.5)
    dk.text(s, "Destaques | 9M26 (jan-set/26)", 0.53, 4.95, 5.9, 0.25, 12, NAVY, bold=True)
    for i, (v, l) in enumerate([("R$ 9,4 bi", "Receita líquida"), ("R$ 213 mi", "EBITDA ajustado"),
                                ("R$ 2,3 bi", "Dívida bruta"), ("R$ 0,45 bi", "Caixa e TVM")]):
        dk.kpi(s, 0.53 + i * 1.5, 5.3, 1.4, v, l, h=0.9, vsize=14)
    yrs = ["2021", "2022", "2023", "2024", "2025"]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs,
             [("Receita líquida", [rel[("rl", y)] / 1000 for y in yrs])],
             6.75, 1.45, 6.0, 2.7, title="Receita líquida | R$ bi", fmt='#,##0.0', label_pos=XL_LABEL_POSITION.OUTSIDE_END)
    gm = [("GMV total", [rel[("gmv", "2021PF")] / 1000] + [rel[("gmv", y)] / 1000 for y in yrs[1:]])]
    low(dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs, [("EBITDA ajustado", [rel[("eaj", y)] / 1000 for y in yrs])],
             6.75, 4.25, 2.95, 2.6, title="EBITDA ajustado | R$ bi", fmt='#,##0.0;(#,##0.0)', colors=[MID]))
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2021PF", "2022", "2023", "2024", "2025"], gm,
             9.8, 4.25, 2.95, 2.6, title="GMV | R$ bi", fmt='#,##0', colors=[PALE])

    # ------------------------------------------------------------------ 4a. causas da crise
    s = dk.prep(next(it), "Causas da crise",
                "Fraude contábil: dívida bancária de risco sacado fora do balanço e verbas de fornecedores fictícias inflavam o resultado",
                "Fontes | Fatos relevantes de 11/01/2023 e 13/06/2023; DFP 2022 (reapresentação de 2021); releases 2022-2025.")
    ev = [("11/01/23", "Inconsistências de ~R$ 20 bi", "Novo CEO revela lançamentos em fornecedores que não refletiam operações de risco sacado (dívida com bancos)."),
          ("19/01/23", "Corrida dos bancos", "Vencimento antecipado e bloqueios de caixa; pedido de RJ com ~R$ 43 bi oito dias depois."),
          ("13/06/23", "Fraude confirmada", "Comitê independente: VPC (verbas de propaganda cooperada) fictícias e risco sacado ocultado pela antiga diretoria."),
          ("2021 refeito", "PL de +R$ 15,9 bi para −R$ 12,6 bi", "EBIT de +R$ 0,8 bi para −R$ 4,5 bi; lucro de +R$ 0,5 bi para −R$ 6,2 bi (DFP 2022)."),
          ("2022-23", "Perda de crédito de fornecedores", "Sem prazo de fornecedores e sem risco sacado, o capital de giro encolhe: estoques de R$ 5,3 bi para R$ 2,0 bi."),
          ("2021-25", "Digital desmonta", "GMV de R$ 55 bi (2021PF) para R$ 17 bi (2025); digital 1P de R$ 24,8 bi (2022) para R$ 1,0 bi.")]
    for i, (d, hd, t) in enumerate(ev):
        col, row = i % 2, i // 2
        x, y = 0.53 + col * 6.2, 1.5 + row * 1.28
        dk.box(s, x, y, 6.0, 1.15, LIGHT)
        dk.box(s, x + 0.15, y + 0.15, 1.15, 0.32, NAVY)
        dk.text(s, d, x + 0.15, y + 0.2, 1.15, 0.25, 9.5, WHITE, bold=True, align=C)
        dk.text(s, hd, x + 1.45, y + 0.17, 4.4, 0.3, 11.5, NAVY, bold=True)
        dk.text(s, t, x + 0.15, y + 0.56, 5.7, 0.55, 10, TXT)
    rs = [rel[("risco_sacado", y)] / 1000 for y in ("2021", "2022", "2023", "2024")]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2021", "2022", "2023", "2024"], [("Risco sacado", rs)],
             0.53, 5.35, 6.0, 1.65, title="Risco sacado no balanço reapresentado | R$ bi", fmt='#,##0.0', colors=[RED], size=8)
    pl = [D["h"].cell(D["hrows"]["Total do patrimônio líquido"], D["hcols"][c]).value / 1000 for c in ("2021A", "2022A", "2023A", "2024A", "2025A")]
    low(dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["2021", "2022", "2023", "2024", "2025"], [("PL", pl)],
             6.73, 5.35, 6.0, 1.65, title="Patrimônio líquido | R$ bi", fmt='#,##0.0;(#,##0.0)', colors=[NAVY], size=8))

    # ------------------------------------------------------------------ overview da RJ (layout Oncoclínicas)
    s = dk.prep(next(it), "Cenário da recuperação judicial",
                "Do fato relevante ao encerramento em 3 anos e 9 meses: plano aprovado por 97% do valor e implementado em jul/24",
                "Fontes | Fatos relevantes (CVM/IPE); DFP 2023 (estimativa dos créditos do PRJ); DFP 2024 (nota 1.1); ITR 3T26 (nota 1). Processo 0803087-20.2023.8.19.0001, 4ª Vara Empresarial do Rio de Janeiro.")
    dk.box(s, 0.0, 1.45, 13.33, 2.75, BAND, rounded=False)
    dk.text(s, "Etapas do processo | do fato relevante ao encerramento", 0.75, 1.6, 8, 0.3, 12, NAVY, bold=True)
    steps = [("Fato relevante", "11/01/2023"), ("Pedido de RJ", "19/01/2023"), ("1º plano", "mar/2023"), ("Acordo com bancos (PSA)", "nov/2023"),
             ("AGC aprova o plano", "19/12/2023"), ("Homologação", "26/02/2024"), ("Capitalização e closing", "25-26/07/2024"), ("RJ encerrada", "19/10/2026")]
    otl(dk, s, steps, 0.95, 3.05, 11.4, ["d"] * 7 + ["now"])
    bracket(s, 0.95 + 11.4 / 7 * 1, 0.95 + 11.4 / 7 * 4, 2.55, "AGC em 11 meses")
    bracket(s, 0.95 + 11.4 / 7 * 5, 0.95 + 11.4 / 7 * 7, 2.25, "Encerramento 2 anos e 8 meses após a homologação")
    dk.text(s, "Adesão e implementação", 0.53, 4.35, 6, 0.3, 12, NAVY, bold=True)
    for i, (lab, v, sub) in enumerate([("Adesão por valor", "97,2%", "AGC de 19/12/2023"), ("Adesão por cabeça", "91,1%", "Credores presentes"),
                                       ("Aumento de capital", "R$ 24,5 bi", "R$ 12 bi em créditos a R$ 1,30/ação"), ("Haircut contábil", "R$ 12,2 bi", "Lucro de R$ 8,3 bi em 2024")]):
        x, y = 0.53 + (i % 2) * 3.05, 4.75 + (i // 2) * 1.05
        dk.box(s, x, y, 2.9, 0.95, LBLUE)
        dk.text(s, lab.upper(), x + 0.15, y + 0.1, 2.6, 0.2, 8.5, NAVY, bold=True)
        dk.text(s, v, x + 0.15, y + 0.3, 2.6, 0.35, 16, NAVY, bold=True)
        dk.text(s, sub, x + 0.15, y + 0.67, 2.6, 0.2, 8.5, GREY)
    dk.text(s, "Base de créditos do PRJ | R$ bi (DFP 2023)", 6.9, 4.35, 6, 0.3, 12, NAVY, bold=True)
    rows = [["Credores", "Valor", "% do total"],
            ["Créditos abrangidos", "R$ 42,39 bi", ""],
            ["   Financeiros (empréstimos e debêntures)", "R$ 36,64 bi", "86,4%"],
            ["   Fornecedores", "R$ 5,49 bi", "12,9%"],
            ["   Classe IV (ME e EPP)", "R$ 0,18 bi", "0,4%"],
            ["   Classe I (trabalhistas)", "R$ 0,08 bi", "0,2%"]]
    dk.table(s, rows, 6.9, 4.75, [3.4, 1.4, 1.1], rowh=0.33, size=10, styles=["h", "b", "n", "n", "n", "n"])

    # ------------------------------------------------------------------ opções da classe III (layout Oncoclínicas)
    s = dk.prep(next(it), "Opções de pagamento da Classe III",
                "Os credores financeiros que não litigaram foram para a Opção II: ações, debêntures novas e recompra em dinheiro",
                "Fonte | Plano de RJ consolidado (16/07/2024), cl. 6.2.2 a 6.2.11; DFP 2024 (nota 1.1).")
    opts = [
        ("Opção de\nReestruturação II\n(credores financeiros)", [
            [("Pacote por R$ 1,00 de crédito: ", {"bold": True}), ("novas ações (capitalização a R$ 1,30, com 1 bônus de subscrição a cada 3 ações) + debêntures da 22ª emissão (R$ 1 de debênture por R$ 1 de crédito) + recompra em dinheiro (até R$ 6,7 bi × IPCA, rateada)", {})],
            [("Debêntures: ", {"bold": True}), ("128% do CDI, carência de 24 meses com juros incorporados, bullet em jul/28 (série prioritária, bancos) ou jul/29 (simples)", {})],
            [("Na prática (DFP 2024): ", {"bold": True}), ("R$ 12,0 bi capitalizados em ações, R$ 1,8 bi convertidos em debêntures, R$ 0,9 bi de recompra; lock-up das ações", {})],
            [("Requisito: ", {"bold": True}), ("compromisso de não litigar; adesão em até 30 dias da homologação", {})]], 1.75, LBLUE),
        ("Leilão reverso", [
            [("Condições: ", {"bold": True}), ("R$ 2,0 bi (IPCA) para quitar créditos com desconto mínimo de 70%, antes do pacote da Opção II; R$ 2,04 bi pagos", {})]], 0.62, LIGHT),
        ("Opção de\nReestruturação I", [
            [("Condições: ", {"bold": True}), ("deságio de 70%; bullet em jan/2039; TR (R$) ou sem juros (US$); pré-pagamento só depois de quitadas as debêntures", {})]], 0.62, LIGHT),
        ("Fornecedores", [
            [("Condições: ", {"bold": True}), ("deságio de 50% e 48 parcelas mensais com IPCA; fornecedores colaboradores com R$ 3,7 bi reservados", {})]], 0.62, LIGHT),
        ("Até R$ 12 mil", [
            [("Condições: ", {"bold": True}), ("pagamento à vista de até R$ 12 mil, sem deságio, em 30 dias da homologação", {})]], 0.55, LIGHT),
        ("Pagamento Geral", [
            [("Enquadramento automático: ", {"bold": True}), ("quem não elege ou litiga; deságio de 80%, bullet em jan/2044, TR (R$) ou sem juros (US$)", {})]], 0.62, LIGHT)]
    y = 1.5
    for name, items, h, fill in opts:
        dk.box(s, 0.53, y, 2.6, h, NAVY, rounded=False)
        dk.text(s, name.split("\n"), 0.6, y, 2.46, h, 11, WHITE, bold=True, align=C, anchor=MSO_ANCHOR.MIDDLE)
        dk.box(s, 3.16, y, 9.62, h, fill, rounded=False)
        dk.bullets(s, items, 3.3, y + 0.1, 9.35, h - 0.15, 10, gap=3)
        y += h + 0.04

    # ------------------------------------------------------------------ debêntures da 22ª emissão (termos, layout "Debêntures e CRIs")
    s = dk.prep(next(it), "Debêntures da 22ª emissão",
                "Dívida nova de longo prazo, sem covenants financeiros: carência de 24 meses com juros capitalizados e bullet em 2028-29",
                "Fontes | Plano de RJ, cl. 6.2.6.3 e minuta da escritura (anexo 6.2.6.3(ii)); SND/B3; ITR 3T26, nota 20.")
    rows = [["", "1ª série | prioritária R$", "2ª série | simples R$", "3ª série | simples US$"],
            ["Ticker", "AMERE2", "AMERF2", "AMERG2"],
            ["Data de emissão", "Jul/2024", "Jul/2024", "Jul/2024"],
            ["Data de vencimento", "Jul/2028", "Jul/2029", "Jul/2029"],
            ["Prazo", "4 anos (bullet)", "5 anos (bullet)", "5 anos (bullet)"],
            ["Remuneração", "128% do CDI", "128% do CDI", "PTAX + 8,35% a.a."],
            ["Carência e juros", "24 meses com juros incorporados; depois trimestrais (dia 26 de jan/abr/jul/out)", "Idem", "Idem"],
            ["Quem recebeu", "Bancos (no lugar da simples, até R$ 1,39 bi)", "Demais credores financeiros", "Credores em US$"],
            ["Prioridade", "Cash sweep das UPIs e garantias (ações Uni.Co e HNT)", "Pari passu fora das garantias", "Pari passu"],
            ["Volume da série (30/09/2026)", "R$ 1.363 milhões", "R$ 689 milhões", "R$ 174 milhões"],
            ["% PU no secundário", f"{mlab(SE['last'][0]).capitalize()}: {pct(SE['last'][1])} ({br(SE['last'][2], 0)} deb.)",
             f"Dez/26: {pct(SF['last'][1])} | 2026: {pct(SF['y'][2026][3])}", "n.d."]]
    dk.table(s, rows, 0.53, 1.5, [2.65, 3.35, 3.15, 3.1], rowh=0.33, size=10, aligns=[L, C, C, C],
             styles=["h", "b"] + ["n"] * 9, hl={(10, j): "DCEBF7" for j in range(4)})
    dk.card(s, 0.53, 5.35, 12.25, 1.45, "Proteções e restrições da escritura (minuta)", [
        "Vencimento antecipado automático por falta de pagamento (sem cura), cross-default acima de R$ 50 mi e novo pedido de RJ/RE. Sem covenants financeiros.",
        "Dívida nova limitada a R$ 750 mi (IPCA), sem garantia real, fora antecipação de recebíveis; ônus até R$ 200 mi; sem dividendos. Cash sweep da venda de UPIs (até R$ 1 bi acumulado).",
    ], size=10)

    # ------------------------------------------------------------------ linha do tempo e pagamentos das debêntures
    s = dk.prep(next(it), "Debêntures | linha do tempo e pagamentos",
                "Carência encerrada em jul/26; desde então a companhia paga ~R$ 85 mi de juros por trimestre e a AMERE2 recebe o cash sweep",
                "Fontes | SND/B3 (PU de eventos e agenda); fato relevante de 22/10/2026; projeção: planilha de precificação v3 (cenário adimplente, curva DI × pré).")
    dk.box(s, 0.0, 1.45, 13.33, 2.2, BAND, rounded=False)
    steps = [("Emissão", "26/07/2024"), ("Entrega e início da rentabilidade", "25/09/2024"), ("1º cash sweep (AMERE2)", "23/12/2025"),
             ("Fim da carência", "26/07/2026"), ("1º cupom trimestral", "26/10/2026"), ("Hoje", "03/12/2026"),
             ("Vencimento AMERE2", "26/07/2028"), ("Vencimento AMERF2", "26/07/2029")]
    otl(dk, s, steps, 0.95, 2.05, 11.4, ["d"] * 5 + ["now", "f", "f"])
    bracket(s, 0.95 + 11.4 / 7 * 1, 0.95 + 11.4 / 7 * 3, 1.72, "Carência: juros incorporados ao VNU")
    H = D["pag"]
    cats = [c for c, _ in H]
    ser = [("Amortização extraordinária (realizado)", [v["am"] for _, v in H]), ("Juros (realizado)", [v["jr"] for _, v in H]),
           ("Juros (projetado)", [v["jp"] for _, v in H])]
    gf = dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, cats, ser, 0.53, 3.8, 8.1, 3.1,
                  title="Pagamentos aos debenturistas (AMERE2 + AMERF2) | R$ milhões", colors=[GREEN, NAVY, PALE], fmt='#,##0;;;', size=8, overlap=100,
                  label_pos=XL_LABEL_POSITION.CENTER)
    wl(gf, [0, 1])
    rows = [["Pago até 03/12/2026", "AMERE2", "AMERF2"],
            ["PU: início → fim da carência (R$/deb)", f"{br(VN0['AMERE2'][0], 1)} → {br(D['vnu_pc']['AMERE2'], 1)}", f"{br(VN0['AMERF2'][0], 1)} → {br(D['vnu_pc']['AMERF2'], 1)}"],
            ["Amortizações extraordinárias (R$ mi)", br(D["tot"]["AMERE2"]["am"], 1), "–"],
            ["Juros pagos (R$ mi)", br(D["tot"]["AMERE2"]["jr"], 1), br(D["tot"]["AMERF2"]["jr"], 1)],
            ["Principal no vencimento (R$ mi, projetado)", br(D["princ"]["AMERE2"], 0), br(D["princ"]["AMERF2"], 0)]]
    dk.table(s, rows, 8.75, 3.85, [1.85, 1.1, 1.1], rowh=0.33, size=9.5, styles=["h", "n", "n", "n", "t"])
    dk.text(s, "O principal (R$ 1,3 bi em jul/28 e R$ 0,7 bi em jul/29) fica fora do gráfico para não achatar a escala. Juros incorporados na carência: "
               "R$ 17,88/deb na AMERE2 em 23/12/2025 (evento não liquidado no SND).", 8.85, 5.65, 3.95, 1.2, 9, GREY)

    # ------------------------------------------------------------------ debêntures emitidas (visual)
    s = dk.prep(next(it), "Debêntures emitidas | evolução do saldo",
                "R$ 1,48 bi entregues em set/24 nas séries em reais viraram R$ 2,05 bi com a carência; o 1º cupom e o cash sweep começaram a reduzir o saldo",
                "Fontes | SND/B3 (VN no início da rentabilidade e eventos); BCB (CDI diário, SGS 12); ITR 3T26, nota 20. PU = VNU + juros, 128% do CDI.")
    for i, (v, l) in enumerate([("R$ 1.482 mi", "Saldo entregue set/24"), (f"R$ {br(D['saldo_hoje'], 0)} mi", "Saldo em 02/12/26"),
                                (f"R$ {br(D['tot']['AMERE2']['jr'] + D['tot']['AMERF2']['jr'], 1)} mi", "Juros pagos"),
                                (f"R$ {br(D['tot']['AMERE2']['am'], 1)} mi", "Cash sweep (AMERE2)"),
                                (br(R(12, 4) / 102.189090, 3, x=True), "VNU AMERF2 / VN inicial"), ("R$ 85 mi", "Juros por trimestre")]):
        dk.kpi(s, 0.53 + i * 2.07, 1.5, 1.92, v, l, h=0.85, vsize=16)
    P = D["pu"]
    gf = dk.chart(s, XL_CHART_TYPE.LINE, [d for d, _, _ in P], [("AMERE2", [e for _, e, _ in P]), ("AMERF2", [f for _, _, f in P])],
                  0.53, 2.55, 6.1, 4.3, title="PU por debênture (VNU + juros) | R$", labels=False, size=8)
    gf.chart.value_axis.visible = True
    gf.chart.value_axis.has_major_gridlines = True
    gf.chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE5, 0xE5, 0xE5)
    gf.chart.value_axis.tick_labels.font.size = Pt(8)
    gf.chart.value_axis.minimum_scale = 60
    ax = gf.chart.category_axis._element
    CN = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    anchor = ax.find(CN + "noMultiLvlLbl")
    for tag in ("tickLblSkip", "tickMarkSkip"):
        el = etree.fromstring(f'<c:{tag} xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="1"/>')
        if anchor is not None:
            anchor.addprevious(el)
        else:
            ax.append(el)
    Q = D["saldo_q"]
    wl(dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, [d for d, _, _ in Q], [("AMERE2", [e for _, e, _ in Q]), ("AMERF2", [f for _, _, f in Q])],
                6.85, 2.55, 5.9, 4.3, title="Saldo devedor por série | R$ milhões", fmt='#,##0', size=8, overlap=100, label_pos=XL_LABEL_POSITION.CENTER,
                colors=[NAVY, MID]), [0, 1], '#,##0')

    # ------------------------------------------------------------------ momento atual (tabela + FCFF)
    s = dk.prep(next(it), "Momento atual | geração de caixa",
                "Fora da RJ e com balanço limpo, mas o FCFF segue negativo: os ~R$ 340 mi/ano de juros das debêntures dependem de venda de ativos e recebíveis",
                "Fontes | CVM (DFP/ITR) e releases; base histórica em três demonstrações. FCFF = caixa operacional + juros de dívida pagos − capex − arrendamentos pagos. "
                "2024 inclui pagamentos da RJ. Juros 2027E: planilha de precificação v3 (AMERE2 + AMERF2) + AMERG2 ao cupom de out/26.")
    cols = D["fc_cols"]
    rows = [["R$ milhões"] + [c.replace("A", "") for c in cols]]
    st = ["h"]
    for lab, key, sty in D["fc_rows"]:
        rows.append([lab] + [D["fc"][key].get(c, "–") for c in cols])
        st.append(sty)
    dk.table(s, rows, 0.53, 1.45, [3.4] + [1.1] * len(cols), rowh=0.25, size=9, styles=st)
    ff = D["fcff_chart"]
    gf = low(dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [c for c, _ in ff], [("FCFF", [v for _, v in ff])], 0.53, 4.85, 6.6, 2.15,
                      title="FCFF × juros das debêntures | R$ milhões", fmt='#,##0;(#,##0)', size=8))
    pts = gf.chart.plots[0].series[0].points
    pts[len(ff) - 1].format.fill.solid()
    pts[len(ff) - 1].format.fill.fore_color.rgb = RED
    dk.card(s, 7.35, 4.85, 5.4, 2.15, "Leitura para o credor", [
        "9M26: FCFF de R$ −0,75 bi; caixa e TVM de R$ 0,45 bi e R$ 0,7 bi de recebíveis de cartão.",
        "Juros de 2027 (~R$ 340 mi) superam o EBITDA ajustado: sem aporte, o modelo Vision v1 projeta default em 2027.",
    ], size=9.5)

    # ------------------------------------------------------------------ secundário por série (layout Oncoclínicas)
    fqty = lambda q: br(q / 1000, 0) + " mil" if q >= 1000 else br(q, 0)
    for ser_, col_, nome, venc, prazo, vol in (("AMERF2", 4, "2ª série (simples) da 22ª emissão", "Jul/2029", "5 anos", "R$ 689 milhões"),
                                               ("AMERE2", 3, "1ª série (prioritária) da 22ª emissão", "Jul/2028", "4 anos", "R$ 1.363 milhões")):
        S_ = D["sec"][ser_]
        y26 = S_["y"].get(2026, (0, 0, 0.0, None))
        ld, lp, lq, lv = S_["last"]
        if ser_ == "AMERF2":
            sub = (f"De volta a ~{pct(lp, 0)} do PU após o encerramento da RJ e o 1º cupom; em set-out/26, blocos de até 188 mil debêntures negociaram a 12-20%")
        else:
            sub = "Praticamente sem liquidez: 4 registros (14 debêntures) em 2025; o preço de referência vem da AMERF2"
        s = dk.prep(next(it), f"Debêntures Americanas | {ser_}", sub,
                    "Fontes | B3, negócios e PU diário (Historico_AMERF2_AMERE2.xlsx); ITR 3T26, nota 20. % do PU = preço ÷ PU do dia. "
                    "Volumes como registrados: negócios intermediados aparecem em pares (compra e venda no mesmo minuto).")
        dk.box(s, 0.53, 1.5, 4.3, 5.3, LIGHT)
        dk.text(s, nome, 0.75, 1.72, 3.9, 0.3, 11.5, NAVY, bold=True)
        dk.bullets(s, [[("Código: ", {"bold": True}), (ser_, {})], [("Vencimento: ", {"bold": True}), (f"{venc} ({prazo}, bullet)", {})],
                       [("Remuneração: ", {"bold": True}), ("128% do CDI", {})], [("Volume da série: ", {"bold": True}), (vol, {})],
                       [("PU PAR em 03/12/2026: ", {"bold": True}), (f"R$ {br(R(13, col_), 2)}", {})],
                       [("Registros desde jan/25: ", {"bold": True}), (f"{S_['n']}", {})],
                       [("Quantidade negociada 2026: ", {"bold": True}), (fqty(y26[1]) if y26[1] else "sem negócios", {})],
                       [("% do PU ponderado 2026: ", {"bold": True}), (pct(y26[3]) if y26[3] else "–", {})],
                       [("% do PU ponderado 2025: ", {"bold": True}), (pct(S_["y"][2025][3]), {})],
                       [("Faixa desde jan/25: ", {"bold": True}), (f"{pct(S_['min'])} a {pct(S_['max'])} do PU", {})],
                       [("Último negócio: ", {"bold": True}), (f"{ld.strftime('%d/%m/%Y')}, {pct(lp)} do PU ({fqty(lq)} deb., R$ {br(lv / 1e6, 1)} mi)" if lv > 1e5
                                                             else f"{ld.strftime('%d/%m/%Y')}, {pct(lp)} do PU ({br(lq, 0)} deb.)", {})]],
                   0.75, 2.2, 3.9, 3.4, 10.5, gap=6)
        lei = ("O volume se concentra em poucos blocos: set/26 (1,1 mi de debêntures a 12-20%, vendedor forçado) e dez/26 "
               "(436 mil a 40%, após o 1º cupom). O preço de 40% do PU usado na precificação é o do último negócio."
               if ser_ == "AMERF2" else
               "Sem formação de preço: os 4 registros são dois pares de 1 e 6 debêntures (100% e 40% do PU). "
               "A precificação usa 40% do PU por analogia com a AMERF2; a AMERE2 é prioritária e merece prêmio.")
        dk.text(s, [[("Leitura: ", {"bold": True}), (lei, {})]], 0.75, 5.55, 3.9, 1.15, 10, NAVY)
        # mensal: quantidade e % do PU ponderado
        mm = S_["m"]
        dk.text(s, "Quantidade negociada por mês e % do PU ponderado | #, %", 5.1, 1.45, 7.6, 0.3, 11, NAVY, bold=True)
        gf = dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [k for k, _, _ in mm], [("Quantidade", [q for _, q, _ in mm])],
                      5.1, 1.7, 7.65, 2.55, labels=False, size=7, gap=40)
        ser0 = gf.chart.plots[0].series[0]
        for i, (_, q, pc_) in enumerate(mm):
            if q:
                dl = ser0.points[i].data_label
                dl.has_text_frame = True
                dl.text_frame.text = f"{pct(pc_, 0)}\n{fqty(q)}"
                for para in dl.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.size = Pt(7)
                        run.font.bold = True
                        run.font.color.rgb = NAVY
                dl.position = XL_LABEL_POSITION.OUTSIDE_END
        # negócios: bolhas (data × % do PU, tamanho = quantidade)
        dk.text(s, "Negócios por data | % do PU (tamanho da bolha = quantidade)", 5.1, 4.3, 7.6, 0.3, 11, NAVY, bold=True)
        bc = BubbleChartData()
        se = bc.add_series(ser_)
        for d, q, pc_, _ in S_["tr"]:
            se.add_data_point((d - dt.date(1899, 12, 30)).days, pc_, max(q, 1))
        gb = s.shapes.add_chart(XL_CHART_TYPE.BUBBLE, Inches(5.1), Inches(4.6), Inches(7.65), Inches(2.4), bc).chart
        gb.has_legend = False
        gb.has_title = False
        gb.font.size, gb.font.name = Pt(8), "Arial"
        pl = gb.plots[0]
        pl.bubble_scale = 35 if ser_ == "AMERF2" else 15
        pl.series[0].format.fill.solid()
        pl.series[0].format.fill.fore_color.rgb = NAVY
        xa, ya = gb.category_axis, gb.value_axis
        xa.minimum_scale, xa.maximum_scale = (dt.date(2025, 1, 1) - dt.date(1899, 12, 30)).days, (dt.date(2026, 12, 31) - dt.date(1899, 12, 30)).days
        xa.major_unit = 91
        xa.tick_labels.number_format, xa.tick_labels.number_format_is_linked = "[$-416]mmm/yy", False
        xa.has_major_gridlines = False
        ya.minimum_scale, ya.maximum_scale, ya.major_unit = 0, 1.0, 0.2
        ya.tick_labels.number_format, ya.tick_labels.number_format_is_linked = "0%", False
        ya.has_major_gridlines = True
        ya.major_gridlines.format.line.color.rgb = RGBColor(0xE5, 0xE5, 0xE5)

    # ------------------------------------------------------------------ 6a. recovery só debêntures
    s = dk.prep(next(it), "Recovery do credor pré-RJ | só debêntures",
                f"R$ 1,00 de crédito virou R$ 1,00 de debênture: vale {pct(RC(22, 3), 0)} (AMERE2) e {pct(RC(22, 4), 0)} (AMERF2) na entrega, descontado a IPCA + 20%",
                "Fonte | Precificação v3, aba Recovery RJ. Cenário conservador: fluxo contratual (CDI realizado e curva DI), sem cash sweep, ações ou recompra.")
    for i, (v, l) in enumerate([(pct(RC(22, 3)), "AMERE2 | VP em 25/09/24"), (pct(RC(22, 4)), "AMERF2 | VP em 25/09/24"),
                                (pct(RC(23, 3)), "AMERE2 | VP no pedido (19/01/23)"), (pct(RC(23, 4)), "AMERF2 | VP no pedido"),
                                (br(RC(26, 3), 2, x=True), "Principal após carência"), (pct(RC(29, 3)), "TIR real (IPCA +)")]):
        dk.kpi(s, 0.53 + i * 2.07, 1.5, 1.92, v, l)
    rows = [["Por R$ 1,00 de crédito", "AMERE2", "AMERF2"],
            ["Fluxo nominal total (sem desconto)", br(RC(24, 3), 2), br(RC(24, 4), 2)],
            ["   Juros pagos", br(RC(25, 3), 2), br(RC(25, 4), 2)],
            ["   Principal (com juros da carência)", br(RC(26, 3), 2), br(RC(26, 4), 2)],
            ["TIR nominal do fluxo", pct(RC(27, 3)), pct(RC(27, 4))],
            ["IPCA médio até o vencimento", pct(RC(28, 3)), pct(RC(28, 4))],
            ["TIR real", pct(RC(29, 3)), pct(RC(29, 4))],
            ["Recovery na entrega (IPCA + 20%)", pct(RC(22, 3)), pct(RC(22, 4))],
            ["Recovery na data do pedido", pct(RC(23, 3)), pct(RC(23, 4))]]
    dk.table(s, rows, 0.53, 2.75, [3.5, 1.2, 1.2], rowh=0.33, size=10, styles=["h", "b", "n", "n", "n", "n", "n", "t", "t"])
    taxas = [RC(r, 2) for r in range(38, 42)]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, ["IPCA + " + pct(t, 0) for t in taxas],
             [("AMERE2", [RC(r, 3) for r in range(38, 42)]), ("AMERF2", [RC(r, 4) for r in range(38, 42)])],
             6.6, 2.7, 6.15, 3.0, title="Recovery na entrega × taxa real de desconto", fmt='0%')
    dk.text(s, [[("Leitura: ", {"bold": True, "color": NAVY}),
                 ("o fluxo contratual paga ~IPCA + 12,6%: só com desconto abaixo dessa taxa o credor recupera o valor de face. Ao custo de capital de distressed (20%+), "
                  "a troca por debênture já embutia perda de 20-25% na entrega, sem contar o risco de default.", {})]],
            0.53, 5.9, 12.2, 0.9, 10.5)

    # ------------------------------------------------------------------ recovery do pacote (visual)
    s = dk.prep(next(it), "Recovery do credor pré-RJ | pacote da Opção II",
                f"Quem foi para o pacote recebeu ~87% em ações: o recovery foi de {pct(RC(62, 3), 0)} ao preço do 1º pregão livre e variou de ~11% a ~126% conforme o preço de venda",
                "Fontes | Precificação v3, aba Recovery RJ; DFP 2024 (nota 1.1); B3 (AMER3). Sem leilão reverso e sem recompra em dinheiro; ações a 100% do preço de referência.")
    flow = [("R$ 1,00", "de crédito quirografário pré-RJ (credor financeiro, Opção II)"),
            (f"{pct(RC(47, 4), 1)} em ações", f"capitalizados a R$ 1,30/ação: {br(RC(58, 3) * 100, 3)} ação pré-grupamento por R$ 1 (+ 1 bônus a cada 3 ações, exercício R$ 0,01)"),
            (f"{pct(RC(48, 4), 1)} em debêntures", f"R$ 1 de debênture por R$ 1 de crédito: vale {pct(RC(22, 3), 0)} (AMERE2) a IPCA + 20% na entrega"),
            (f"{pct(RC(62, 3), 1)}", f"recovery na entrega com a ação a R$ {br(RC(52, 4) / 100, 2)} (14/08/24); {pct(RC(63, 3), 1)} trazido à data do pedido")]
    for i, (v, t) in enumerate(flow):
        x = 0.53 + i * 3.1
        dk.box(s, x, 1.5, 2.85, 1.35, NAVY if i in (0, 3) else LBLUE)
        dk.text(s, v, x + 0.15, 1.58, 2.55, 0.4, 16, WHITE if i in (0, 3) else NAVY, bold=True)
        dk.text(s, t, x + 0.15, 2.05, 2.55, 0.75, 9, WHITE if i in (0, 3) else TXT)
        if i < 3:
            a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + 2.88), Inches(2.05), Inches(0.2), Inches(0.25))
            a.fill.solid(); a.fill.fore_color.rgb = MID; a.line.fill.background()
    pk = D["pacote"]
    gf = dk.chart(s, XL_CHART_TYPE.COLUMN_STACKED, [c for c, *_ in pk],
             [("Ações", [a for _, a, _, _ in pk]), ("Bônus de subscrição", [b for _, _, b, _ in pk]), ("Debêntures", [d for _, _, _, d in pk])],
             0.53, 3.05, 7.4, 3.85, title="Recovery do pacote (AMERE2) por preço de venda da ação | R$ por R$ 1,00 de crédito",
             colors=[NAVY, PALE, GREEN], fmt='0%;;;', size=8, overlap=100, label_pos=XL_LABEL_POSITION.CENTER)
    wl(gf, [0, 2], '0%;;;')
    dk.card(s, 8.15, 3.05, 4.6, 3.85, "Como ler", [
        "Cada barra é o valor de R$ 1,00 de crédito se o credor vendesse as ações ao preço indicado (pré-grupamento).",
        "O preço de referência (R$ 0,33) é o do 1º pregão sem bloqueio; depois a ação caiu a R$ 0,05 com a venda dos credores.",
        f"Hoje, a R$ {br(RC(55, 4), 2)} pós-grupamento, o pacote vale ~{pct(RC(64, 3), 0)}: quase só a parcela em debêntures.",
        "As debêntures foram a parte mais estável do pacote: são o crédito que analisamos a seguir.",
    ], size=10)

    # ------------------------------------------------------------------ 7a. precificação: resumo
    s = dk.prep(next(it), "Precificação | AMERE2 e AMERF2",
                f"A {pct(pE, 0)} do PU PAR, ambas pagam mais de 50% a.a. esperado; o preço-teto para 20% a.a. é ~{pct(R(38, 4), 0)}-{pct(R(38, 3), 0)}",
                "Fonte | Precificação v3 (abas Resumo e Model). CDI pela curva DI × pré; default em 26/07/2027 com recovery de 50% recebido em 24 meses; saída a CDI + 10%.")
    rows = [["", "AMERE2", "AMERF2"],
            ["Vencimento", R(9, 3).strftime("%d/%m/%Y"), R(9, 4).strftime("%d/%m/%Y")],
            ["PU PAR em 03/12/2026 (R$)", br(R(13, 3), 2), br(R(13, 4), 2)],
            ["Preço de aquisição (% do PU PAR)", pct(R(21, 3)), pct(R(21, 4))],
            ["Preço por debênture (R$)", br(R(22, 3), 2), br(R(22, 4), 2)],
            ["TIR adimplente até o vencimento", pct(R(26, 3)), pct(R(26, 4))],
            ["   Spread sobre o CDI", pct(R(27, 3)), pct(R(27, 4))],
            ["TIR com saída no secundário (jan/28)", pct(R(28, 3)), pct(R(28, 4))],
            ["TIR no cenário de inadimplência", pct(R(30, 3)), pct(R(30, 4))],
            ["TIR esperada (50% de default)", pct(R(31, 3)), pct(R(31, 4))],
            ["MOIC esperado", br(R(32, 3), 2, x=True), br(R(32, 4), 2, x=True)],
            ["Preço máximo para TIR de 20%: adimplente", pct(R(36, 3)), pct(R(36, 4))],
            ["Preço máximo: inadimplência", pct(R(37, 3)), pct(R(37, 4))],
            ["Preço máximo: esperado", pct(R(38, 3)), pct(R(38, 4))]]
    dk.table(s, rows, 0.53, 1.5, [3.6, 1.3, 1.3], rowh=0.33, size=10,
             styles=["h", "n", "n", "b", "n", "n", "n", "n", "n", "t", "n", "n", "n", "t"])
    sc = ["Com saída", "Adimplente", "Inadimplência", "Esperado"]
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, sc,
             [("AMERE2", [E.cell(45, c).value for c in range(7, 11)]), ("AMERF2", [F.cell(45, c).value for c in range(7, 11)])],
             6.85, 1.45, 5.9, 2.9, title=f"TIR por cenário a {pct(pE, 0)} do PU PAR", fmt='0%')
    dk.card(s, 6.85, 4.45, 5.9, 2.35, "Leitura", [
        "O desconto domina o retorno: a 40% do par, o default com 50% de recovery ainda dá 18% a.a. (o recovery cobre o preço).",
        "AMERE2 é mais curta (jul/28) e recebe o sweep primeiro: TIR adimplente maior e menos exposição a um default tardio.",
        "Cada 10 p.p. a mais no preço tira ~10-25 p.p. da TIR esperada (próxima página).",
    ], size=10)

    # ------------------------------------------------------------------ cenário I: até o vencimento
    s = dk.prep(next(it), "Aquisição de debêntures | Cenário I",
                "Adquirindo os papéis e carregando até o vencimento: TIR por preço de compra, adimplente e esperada (50% de default)",
                "Fonte | Precificação v3, tabelas de dados das abas Model (default em jul/27, recovery de 50% em 24 meses).")
    prices = [E.cell(r, 7).value for r in range(61, 68)]
    gf = dk.chart(s, XL_CHART_TYPE.LINE_MARKERS, [pct(p, 0) for p in prices],
                  [("AMERE2 adimplente", [E.cell(r, 8).value for r in range(61, 68)]), ("AMERF2 adimplente", [F.cell(r, 8).value for r in range(61, 68)]),
                   ("AMERE2 esperada", [E.cell(r, 11).value for r in range(61, 68)]), ("AMERF2 esperada", [F.cell(r, 11).value for r in range(61, 68)])],
                  0.53, 1.5, 8.2, 5.35, title="TIR (% a.a.) × preço pago (% do PU PAR)", fmt='0%', colors=[NAVY, MID, GREEN, RGBColor(0x8F, 0xD1, 0x9E)], size=9,
                  labels=False)
    va = gf.chart.value_axis
    va.visible = True
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = RGBColor(0xE5, 0xE5, 0xE5)
    va.tick_labels.font.size = Pt(9)
    va.tick_labels.number_format = '0%'
    va.tick_labels.number_format_is_linked = False
    va.major_unit = 0.2
    dk.card(s, 8.95, 1.5, 3.8, 5.35, "Leitura", [
        f"A {pct(pE, 0)} do PU PAR: TIR adimplente de {pct(R(26, 3), 0)} (AMERE2) e {pct(R(26, 4), 0)} (AMERF2); esperada de {pct(R(31, 3), 0)} e {pct(R(31, 4), 0)}.",
        "A AMERE2 rende mais no mesmo preço porque o desconto é recuperado em 1,6 ano, contra 2,6 anos da AMERF2.",
        "A diferença entre as séries cai com o preço: a 70% do PU PAR as duas dão ~18% a.a. esperado.",
        f"TIR esperada de 20% a.a.: ~{pct(R(38, 3), 0)} do PU PAR nas duas séries.",
    ], size=10.5)

    # ------------------------------------------------------------------ cenário II: venda no secundário
    s = dk.prep(next(it), "Aquisição de debêntures | Cenário II",
                f"Adquirindo os papéis a {pct(pE, 0)} do PU PAR e vendendo no secundário: TIR por data de saída e retorno exigido pelo comprador",
                "Fonte | Precificação v3, tabelas de dados das abas Model. Valor de saída = VP do fluxo adimplente remanescente à taxa do comprador (CDI + spread). Caso-base destacado: saída em jan/28 a CDI + 10%.")
    for k, (ws, nm) in enumerate(((E, "AMERE2"), (F, "AMERF2"))):
        x = 0.53 + k * 6.2
        dk.text(s, f"{nm} | TIR com saída (% a.a.), preço de {pct(pE, 0)}", x, 1.5, 6, 0.3, 12, NAVY, bold=True)
        rows = [["Comprador \\ saída"] + [ws.cell(82, c).value.strftime("%b/%y").lower() for c in range(8, 13)]]
        hl = {}
        for i, r in enumerate(range(83, 89)):
            rows.append([f"CDI + {pct(ws.cell(r, 7).value, 0)}"] + [pct(ws.cell(r, c).value, 0) for c in range(8, 13)])
            if abs(ws.cell(r, 7).value - 0.10) < 1e-9:
                for j in range(1, 6):
                    hl[(i + 1, j)] = "DCEBF7"
        dk.table(s, rows, x, 1.9, [1.6] + [0.85] * 5, rowh=0.32, size=10, aligns=[L] + [C] * 5, hl=hl)
    dk.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, [E.cell(82, c).value.strftime("%b/%y").lower() for c in range(8, 13)],
             [("AMERE2", [E.cell(87, c).value for c in range(8, 13)]), ("AMERF2", [F.cell(87, c).value for c in range(8, 13)])],
             0.53, 4.35, 7.6, 2.55, title="TIR com saída por data (comprador a CDI + 10%)", fmt='0%', size=8)
    dk.card(s, 8.35, 4.35, 4.4, 2.55, "Leitura", [
        "Sair cedo maximiza a TIR anual, mas exige um comprador que precifique o papel como adimplente (CDI + 10%).",
        "A taxa do comprador pesa pouco: o ganho vem da reprecificação de 40% para perto do par.",
        "Depois do vencimento da AMERE2 a tabela repete a TIR até o vencimento.",
    ], size=10)

    # ------------------------------------------------------------------ 7b. sensibilidade TIR esperada
    s = dk.prep(next(it), "Precificação | sensibilidade da TIR",
                "TIR esperada por preço e probabilidade de default: até ~60% do PU PAR, as duas séries superam 20% a.a. mesmo com 50% de chance de default",
                "Fonte | Precificação v3, tabelas de dados das abas Model (recovery de 50% em 24 meses; default em jul/27).")

    S[0] = s
    grid(E, 60, 67, 8, 13, "Preço \\ PD", lambda v: pct(v, 0), lambda v: pct(v, 0), lambda v: pct(v, 0), 0.53, 1.5,
         "AMERE2 | TIR esperada (% a.a.)", target=0.2)
    grid(F, 60, 67, 8, 13, "Preço \\ PD", lambda v: pct(v, 0), lambda v: pct(v, 0), lambda v: pct(v, 0), 6.75, 1.5,
         "AMERF2 | TIR esperada (% a.a.)", target=0.2)
    grid(E, 91, 98, 8, 13, "Preço \\ Recovery", lambda v: pct(v, 0), lambda v: pct(v, 0), lambda v: pct(v, 0), 0.53, 4.2,
         "Cenário de inadimplência | TIR (igual nas duas séries)", target=0.0)
    dk.card(s, 6.75, 4.2, 6.0, 2.55, "Como ler", [
        "Verde: TIR ≥ 20% a.a. (hurdle). Vermelho: abaixo. PD = probabilidade de default até o vencimento.",
        "No default, as duas séries são iguais: credor quirografário pari passu, recovery sobre principal + juros na data do default.",
        "A 40% do par, o credor só perde dinheiro no default com recovery abaixo de ~32%.",
    ], size=10)

    # ------------------------------------------------------------------ preço máximo (visual)
    s = dk.prep(next(it), "Preço máximo para a TIR-alvo de 20%",
                "O preço-teto fica entre 60% e 70% do PU PAR na maior parte dos cenários; só cai abaixo de 55% com default provável e recovery baixo",
                "Fonte | Precificação v3, tabelas de dados das abas Model (preço máximo esperado: recovery × probabilidade de default; default em jul/27, recovery em 24 meses).")
    dk.box(s, 0.53, 1.5, 12.25, 0.95, LBLUE)
    dk.text(s, [[("Como é calculado: ", {"bold": True, "color": NAVY}),
                 ("o preço máximo é o preço que faz a TIR esperada igual a 20% a.a. O fluxo esperado pondera o cenário adimplente (cupons trimestrais e principal no vencimento) "
                  "e o de default (cupons até jul/27 e o recovery sobre principal + juros, recebido 24 meses depois) pela probabilidade de default (PD).", {})]],
            0.7, 1.6, 11.9, 0.8, 10.5)
    pds = [E.cell(71, c).value for c in range(8, 14)]
    recs = [(72, "Recovery 20%"), (74, "Recovery 40%"), (75, "Recovery 52%"), (77, "Recovery 80%")]
    for k, (ws, nm) in enumerate(((E, "AMERE2"), (F, "AMERF2"))):
        gf = dk.chart(s, XL_CHART_TYPE.LINE_MARKERS, ["PD " + pct(p, 0) for p in pds],
                      [(lab, [ws.cell(r, c).value for c in range(8, 14)]) for r, lab in recs],
                      0.53 + k * 4.15, 2.6, 4.0, 4.3, title=f"{nm} | preço máximo (% do PU PAR)", fmt='0%', size=8,
                      colors=[RED, MID, NAVY, GREEN], labels=False)
        va = gf.chart.value_axis
        va.visible = True
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = RGBColor(0xE5, 0xE5, 0xE5)
        va.tick_labels.font.size = Pt(8)
        va.tick_labels.number_format = '0%'
        va.tick_labels.number_format_is_linked = False
        va.minimum_scale, va.maximum_scale = 0.3, 1.0
    dk.card(s, 8.85, 2.6, 3.9, 4.3, "Leitura", [
        f"Caso-base (PD 50%, recovery 50%): teto de {pct(R(38, 3), 0)} (AMERE2) e {pct(R(38, 4), 0)} (AMERF2).",
        f"Sem default, o teto é de {pct(R(36, 3), 0)} e {pct(R(36, 4), 0)} do PU PAR.",
        "Cada 20 p.p. de PD a mais tira ~8-16 p.p. do preço; quanto menor o recovery, maior a perda: o recovery pesa mais quando o default é provável.",
        f"Ao preço de {pct(pE, 0)}, há folga de ~25 p.p. contra o teto do caso-base.",
    ], size=10)

    # ------------------------------------------------------------------ conclusão e próximos passos
    s = dk.prep(next(it), "Conclusão e próximos passos",
                "Comprar abaixo de ~60-65% do PU PAR, priorizando a AMERE2; dimensionar a posição para o risco de um novo default em 2027",
                "Fonte | Vision.")
    dk.card(s, 0.53, 1.5, 6.05, 5.2, "Riscos", [
        "Geração de caixa insuficiente: EBITDA ajustado de R$ 213 mi em 9M26 contra ~R$ 340 mi/ano de juros; o cupom depende de venda de ativos e de recebíveis.",
        "Novo default: vencimento antecipado automático sem cura; o recovery numa nova reestruturação depende do EV (0,15-0,35x a receita) e da concorrência com fornecedores.",
        "Refinanciamento de R$ 2,2 bi em 2028-29 com acesso a crédito limitado pela escritura (R$ 750 mi de dívida nova).",
        "Liquidez do papel: lotes pequenos e poucos negócios; a saída no secundário não é garantida.",
        "Suporte dos acionistas de referência: aportaram R$ 12 bi em 2024, mas não há compromisso de novo aporte.",
    ], size=10.5)
    dk.card(s, 6.78, 1.5, 6.0, 5.2, "Próximos passos", [
        "Monitorar o secundário da AMERF2: janelas de vendedor forçado (set-out/26, 12-20% do PU) dão TIR muito acima do alvo; buscar blocos da AMERE2 com mesas.",
        "Escritura assinada e aditamentos: prioridade da AMERE2, eventos de vencimento antecipado e cesta de dívida.",
        "Cronograma do cash sweep: HNT (Oba), recebíveis da Uni.Co, imóveis em leilão (Laranjeiras e Tijuca).",
        "Calibrar probabilidade de default e recovery no modelo da companhia (v3) com o 4T26.",
        "Definir tamanho da posição e limite de concentração por série.",
    ], size=10.5)

    # ------------------------------------------------------------------ anexo: DRE, BP, DFC
    h, hc, hr = D["h"], D["hcols"], D["hrows"]
    per = ["2021A", "2022A", "2023A", "2024A", "2025A", "9M26"]
    perb = ["2021A", "2022A", "2023A", "2024A", "2025A", "3T26"]

    def hv(lab, c):
        v = h.cell(hr[lab], hc[c]).value
        return br(v, 0)

    def stmt(title, sub, labs, cols, totals):
        s = dk.prep(next(it), title, sub, "Fonte | CVM (DFP/ITR consolidados, vale a reapresentação mais recente); base histórica em três demonstrações.")
        rows = [["R$ milhões"] + [c.replace("A", "") for c in cols]]
        st = ["h"]
        for lab in labs:
            nm = lab if isinstance(lab, str) else lab[0]
            key = lab if isinstance(lab, str) else lab[1]
            rows.append([nm] + [hv(key, c) for c in cols])
            st.append("t" if key in totals else "n")
        dk.table(s, rows, 0.53, 1.5, [5.0] + [1.2] * len(cols), rowh=0.3, size=9.5, styles=st)

    stmt("Anexo | Demonstração do resultado", "Histórico consolidado (R$ milhões); 2021 reapresentado", [
        "Receita operacional líquida", "Custo das mercadorias vendidas e serviços prestados", "Lucro bruto", "Despesas com vendas",
        "Despesas gerais e administrativas", "Outras receitas (despesas) operacionais",
        ("EBIT", "Lucro (prejuízo) operacional antes do resultado financeiro (EBIT)"), "Depreciação e amortização (fluxo de caixa)",
        "EBITDA (EBIT + D&A)", "Resultado financeiro", "Lucro (prejuízo) antes do IR/CS", "Resultado das operações descontinuadas",
        "Lucro líquido (prejuízo) do período"], per,
        {"Lucro bruto", "Lucro (prejuízo) operacional antes do resultado financeiro (EBIT)", "EBITDA (EBIT + D&A)", "Lucro líquido (prejuízo) do período"})
    stmt("Anexo | Balanço patrimonial", "Histórico consolidado (R$ milhões, fim do período)", [
        "Caixa e equivalentes de caixa", "Contas a receber de clientes", "Estoques", "Ativos mantidos para venda (operações descontinuadas)",
        "Total do ativo circulante", "Imobilizado", "Ativo de direito de uso", "TOTAL DO ATIVO",
        ("Fornecedores (CP)", "Fornecedores"), ("Risco sacado", "Risco sacado (CP + LP)"),
        ("Dívida bruta (empréstimos + debêntures)", "Dívida bruta (empréstimos + debêntures, CP + LP)"),
        ("Dívida líquida", "Dívida líquida (dívida bruta − caixa − TVM)"), ("Arrendamentos (CP + LP)", "Passivo de arrendamento (CP + LP)"),
        "Total do patrimônio líquido"], perb,
        {"TOTAL DO ATIVO", "Total do ativo circulante", "Total do patrimônio líquido", "Dívida líquida (dívida bruta − caixa − TVM)"})
    stmt("Anexo | Fluxo de caixa", "Histórico consolidado (R$ milhões)", [
        "Caixa líquido das atividades operacionais", "Juros pagos sobre empréstimos e debêntures", "Aquisição de imobilizado e intangível",
        "Títulos e valores mobiliários e FIDC", "Caixa líquido das atividades de investimento",
        "Captações de empréstimos, financiamentos e debêntures", "Liquidações e amortizações de dívida", ("Risco sacado (financiamento)", "Risco sacado#2"),
        "Pagamentos de passivo de arrendamento", "Aumento de capital e adiantamentos", "Caixa líquido das atividades de financiamento",
        "Aumento (redução) de caixa e equivalentes",
        ("FCL após arrendamentos", "Fluxo de caixa livre após arrendamentos (operacional + capex + arrendamentos pagos)")], per,
        {"Caixa líquido das atividades operacionais", "Caixa líquido das atividades de investimento", "Caixa líquido das atividades de financiamento",
         "Fluxo de caixa livre após arrendamentos (operacional + capex + arrendamentos pagos)"})

    s = dk.prep(next(it), "Anexo | Metodologia e fontes",
                "Roteiro de análise Vision aplicado ao caso Americanas", "Fonte | Repositório Análise de Crédito: cases/americanas.")
    dk.bullets(s, [
        "Precificação da 22ª emissão v3 (padrão Oncoclínicas, template CRI Itaú): timeline mensal em dias úteis, VNU após eventos pagos (SND/B3), PU PAR = VNU + juros desde o último cupom; cenários adimplente, saída no secundário e inadimplência; TIR, MOIC, preço máximo e tabelas de dados.",
        "Recovery pré-RJ: R$ 1,00 de crédito = R$ 1,00 de debênture (cl. 6.2.6.3) com CDI realizado (BCB, SGS 12) e curva DI, descontado a IPCA (SGS 433) + taxa real; pacote da Opção II pela proporção ações/debêntures da DFP 2024 e preço de referência da AMER3 (B3).",
        "Eventos das debêntures: SND/B3 (PU de eventos, PU histórico, agenda), conciliados com o ITR 3T26 e fatos relevantes. Agente fiduciário: Vórtx.",
        "Dados da companhia: releases de resultados (2021-3T26) e CVM (DFP 2021-2025, ITR 1T26-3T26), sempre pela versão mais recente (reapresentações).",
        "Documentos: Plano de RJ consolidado (16/07/2024) e minuta da escritura; DFP 2023 (créditos do PRJ); DFP 2024 (implementação); ITR 3T26 (encerramento da RJ).",
        "Secundário: negócios e PU diário da B3 (jan/25 a dez/26); % do PU = preço ÷ PU do dia; ponderação por volume. O PU da B3 bate com a reconstrução pelo CDI (diferença ~0,02%). Premissas a validar: probabilidade de default (50%) e recovery (50%), data do default (jul/27), retorno do comprador (CDI + 10%).",
    ], 0.53, 1.55, 12.2, 5.2, 11)
    prs.save(out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=rz.TEMPLATE)
    ap.add_argument("--px", default=PX)
    ap.add_argument("--out", default=os.path.join(HERE, "VisionBrazil_Americanas_v3.pptx"))
    a = ap.parse_args()
    if not rz.SKILL:
        raise SystemExit("Defina PPTX_SKILL com o diretório do skill pptx (scripts add_slide.py e clean.py).")
    print("ok", build(a.template, a.px, a.out))
