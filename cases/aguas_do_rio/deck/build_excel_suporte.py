"""Gera o Excel de suporte do deck Águas do Rio: uma aba por slide com os dados
de cada gráfico (e o gráfico nativo refeito) e cada tabela, mais um índice.
Lê diretamente o pptx commitado; não precisa do template."""
import re, sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Emu
from pptx.enum.chart import XL_CHART_TYPE as T
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

AQUI = Path(__file__).parent
PPTX = AQUI / "VisionBrazil_AguasDoRio_v1.pptx"
OUT = AQUI / "VisionBrazil_AguasDoRio_v1_suporte.xlsx"
NAVY, LIGHT, GREY = "0B2A4A", "EEF3F8", "595959"
HDR = PatternFill("solid", fgColor=NAVY)
ZEBRA = PatternFill("solid", fgColor=LIGHT)
THIN = Border(bottom=Side(style="thin", color="D9D9D9"))
PALETA = ["0B2A4A", "17599E", "5986C5", "8FAADC", "A6A6A6", "C00000", "ED7D31", "70AD47"]
NUM = re.compile(r"^\(?-?\d{1,3}(\.\d{3})*(,\d+)?\)?%?$|^\(?-?\d+(,\d+)?\)?%?$")

def num(txt):
    s = txt.strip().replace("\u2212", "-")
    if not s or not NUM.match(s):
        return txt, None
    neg = s.startswith("(") and s.endswith(")")
    pct = s.endswith("%")
    core = s.strip("()%").replace(".", "").replace(",", ".")
    try:
        v = float(core)
    except ValueError:
        return txt, None
    v = -abs(v) if neg else v
    if not pct and "." not in s and "," not in s and 1900 <= v <= 2100:
        return int(v), "0"
    dec = len(core.split(".")[1]) if "." in core else 0
    fmt = "#,##0" + ("." + "0" * dec if dec else "")
    if pct:
        return v / 100, fmt.replace("#,##0", "0") + "%"
    return v, fmt

def cor_serie(s):
    for get in (lambda: s.format.fill.fore_color.rgb, lambda: s.format.line.color.rgb):
        try:
            c = get()
            if c is not None:
                return str(c)
        except Exception:
            pass
    return None

def textos(slide):
    titulo = sub = fonte = ""
    itens = []
    for sh in slide.shapes:
        if not sh.has_text_frame or not sh.text_frame.text.strip():
            continue
        t = sh.text_frame.text.strip()
        top = Emu(sh.top or 0).inches
        itens.append((top, t, sh))
    itens.sort(key=lambda x: x[0])
    for top, t, sh in itens:
        if not titulo and top < 0.9:
            titulo = t
        elif not sub and 0.9 <= top < 1.3 and len(t) > 25:
            sub = t
        if t.lower().startswith("fonte"):
            fonte = t
    return titulo or (itens[0][1] if itens else ""), sub, fonte

def nome_aba(n, titulo, usados):
    base = re.sub(r"[\[\]:*?/\\]", "", titulo.split("\n")[0]).replace("|", "-")
    base = re.sub(r"\s+", " ", base).strip()
    nome = f"{n:02d} {base}"[:31].rstrip()
    k = 2
    while nome in usados:
        nome = f"{n:02d}-{k} {base}"[:31]
        k += 1
    usados.add(nome)
    return nome

def escreve_tabela(ws, r0, c0, tabela):
    rows = list(tabela.rows)
    for i, row in enumerate(rows):
        for j, cell in enumerate(row.cells):
            t = cell.text_frame.text.strip() if cell.text_frame else ""
            v, fmt = num(t) if i > 0 and j > 0 else (t, None)
            x = ws.cell(r0 + i, c0 + j, v)
            if fmt:
                x.number_format = fmt
            x.alignment = Alignment(wrap_text=True, vertical="center",
                                    horizontal="right" if fmt else "left")
            if i == 0:
                x.fill, x.font = HDR, Font(bold=True, color="FFFFFF")
            else:
                x.border = THIN
                if i % 2 == 0:
                    x.fill = ZEBRA
    return len(rows), max(len(r.cells) for r in rows)

def escreve_grafico(ws, r0, c0, chart, titulo):
    plots = list(chart.plots)
    cats = list(plots[0].categories)
    series = [(p, s) for p in plots for s in p.series]
    ws.cell(r0, c0, "Categoria").fill = HDR
    ws.cell(r0, c0).font = Font(bold=True, color="FFFFFF")
    for i, c in enumerate(cats):
        ws.cell(r0 + 1 + i, c0, c if not isinstance(c, str) else (num(c)[0] if num(c)[1] and len(c) > 4 else c))
    for j, (p, s) in enumerate(series):
        h = ws.cell(r0, c0 + 1 + j, s.name or f"Série {j+1}")
        h.fill, h.font = HDR, Font(bold=True, color="FFFFFF")
        h.alignment = Alignment(wrap_text=True)
        for i, v in enumerate(s.values):
            x = ws.cell(r0 + 1 + i, c0 + 1 + j, v)
            x.number_format = "#,##0.0" if v is None or abs(v) >= 10 else "#,##0.00"
    n = len(cats)
    if n == 0 or not series:
        return n + 1, len(series) + 1
    # gráfico nativo
    def base(ct):
        if ct in (T.LINE, T.LINE_MARKERS, T.LINE_STACKED, T.LINE_MARKERS_STACKED):
            return LineChart()
        g = BarChart()
        g.type = "bar" if ct in (T.BAR_CLUSTERED, T.BAR_STACKED, T.BAR_STACKED_100) else "col"
        if ct in (T.COLUMN_STACKED, T.BAR_STACKED, T.COLUMN_STACKED_100, T.BAR_STACKED_100):
            g.grouping, g.overlap = "stacked", 100
        if ct in (T.COLUMN_STACKED_100, T.BAR_STACKED_100):
            g.grouping = "percentStacked"
        return g
    principal = None
    col = c0 + 1
    catref = Reference(ws, min_col=c0, min_row=r0 + 1, max_row=r0 + n)
    for p in plots:
        try:
            ct = chart.chart_type if p is plots[0] else None
        except Exception:
            ct = None
        tag = p._element.tag.split("}")[1]
        if ct is None:
            ct = T.LINE_MARKERS if tag == "lineChart" else T.COLUMN_CLUSTERED
        g = base(ct)
        k = len(p.series)
        if k == 0:
            continue
        data = Reference(ws, min_col=col, max_col=col + k - 1, min_row=r0, max_row=r0 + n)
        g.add_data(data, titles_from_data=True)
        g.set_categories(catref)
        for idx, (ser, src) in enumerate(zip(g.series, p.series)):
            c = cor_serie(src) or PALETA[(col - c0 - 1 + idx) % len(PALETA)]
            if isinstance(g, LineChart):
                ser.graphicalProperties.line.solidFill = c
                ser.graphicalProperties.line.width = 22000
                ser.smooth = False
            else:
                ser.graphicalProperties.solidFill = c
                ser.graphicalProperties.line.solidFill = c
        col += k
        if principal is None:
            principal = g
        else:
            principal += g
    if principal is None:
        return n + 1, len(series) + 1
    principal.title = titulo[:80] if titulo else None
    principal.height, principal.width = 7.5, 16
    principal.legend.position = "b"
    if len(series) == 1:
        principal.legend = None
    ws.add_chart(principal, f"{get_column_letter(c0 + len(series) + 2)}{r0}")
    return max(n + 1, 16), len(series) + 1

def main():
    prs = Presentation(PPTX)
    wb = Workbook()
    idx = wb.active
    idx.title = "Índice"
    idx["A1"] = "Águas do Rio | Excel de suporte da apresentação"
    idx["A1"].font = Font(bold=True, size=14, color=NAVY)
    idx["A2"] = f"Dados extraídos de {PPTX.name}: uma aba por slide com os gráficos (dados + gráfico nativo) e as tabelas."
    idx["A2"].font = Font(italic=True, color=GREY)
    for j, h in enumerate(["Slide", "Aba", "Título", "Gráficos", "Tabelas"], 1):
        c = idx.cell(4, j, h); c.fill, c.font = HDR, Font(bold=True, color="FFFFFF")
    usados, linha, tot_g, tot_t = {"Índice"}, 5, 0, 0
    for n, slide in enumerate(prs.slides, 1):
        charts = [sh for sh in slide.shapes if sh.has_chart]
        tabs = [sh for sh in slide.shapes if sh.has_table]
        if not charts and not tabs:
            continue
        charts.sort(key=lambda s: (round(Emu(s.top).inches, 1), Emu(s.left).inches))
        tabs.sort(key=lambda s: (round(Emu(s.top).inches, 1), Emu(s.left).inches))
        titulo, sub, fonte = textos(slide)
        ws = wb.create_sheet(nome_aba(n, titulo, usados))
        ws.sheet_view.showGridLines = False
        ws["A1"] = f"Slide {n} | {titulo.replace(chr(10), ' ')}"
        ws["A1"].font = Font(bold=True, size=13, color=NAVY)
        ws["A2"] = sub.replace("\n", " ")
        ws["A2"].font = Font(italic=True, color=GREY)
        ws["A3"] = fonte.replace("\n", " ")
        ws["A3"].font = Font(size=8, color=GREY)
        ws["H1"] = '=HYPERLINK("#\'Índice\'!A1","← Índice")'
        ws["H1"].font = Font(color="0563C1", underline="single")
        r, maxc = 5, 1
        conc = titulo.startswith("Análise de concorrentes")
        empresas = ["Águas do Rio", "Aegea", "Sabesp", "Copasa", "Sanepar"]
        for k, sh in enumerate(charts, 1):
            ch = sh.chart
            try:
                tt = ch.chart_title.text_frame.text if ch.has_title else ""
            except Exception:
                tt = ""
            if conc:
                tt = f"{empresas[(k - 1) % 5]} | {ch.plots[0].series[0].name}"
            rot = f"Gráfico {k}" + (f" | {tt}" if tt else "")
            ws.cell(r, 1, rot).font = Font(bold=True, color=NAVY)
            h, w = escreve_grafico(ws, r + 1, 1, ch, tt or titulo.split("\n")[0])
            r += h + 3
            maxc = max(maxc, w)
        for k, sh in enumerate(tabs, 1):
            ws.cell(r, 1, f"Tabela {k}").font = Font(bold=True, color=NAVY)
            h, w = escreve_tabela(ws, r + 1, 1, sh.table)
            r += h + 3
            maxc = max(maxc, w)
        ws.column_dimensions["A"].width = 34
        for c in range(2, maxc + 2):
            ws.column_dimensions[get_column_letter(c)].width = 16
        tot_g += len(charts); tot_t += len(tabs)
        idx.cell(linha, 1, n)
        lk = idx.cell(linha, 2, ws.title)
        lk.hyperlink = f"#'{ws.title}'!A1"
        lk.font = Font(color="0563C1", underline="single")
        idx.cell(linha, 3, titulo.replace("\n", " "))
        idx.cell(linha, 4, len(charts)); idx.cell(linha, 5, len(tabs))
        linha += 1
    idx.cell(linha + 1, 3, "Total").font = Font(bold=True)
    idx.cell(linha + 1, 4, f"=SUM(D5:D{linha-1})"); idx.cell(linha + 1, 5, f"=SUM(E5:E{linha-1})")
    for c, w in zip("ABCDE", (7, 32, 60, 10, 10)):
        idx.column_dimensions[c].width = w
    wb.save(OUT)
    print(f"{OUT.name}: {len(wb.sheetnames)-1} abas, {tot_g} gráficos, {tot_t} tabelas")

if __name__ == "__main__":
    main()
