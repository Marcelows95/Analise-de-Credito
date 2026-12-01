"""Motor de planilhas Vision Brazil: estilos, linhas com duas passadas (layout -> fórmulas) e recálculo no LibreOffice.

Usado pelos geradores de modelo dos casos (Raízen, Americanas). Convenção de cores: azul = premissa, verde = dado de fonte, preto = fórmula.
"""
import os
import subprocess

from openpyxl.styles import Border, Font, PatternFill, Side

# ----------------------------------------------------------------------------------------------- estilo Vision
A = "Arial"
F = Font(name=A, size=10, color="FF000000")
FB = Font(name=A, size=10, bold=True, color="FF000000")
FI = Font(name=A, size=10, italic=True, color="FF000000")
FG = Font(name=A, size=10, italic=True, color="FF7F7F7F")
FBLUE = Font(name=A, size=10, color="FF0000FF")
FGREEN = Font(name=A, size=10, color="FF008000")
FTITLE = Font(name=A, size=14, bold=True, color="FF0C2842")
FSEC = Font(name=A, size=10, bold=True, color="FFFFFFFF")
FNOTE = Font(name=A, size=9, italic=True, color="FF404040")
FRED = Font(name=A, size=10, bold=True, color="FFC00000")
FILL_SEC = PatternFill("solid", fgColor="FF0C2842")
FILL_SUB = PatternFill("solid", fgColor="FFDCEBF7")
FILL_IN = PatternFill("solid", fgColor="FFFFFCCB")
FILL_KEY = PatternFill("solid", fgColor="FFF2F2F2")
NUM = '#,##0;\\(#,##0\\);\\-'
NUM1 = '#,##0.0;\\(#,##0.0\\);\\-'
NUM2 = '#,##0.00;\\(#,##0.00\\);\\-'
NUM4 = '0.0000'
PCT = '0.0%;\\(0.0%\\);\\-'
PCT2 = '0.00%;\\(0.00%\\);\\-'
MULT = '0.0"x";\\(0.0"x"\\);\\-'
MULT2 = '0.00"x";\\(0.00"x"\\);\\-'
DT = "dd/mm/yyyy"
thin = Side(style="thin", color="FF000000")

# ----------------------------------------------------------------------------------------------- motor de linhas
class Sheet:
    """B rótulo, C unidade, D valor único/premissa, E.. colunas da linha do tempo. Duas passadas: layout -> fórmulas."""

    def __init__(self, ws, start_row, cols):
        self.ws, self.r0, self.cols = ws, start_row, cols
        self.spec, self.R = [], {}

    def sec(self, text):
        self.spec.append(("sec", text))

    def sub(self, text):
        self.spec.append(("sub", text))

    def blank(self):
        self.spec.append(("blank",))

    def note(self, text):
        self.spec.append(("note", text))

    def row(self, key, label, unit="", vals=None, d=None, fmt=NUM, style="line", vfont=None, dfont=None, dfmt=None, din=False, vin=()):
        self.spec.append(("row", key, label, unit, vals, d, fmt, style, vfont, dfont, dfmt, din, vin))

    def __call__(self, key):
        return self.R[key]

    def layout(self):
        r, seen = self.r0, set()
        for it in self.spec:
            if it[0] == "row":
                assert it[1] not in seen, f"chave duplicada: {it[1]}"
                seen.add(it[1])
                self.R[it[1]] = r
            r += 1
        return self

    def build(self):
        self.layout()
        ws, r = self.ws, self.r0
        last = 4 + len(self.cols)
        for it in self.spec:
            k = it[0]
            if k == "sec":
                for c in range(2, last + 1):
                    ws.cell(r, c).fill = FILL_SEC
                c = ws.cell(r, 2, it[1])
                c.font = FSEC
            elif k == "sub":
                for c in range(2, last + 1):
                    ws.cell(r, c).fill = FILL_SUB
                ws.cell(r, 2, it[1]).font = FB
            elif k == "note":
                ws.cell(r, 2, it[1]).font = FNOTE
            elif k == "row":
                _, key, label, unit, vals, d, fmt, style, vfont, dfont, dfmt, din, vin = it
                lf = {"line": F, "bold": FB, "grey": FG, "ital": FI, "key": FB}[style]
                ws.cell(r, 2, label).font = lf
                if unit:
                    ws.cell(r, 3, unit).font = FG
                if d is not None:
                    dv = d() if callable(d) else d
                    c = ws.cell(r, 4, dv)
                    c.number_format = dfmt or (fmt if not callable(fmt) else NUM)
                    c.font = dfont or (FBLUE if din else (FB if style in ("bold", "key") else F))
                    if din:
                        c.fill = FILL_IN
                if vals is not None:
                    for kk, col in self.cols.items():
                        v = vals(kk) if callable(vals) else vals.get(kk)
                        if v is None:
                            continue
                        c = ws[f"{col}{r}"]
                        c.value = v
                        c.number_format = fmt(kk) if callable(fmt) else fmt
                        if kk in vin:
                            c.font, c.fill = FBLUE, FILL_IN
                        elif vfont is not None:
                            c.font = vfont(kk) if callable(vfont) else vfont
                        else:
                            c.font = {"bold": FB, "key": FB, "grey": FI, "ital": FI}.get(style, F)
                if style == "key":
                    for c in range(2, last + 1):
                        ws.cell(r, c).fill = FILL_KEY
                        ws.cell(r, c).border = Border(top=thin)
            r += 1
        return self


def recalc(path, outdir):
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir, path],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=True, timeout=300)
    return os.path.join(outdir, os.path.basename(path))


