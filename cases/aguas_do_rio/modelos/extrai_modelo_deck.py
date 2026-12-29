"""Gera modelos/deck_modelo_dados.py: DRE, fluxo de caixa, balanço e valuation de Rio 1 + Rio 4 (soma das abas)
a partir de uma cópia recalculada do modelo v1."""
import sys, openpyxl, pprint
src, out = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(src, data_only=True)
r1, r4 = wb["Rio 1"], wb["Rio 4"]
hdr = {r1.cell(3, c).value: c for c in range(5, 44)}
cols = ["2022", "2023", "2024", "2025", "9M26"] + [f"{y}e" for y in range(2026, 2034)]
rows = {
    "rol": 154, "custos": 170, "ebitda": 175, "da": 177, "ebit": 178, "recfin": 179, "despfin": 184, "resfin": 185,
    "lair": 186, "ir": 187, "lucro": 188,
    "wc": 195, "naocaixa": 196, "capex": 197, "outorga": 198, "arrend": 199, "fcff": 200, "jurosrec": 201, "juros": 202,
    "outfin": 203, "captacoes": 204, "amort": 205, "fc_antes": 206, "aportes": 207, "funding": 208, "dividendos": 209,
    "caixa": 218, "receber": 219, "tributos": 220, "irdif": 221, "intang": 222, "imob": 223, "outros_at": 224, "ativo": 225,
    "fornec": 226, "divida": 227, "outros_pas": 228, "pl": 229,
}
for k, r in rows.items():
    assert r1.cell(r, 2).value == r4.cell(r, 2).value, (k, r)
def v(ws, r, c):
    x = ws.cell(r, c).value
    return x if isinstance(x, (int, float)) else None
M = {}
for k, r in rows.items():
    M[k] = {}
    for lab in cols:
        a, b = v(r1, r, hdr[lab]), v(r4, r, hdr[lab])
        M[k][lab] = None if a is None and b is None else round(((a or 0) + (b or 0)) / 1e3, 1)
va = wb["Valuation"]
vh = {va.cell(3, c).value: c for c in range(12, 44)}
vrows = {"v_ebit": (33, 48), "v_ir": (34, 49), "v_nopat": (35, 50), "v_da": (36, 51), "v_wc": (37, 52), "v_capex": (38, 53),
         "v_arrend": (39, 54), "v_fcff": (40, 55), "v_pv": (41, 56)}
for k, (a, b) in vrows.items():
    M[k] = {lab: round(((va.cell(a, vh[lab]).value or 0) + (va.cell(b, vh[lab]).value or 0)) / 1e3, 1) for lab in vh if lab}
M["v_fator"] = {lab: round(va.cell(26, vh[lab]).value, 4) for lab in vh if lab}
M["v_ponte"] = dict(ev=va.cell(7, 7).value / 1e3, db=-va.cell(8, 7).value / 1e3, cx=va.cell(9, 7).value / 1e3,
                    eq=va.cell(11, 7).value / 1e3, pl=va.cell(12, 7).value / 1e3, wacc=va.cell(8, 14).value)
with open(out, "w") as f:
    f.write('"""Gerado por extrai_modelo.py a partir do modelo v1 recalculado (abas Rio 1, Rio 4 e Valuation). R$ mi; soma Rio 1 + Rio 4."""\n')
    f.write("COLS = " + repr(cols) + "\n")
    f.write("M = " + pprint.pformat(M, width=160, sort_dicts=False) + "\n")
print("ok")
