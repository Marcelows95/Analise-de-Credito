"""Gera concorrentes_dados.py: receita líquida, EBITDA e dívida líquida/EBITDA de 2022 a 2025 e LTM set/26
de Sabesp, Copasa, Sanepar e Aegea (CVM, dados abertos: DFP 2023 e 2025, ITR 2026).

Uso: python3 prep_concorrentes.py <dir_cvm>   (pasta com dfp_cia_aberta_<DEM>_<con|ind>_<ano>.csv e itr_cia_aberta_<DEM>_con_2026.csv)
EBITDA = resultado antes do resultado financeiro (3.05) + depreciação e amortização da DFC (6.01.01.*).
Receita = 3.01 (inclui receita de construção, ICPC 01). Dívida bruta = 2.01.04 + 2.02.01; caixa = 1.01.01 + 1.01.02.
"""
import csv, os, pprint, re, sys

cvm = sys.argv[1]
CO = [("Sabesp", "43.776.517/0001-80", "con"), ("Copasa", "17.281.106/0001-03", "con"),
      ("Sanepar", "76.484.013/0001-45", "ind"), ("Aegea", "08.827.501/0001-58", "con")]
cache = {}


def rows(src, kind, ci, ano):
    fn = f"{src}_cia_aberta_{kind}_{ci}_{ano}.csv"
    if fn not in cache:
        p = os.path.join(cvm, fn)
        cache[fn] = list(csv.DictReader(open(p, encoding="latin1"), delimiter=";")) if os.path.exists(p) else []
    return cache[fn]


def val(src, kind, ci, ano, cnpj, dref, code, ordem, ini=None):
    tot = 0.0
    for r in rows(src, kind, ci, ano):
        if r["CNPJ_CIA"] != cnpj or r["DT_REFER"] != dref or r["ORDEM_EXERC"] != ordem:
            continue
        if ini and r.get("DT_INI_EXERC") != ini:
            continue
        if code == "DA":
            ok = r["CD_CONTA"].startswith("6.01.01.") and re.match(r"Deprecia|Amortiza", r["DS_CONTA"], re.I)
        else:
            ok = r["CD_CONTA"] == code
        if ok:
            tot += float(r["VL_CONTA"]) * (1000 if r["ESCALA_MOEDA"] == "MIL" else 1) / 1e9
            if code != "DA":
                break
    return tot


ULT, PEN = "ÚLTIMO", "PENÚLTIMO"
out = {}
for nome, cnpj, ci in CO:
    d = {}
    for y, ano, ordem in ((2022, 2023, PEN), (2023, 2023, ULT), (2024, 2025, PEN), (2025, 2025, ULT)):
        dref = f"{ano}-12-31"
        cc = ci if val("dfp", "DRE", ci, ano, cnpj, dref, "3.01", ordem) else "ind"  # Sabesp só consolida a partir de 2024
        f = lambda kind, code: val("dfp", kind, cc, ano, cnpj, dref, code, ordem)
        rev, ebit, da = f("DRE", "3.01"), f("DRE", "3.05"), abs(f("DFC_MI", "DA"))
        db = f("BPP", "2.01.04") + f("BPP", "2.02.01")
        cx = f("BPA", "1.01.01") + f("BPA", "1.01.02")
        d[str(y)] = dict(rev=rev, ebitda=ebit + da, dl=db - cx)
    # LTM set/26 = 2025 + 9M26 - 9M25; balanço de 30/09/2026
    g = lambda kind, code, ordem, ini=None: val("itr", kind, "con" if ci == "con" else ci, 2026, cnpj, "2026-09-30", code, ordem, ini)
    rev = d["2025"]["rev"] + g("DRE", "3.01", ULT, "2026-01-01") - g("DRE", "3.01", PEN, "2025-01-01")
    ebit25 = d["2025"]["ebitda"]
    e = g("DRE", "3.05", ULT, "2026-01-01") + abs(g("DFC_MI", "DA", ULT)) - g("DRE", "3.05", PEN, "2025-01-01") - abs(g("DFC_MI", "DA", PEN))
    db = g("BPP", "2.01.04", ULT) + g("BPP", "2.02.01", ULT)
    cx = g("BPA", "1.01.01", ULT) + g("BPA", "1.01.02", ULT)
    d["LTM"] = dict(rev=rev, ebitda=ebit25 + e, dl=db - cx) if db else None
    out[nome] = {k: (None if v is None else {a: round(b, 2) for a, b in v.items()}) for k, v in d.items()}
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "concorrentes_dados.py"), "w") as fo:
    fo.write('"""Gerado por prep_concorrentes.py (CVM, dados abertos). R$ bi."""\nCONC = ' + pprint.pformat(out, width=140) + "\n")
pprint.pprint(out, width=140)
