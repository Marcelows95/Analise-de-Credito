"""Gera valuation_dados.py (dados de mercado para as abas WACC, Comps e Suporte WACC).

Entradas (baixadas à parte; não versionadas):
  COTAHIST_A2024/2025/2026 (B3, séries históricas), daily-treasury-rates 2026 (nominal e real, US Treasury),
  dfp_cia_aberta_2025 e itr_cia_aberta_2026 (CVM, dados abertos), db261214.txt e ms261214.txt (ANBIMA).
Uso: python3 prep_valuation_dados.py <dir_cotahist> <dir_cvm> <dir_ust> <dir_anbima>
"""
import csv, datetime as dt, io, os, pprint, re, sys, zipfile

cot, cvm, ustd, anb = sys.argv[1:5]
TICK = ["SBSP3", "CSMG3", "SAPR11", "BOVA11"]
SPLIT = {"SBSP3": ("20260429", 5)}  # desdobramento 1:5 da Sabesp (ações 704,9 mi -> 3.524,5 mi)
px = {t: {} for t in TICK}
for fn in sorted(os.listdir(cot)):
    p = os.path.join(cot, fn)
    if fn.upper().endswith(".ZIP"):
        z = zipfile.ZipFile(p)
        f = io.TextIOWrapper(z.open(z.namelist()[0]), encoding="latin1")
    elif fn.upper().endswith(".TXT"):
        f = open(p, encoding="latin1")
    else:
        continue
    for l in f:
        if l[:2] == "01" and l[12:24].strip() in px and l[24:27] == "010":
            px[l[12:24].strip()][l[2:10]] = int(l[108:121]) / 100
for t, (d0, k) in SPLIT.items():
    px[t] = {d: (v / k if d < d0 else v) for d, v in px[t].items()}
days = sorted(set.intersection(*[set(v) for v in px.values()]))
last = days[-1]
# semanal: último pregão de cada semana, 105 semanas (104 retornos) terminando na semana do último pregão
wk = {}
for d in days:
    y, w, _ = dt.date(int(d[:4]), int(d[4:6]), int(d[6:])).isocalendar()
    wk[(y, w)] = d
weekly = [wk[k] for k in sorted(wk)][-105:]
W = [(d, [px[t][d] for t in TICK]) for d in weekly]
spot = {t: px[t][last] for t in TICK}


def ust(fn, col):
    rows = list(csv.DictReader(open(os.path.join(ustd, fn))))
    out = [(dt.datetime.strptime(r["Date"], "%m/%d/%Y").date().isoformat(), float(r[col])) for r in rows if r[col]]
    return sorted(out)


nom, real = dict(ust("ust2026.csv", "20 Yr")), dict(ust("ustreal2026.csv", "20 YR"))
ref = dt.date(int(last[:4]), int(last[4:6]), int(last[6:]))
U = [(d, nom[d], real.get(d)) for d in sorted(nom) if (ref - dt.date.fromisoformat(d)).days <= 90]

# CVM: R$ milhões
cache = {}


def rows(kind, src, ci):
    p = (f"{cvm}/dfp_cia_aberta_2025/dfp_cia_aberta_{kind}_{ci}_2025.csv" if src == "dfp"
         else f"{cvm}/itr_cia_aberta_2026/itr_cia_aberta_{kind}_{ci}_2026.csv")
    if p not in cache:
        cache[p] = list(csv.DictReader(open(p, encoding="latin1"), delimiter=";"))
    return cache[p]


def val(kind, src, ci, cnpj, dref, match, ini=None, ordem="ÚLTIMO"):
    for r in rows(kind, src, ci):
        if r["CNPJ_CIA"] != cnpj or r["DT_REFER"] != dref or r["ORDEM_EXERC"] != ordem:
            continue
        if ini and r.get("DT_INI_EXERC") != ini:
            continue
        ok = (r["CD_CONTA"] == match) if re.fullmatch(r"[\d.]+", match) else (
            r["CD_CONTA"].startswith("6.01.01.") and re.match(match, r["DS_CONTA"], re.I))
        if ok:
            return round(float(r["VL_CONTA"]) * (1000 if r["ESCALA_MOEDA"] == "MIL" else 1) / 1e6, 1)
    return 0.0


CO = [("Sabesp", "SBSP3", "43.776.517/0001-80", "con"), ("Copasa", "CSMG3", "17.281.106/0001-03", "con"),
      ("Sanepar", "SAPR11", "76.484.013/0001-45", "ind")]
comps = []
for n, t, cnpj, ci in CO:
    d = dict(nome=n, ticker=t, cnpj=cnpj)
    for k, code in (("rev", "3.01"), ("ebit", "3.05"), ("ni", "3.11")):
        d[k] = (val("DRE", "dfp", ci, cnpj, "2025-12-31", code), val("DRE", "itr", ci, cnpj, "2026-09-30", code, ini="2026-01-01"),
                val("DRE", "itr", ci, cnpj, "2026-09-30", code, ini="2025-01-01", ordem="PENÚLTIMO"))
    d["da"] = (val("DFC_MI", "dfp", ci, cnpj, "2025-12-31", r"Deprecia"), val("DFC_MI", "itr", ci, cnpj, "2026-09-30", r"Deprecia"),
               val("DFC_MI", "itr", ci, cnpj, "2026-09-30", r"Deprecia", ordem="PENÚLTIMO"))
    for k, code, kind in (("cx", "1.01.01", "BPA"), ("apl", "1.01.02", "BPA"), ("dcp", "2.01.04", "BPP"), ("dlp", "2.02.01", "BPP"),
                          ("pl", "2.03", "BPP")):
        d[k] = val(kind, "itr", ci, cnpj, "2026-09-30", code)
    for r in csv.DictReader(open(f"{cvm}/itr_cia_aberta_2026/itr_cia_aberta_composicao_capital_2026.csv", encoding="latin1"), delimiter=";"):
        if r["CNPJ_CIA"] == cnpj and r["DT_REFER"] == "2026-09-30":
            tot, tes = int(r["QT_ACAO_TOTAL_CAP_INTEGR"]), int(r["QT_ACAO_TOTAL_TESOURO"])
            if n == "Copasa":  # CVM reporta a Copasa em milhares de ações
                tot, tes = tot * 1000, tes * 1000
            d["acoes"] = tot - tes
    if t == "SAPR11":
        d["acoes"] = d["acoes"] / 5  # unit = 1 ON + 4 PN
    d["preco"] = spot[t]
    comps.append(d)

# ANBIMA: debêntures das SPEs e NTN-B
deb = []
for l in open(os.path.join(anb, "db261214.txt"), encoding="latin1"):
    p = l.strip().split("@")
    if len(p) > 12 and ("AGUAS DO RIO 4" in p[1] or "SANEAMENTO RIO 1" in p[1]):
        num = lambda s: float(s.replace(".", "").replace(",", ".")) if re.match(r"^-?[\d.,]+$", s) else None
        deb.append(dict(cod=p[0], emissor="Rio 1" if "RIO 1" in p[1] else "Rio 4", venc=p[2], idx=p[3], taxa=num(p[6]),
                        pu=num(p[10]), pupar=num(p[11]), dur=num(p[12])))
ntnb = []
for l in open(os.path.join(anb, "ms261214.txt"), encoding="latin1"):
    p = l.strip().split("@")
    if p[0] == "NTN-B":
        ntnb.append((p[4], float(p[7].replace(",", "."))))
out = dict(data_ref=last, tickers=TICK, semanal=W, ust=U, comps=comps, deb=deb, ntnb=ntnb, split=SPLIT)
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "valuation_dados.py"), "w") as f:
    f.write('"""Dados de mercado para o valuation (gerado por prep_valuation_dados.py; não editar à mão)."""\n')
    f.write("DADOS = " + pprint.pformat(out, width=140, compact=True) + "\n")
print(last, len(W), len(U), [(c["ticker"], c["preco"], c["acoes"]) for c in comps], len(deb), len(ntnb))
