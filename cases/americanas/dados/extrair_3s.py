"""Extrai as demonstrações consolidadas (balanço, DRE, fluxo de caixa) para a base histórica de três demonstrações.

Fontes:
  - PDFs das demonstrações completas (DFP 2022, 2023 e 2024; ITRs 1T26, 2T26, 3T26): quadros consolidados, linhas como publicadas.
  - Dados abertos da CVM (americanas_cvm_dfp_itr.csv): DFP 2025 (2025 e 2024 reapresentado, sem PDF enviado) e DFP 2021 original
    (só para a aba de conflitos). Contas folha de cada entrega, com a descrição da própria entrega.
Saída: americanas_3s_bruto.csv (fonte, data do documento, demonstração, período, linha como publicada, valor em R$ mm).

Uso: python3 extrair_3s.py <txt_dfp2022> <txt_dfp2023> <txt_dfp2024> <txt_itr1t26> <txt_itr2t26> <txt_itr3t26> [<txt_dfp2021_original>]
     (textos gerados por `pdftotext -layout` a partir dos PDFs, que não são versionados)
"""
import csv
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
CVM_CSV = os.path.join(HERE, "americanas_cvm_dfp_itr.csv")
OUT = os.path.join(HERE, "americanas_3s_bruto.csv")

NUM = re.compile(r"^\(?-?[\d\.]+(,\d+)?\)?$|^-$")


def val(t):
    if t == "-":
        return 0.0
    neg = t.startswith("(")
    v = float(t.replace(" ", "").strip("()").replace(".", "").replace(",", "."))
    return -v if neg else v


def by_position(ln, ends, ncols):
    """Linha com menos valores que colunas (células em branco): cada número vai para a coluna cuja data no cabeçalho termina mais perto."""
    if len(ends) != ncols:
        return None
    last_alpha = max((m.end() for m in re.finditer(r"[A-Za-zÀ-ú\)]\s", ln)), default=0)
    vals = [0.0] * ncols
    for m in re.finditer(r"\(?-?[\d\.]+(?:,\d+)?\)?|(?<!\S)-(?!\S)", ln):
        if m.start() < last_alpha:
            continue
        d = [abs(m.end() - e) for e in ends]
        j = d.index(min(d))
        if d[j] <= 8:
            vals[j] = val(m.group())
    return vals


def parse_block(lines, ncols, quadro, ends=()):
    """Linhas de um quadro -> [(seção, rótulo, [valores])]. Os últimos ncols tokens numéricos são os valores (antes deles pode vir a nota).
    Seções pelos cabeçalhos sem números: circulante/não circulante/PL no balanço; operacional/investimento/financiamento no fluxo."""
    sec = {"BPA": "AC", "BPP": "PC", "DRE": "DRE", "DFC": "OP"}[quadro]
    out, pend, orphan = [], "", []
    for ln in lines:
        if not ln.strip():
            continue
        parts = [p for p in re.split(r"\s{2,}", ln.strip()) if p]
        nums = []
        while parts and NUM.match(parts[-1].replace(" ", "")):
            nums.insert(0, parts.pop())
        label = " ".join(parts).strip()
        label = re.sub(r"\s+(\d{1,2}(/\d{1,2})?|\d+\([a-z]\)|\d\.\d\([a-z]\))$", "", label)
        up = label.upper()
        if nums and not label and len(nums) < ncols:
            orphan = nums
            continue
        if orphan and len(nums) == ncols and re.fullmatch(r"\d{1,2}", nums[0]):
            nums = nums + orphan
        orphan = []
        if label and 0 < len(nums) < ncols and not re.fullmatch(r"[\d\s,/\.]+", label):
            pv = by_position(ln, ends, ncols)
            if pv is not None:
                out.append([sec, label, pv])
                pend = ""
                continue
        if len(nums) < ncols:
            if not nums and quadro in ("BPA", "BPP") and up.startswith("NÃO CIRCULANTE"):
                sec = "ANC" if quadro == "BPA" else "PNC"
            elif not nums and quadro == "BPP" and up.startswith("PATRIMÔNIO LÍQUIDO"):
                sec = "PL"
            elif not nums and quadro == "DFC" and label.lower().startswith("fluxo de caixa das atividades de investimento"):
                sec = "INV"
            elif not nums and quadro == "DFC" and label.lower().startswith("fluxo de caixa das atividades de financiamento"):
                sec = "FIN"
            elif not nums and label in ("continuadas", "descontinuadas", "social", "controladas") and out and not pend:
                out[-1][1] = out[-1][1] + " " + label
            elif not nums and label and not label.lower().startswith(("fluxo de caixa", "circulante", "receitas (despesas)", "redução (aumento)",
                                                                       "aumento (redução)", "ajuste", "imposto de renda e contribuição social$")):
                pend = (pend + " " + label).strip() if pend else label
            continue
        vals = [val(t) for t in nums[-ncols:]]
        if not label and pend:
            label = pend
        elif pend and label and label[0].islower():
            label = pend + " " + label
        pend = ""
        if quadro == "DFC" and sec == "FIN" and re.match(r"(redução|aumento|aumento \(redução\)) (de|em) caixa|saldo (inicial|final)", label.lower()):
            sec = "CX"
        out.append([sec, label, vals])
    return out


def blocks(txt):
    """Localiza os quadros consolidados pelos títulos; cada quadro termina na nota de rodapé."""
    L = txt.split("\n")
    res = {}
    i = 0
    while i < len(L):
        t = L[i].strip().upper()
        if t not in ("BALANÇOS PATRIMONIAIS", "DEMONSTRAÇÕES DOS RESULTADOS", "DEMONSTRAÇÕES DOS FLUXOS DE CAIXA"):
            i += 1
            continue
        key = None
        if t.startswith("BALANÇOS PATRIMONIAIS"):
            key = "BPA" if "BPA" not in res else ("BPP" if "BPP" not in res else None)
        elif t.startswith("DEMONSTRAÇÕES DOS RESULTADOS") and "ABRANGENTES" not in t and "DRE" not in res:
            key = "DRE"
        elif t.startswith("DEMONSTRAÇÕES DOS FLUXOS DE CAIXA") and "DFC" not in res:
            key = "DFC"
        if key:
            j = i + 1
            while j < len(L) and not L[j].strip().startswith("As notas explicativas") and not L[j].strip().startswith("Transações que não envolvem caixa"):
                j += 1
            res[key] = L[i + 1:j]
            i = j
        i += 1
    return res


def header_skip(lines):
    """Remove o cabeçalho (até a linha com as datas) e devolve a posição final de cada data (colunas)."""
    for k, ln in enumerate(lines):
        if re.search(r"\d{2}/\d{2}/\d{4}", ln):
            return lines[k + 1:], [m.end() for m in re.finditer(r"\d{2}/\d{2}/\d{4}", ln)]
    return lines, []


B4 = lambda c, p: {"BPA": (4, {2: c, 3: p}), "BPP": (4, {2: c, 3: p})}
PDFS = [  # (posição do arquivo, fonte, data do documento, escala, quadros: {quadro: (nº de colunas, {índice do valor: período})})
    (1, "DFP 2022 (PDF)", "2023-11-16", 0.001, {"BPA": (6, {3: "2022", 4: "2021", 5: "2020"}), "BPP": (6, {3: "2022", 4: "2021", 5: "2020"}),
                                                "DRE": (4, {2: "2022", 3: "2021"}), "DFC": (4, {2: "2022", 3: "2021"})}),
    (2, "DFP 2023 (PDF)", "2024-08-05", 1, {"BPA": (6, {3: "2023", 4: "2022"}), "BPP": (6, {3: "2023", 4: "2022"}),
                                           "DRE": (4, {2: "2023", 3: "2022"}), "DFC": (4, {2: "2023", 3: "2022"})}),
    (3, "DFP 2024 (PDF)", "2025-03-27", 1, {**B4("2024", "2023"), "DRE": (4, {2: "2024", 3: "2023"}), "DFC": (4, {2: "2024", 3: "2023"})}),
    (4, "ITR 1T26 (PDF)", "2026-05-14", 1, {**B4("1T26", "2025"), "DRE": (4, {2: "1T26", 3: "1T25"}), "DFC": (4, {2: "3M26", 3: "3M25"})}),
    (5, "ITR 2T26 (PDF)", "2026-08-13", 1, {**B4("2T26", "2025"), "DRE": (8, {2: "2T26", 3: "2T25", 6: "6M26", 7: "6M25"}),
                                           "DFC": (4, {2: "6M26", 3: "6M25"})}),
    (6, "ITR 3T26 (PDF)", "2026-11-12", 1, {**B4("3T26", "2025"), "DRE": (8, {2: "3T26", 3: "3T25", 6: "9M26", 7: "9M25"}),
                                           "DFC": (4, {2: "9M26", 3: "9M25"})}),
]

# entregas da CVM usadas e o período que cada uma cobre (DFP: exercício e comparativo)
CVM_SEL = [("DFP 2025-12-31", "2024", "DFP 2025 (CVM)", "2026-03-25"), ("DFP 2025-12-31", "2025", "DFP 2025 (CVM)", "2026-03-25")]
# B2W Companhia Digital (mesmo CNPJ da Americanas S.A. até a reestruturação de 2021): exercícios 2017-2020, entrega mais recente de cada um
B2W_CSV = os.path.join(HERE, "b2w_cvm_dfp_2017_2020.csv")
B2W_SEL = [("DFP 2018-12-31", "2017", "DFP 2018 B2W (CVM)", "2019-02-28"), ("DFP 2019-12-31", "2018", "DFP 2019 B2W (CVM)", "2020-03-05"),
           ("DFP 2020-12-31", "2019", "DFP 2020 B2W (CVM)", "2021-03-11"), ("DFP 2021-12-31", "2020", "DFP 2021 Americanas, ex-B2W (CVM)", "2022-03-24")]


def dfp2021_original(path):
    """DFP 2021 original (formulário padrão da CVM, antes da reapresentação da fraude): contas consolidadas, só para a aba de conflitos."""
    L = open(path, encoding="utf-8").read().split("\n")
    out, on = [], False
    for ln in L:
        if ln.startswith("DFs Consolidadas / Balanço Patrimonial Ativo"):
            on = True
        if ln.startswith("DFs Consolidadas / Demonstração das Mutações"):
            break
        m = re.match(r"^\s*(\d(?:\.\d{2})*)\s+(.+?)\s{2,}(-?[\d\.]+)\s+(-?[\d\.]+)\s*$", ln)
        if on and m:
            cd = m.group(1)
            q = {"1": "BPA", "2": "BPP", "3": "DRE", "6": "DFC"}.get(cd[0])
            if q and cd.count(".") <= 2:
                out.append({"fonte": "DFP 2021 original, antes da reapresentação (PDF)", "data_doc": "2022-03-24", "quadro": q, "secao": SEC(cd),
                            "periodo": "2021", "codigo": cd, "linha": m.group(2).strip(), "folha": 0,
                            "valor_rs_mm": round(float(m.group(3).replace(".", "")) / 1000.0, 3)})
    return out
STMT = {"BPA_con": "BPA", "BPP_con": "BPP", "DRE_con": "DRE", "DFC_MI_con": "DFC"}


def SEC(cd):
    return {"1.01": "AC", "1.02": "ANC", "2.01": "PC", "2.02": "PNC", "2.03": "PL", "6.01": "OP", "6.02": "INV", "6.03": "FIN",
            "6.04": "CX", "6.05": "CX"}.get(cd[:4], "DRE" if cd.startswith("3") else ("TOT" if cd in ("1", "2", "6") else cd[:4]))


def cvm_rows(path=CVM_CSV, sel=CVM_SEL):
    rows = list(csv.DictReader(open(path, encoding="utf-8")))
    out = []
    for fonte, y, nome, dt in sel:
        sub = [r for r in rows if r["fonte"] == fonte and r["demonstracao"] in STMT and r["dt_fim"] == f"{y}-12-31"
               and (r["dt_ini"] in ("", f"{y}-01-01"))]
        val = {(r["demonstracao"], r["cd_conta"]): float(r["valor_rs_mil"]) / 1000.0 for r in sub}
        for r in sub:
            cd, dm = r["cd_conta"], r["demonstracao"]
            kids = [v for (d2, c2), v in val.items() if d2 == dm and c2.startswith(cd + ".") and c2.count(".") == cd.count(".") + 1]
            resid = val[(dm, cd)] - sum(kids)
            base = {"fonte": nome, "data_doc": dt, "quadro": STMT[dm], "secao": SEC(cd), "periodo": y, "codigo": cd, "linha": r["ds_conta"].strip()}
            if cd.count(".") <= 1 or cd in ("6.05.01", "6.05.02"):        # totais publicados (para os checks)
                out.append({**base, "folha": 0, "valor_rs_mm": round(val[(dm, cd)], 3)})
            if (not kids or abs(resid) > 0.0005) and cd.count(".") >= 1 and not cd.startswith("6.05"):
                # folha, ou saldo da conta-mãe não aberto nas filhas (ex.: intangível de 2024 só na conta 1.02.04.01)
                out.append({**base, "folha": 1, "valor_rs_mm": round(resid if kids else val[(dm, cd)], 3)})
    return out


def main(paths):
    out = []
    for idx, fonte, dt, esc, spec in PDFS:
        txt = open(paths[idx - 1], encoding="utf-8").read()
        bl = blocks(txt)
        for q, (ncols, cols) in spec.items():
            body, ends = header_skip(bl[q])
            for sec, label, vals in parse_block(body, ncols, q, ends):
                for ci, per in cols.items():
                    out.append({"fonte": fonte, "data_doc": dt, "quadro": q, "secao": sec, "periodo": per, "codigo": "", "linha": label,
                                "folha": 1, "valor_rs_mm": round(vals[ci] * esc, 3)})
    out += cvm_rows()
    if os.path.exists(B2W_CSV):
        out += cvm_rows(B2W_CSV, B2W_SEL)
    if len(paths) > 6:
        out += dfp2021_original(paths[6])
    with open(OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(out[0].keys()))
        w.writeheader()
        w.writerows(out)
    print(len(out), "linhas ->", OUT)


if __name__ == "__main__":
    main(sys.argv[1:8])
