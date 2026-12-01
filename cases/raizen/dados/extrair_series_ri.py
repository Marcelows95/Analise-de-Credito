"""Extrai as planilhas de dados do RI da Raízen (séries históricas e fundamentos trimestrais) para um CSV longo.

Uso: python3 extrair_series_ri.py saida.csv arquivo1.xlsx:FONTE1 arquivo2.xlsx:FONTE2 ...

Para cada aba, localiza a linha de cabeçalho com os trimestres (1T23, 2T23...; YTD vira 1S/9M/FY conforme o
trimestre final) e grava: fonte, aba, linha, rótulo, período, valor. Rótulos ficam na coluna A das planilhas do RI.
Colunas repetidas (ex.: comparativos à direita) são ignoradas: vale a primeira ocorrência do período.
"""
import csv
import re
import sys

from openpyxl import load_workbook

QRE = re.compile(r"^[1-4]T\d{2}$")


def periods(ws):
    for r in range(1, 12):
        cols = {}
        for c in ws[r]:
            v = c.value.strip() if isinstance(c.value, str) else None
            if v and QRE.match(v) and v not in cols.values():
                cols[c.column] = v
        if len(cols) >= 3:
            return r, cols
    return None, {}


def main(out, specs):
    rows = []
    for spec in specs:
        path, fonte = spec.rsplit(":", 1)
        wb = load_workbook(path, data_only=True)
        for ws in wb:
            hr, cols = periods(ws)
            if not cols:
                continue
            for r in range(hr + 1, ws.max_row + 1):
                lab = ws.cell(r, 1).value
                if not isinstance(lab, str) or not lab.strip():
                    continue
                for col, per in cols.items():
                    v = ws.cell(r, col).value
                    if isinstance(v, (int, float)):
                        rows.append([fonte, ws.title, r, " ".join(lab.split()), per, round(float(v), 4)])
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["fonte", "aba", "linha", "rotulo", "periodo", "valor"])
        w.writerows(rows)
    print(f"{len(rows)} valores -> {out}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2:])
