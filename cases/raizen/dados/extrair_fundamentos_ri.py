"""Extrai a planilha de fundamentos do RI da Raízen (2T26/27) para CSV.

Uso: python3 extrair_fundamentos_ri.py <planilha_ri.xlsx> [saida.csv]

Saída (uma linha por célula): aba, linha, rótulo, período, valor (R$ milhões ou unidade da linha).
Períodos: 1T26, 2T26, 3T26, 4T26, 1T27, 2T27 (trimestres; no balanço e na dívida são saldos de fim de trimestre),
1S26 e 1S27 (acumulado abr-set, colunas YTD da planilha) e FY26 (ano-safra 25/26, só na aba de investimentos).
"""
import csv
import os
import sys

from openpyxl import load_workbook

MAP = {"1T26": "1T26", "2T26": "2T26", "3T26": "3T26", "4T26": "4T26", "1T27": "1T27", "2T27": "2T27",
       "YTD 25'26": "1S26", "YTD 26'27": "1S27", "FY25'26": "FY26"}
SHEETS = ["RAÍZEN S.A", "BP RAÍZEN S.A", "DFC CONSOLIDADO", "DÍVIDA LÍQUIDA", "INVESTIMENTOS",
          "ETANOL, AÇÚCAR E BIOENERGIA", "DISTRIBUIÇÃO COMBUSTÍVEIS BR"]


def main(src, out):
    wb = load_workbook(src, data_only=True)
    rows = []
    for name in SHEETS:
        ws = wb[name]
        cols = {}
        for c in ws[5]:
            if isinstance(c.value, str) and c.value.strip() in MAP and MAP[c.value.strip()] not in cols.values():
                cols[c.column] = MAP[c.value.strip()]
        for r in range(7, ws.max_row + 1):
            lab = ws.cell(r, 1).value
            if not isinstance(lab, str) or not lab.strip():
                continue
            for col, per in cols.items():
                v = ws.cell(r, col).value
                if isinstance(v, (int, float)):
                    rows.append([name, r, " ".join(lab.split()), per, round(float(v), 4)])
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["aba", "linha", "rotulo", "periodo", "valor"])
        w.writerows(rows)
    print(f"{len(rows)} valores -> {out}")


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else os.path.join(here, "raizen_ri_fundamentos_2T27.csv"))
