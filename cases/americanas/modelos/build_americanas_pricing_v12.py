"""Americanas: precificação v12 a partir da v11.

Decisão de preço passa a olhar só o retorno no default (o retorno esperado sai da análise).
Novos blocos nas abas Model (tabelas de dados do Excel, mesma lógica de saída da v11):
  - Y79: preço máximo (% do PU PAR) para TIR no default = TIR-alvo, taxa de saída × haircut (canto = J49, r1 = D48, r2 = D58);
  - Y88: preço máximo por TIR-alvo × haircut, taxa IPCA + 30% (canto = J49, r1 = D48, r2 = D51);
  - Y96: MOIC no default, taxa de saída × preço de entrada (canto = J46, r1 = D35, r2 = D58).
As grades de TIR no default preço × taxa para haircut de 10/20/30% saem de rodadas do modelo com --haircut
(o bloco Y70 recalcula com o haircut de D48).

Uso: python3 build_americanas_pricing_v12.py [--base v11.xlsx] [--out v12.xlsx] [--preco p] [--taxa t] [--haircut h]
"""
import argparse
import copy
import os

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import DataTableFormula

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v11.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v12.xlsx")
PRECOS = [0.10, 0.15, 0.20, 0.25, 0.30, 0.35, 0.40]
TAXAS = [0.20, 0.25, 0.30, 0.35, 0.40]
HAIRCUTS = [0.0, 0.10, 0.20, 0.30]
HURDLES = [0.15, 0.20, 0.25, 0.30]


def style(dst, src, fmt=None):
    dst.font, dst.fill, dst.border = copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border)
    dst.alignment, dst.number_format = copy.copy(src.alignment), fmt or src.number_format


def block(ws, top, title, label, corner, cols, rows, r1, r2, fmt="0.0%"):
    ws[f"Y{top}"] = title
    style(ws[f"Y{top}"], ws["G72"])
    r0 = top + 1
    ws[f"Y{r0}"] = label
    style(ws[f"Y{r0}"], ws["G73"])
    ws[f"Z{r0}"] = corner
    style(ws[f"Z{r0}"], ws["H73"], fmt)
    letters = [get_column_letter(27 + i) for i in range(len(cols))]       # AA, AB, ...
    for c, v in zip(letters, cols):
        ws[f"{c}{r0}"] = v
        style(ws[f"{c}{r0}"], ws["I73"], "0%")
    for i, v in enumerate(rows):
        r = r0 + 1 + i
        ws[f"Z{r}"] = v
        style(ws[f"Z{r}"], ws["H74"], "0%")
        for c in letters:
            ws[f"{c}{r}"].value = None
            style(ws[f"{c}{r}"], ws["I74"], fmt)
    ref = f"AA{r0 + 1}:{letters[-1]}{r0 + len(rows)}"
    ws[f"AA{r0 + 1}"] = DataTableFormula(ref=ref, ca="1", dt2D="1", dtr="1", r1=r1, r2=r2)


def model(ws, preco, taxa, haircut):
    ws["D35"], ws["D58"], ws["D48"] = preco, taxa, haircut
    ws["Y70"] = "TIR (%a.a.) no default: taxa de saída × preço de entrada (haircut de D48)"
    block(ws, 79, "Preço máximo (% do PU PAR) para TIR no default = TIR-alvo (D51): taxa de saída × haircut",
          "Taxa de saída (IPCA +) \\ haircut de face", "=J49", HAIRCUTS, TAXAS, "D48", "D58")
    block(ws, 88, "Preço máximo (% do PU PAR) no default: TIR-alvo × haircut (taxa de saída de D58)",
          "TIR-alvo \\ haircut de face", "=J49", HAIRCUTS, HURDLES, "D48", "D51")
    block(ws, 96, "MOIC no default: taxa de saída × preço de entrada (haircut de D48)",
          "Taxa de saída (IPCA +) \\ preço de entrada (% do PU PAR)", "=J46", PRECOS, TAXAS, "D35", "D58", "0.00x")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--preco", type=float, default=0.40)
    ap.add_argument("--taxa", type=float, default=0.30)
    ap.add_argument("--haircut", type=float, default=0.0)
    a = ap.parse_args()
    wb = load_workbook(a.base)
    for name in ("Model AMERE2", "Model AMERF2"):
        model(wb[name], a.preco, a.taxa, a.haircut)
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
