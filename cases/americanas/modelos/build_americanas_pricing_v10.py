"""Americanas: precificação v10 a partir da v9.

  1. Duration da dívida reestruturada no caso base: 5 anos (era 7). CDI e inflação forward passam a cobrir jul/29-jul/34.
  2. Sensibilidade à taxa de saída (taxa de negociação da dívida nova, D58), cruzada com o haircut de face (D48), em cada aba Model:
       - Q61: recovery de saída (% do crédito), por fórmula: (1 − haircut) × ((1 + cupom) ÷ ((1 + inflação fwd) × (1 + taxa)))^duration;
       - Q68: TIR no default (tabela de dados do Excel, r1 = D58, r2 = D48, canto = J45);
       - Q75: TIR esperada (tabela de dados do Excel, canto = K45).
     As tabelas de dados recalculam no Excel (fullCalcOnLoad); o LibreOffice também as calcula ao abrir.

Uso: python3 build_americanas_pricing_v10.py [--base v9.xlsx] [--out v10.xlsx] [--haircut h] [--taxa t]
"""
import argparse
import copy
import os

from openpyxl import load_workbook
from openpyxl.worksheet.formula import DataTableFormula

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v9.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v10.xlsx")
TAXAS = [0.20, 0.25, 0.30, 0.35, 0.40]
HAIRCUTS = [0.0, 0.10, 0.20, 0.30]
COLS = ["S", "T", "U", "V", "W"]


def style(dst, src, fmt=None):
    dst.font, dst.fill, dst.border = copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border)
    dst.alignment, dst.number_format = copy.copy(src.alignment), fmt or src.number_format


def block(ws, top, title, corner, table):
    """Bloco taxa de saída (colunas S:W) × haircut (linhas). corner: fórmula do canto; table: True = tabela de dados, senão fórmula."""
    ws[f"Q{top}"] = title
    style(ws[f"Q{top}"], ws["G72"])
    ws[f"Q{top + 1}"] = "Haircut \\ taxa de saída (IPCA +)"
    style(ws[f"Q{top + 1}"], ws["G73"])
    r0 = top + 1
    ws[f"R{r0}"] = corner
    style(ws[f"R{r0}"], ws["H73"], "0.0%")
    for c, t in zip(COLS, TAXAS):
        ws[f"{c}{r0}"] = t
        style(ws[f"{c}{r0}"], ws["I73"])
    for i, h in enumerate(HAIRCUTS):
        r = r0 + 1 + i
        ws[f"R{r}"] = h
        style(ws[f"R{r}"], ws["H74"])
        for c in COLS:
            cell = ws[f"{c}{r}"]
            if table:
                cell.value = None
            else:
                cell.value = f"=(1-$R{r})*((1+$D$64)/((1+$D$65)*(1+{c}${r0})))^$D$57"
            style(cell, ws["J75"] if False else ws["I74"], "0.0%")
    if table:
        ref = f"S{r0 + 1}:W{r0 + len(HAIRCUTS)}"
        ws[f"S{r0 + 1}"] = DataTableFormula(ref=ref, ca="1", dt2D="1", dtr="1", r1="D58", r2="D48")
    for c in ("Q", "R") + tuple(COLS):
        if ws.column_dimensions[c].width is None or ws.column_dimensions[c].width < 9:
            ws.column_dimensions[c].width = 10


def model(ws, haircut, taxa):
    ws["D57"] = 5
    ws["B48"] = "Haircut de face na reestruturação (0% = só alonga a dívida para 5 anos a 128% do CDI)"
    ws["D48"] = haircut
    ws["D58"] = taxa
    ws["G61"] = "TIR (%a.a.) com default em 2027, haircut na reestruturação e venda da dívida nova à taxa de saída (D58)"
    block(ws, 61, "Recovery de saída (% do crédito): taxa de saída × haircut", "=$D$60", table=False)
    block(ws, 68, "TIR (%a.a.) no default: taxa de saída × haircut", "=J45", table=True)
    block(ws, 75, "TIR (%a.a.) esperada: taxa de saída × haircut", "=K45", table=True)
    ws.column_dimensions["Q"].width = 34


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--haircut", type=float, default=0.0)
    ap.add_argument("--taxa", type=float, default=0.30)
    a = ap.parse_args()
    wb = load_workbook(a.base)
    for name in ("Model AMERE2", "Model AMERF2"):
        model(wb[name], a.haircut, a.taxa)
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
