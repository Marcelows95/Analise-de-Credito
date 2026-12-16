"""Americanas: precificação v11 a partir da v10.

Sensibilidade ao preço de entrada limitada a 40% do PU PAR (preço máximo que pagaríamos):
  1. as tabelas de dados existentes (adimplente H58, default × haircut I62 e esperada × PD I73) passam a ir de 10% a 40% do PAR;
  2. novos blocos nas abas Model, preço de entrada × taxa de saída (caso base sem haircut):
       - Y61: TIR esperada (tabela de dados, r1 = D35, r2 = D58, canto = K45);
       - Y70: TIR no default (tabela de dados, canto = J45).

Uso: python3 build_americanas_pricing_v11.py [--base v10.xlsx] [--out v11.xlsx] [--preco p] [--taxa t] [--haircut h]
"""
import argparse
import copy
import os

from openpyxl import load_workbook
from openpyxl.worksheet.formula import DataTableFormula

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v10.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v11.xlsx")
PRECOS = [0.10, 0.15, 0.20, 0.25, 0.30, 0.35, 0.40]
TAXAS = [0.20, 0.25, 0.30, 0.35, 0.40]
PC = ["AA", "AB", "AC", "AD", "AE", "AF", "AG"]


def style(dst, src, fmt=None):
    dst.font, dst.fill, dst.border = copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border)
    dst.alignment, dst.number_format = copy.copy(src.alignment), fmt or src.number_format


def block(ws, top, title, corner):
    ws[f"Y{top}"] = title
    style(ws[f"Y{top}"], ws["G72"])
    r0 = top + 1
    ws[f"Y{r0}"] = "Taxa de saída (IPCA +) \\ preço de entrada (% do PU PAR)"
    style(ws[f"Y{r0}"], ws["G73"])
    ws[f"Z{r0}"] = corner
    style(ws[f"Z{r0}"], ws["H73"], "0.0%")
    for c, pr in zip(PC, PRECOS):
        ws[f"{c}{r0}"] = pr
        style(ws[f"{c}{r0}"], ws["I73"])
    for i, t in enumerate(TAXAS):
        r = r0 + 1 + i
        ws[f"Z{r}"] = t
        style(ws[f"Z{r}"], ws["H74"])
        for c in PC:
            ws[f"{c}{r}"].value = None
            style(ws[f"{c}{r}"], ws["I74"], "0.0%")
    ref = f"AA{r0 + 1}:AG{r0 + len(TAXAS)}"
    ws[f"AA{r0 + 1}"] = DataTableFormula(ref=ref, ca="1", dt2D="1", dtr="1", r1="D35", r2="D58")


def model(ws, preco, taxa, haircut):
    for cell in ("H58", "I62", "I73"):                  # tabelas de dados existentes: 10% a 40% do PAR
        ws[cell] = PRECOS[0]
    ws["D35"], ws["D58"], ws["D48"] = preco, taxa, haircut
    block(ws, 61, "TIR (%a.a.) esperada: taxa de saída × preço de entrada (sem haircut)", "=K45")
    block(ws, 70, "TIR (%a.a.) no default: taxa de saída × preço de entrada (sem haircut)", "=J45")
    ws.column_dimensions["Y"].width = 44
    for c in ["Z"] + PC:
        ws.column_dimensions[c].width = 10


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
