"""Americanas: precificação v9 a partir da v8.

Na nova reestruturação, o caso base deixa de ser um recovery de 30% da face: a Americanas apenas alonga a dívida para
duration de 7 anos mantendo 128% do CDI (sem haircut). A premissa D48 passa a ser o haircut de face na reestruturação
(caso base 0%; cenários de 10%, 20% e 30%). A saída continua sendo a venda da dívida nova no dia seguinte a IPCA + 30%:

    face da dívida nova = (1 − haircut) × crédito no default
    valor de saída      = face × preço (D59, curvas forward ANBIMA)  →  D60 = (1 − D48) × D59

A tabela de dados I63:O70 (que substitui D48) passa a variar o haircut de 0% a 35%.

Uso: python3 build_americanas_pricing_v9.py [--base v8.xlsx] [--out v9.xlsx]
"""
import argparse
import os

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v8.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v9.xlsx")


def model(ws, haircut):
    ws["B48"] = "Haircut de face na reestruturação (0% = só alonga a dívida para 7 anos a 128% do CDI)"
    ws["D48"] = haircut
    ws["B60"] = "Recovery de saída = (1 − haircut) × preço da dívida nova (valor de venda ÷ crédito no default)"
    ws["D60"] = "=(1-$D$48)*$D$59"
    ws["G63"] = "Haircut de face na reestruturação"
    ws["H63"] = 0
    ws["G61"] = "TIR (%a.a.) com default em 2027, haircut na reestruturação e venda da dívida nova a IPCA + 30%"
    ws["B67"] = ("Curvas forward entre a reestruturação (D50) e o vencimento da dívida nova (D50 + duration). "
                 "A sensibilidade das linhas 63 a 70 (colunas H:O) varia o haircut de face (D48), com o mesmo preço de saída.")


def resumo(ws):
    ws["B43"] = "Haircut de face na reestruturação"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--haircut", type=float, default=0.0, help="haircut do caso base (usado também para rodar cenários)")
    a = ap.parse_args()
    wb = load_workbook(a.base)
    for name in ("Model AMERE2", "Model AMERF2"):
        model(wb[name], a.haircut)
    resumo(wb["Resumo"])
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
