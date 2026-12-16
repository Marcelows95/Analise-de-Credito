"""Americanas: precificação v8 a partir da v7.

A dívida reestruturada passa a pagar 128% do CDI (a mesma remuneração das debêntures da 22ª), em vez de IPCA + 20%.
Continua com face de 30% do crédito no default, duration de 7 anos (juros capitalizados, bullet), vendida no dia seguinte
à reestruturação a IPCA + 30%. Como cupom e desconto agora estão em indexadores diferentes, o preço usa as curvas forward
da ANBIMA (aba IPCA, ETTJ pré e real) entre a reestruturação e o vencimento da dívida nova:

    cupom efetivo   = (1 + 128% × ((1 + CDI fwd)^(1/252) − 1))^252 − 1
    inflação fwd    = (1 + pré fwd) / (1 + juro real fwd) − 1
    preço (% face)  = ((1 + cupom efetivo) / ((1 + inflação fwd) × (1 + 30%)))^7

Uso: python3 build_americanas_pricing_v8.py [--base v7.xlsx] [--out v8.xlsx]
"""
import argparse
import copy
import os

from openpyxl import load_workbook
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v7.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v8.xlsx")

T1 = "EOMONTH($D$50,0)"                       # reestruturação
T2 = "EOMONTH(EDATE($D$50,12*$D$57),0)"       # vencimento da dívida nova


def fwd(col):
    """Taxa forward anual entre T1 e T2 numa curva da aba IPCA (col 4 = ETTJ IPCA, 5 = ETTJ pré; col 3 = du/252)."""
    r = lambda t: f"VLOOKUP({t},IPCA!$B:$F,{col},1)"
    du = lambda t: f"VLOOKUP({t},IPCA!$B:$F,3,1)"
    return f"=((1+{r(T2)})^{du(T2)}/(1+{r(T1)})^{du(T1)})^(1/({du(T2)}-{du(T1)}))-1"


def model(ws):
    ref_lab, ref_in, ref_calc = ws["B57"], ws["D57"], ws["D59"]

    def lab(r, text, unit):
        c = ws.cell(r, 2, text)
        c.font = copy.copy(ref_lab.font)
        u = ws.cell(r, 3, unit)
        u.font, u.alignment = copy.copy(ws["C57"].font), copy.copy(ws["C57"].alignment)

    def calc(r, v, fmt):
        c = ws.cell(r, 4, v)
        c.font, c.alignment, c.number_format = copy.copy(ref_calc.font), copy.copy(ref_calc.alignment), fmt

    ws["B56"] = "Remuneração da dívida reestruturada (% do CDI, como as debêntures da 22ª)"
    ws["C56"] = "% do CDI"
    ws["D56"] = 1.28
    ws["D56"].number_format = "0%"
    ws["B59"] = "Preço da dívida reestruturada na saída (% da face) = ((1 + cupom) ÷ ((1 + inflação fwd) × (1 + taxa)))^duration"
    ws["D59"] = "=((1+$D$64)/((1+$D$65)*(1+$D$58)))^$D$57"
    lab(62, "CDI forward médio na vida da dívida nova (ETTJ pré ANBIMA, aba IPCA)", "% a.a.")
    calc(62, fwd(5), "0.00%")
    lab(63, "Juro real forward médio na vida da dívida nova (ETTJ IPCA ANBIMA)", "% a.a.")
    calc(63, fwd(4), "0.00%")
    lab(64, "Cupom efetivo da dívida nova (% do CDI sobre o CDI forward)", "% a.a.")
    calc(64, "=(1+$D$56*((1+$D$62)^(1/252)-1))^252-1", "0.00%")
    lab(65, "Inflação implícita forward = (1 + pré) ÷ (1 + real) − 1", "% a.a.")
    calc(65, "=(1+$D$62)/(1+$D$63)-1", "0.00%")
    lab(66, "Cupom equivalente em IPCA + (comparar com a taxa de negociação em D58)", "% a.a.")
    calc(66, "=(1+$D$64)/(1+$D$65)-1", "0.00%")
    ws["B62"].font = copy.copy(ref_lab.font)
    note = ws.cell(67, 2, "Curvas forward entre a reestruturação (D50) e o vencimento da dívida nova (D50 + duration). "
                          "A sensibilidade de recovery (linha 63, colunas H:O) varia a face da dívida nova (D48), com o mesmo preço de saída.")
    note.font = Font(name=ref_lab.font.name, size=9, italic=True, color="FF7F7F7F")


def resumo(ws):
    ws["B45"] = "Remuneração da dívida reestruturada (% do CDI)"
    for col in (3, 4):
        ws.cell(45, col).number_format = "0%"
    ref_l, ref_v = ws["B49"], ws["C49"]
    rows = [("CDI forward na vida da dívida nova", "D62", "0.00%"), ("Inflação implícita forward", "D65", "0.00%"),
            ("Cupom da dívida nova equivalente em IPCA +", "D66", "0.00%")]
    for k, (lab, cell, fmt) in enumerate(rows):
        r = 50 + k
        c = ws.cell(r, 2, lab)
        c.font = copy.copy(ref_l.font)
        for col, sh in ((3, "Model AMERE2"), (4, "Model AMERF2")):
            v = ws.cell(r, col, f"='{sh}'!{cell}")
            v.font, v.number_format, v.alignment, v.border = copy.copy(ref_v.font), fmt, copy.copy(ref_v.alignment), copy.copy(ref_v.border)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    wb = load_workbook(a.base)
    for name in ("Model AMERE2", "Model AMERF2"):
        model(wb[name])
    resumo(wb["Resumo"])
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
