"""Americanas: precificação v7 a partir da v6 (modelos/base/..._v6_ajustado.xlsx).

Saída no cenário de default reformulada:
  - na reestruturação, o crédito (principal + juros na data do default) vira dívida nova com face de 30% do crédito,
    remunerada a IPCA + 20% a.a., com duration de 7 anos (juros capitalizados e bullet: duration = prazo);
  - no dia seguinte à reestruturação, a dívida nova negocia a IPCA + 30% a.a. e a posição é vendida a esse preço;
  - preço da dívida nova (% da face) = ((1 + 20%) / (1 + 30%))^7 (o IPCA se cancela); valor de saída = 30% × preço.
A data da reestruturação e da venda continua sendo a data do default + prazo (24 meses, como na v6).
As tabelas de dados das abas Model são preservadas; a sensibilidade de recovery passa a variar a face da dívida nova.

Uso: python3 build_americanas_pricing_v7.py [--base ...] [--out ...]
"""
import argparse
import copy
import os

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(HERE, "base", "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v6_ajustado.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v7.xlsx")
thin = Side(style="thin", color="FF000000")


def model(ws):
    ref_lab, ref_in = ws["B48"], ws["D48"]
    ws["B48"] = "Recovery na reestruturação: face da dívida nova ÷ crédito (principal + juros) no default"
    ws["B49"] = "Prazo do default até a reestruturação e a venda da dívida nova"
    ws["B50"] = "Data da reestruturação e da venda (saída)"
    ws["D46"] = 0.5  # PD do caso base (a v6 ficou com 80% na AMERE2, de um teste)

    def lab(r, text, unit=None, bold=False):
        c = ws.cell(r, 2, text)
        c.font = copy.copy(ref_lab.font)
        if bold:
            f = copy.copy(ref_lab.font)
            c.font = Font(name=f.name, size=f.sz, bold=True, color=f.color)
        if unit:
            u = ws.cell(r, 3, unit)
            u.font = copy.copy(ws["C48"].font)
            u.alignment = copy.copy(ws["C48"].alignment)

    def inp(r, v, fmt):
        c = ws.cell(r, 4, v)
        c.font, c.fill, c.border = copy.copy(ref_in.font), copy.copy(ref_in.fill), copy.copy(ref_in.border)
        c.number_format, c.alignment = fmt, copy.copy(ref_in.alignment)

    def calc(r, v, fmt, bold=False):
        c = ws.cell(r, 4, v)
        f = ws["D52"].font
        c.font = Font(name=f.name, size=f.sz, bold=bold, color="FF000000")
        c.number_format, c.alignment = fmt, copy.copy(ws["D52"].alignment)

    lab(55, "Saída no default: venda da dívida reestruturada no dia seguinte à reestruturação", bold=True)
    lab(56, "Remuneração da dívida reestruturada (IPCA +)", "% a.a.")
    inp(56, 0.20, "0.0%")
    lab(57, "Duration da dívida reestruturada (juros capitalizados, bullet)", "anos")
    inp(57, 7, "0.0")
    lab(58, "Taxa de negociação no dia seguinte à reestruturação (IPCA +)", "% a.a.")
    inp(58, 0.30, "0.0%")
    lab(59, "Preço da dívida reestruturada na saída (% da face)", "%")
    calc(59, "=((1+$D$56)/(1+$D$58))^$D$57", "0.0%")
    lab(60, "Recovery de saída (valor de venda ÷ crédito no default)", "%")
    calc(60, "=$D$48*$D$59", "0.0%", bold=True)
    lab(61, "Valor de saída por debênture adquirida", "R$")
    calc(61, "=$D$60*$D$52", "#,##0.00")
    note = ws.cell(62, 2, "Preço = ((1 + cupom real) ÷ (1 + taxa real))^duration: o IPCA entra no cupom e no desconto e se cancela. "
                          "A sensibilidade de recovery (linha 63) varia a face da dívida nova (D48), com o mesmo preço de saída.")
    note.font = Font(name=ref_lab.font.name, size=9, italic=True, color="FF7F7F7F")
    # fluxo do default: o recovery passa a ser o valor de venda da dívida nova
    n = 0
    for c in ws[29]:
        if isinstance(c.value, str) and "$D$48*$D$52" in c.value:
            c.value = c.value.replace("$D$48*$D$52", "$D$60*$D$52")
            n += 1
    ws["G29"] = "Fluxo ao credor - inadimplência (fluxo até o default + venda da dívida reestruturada)"
    ws["G63"] = "% de recovery (face da dívida nova)"
    ws["G61"] = "TIR (%a.a.) com default em 2027 e venda da dívida reestruturada a IPCA + 30%"
    return n


def resumo(ws):
    ref_l, ref_v = ws["B43"], ws["C43"]
    ws["B43"] = "Recovery na reestruturação (face da dívida nova ÷ crédito)"
    ws["B44"] = "Data da reestruturação e da venda"
    rows = [("Remuneração da dívida reestruturada (IPCA +)", "D56", "0.0%"), ("Duration da dívida reestruturada (anos)", "D57", "0.0"),
            ("Taxa de negociação na saída (IPCA +)", "D58", "0.0%"), ("Preço da dívida reestruturada na saída (% da face)", "D59", "0.0%"),
            ("Recovery de saída (% do crédito no default)", "D60", "0.0%")]
    for k, (lab, cell, fmt) in enumerate(rows):
        r = 45 + k
        c = ws.cell(r, 2, lab)
        c.font = copy.copy(ref_l.font)
        for col, sh in ((3, "Model AMERE2"), (4, "Model AMERF2")):
            v = ws.cell(r, col, f"='{sh}'!{cell}")
            v.font, v.number_format, v.alignment = copy.copy(ref_v.font), fmt, copy.copy(ref_v.alignment)
            v.border = copy.copy(ref_v.border)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    wb = load_workbook(a.base)
    for name in ("Model AMERE2", "Model AMERF2"):
        n = model(wb[name])
        print(name, "células do fluxo de default alteradas:", n)
    resumo(wb["Resumo"])
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
