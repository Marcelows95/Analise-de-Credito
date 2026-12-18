"""Americanas: precificação v13 a partir da v12. Modelo inteiro na lógica de saída.

1. Saída no secundário (abas Model, linhas 34 a 41 e 52 a 55): o comprador deixa de descontar a CDI + spread e passa a precificar
   o fluxo adimplente restante como a dívida nova do default, a IPCA + taxa de saída (D40 = D58), com a inflação implícita
   forward da ETTJ ANBIMA entre a saída e o vencimento (D54). Taxa nominal D41 = (1 + D54) × (1 + D40) − 1.
   Caso de referência: venda em jul/27 (D37), antes do default; H49 = preço máximo para a TIR-alvo com essa saída.
2. Resumo reorganizado: retorno no default (base da decisão) e premissas da saída no default primeiro; adimplente, saída no
   secundário e TIR esperada como referência.
3. Rótulos atualizados (bloco do default, retornos e nota da sensibilidade de haircut).

As tabelas de dados da v12 não mudam (todas giram em torno do default).

Uso: python3 build_americanas_pricing_v13.py [--base v12.xlsx] [--out v13.xlsx] [--preco p] [--taxa t] [--haircut h]
"""
import argparse
import copy
import datetime as dt
import os

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v12.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v13.xlsx")

S, E = "EOMONTH($D$38,0)", "EOMONTH($D$15,0)"
P = lambda x: f"VLOOKUP({x},IPCA!$B:$F,5,1)"
R = lambda x: f"VLOOKUP({x},IPCA!$B:$F,4,1)"
T = lambda x: f"VLOOKUP({x},IPCA!$B:$F,3,1)"
INFL = (f"=IFERROR(((((1+{P(E)})/(1+{R(E)}))^{T(E)})/(((1+{P(S)})/(1+{R(S)}))^{T(S)}))^(1/({T(E)}-{T(S)}))-1,"
        f"VLOOKUP({E},IPCA!$B:$G,6,1))")


def style(dst, src, fmt=None):
    dst.font, dst.fill, dst.border = copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border)
    dst.alignment, dst.number_format = copy.copy(src.alignment), fmt or src.number_format


def model(ws, preco, taxa, haircut):
    ws["D35"], ws["D58"], ws["D48"] = preco, taxa, haircut
    # saída no secundário na lógica do default
    ws["B37"] = "Data de saída no secundário (venda antes do default)"
    ws["D37"] = dt.datetime(2027, 7, 26)
    ws["B39"] = "Considerar venda no secundário na data de saída"
    ws["D39"] = 1
    ws["B40"] = "Taxa de saída no secundário (IPCA +; igual à taxa de negociação do default, D58)"
    ws["C40"] = "IPCA+ % a.a."
    ws["D40"] = "=$D$58"
    style(ws["D40"], ws["D59"], "0.0%")
    ws["B41"] = "Taxa de desconto na saída (nominal) = (1 + inflação fwd, D54) × (1 + taxa de saída) − 1"
    ws["D41"] = "=(1+$D$54)*(1+$D$40)-1"
    ws["B53"] = "Valor de saída no secundário (VP do fluxo adimplente após a saída à taxa de desconto de D41)"
    ws["B54"] = "Inflação implícita forward entre a saída e o vencimento (ETTJ ANBIMA, aba IPCA)"
    ws["C54"] = "% a.a."
    ws["D54"] = INFL
    style(ws["B54"], ws["B53"])
    style(ws["C54"], ws["C53"])
    style(ws["D54"], ws["D65"], "0.00%")
    ws["H44"] = "Com saída no secundário"
    ws["K44"] = "Esperado (referência)"
    ws["H49"] = "=SUMPRODUCT((H34:BV34+H35:BV35)/(1+$D$51)^((H3:BV3-$H$3)/365))/($D$23*$D$36)"
    style(ws["H49"], ws["I49"])
    ws["B45"] = "Cenário de default (base da decisão): reestruturação e venda da dívida nova à taxa de saída"
    ws["B46"] = "Probabilidade de inadimplência até o vencimento (só para a TIR esperada, fora da decisão)"
    ws["B67"] = ("Curvas forward entre a reestruturação (D50) e o vencimento da dívida nova (D50 + duration). A tabela de dados I62:O70 "
                 "varia o haircut de face (D48) e o preço de entrada, com a mesma taxa de saída.")


RESUMO = [
    ("h", "Retorno no default (base da decisão)", None, None),
    ("n", "TIR no default", "J45", "0.0%"),
    ("n", "MOIC no default", "J46", '0.00"x"'),
    ("n", "Preço máximo para a TIR-alvo no default (% do PU PAR)", "J49", "0.0%"),
    ("n", "TIR-alvo", "D51", "0.0%"),
    (None, None, None, None),
    ("h", "Cenário de default: saída pela venda da dívida reestruturada", None, None),
    ("n", "Data do default", "D47", "dd/mm/yy"),
    ("n", "Crédito no default (R$/deb.)", "D52", "#,##0.00"),
    ("n", "Haircut de face na reestruturação", "D48", "0.0%"),
    ("n", "Data da reestruturação e da venda", "D50", "dd/mm/yy"),
    ("n", "Remuneração da dívida reestruturada (% do CDI)", "D56", "0%"),
    ("n", "Duration da dívida reestruturada (anos)", "D57", "0.0"),
    ("n", "Taxa de negociação na saída (IPCA +)", "D58", "0.0%"),
    ("n", "CDI forward na vida da dívida nova", "D62", "0.00%"),
    ("n", "Inflação implícita forward", "D65", "0.00%"),
    ("n", "Cupom da dívida nova equivalente em IPCA +", "D66", "0.00%"),
    ("n", "Preço da dívida reestruturada na saída (% da face)", "D59", "0.0%"),
    ("n", "Recovery de saída (% do crédito no default)", "D60", "0.0%"),
    ("n", "Valor de saída por debênture (R$)", "D61", "#,##0.00"),
    (None, None, None, None),
    ("h", "Outros cenários (referência, fora da decisão)", None, None),
    ("n", "TIR adimplente até o vencimento", "I45", "0.0%"),
    ("n", "Spread sobre o CDI (adimplente)", "I48", '"CDI+"\\ 0.0%;"CDI"\\ \\-0.0%'),
    ("n", "Preço máximo para a TIR-alvo, adimplente (% do PU PAR)", "I49", "0.0%"),
    ("n", "TIR com saída no secundário (venda a IPCA + taxa de saída)", "H45", "0.0%"),
    ("n", "Data da saída no secundário", "D38", "dd/mm/yy"),
    ("n", "Valor de saída no secundário (% do crédito na saída)", "H54", "0.0%"),
    ("n", "Preço máximo para a TIR-alvo, com saída no secundário (% do PU PAR)", "H49", "0.0%"),
    ("n", "TIR esperada (ponderada pela probabilidade de inadimplência)", "K45", "0.0%"),
    ("n", "Probabilidade de inadimplência", "D46", "0.0%"),
]


def resumo(ws):
    hdr = [copy.copy(ws.cell(25, c)._style) for c in (2, 3, 4)]
    nrm = [copy.copy(ws.cell(26, c)._style) for c in (2, 3, 4)]
    blank = [copy.copy(ws.cell(31 + 2, c)._style) for c in (2, 3, 4)]
    for r in range(25, 61):
        for c in (2, 3, 4):
            ws.cell(r, c).value = None
            ws.cell(r, c)._style = copy.copy(blank[c - 2])
    for i, (kind, lab, ref, fmt) in enumerate(RESUMO):
        r = 25 + i
        if kind is None:
            continue
        sty = hdr if kind == "h" else nrm
        for c in (2, 3, 4):
            ws.cell(r, c)._style = copy.copy(sty[c - 2])
        ws.cell(r, 2).value = lab
        if kind == "h":
            ws.cell(r, 3).value, ws.cell(r, 4).value = "AMERE2", "AMERF2"
            continue
        ws.cell(r, 3).value = f"='Model AMERE2'!{ref}"
        ws.cell(r, 4).value = f"='Model AMERF2'!{ref}"
        ws.cell(r, 3).number_format = ws.cell(r, 4).number_format = fmt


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
    resumo(wb["Resumo"])
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
