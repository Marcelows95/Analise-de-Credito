"""Americanas: precificação v14 a partir da v13. TIR-alvo em termos reais: IPCA + 20% a.a.

- D51 passa a ser a TIR-alvo real (IPCA + % a.a.); D68 = inflação implícita da ETTJ ANBIMA (aba IPCA, coluna G) da data da curva até
  a reestruturação e venda (D50); D69 = TIR-alvo nominal = (1 + D68) × (1 + D51) − 1, usada no XNPV dos preços máximos (linha 49).
- Tabela de dados Y88 (preço-teto por TIR-alvo × haircut): TIR-alvo de IPCA + 15% a IPCA + 30%.
- Resumo: TIR no default também em IPCA + (deflacionada por D68), TIR-alvo real e nominal.

Uso: python3 build_americanas_pricing_v14.py [--base v13.xlsx] [--out v14.xlsx] [--preco p] [--taxa t] [--haircut h] [--alvo a]
"""
import argparse
import copy
import os
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_americanas_pricing_v13 as v13  # noqa: E402

BASE = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v13.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v14.xlsx")
style = v13.style


def model(ws, preco, taxa, haircut, alvo):
    ws["D35"], ws["D58"], ws["D48"] = preco, taxa, haircut
    ws["B51"] = "TIR-alvo real (hurdle, IPCA + % a.a.)"
    ws["C51"] = "IPCA+ % a.a."
    ws["D51"] = alvo
    ws["B68"] = "Inflação implícita até a reestruturação e venda (ETTJ ANBIMA, aba IPCA, da data da curva até D50)"
    ws["C68"] = "% a.a."
    ws["D68"] = "=VLOOKUP(EOMONTH($D$50,0),IPCA!$B:$G,6,1)"
    ws["B69"] = "TIR-alvo nominal = (1 + inflação, D68) × (1 + TIR-alvo real, D51) − 1 (usada nos preços máximos da linha 49)"
    ws["C69"] = "% a.a."
    ws["D69"] = "=(1+$D$68)*(1+$D$51)-1"
    for r in (68, 69):
        style(ws[f"B{r}"], ws["B65"])
        style(ws[f"C{r}"], ws["C65"])
        style(ws[f"D{r}"], ws["D65"], "0.00%")
    for c in "HIJK":
        ws[f"{c}49"] = ws[f"{c}49"].value.replace("$D$51", "$D$69")
    ws["G49"] = "Preço máximo para a TIR-alvo (IPCA + D51; % do PU PAR na aquisição)"
    ws["Y79"] = "Preço máximo (% do PU PAR) para TIR no default = TIR-alvo (IPCA + D51): taxa de venda da dívida nova × haircut"
    ws["Y80"] = "Taxa de venda da dívida nova (IPCA +) \\ haircut de face"
    ws["Y88"] = "Preço máximo (% do PU PAR) no default: TIR-alvo real (IPCA +) × haircut (taxa de venda de D58)"
    ws["Y89"] = "TIR-alvo (IPCA +) \\ haircut de face"


RESUMO = [
    ("h", "Retorno no default (base da decisão)", None, None),
    ("n", "TIR no default (nominal)", "J45", "0.0%"),
    ("n", "TIR no default em IPCA + (deflacionada pela inflação implícita até a venda)", "=(1+'Model {s}'!J45)/(1+'Model {s}'!D68)-1", "0.0%"),
    ("n", "MOIC no default", "J46", '0.00"x"'),
    ("n", "Preço máximo para a TIR-alvo no default (% do PU PAR)", "J49", "0.0%"),
    ("n", "TIR-alvo (IPCA +)", "D51", "0.0%"),
    ("n", "TIR-alvo nominal equivalente", "D69", "0.0%"),
] + v13.RESUMO[5:]


def resumo(ws):
    hdr = [copy.copy(ws.cell(25, c)._style) for c in (2, 3, 4)]
    nrm = [copy.copy(ws.cell(26, c)._style) for c in (2, 3, 4)]
    blank = [copy.copy(ws.cell(30, c)._style) for c in (2, 3, 4)]
    for r in range(25, 63):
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
        for c, s in ((3, "AMERE2"), (4, "AMERF2")):
            ws.cell(r, c).value = ref.format(s=s) if ref.startswith("=") else f"='Model {s}'!{ref}"
            ws.cell(r, c).number_format = fmt


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--preco", type=float, default=0.40)
    ap.add_argument("--taxa", type=float, default=0.30)
    ap.add_argument("--haircut", type=float, default=0.0)
    ap.add_argument("--alvo", type=float, default=0.20)
    a = ap.parse_args()
    wb = load_workbook(a.base)
    for name in ("Model AMERE2", "Model AMERF2"):
        model(wb[name], a.preco, a.taxa, a.haircut, a.alvo)
    resumo(wb["Resumo"])
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
