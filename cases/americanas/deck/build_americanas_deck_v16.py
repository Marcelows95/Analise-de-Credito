"""Deck v16 da Americanas: deck v15 sem os slides 16 a 19 da lógica anterior (venda da dívida nova a IPCA + 30% na reestruturação):
"Cenário de Saída | Reestruturação da Dívida", "Cenário de Saída | Taxa de Venda e Haircut", "Precificação | Linha do Tempo e
Premissas" e "Preço de entrada | TIR no default". Metodologia: premissas a validar da lógica nova. A precificação fica nos slides de Aquisição (Cenários I e II). Páginas renumeradas.

Uso: python3 build_americanas_deck_v16.py [--src v15.pptx] [--out v16.pptx]
"""
import argparse
import os

from pptx import Presentation

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "VisionBrazil_Americanas_v15.pptx")
OUT = os.path.join(HERE, "VisionBrazil_Americanas_v16.pptx")
REMOVER = ("Cenário de Saída | Reestruturação", "Cenário de Saída | Taxa de Venda", "Precificação | Linha do Tempo",
           "Preço de entrada | TIR no default")


def title(s):
    return next((sh.text_frame.text for sh in s.shapes if sh.name == "CaixaDeTexto 3"), "")


def build(src, out):
    prs = Presentation(src)
    lst = prs.slides._sldIdLst
    alvo = [(s, el) for s, el in zip(prs.slides, list(lst)) if title(s).startswith(REMOVER)]
    assert len(alvo) == len(REMOVER), [title(s) for s, _ in alvo]
    for s, el in alvo:
        prs.part.drop_rel(el.rId)
        lst.remove(el)
    velho = ("Premissas a validar: data do default (jul/27), prazo até a reestruturação e venda (24 meses), haircut, "
             "taxa de venda da dívida nova (IPCA + 30%) e TIR-alvo no default (20% a.a.).")
    novo = ("Premissas a validar: data do default (jul/27), prazo até a reestruturação (24 meses), condições da dívida nova "
            "(128% do CDI, 5 anos, bullet), haircut e taxa e data de saída no secundário (base: IPCA + 20% em jul/29).")
    n = 0
    for s in prs.slides:
        for sh in s.shapes:
            if sh.has_text_frame:
                for r in (r for p in sh.text_frame.paragraphs for r in p.runs):
                    if velho in r.text:
                        r.text, n = r.text.replace(velho, novo), n + 1
    assert n == 1, n
    for i, s in enumerate(prs.slides, 1):
        for sh in s.shapes:
            if sh.name.startswith("Slide Number Placeholder") and sh.text_frame.text.strip().isdigit():
                rr = [r for p in sh.text_frame.paragraphs for r in p.runs]
                rr[0].text = str(i)
                for r in rr[1:]:
                    r.text = ""
    prs.save(out)
    print("ok", out, len(prs.slides), "slides")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default=SRC)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    build(a.src, a.out)
