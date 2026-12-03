"""Americanas: precificação v3 a partir da v2 ajustada pelo usuário (modelos/base/..._v2_ajustado.xlsx).

1. Só AMERE2 e AMERF2 (séries em reais). A aba Model AMERF2 é refeita como cópia da AMERE2 revisada pelo usuário
   (mesmas premissas de mercado: CDI 13,75%, sem cash sweep, retorno do comprador CDI+10%, recovery 50%),
   trocando os dados da série (vencimento, quantidade, saldo, prioridade, eventos) e mantendo o preço que o
   usuário deu à AMERF2 (40% do PU PAR).
2. Nova aba "Recovery RJ": quanto valeu R$ 1,00 de crédito quirografário pré-RJ trocado por R$ 1,00 de debênture
   (Plano cl. 6.2.6.3: "para cada R$ 1,00 de Debêntures Americanas ... será pago R$ 1,00 do Saldo Créditos
   Quirografários Opção II"). Cenário conservador: só o fluxo contratual (128% do CDI, carência de 24 meses com
   juros incorporados, juros trimestrais, bullet), sem cash sweep/amortização extraordinária, sem ações nem
   recompra em dinheiro; desconto a IPCA + taxa real (input, 20%). CDI realizado do BCB até a última data e curva
   DI x pré (aba CDI) depois; IPCA realizado do BCB e IPCA projetado (input) depois.

Uso: python3 build_americanas_recovery_rj.py [--base ...] [--out ...]
"""
import argparse
import copy
import csv
import os
from datetime import date

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__))
DADOS = os.path.join(HERE, "..", "dados")
BASE = os.path.join(HERE, "base", "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v2_ajustado.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v3.xlsx")
FER = "feriados!$A$3:$A$2270"

AN = "Arial Narrow"
F = Font(name=AN, size=11)
FB = Font(name=AN, size=11, bold=True)
FI = Font(name=AN, size=11, italic=True)
FBLUE = Font(name=AN, size=11, color="FF0000FF")
FT = Font(name=AN, size=12, bold=True)
FNOTE = Font(name=AN, size=10, italic=True, color="FF7F7F7F")
YFILL = PatternFill("solid", fgColor="FFFFFFCC")
HFILL = PatternFill("solid", fgColor="FFDCEBF7")
NUM4, NUM2, PCT1, PCT2, DATEF = "#,##0.0000", "#,##0.00", "0.0%", "0.00%", "dd/mm/yy"

# ---------------------------------------------------------------- AMERF2 (dados da série; o resto vem da AMERE2 revisada)
F2 = {"D7": "AMERF2", "D8": "22ª emissão, 2ª série (simples), 128% do CDI",
      "D11": "Simples: cash sweep e garantias só depois da quitação das prioritárias; pari passu com a AMERG2",
      "D14": date(2029, 7, 26), "D15": 4827464, "D16": 689, "D35": 0.40}
EV_ROWS = (103, 120)   # tabela de eventos na aba revisada


def load_eventos(code):
    out = []
    for r in csv.DictReader(open(os.path.join(DADOS, "americanas_22a_eventos.csv"), encoding="utf-8")):
        if r["papel"] == code:
            y, m, d = map(int, r["data"].split("-"))
            out.append(dict(r, data=date(y, m, d), pu=float(r["pu_evento_rs"]) if r["pu_evento_rs"] else None))
    out.sort(key=lambda e: (e["status"] == "previsto", e["data"]))
    return out


def refaz_amerf2(wb):
    e2 = wb["Model AMERE2"]
    pos = wb.sheetnames.index("Model AMERF2")
    del wb["Model AMERF2"]
    f2 = wb.copy_worksheet(e2)
    f2.title = "Model AMERF2"
    wb._sheets.remove(f2)
    wb._sheets.insert(pos, f2)
    f2.freeze_panes = e2.freeze_panes
    f2.sheet_view.showGridLines = e2.sheet_view.showGridLines
    f2.sheet_view.zoomScale = e2.sheet_view.zoomScale
    f2["B3"] = "Vision Brazil - Aquisição de debêntures secundárias | Americanas - AMERF2 (22ª emissão, 2ª série (simples), 128% do CDI)"
    for k, v in F2.items():
        f2[k] = v
    f2["B28"] = ("Cash sweep: a AMERF2 só recebe depois da quitação da AMERE2 (prioritária); zerado no cenário base, como na AMERE2")
    # eventos da AMERF2 na mesma tabela (mesmas linhas e fórmulas)
    r0, r1 = EV_ROWS
    sty = {c: copy.copy(e2.cell(r0 + 1, c)._style) for c in range(2, 7)}
    sty_f = {c: copy.copy(e2.cell(r1, c)._style) for c in range(2, 7)}
    for r in range(r0, r1 + 1):
        for c in range(2, 7):
            f2.cell(r, c).value = None
    for k, e in enumerate(load_eventos("AMERF2")):
        r = r0 + k
        fut = e["status"] == "previsto"
        for c in range(2, 7):
            f2.cell(r, c)._style = copy.copy(sty_f[c] if fut else sty[c])
        f2.cell(r, 2, e["evento"]); f2.cell(r, 3, e["data"])
        if e["pu"] is not None:
            f2.cell(r, 4, e["pu"]); f2.cell(r, 5, f"=D{r}*$D$15/1000000")
        f2.cell(r, 6, f"{e['status']} | {e['fonte']}")
    return f2


def resumo(wb):
    ws = wb["Resumo"]
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 3).value
        if isinstance(v, str) and "'Model AMERE2'!" in v:
            ws.cell(r, 4).value = v.replace("'Model AMERE2'!", "'Model AMERF2'!")
        elif v == "AMERE2":
            ws.cell(r, 4).value = "AMERF2"
        ws.cell(r, 5).value = None


# ---------------------------------------------------------------- dados do BCB
def hist_bcb(wb):
    if "Hist BCB" in wb.sheetnames:
        del wb["Hist BCB"]
    ws = wb.create_sheet("Hist BCB")
    ws["A1"] = "CDI diário (BCB SGS 12, % a.d.) e IPCA mensal (BCB SGS 433, % a.m.) | api.bcb.gov.br, consulta em 03/12/2026"
    ws["A1"].font = FB
    for c, h in zip("ABEF", ["Data", "CDI (% a.d.)", "Mês", "IPCA (% a.m.)"]):
        ws[f"{c}2"] = h
        ws[f"{c}2"].font = FB
    k = 0
    for r in csv.DictReader(open(os.path.join(DADOS, "bcb_cdi_ptax_diario.csv"), encoding="utf-8")):
        if not r["cdi_pct_ad"]:
            continue
        y, m, d = map(int, r["data"].split("-"))
        ws.cell(3 + k, 1, date(y, m, d)).number_format = DATEF
        ws.cell(3 + k, 2, float(r["cdi_pct_ad"])).number_format = "0.000000"
        k += 1
    for k, r in enumerate(csv.DictReader(open(os.path.join(DADOS, "bcb_ipca_mensal.csv"), encoding="utf-8"))):
        y, m, d = map(int, r["mes"].split("-"))
        ws.cell(3 + k, 5, date(y, m, d)).number_format = "mmm-yy"
        ws.cell(3 + k, 6, float(r["ipca_pct_mes"])).number_format = "0.00"
    for c, w in (("A", 12), ("B", 13), ("E", 10), ("F", 13)):
        ws.column_dimensions[c].width = w
    return ws


# ---------------------------------------------------------------- recovery do credor pré-RJ
def recovery(wb, pos):
    ws = wb.create_sheet("Recovery RJ", pos)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    widths = {"A": 5, "B": 58, "C": 14, "D": 14}
    for c, w in widths.items():
        ws.column_dimensions[c].width = w

    def put(cell, v, font=F, fmt=None, fill=None):
        c = ws[cell]
        c.value, c.font = v, font
        if fmt:
            c.number_format = fmt
        if fill:
            c.fill = fill

    def inp(r, lab, unit, v, fmt, calc=False):
        put(f"B{r}", lab); put(f"C{r}", unit, FI)
        put(f"D{r}", v, F if calc else FBLUE, fmt, None if calc else YFILL)

    put("B2", "Vision Brazil - Americanas | Recovery de R$ 1,00 de crédito pré-RJ pago em debêntures (Opção de Reestruturação II)", FT)
    put("B3", "Cenário conservador: só o fluxo contratual das debêntures (sem cash sweep, sem ações, sem recompra em dinheiro), "
              "descontado a IPCA + taxa real. Premissas em azul com fundo amarelo.", FNOTE)

    HA, HB, HE, HF = "'Hist BCB'!$A$3:$A$2000", "'Hist BCB'!$B$3:$B$2000", "'Hist BCB'!$E$3:$E$400", "'Hist BCB'!$F$3:$F$400"
    put("A5", "x"); put("B5", "Premissas", FB)
    inp(6, "Valor de face do crédito quirografário pré-RJ", "R$", 1.0, NUM2)
    inp(7, "Relação de troca: R$ de debênture por R$ de crédito (Plano, cl. 6.2.6.3)", "R$/R$", 1.0, NUM2)
    inp(8, "Remuneração (128% do CDI; cl. 6.2.6.3.1(d) e 6.2.6.3.2(e))", "% do CDI", 1.28, PCT1)
    inp(9, "Data de emissão (escritura)", "data", date(2024, 7, 26), DATEF)
    inp(10, "Entrega das debêntures / início da rentabilidade (SND) = data-base do recovery", "data", date(2024, 9, 25), DATEF)
    inp(11, "Fim da carência: juros incorporados ao principal (24 meses)", "data", "=EDATE($D$9,24)", DATEF, calc=True)
    inp(12, "Vencimento AMERE2 - série prioritária (48 meses, bullet)", "data", "=EDATE($D$9,48)", DATEF, calc=True)
    inp(13, "Vencimento AMERF2 - série simples (60 meses, bullet)", "data", "=EDATE($D$9,60)", DATEF, calc=True)
    inp(14, "Taxa real de desconto (IPCA +)", "% a.a.", 0.20, PCT1)
    inp(15, "IPCA projetado após o último dado do BCB", "% a.a.", 0.045, PCT1)
    inp(16, "Data do pedido de recuperação judicial", "data", date(2023, 1, 19), DATEF)
    inp(17, "Último CDI realizado (BCB); depois usa a curva DI x pré da aba CDI", "data", f"=MAX({HA})", DATEF, calc=True)
    inp(18, "Último IPCA realizado (BCB, mês)", "data", f"=MAX({HE})", "mmm-yy", calc=True)

    # ------------- cronograma (linhas = aniversários mensais no dia 26)
    T0, N = 92, 58                        # linha da data-base e nº de períodos (out/24 a jul/29)
    T1, TN = T0 + 1, T0 + N
    hdr = {"A": "#", "B": "Fim do período", "C": "Início", "D": "Dias úteis CDI realizado", "E": "Dias úteis CDI projetado",
           "F": "CDI projetado (a.a.)", "G": "Fator de juros (128% CDI)", "H": "IPCA do mês", "I": "Índice IPCA (base 1)",
           "J": "Fator de desconto (IPCA + real)"}
    blocks = {"AMERE2": ("L", "$D$12"), "AMERF2": ("V", "$D$13")}
    sub = ["Principal BoP", "Juros acumulados BoP", "Juros do período", "(-) Juros incorporados", "Juros pagos",
           "Amortização", "Fluxo ao credor", "Principal EoP", "Juros acumulados EoP", "VP do fluxo"]
    put(f"A{T0 - 3}", "x"); put(f"B{T0 - 3}", "Cronograma por R$ 1,00 de crédito (R$)", FB)
    for c, h in hdr.items():
        put(f"{c}{T0 - 1}", h, FB)
        ws[f"{c}{T0 - 1}"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[T0 - 1].height = 45
    for code, (c0, venc) in blocks.items():
        i0 = ws[f"{c0}1"].column
        put(f"{c0}{T0 - 2}", code, FB, fill=HFILL)
        for j, h in enumerate(sub):
            col = CL(i0 + j)
            put(f"{col}{T0 - 1}", h, FB)
            ws[f"{col}{T0 - 1}"].alignment = Alignment(wrap_text=True, vertical="top")
            ws.column_dimensions[col].width = 12
            if j:
                ws[f"{col}{T0 - 2}"].fill = HFILL
    for c in "EFGHIJ":
        ws.column_dimensions[c].width = 12
    ws.column_dimensions["K"].width = 3
    ws.column_dimensions["U"].width = 12

    # linha da data-base
    put(f"A{T0}", 0, F, "0"); put(f"B{T0}", "=$D$10", F, DATEF)
    put(f"I{T0}", 1, F, NUM4); put(f"J{T0}", 1, F, NUM4)
    for code, (c0, venc) in blocks.items():
        i0 = ws[f"{c0}1"].column
        P, J, JP, INC, PG, AM, FL, PE, JE, VP = [CL(i0 + j) for j in range(10)]
        put(f"{FL}{T0}", "=-$D$6*$D$7", FB, NUM4)
        put(f"{PE}{T0}", "=$D$6*$D$7", F, NUM4)
        put(f"{JE}{T0}", 0, F, NUM4)

    for k in range(1, N + 1):
        r = T0 + k
        put(f"A{r}", k, F, "0")
        put(f"B{r}", f"=EDATE($D$9,{k + 2})", F, DATEF)
        put(f"C{r}", f"=B{r - 1}", FI, DATEF)
        put(f"D{r}", f'=COUNTIFS({HA},">="&C{r},{HA},"<"&B{r},{HB},"<>")', F, "0")
        put(f"E{r}", f"=MAX(0,NETWORKDAYS(MAX(C{r},$D$17+1),B{r}-1,{FER}))", F, "0")
        put(f"F{r}", f"=IF(E{r}>0,VLOOKUP(B{r},CDI!$B$6:$G$300,6,1),0)", F, PCT2)
        put(f"G{r}", f"=EXP(SUMPRODUCT(({HA}>=C{r})*({HA}<B{r})*LN(1+$D$8*{HB}/100)))*(1+$D$8*((1+F{r})^(1/252)-1))^E{r}", F, "0.000000")
        put(f"H{r}", f'=IF(DATE(YEAR(B{r}),MONTH(B{r}),1)<=$D$18,IFERROR(VLOOKUP(DATE(YEAR(B{r}),MONTH(B{r}),1),\'Hist BCB\'!$E$3:$F$400,2,0)/100,0),(1+$D$15)^(1/12)-1)', F, PCT2)
        put(f"I{r}", f"=I{r - 1}*(1+H{r})", F, NUM4)
        put(f"J{r}", f"=1/(I{r}*(1+$D$14)^((B{r}-$D$10)/365))", F, NUM4)
        for code, (c0, venc) in blocks.items():
            i0 = ws[f"{c0}1"].column
            P, J, JP, INC, PG, AM, FL, PE, JE, VP = [CL(i0 + j) for j in range(10)]
            act = f"(B{r}<={venc})"
            cup = f"AND(B{r}>$D$11,B{r}<={venc},OR(MONTH(B{r})=1,MONTH(B{r})=4,MONTH(B{r})=7,MONTH(B{r})=10))"
            put(f"{P}{r}", f"={PE}{r - 1}", F, NUM4)
            put(f"{J}{r}", f"={JE}{r - 1}", F, NUM4)
            put(f"{JP}{r}", f"=({P}{r}+{J}{r})*(G{r}-1)*{act}", F, NUM4)
            put(f"{INC}{r}", f"=IF(AND(B{r}<=$D$11,{act}),{J}{r}+{JP}{r},0)", F, NUM4)
            put(f"{PG}{r}", f"=IF({cup},{J}{r}+{JP}{r}-{INC}{r},0)", F, NUM4)
            put(f"{AM}{r}", f"=IF(B{r}={venc},{P}{r}+{INC}{r},0)", F, NUM4)
            put(f"{FL}{r}", f"={PG}{r}+{AM}{r}", FB, NUM4)
            put(f"{PE}{r}", f"={P}{r}+{INC}{r}-{AM}{r}", F, NUM4)
            put(f"{JE}{r}", f"={J}{r}+{JP}{r}-{INC}{r}-{PG}{r}", F, NUM4)
            put(f"{VP}{r}", f"={FL}{r}*J{r}", F, NUM4)

    # ------------- resultados
    put("A20", "x"); put("B20", "Recovery por R$ 1,00 de crédito pré-RJ", FB)
    put("C21", "AMERE2", FB, fill=HFILL); put("D21", "AMERF2", FB, fill=HFILL)
    ws["B21"].fill = HFILL
    put("B21", "Série recebida (bancos: prioritária no lugar da simples, 1:1)", FB, fill=HFILL)

    def res(r, lab, fn, fmt, bold=False):
        put(f"B{r}", lab, FB if bold else F)
        for col, code in (("C", "AMERE2"), ("D", "AMERF2")):
            c0, venc = blocks[code]
            i0 = ws[f"{c0}1"].column
            cols = [CL(i0 + j) for j in range(10)]
            put(f"{col}{r}", fn(cols, venc), FB if bold else F, fmt)

    rng = lambda c, a=T1: f"{c}{a}:{c}{TN}"
    res(22, "Recovery na data-base (VP a IPCA + real ÷ face)", lambda c, v: f"=SUM({rng(c[9])})/$D$6", PCT1, True)
    res(23, "Recovery na data do pedido de RJ (19/01/2023; também descontado a IPCA + real)",
        lambda c, v: f"=C22/(EXP(SUMPRODUCT(({HE}>$D$16)*({HE}<=$D$10)*LN(1+{HF}/100)))*(1+$D$14)^(($D$10-$D$16)/365))".replace("C22", "{X}22"),
        PCT1, True)
    for col in "CD":
        ws[f"{col}23"].value = ws[f"{col}23"].value.replace("{X}", col)
    res(24, "Fluxo nominal recebido (soma, sem desconto) ÷ face", lambda c, v: f"=SUM({rng(c[6])})/$D$6", PCT1)
    res(25, "   dos quais juros pagos", lambda c, v: f"=SUM({rng(c[4])})/$D$6", PCT1)
    res(26, "   dos quais principal (com juros incorporados na carência)", lambda c, v: f"=SUM({rng(c[5])})/$D$6", PCT1)
    res(27, "TIR nominal do fluxo (custo do crédito para o credor, a.a.)", lambda c, v: f"=XIRR({rng(c[6], T0)},{rng('B', T0)})", PCT1)
    res(28, "IPCA médio até o vencimento (a.a.)",
        lambda c, v: f"=INDEX({rng('I')},MATCH({v},{rng('B')},0))^(365/({v}-$D$10))-1", PCT1)
    res(29, "TIR real (IPCA +)", lambda c, v: "=(1+{X}27)/(1+{X}28)-1", PCT1)
    for col in "CD":
        ws[f"{col}29"].value = ws[f"{col}29"].value.replace("{X}", col)
    res(30, "Checagem: cupom de 26/10/2026 por R$ 1,00 (modelo)", lambda c, v: f"=INDEX({rng(c[4])},MATCH(DATE(2026,10,26),{rng('B')},0))", NUM4)
    put("B31", "Checagem: cupom de 26/10/2026 por R$ 1,00 de VN no início da rentabilidade (SND)")
    put("C31", "=4.499704/79.462165", FI, NUM4); put("D31", "=5.860415/102.18909", FI, NUM4)
    put("B32", "AMERE2 recebeu amortizações extraordinárias (cash sweep) antes do cupom, por isso o cupom do SND é menor que o do modelo.", FNOTE)

    put("A34", "x"); put("B34", "Sensibilidade: recovery na data-base × taxa real de desconto", FB)
    put("C35", "AMERE2", FB, fill=HFILL); put("D35", "AMERF2", FB, fill=HFILL)
    put("B35", "IPCA +", FB, fill=HFILL)
    for k, x in enumerate([0.08, 0.10, 0.15, 0.20, 0.25, 0.30]):
        r = 36 + k
        put(f"B{r}", x, FB, '"IPCA + "0%')
        for col, code in (("C", "AMERE2"), ("D", "AMERF2")):
            c0, _ = blocks[code]
            fl = CL(ws[f"{c0}1"].column + 6)
            put(f"{col}{r}", f"=SUMPRODUCT({rng(fl)}/({rng('I')}*(1+$B{r})^(({rng('B')}-$D$10)/365)))/$D$6", F, PCT1)

    pacote(ws, put, inp)

    notas = [
        "Notas",
        "1. Opção de Reestruturação II (cl. 6.2.6.1): o crédito remanescente após o leilão reverso foi pago com ações (capitalização), debêntures e recompra em dinheiro.",
        "   Esta aba mede só a parcela paga em debêntures: R$ 1,00 de crédito vira R$ 1,00 de debênture (cl. 6.2.6.3). Ações e recompra ficam fora (conservador).",
        "2. Séries em reais: simples (AMERF2, 60 meses) e prioritária (AMERE2, 48 meses, só para Créditos Financeiros Bancos, limite de R$ 1,389 bi; 1:1 com a simples).",
        "3. Juros de 128% do CDI desde a entrega (25/09/2024, início da rentabilidade no SND); carência de 24 meses com juros incorporados; juros trimestrais depois.",
        "   A AMERF2 aparece no SND com VN de 102,19 em 25/09/2024 (juros desde 26/07/2024?); aqui ambas começam em R$ 1,00 na data-base (conservador).",
        "4. Sem cash sweep e sem amortização extraordinária (a AMERE2 recebeu R$ 1,83 por debênture desde dez/25), sem default: fluxo contratual integral.",
        "5. CDI: realizado (BCB SGS 12, aba Hist BCB) até a última data e curva DI x pré (aba CDI) depois. IPCA: realizado (BCB SGS 433) e projetado (D15) depois.",
        "6. Desconto: índice IPCA acumulado × (1 + taxa real)^(dias/365), a partir da data-base. Recovery no pedido de RJ desconta também de jan/23 a set/24.",
        "7. Pacote (linhas 44-75): proporção ações/debêntures pelos valores efetivos da DFP 2024 (R$ 12.007 mi em ações; R$ 1.841 mi em debêntures).",
        "   Ficam fora a recompra em dinheiro (R$ 933 mi), os créditos comprados pelos acionistas de referência (R$ 10.709 mi) e o leilão reverso.",
    ]
    for k, t in enumerate(notas):
        put(f"F{20 + k}", t, FB if k == 0 else FNOTE)
    ws.freeze_panes = f"C{T0}"
    return ws


def pacote(ws, put, inp):
    """Pacote da Opção II sem leilão reverso e sem recompra: ações (+ bônus) e debêntures por R$ 1,00 de crédito."""
    put("A44", "x"); put("B44", "Pacote Opção II por R$ 1,00 de crédito: ações + debêntures (sem leilão reverso, sem recompra em dinheiro)", FB)
    put("B45", "Premissa", FB, fill=HFILL); put("C45", "AMERE2", FB, fill=HFILL); put("D45", "AMERF2", FB, fill=HFILL)
    rows = [
        (46, "Créditos dos credores financeiros capitalizados em ações (DFP 2024, nota 1.1)", "R$ mm", 12007, "#,##0", False),
        (47, "Créditos convertidos na 22ª emissão de debêntures (DFP 2024, nota 1.1)", "R$ mm", 1841, "#,##0", False),
        (48, "% do crédito pago em ações", "%", "=$D$46/($D$46+$D$47)", PCT1, True),
        (49, "% do crédito pago em debêntures", "%", "=$D$47/($D$46+$D$47)", PCT1, True),
        (50, "Preço de emissão das novas ações (R$ 1,30; ×100 pelo grupamento de 26/08/2024)", "R$/ação", 130, NUM2, False),
        (51, "Bônus de subscrição por ação nova (1 para cada 3)", "#", "=1/3", "0.0000", False),
        (52, "Preço de exercício do bônus (R$ 0,01 ×100)", "R$/ação", 1, NUM2, False),
        (53, "Preço de negociação de referência (pós-grupamento; R$ 0,33 em 14/08/2024, 1º pregão livre após o bloqueio)", "R$/ação", 33, NUM2, False),
        (54, "% do preço de negociação (premissa: desconto por volume, liquidez e lock-up)", "%", 1.0, PCT1, False),
        (55, "Incluir bônus de subscrição (1 = sim)", "(0/1)", 1, "0", False),
        (56, "Preço atual (B3, preço médio de 02/12/2026), só para memória", "R$/ação", 4.27, NUM2, False),
    ]
    for r, lab, un, v, fmt, calc in rows:
        inp(r, lab, un, v, fmt, calc)
    put("B58", "Resultado por R$ 1,00 de crédito", FB, fill=HFILL); put("C58", "AMERE2", FB, fill=HFILL); put("D58", "AMERF2", FB, fill=HFILL)
    res = [
        (59, "Ações recebidas (pós-grupamento)", "=$D$48/$D$50", "0.000000", False),
        (60, "Valor das ações (preço de referência × %)", "={c}59*$D$53*$D$54", PCT1, False),
        (61, "Valor dos bônus de subscrição (preço × % − exercício)", "=$D$55*{c}59*$D$51*MAX($D$53*$D$54-$D$52,0)", PCT1, False),
        (62, "Valor das debêntures (% em debêntures × recovery da linha 22)", "=$D$49*{c}22", PCT1, False),
        (63, "Recovery do pacote na data-base", "=SUM({c}60:{c}62)", PCT1, True),
        (64, "Recovery do pacote na data do pedido de RJ (mesmo desconto da linha 23)", "={c}63*{c}23/{c}22", PCT1, True),
        (65, "Memória: pacote com as ações ao preço atual (sem desconto)", "={c}59*$D$56*$D$54+$D$55*{c}59*$D$51*MAX($D$56*$D$54-$D$52,0)+{c}62", PCT1, False),
    ]
    for r, lab, f, fmt, b in res:
        put(f"B{r}", lab, FB if b else F)
        for c in "CD":
            put(f"{c}{r}", f.format(c=c), FB if b else F, fmt)

    put("B67", "Sensibilidade: recovery do pacote na data-base × preço de referência e % do preço", FB)
    pcts, prices = [0.25, 0.50, 0.75, 1.00], [5, 14, 33, 69, 130]
    put("B68", "Preço de referência (R$/ação, pós-grupamento)", FB, fill=HFILL)
    for j, x in enumerate(pcts):
        put(f"{CL(3 + j)}68", x, FB, '"AMERE2 "0%', HFILL)
        put(f"{CL(8 + j)}68", x, FB, '"AMERF2 "0%', HFILL)
    lbl = {5: "R$ 0,05 em 26/08/24 (mínima)", 14: "R$ 0,14 em 15/08/24", 33: "R$ 0,33 em 14/08/24", 69: "R$ 0,69 em 12/07/24", 130: "R$ 1,30 (emissão)"}
    for k, pr in enumerate(prices):
        r = 69 + k
        put(f"B{r}", f"{pr} ({lbl[pr]})")
        for j in range(len(pcts)):
            for base, col_res in ((3, "C"), (8, "D")):
                cc = CL(base + j)
                put(f"{cc}{r}", f"={col_res}$59*({pr}*{cc}$68+$D$55*$D$51*MAX({pr}*{cc}$68-$D$52,0))+{col_res}$62", F, PCT1)
    for c in "EFGHIJK":
        if ws.column_dimensions[c].width in (None, 13.0):
            ws.column_dimensions[c].width = 12
    put("B75", "Preços pré-grupamento de notícias (Money Times, Seu Dinheiro); o preço atual vem do arquivo de negócios da B3. "
               "Ações e bônus avaliados na data do preço, sem desconto até a data-base.", FNOTE)


def build(base, out):
    wb = load_workbook(base)
    for n in ("Model AMERG2", "Hist BCB"):
        if n in wb.sheetnames:
            del wb[n]
    refaz_amerf2(wb)
    resumo(wb)
    hist_bcb(wb)
    recovery(wb, wb.sheetnames.index("Model AMERF2") + 1)
    order = ["Cover", "Resumo", "Model AMERE2", "Model AMERF2", "Recovery RJ", "Suporte", "CDI", "Hist BCB", "IPCA", "TR", "feriados"]
    wb._sheets = [wb[n] for n in order if n in wb.sheetnames] + [s for s in wb._sheets if s.title not in order]
    wb.active = 1
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    print("ok", out)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    build(a.base, a.out)
