"""Vision Brazil - Aquisição das debêntures da 22ª emissão da Americanas (AMERE2, AMERF2, AMERG2) no secundário.

Padrão: modelo de precificação da Oncoclínicas ("Aquisição CRI Itaú Proposta 2 v5"). O arquivo é gerado a partir desse template
(fora do git): mantém Cover, Suporte, CDI, IPCA, TR e feriados e cria uma aba por série (Model AMERE2/F2/G2) e um Resumo.

Termos (Plano de RJ consolidado de 16/07/2024, cl. 6.2.6.3; minuta da escritura, anexo 6.2.6.3(ii); ITR 3T26, nota 20):
  - 22ª emissão, quirografária, três séries, sem covenants financeiros; data de emissão 26/07/2024 (liquidação em set/24).
  - AMERE2 (1ª série, prioritária): 128% do CDI, bullet em 26/07/2028; prioridade no cash sweep das UPIs e nas garantias.
  - AMERF2 (2ª série, simples): 128% do CDI, bullet em 26/07/2029.  AMERG2 (3ª série, simples): PTAX + 8,35% a.a., bullet em 26/07/2029.
  - Carência de 24 meses com juros incorporados ao VNU até jul/26; juros trimestrais (jan/abr/jul/out) a partir de 26/10/2026.
  - Amortização extraordinária obrigatória com a venda das UPIs (Uni.Co, HNT), séries prioritárias primeiro.
Cenários: adimplente (fluxo contratual) × inadimplência (fluxo até a data do default + recovery sobre o crédito após o prazo de
recebimento), fluxo esperado ponderado pela probabilidade de inadimplência, saída no secundário pelo retorno exigido do comprador.

Uso: python3 build_americanas_pricing_model.py [--template <Aquisicao_CRI_Itau_Proposta_2_v5.xlsx>] [--out <saida.xlsx>]
"""
import argparse
import csv
import os
from datetime import date

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.formula import DataTableFormula

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
TEMPLATE = os.path.join(ROOT, "referencias", "privado", "templates", "Aquisicao_CRI_Itau_Proposta_2_v5.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v2.xlsx")
EVENTOS = os.path.join(HERE, "..", "dados", "americanas_22a_eventos.csv")
EV0 = 102                        # primeira linha da tabela de eventos nas abas Model
BCB = os.path.join(HERE, "..", "dados", "bcb_cdi_ptax_diario.csv")
HIST0 = 124                      # primeira linha do bloco de histórico nas abas Model
HIST_INI, HIST_FIM = date(2024, 7, 31), date(2026, 11, 30)   # mês da emissão até o último mês fechado antes da aquisição
VNU0 = {"AMERE2": 79.462165, "AMERF2": 102.189090, "AMERG2": 111.272378}  # VN no início da rentabilidade (SND, 25/09/2024)
HB = "'Hist BCB'"
SND_URL = "https://www.debentures.com.br/exploreosnd/consultaadados/eventosfinanceiros/pudeeventos_f.asp"


def load_eventos():
    ev = {}
    for r in csv.DictReader(open(EVENTOS, encoding="utf-8")):
        y, m, d = map(int, r["data"].split("-"))
        ev.setdefault(r["papel"], []).append(dict(r, data=date(y, m, d), pu=float(r["pu_evento_rs"]) if r["pu_evento_rs"] else None))
    for v in ev.values():
        v.sort(key=lambda e: (e["status"] == "previsto", e["data"]))
    return ev


AN = "Arial Narrow"
F = Font(name=AN, size=11)
FB = Font(name=AN, size=11, bold=True)
FI = Font(name=AN, size=11, italic=True)
FBLUE = Font(name=AN, size=11, color="FF0000FF")
FBLUEB = Font(name=AN, size=11, bold=True, color="FF0000FF")
FGREEN = Font(name=AN, size=11, color="FF00B050")
FT = Font(name=AN, size=12, bold=True)
FNOTE = Font(name=AN, size=10, italic=True, color="FF7F7F7F")
FRED = Font(name=AN, size=10, bold=True, color="FFC00000")
YFILL = PatternFill("solid", fgColor="FFFFFFCC")
NUM = '#,##0;\\(#,##0\\);"-"'
NUM2 = '#,##0.00;\\(#,##0.00\\);"-"'
NUM4 = '#,##0.0000'
PCT1, PCT2 = "0.0%", "0.00%"
DATEF = "dd/mm/yy"
FER = "feriados!$A$3:$A$2270"

NCOL = 67                       # dez/26 a jun/32
C0 = 7                          # coluna G
COLS = [CL(C0 + i) for i in range(NCOL)]
LAST = COLS[-1]
RNG = lambda r: f"$G${r}:${LAST}${r}"
RNGR = lambda r: f"G{r}:{LAST}{r}"

SERIES = [  # papel, descrição, indexador, remuneração, vencimento, qtd, saldo 30/09/26 (R$ mm), prioridade, sweep [(data, R$ mm)], preço (% PU), recovery
    dict(code="AMERE2", desc="22ª emissão, 1ª série (prioritária), 128% do CDI", idx="CDI", rate=1.28, mat=date(2028, 7, 26), qty=12442937, bal=1363,
         prio="Prioritária: recebe primeiro o cash sweep das UPIs e o produto das garantias (ações das SPEs Uni.Co e HNT)",
         sweep=[(date(2027, 3, 31), 50), (date(2027, 9, 30), 50), (date(2028, 3, 31), 69)], px=0.85, rec=0.52, exit_spread=0.06),
    dict(code="AMERF2", desc="22ª emissão, 2ª série (simples), 128% do CDI", idx="CDI", rate=1.28, mat=date(2029, 7, 26), qty=4827464, bal=689,
         prio="Simples: cash sweep e garantias só depois da quitação das prioritárias; pari passu com a AMERG2",
         sweep=[(date(2027, 3, 31), 0), (date(2027, 9, 30), 0), (date(2028, 3, 31), 0)], px=0.70, rec=0.52, exit_spread=0.08),
    dict(code="AMERG2", desc="22ª emissão, 3ª série (simples), PTAX + 8,35% a.a.", idx="USD", rate=0.0835, mat=date(2029, 7, 26), qty=1404158, bal=174,
         prio="Simples, em dólar (VNU atualizado pela PTAX): pari passu com a AMERF2",
         sweep=[(date(2027, 3, 31), 0), (date(2027, 9, 30), 0), (date(2028, 3, 31), 0)], px=0.70, rec=0.52, exit_spread=0.25),
]


def model_sheet(wb, s, pos, eventos):
    ws = wb.create_sheet(f"Model {s['code']}", pos)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    for col, w in (("A", 2.0), ("B", 52), ("C", 16), ("D", 16), ("E", 12), ("F", 50)):
        ws.column_dimensions[col].width = w
    for c in COLS:
        ws.column_dimensions[c].width = 12.5

    def put(cell, v, font=F, fmt=None, fill=None):
        c = ws[cell]
        c.value, c.font = v, font
        if fmt:
            c.number_format = fmt
        if fill:
            c.fill = fill
        return c

    def inp(r, label, unit, v, fmt=None, calc=False, red=False):
        put(f"B{r}", label)
        put(f"C{r}", unit, FI)
        put(f"D{r}", v, F if calc else FBLUE, fmt, None if calc else YFILL)
        if red:
            ws[f"B{r}"].font = FRED

    def sec(r, label, col="B"):
        if col == "B":
            put(f"A{r}", "x")
        put(f"{col}{r}", label, FB)

    put("B2", f"Vision Brazil - Aquisição de debêntures secundárias | Americanas - {s['code']} ({s['desc']})", FT)
    # ---------------- cabeçalho temporal
    for i, c in enumerate(COLS):
        put(f"{c}1", f"=YEAR({c}2)", FI)
        if i == 0:
            put(f"{c}2", "=$D$33", F, "mmm-yy")
            put(f"{c}3", 0, FB, '"Mês "0')
        else:
            p = COLS[i - 1]
            put(f"{c}2", f"=WORKDAY(EOMONTH({p}2,1),-1,{FER})", F, "mmm-yy")
            put(f"{c}3", f"=+{p}3+1", FB, '"Mês "0')

    # ---------------- inputs do ativo
    sec(5, "Inputs do ativo (Plano de RJ, escritura e ITR 3T26)")
    inp(6, "Papel", "ticker", s["code"])
    inp(7, "Série", "texto", s["desc"])
    inp(8, "Indexador", "CDI / USD", s["idx"])
    inp(9, "Remuneração", "% do CDI ou % a.a.", s["rate"], PCT2)
    inp(10, "Prioridade", "texto", s["prio"])
    inp(11, "Data de emissão", "data", date(2024, 7, 26), DATEF)
    inp(12, "Último pagamento de juros (início do período vigente)", "data", date(2026, 10, 26), DATEF)
    inp(13, "Data de vencimento (bullet)", "data", s["mat"], DATEF)
    inp(14, "Quantidade de debêntures em circulação", "#", s["qty"], "#,##0")
    inp(15, "Saldo devedor da série em 30/09/2026 (ITR 3T26, nota 20)", "R$ mm", s["bal"], NUM)
    inp(16, "Data-base do saldo", "data", date(2026, 9, 30), DATEF)
    inp(17, "Início do período de juros na data-base (fim da carência)", "data", date(2026, 7, 26), DATEF)
    inp(18, "CDI médio no período de juros (a.a.; 13,7%% = implícito no cupom pago em 26/10/2026, ver linha %d)" % (EV0 - 4), "% a.a.", 0.137, PCT2)
    put("B19", "Taxa efetiva da série (a.a.)"); put("C19", "% a.a.", FI)
    put("D19", '=IF($D$8="CDI",(1+$D$9*((1+$D$18)^(1/252)-1))^252-1,$D$9)', F, PCT2)
    evs = eventos.get(s["code"], [])
    e1, e2 = EV0, EV0 + max(len(evs), 1) - 1
    EVB, EVC, EVD = f"$B${e1}:$B${e2}", f"$C${e1}:$C${e2}", f"$D${e1}:$D${e2}"
    put("B20", "VNU na aquisição (saldo 30/09 ÷ quantidade, sem juros do período, − amortizações extraordinárias pagas após 30/09; eventos na linha %d)" % e1)
    put("C20", "R$", FI)
    put("D20", f'=$D$15*1000000/$D$14/(1+$D$19)^((NETWORKDAYS($D$17,$D$16,{FER})-1)/252)'
               f'-SUMIFS({EVD},{EVB},"Amortização*",{EVC},">"&$D$16,{EVC},"<="&$D$33)', F, NUM4)
    inp(21, "PU PAR ANBIMA na data de aquisição (opcional: substitui o cálculo)", "R$", None, NUM4, red=True)
    put("B22", "PU PAR na aquisição (VNU + juros desde 26/10/2026)"); put("C22", "R$", FI)
    put("D22", f"=IF(ISNUMBER($D$21),$D$21,$D$20*(1+$D$19)^((NETWORKDAYS($D$12,$D$33,{FER})-1)/252))", F, NUM4)
    put("B23", "Juros acumulados por debênture na aquisição"); put("C23", "R$", FI); put("D23", "=$D$22-$D$20", F, NUM4)
    inp(24, "Variação cambial esperada (USD/BRL, a.a.; só AMERG2)", "% a.a.", 0.0 if s["idx"] == "USD" else 0.0, PCT1)

    sec(26, "Amortização extraordinária obrigatória (cash sweep das UPIs) | premissa futura; realizado na tabela de eventos (linha %d)" % EV0)
    put("B27", "Recebíveis de Uni.Co e HNT (R$ 169 mi em set/26) e 65% da venda de imóveis/ativo fixo acima de R$ 200 mi (AGD fev/26) vão primeiro à AMERE2", FNOTE)
    put("C27", "data", FI); put("D27", "R$ mm", FI); put("E27", "% do VNU", FI)
    for k, (dd, v) in enumerate(s["sweep"]):
        r = 28 + k
        put(f"B{r}", k + 1)
        put(f"C{r}", dd, FBLUE, "mmm-yy", YFILL)
        put(f"D{r}", v, FBLUE, NUM, YFILL)
        put(f"E{r}", f"=IFERROR(D{r}*1000000/($D$20*$D$14),0)", F, PCT2)

    # ---------------- inputs de aquisição
    sec(32, "Inputs de aquisição")
    inp(33, "Data de aquisição", "data", date(2026, 12, 3), DATEF)
    inp(34, "Preço de aquisição (% do PU PAR) | preencher com o PU indicativo ANBIMA ou o último negócio", "%", s["px"], PCT1, red=True)
    inp(35, "Quantidade adquirida", "#", 100000, "#,##0")
    inp(36, "Data de saída", "data", date(2028, 1, 31), DATEF)
    put("B37", "Data de saída (dia útil)"); put("C37", "data", FI); put("D37", f"=WORKDAY(EOMONTH(D36,0),-1,{FER})", F, DATEF)
    inp(38, "Considerar venda do ativo na saída", "(0/1)", 1, "0")
    inp(39, "Retorno exigido do comprador na saída" + (" (CDI + spread)" if s["idx"] == "CDI" else " (nominal em R$)"),
        "CDI+ % a.a." if s["idx"] == "CDI" else "% a.a.", s["exit_spread"], PCT1)
    put("B40", "Taxa de desconto do comprador (nominal)"); put("C40", "% a.a.", FI)
    put("D40", f'=IF($D$8="CDI",(1+IFERROR(AVERAGEIFS({RNG(7)},{RNG(2)},">"&$D$37),$G$7))*(1+$D$39)-1,$D$39)', F, PCT1)
    put("B41", "Valor de aquisição"); put("C41", "R$", FI); put("D41", "=$D$34*$D$22*$D$35", F, NUM)
    put("B42", "Preço de aquisição por debênture"); put("C42", "R$", FI); put("D42", "=$D$34*$D$22", F, NUM4)

    sec(44, "Cenário de inadimplência (estresse) | premissas do modelo da companhia (v1/v2)")
    inp(45, "Probabilidade de inadimplência até o vencimento", "%", 0.5, PCT1)
    inp(46, "Data da inadimplência (último fluxo recebido no mês anterior)", "data", date(2027, 7, 26), DATEF)
    inp(47, "Recovery sobre o crédito (principal + juros na data do default)", "%", s["rec"], PCT1)
    inp(48, "Prazo até o recebimento do recovery", "meses", 24, "0")
    put("B49", "Data de recebimento do recovery"); put("C49", "data", FI); put("D49", "=EDATE($D$46,$D$48)", F, DATEF)
    inp(50, "TIR-alvo (hurdle)", "% a.a.", 0.20, PCT1)
    put("B51", "Crédito na data da inadimplência (posição adquirida)"); put("C51", "R$", FI)
    put("D51", f"=IFERROR(INDEX({RNGR(25)},MATCH(EOMONTH($D$46,-1),{RNGR(2)},1)),0)", F, NUM)

    # ---------------- suporte de correção
    sec(5, "Suporte de correção", "F")
    R = {}

    def row(r, label, fn, fmt=NUM, bold=False, first=None, font=None):
        put(f"F{r}", label, FB if bold else F)
        for i, c in enumerate(COLS):
            p = COLS[i - 1] if i else None
            v = first if (i == 0 and first is not None) else fn(c, p, i)
            put(f"{c}{r}", v, font or (FB if bold else F), fmt)

    row(6, "Dias úteis", lambda c, p, i: f"=NETWORKDAYS({p}$2,{c}$2,{FER})-1", "#,##0", first=0)
    row(7, "CDI (a.a., curva DI x pré)", lambda c, p, i: f"=VLOOKUP({c}$2,CDI!$B:$H,6,1)", PCT2)
    row(8, "Juros do período (%)", lambda c, p, i: f'=IF($D$8="CDI",(1+$D$9*((1+{c}7)^(1/252)-1))^{c}6-1,(1+$D$9)^({c}6/252)-1)', PCT2)
    row(9, "Variação cambial do período (%)", lambda c, p, i: f'=IF($D$8="USD",(1+$D$24)^({c}6/252)-1,0)', PCT2)
    row(10, "Mês de pagamento de juros (jan/abr/jul/out)",
        lambda c, p, i: f"=IF(AND({c}$2>$D$12,EOMONTH({c}$2,0)<=EOMONTH($D$13,0),OR(MONTH({c}$2)=1,MONTH({c}$2)=4,MONTH({c}$2)=7,MONTH({c}$2)=10)),1,0)", "0")
    row(11, "Mês do vencimento", lambda c, p, i: f"=IF(EOMONTH({c}$2,0)=EOMONTH($D$13,0),1,0)", "0")
    row(12, "Cash sweep (% do VNU)", lambda c, p, i: f"=IFERROR(SUMIFS($E$28:$E$30,$C$28:$C$30,\">\"&EOMONTH({c}$2,-1),$C$28:$C$30,\"<=\"&EOMONTH({c}$2,0)),0)", PCT2)

    sec(14, "Posição adquirida - cenário adimplente (R$)", "F")
    row(15, "Principal BoP", lambda c, p, i: f"={p}19", NUM, True, first="=$D$20*$D$35")
    row(16, "(+) Variação cambial", lambda c, p, i: f"={c}15*{c}9", NUM, first=0)
    row(17, "(-) Amortização extraordinária (cash sweep)", lambda c, p, i: f"=-MIN({c}15+{c}16,$D$20*$D$35*{c}12*(1+SUM($G$16:{c}16)/($D$20*$D$35)))", NUM, first=0)
    row(18, "(-) Amortização no vencimento", lambda c, p, i: f"=IF({c}11=1,-({c}15+{c}16+{c}17),0)", NUM, first=0)
    row(19, "Principal EoP", lambda c, p, i: f"=SUM({c}15:{c}18)", NUM, True)
    row(20, "Juros acumulados BoP", lambda c, p, i: f"={p}23", NUM, True, first="=$D$23*$D$35")
    row(21, "(+) Juros do período", lambda c, p, i: f"=({c}15+{c}16)*{c}8", NUM, first=0)
    row(22, "(-) Pagamento de juros", lambda c, p, i: f"=IF(OR({c}10=1,{c}11=1),-({c}20+{c}21),0)", NUM, first=0)
    row(23, "Juros acumulados EoP", lambda c, p, i: f"=SUM({c}20:{c}22)", NUM, True)
    row(24, "Fluxo ao credor - adimplente (juros + amortizações)", lambda c, p, i: f"=-({c}17+{c}18+{c}22)", NUM, True, first=0)
    row(25, "Crédito (principal + juros EoP)", lambda c, p, i: f"={c}19+{c}23", NUM)

    sec(27, "Cenário de inadimplência e fluxo esperado (R$)", "F")
    row(28, "Fluxo ao credor - inadimplência (fluxo até o default + recovery)",
        lambda c, p, i: f"=IF({c}$2<EOMONTH($D$46,-1)+1,{c}24,0)+IF(EOMONTH({c}$2,0)=EOMONTH($D$49,0),$D$47*$D$51,0)", NUM, True, first=0)
    row(29, "Fluxo esperado (ponderado pela probabilidade de inadimplência)", lambda c, p, i: f"=(1-$D$45)*{c}24+$D$45*{c}28", NUM, True, first=0)

    sec(31, "Fluxo de aquisição - Vision", "F")
    row(32, "(-) Aquisição", lambda c, p, i: "=0", NUM, first="=-$D$41")
    row(33, "(+) Fluxo recebido até a saída (adimplente)", lambda c, p, i: f"=IF({c}$2<=$D$37,{c}24,0)", NUM, first=0)
    row(34, "(+) Valor de saída (retorno do comprador)", lambda c, p, i: f"=IF(AND({c}$2=$D$37,$D$38=1),$D$60,0)", NUM, first=0)
    row(35, "Fluxo de investimento - com saída", lambda c, p, i: f"={c}32+{c}33+{c}34", NUM, True)
    row(36, "Fluxo de investimento - adimplente até o vencimento", lambda c, p, i: f"={c}32+{c}24", NUM, True)
    row(37, "Fluxo de investimento - inadimplência", lambda c, p, i: f"={c}32+{c}28", NUM, True)
    row(38, "Fluxo de investimento - esperado", lambda c, p, i: f"={c}32+{c}29", NUM, True)
    row(39, "Fator de desconto do comprador (após a saída)", lambda c, p, i: f"=IF({c}$2>$D$37,(1+$D$40)^(-({c}$2-$D$37)/365),0)", NUM4, first=0)
    row(40, "VP do fluxo adimplente após a saída", lambda c, p, i: f"={c}24*{c}39", NUM, first=0)

    # ---------------- resultados
    sec(42, "Retornos", "F")
    heads = ["Com saída", "Adimplente (vencimento)", "Inadimplência", "Esperado"]
    rows_f = [35, 36, 37, 38]
    flows = [None, 24, 28, 29]
    for j, h in enumerate(heads):
        put(f"{CL(C0 + j)}43", h, FB)
    put("F44", "TIR (% a.a.)", FB)
    put("F45", "MOIC", FB)
    put("F46", "CDI médio até a saída / vencimento", F)
    put("F47", "Spread sobre o CDI equivalente", FB)
    put("F48", "Preço máximo para a TIR-alvo (% do PU PAR na aquisição)", FB)
    put("F49", "Duration (anos, fluxo descontado ao CDI)", F)
    for j, rf in enumerate(rows_f):
        c = CL(C0 + j)
        put(f"{c}44", f"=XIRR({RNGR(rf)},{RNGR(2)})", FB, PCT1)
        put(f"{c}45", f'=SUMIF({RNGR(rf)},">0")/-SUMIF({RNGR(rf)},"<0")', FB, '0.00"x"')
        end = "$D$37" if j == 0 else "$D$13"
        put(f"{c}46", f'=AVERAGEIFS({RNG(7)},{RNG(2)},">"&$D$33,{RNG(2)},"<="&{end})', F, PCT1)
        put(f"{c}47", f"=(1+{c}44)/(1+{c}46)-1", FB, '"CDI+"\\ 0.0%;"CDI"\\ -0.0%')
        if flows[j]:
            put(f"{c}48", f"=XNPV($D$50,{RNGR(flows[j])},{RNGR(2)})/($D$22*$D$35)", FB, PCT1)
            put(f"{c}49", f"=IFERROR(SUMPRODUCT({RNGR(flows[j])}/(1+{RNGR(7)})^({RNGR(3)}/12),{RNGR(3)})/SUMPRODUCT({RNGR(flows[j])}/(1+{RNGR(7)})^({RNGR(3)}/12))/12,0)", F, "0.00")
        else:
            put(f"{c}48", "-", FI)
    put("F51", "Saída no secundário", FB)
    put("F52", "Crédito na data de saída (principal + juros)", F)
    put("G52", f"=IFERROR(INDEX({RNGR(25)},MATCH($D$37,{RNGR(2)},0)),0)", F, NUM)
    put("F53", "Valor de saída implícito (% do crédito na saída)", FB)
    put("G53", "=IFERROR($D$60/G52,0)", FB, PCT1)
    put("F54", "TIR com saída − TIR adimplente até o vencimento", F)
    put("G54", "=G44-H44", F, PCT2)
    put("B60", "Valor de saída (VP do fluxo adimplente após a saída à taxa do comprador)"); put("C60", "R$", FI)
    put("D60", f"=SUM({RNGR(40)})", F, NUM)

    # ---------------- sensibilidades (tabelas de dados do Excel)
    def table(r0, title, top_label, left_label, out_cell, row_vals, col_vals, r1, r2, row_fmt, col_fmt, out_fmt=PCT1):
        put(f"G{r0}", title, FB)
        put(f"H{r0+1}", top_label, FB)
        put(f"G{r0+2}", f"={out_cell}", F, out_fmt)
        for j, v in enumerate(row_vals):
            put(f"{CL(8 + j)}{r0+2}", v, FB, row_fmt)
        put(f"F{r0+3}", left_label, FB)
        for k, v in enumerate(col_vals):
            put(f"G{r0+3+k}", v, FB, col_fmt)
        ref = f"H{r0+3}:{CL(7 + len(row_vals))}{r0+2+len(col_vals)}"
        ws[f"H{r0+3}"] = DataTableFormula(ref=ref, dt2D=True, dtr=True, r1=r1, r2=r2, ca=True)
        for k in range(len(col_vals)):
            for j in range(len(row_vals)):
                ws[f"{CL(8 + j)}{r0+3+k}"].number_format = out_fmt
                ws[f"{CL(8 + j)}{r0+3+k}"].font = F

    prices = [0.40, 0.50, 0.60, 0.70, 0.80, 0.90, 1.00]
    probs = [0.0, 0.20, 0.40, 0.50, 0.60, 0.80, 1.00]
    recs = [0.20, 0.30, 0.40, 0.52, 0.60, 0.80, 1.00]
    exits = [date(2027, 6, 30), date(2027, 12, 31), date(2028, 6, 30), date(2028, 12, 31), date(2029, 6, 30)]
    spreads = [0.02, 0.04, 0.06, 0.08, 0.10, 0.15] if s["idx"] == "CDI" else [0.15, 0.20, 0.25, 0.30, 0.35, 0.40]
    table(57, "TIR esperada (% a.a.) | preço de aquisição × probabilidade de inadimplência", "Probabilidade de inadimplência",
          "Preço (% do PU PAR)", "$J$44", probs, prices, "D45", "D34", PCT1, PCT1)
    table(68, "Preço máximo esperado para a TIR-alvo (% do PU PAR) | recovery × probabilidade de inadimplência", "Probabilidade de inadimplência",
          "Recovery (% do crédito)", "$J$48", probs, recs, "D45", "D47", PCT1, PCT1)
    table(79, "TIR com saída (% a.a.) | data de saída × retorno do comprador", "Data de saída",
          "Retorno do comprador" + (" (CDI+)" if s["idx"] == "CDI" else " (a.a.)"), "$G$44", exits, spreads, "D36", "D39", "mmm-yy", PCT1)
    table(88, "TIR no cenário de inadimplência (% a.a.) | preço × recovery", "Recovery (% do crédito)",
          "Preço (% do PU PAR)", "$I$44", recs, prices, "D47", "D34", PCT1, PCT1)

    put("B62", "Notas", FB)
    notes = [
        "1. Termos: Plano de RJ consolidado (16/07/2024), cl. 6.2.6.3, e minuta da escritura (anexo 6.2.6.3(ii)); saldos e quantidades do ITR 3T26, nota 20.",
        "2. Juros trimestrais pagos no mês de jan/abr/jul/out (dia 26); o modelo acumula até o fim do mês (aproximação de poucos dias).",
        "3. PU PAR = VNU (após o cupom de 26/10/2026 e as amortizações extraordinárias já pagas, tabela de eventos) + juros desde 26/10/2026; D21 substitui.",
        "4. Cash sweep: venda das UPIs (Uni.Co R$ 142 mi a receber; lojas da HNT); a AMERE2 recebe antes das séries simples. Datas e valores são premissa.",
        "5. Inadimplência: sem pagamento a partir da data do default; recovery sobre principal + juros, pago após o prazo (nova reestruturação).",
        "   Recovery base de 52% e default em 2027 vêm do modelo da companhia (v1/v2: liquidez não cobre os juros de 2027; EV 0,25x a receita, pari passu).",
        "6. AMERG2: VNU em dólar convertido pela PTAX; a variação cambial é premissa (D24). Juros de 8,35% a.a. sobre o VNU atualizado.",
        "7. Tabelas de sensibilidade são tabelas de dados do Excel (Dados > Teste de hipóteses); recalcule com F9 se o cálculo estiver em 'Automático exceto tabelas'.",
        "8. Curva CDI herdada do template (DI x pré de 03/09/2026): atualizar antes do comitê.",
        "9. AGD de fev/26: conta de M&A passa ao agente fiduciário; 65% do produto líquido de venda de imóveis/ativo fixo acima de R$ 200 mi amortiza/resgata as debêntures.",
    ]
    for k, t in enumerate(notes):
        put(f"B{63 + k}", t, FNOTE)

    # ---------------- eventos de pagamento (agente fiduciário / SND)
    sec(EV0 - 6, "Eventos de juros e amortização | SND/B3 (PU de eventos e agenda), informados pela emissora e pelo agente fiduciário (Vórtx)")
    put(f"B{EV0 - 5}", f"Fonte: {SND_URL} (consulta em 03/12/2026). Valores por debênture (R$); total = PU × quantidade em circulação.", FNOTE)
    put(f"B{EV0 - 4}", "Juros do cupom de 26/10/2026: pago (SND) × modelo (VNU × fator da taxa efetiva no período)", F)
    put(f"C{EV0 - 4}", "R$/deb", FI)
    put(f"D{EV0 - 4}", f'=SUMIFS({EVD},{EVB},"Juros (1º*",{EVC},$D$12)', F, NUM4)
    put(f"E{EV0 - 4}", f'=($D$20+SUMIFS({EVD},{EVB},"Amortização*",{EVC},">"&$D$16,{EVC},"<="&$D$33))*((1+$D$19)^((NETWORKDAYS($D$17,$D$12,{FER})-1)/252)-1)', F, NUM4)
    put(f"F{EV0 - 4}", f'=IFERROR("modelo/pago − 1: "&TEXT(E{EV0 - 4}/D{EV0 - 4}-1,"0.0%"),"-")', FI)
    for j, h in enumerate(["Evento", "Data", "PU do evento (R$/deb)", "Total (R$ mm)", "Situação | fonte"]):
        put(f"{'BCDEF'[j]}{EV0 - 1}", h, FB)
    for k, e in enumerate(evs):
        r = EV0 + k
        fut = e["status"] == "previsto"
        put(f"B{r}", e["evento"], FI if fut else F)
        put(f"C{r}", e["data"], FI if fut else F, DATEF)
        if e["pu"] is not None:
            put(f"D{r}", e["pu"], FBLUE, NUM4, YFILL)
            put(f"E{r}", f"=D{r}*$D$14/1000000", F, NUM2)
        put(f"F{r}", f"{e['status']} | {e['fonte']}", FNOTE)
    r = EV0 + len(evs)
    put(f"B{r}", "Total pago (liquidado)", FB)
    put(f"D{r}", f'=SUMIFS({EVD},F{EV0}:F{r - 1},"liquidado*")', FB, NUM4)
    put(f"E{r}", f'=D{r}*$D$14/1000000', FB, NUM2)

    # ---------------- histórico desde a emissão (por debênture)
    h = HIST0
    months, d = [], HIST_INI
    while d <= HIST_FIM:
        months.append(d)
        nxt = date(d.year + (d.month >= 11), (d.month + 1) % 12 + 1, 1)   # 1º dia do mês seguinte ao próximo
        d = date.fromordinal(nxt.toordinal() - 1)
    HC = [CL(C0 + i) for i in range(len(months))]
    A, B_, C_ = f"{HB}!$A$3:$A$800", f"{HB}!$B$3:$B$800", f"{HB}!$C$3:$C$800"
    sec(h, f"Histórico desde a emissão (R$ por debênture) | CDI e PTAX diários do BCB (aba Hist BCB), eventos da tabela da linha {EV0}")
    put(f"B{h + 1}", "Início da rentabilidade (SND)"); put(f"C{h + 1}", "data", FI)
    put(f"D{h + 1}", date(2024, 9, 25), FBLUE, DATEF, YFILL)
    put(f"B{h + 2}", "Valor nominal no início da rentabilidade (SND/ANBIMA)"); put(f"C{h + 2}", "R$", FI)
    put(f"D{h + 2}", VNU0[s["code"]], FBLUE, NUM4, YFILL)
    put(f"B{h + 3}", "Saldo da série em 30/09/2026: histórico − ITR 3T26"); put(f"C{h + 3}", "R$ mm", FI)
    put(f"D{h + 3}", f"=INDEX({HC[0]}{h + 16}:{HC[-1]}{h + 16},MATCH($D$16,{HC[0]}{h + 1}:{HC[-1]}{h + 1},0))-$D$15", F, NUM2)
    put(f"B{h + 5}", "Mecânica: saldo = saldo anterior × (1 + juros) × (1 + variação cambial) − eventos pagos no mês (debitados no fim do mês).", FNOTE)
    put(f"B{h + 6}", "Juros da carência foram incorporados ao VNU (AMERE2 em 23/12/2025; demais em 26/07/2026); aqui ficam no saldo desde o início.", FNOTE)
    labels = {1: "Data (fim do mês)", 2: "Dias úteis com rentabilidade", 3: "CDI do mês (a.a.)", 4: "Juros do mês (%)",
              5: "Variação cambial do mês (%)", 6: "Saldo BoP (VNU + juros)", 7: "(+) Juros e variação cambial",
              8: "(-) Amortização extraordinária paga", 9: "(-) Juros pagos", 10: "(-) Outros eventos pagos",
              11: "Saldo EoP (VNU + juros)", 12: "Memo: juros incorporados ao VNU (evento SND, sem pagamento)",
              14: "Fluxo pago por debênture", 15: "Fluxo pago à série (R$ mm)", 16: "Saldo da série (R$ mm)"}
    for k, lab in labels.items():
        put(f"F{h + k}", lab, FB if k in (1, 6, 11, 14, 16) else F)
    for i, c in enumerate(HC):
        p = HC[i - 1] if i else None
        eom, prv = f"{c}{h + 1}", (f"{p}{h + 1}" if p else f"EOMONTH({c}{h + 1},-1)")
        lo = f"MAX({prv}+1,$D${h + 1})"
        mask = f'({A}>={lo})*({A}<={eom})'
        put(eom, f"=EOMONTH($D$11,0)" if i == 0 else f"=EOMONTH({p}{h + 1},1)", FB, "mmm-yy")
        put(f"{c}{h + 2}", f'=COUNTIFS({A},">="&{lo},{A},"<="&{eom},{B_},"<>")', F, "0")
        put(f"{c}{h + 3}", f"=IF({c}{h + 2}=0,0,EXP(SUMPRODUCT({mask}*LN(1+{B_}/100)))^(252/{c}{h + 2})-1)", F, PCT2)
        put(f"{c}{h + 4}", f'=IF($D$8="CDI",EXP(SUMPRODUCT({mask}*LN(1+$D$9*{B_}/100)))-1,(1+$D$9)^({c}{h + 2}/252)-1)', F, PCT2)
        put(f"{c}{h + 5}", f'=IF(OR($D$8<>"USD",{c}{h + 2}=0),0,VLOOKUP({eom},{HB}!$A$3:$C$800,3,1)/VLOOKUP({lo}-1,{HB}!$A$3:$C$800,3,1)-1)', F, PCT2)
        put(f"{c}{h + 6}", f"=$D${h + 2}" if i == 0 else f"={p}{h + 11}", FB, NUM4)
        put(f"{c}{h + 7}", f"={c}{h + 6}*((1+{c}{h + 4})*(1+{c}{h + 5})-1)", F, NUM4)
        crit = f'{EVC},">"&{prv},{EVC},"<="&{eom},$F${e1}:$F${e2},"liquidado*"'
        put(f"{c}{h + 8}", f'=-SUMIFS({EVD},{EVB},"Amortização*",{crit})', F, NUM4)
        put(f"{c}{h + 9}", f'=-SUMIFS({EVD},{EVB},"Juros*",{crit})', F, NUM4)
        put(f"{c}{h + 10}", f'=-SUMIFS({EVD},{EVB},"Evento*",{crit})', F, NUM4)
        put(f"{c}{h + 11}", f"=SUM({c}{h + 6}:{c}{h + 10})", FB, NUM4)
        put(f"{c}{h + 12}", f'=SUMIFS({EVD},{EVB},"Juros (carência*",{EVC},">"&{prv},{EVC},"<="&{eom})', FI, NUM4)
        put(f"{c}{h + 14}", f"=-SUM({c}{h + 8}:{c}{h + 10})", FB, NUM4)
        put(f"{c}{h + 15}", f"={c}{h + 14}*$D$14/1000000", F, NUM2)
        put(f"{c}{h + 16}", f"={c}{h + 11}*$D$14/1000000", FB, NUM)
    ws.freeze_panes = "G5"
    return ws


def resumo(wb):
    ws = wb.create_sheet("Resumo", 1)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 62
    for c in "CDE":
        ws.column_dimensions[c].width = 15
    ws["B2"] = "Vision Brazil - Debêntures da 22ª emissão da Americanas | resumo da precificação"
    ws["B2"].font = FT
    ws["B3"] = "Valores calculados nas abas Model; premissas em azul com fundo amarelo nas abas de cada série."
    ws["B3"].font = FNOTE
    for j, s in enumerate(SERIES):
        c = ws.cell(5, 3 + j, s["code"])
        c.font, c.alignment = FB, Alignment(horizontal="right")
    lines = [
        ("Termos", None, None),
        ("Remuneração", "D9", PCT2), ("Indexador", "D8", None), ("Vencimento", "D13", DATEF),
        ("Saldo da série em 30/09/2026 (R$ mm)", "D15", NUM), ("Quantidade em circulação", "D14", "#,##0"),
        ("VNU na aquisição, após amortizações extraordinárias (R$)", "D20", NUM4), ("PU PAR na aquisição (R$)", "D22", NUM4),
        ("Eventos pagos (SND/B3)", None, None),
        ("Juros pagos em 26/10/2026 (R$/deb)", f"D{EV0 - 4}", NUM4), ("Juros de 26/10/2026 pelo modelo (R$/deb)", f"E{EV0 - 4}", NUM4),
        ("Total pago por debênture até 03/12/2026 (R$/deb)", "EVTOT", NUM4),
        ("Aquisição", None, None),
        ("Preço de aquisição (% do PU PAR)", "D34", PCT1), ("Preço por debênture (R$)", "D42", NUM4), ("Data de aquisição", "D33", DATEF),
        ("Retorno (% a.a.)", None, None),
        ("TIR adimplente até o vencimento", "H44", PCT1), ("Spread sobre o CDI (adimplente)", "H47", '"CDI+"\\ 0.0%;"CDI"\\ -0.0%'),
        ("TIR com saída no secundário", "G44", PCT1), ("Data de saída", "D37", DATEF),
        ("TIR no cenário de inadimplência", "I44", PCT1), ("TIR esperada (ponderada)", "J44", PCT1),
        ("MOIC esperado", "J45", '0.00"x"'),
        ("Preço máximo para a TIR-alvo (% do PU PAR)", None, None),
        ("TIR-alvo", "D50", PCT1), ("Adimplente", "H48", PCT1), ("Inadimplência", "I48", PCT1), ("Esperado (ponderado)", "J48", PCT1),
        ("Cenário de inadimplência", None, None),
        ("Probabilidade de inadimplência", "D45", PCT1), ("Data do default", "D46", DATEF), ("Recovery sobre o crédito", "D47", PCT1),
        ("Recebimento do recovery", "D49", DATEF),
    ]
    r = 6
    for lab, ref, fmt in lines:
        if ref is None:
            c = ws.cell(r, 2, lab)
            c.font = FB
            c.fill = PatternFill("solid", fgColor="FFDCEBF7")
            for j in range(len(SERIES)):
                ws.cell(r, 3 + j).fill = PatternFill("solid", fgColor="FFDCEBF7")
        else:
            ws.cell(r, 2, lab).font = F
            for j, s in enumerate(SERIES):
                rr = f"D{EV0 + len(EVT.get(s['code'], []))}" if ref == "EVTOT" else ref
                c = ws.cell(r, 3 + j, f"='Model {s['code']}'!{rr}")
                c.font = F
                if fmt:
                    c.number_format = fmt
        r += 1
    notes = [
        "Leitura: a AMERE2 recebe primeiro o cash sweep das UPIs e o produto das garantias; num default, fora disso, as três séries concorrem pro rata",
        "com os demais quirografários (escritura 4.15.2). Por isso o recovery base é o mesmo (52%) e a diferença entre as séries vem do prazo, do",
        "sweep e do preço. Preços de aquisição são premissas: preencher com o PU indicativo da ANBIMA ou com o último negócio na B3.",
    ]
    for k, t in enumerate(notes):
        ws.cell(r + 1 + k, 2, t).font = FNOTE
    return ws


EVT = load_eventos()


def hist_bcb(wb):
    ws = wb.create_sheet("Hist BCB")
    ws["A1"] = "CDI diário (BCB SGS 12, % a.d.) e PTAX venda (BCB SGS 1, R$/US$) | api.bcb.gov.br, consulta em 03/12/2026"
    ws["A1"].font = FB
    for j, h in enumerate(["Data", "CDI (% a.d.)", "PTAX venda"]):
        ws.cell(2, 1 + j, h).font = FB
    for k, r in enumerate(csv.DictReader(open(BCB, encoding="utf-8"))):
        y, m, d = map(int, r["data"].split("-"))
        ws.cell(3 + k, 1, date(y, m, d)).number_format = DATEF
        ws.cell(3 + k, 2, float(r["cdi_pct_ad"]) if r["cdi_pct_ad"] else None).number_format = "0.000000"
        ws.cell(3 + k, 3, float(r["ptax_venda"]) if r["ptax_venda"] else None).number_format = "0.0000"
    for c, w in (("A", 12), ("B", 13), ("C", 12)):
        ws.column_dimensions[c].width = w
    return ws


def build(template, out):
    wb = load_workbook(template)
    for n in ["Model A", "Model C", "Model D", "Model RJ", "Support >>>"]:
        if n in wb.sheetnames:
            del wb[n]
    for nm in list(wb.defined_names.keys()):
        del wb.defined_names[nm]
    cv = wb["Cover"]
    cv["C14"] = "Modelo Financeiro - Aquisição de debêntures secundárias | Americanas - 22ª emissão (AMERE2, AMERF2, AMERG2)"
    cv["C15"] = "São Paulo, Brazil | dezembro de 2026"
    resumo(wb)
    hist_bcb(wb)
    for k, s in enumerate(SERIES):
        model_sheet(wb, s, 2 + k, EVT)
    wb.calculation.fullCalcOnLoad = True
    order = ["Cover", "Resumo"] + [f"Model {s['code']}" for s in SERIES] + ["Suporte", "CDI", "Hist BCB", "IPCA", "TR", "feriados"]
    wb._sheets = [wb[n] for n in order if n in wb.sheetnames] + [s for s in wb._sheets if s.title not in order]
    wb.active = 1
    wb.save(out)
    print("ok", out)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", default=TEMPLATE)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    if not os.path.exists(a.template):
        raise SystemExit(f"Template não encontrado: {a.template}")
    build(a.template, a.out)
