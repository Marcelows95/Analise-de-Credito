"""Americanas: precificação v16, só com a modelagem da dívida reestruturada (Cenários I e II).

A partir da v15, cada aba Model fica com:
  - Linhas 1 a 31: termos da 22ª emissão (inputs em B:D) e timeline mensal da 22ª (H:BV), que gera os cupons até o default
    (linha 25) e o crédito (linha 26); cash sweep (linhas 27 a 31).
  - Linhas 33 a 38: aquisição (data, preço em % do PU PAR, quantidade, valor).
  - Linhas 45 a 74: premissas do default e da dívida reestruturada, Cenário I (carrega até o vencimento) e Cenário II (venda no
    secundário a IPCA + taxa de saída), e o fluxo trimestral (G:AV).
  - Linhas 77 a 138: tabelas de dados (Cenário I: preço × haircut; Cenário II: taxa de saída × data de saída).
  - Linhas 142 a 166: eventos de juros e amortização da 22ª (SND/B3), usados no VNU (D22).
Saem: cenário adimplente, saída no secundário antes do default, venda da dívida nova a IPCA + 30% na reestruturação, retorno
esperado e todas as tabelas de dados ligadas a eles; abas Recovery RJ (está em memoria_recovery_RJ_2023.xlsx), Hist BCB, TR e
Suporte. Resumo refeito.

Uso: python3 build_americanas_pricing_v16.py [--base v15.xlsx] [--out v16.xlsx] [--preco p] [--saida dd/mm/aaaa] [--taxa-saida t]
"""
import argparse
import copy
import datetime as dt
import os
import re

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.formula import DataTableFormula

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v15.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_precificacao_22a_emissao_v16.xlsx")

C0, NQ = 8, 40                                   # H = aquisição; I.. = 40 trimestres (até out/36)
COLS = [L(C0 + i) for i in range(NQ + 1)]
FIRST, LAST = COLS[0], COLS[-1]
PRECOS = [round(0.05 * i, 2) for i in range(1, 21)]
HAIRCUTS = [0.0, 0.10, 0.20, 0.30]
TAXAS = [0.10, 0.125, 0.15, 0.175, 0.20, 0.225, 0.25, 0.275, 0.30]
SAIDAS = [dt.datetime(y, m, 26) for y, m in ((2028, 7), (2028, 10), (2029, 1), (2029, 4), (2029, 7), (2029, 10),
                                             (2030, 1), (2030, 4), (2030, 7))]
EV_OLD, EV_NEW, EV_N = 80, 142, 25               # eventos: linhas 80-104 da v15 → 142-166
DMY, RS, PCT, PCT2 = "dd/mm/yy", "#,##0.00", "0.0%", "0.00%"
VL = lambda d, k: f"VLOOKUP(EOMONTH({d},0),IPCA!$B:$G,{k},1)"           # k: 3 = du/252, 4 = real, 5 = pré, 6 = inflação
FL = dict(data=46, prazo=47, pre=48, infl=49, cdi=50, jur=51, f22=52, bop=53, emis=54, juros=55, pagos=56, amort=57,
          eop=58, fnova=59, saldo=60, inv1=62, ate=64, fator=65, vsaida=66, vp=67, fi1=69, fi2=70)


def style(dst, src, fmt=None):
    dst.font, dst.fill, dst.border = copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border)
    dst.alignment, dst.number_format = copy.copy(src.alignment), fmt or src.number_format


def shift_rows(f, lo, hi, d):
    """Desloca em d as referências a linhas entre lo e hi (inclusive) numa fórmula."""
    def rep(m):
        r = int(m.group(4))
        return f"{m.group(1)}{m.group(2)}{m.group(3)}{r + d if lo <= r <= hi else r}"
    return re.sub(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", rep, f)


def model(ws, preco, saida, taxa_saida):
    # estilos de referência (antes de limpar)
    S = {}
    for k, c in dict(lab="B35", unit="C35", inp="D35", calc="D21", hdr_b="B6", hdr_g="G15", g_lab="G16", g_val="I16",
                     g_tot="G25", v_tot="I25", bold="B45", dt_t="G72", dt_c="H73", dt_h="I73", dt_r="H74", dt_v="I74",
                     blank="F40").items():
        S[k] = ws[c]._style

    def st(cell, k, fmt=None):
        cell._style = copy.copy(S[k])
        if fmt:
            cell.number_format = fmt

    # 1) guarda o bloco de eventos (A:G, linhas 80-104)
    ev = [[(ws.cell(EV_OLD + i, c).value, copy.copy(ws.cell(EV_OLD + i, c)._style)) for c in range(1, 8)] for i in range(EV_N)]
    for mr in [m for m in ws.merged_cells.ranges if m.max_row >= 27]:
        ws.unmerge_cells(str(mr))
    # 2) limpa: G:BV das linhas 27-43, B:D das linhas 37-43 e tudo da linha 44 em diante
    def clear(r, c):
        cell = ws.cell(r, c)
        cell.value = None
        cell._style = copy.copy(S["blank"])
    for r in range(27, 44):
        for c in range(7, 75):
            clear(r, c)
    for r in range(37, 44):
        for c in range(1, 5):
            clear(r, c)
    for r in range(44, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            clear(r, c)
    # 3) eventos nas linhas 142-166, com as fórmulas deslocadas; VNU (D22) e rótulos apontam para o lugar novo
    d = EV_NEW - EV_OLD
    for i, row in enumerate(ev):
        for c, (v, sty) in enumerate(row, 1):
            cell = ws.cell(EV_NEW + i, c)
            cell.value = shift_rows(v, EV_OLD, EV_OLD + EV_N - 1, d) if isinstance(v, str) and v.startswith("=") else v
            cell._style = sty
    ws["D22"] = shift_rows(ws["D22"].value, EV_OLD, EV_OLD + EV_N - 1, d)
    ws["B20"] = ws["B20"].value.replace("ver linha 98", "ver linha 144")
    ws["B22"] = re.sub(r"eventos na linha \d+", "eventos nas linhas 148 a 165", ws["B22"].value)

    # 4) aquisição
    ws["B37"], ws["C37"], ws["D37"] = "Valor de aquisição", "R$", "=$D$35*$D$23*$D$36"
    ws["B38"], ws["C38"], ws["D38"] = "Preço de aquisição por debênture", "R$", "=$D$35*$D$23"
    for r in (37, 38):
        st(ws[f"B{r}"], "lab")
        st(ws[f"C{r}"], "unit")
        st(ws[f"D{r}"], "calc", RS)

    # 5) premissas e resultados (B:D)
    def row(r, text, u, val, fmt, kind="calc"):
        ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"] = text, u, val
        st(ws[f"B{r}"], "bold" if kind == "head" else "lab")
        st(ws[f"C{r}"], "unit")
        st(ws[f"D{r}"], "inp" if kind == "inp" else "calc", fmt)

    ws["A44"] = "x"
    ws["B45"] = "Default e dívida reestruturada (premissas)"
    st(ws["B45"], "hdr_b")
    row(46, "Data do default (último cupom recebido no trimestre anterior)", "data", dt.datetime(2027, 7, 26), DMY, "inp")
    row(47, "Prazo do default até a reestruturação", "meses", 24, "0", "inp")
    row(48, "Data da reestruturação: emissão da dívida nova", "data", "=EDATE($D$46,$D$47)", DMY)
    row(49, "Crédito no default (posição adquirida; congelado até a reestruturação)", "R$",
        "=IFERROR(INDEX(H26:BV26,MATCH(EOMONTH($D$46,-1),H3:BV3,1)),0)", RS)
    row(50, "Haircut de face na reestruturação", "%", 0, PCT, "inp")
    row(51, "Face da dívida nova = crédito × (1 − haircut)", "R$", "=$D$49*(1-$D$50)", RS)
    row(52, "Remuneração da dívida nova (como a 22ª)", "% do CDI", 1.28, "0%", "inp")
    row(53, "Prazo da dívida nova", "anos", 5, "0.0", "inp")
    row(54, "Vencimento da dívida nova", "data", "=EDATE($D$48,12*$D$53)", DMY)
    row(55, "Carência de juros (juros capitalizados; = prazo × 12 → bullet com juros no vencimento)", "meses", 60, "0", "inp")
    row(56, "Amortização", "texto", "Bullet no vencimento", "@")

    rng = lambda r: f"{FIRST}{r}:{LAST}{r}"
    row(58, "Cenário I (base): compra e carrega a dívida reestruturada até o vencimento", None, None, "General", "head")
    row(59, "Preço de compra (% do PU PAR, D35)", "%", "=$D$35", PCT)
    row(60, "TIR (% a.a., nominal)", "% a.a.", f"=XIRR({rng(FL['fi1'])},{rng(FL['data'])})", PCT)
    row(61, "TIR em IPCA + (deflacionada pela inflação implícita até o vencimento)", "IPCA+ % a.a.",
        f"=(1+$D$60)/(1+{VL('$D$54', 6)})-1", PCT)
    row(62, "MOIC", "x", f'=SUMIF({rng(FL["fi1"])},">0")/-SUMIF({rng(FL["fi1"])},"<0")', '0.00"x"')

    row(64, "Cenário II: venda no mercado secundário a IPCA + taxa de saída", None, None, "General", "head")
    row(65, "Data de saída (usar datas da grade trimestral, dia 26)", "data", saida, DMY, "inp")
    row(66, "Taxa de saída (IPCA +, retorno real do comprador)", "IPCA+ % a.a.", taxa_saida, PCT, "inp")
    row(67, "Índice de inflação implícita na saída (ETTJ ANBIMA)", "índice",
        f"=((1+{VL('$D$65', 5)})/(1+{VL('$D$65', 4)}))^{VL('$D$65', 3)}", "0.0000")
    row(68, "Prazo da curva na saída (dias úteis ÷ 252)", "anos", f"={VL('$D$65', 3)}", "0.000")
    row(69, "Valor de saída = VP do fluxo após a saída a IPCA + taxa", "R$", f"=SUM({rng(FL['vp'])})", RS)
    row(70, "Saldo do crédito na saída (dívida nova ou crédito no default)", "R$",
        f"=IFERROR(LOOKUP($D$65,{rng(FL['data'])},{rng(FL['saldo'])}),0)", RS)
    row(71, "PU de saída implícito (% do saldo do crédito)", "%", "=IFERROR($D$69/$D$70,0)", PCT)
    row(72, "TIR (% a.a., nominal)", "% a.a.", f"=XIRR({rng(FL['fi2'])},{rng(FL['data'])})", PCT)
    row(73, "TIR em IPCA + (deflacionada pela inflação implícita até a saída)", "IPCA+ % a.a.",
        f"=(1+$D$72)/(1+{VL('$D$65', 6)})-1", PCT)
    row(74, "MOIC", "x", f'=SUMIF({rng(FL["fi2"])},">0")/-SUMIF({rng(FL["fi2"])},"<0")', '0.00"x"')

    # 6) fluxo trimestral (G:AV)
    ws["G45"] = "Fluxo trimestral da posição (R$/debênture): 22ª até o default, crédito congelado e dívida nova"
    st(ws["G45"], "hdr_g")
    labels = dict(
        data="Data (aquisição; depois 26/jan, abr, jul e out)", prazo="Prazo da curva (dias úteis ÷ 252, ETTJ ANBIMA)",
        pre="Fator pré acumulado (ETTJ PRE)", infl="Índice de inflação implícita acumulado (pré ÷ real)",
        cdi="CDI forward do período (% a.a.)", jur="Juros da dívida nova no período (% do saldo, % do CDI × CDI forward)",
        f22="Fluxo da 22ª até o default (cupons, linha 25)", bop="Dívida nova: saldo inicial",
        emis="(+) Emissão da dívida nova (face)", juros="(+) Juros do período", pagos="(−) Juros pagos (após a carência)",
        amort="(−) Amortização no vencimento (principal + juros capitalizados)", eop="Dívida nova: saldo final",
        fnova="Fluxo da dívida nova ao credor", saldo="Saldo do crédito (22ª até o default; crédito congelado; dívida nova)",
        inv1="Cenário I: fluxo do investidor (carrega até o vencimento)", ate="Cenário II: fluxo recebido até a saída",
        fator="Cenário II: fator de desconto do comprador (inflação implícita × IPCA + taxa)",
        vsaida="Cenário II: (+) valor de saída", vp="Cenário II: VP do fluxo após a saída",
        fi1="Cenário I: fluxo de investimento", fi2="Cenário II: fluxo de investimento")
    tot = {"eop", "fnova", "inv1", "fi1", "fi2"}
    for k, t in labels.items():
        ws[f"G{FL[k]}"] = t
        st(ws[f"G{FL[k]}"], "g_tot" if k in tot else "g_lab")
    fmts = dict(data=DMY, prazo="0.000", pre="0.0000", infl="0.0000", cdi=PCT2, jur=PCT2, fator="0.0000")
    for i, c in enumerate(COLS):
        p = COLS[i - 1] if i else None
        X = lambda k, col=c: f"{col}{FL[k]}"
        P = lambda k: f"{p}{FL[k]}"
        dd = f"{c}${FL['data']}"
        f = {}
        f["data"] = "=$D$34" if i == 0 else ("=EDATE($D$14,3)" if i == 1 else f"=EDATE({P('data')},3)")
        f["prazo"] = f"={VL(dd, 3)}"
        f["pre"] = f"=(1+{VL(dd, 5)})^{X('prazo')}"
        f["infl"] = f"=((1+{VL(dd, 5)})/(1+{VL(dd, 4)}))^{X('prazo')}"
        if i == 0:
            for k in ("cdi", "jur", "f22", "bop", "emis", "juros", "pagos", "amort"):
                f[k] = 0
        else:
            f["cdi"] = f"=IFERROR(({X('pre')}/{P('pre')})^(1/({X('prazo')}-{P('prazo')}))-1,0)"
            f["jur"] = f"=(1+$D$52*((1+{X('cdi')})^(1/252)-1))^(({X('prazo')}-{P('prazo')})*252)-1"
            f["f22"] = (f"=IF({X('data')}<$D$46,SUMIFS($H$25:$BV$25,$H$3:$BV$3,\">\"&EOMONTH({X('data')},-1),"
                        f"$H$3:$BV$3,\"<=\"&EOMONTH({X('data')},0)),0)")
            f["bop"] = f"={P('eop')}"
            f["emis"] = f"=IF(AND({X('data')}>=$D$48,{P('data')}<$D$48),$D$51,0)"
            f["juros"] = f"={X('bop')}*{X('jur')}"
            f["pagos"] = f"=-IF({X('data')}>EDATE($D$48,$D$55),{X('juros')},0)"
            f["amort"] = (f"=-IF(AND({X('data')}>=$D$54,{P('data')}<$D$54),"
                          f"{X('bop')}+{X('emis')}+{X('juros')}+{X('pagos')},0)")
        f["eop"] = f"=SUM({c}{FL['bop']}:{c}{FL['amort']})"
        f["fnova"] = f"=-({X('pagos')}+{X('amort')})"
        f["saldo"] = (f"=IF({X('data')}<$D$46,IFERROR(LOOKUP({X('data')},$H$3:$BV$3,$H$26:$BV$26),0),"
                      f"IF({X('data')}<$D$48,$D$49,{X('eop')}))")
        f["inv1"] = f"={X('f22')}+{X('fnova')}"
        f["ate"] = f"=IF({X('data')}<=$D$65,{X('inv1')},0)"
        f["fator"] = f"=IF({X('data')}>$D$65,($D$67/{X('infl')})*(1+$D$66)^(-({X('prazo')}-$D$68)),0)"
        f["vsaida"] = (f"=IF({X('data')}>=$D$65,$D$69,0)" if i == 0 else
                       f"=IF(AND({X('data')}>=$D$65,{P('data')}<$D$65),$D$69,0)")
        f["vp"] = f"={X('inv1')}*{X('fator')}"
        f["fi1"] = "=-$D$37" if i == 0 else f"={X('inv1')}"
        f["fi2"] = f"=-$D$37+{X('vsaida')}" if i == 0 else f"={X('ate')}+{X('vsaida')}"
        for k, v in f.items():
            cell = ws[f"{c}{FL[k]}"]
            cell.value = v
            st(cell, "v_tot" if k in tot else "g_val", fmts.get(k, RS))

    # 7) tabelas de dados
    def table(top, col0, title, corner, cols, rows, r1, r2, cfmt, rfmt):
        h = L(col0)
        letters = [L(col0 + 1 + i) for i in range(len(cols))]
        ws[f"{h}{top}"] = title
        st(ws[f"{h}{top}"], "dt_t")
        ws[f"{h}{top + 1}"] = corner
        st(ws[f"{h}{top + 1}"], "dt_c", PCT)
        for c, v in zip(letters, cols):
            ws[f"{c}{top + 1}"] = v
            st(ws[f"{c}{top + 1}"], "dt_h", cfmt)
        for k, v in enumerate(rows):
            r = top + 2 + k
            ws[f"{h}{r}"] = v
            st(ws[f"{h}{r}"], "dt_r", rfmt)
            for c in letters:
                st(ws[f"{c}{r}"], "dt_v", PCT)
        ref = f"{letters[0]}{top + 2}:{letters[-1]}{top + 1 + len(rows)}"
        ws[f"{letters[0]}{top + 2}"] = DataTableFormula(ref=ref, ca="1", dt2D="1", dtr="1", r1=r1, r2=r2)

    ws["G77"] = "Tabelas de dados (Excel: Dados > Teste de hipóteses > Tabela de dados)"
    st(ws["G77"], "hdr_g")
    table(78, 8, "Cenário I | TIR nominal (% a.a.): preço de compra (% do PU PAR) × haircut", "=$D$60",
          HAIRCUTS, PRECOS, "D50", "D35", "0%", "0%")
    table(78, 14, "Cenário I | TIR em IPCA + (% a.a.): preço × haircut", "=$D$61", HAIRCUTS, PRECOS, "D50", "D35", "0%", "0%")
    table(102, 8, "Cenário II | TIR nominal (% a.a.): taxa de saída (IPCA +) × data de saída (preço de D35)", "=$D$72",
          SAIDAS, TAXAS, "D65", "D66", "mmm/yy", "0.0%")
    table(115, 8, "Cenário II | PU de saída implícito (% do saldo do crédito): taxa de saída × data de saída", "=$D$71",
          SAIDAS, TAXAS, "D65", "D66", "mmm/yy", "0.0%")
    table(128, 8, "Cenário II | TIR em IPCA + (% a.a.): taxa de saída × data de saída", "=$D$73",
          SAIDAS, TAXAS, "D65", "D66", "mmm/yy", "0.0%")
    ws["A141"] = "x"


RESUMO = [
    ("h", "Eventos pagos (SND/B3)", None, None),
    ("n", "Juros pagos em 26/10/2026 (R$/deb)", "D144", "#,##0.00"),
    ("n", "Juros de 26/10/2026 pelo modelo (R$/deb)", "E144", "#,##0.00"),
    ("n", "Total pago por debênture até 03/12/2026 (R$/deb)", "D166", "#,##0.00"),
    (None, None, None, None),
    ("h", "Aquisição", None, None),
    ("n", "Data de aquisição", "D34", "dd/mm/yy"),
    ("n", "Preço de aquisição (% do PU PAR)", "D35", "0.0%"),
    ("n", "Preço por debênture (R$)", "D38", "#,##0.00"),
    (None, None, None, None),
    ("h", "Default e dívida reestruturada", None, None),
    ("n", "Data do default", "D46", "dd/mm/yy"),
    ("n", "Data da reestruturação", "D48", "dd/mm/yy"),
    ("n", "Crédito no default (R$/deb.)", "D49", "#,##0.00"),
    ("n", "Haircut de face", "D50", "0.0%"),
    ("n", "Face da dívida nova (R$/deb.)", "D51", "#,##0.00"),
    ("n", "Remuneração (% do CDI)", "D52", "0%"),
    ("n", "Vencimento da dívida nova", "D54", "dd/mm/yy"),
    ("n", "Carência de juros (meses)", "D55", "0"),
    (None, None, None, None),
    ("h", "Cenário I (base): carrega a dívida reestruturada até o vencimento", None, None),
    ("n", "TIR nominal", "D60", "0.0%"),
    ("n", "TIR em IPCA +", "D61", "0.0%"),
    ("n", "MOIC", "D62", '0.00"x"'),
    (None, None, None, None),
    ("h", "Cenário II: venda no secundário a IPCA + taxa de saída", None, None),
    ("n", "Data de saída", "D65", "dd/mm/yy"),
    ("n", "Taxa de saída (IPCA +)", "D66", "0.0%"),
    ("n", "Valor de saída (R$/deb.)", "D69", "#,##0.00"),
    ("n", "PU de saída implícito (% do saldo do crédito)", "D71", "0.0%"),
    ("n", "TIR nominal", "D72", "0.0%"),
    ("n", "TIR em IPCA +", "D73", "0.0%"),
    ("n", "MOIC", "D74", '0.00"x"'),
]


def resumo(ws):
    hdr = [copy.copy(ws.cell(15, c)._style) for c in (2, 3, 4)]
    nrm = [copy.copy(ws.cell(16, c)._style) for c in (2, 3, 4)]
    blank = [copy.copy(ws.cell(14, c)._style) for c in (2, 3, 4)]
    for r in range(15, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).value = None
            if c in (2, 3, 4):
                ws.cell(r, c)._style = copy.copy(blank[c - 2])
    for i, (kind, lab, ref, fmt) in enumerate(RESUMO):
        r = 15 + i
        if kind is None:
            continue
        for c in (2, 3, 4):
            ws.cell(r, c)._style = copy.copy((hdr if kind == "h" else nrm)[c - 2])
        ws.cell(r, 2).value = lab
        if kind == "h":
            continue
        for c, s in ((3, "AMERE2"), (4, "AMERF2")):
            ws.cell(r, c).value = f"='Model {s}'!{ref}"
            ws.cell(r, c).number_format = fmt


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--preco", type=float, default=0.40)
    ap.add_argument("--saida", default="26/07/2029")
    ap.add_argument("--taxa-saida", type=float, default=0.20)
    a = ap.parse_args()
    wb = load_workbook(a.base)
    for name in ("Model AMERE2", "Model AMERF2"):
        ws = wb[name]
        ws["D35"] = a.preco
        model(ws, a.preco, dt.datetime.strptime(a.saida, "%d/%m/%Y"), a.taxa_saida)
    resumo(wb["Resumo"])
    for name in ("Recovery RJ", "Hist BCB", "TR", "Suporte"):
        del wb[name]
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
