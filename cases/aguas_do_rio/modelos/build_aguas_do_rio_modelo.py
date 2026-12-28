"""Vision Brazil - Águas do Rio 1 e Águas do Rio 4: modelo de três demonstrações e FCFF, por SPE.

Abas:
  Leia-me            estrutura, premissas, fontes e pendências
  Macro              IPCA e CDI (histórico para deflator e projeção)
  Rio 1 / Rio 4      mesma estrutura, de cima para baixo:
                       1. Premissas de projeção: macro e tarifa, volume, capital de giro, capex (+ cronograma),
                          dívida e caixa (+ cronograma), IR/CS (+ cronograma)
                       2. Premissas de custos e despesas: compra de água CEDAE, parâmetros e projeção (índice × direcionador)
                       3. Operacional · 4. DRE (custos vêm da seção 2) · 5. FCFF e fluxo de caixa · 6. Balanço · 7. Indicadores
  Rio 1+4            consolidação simples e covenants (ICSD consolidado >= 1,05x; DFL/EBITDA <= 4,5x medido na Aegea)
  Valuation          FCFF desalavancado por SPE (2027-56, sem perpetuidade), EV, equity, múltiplos implícitos e sensibilidades
  WACC / Comps       custo de capital (estrutura do modelo Rumo) e múltiplos de Sabesp, Copasa e Sanepar (abas em valuation_abas.py)
  Plano x Modelo     Plano de Negócios Referencial do Estado (Blocos 1 e 4) × realizado e modelo (só referência)
  XP x Modelo        Início de cobertura da XP (31/07/2026, base e stress) × modelo × edital (só referência)
  Suporte WACC       preços semanais (B3), Treasury 20 anos, debêntures das SPEs e NTN-B (ANBIMA); dados em valuation_dados.py
  Testes de custo    correlação e estabilidade dos índices para classificar custos em variáveis ou fixos
  Fonte Rio 1/Rio 4  cópia, nas mesmas coordenadas, das abas "Rio 1" e "Rio 4" da planilha de fundamentos 3T26 (Aegea)
  Fonte Amortizações cronograma de amortização (principal) proforma, R$ milhões

Colunas: E..K histórico (2021A nov-dez, 2022A-2025A, 9M25A, 9M26A) · M..AQ projeção 2026E-2056E (fim da concessão, sem perpetuidade). R$ mil, exceto quando indicado.
O histórico vem das abas Fonte (fórmulas); os números das notas explicativas (ITR 3T26 e DFP 2025, CVM) entram como premissas
com a fonte na coluna de notas.

Uso: python3 build_aguas_do_rio_modelo.py [--out saida.xlsx]
"""
import argparse
import os
import re
import warnings

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL, column_index_from_string as CI

import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from plano_referencial_dados import PLANO  # noqa: E402
from xp_dados import XP_BASE, XP_STRESS, YEARS as XP_YEARS  # noqa: E402

warnings.filterwarnings("ignore")
HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "..", "dados", "aegea_fundamentos_e_planilhas_3t26.xlsx")
OUT = os.path.join(HERE, "Vision_Brazil_-_Aguas_do_Rio_1_e_4_modelo_v1.xlsx")

# ----------------------------------------------------------------------------------------------- estilo Vision
A = "Arial"
F = Font(name=A, size=10, color="FF000000")
FB = Font(name=A, size=10, bold=True, color="FF000000")
FG = Font(name=A, size=10, italic=True, color="FF7F7F7F")
FBLUE = Font(name=A, size=10, color="FF0000FF")
FGREEN = Font(name=A, size=10, color="FF008000")
FTITLE = Font(name=A, size=14, bold=True, color="FF0C2842")
FSEC = Font(name=A, size=10, bold=True, color="FFFFFFFF")
FNOTE = Font(name=A, size=9, italic=True, color="FF404040")
FRED = Font(name=A, size=10, bold=True, color="FFC00000")
FILL_SEC = PatternFill("solid", fgColor="FF0C2842")
FILL_SUB = PatternFill("solid", fgColor="FFDCEBF7")
FILL_IN = PatternFill("solid", fgColor="FFFFFCCB")
FILL_KEY = PatternFill("solid", fgColor="FFF2F2F2")
FILL_SUB2 = PatternFill("solid", fgColor="FFEEF4FA")
NUM = '#,##0;\\(#,##0\\);\\-'
NUM1 = '#,##0.0;\\(#,##0.0\\);\\-'
NUM2 = '#,##0.00;\\(#,##0.00\\);\\-'
NUM4 = '0.0000'
PCT = '0.0%;\\(0.0%\\);\\-'
PCT2 = '0.00%;\\(0.00%\\);\\-'
MULT = '0.00"x";\\(0.00"x"\\);\\-'
YR = '0'
thin = Side(style="thin", color="FF000000")
TOP = Border(top=thin)

# ----------------------------------------------------------------------------------------------- colunas
HP = [2021, 2022, 2023, 2024, 2025, "9M25", "9M26"]
HC = dict(zip(HP, "EFGHIJK"))
PY = list(range(2026, 2057))  # até o fim da concessão (2056), sem perpetuidade
PC = {y: CL(13 + i) for i, y in enumerate(PY)}  # M..X
LAST_IDX = 13 + len(PY) - 1          # última coluna de projeção
SPACER = CL(LAST_IDX + 1)
NOTE_IDX = LAST_IDX + 2
NOTE_COL = CL(NOTE_IDX)
FIRST, LAST = PC[PY[0]], PC[PY[-1]]
HLAB = {2021: "2021A¹", 2022: "2022A", 2023: "2023A", 2024: "2024A", 2025: "2025A", "9M25": "9M25A", "9M26": "9M26A"}
# colunas da fonte (planilha de fundamentos): fluxos (anos e 9M) e saldos (anos e trimestre)
FLOW = {2021: "N", 2022: "O", 2023: "P", 2024: "Q", 2025: "R", "9M25": "T", "9M26": "U"}
STOCK = {2021: "N", 2022: "O", 2023: "P", 2024: "Q", 2025: "R", "9M25": "H", "9M26": "L"}


def prevc(y):
    return HC[2025] if y == PY[0] else PC[y - 1]


# ----------------------------------------------------------------------------------------------- dados por SPE
# linhas das abas da planilha de fundamentos (iguais até a linha 85; BP e DFC mudam de posição)
COMMON = dict(eco_a=6, eco_e=7, eco_t=8, vol_a=22, vol_e=23, vol_t=24, perdas=28, rec_bruta=32, rec_dir=33, rec_constr=34,
              deducoes=35, rol=36, custo_constr=39, outras_op=42, res_op=43, res_fin=44, rec_fin=45, desp_fin=46, ir=47,
              ll=48, pes=52, ter=53, mat=54, conc=55, ene=56, pecld=57, loc=58, out=59, sub=60, da=61, rol_x=66,
              serv_a=68, out_a=69, serv_e=71, out_e=72, cancel=74, trib=75, margem=77, ebitda=80)
SPE = {
    "Rio 1": dict(
        src="Rio 1 ", fonte="Fonte Rio 1", amort_row=11, **COMMON,
        capex=111, divb=102,
        bp=dict(at=117, caixa=119, aplic_cp=120, ar_cp=121, trib_cp=123, ar_lp=126, aplic_lp=127, dta=128, trib_lp=130,
                imob=132, contrato=133, intang=134, pt=135, forn_cp=137, div_cp=138, forn_lp=144, div_lp=145, dtl=148,
                pl=151),
        dfc=dict(fco=198, encargos=172, amort_custo=173, juros_arr=179, juros_pagos=200, capt=214, amort=216, afac=221),
        # notas explicativas e release (ITR 3T26 e DFP 2025, CVM)
        agua_2025=427600, agua_9m25=356600, agua_9m26=317600, agua_share_2024=0.73,
        amort_out_9m=166664, amort_intang_9m=226589, nol_dta=1048028, caixa_min=120000, reaj_2027=0.1424, pecld_lp=0.06,
    ),
    "Rio 4": dict(
        src="Rio 4 ", fonte="Fonte Rio 4", amort_row=12, **COMMON,
        capex=113, divb=104,
        bp=dict(at=120, caixa=122, aplic_cp=123, ar_cp=124, trib_cp=126, ar_lp=129, aplic_lp=130, dta=132, trib_lp=133,
                imob=135, contrato=136, intang=137, pt=138, forn_cp=140, div_cp=141, forn_lp=148, div_lp=149, dtl=150,
                pl=155),
        dfc=dict(fco=201, encargos=177, amort_custo=183, juros_arr=180, juros_pagos=204, capt=218, amort=220, afac=223),
        agua_2025=1353700, agua_9m25=1164000, agua_9m26=1072000, agua_share_2024=0.79,
        amort_out_9m=152310, amort_intang_9m=270474, nol_dta=900629, caixa_min=180000, reaj_2027=0.1297, pecld_lp=0.08,
    ),
}


# ----------------------------------------------------------------------------------------------- helpers
def style(c, font=F, fmt=None, fill=None, bold=False, align=None):
    c.font = FB if bold and font is F else font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if align:
        c.alignment = Alignment(horizontal=align)


class Sheet:
    """Layout em duas passagens: rows() registra as linhas (chave -> número), write() grava as fórmulas."""

    def __init__(self, ws):
        self.ws = ws
        self.items = []
        self.R = {}

    def add(self, kind, key=None, **kw):
        self.items.append((kind, key, kw))

    def layout(self, start):
        r = start
        for kind, key, kw in self.items:
            if kind == "gap":
                r += 1
                continue
            if key:
                self.R[key] = r
            kw["_row"] = r
            r += 1
        return r


def build_spe(wb, name, cfg, macro):
    ws = wb.create_sheet(name)
    S = Sheet(ws)
    fn = cfg["fonte"]
    bp, dfc = cfg["bp"], cfg["dfc"]
    R = S.R

    def f(col, row):
        return f"'{fn}'!{col}{row}"

    def fl(key):  # fluxo histórico da fonte (N() trata células com "-")
        return lambda p: f"=N({f(FLOW[p], cfg[key])})"

    def st(row):  # saldo histórico da fonte
        return lambda p: f"={f(STOCK[p], row)}"

    def D(key):  # resolvido na escrita (as linhas só ganham número depois do layout)
        return f"§{key}§"

    def rs(v):
        return re.sub(r"§(\w+)§", lambda m: f"$D${R[m.group(1)]}", v) if isinstance(v, str) else v

    def c_(key, col):
        return f"{col}{R[key]}"

    def mac(key, col):
        return f"Macro!{col}{macro[key]}"

    sec = lambda t: S.add("sec", title=t)
    sub = lambda t: S.add("sub", title=t)
    sub2 = lambda t: S.add("sub2", title=t)
    gap = lambda: S.add("gap")

    def row(key, label, unit="R$ mil", hist=None, proj=None, base=None, fmt=NUM, kind="calc", note=None, bold=False,
            hist_periods=HP, top=False):
        S.add("row", key, label=label, unit=unit, hist=hist, proj=proj, base=base, fmt=fmt, rkind=kind, note=note,
              bold=bold, hist_periods=hist_periods, top=top)

    def par(key, label, unit, base, fmt, note=None, kind="calc"):
        S.add("row", key, label=label, unit=unit, hist=None, proj=None, base=base, fmt=fmt, rkind=kind, note=note,
              bold=False, hist_periods=HP, top=False)

    BAL = [2024, 2025, "9M26"]  # períodos com balanço histórico confiável
    DFCP = [2022, 2023, 2024, 2025, "9M26"]

    # =========================================================================================== 1. premissas
    sec("1. Premissas de projeção")
    sub("Macro, tarifa e deduções da receita")
    row("ipca", "IPCA", "% a.a.", proj=lambda y, c, p: f"={mac('ipca', c)}", fmt=PCT, kind="link")
    row("cdi", "CDI", "% a.a.", proj=lambda y, c, p: f"={mac('cdi', c)}", fmt=PCT, kind="link")
    row("reaj", "Reajuste tarifário aplicado no ano", "%",
        proj=lambda y, c, p: ("=0" if y == 2026 else f"={cfg['reaj_2027']}*(1-{D('corte_reaj')})" if y == 2027 else f"={p}{R['ipca']}"),
        fmt=PCT2, kind="input",
        note="2026: tarifa média do 9M26 (já com +2,40% de dez/25). 2027: reajuste publicado em 01/11/2026 (ITR 3T26), "
             "inclui reequilíbrio pelo fim do desconto CEDAE, pendente de deliberação da AGENERSA. 2028+: cesta ≈ IPCA do ano anterior.")
    par("corte_reaj", "Corte no reajuste de 2027 (sensibilidade; 0% = reajuste publicado)", "%", "=0", PCT, kind="input",
        note="Reajuste de 01/11/2026 ainda pende de deliberação da AGENERSA. 10% = aplica 90% do publicado.")
    par("tar_a0", "Tarifa média de água (9M26)", "R$/m³", f"={f('U', cfg['serv_a'])}/{f('U', cfg['vol_a'])}", NUM2)
    par("tar_e0", "Tarifa média de esgoto (9M26)", "R$/m³", f"={f('U', cfg['serv_e'])}/{f('U', cfg['vol_e'])}", NUM2)
    par("out_pct", "Outros serviços indiretos (% da receita de serviços, 9M26)", "%",
        f"=({f('U', cfg['out_a'])}+{f('U', cfg['out_e'])})/({f('U', cfg['serv_a'])}+{f('U', cfg['serv_e'])})", PCT)
    par("cancel_pct", "Cancelamentos e abatimentos (% da receita direta, 2025+9M26)", "%",
        f"=-({f('R', cfg['cancel'])}+{f('U', cfg['cancel'])})/({f('R', cfg['rec_dir'])}+{f('U', cfg['rec_dir'])})", PCT)
    par("trib_pct", "Tributos sobre serviços (% da receita direta, 2025+9M26)", "%",
        f"=-({f('R', cfg['trib'])}+{f('U', cfg['trib'])})/({f('R', cfg['rec_dir'])}+{f('U', cfg['rec_dir'])})", PCT)
    gap()
    sub("Volume")
    par("g_lp", "Crescimento de longo prazo das economias (água e esgoto)", "% a.a.", "=0.005", PCT2, kind="input",
        note="Taxa estável após a universalização (≈ crescimento de domicílios). Premissa.")
    par("conv_ini", "Início da convergência para o longo prazo", "ano", "=2033", YR, kind="input", note="Meta de universalização (2033).")
    par("conv_fim", "Fim da convergência (taxa de longo prazo a partir deste ano)", "ano", "=2038", YR, kind="input")

    def conv(key):
        return lambda y, c, p: (f"=IF({y}<={D('conv_ini')},{D(key)},IF({y}>={D('conv_fim')},{D('g_lp')},"
                                f"{D(key)}+({D('g_lp')}-{D(key)})*({y}-{D('conv_ini')})/({D('conv_fim')}-{D('conv_ini')})))")
    row("g_a", "Crescimento das economias faturadas de água", "% a.a.", base=f"=({f('L', cfg['eco_a'])}/{f('Q', cfg['eco_a'])})^(1/1.75)-1",
        proj=conv("g_a"), fmt=PCT2, kind="input",
        note="Base (col. D): CAGR dez/24-set/26 até 2033; converge linearmente para a taxa de longo prazo até 2038.")
    row("g_e", "Crescimento das economias faturadas de esgoto", "% a.a.", base=f"=({f('L', cfg['eco_e'])}/{f('Q', cfg['eco_e'])})^(1/1.75)-1",
        proj=conv("g_e"), fmt=PCT2, kind="input",
        note="Base: CAGR dez/24-set/26 até 2033 (universalização), depois converge para o longo prazo.")
    par("alvo", "Ano-alvo de convergência de perdas e PECLD", "ano", "=2032", YR, kind="input",
        note="Perdas e PECLD partem do nível de 2025 e convergem linearmente até este ano.")
    par("perdas25", "Índice de perdas na distribuição em 2025 (ponto de partida)", "%", f"={f('R', cfg['perdas'])}", PCT)
    row("perdas_p", "Índice de perdas na distribuição", "%", base=f"={f('L', cfg['perdas'])}",
        proj=lambda y, c, p: f"={D('perdas25')}+({D('perdas_p')}-{D('perdas25')})*MIN(1,({y}-2025)/({D('alvo')}-2025))",
        fmt=PCT, kind="input",
        note="Base (col. D) = meta: último dado (3T26). Parte de 2025 e converge linearmente até o ano-alvo.")
    par("vpe_a", "Volume faturado por economia de água (LTM 3T26)", "m³/econ./ano",
        f"=SUM({f('I', cfg['vol_a'])}:{f('L', cfg['vol_a'])})*1000/{f('L', cfg['eco_a'])}", NUM1)
    par("vpe_e", "Volume faturado por economia de esgoto (LTM 3T26)", "m³/econ./ano",
        f"=SUM({f('I', cfg['vol_e'])}:{f('L', cfg['vol_e'])})*1000/{f('L', cfg['eco_e'])}", NUM1)
    gap()
    sub("Compra de água CEDAE")
    par("agua25", "Compra de água CEDAE em 2025 (release DFP 2025)", "R$ mil", f"={cfg['agua_2025']}", NUM, kind="input",
        note="Release 4T25/DFP 2025.")
    par("agua9m25", "Compra de água CEDAE no 9M25 (release ITR 3T26)", "R$ mil", f"={cfg['agua_9m25']}", NUM, kind="input")
    par("agua9m26", "Compra de água CEDAE no 9M26 (release ITR 3T26)", "R$ mil", f"={cfg['agua_9m26']}", NUM, kind="input",
        note="Inclui o desconto até abr/26 e o acerto de mai-jun/26 reconhecido no 3T26.")
    par("agua_sh24", "Compra de água em 2024 (% dos serviços de terceiros, release)", "%", f"={cfg['agua_share_2024']}", PCT, kind="input")
    par("desc", "Desconto na compra de água CEDAE (set/25-abr/26)", "%", "=0.2413", PCT2, kind="input",
        note="Termo de Conciliação de 03/10/2025.")
    par("agua25b", "Compra de água 2025 sem desconto (anualizada)", "R$ mil", f"={D('agua25')}/(8+4*(1-{D('desc')}))*12", NUM,
        note="2025 teve 4 meses com desconto (set-dez).")
    par("vprod25", "Volume produzido de água em 2025", "mil m³", f"={f('R', cfg['vol_a'])}/(1-{f('R', cfg['perdas'])})", NUM)
    par("p_agua25", "Custo da água CEDAE por m³ produzido (2025, sem desconto)", "R$/m³", f"={D('agua25b')}/{D('vprod25')}", NUM4,
        note="Contrato: R$ 2,26/m³ × IPCA, take or pay até 2027. Aqui é um coeficiente calibrado sobre o volume produzido.")
    gap()
    sub("Custos e despesas operacionais")
    par("terx_pct", "Serviços de terceiros ex-água (% da ROL, 2025+9M26)", "%",
        f"=(({f('R', cfg['ter'])}-{D('agua25')})+({f('U', cfg['ter'])}-{D('agua9m26')}))/({f('R', cfg['rol_x'])}+{f('U', cfg['rol_x'])})", PCT)
    par("mat_pct", "Materiais (% da ROL, 2025+9M26)", "%",
        f"=({f('R', cfg['mat'])}+{f('U', cfg['mat'])})/({f('R', cfg['rol_x'])}+{f('U', cfg['rol_x'])})", PCT2)
    par("conc_pct", "Custo de concessão (% da ROL, 2025+9M26)", "%",
        f"=({f('R', cfg['conc'])}+{f('U', cfg['conc'])})/({f('R', cfg['rol_x'])}+{f('U', cfg['rol_x'])})", PCT2)
    par("ene_m3", "Energia por m³ produzido (9M26)", "R$/m³",
        f"={f('U', cfg['ene'])}/({f('U', cfg['vol_a'])}/(1-AVERAGE({f('J', cfg['perdas'])}:{f('L', cfg['perdas'])})))", NUM4)
    par("pecld_pct", "PECLD (% da receita direta, 2025+9M26: ponto de partida)", "%",
        f"=({f('R', cfg['pecld'])}+{f('U', cfg['pecld'])})/({f('R', cfg['rec_dir'])}+{f('U', cfg['rec_dir'])})", PCT,
        note="2025 e 9M26 já depois da revisão da política de receita e baixas. 9M26 isolado é o melhor período da série.")
    par("pecld_lp", "PECLD de longo prazo (% da receita direta, atingido no ano-alvo)", "%", f"={cfg['pecld_lp']}", PCT,
        kind="input", note="Premissa: Rio 1 no nível do 9M26 (6%); Rio 4 em 8% (9M26: 11%; inadimplência estrutural maior na Baixada).")
    for k, lab in (("pes", "Pessoal"), ("loc", "Locação"), ("out", "Outros custos e despesas")):
        par(k + "0", f"{lab} (média de 2025 × IPCA 2026 e 9M26 anualizado; R$ de 2026)", "R$ mil",
            f"=({f('R', cfg[k])}*(1+{mac('ipca', PC[2026])})+{f('U', cfg[k])}*4/3)/2", NUM,
            note="9M26 isolado veio ~20% abaixo do 9M25 em pessoal; a média evita ancorar no melhor período." if k == "pes" else None)
    par("elast_fix", "Elasticidade dos custos fixos ao nº de economias", "x", "=0.5", NUM2, kind="input",
        note="Custo fixo real cresce 0,5 × o crescimento das economias totais (estrutura acompanha a base atendida).")
    sub("Projeção de custos e despesas (índice × direcionador)")
    C4 = [2024, 2025, "9M25", "9M26"]
    row("idx", "Índice de inflação (2026 = 1,00)", "x",
        proj=lambda y, c, p: ("=1" if y == 2026 else f"={p}{R['idx']}*(1+{c}{R['ipca']})"), fmt=NUM4, note="IPCA acumulado (aba Macro).")

    def ratio(num, den, sign="-"):
        return lambda p: f"={sign}{HC[p]}{R[num]}/{HC[p]}{R[den]}"

    def link(key):
        return lambda p: f"={HC[p]}{R[key]}"

    # compra de água
    row("p_agua", "Compra de água CEDAE: custo por m³ produzido", "R$/m³", hist=ratio("c_agua", "vprod"), hist_periods=[2025, "9M25", "9M26"],
        proj=lambda y, c, p: (f"={D('p_agua25')}*(1+{c}{R['ipca']})" if y == 2026 else f"={p}{R['p_agua']}*(1+{c}{R['ipca']})"), fmt=NUM4,
        note="Projeção: custo de 2025 sem desconto × IPCA. Histórico com desconto (set/25-abr/26).")
    row("pc_agua", "Compra de água CEDAE", hist=link("c_agua"), hist_periods=C4, proj=lambda y, c, p: f"=-{c}{R['vprod']}*{c}{R['p_agua']}",
        bold=True, note="Volume produzido × custo por m³.")
    row("pc_desc", "Desconto CEDAE (jan-abr/26)", proj=lambda y, c, p: (f"=-{c}{R['pc_agua']}*{D('desc')}*4/12" if y == 2026 else "=0"),
        note="24,13% sobre 4 meses de 2026.")
    # variáveis com a receita
    for k, lab, dk, base, den, hp in (("terx", "Serviços de terceiros ex-água", "c_terx", "terx_pct", "rol_x", C4),
                                       ("mat", "Materiais, equipamentos e veículos", "c_mat", "mat_pct", "rol_x", HP),
                                       ("conc", "Custo de concessão", "c_conc", "conc_pct", "rol_x", HP),
                                       ("pecld", "PECLD (perdas + baixas)", "c_pecld", "pecld_pct", "rec_dir", HP)):
        dl = "da ROL ex-construção" if den == "rol_x" else "da receita direta"
        if k == "pecld":
            prj = lambda y, c, p: f"={D('pecld_pct')}+({D('pecld_lp')}-{D('pecld_pct')})*MIN(1,({y}-2025)/({D('alvo')}-2025))"
            nt = "Parte de 2025+9M26 e converge linearmente ao longo prazo até o ano-alvo."
        else:
            prj = lambda y, c, p, base=base: f"={D(base)}"
            nt = "Base (col. D) da linha de parâmetros acima. Ajustar por ano se quiser."
        row("i_" + k, f"{lab}: % {dl}", "%", hist=ratio(dk, den), hist_periods=hp,
            proj=prj, fmt=PCT2, kind="input", note=nt)
        row("pc_" + k, lab, hist=link(dk), hist_periods=hp,
            proj=lambda y, c, p, k=k, den=den: f"=-{c}{R['i_' + k]}*{c}{R[den]}", bold=True)
    # energia
    row("i_ene", "Energia elétrica: R$/m³ produzido (preços de 2026)", "R$/m³", hist=ratio("c_ene", "vprod"), hist_periods=HP[1:],
        proj=lambda y, c, p: f"={D('ene_m3')}", fmt=NUM4, kind="input", note="Histórico em valores nominais.")
    row("pc_ene", "Energia elétrica", hist=link("c_ene"), proj=lambda y, c, p: f"=-{c}{R['vprod']}*{c}{R['i_ene']}*{c}{R['idx']}", bold=True,
        note="Volume produzido × R$/m³ × IPCA.")
    # fixos
    for k, lab, dk, base in (("pes", "Pessoal", "c_pes", "pes0"), ("loc", "Locação", "c_loc", "loc0"), ("out", "Outros", "c_out", "out0")):
        row("i_" + k, f"{lab}: valor real (R$ mil de 2026)", "R$ mil",
            proj=lambda y, c, p, base=base, k=k: ((f"={D(base)}*(1+{D('elast_fix')}*({c}{R['eco_t']}/{p}{R['eco_t']}-1))") if y == 2026
                                                  else f"={p}{R['i_' + k]}*(1+{D('elast_fix')}*({c}{R['eco_t']}/{p}{R['eco_t']}-1))"),
            kind="input", note="Real: base (col. D) × (1 + elasticidade × crescimento das economias totais).")
        row("pc_" + k, lab, hist=link(dk), proj=lambda y, c, p, k=k: f"=-{c}{R['i_' + k]}*{c}{R['idx']}", bold=True, note="Valor real × IPCA.")
    row("pc_tot", "Total de custos e despesas operacionais", hist=link("custos"),
        proj=lambda y, c, p: "=" + "+".join(f"{c}{R['pc_' + k]}" for k in ("agua", "desc", "terx", "mat", "conc", "pecld", "ene", "pes", "loc", "out")),
        bold=True, top=True)
    row("pc_pct", "  Custos e despesas (% da ROL ex-construção)", "%", hist=ratio("custos", "rol_x"),
        proj=lambda y, c, p: f"=-{c}{R['pc_tot']}/{c}{R['rol_x']}", fmt=PCT)
    row("pc_g", "  Crescimento real dos custos e despesas", "%",
        proj=lambda y, c, p: (f"=({c}{R['pc_tot']}/{c}{R['idx']})/(({HC['9M26']}{R['custos']})*4/3)-1" if y == 2026
                              else f"=({c}{R['pc_tot']}/{c}{R['idx']})/({p}{R['pc_tot']}/{p}{R['idx']})-1"), fmt=PCT,
        note="2026 contra o 9M26 anualizado.")
    gap()
    sub("Capital de giro")
    par("ar_d", "Contas a receber (dias de receita direta, dez/25)", "dias",
        f"=({f('R', bp['ar_cp'])}+{f('R', bp['ar_lp'])})/{f('R', cfg['rec_dir'])}*365", NUM1)
    par("forn_d", "Fornecedores (dias de custos caixa ex-PECLD + capex, dez/25)", "dias",
        f"=({f('R', bp['forn_cp'])}+{f('R', bp['forn_lp'])})/({f('R', cfg['sub'])}-{f('R', cfg['pecld'])}+{f('R', cfg['capex'])})*365", NUM1)
    gap()
    sub("Capex, intangível e depreciação")
    row("capex_pct", "Capex total (% da ROL ex-construção)", "%",
        base=f"=({f('Q', cfg['capex'])}+{f('R', cfg['capex'])}+{f('U', cfg['capex'])})/({f('Q', cfg['rol_x'])}+{f('R', cfg['rol_x'])}+{f('U', cfg['rol_x'])})",
        proj=lambda y, c, p: (f"=IF({y}<={D('conv_ini')},{D('capex_pct')},IF({y}>={D('conv_fim')},{D('maint_pct')},"
                              f"{D('capex_pct')}+({D('maint_pct')}-{D('capex_pct')})*({y}-{D('conv_ini')})/({D('conv_fim')}-{D('conv_ini')})))"),
        fmt=PCT, kind="input",
        note="Base: média 2024-9M26 (capex ÷ ROL) até 2033 (universalização); converge linearmente para a manutenção até 2038.")
    row("maint_pct", "Capex de manutenção (% da ROL ex-construção)", "%",
        base=f"={D('amort_infra')}/({f('U', cfg['rol_x'])}*4/3)", fmt=PCT, kind="input",
        note="Proxy: amortização anual da infraestrutura (ex-outorga) ÷ ROL. A companhia não divulga a quebra manutenção × expansão.")
    row("margem_c", "Margem de construção (% da receita de construção)", "%",
        base=f"={f('U', cfg['margem'])}/{f('U', cfg['rec_constr'])}", fmt=PCT2, kind="input", note="9M26 (ICPC 01).")
    par("amort_out", "Amortização da outorga (anual)", "R$ mil", f"={cfg['amort_out_9m']}*4/3", NUM, kind="input",
        note="Nota 10 do ITR 3T26: 9M26 anualizado; linear em 35 anos até 2056.")
    par("amort_infra", "Amortização da infraestrutura existente (anual)", "R$ mil",
        f"=({cfg['amort_intang_9m']}-{cfg['amort_out_9m']})*4/3", NUM, kind="input", note="Nota 10 do ITR 3T26: 9M26 anualizado.")
    par("dep_imob", "Depreciação do imobilizado e direito de uso (anual)", "R$ mil",
        f"=({f('U', cfg['da'])}-{cfg['amort_intang_9m']})*4/3", NUM, note="D&A total do 9M26 menos amortização do intangível.")
    par("fim", "Fim da concessão", "ano", "=2056", YR, kind="input")
    par("j_arr", "Juros de arrendamento (anual)", "R$ mil", f"={f('L', dfc['juros_arr'])}*4/3", NUM)
    gap()
    sub("Dívida, caixa e resultado financeiro")
    par("taxa_div", "Custo nominal da dívida (encargos 9M26 anualizados ÷ saldo médio)", "% a.a.",
        f"={f('L', dfc['encargos'])}*4/3/AVERAGE({f('R', cfg['divb'])},{f('J', cfg['divb'])},{f('K', cfg['divb'])},{f('L', cfg['divb'])})", PCT2)
    par("spread", "Juro real implícito da dívida (sobre o IPCA)", "% a.a.", f"=(1+{D('taxa_div')})/(1+Macro!$M${macro['ipca12']})-1", PCT2,
        note="Debêntures IPCA + 6,71% a 7,69%; BNDES IPCA + 7,97%; BID CDI + 3,5%; BTG TR + 8,2%.")
    par("pct_cx", "Juros pagos em caixa (% dos encargos, 9M26)", "%", f"=-{f('L', dfc['juros_pagos'])}/{f('L', dfc['encargos'])}", PCT,
        note="O restante (correção monetária do IPCA) é incorporado ao saldo.")
    par("amort_custo", "Amortização do custo de captação (anual, não caixa)", "R$ mil", f"={f('L', dfc['amort_custo'])}*4/3", NUM)
    par("out_fin", "Outras despesas financeiras (anual)", "R$ mil",
        f"=(-{f('U', cfg['desp_fin'])}-{f('L', dfc['encargos'])}-{f('L', dfc['juros_arr'])}-{f('L', dfc['amort_custo'])})*4/3", NUM,
        note="Despesa financeira do 9M26 menos encargos, juros de arrendamento e custo de captação.")
    par("cx_med", "Caixa e aplicações médios (dez/25-set/26)", "R$ mil",
        "=AVERAGE(" + ",".join(f"{f(c, bp['caixa'])}+{f(c, bp['aplic_cp'])}+{f(c, bp['aplic_lp'])}" for c in "RJKL") + ")", NUM)
    par("out_recfin", "Outras receitas financeiras (anual: acréscimos de clientes etc.)", "R$ mil",
        f"={f('U', cfg['rec_fin'])}*4/3-{D('cx_med')}*Macro!$M${macro['cdi']}", NUM)
    par("quit", "Quitação do saldo remanescente da dívida (2038+)", "ano", "=2046", YR, kind="input",
        note="Cronograma da Aegea agrupa 2038+ (Rio 1: R$ 4,0 bi; Rio 4: R$ 5,6 bi). Premissa: saldo amortizado linearmente até este ano.")
    par("lev_div", "Alavancagem máxima para distribuir dividendos (DL/EBITDA do ano anterior)", "x", "=3.5", MULT, kind="input",
        note="Premissa: abaixo deste nível a SPE distribui o caixa acima do mínimo (referência: covenant de alavancagem de 4,5x é medido na Aegea; distribuições dependem das condições das escrituras). Em 2056 distribui todo o caixa.")
    par("cx_min", "Caixa mínimo contratual", "R$ mil", f"={cfg['caixa_min']}", NUM, kind="input",
        note="Visão geral dos ativos (planilha Aegea).")
    gap()
    sub("IR/CS")
    par("nol_dta", "IR/CS diferido sobre prejuízo fiscal (dez/25)", "R$ mil", f"={cfg['nol_dta']}", NUM, kind="input",
        note="Nota de tributos do ITR 3T26.")
    par("nol0", "Prejuízo fiscal e base negativa (dez/25)", "R$ mil", f"={D('nol_dta')}/0.34", NUM)
    par("aliq", "Alíquota de IR/CS", "%", "=0.34", PCT, kind="input")
    par("lim", "Limite de compensação do prejuízo fiscal", "% do lucro", "=0.3", PCT, kind="input")
    gap()

    # =========================================================================================== 2. operacional
    sec("3. Operacional")
    row("eco_a", "Economias faturadas de água (fim do período)", "#", hist=fl("eco_a"),
        proj=lambda y, c, p: (f"={f('L', cfg['eco_a'])}*(1+{c}{R['g_a']})^0.25" if y == 2026 else f"={p}{R['eco_a']}*(1+{c}{R['g_a']})"),
        note="2022-2023 em base anterior à revisão cadastral de 2024 (não comparáveis).")
    row("eco_e", "Economias faturadas de esgoto (fim do período)", "#", hist=fl("eco_e"),
        proj=lambda y, c, p: (f"={f('L', cfg['eco_e'])}*(1+{c}{R['g_e']})^0.25" if y == 2026 else f"={p}{R['eco_e']}*(1+{c}{R['g_e']})"))
    row("eco_t", "Economias faturadas totais", "#", hist=lambda p: f"={HC[p]}{R['eco_a']}+{HC[p]}{R['eco_e']}",
        proj=lambda y, c, p: f"={c}{R['eco_a']}+{c}{R['eco_e']}", bold=True)
    row("vol_a", "Volume faturado de água", "mil m³", hist=fl("vol_a"), proj=lambda y, c, p: f"={c}{R['eco_a']}*{D('vpe_a')}/1000")
    row("vol_e", "Volume faturado de esgoto", "mil m³", hist=fl("vol_e"), proj=lambda y, c, p: f"={c}{R['eco_e']}*{D('vpe_e')}/1000")
    row("vol_t", "Volume faturado total", "mil m³", hist=lambda p: f"={HC[p]}{R['vol_a']}+{HC[p]}{R['vol_e']}",
        proj=lambda y, c, p: f"={c}{R['vol_a']}+{c}{R['vol_e']}", bold=True)
    row("vpe_a_m", "Volume por economia de água", "m³/econ./ano",
        hist=lambda p: f"={HC[p]}{R['vol_a']}*1000/{HC[p]}{R['eco_a']}" + ("*4/3" if str(p).startswith("9M") else ""),
        proj=lambda y, c, p: f"={c}{R['vol_a']}*1000/{c}{R['eco_a']}", fmt=NUM1, hist_periods=HP[1:])
    row("vpe_e_m", "Volume por economia de esgoto", "m³/econ./ano",
        hist=lambda p: f"={HC[p]}{R['vol_e']}*1000/{HC[p]}{R['eco_e']}" + ("*4/3" if str(p).startswith("9M") else ""),
        proj=lambda y, c, p: f"={c}{R['vol_e']}*1000/{c}{R['eco_e']}", fmt=NUM1, hist_periods=HP[1:])
    row("perdas", "Índice de perdas na distribuição", "%", hist=st(cfg["perdas"]),
        proj=lambda y, c, p: f"={c}{R['perdas_p']}", fmt=PCT, note="Histórico: anual e último trimestre do período (9M = 3T).")
    row("vprod", "Volume produzido de água (faturado ÷ (1 − perdas))", "mil m³",
        hist=lambda p: f"={HC[p]}{R['vol_a']}/(1-{HC[p]}{R['perdas']})",
        proj=lambda y, c, p: f"={c}{R['vol_a']}/(1-{c}{R['perdas']})", hist_periods=HP[1:])
    row("tar_a", "Tarifa média de água", "R$/m³", hist=lambda p: f"={f(FLOW[p], cfg['serv_a'])}/{f(FLOW[p], cfg['vol_a'])}",
        proj=lambda y, c, p: (f"={D('tar_a0')}*(1+{c}{R['reaj']})" if y == 2026 else f"={p}{R['tar_a']}*(1+{c}{R['reaj']})"), fmt=NUM2)
    row("tar_e", "Tarifa média de esgoto", "R$/m³", hist=lambda p: f"={f(FLOW[p], cfg['serv_e'])}/{f(FLOW[p], cfg['vol_e'])}",
        proj=lambda y, c, p: (f"={D('tar_e0')}*(1+{c}{R['reaj']})" if y == 2026 else f"={p}{R['tar_e']}*(1+{c}{R['reaj']})"), fmt=NUM2)
    gap()

    # =========================================================================================== 3. DRE
    sec("4. DRE")
    row("rec_a", "Receita de serviços de água", hist=fl("serv_a"), proj=lambda y, c, p: f"={c}{R['vol_a']}*{c}{R['tar_a']}")
    row("rec_e", "Receita de serviços de esgoto", hist=fl("serv_e"), proj=lambda y, c, p: f"={c}{R['vol_e']}*{c}{R['tar_e']}")
    row("rec_o", "Outros serviços indiretos", hist=lambda p: f"=N({f(FLOW[p], cfg['out_a'])})+N({f(FLOW[p], cfg['out_e'])})",
        proj=lambda y, c, p: f"={D('out_pct')}*({c}{R['rec_a']}+{c}{R['rec_e']})")
    row("rec_dir", "Receita direta (bruta, ex-construção)", hist=fl("rec_dir"),
        proj=lambda y, c, p: f"={c}{R['rec_a']}+{c}{R['rec_e']}+{c}{R['rec_o']}", bold=True, top=True)
    row("cancel", "(−) Cancelamentos e abatimentos", hist=fl("cancel"), proj=lambda y, c, p: f"=-{D('cancel_pct')}*{c}{R['rec_dir']}")
    row("trib", "(−) Tributos sobre serviços", hist=fl("trib"), proj=lambda y, c, p: f"=-{D('trib_pct')}*{c}{R['rec_dir']}")
    row("rol_x", "Receita operacional líquida ex-construção", hist=fl("rol_x"),
        proj=lambda y, c, p: f"={c}{R['rec_dir']}+{c}{R['cancel']}+{c}{R['trib']}", bold=True, top=True)
    row("g_rol", "  Crescimento", "%", hist=lambda p: f"={HC[p]}{R['rol_x']}/{HC[p - 1]}{R['rol_x']}-1",
        proj=lambda y, c, p: f"={c}{R['rol_x']}/{p}{R['rol_x']}-1", fmt=PCT, hist_periods=[2023, 2024, 2025])
    row("rec_c", "Receita de construção (ICPC 01)", hist=fl("rec_constr"),
        proj=lambda y, c, p: f"={c}{R['capex']}/(1-{D('margem_c')})",
        note="Proposta: receita de construção = capex ÷ (1 − margem). Sem efeito caixa; a margem (~2%) aumenta o intangível.")
    row("rol", "Receita operacional líquida total", hist=fl("rol"), proj=lambda y, c, p: f"={c}{R['rol_x']}+{c}{R['rec_c']}", bold=True)
    row("cus_c", "(−) Custo de construção", hist=fl("custo_constr"), proj=lambda y, c, p: f"=-{c}{R['capex']}")
    sub("Custos e despesas operacionais (caixa, ex-D&A; calculados na seção 2)")
    row("c_agua", "Compra de água CEDAE", hist=lambda p: {2024: f"=-{D('agua_sh24')}*{f('Q', cfg['ter'])}", 2025: f"=-{D('agua25')}",
                                                         "9M25": f"=-{D('agua9m25')}", "9M26": f"=-{D('agua9m26')}"}[p],
        proj=lambda y, c, p: f"={c}{R['pc_agua']}", hist_periods=[2024, 2025, "9M25", "9M26"],
        note="Variável: volume produzido × custo por m³ (IPCA). 2024 estimado pela participação divulgada.")
    row("c_desc", "Desconto CEDAE (jan-abr/26)", proj=lambda y, c, p: f"={c}{R['pc_desc']}")
    row("c_terx", "Serviços de terceiros ex-água", hist=lambda p: f"=-{f(FLOW[p], cfg['ter'])}-{HC[p]}{R['c_agua']}",
        proj=lambda y, c, p: f"={c}{R['pc_terx']}", hist_periods=[2024, 2025, "9M25", "9M26"], note="Variável: % da ROL.")
    row("c_pes", "Pessoal", hist=lambda p: f"=-{f(FLOW[p], cfg['pes'])}", proj=lambda y, c, p: f"={c}{R['pc_pes']}",
        note="Fixo: 9M26 anualizado × IPCA.")
    row("c_mat", "Materiais, equipamentos e veículos", hist=lambda p: f"=-{f(FLOW[p], cfg['mat'])}",
        proj=lambda y, c, p: f"={c}{R['pc_mat']}", note="Variável: % da ROL.")
    row("c_conc", "Custo de concessão", hist=lambda p: f"=-{f(FLOW[p], cfg['conc'])}",
        proj=lambda y, c, p: f"={c}{R['pc_conc']}", note="Variável: % da ROL (taxa regulatória).")
    row("c_ene", "Energia elétrica", hist=lambda p: f"=-{f(FLOW[p], cfg['ene'])}",
        proj=lambda y, c, p: f"={c}{R['pc_ene']}", note="Variável: R$/m³ produzido do 9M26 × IPCA.")
    row("c_pecld", "PECLD (perdas + baixas)", hist=lambda p: f"=-{f(FLOW[p], cfg['pecld'])}",
        proj=lambda y, c, p: f"={c}{R['pc_pecld']}", note="Inadimplência histórica: % da receita direta (9M26).")
    row("c_loc", "Locação", hist=lambda p: f"=-{f(FLOW[p], cfg['loc'])}", proj=lambda y, c, p: f"={c}{R['pc_loc']}",
        note="Fixo × IPCA.")
    row("c_out", "Outros", hist=lambda p: f"=-{f(FLOW[p], cfg['out'])}", proj=lambda y, c, p: f"={c}{R['pc_out']}",
        note="Fixo × IPCA.")
    row("custos", "Custos e despesas operacionais", hist=lambda p: f"=-{f(FLOW[p], cfg['sub'])}",
        proj=lambda y, c, p: f"=SUM({c}{R['c_agua']}:{c}{R['c_out']})", bold=True, top=True)
    row("c_ter_tot", "  Memo: serviços de terceiros (total, como reportado)", hist=lambda p: f"=-{f(FLOW[p], cfg['ter'])}",
        proj=lambda y, c, p: f"={c}{R['c_agua']}+{c}{R['c_desc']}+{c}{R['c_terx']}")
    row("outras_op", "Outras receitas e despesas operacionais", hist=lambda p: f"=N({f(FLOW[p], cfg['outras_op'])})",
        proj=lambda y, c, p: "=0")
    row("margem_cx", "Margem de construção", hist=lambda p: f"={HC[p]}{R['rec_c']}+{HC[p]}{R['cus_c']}",
        proj=lambda y, c, p: f"={c}{R['rec_c']}+{c}{R['cus_c']}")
    row("ebitda", "EBITDA (CVM 156)", hist=fl("ebitda"),
        proj=lambda y, c, p: f"={c}{R['rol_x']}+{c}{R['margem_cx']}+{c}{R['custos']}+{c}{R['outras_op']}", bold=True, top=True)
    row("ebitda_x", "EBITDA ex-margem de construção", hist=lambda p: f"={HC[p]}{R['ebitda']}-{HC[p]}{R['margem_cx']}",
        proj=lambda y, c, p: f"={c}{R['ebitda']}-{c}{R['margem_cx']}", bold=True)
    row("mg_ebitda", "  Margem EBITDA (% da ROL ex-construção)", "%", hist=lambda p: f"={HC[p]}{R['ebitda_x']}/{HC[p]}{R['rol_x']}",
        proj=lambda y, c, p: f"={c}{R['ebitda_x']}/{c}{R['rol_x']}", fmt=PCT)
    row("da", "(−) Depreciação e amortização", hist=lambda p: f"=-{f(FLOW[p], cfg['da'])}",
        proj=lambda y, c, p: f"=-({c}{R['am_int']}+{D('dep_imob')})")
    row("ebit", "EBIT", hist=lambda p: f"={HC[p]}{R['ebitda']}+{HC[p]}{R['da']}",
        proj=lambda y, c, p: f"={c}{R['ebitda']}+{c}{R['da']}", bold=True, top=True)
    row("rec_fin", "Receitas financeiras", hist=fl("rec_fin"),
        proj=lambda y, c, p: f"={p}{R['cx']}*{c}{R['cdi']}+{D('out_recfin')}", note="Caixa inicial × CDI + outras (constante).")
    row("j_div", "  Juros e correção da dívida", proj=lambda y, c, p: f"=-{c}{R['d_jur']}")
    row("j_arr_r", "  Juros de arrendamento", proj=lambda y, c, p: f"=-{D('j_arr')}")
    row("am_custo", "  Amortização do custo de captação", proj=lambda y, c, p: f"=-{c}{R['am_custo_c']}")
    row("out_fin_r", "  Outras despesas financeiras", proj=lambda y, c, p: f"=-{D('out_fin')}")
    row("desp_fin", "Despesas financeiras", hist=fl("desp_fin"), proj=lambda y, c, p: f"=SUM({c}{R['j_div']}:{c}{R['out_fin_r']})")
    row("res_fin", "Resultado financeiro", hist=fl("res_fin"), proj=lambda y, c, p: f"={c}{R['rec_fin']}+{c}{R['desp_fin']}",
        bold=True, top=True)
    row("lair", "Resultado antes de IR/CS", hist=lambda p: f"={HC[p]}{R['ebit']}+{HC[p]}{R['res_fin']}",
        proj=lambda y, c, p: f"={c}{R['ebit']}+{c}{R['res_fin']}", bold=True)
    row("ir", "IR/CS (corrente + diferido)", hist=fl("ir"), proj=lambda y, c, p: f"=-{D('aliq')}*{c}{R['lair']}")
    row("ll", "Lucro líquido", hist=fl("ll"), proj=lambda y, c, p: f"={c}{R['lair']}+{c}{R['ir']}", bold=True, top=True)
    gap()

    # =========================================================================================== 4. IR/CS
    sub2("Cronograma de IR/CS e prejuízo fiscal")
    row("comp", "Compensação de prejuízo fiscal",
        proj=lambda y, c, p: f"=MIN({D('nol0') if y == 2026 else p + str(R['nol'])},{D('lim')}*MAX(0,{c}{R['lair']}))")
    row("nol", "Saldo de prejuízo fiscal (fim do ano)",
        proj=lambda y, c, p: f"={(D('nol0') if y == 2026 else p + str(R['nol']))}-{c}{R['comp']}+MAX(0,-{c}{R['lair']})")
    row("ir_c", "IR/CS corrente (caixa)", proj=lambda y, c, p: f"=-{D('aliq')}*MAX(0,{c}{R['lair']}-{c}{R['comp']})")
    row("ir_d", "IR/CS diferido", proj=lambda y, c, p: f"={c}{R['ir']}-{c}{R['ir_c']}")
    gap()

    # =========================================================================================== 5. capex
    sub2("Cronograma de capex e intangível")
    row("capex", "Capex total", hist=lambda p: f"={f(FLOW[p], cfg['capex'])}", proj=lambda y, c, p: f"={c}{R['capex_pct']}*{c}{R['rol_x']}",
        bold=True, note="Histórico: capex gerencial (planilha Aegea), sem outorga.")
    row("capex_m", "  Manutenção", proj=lambda y, c, p: f"=MIN({c}{R['capex']},{D('maint_pct')}*{c}{R['rol_x']})")
    row("capex_e", "  Expansão", proj=lambda y, c, p: f"={c}{R['capex']}-{c}{R['capex_m']}")
    row("capex_r", "  Capex (% da ROL ex-construção)", "%",
        hist=lambda p: f"={HC[p]}{R['capex']}/{HC[p]}{R['rol_x']}", proj=lambda y, c, p: f"={c}{R['capex']}/{c}{R['rol_x']}", fmt=PCT,
        hist_periods=HP[1:])
    row("am_nov", "Amortização das adições projetadas",
        proj=lambda y, c, p: ("=0" if y == 2026 else f"={p}{R['am_nov']}+{p}{R['rec_c']}/({D('fim')}-{y - 1})"),
        note="Cada adição é amortizada linearmente até o fim da concessão, a partir do ano seguinte.")
    row("am_int", "Amortização do intangível",
        proj=lambda y, c, p: (f"=MIN({p}{R['intang']}+{c}{R['rec_c']},{D('amort_out')}+{D('amort_infra')}+{c}{R['am_nov']})" if y < PY[-1]
                              else f"={p}{R['intang']}+{c}{R['rec_c']}"),
        note="Fim da concessão (2056): saldo remanescente amortizado no último ano; ativos revertem ao poder concedente sem indenização.")
    row("intang", "Intangível + ativo de contrato (líquido)",
        hist=lambda p: f"={f(STOCK[p], bp['contrato'])}+{f(STOCK[p], bp['intang'])}",
        proj=lambda y, c, p: f"={p}{R['intang']}+{c}{R['rec_c']}-{c}{R['am_int']}", hist_periods=BAL, bold=True)
    row("imob", "Imobilizado (inclui direito de uso)", hist=st(bp["imob"]), proj=lambda y, c, p: f"={p}{R['imob']}", hist_periods=BAL,
        note="Constante: renovações de arrendamento = depreciação.")
    gap()

    # =========================================================================================== 6. dívida
    sub2("Cronograma da dívida")
    row("d_ini", "Saldo inicial", proj=lambda y, c, p: f"={p}{R['d_fim']}")
    row("d_capt", "(+) Captações", proj=lambda y, c, p: (f"={f('L', dfc['capt'])}" if y == 2026 else "=0"), kind="input",
        note="2026: captado no 9M26. Linhas BNDES ainda não sacadas não entram.")
    am = lambda col: f"'Fonte Amortizações'!{col}{cfg['amort_row']}*1000"
    row("d_amort", "(−) Amortização de principal",
        proj=lambda y, c, p: (f"={am('C')}*3/12" if y == 2026 else f"={am('C')}*9/12+{am('D')}" if y == 2027 else f"={am(CL(5 + y - 2028))}" if y < 2038
                              else f"=IF({y}<={D('quit')},({c}{R['d_ini']}+{c}{R['d_acr']})/({D('quit')}-{y}+1),0)"),
        kind="input", note="Cronograma proforma (planilha Aegea). 2026: out-dez do CP; 2027: jan-set do CP + out-dez/27. 2038+: saldo ÷ anos até a quitação.")
    row("d_acr", "(+) Juros e correção incorporados ao saldo",
        proj=lambda y, c, p: f"={c}{R['d_jur']}-{c}{R['d_pag']}+{c}{R['am_custo_c']}")
    row("am_custo_c", "(+) Amortização do custo de captação (não caixa)",
        proj=lambda y, c, p: f"=IF({y}<={D('quit')},{D('amort_custo')},0)")
    row("d_fim", "Saldo final (dívida bruta)", hist=lambda p: f"={f(STOCK[p], bp['div_cp'])}+{f(STOCK[p], bp['div_lp'])}",
        proj=lambda y, c, p: f"={c}{R['d_ini']}+{c}{R['d_capt']}-{c}{R['d_amort']}+{c}{R['d_acr']}", hist_periods=BAL, bold=True, top=True)
    row("d_tx", "Custo nominal da dívida", "% a.a.", proj=lambda y, c, p: f"=(1+{c}{R['ipca']})*(1+{D('spread')})-1", fmt=PCT2)
    row("d_jur", "Despesa de juros e correção", proj=lambda y, c, p: (f"={c}{R['d_tx']}*({c}{R['d_ini']}+0.5*({c}{R['d_capt']}-{c}{R['d_amort']}))" if y < 2038 else f"={c}{R['d_tx']}*{c}{R['d_ini']}"))
    row("d_pag", "Juros pagos (caixa)",
        proj=lambda y, c, p: (f"=MIN({c}{R['d_jur']},{D('pct_cx')}*{D('taxa_div')}*({c}{R['d_ini']}+0.5*({c}{R['d_capt']}-{c}{R['d_amort']})))" if y < 2038
                              else f"=MIN({c}{R['d_jur']},{D('pct_cx')}*{D('taxa_div')}*{c}{R['d_ini']})"),
        note="% pago em caixa (9M26) × custo nominal calibrado (IPCA 12m set/26). IPCA acima disso é correção monetária e incorpora ao saldo.")
    gap()

    # =========================================================================================== 7. FCFF
    sec("5. FCFF e fluxo de caixa")
    DFH = [2022, 2023, 2024, 2025, "9M25", "9M26"]  # DFC histórica (fonte: planilha de fundamentos, colunas anuais e YTD)
    dm = cfg["dfcm"]

    def dv(key, sign=""):  # soma das linhas da DFC (fonte) para a chave
        rows_ = dm.get(key, [])
        return lambda p: ("=" + sign + "(" + "+".join(f"N({f(STOCK[p], r_)})" for r_ in rows_) + ")") if rows_ else "=0"

    def hsum(*keys):
        return lambda p: "=" + "+".join(f"{HC[p]}{R[k]}" for k in keys)

    row("f_ebitda", "EBITDA ex-margem de construção", hist=lambda p: f"={HC[p]}{R['ebitda_x']}",
        proj=lambda y, c, p: f"={c}{R['ebitda_x']}", hist_periods=DFH)
    row("f_ir", "(−) IR/CS corrente", hist=dv("ir"), proj=lambda y, c, p: f"={c}{R['ir_c']}", hist_periods=DFH,
        note="Histórico: IR/CS pagos (DFC).")
    row("ar", "Contas a receber (CP + LP)", hist=lambda p: f"={f(STOCK[p], bp['ar_cp'])}+{f(STOCK[p], bp['ar_lp'])}",
        proj=lambda y, c, p: (f"={D('ar_d')}*{c}{R['rec_dir']}/365" if y < PY[-1] else "=0"), hist_periods=BAL, fmt=NUM,
        note="2056 (fim da concessão): recebíveis realizados e fornecedores pagos, o capital de giro é liberado.")
    row("forn", "Fornecedores (CP + LP)", hist=lambda p: f"={f(STOCK[p], bp['forn_cp'])}+{f(STOCK[p], bp['forn_lp'])}",
        proj=lambda y, c, p: (f"={D('forn_d')}*(-({c}{R['custos']}-{c}{R['c_pecld']})+{c}{R['capex']})/365" if y < PY[-1] else "=0"), hist_periods=BAL)
    row("f_nwc", "(−) Variação do capital de giro", hist=dv("wc"), hist_periods=DFH,
        proj=lambda y, c, p: f"=-({c}{R['ar']}-{p}{R['ar']})+({c}{R['forn']}-{p}{R['forn']})",
        note="Histórico: variações nos ativos e passivos da DFC (inclui pagamento de demandas judiciais).")
    row("f_nc", "(+/−) Itens não caixa e outros", hist=lambda p: (f"=N({f(STOCK[p], dm['fco'][0])})-{HC[p]}{R['f_ebitda']}"
                                                                 f"-{HC[p]}{R['f_nwc']}-{HC[p]}{R['f_ir']}"),
        proj=lambda y, c, p: "=0", hist_periods=DFH,
        note="Histórico: caixa operacional da DFC (antes de juros) − EBITDA − capital de giro − IR. Inclui PECLD e baixas de recebíveis "
             "(despesa no EBITDA sem saída de caixa, que aparece no contas a receber), provisões, AVP e despesas bancárias de captação.")
    row("f_capex", "(−) Capex", hist=dv("capex"), proj=lambda y, c, p: f"=-{c}{R['capex']}", hist_periods=DFH,
        note="Histórico: aquisição de ativo de contrato e imobilizado (DFC, caixa). Difere do capex gerencial da seção 1.")
    row("f_outorga", "(−) Outorga e aquisição de intangível", hist=dv("intg"), proj=lambda y, c, p: "=0", hist_periods=DFH,
        note="2024: segunda parcela da outorga fixa. Sem desembolsos de outorga fixa projetados.")
    row("f_arr", "(−) Arrendamentos (principal + juros)", hist=dv("arr"), hist_periods=DFH,
        proj=lambda y, c, p: f"=-({D('dep_imob')}+{D('j_arr')})", note="Projeção: depreciação do direito de uso + juros.")
    FC = ("f_ebitda", "f_ir", "f_nwc", "f_nc", "f_capex", "f_outorga", "f_arr")
    row("fcff", "FCFF (pós-arrendamentos)", hist=hsum(*FC), hist_periods=DFH,
        proj=lambda y, c, p: "=" + "+".join(f"{c}{R[k]}" for k in FC), bold=True, top=True)
    row("f_recfin", "(+) Receitas financeiras", hist=dv("jrec"), hist_periods=DFH, proj=lambda y, c, p: f"={c}{R['rec_fin']}",
        note="Histórico: juros recebidos sobre aplicações.")
    row("f_jur", "(−) Juros pagos", hist=dv("jur"), hist_periods=DFH, proj=lambda y, c, p: f"=-{c}{R['d_pag']}")
    row("f_outfin", "(−) Outras despesas financeiras", hist=dv("custo"), hist_periods=DFH, proj=lambda y, c, p: f"={c}{R['out_fin_r']}",
        note="Histórico: custos de captação pagos.")
    row("f_capt", "(+) Captações", hist=dv("capt"), hist_periods=DFH, proj=lambda y, c, p: f"={c}{R['d_capt']}")
    row("f_amort", "(−) Amortizações", hist=dv("pagas"), hist_periods=DFH, proj=lambda y, c, p: f"=-{c}{R['d_amort']}",
        note="2023: refinanciamento do empréstimo-ponte da outorga com as debêntures.")
    row("f_antes", "Fluxo de caixa antes de aportes", hist=lambda p: f"={HC[p]}{R['fcff']}+SUM({HC[p]}{R['f_recfin']}:{HC[p]}{R['f_amort']})",
        hist_periods=DFH, proj=lambda y, c, p: f"={c}{R['fcff']}+SUM({c}{R['f_recfin']}:{c}{R['f_amort']})", bold=True, top=True)
    row("f_aporte", "(+) Aportes de capital / AFAC", hist=dv("aporte"), hist_periods=DFH,
        proj=lambda y, c, p: (f"={f('L', dfc['afac'])}" if y == 2026 else "=0"), kind="input",
        note="Histórico: aumento e integralização de capital, reserva de capital e AFAC. 2026: AFAC do 9M26.")
    row("f_fund", "(+) Necessidade de funding para o caixa mínimo",
        proj=lambda y, c, p: f"=MAX(0,{D('cx_min')}-({p}{R['cx']}+{c}{R['f_antes']}+{c}{R['f_aporte']}))",
        note="Aporte (ou dívida nova) necessário para manter o caixa mínimo contratual.")
    row("f_div", "(−) Dividendos / devolução de capital",
        proj=lambda y, c, p: (f"=-({p}{R['cx']}+{c}{R['f_antes']}+{c}{R['f_aporte']}+{c}{R['f_fund']})" if y == PY[-1] else
                              f"=IF({p}{R['dl_e']}<={D('lev_div')},-MAX(0,{p}{R['cx']}+{c}{R['f_antes']}+{c}{R['f_aporte']}+{c}{R['f_fund']}-{D('cx_min')}),0)"),
        note="Caixa acima do mínimo, se a alavancagem do ano anterior estiver abaixo do limite. 2056: fim da concessão, distribui todo o caixa.")
    row("cx", "Caixa e aplicações (fim do ano)",
        hist=lambda p: f"={f(STOCK[p], bp['caixa'])}+{f(STOCK[p], bp['aplic_cp'])}+{f(STOCK[p], bp['aplic_lp'])}",
        proj=lambda y, c, p: f"={p}{R['cx']}+{c}{R['f_antes']}+{c}{R['f_aporte']}+{c}{R['f_fund']}+{c}{R['f_div']}", hist_periods=BAL, bold=True)
    sub("Memo: conciliação com a DFC reportada")
    row("h_aplic", "(−) Aplicações financeiras, líquidas (DFC)", hist=dv("aplic"), hist_periods=DFH,
        note="Movimento entre caixa e aplicações: no modelo, caixa e aplicações formam um único saldo.")
    row("h_dcx", "Variação de caixa e equivalentes (DFC)", hist=dv("dcx"), hist_periods=DFH)
    row("h_chk", "Checagem: fluxo acima + aplicações − variação de caixa (DFC)", hist_periods=DFH,
        hist=lambda p: f"=ROUND({HC[p]}{R['f_antes']}+{HC[p]}{R['f_aporte']}+{HC[p]}{R['h_aplic']}-{HC[p]}{R['h_dcx']},0)")
    row("h_icsd", "ICSD histórico: (FCFF + receitas financeiras) / (juros pagos + amortizações)", "x", fmt=MULT, hist_periods=DFH,
        hist=lambda p: (f"=IFERROR(({HC[p]}{R['fcff']}+{HC[p]}{R['f_recfin']})/-({HC[p]}{R['f_jur']}+{HC[p]}{R['f_amort']}),\"n.a.\")"),
        note="Mesma definição da seção 7. 2023: amortização do empréstimo-ponte distorce o índice.")
    gap()

    # =========================================================================================== 8. BP
    sec("6. Balanço patrimonial")
    row("b_cx", "Caixa e aplicações (CP + LP)", hist=lambda p: f"={HC[p]}{R['cx']}", proj=lambda y, c, p: f"={c}{R['cx']}", hist_periods=BAL)
    row("b_ar", "Contas a receber (CP + LP)", hist=lambda p: f"={HC[p]}{R['ar']}", proj=lambda y, c, p: f"={c}{R['ar']}", hist_periods=BAL)
    row("b_trib", "Tributos a recuperar (CP + LP)", hist=lambda p: f"={f(STOCK[p], bp['trib_cp'])}+N({f(STOCK[p], bp['trib_lp'])})",
        proj=lambda y, c, p: f"={p}{R['b_trib']}", hist_periods=BAL)
    row("b_dta", "IR/CS diferido líquido", hist=lambda p: f"=N({f(STOCK[p], bp['dta'])})-N({f(STOCK[p], bp['dtl'])})",
        proj=lambda y, c, p: f"={p}{R['b_dta']}+{c}{R['ir_d']}", hist_periods=BAL)
    row("b_int", "Intangível + ativo de contrato", hist=lambda p: f"={HC[p]}{R['intang']}", proj=lambda y, c, p: f"={c}{R['intang']}", hist_periods=BAL)
    row("b_imob", "Imobilizado", hist=lambda p: f"={HC[p]}{R['imob']}", proj=lambda y, c, p: f"={c}{R['imob']}", hist_periods=BAL)
    row("b_oat", "Outros ativos", hist=lambda p: (f"={f(STOCK[p], bp['at'])}-N({f(STOCK[p], bp['dtl'])})-SUM({HC[p]}{R['b_cx']}:{HC[p]}{R['b_imob']})"),
        proj=lambda y, c, p: f"={p}{R['b_oat']}", hist_periods=BAL)
    row("b_at", "Ativo total", hist=lambda p: f"=SUM({HC[p]}{R['b_cx']}:{HC[p]}{R['b_oat']})",
        proj=lambda y, c, p: f"=SUM({c}{R['b_cx']}:{c}{R['b_oat']})", hist_periods=BAL, bold=True, top=True)
    row("b_forn", "Fornecedores (CP + LP)", hist=lambda p: f"={HC[p]}{R['forn']}", proj=lambda y, c, p: f"={c}{R['forn']}", hist_periods=BAL)
    row("b_div", "Empréstimos, financiamentos e debêntures", hist=lambda p: f"={HC[p]}{R['d_fim']}", proj=lambda y, c, p: f"={c}{R['d_fim']}",
        hist_periods=BAL)
    row("b_opa", "Outros passivos", hist=lambda p: (f"={f(STOCK[p], bp['pt'])}-{f(STOCK[p], bp['pl'])}-N({f(STOCK[p], bp['dtl'])})"
                                                   f"-{HC[p]}{R['b_forn']}-{HC[p]}{R['b_div']}"),
        proj=lambda y, c, p: f"={p}{R['b_opa']}", hist_periods=BAL)
    row("b_pl", "Patrimônio líquido", hist=st(bp["pl"]),
        proj=lambda y, c, p: f"={p}{R['b_pl']}+{c}{R['ll']}+{c}{R['f_aporte']}+{c}{R['f_fund']}+{c}{R['f_div']}", hist_periods=BAL)
    row("b_pt", "Passivo total + PL", hist=lambda p: f"=SUM({HC[p]}{R['b_forn']}:{HC[p]}{R['b_pl']})",
        proj=lambda y, c, p: f"=SUM({c}{R['b_forn']}:{c}{R['b_pl']})", hist_periods=BAL, bold=True, top=True)
    row("b_chk", "Checagem (ativo − passivo)", hist=lambda p: f"=ROUND({HC[p]}{R['b_at']}-{HC[p]}{R['b_pt']},0)",
        proj=lambda y, c, p: f"=ROUND({c}{R['b_at']}-{c}{R['b_pt']},0)", hist_periods=BAL)
    gap()

    # =========================================================================================== 9. indicadores
    sec("7. Indicadores de crédito")
    row("dl", "Dívida líquida", hist=lambda p: f"={HC[p]}{R['d_fim']}-{HC[p]}{R['cx']}", proj=lambda y, c, p: f"={c}{R['d_fim']}-{c}{R['cx']}",
        hist_periods=BAL, bold=True)
    row("dl_e", "Dívida líquida / EBITDA ex-margem", "x",
        hist=lambda p: f"={HC[p]}{R['dl']}/{HC[p]}{R['ebitda_x']}" if p != "9M26" else f"={HC[p]}{R['dl']}/({HC[p]}{R['ebitda_x']}*4/3)",
        proj=lambda y, c, p: f"={c}{R['dl']}/{c}{R['ebitda_x']}", fmt=MULT, hist_periods=BAL, note="9M26: EBITDA anualizado.")
    row("icsd", "ICSD: (FCFF + receitas financeiras) / (juros pagos + amortizações)", "x",
        proj=lambda y, c, p: f"=IFERROR(({c}{R['fcff']}+{c}{R['f_recfin']})/({c}{R['d_pag']}+{c}{R['d_amort']}),\"n.a.\")", fmt=MULT)
    row("jur_cov", "EBITDA ex-margem / juros pagos", "x", proj=lambda y, c, p: f"=IFERROR({c}{R['ebitda_x']}/{c}{R['d_pag']},\"n.a.\")", fmt=MULT)
    row("fcff_div", "FCFF / dívida bruta", "%", proj=lambda y, c, p: f"=IFERROR({c}{R['fcff']}/{c}{R['d_fim']},\"n.a.\")", fmt=PCT)
    row("fund_acc", "Necessidade de funding acumulada", proj=lambda y, c, p: (f"={c}{R['f_fund']}" if y == 2026 else f"={p}{R['fund_acc']}+{c}{R['f_fund']}"))

    # ------------------------------------------------------------------------------------------- escrita
    ws["B1"] = f"Águas do Rio {name[-1]} SPE S.A. | Modelo de três demonstrações e FCFF"
    ws["B1"].font = FTITLE
    ws["B2"] = "R$ mil, exceto quando indicado. Amarelo = premissa; azul = número das notas explicativas/release; verde = vínculo com outra aba."
    ws["B2"].font = FNOTE
    # Cada cronograma (IR, capex, dívida) fica logo abaixo dos parâmetros do item no bloco de premissas.
    it = S.items

    def _cut(title):
        a = next(k for k, x in enumerate(it) if x[0] == "sub2" and x[2]["title"] == title)
        b = next(k for k in range(a + 1, len(it)) if it[k][0] in ("sub2", "sec"))
        blk = it[a:b]
        del it[a:b]
        while blk and blk[-1][0] == "gap":
            blk.pop()
        return blk

    for title, after in (("Cronograma de IR/CS e prejuízo fiscal", "lim"), ("Cronograma de capex e intangível", "j_arr"),
                         ("Cronograma da dívida", "cx_min")):
        blk = _cut(title)
        k = next(i for i, x in enumerate(it) if x[1] == after)
        it[k + 1:k + 1] = blk
    # Premissas de custos e despesas em seção própria (2), antes do operacional; a DRE puxa o resultado.
    a = next(k for k, x in enumerate(it) if x[0] == "sub" and x[2]["title"] == "Compra de água CEDAE")
    b = next(k for k, x in enumerate(it) if x[0] == "sub" and x[2]["title"] == "Capital de giro")
    blk = it[a:b]
    del it[a:b]
    while blk and blk[-1][0] == "gap":
        blk.pop()
    op = next(k for k, x in enumerate(it) if x[0] == "sec" and x[2]["title"] == "3. Operacional")
    it[op:op] = [("sec", None, {"title": "2. Premissas de custos e despesas"})] + blk + [("gap", None, {})]
    hdr = 4
    ws.cell(hdr, 2, "R$ mil").font = FB
    ws.cell(hdr, 3, "Unidade").font = FB
    ws.cell(hdr, 4, "Base").font = FB
    for p in HP:
        style(ws[f"{HC[p]}{hdr}"], FB, align="right")
        ws[f"{HC[p]}{hdr}"] = HLAB[p]
    for y in PY:
        ws[f"{PC[y]}{hdr}"] = f"{y}E"
        style(ws[f"{PC[y]}{hdr}"], FB, align="right")
    ws[f"{NOTE_COL}{hdr}"] = "Notas"
    ws[f"{NOTE_COL}{hdr}"].font = FB
    for col in ["B", "C", "D", NOTE_COL] + list(HC.values()) + list(PC.values()):
        ws[f"{col}{hdr}"].border = Border(bottom=thin)
    S.layout(hdr + 2)
    for kind, key, kw in S.items:
        if kind == "gap":
            continue
        r = kw["_row"]
        if kind == "sec":
            for col in range(2, NOTE_IDX + 1):
                ws.cell(r, col).fill = FILL_SEC
            ws.cell(r, 2, kw["title"]).font = FSEC
            continue
        if kind == "sub":
            for col in range(2, NOTE_IDX + 1):
                ws.cell(r, col).fill = FILL_SUB
            ws.cell(r, 2, kw["title"]).font = FB
            continue
        if kind == "sub2":
            for col in range(2, NOTE_IDX + 1):
                ws.cell(r, col).fill = FILL_SUB2
            ws.cell(r, 2, kw["title"]).font = FB
            continue
        ws.cell(r, 2, kw["label"]).font = FB if kw["bold"] else F
        ws.cell(r, 3, kw["unit"]).font = FG
        rk = kw["rkind"]
        if kw["base"] is not None:
            c = ws.cell(r, 4, rs(kw["base"]))
            c.number_format = kw["fmt"]
            c.font = FBLUE if rk == "input" else F
            if rk == "input":
                c.fill = FILL_IN
        if kw["hist"]:
            for p in kw["hist_periods"]:
                v = rs(kw["hist"](p))
                if v is None:
                    continue
                c = ws[f"{HC[p]}{r}"]
                c.value = v
                c.number_format = kw["fmt"]
                raw = not isinstance(v, str) or "Fonte" in v or re.fullmatch(r"=[-+\d.,*/() ]+", v)
                if raw:  # dado histórico (fonte ou digitado): azul, fundo branco
                    c.font = Font(name=A, size=10, bold=kw["bold"], color="FF0000FF")
                else:
                    c.font = FB if kw["bold"] else F
                c.fill = FILL_KEY
        if kw["proj"]:
            for y in PY:
                c = ws[f"{PC[y]}{r}"]
                c.value = rs(kw["proj"](y, PC[y], prevc(y)))
                c.number_format = kw["fmt"]
                if rk == "input":
                    c.font, c.fill = FBLUE, FILL_IN
                elif rk == "link":
                    c.font = FGREEN
                else:
                    c.font = FB if kw["bold"] else F
        if kw["top"]:
            for col in list(HC.values()) + list(PC.values()):
                ws[f"{col}{r}"].border = TOP
        if kw["note"]:
            ws[f"{NOTE_COL}{r}"] = kw["note"]
            ws[f"{NOTE_COL}{r}"].font = FNOTE
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 62
    ws.column_dimensions["C"].width = 13
    ws.column_dimensions["D"].width = 12
    for col in list(HC.values()) + list(PC.values()):
        ws.column_dimensions[col].width = 11.5
    ws.column_dimensions["L"].width = 2
    ws.column_dimensions[SPACER].width = 2
    ws.column_dimensions[NOTE_COL].width = 90
    ws.freeze_panes = "E5"
    ws.sheet_view.showGridLines = False
    ws.cell(S.layout(hdr + 2) + 1, 2,
            "¹ 2021: início da operação em nov/21 (2 meses). Balanço histórico mostrado de 2024 em diante (antes disso há inconsistências na fonte).").font = FNOTE
    return S.R


def copy_source(wb, src_ws, name):
    ws = wb.create_sheet(name)
    for row in src_ws.iter_rows():
        for c in row:
            if c.value is not None:
                ws.cell(c.row, c.column, c.value)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["D"].width = 50
    ws.sheet_state = "visible"
    return ws


def build_macro(wb):
    ws = wb.create_sheet("Macro", 1)
    ws["B1"] = "Premissas macroeconômicas"
    ws["B1"].font = FTITLE
    ws["B2"] = "IPCA: realizado até nov/26 e curva de inflação implícita da B3 depois. CDI: premissa de trabalho."
    ws["B2"].font = FNOTE
    hdr = 4
    years = {2024: "H", 2025: "I"}
    ws.cell(hdr, 2, "% a.a.").font = FB
    for y, c in years.items():
        ws[f"{c}{hdr}"] = f"{y}A"
        style(ws[f"{c}{hdr}"], FB, align="right")
    for y in PY:
        ws[f"{PC[y]}{hdr}"] = f"{y}E"
        style(ws[f"{PC[y]}{hdr}"], FB, align="right")
    ipca = {2024: 0.0483, 2025: 0.0426}
    cdi = {2024: 0.1088, 2025: 0.1425, 2026: 0.146, 2027: 0.125, 2028: 0.110}
    # Curva B3: índice IPCA sintético (curva IAS do arquivo TaxaSwap, pregão de 14/12/2026), interpolado em 31/12.
    ias = {2026: 7734.33, 2027: 7990.34, 2028: 8657.15, 2029: 9216.61, 2030: 9791.52, 2031: 10427.29, 2032: 11132.93,
           2033: 11909.13, 2034: 12707.42, 2035: 13566.40, 2036: 14500.82, 2037: 15464.24, 2038: 16498.62, 2039: 17602.81,
           2040: 18772.74, 2041: 20029.35, 2042: 21366.33, 2043: 22782.19, 2044: 24302.89, 2045: 25902.17, 2046: 27625.43,
           2047: 29448.45, 2048: 31405.87, 2049: 33499.11, 2050: 35724.16, 2051: 38092.58, 2052: 40620.62, 2053: 43308.82,
           2054: 46174.93, 2055: 49240.21, 2056: 52519.50}
    rows = {"ipca": 5, "cdi": 6, "ias": 9, "ipca12": 12}
    ws.cell(5, 2, "IPCA").font = F
    ws.cell(6, 2, "CDI (média do ano)").font = F
    for y, c in list(years.items()) + list(PC.items()):
        cell = ws[f"{c}5"]
        if y in ipca:
            cell.value, cell.font, cell.fill = ipca[y], FBLUE, FILL_IN
        elif y == 2026:
            cell.value, cell.font = f"=(1+{c}10)*(1+{c}11)-1", F
        else:
            cell.value, cell.font = f"={c}9/{PC[y - 1]}9-1", F
        cell.number_format = PCT2
        cell = ws[f"{c}6"]
        cell.value, cell.number_format = cdi.get(y, 0.10), PCT2
        cell.font, cell.fill = FBLUE, FILL_IN
    ws.cell(8, 2, "Curva de inflação implícita B3 (pregão de 14/12/2026)").font = FB
    ws.cell(9, 2, "Índice IPCA sintético B3 em 31/12 (curva IAS)").font = F
    for y in PY:
        cell = ws[f"{PC[y]}9"]
        cell.value, cell.number_format, cell.font, cell.fill = ias[y], NUM1, FBLUE, FILL_IN
    m = PC[2026]
    for r, lab, val, fmt in ((10, "IPCA jan-nov/26 realizado (IBGE, via BCB SGS 433)", 0.044716, PCT2),
                             (11, "IPCA dez/26 implícito na curva B3", "=7796.2/7734.33-1", PCT2),
                             (12, "IPCA 12 meses até set/26 (BCB SGS 13522), calibra o juro real da dívida", 0.0458, PCT2)):
        ws.cell(r, 2, lab).font = F
        cell = ws[f"{m}{r}"]
        cell.value, cell.number_format, cell.font, cell.fill = val, fmt, FBLUE, FILL_IN
    ws[f"{NOTE_COL}5"] = ("2024 e 2025: IBGE (realizado). 2026: realizado jan-nov × dez implícito na curva B3. "
                "2027 em diante: inflação implícita da curva B3 (variação do índice IPCA sintético entre 31/12 de cada ano).")
    ws[f"{NOTE_COL}6"] = "Premissa (não atualizada para a curva B3: o DI futuro implica CDI de 13,5% a 14,5% a.a. no período)."
    ws[f"{NOTE_COL}9"] = ("B3, arquivo TaxaSwap (Pesquisa por pregão, TS261214), curva IAS = IPCA projetado a partir das taxas DI x IPCA (DAP) e DI x pré. "
                "Interpolação exponencial em dias úteis entre vértices.")
    ws[f"{NOTE_COL}11"] = "Índice IAS em 15/01/2027 (7.796,20) ÷ índice em 14/12/2026 (7.734,33)."
    for c in (5, 6, 9, 11):
        ws[f"{NOTE_COL}{c}"].font = FNOTE
    ws.column_dimensions["B"].width = 30
    for c in list(years.values()) + list(PC.values()):
        ws.column_dimensions[c].width = 10
    ws.column_dimensions[NOTE_COL].width = 70
    ws.sheet_view.showGridLines = False
    return rows


def build_consol(wb, R1, R4):
    ws = wb.create_sheet("Rio 1+4", 4)
    ws["B1"] = "Águas do Rio 1 + Águas do Rio 4 | consolidação simples e covenants"
    ws["B1"].font = FTITLE
    ws["B2"] = ("Soma das SPEs (sem eliminações). Covenants (FRE 2026 da Rio 1): ICSD >= 1,05x semestral, LTM, consolidado Rio Investimentos + Rio 1 + Rio 4 "
                "(comum a todas as dívidas; 1,12x em dez/25); DFL/EBITDA <= 4,5x medido na Aegea consolidada (3,78x em dez/25).")
    ws["B2"].font = FNOTE
    hdr = 4
    cols = {2025: "I", "9M26": "K"}
    for p, c in cols.items():
        ws[f"{c}{hdr}"] = HLAB[p]
        style(ws[f"{c}{hdr}"], FB, align="right")
    for y in PY:
        ws[f"{PC[y]}{hdr}"] = f"{y}E"
        style(ws[f"{PC[y]}{hdr}"], FB, align="right")
    lines = [("rol_x", "ROL ex-construção", NUM, True), ("ebitda_x", "EBITDA ex-margem de construção", NUM, True),
             ("capex", "Capex", NUM, True), ("fcff", "FCFF (pós-arrendamentos)", NUM, False), ("d_pag", "Juros pagos", NUM, False),
             ("d_amort", "Amortizações", NUM, False), ("f_fund", "Necessidade de funding", NUM, False), ("f_div", "Dividendos / devolução de capital", NUM, False),
             ("d_fim", "Dívida bruta", NUM, True), ("cx", "Caixa e aplicações", NUM, True)]
    r = hdr + 2
    pos = {}
    for key, lab, fmt, hist in lines:
        ws.cell(r, 2, lab).font = F
        if hist:
            for p, c in cols.items():
                if key in ("d_fim", "cx") or p == 2025 or key in ("rol_x", "ebitda_x", "capex"):
                    ws[f"{c}{r}"] = f"='Rio 1'!{c}{R1[key]}+'Rio 4'!{c}{R4[key]}"
                    ws[f"{c}{r}"].number_format = fmt
                    ws[f"{c}{r}"].fill = FILL_KEY
        for y in PY:
            c = PC[y]
            ws[f"{c}{r}"] = f"='Rio 1'!{c}{R1[key]}+'Rio 4'!{c}{R4[key]}"
            ws[f"{c}{r}"].number_format = fmt
        pos[key] = r
        r += 1
    ws.cell(r, 2, "Dívida líquida").font = FB
    for c in list(cols.values()) + list(PC.values()):
        ws[f"{c}{r}"] = f"={c}{pos['d_fim']}-{c}{pos['cx']}"
        ws[f"{c}{r}"].number_format = NUM
        ws[f"{c}{r}"].font = FB
    pos["dl"] = r
    r += 1
    ws.cell(r, 2, "Dívida líquida / EBITDA ex-margem").font = FB
    for c in list(cols.values()) + list(PC.values()):
        mult = "*4/3" if c == "K" else ""
        ws[f"{c}{r}"] = f"={c}{pos['dl']}/({c}{pos['ebitda_x']}{mult})"
        ws[f"{c}{r}"].number_format = MULT
        ws[f"{c}{r}"].font = FB
    pos["lev"] = r
    r += 1
    ws.cell(r, 2, "Referência DFL/EBITDA 4,5x (covenant medido na Aegea consolidada)").font = F
    ws["D" + str(r)] = 4.5
    ws["D" + str(r)].number_format = MULT
    ws["D" + str(r)].font, ws["D" + str(r)].fill = FBLUE, FILL_IN
    for c in list(cols.values()) + list(PC.values()):
        ws[f"{c}{r}"] = f'=IF({c}{pos["lev"]}<=$D${r},"ok","acima")'
        ws[f"{c}{r}"].alignment = Alignment(horizontal="right")
    r += 1
    ws.cell(r, 2, "ICSD consolidado").font = F
    for y in PY:
        c = PC[y]
        ws[f"{c}{r}"] = f"=IFERROR(('Rio 1'!{c}{R1['fcff']}+'Rio 4'!{c}{R4['fcff']}+'Rio 1'!{c}{R1['f_recfin']}+'Rio 4'!{c}{R4['f_recfin']})/({c}{pos['d_pag']}+{c}{pos['d_amort']}),\"n.a.\")"
        ws[f"{c}{r}"].number_format = MULT
    icsd_r = r
    r += 1
    ws.cell(r, 2, "Covenant ICSD (mínimo)").font = F
    ws["D" + str(r)] = 1.05
    ws["D" + str(r)].number_format = MULT
    ws["D" + str(r)].font, ws["D" + str(r)].fill = FBLUE, FILL_IN
    for y in PY:
        c = PC[y]
        ws[f"{c}{r}"] = f'=IF(ISNUMBER({c}{icsd_r}),IF({c}{icsd_r}>=$D${r},"ok","abaixo"),"n.a.")'
        ws[f"{c}{r}"].alignment = Alignment(horizontal="right")
    r += 2
    ws.cell(r, 2, "A definição de EBITDA e de dívida financeira líquida do covenant está na escritura (pode diferir da usada aqui). "
                  "ICSD do covenant: consolidado Rio Investimentos + Rio 1 + Rio 4, LTM semestral; cura por depósito na Conta Complementação ICSD "
                  "(aporte da Aegea ou recursos da holding). Abaixo de 1,05x = descumprimento sem cura.").font = FNOTE
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["D"].width = 9
    for c in list(cols.values()) + list(PC.values()):
        ws.column_dimensions[c].width = 11.5
    for c in "EFGHJL":
        ws.column_dimensions[c].width = 2
    ws.freeze_panes = "E5"
    ws.sheet_view.showGridLines = False


# ----------------------------------------------------------------------------------------------- plano do Estado × modelo
PLAN_YEARS = list(range(2022, 2057))  # ano 1 do plano = 2022 (operação desde nov/21); ano 35 = 2056


def ycol(y):
    return HC[y] if y in HC else PC[y]


def build_plano(wb, R, macro):
    """Comparação com o Plano de Negócios Referencial (estudo do Estado, R$ de dez/2018). Só referência."""
    ws = wb.create_sheet("Plano x Modelo", 5)
    ws["B2"] = ("Plano de Negócios Referencial da licitação (Estado do RJ/BNDES, base CEDAE 2018, R$ mil de dez/2018) × realizado "
                "(2022-25) e modelo (2026-56). Só referência: o plano é estudo do Estado, não premissa. Ano 1 do plano = 2022.")
    ws["B2"].font = FNOTE
    cols = [ycol(y) for y in PLAN_YEARS]
    first_r, last_r = HC[2022], PC[2056]
    note = {}
    r = 6
    rows = {}

    def sec(text):
        nonlocal r
        for col in range(2, LAST_IDX + 1):
            ws.cell(r, col).fill = FILL_SEC
        ws.cell(r, 2, text).font = FSEC
        r += 1

    def sub(text):
        nonlocal r
        for col in range(2, LAST_IDX + 1):
            ws.cell(r, col).fill = FILL_SUB
        ws.cell(r, 2, text).font = FB
        r += 1

    def line(key, label, unit, fn, fmt=NUM, total=None, font=F, bold=False, txt=None):
        nonlocal r
        ws.cell(r, 2, label).font = FB if bold else F
        c = ws.cell(r, 3, unit)
        c.font = FG
        for y in PLAN_YEARS:
            v = fn(y, ycol(y))
            if v is None:
                continue
            cell = ws[f"{ycol(y)}{r}"]
            cell.value = v
            cell.number_format = fmt
            if font is FBLUE:
                cell.font = FBLUE
            else:
                cell.font = FB if bold and font is F else font
        if total is not None:
            cell = ws[f"D{r}"]
            cell.value = total(r) if callable(total) else total
            cell.number_format = fmt
            cell.font = FB
        if txt:
            note[r] = txt
        rows[key] = r
        r += 1
        return r - 1

    tot_sum = lambda rr: f"=SUM({first_r}{rr}:{last_r}{rr})"
    ws["D4"] = "Total 2022-56"
    ws["D4"].font = FB

    sec("Deflator: R$ de dez/2018 (plano) → R$ correntes")
    ws.cell(r, 2, "Índice IPCA em dez/2021 (dez/2018 = 1): IPCA 2019 × 2020 × 2021").font = F
    ws.cell(r, 3, "índice").font = FG
    ws[f"D{r}"] = "=(1+4.31%)*(1+4.52%)*(1+10.06%)"
    ws[f"D{r}"].font, ws[f"D{r}"].fill, ws[f"D{r}"].number_format = FBLUE, FILL_IN, NUM4
    base = r
    note[r] = "IBGE: IPCA de 2019 (4,31%), 2020 (4,52%) e 2021 (10,06%)."
    r += 1
    ipca_hist = {2022: 0.0579, 2023: 0.0462}
    line("ipca", "IPCA", "% a.a.",
         lambda y, c: ipca_hist[y] if y in ipca_hist else f"=Macro!{c}{macro['ipca']}",
         fmt=PCT2, txt="2022-23: IBGE. 2024 em diante: aba Macro (realizado e curva B3).")
    for y in ipca_hist:
        cell = ws[f"{ycol(y)}{rows['ipca']}"]
        cell.font = FBLUE
    for y in PLAN_YEARS:
        if y not in ipca_hist:
            ws[f"{ycol(y)}{rows['ipca']}"].font = FGREEN
    line("idx", "Índice IPCA no fim do ano (dez/2018 = 1)", "índice",
         lambda y, c: f"=$D${base}*(1+{c}{rows['ipca']})" if y == 2022 else f"={ycol(y - 1)}{r}*(1+{c}{rows['ipca']})",
         fmt=NUM4, txt="Converte o plano (R$ de dez/2018) em R$ correntes. Fluxos do ano usam o índice de dezembro (leve superestimação).")
    idx = rows["idx"]
    r += 1

    for name in ("Rio 1", "Rio 4"):
        P, Rs = PLANO[name], R[name]
        k = "1" if name == "Rio 1" else "4"
        sh = f"'{name}'!"
        sec(f"Águas do {name} × Plano de Negócios Referencial do Bloco {P['bloco']}")
        sub("Plano do Estado (R$ mil de dez/2018; economias ativas)")
        line(f"pea{k}", "Economias de água", "economias", lambda y, c: P["eco_a"][y - 2022], font=FBLUE,
             txt="Anexo 4.1 do plano (linha Total).")
        line(f"pee{k}", "Economias de esgoto", "economias", lambda y, c: P["eco_e"][y - 2022], font=FBLUE, txt="Anexo 4.2.")
        line(f"pra{k}", "Receita de água", "R$ mil 2018", lambda y, c: P["rec_a"][y - 2022], font=FBLUE, total=tot_sum,
             txt="Anexo 4.3 (receita considerando a inadimplência projetada no anexo 4.5).")
        line(f"pre{k}", "Receita de esgoto", "R$ mil 2018", lambda y, c: P["rec_e"][y - 2022], font=FBLUE, total=tot_sum,
             txt="Anexo 4.4.")
        line(f"prt{k}", "Receita de água e esgoto", "R$ mil 2018",
             lambda y, c: f"={c}{rows['pra' + k]}+{c}{rows['pre' + k]}", total=tot_sum, bold=True,
             txt=f"Tabela 6 do plano: R$ {P['receita'] / 1e6:,.1f} bi em 35 anos (confere com a soma dos anexos).".replace(",", "X").replace(".", ",").replace("X", "."))
        line(f"pcx{k}", "Investimentos", "R$ mil 2018", lambda y, c: P["capex"][y - 2022], font=FBLUE, total=tot_sum, bold=True,
             txt=f"Quadro de investimentos (linha Total). Tabela 6: R$ {P['invest'] / 1e6:,.2f} bi (inclui itens fora do quadro anual).".replace(",", "X").replace(".", ",").replace("X", "."))
        sub("Plano em R$ correntes (× índice IPCA)")
        line(f"prn{k}", "Receita de água e esgoto (plano)", "R$ mil",
             lambda y, c: f"={c}{rows['prt' + k]}*{c}${idx}", total=tot_sum)
        line(f"pcn{k}", "Investimentos (plano)", "R$ mil", lambda y, c: f"={c}{rows['pcx' + k]}*{c}${idx}", total=tot_sum)
        sub("Realizado (2022-25) e modelo (2026-56)")
        line(f"mea{k}", "Economias faturadas de água", "economias", lambda y, c: f"={sh}{c}{Rs['eco_a']}", font=FGREEN,
             txt="2022-23 antes da reapresentação (DFP 2025: receita de inadimplentes > 6 meses e de cadastro incompleto passou a ser "
                 "reconhecida no pagamento; economias e volume revistos a partir de 2024).")
        line(f"mee{k}", "Economias faturadas de esgoto", "economias", lambda y, c: f"={sh}{c}{Rs['eco_e']}", font=FGREEN)
        line(f"mrt{k}", "Receita de água e esgoto", "R$ mil",
             lambda y, c: f"={sh}{c}{Rs['rec_a']}+{sh}{c}{Rs['rec_e']}", font=FGREEN, total=tot_sum,
             txt="Receita bruta de serviços de água e esgoto (sem outros serviços indiretos), antes de PECLD.")
        line(f"mcx{k}", "Capex", "R$ mil", lambda y, c: f"={sh}{c}{Rs['capex']}", font=FGREEN, total=tot_sum)
        line(f"meb{k}", "EBITDA ex-margem de construção", "R$ mil", lambda y, c: f"={sh}{c}{Rs['ebitda_x']}", font=FGREEN,
             total=tot_sum)
        line(f"mpd{k}", "Índice de perdas na distribuição", "%", lambda y, c: f"={sh}{c}{Rs['perdas']}", fmt=PCT, font=FGREEN,
             txt="Plano: perdas iniciais de ~35% no município do Rio (25-71% nos demais), caindo linearmente para 25% em 10 anos. "
                 "Medido pela concessionária (IN049): 65-70% em 2021-22.")
        sub("Realizado e modelo ÷ plano")
        line(f"xea{k}", "Economias de água", "%", lambda y, c: f"={c}{rows['mea' + k]}/{c}{rows['pea' + k]}", fmt=PCT)
        line(f"xee{k}", "Economias de esgoto", "%", lambda y, c: f"={c}{rows['mee' + k]}/{c}{rows['pee' + k]}", fmt=PCT,
             txt="Critérios podem diferir (plano: economias atendidas por esgoto; Aegea: economias faturadas de esgoto).")
        line(f"xrt{k}", "Receita de água e esgoto", "%", lambda y, c: f"={c}{rows['mrt' + k]}/{c}{rows['prn' + k]}", fmt=PCT,
             total=lambda rr: f"=D{rows['mrt' + k]}/D{rows['prn' + k]}", bold=True)
        line(f"xcx{k}", "Capex", "%", lambda y, c: f"={c}{rows['mcx' + k]}/{c}{rows['pcn' + k]}", fmt=PCT,
             total=lambda rr: f"=D{rows['mcx' + k]}/D{rows['pcn' + k]}", bold=True)
        line(f"acp{k}", "Capex acumulado desde 2022: plano", "R$ mil",
             lambda y, c: f"={c}{rows['pcn' + k]}" if y == 2022 else f"={ycol(y - 1)}{r}+{c}{rows['pcn' + k]}")
        line(f"acm{k}", "Capex acumulado desde 2022: realizado e modelo", "R$ mil",
             lambda y, c: f"={c}{rows['mcx' + k]}" if y == 2022 else f"={ycol(y - 1)}{r}+{c}{rows['mcx' + k]}")
        line(f"xac{k}", "Capex acumulado: modelo ÷ plano", "%", lambda y, c: f"={c}{rows['acm' + k]}/{c}{rows['acp' + k]}", fmt=PCT,
             bold=True)
        sub("Totais da concessão em R$ de dez/2018 (plano: tabela 6; modelo: deflacionado pelo índice IPCA)")
        line(f"rrt{k}", "Receita de água e esgoto do modelo", "R$ mil 2018",
             lambda y, c: f"={c}{rows['mrt' + k]}/{c}${idx}", total=tot_sum)
        line(f"rcx{k}", "Capex do modelo", "R$ mil 2018", lambda y, c: f"={c}{rows['mcx' + k]}/{c}${idx}", total=tot_sum)
        line(f"reb{k}", "EBITDA ex-margem do modelo", "R$ mil 2018", lambda y, c: f"={c}{rows['meb' + k]}/{c}${idx}", total=tot_sum)
        line(f"peb{k}", "EBITDA do plano (tabela 6, 35 anos)", "R$ mil 2018", lambda y, c: None, total=P["ebitda"],
             txt="O plano só publica o EBITDA total dos 35 anos.")
        ws[f"D{rows['peb' + k]}"].font, ws[f"D{rows['peb' + k]}"].fill = FBLUE, FILL_IN
        line(f"pmg{k}", "Margem EBITDA / receita de água e esgoto: plano", "%", lambda y, c: None,
             total=lambda rr: f"=D{rows['peb' + k]}/D{rows['prt' + k]}", fmt=PCT)
        line(f"mmg{k}", "Margem EBITDA / receita de água e esgoto: realizado e modelo", "%", lambda y, c: None,
             total=lambda rr: f"=D{rows['reb' + k]}/D{rows['rrt' + k]}", fmt=PCT,
             txt="Modelo: EBITDA ex-margem de construção, inclui outros serviços e é líquido de tributos sobre a receita e de PECLD.")
        line(f"xrr{k}", "Modelo ÷ plano: receita", "%", lambda y, c: None,
             total=lambda rr: f"=D{rows['rrt' + k]}/D{rows['prt' + k]}", fmt=PCT, bold=True)
        line(f"xrc{k}", "Modelo ÷ plano: capex", "%", lambda y, c: None,
             total=lambda rr: f"=D{rows['rcx' + k]}/D{rows['pcx' + k]}", fmt=PCT, bold=True)
        line(f"xre{k}", "Modelo ÷ plano: EBITDA", "%", lambda y, c: None,
             total=lambda rr: f"=D{rows['reb' + k]}/D{rows['peb' + k]}", fmt=PCT, bold=True)
        r += 1

    ws.cell(r, 2, "Leitura: o plano partia da base cadastral da CEDAE (perdas e inadimplência subestimadas). "
                  "Ver cases/aguas_do_rio/notas/plano_referencial_vs_realizado.md.").font = FNOTE
    for rr, t in note.items():
        ws[f"{NOTE_COL}{rr}"] = t
        ws[f"{NOTE_COL}{rr}"].font = FNOTE
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 58
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 13
    for c in cols:
        ws.column_dimensions[c].width = 11.5
    for c in ("E", "J", "K", "L", SPACER):
        ws.column_dimensions[c].width = 2
    ws.column_dimensions[NOTE_COL].width = 90
    ws.freeze_panes = "E5"
    ws.sheet_view.showGridLines = False
    return rows


# ----------------------------------------------------------------------------------------------- XP × modelo × edital
def build_xp(wb, R, prow):
    """Início de cobertura da XP (31/07/2026), cenários base e stress, × modelo e Plano Referencial. Só referência."""
    ws = wb.create_sheet("XP x Modelo", 6)
    ws["B2"] = ("XP Credit Research, início de cobertura de 31/07/2026 (Rio 1 + Rio 4, R$ milhões) × modelo Vision (abas Rio 1 e Rio 4, "
                "R$ mil ÷ 1.000) × Plano de Negócios Referencial do edital (aba Plano x Modelo, R$ correntes). Só referência.")
    ws["B2"].font = FNOTE
    R1, R4 = R["Rio 1"], R["Rio 4"]
    cols = [ycol(y) for y in XP_YEARS]
    proj = [y for y in XP_YEARS if y >= 2026]
    t0, t1 = PC[2026], PC[2033]
    note, rows = {}, {}
    r = 6

    def band(text, fill, font):
        nonlocal r
        for col in range(2, CI(t1) + 1):
            ws.cell(r, col).fill = fill
        ws.cell(r, 2, text).font = font
        r += 1

    def line(key, label, unit, fn, fmt=NUM1, font=F, bold=False, total=False, txt=None, years=XP_YEARS):
        nonlocal r
        ws.cell(r, 2, label).font = FB if bold else F
        ws.cell(r, 3, unit).font = FG
        for y in years:
            v = fn(y, ycol(y))
            if v is None:
                continue
            c = ws[f"{ycol(y)}{r}"]
            c.value = v
            c.number_format = fmt
            c.font = font if font is not F else (FB if bold else F)
        if total:
            ws[f"D{r}"] = f"=SUM({t0}{r}:{t1}{r})"
            ws[f"D{r}"].number_format = fmt
            ws[f"D{r}"].font = FB
        if txt:
            note[r] = txt
        rows[key] = r
        r += 1

    def xp(d, k, fmt=NUM, **kw):
        return dict(fn=lambda y, c: d[k][XP_YEARS.index(y)], fmt=fmt, font=FBLUE, **kw)

    def mdl(key):
        return lambda y, c: f"=('Rio 1'!{c}{R1[key]}+'Rio 4'!{c}{R4[key]})/1000"

    def pl(k1, k4, scale=1000):
        return lambda y, c: f"=('Plano x Modelo'!{c}{prow[k1]}+'Plano x Modelo'!{c}{prow[k4]})/{scale}"

    ws["D4"] = "Total 2026-33"
    ws["D4"].font = FB
    band("XP: cenário base (metas de universalização cumpridas no prazo e no orçamento)", FILL_SEC, FSEC)
    line("xa", "Economias ativas de água", "mil", **xp(XP_BASE, "eco_a"),
         txt="2031-33: 3,815 mi, igual ao Plano Referencial do edital em 2031. 2025 já na base reapresentada (adimplentes e com cadastro).")
    line("xe", "Economias ativas de esgoto", "mil", **xp(XP_BASE, "eco_e"))
    line("xr", "Receita líquida", "R$ mm", **xp(XP_BASE, "rol"), total=True,
         txt="Como publicada pela XP: 2022-25 incluem a receita de construção; 2026-33 não.")
    line("xrx", "ROL ex-construção (base comparável)", "R$ mm",
         lambda y, c: (f"={c}{rows['xr']}-('Rio 1'!{c}{R1['rec_c']}+'Rio 4'!{c}{R4['rec_c']})/1000" if y <= 2025 else f"={c}{rows['xr']}"),
         fmt=NUM, total=True,
         txt="2022-25: receita da XP menos a receita de construção das DFs (2022, 2023 e 2025 batem exatamente com a ROL total das DFs; "
             "2024 parece pré-reapresentação). 2026-33: a projeção da XP já vem sem receita de construção (2026E de R$ 6,6 bi não cabe "
             "com capex de R$ 1,8 bi embutido e margem salta de 23% para 45%).")
    line("xb", "EBITDA ajustado", "R$ mm", **xp(XP_BASE, "ebitda"), bold=True, total=True,
         txt="2025 = EBITDA ex-margem de construção do modelo (mesma base).")
    line("xm", "Margem EBITDA ajustada (sobre a receita publicada)", "%", lambda y, c: f"={c}{rows['xb']}/{c}{rows['xr']}", fmt=PCT)
    line("xmx", "Margem EBITDA / ROL ex-construção (comparável)", "%", lambda y, c: f"={c}{rows['xb']}/{c}{rows['xrx']}", fmt=PCT, bold=True)
    line("xj", "Juros pagos", "R$ mm", **xp(XP_BASE, "juros"), total=True)
    line("xo", "Fluxo de caixa operacional (CFO)", "R$ mm", **xp(XP_BASE, "cfo"), total=True)
    line("xc", "Capex (imobilizado e intangível)", "R$ mm", **xp(XP_BASE, "capex"), bold=True, total=True,
         txt="2024 inclui a última parcela da outorga (R$ 3,8 bi).")
    line("xf", "Fluxo de caixa livre (pré-captações)", "R$ mm", **xp(XP_BASE, "fcl"), total=True)
    line("xd", "Dívida líquida", "R$ mm", **xp(XP_BASE, "dl"), bold=True, txt="Gráficos 22 e 31 (Rio 1 + Rio 4).")
    line("xl", "Dívida líquida / EBITDA", "x", **xp(XP_BASE, "lev", fmt=MULT), bold=True)
    line("xi", "ICSD pré-aporte", "x", **xp(XP_BASE, "icsd", fmt=MULT),
         txt="Definição da XP: 1,4x em 2025 (FRE da Rio 1: 1,12x em dez/25).")
    line("xp", "Aportes dos acionistas", "R$ mm", **xp(XP_BASE, "aporte"), total=True)
    r += 1
    band("XP: cenário stress (sem desconto da CEDAE e custo da água em IPCA + 2%; capex +40%; meta de perdas de 33%)", FILL_SEC, FSEC)
    line("sb", "EBITDA ajustado", "R$ mm", **xp(XP_STRESS, "ebitda"), bold=True, total=True,
         txt="Economias, volume e receita idênticos aos do cenário base.")
    line("sm", "Margem EBITDA / ROL ex-construção (comparável)", "%", lambda y, c: f"={c}{rows['sb']}/{c}{rows['xrx']}", fmt=PCT)
    line("sc", "Capex (imobilizado e intangível)", "R$ mm", **xp(XP_STRESS, "capex"), total=True)
    line("sf", "Fluxo de caixa livre (pré-captações)", "R$ mm", **xp(XP_STRESS, "fcl"), total=True)
    line("sd", "Dívida líquida", "R$ mm", **xp(XP_STRESS, "dl"), txt="Gráfico 37.")
    line("sl", "Dívida líquida / EBITDA", "x", **xp(XP_STRESS, "lev", fmt=MULT), bold=True)
    line("si", "ICSD pré-aporte", "x", **xp(XP_STRESS, "icsd", fmt=MULT))
    line("sp", "Aportes dos acionistas", "R$ mm", **xp(XP_STRESS, "aporte"), total=True)
    r += 1
    band("Modelo Vision (Rio 1 + Rio 4)", FILL_SEC, FSEC)
    line("ma", "Economias faturadas de água", "mil", mdl("eco_a"), fmt=NUM, font=FGREEN)
    line("me", "Economias faturadas de esgoto", "mil", mdl("eco_e"), fmt=NUM, font=FGREEN)
    line("mrt", "ROL total (com receita de construção, ICPC 01)", "R$ mm", mdl("rol"), fmt=NUM, font=FGREEN, total=True,
         txt="Base das DFs e do histórico da XP. Receita de construção = capex ÷ (1 − margem de construção de ~2%).")
    line("mrc", "Receita de construção (ICPC 01)", "R$ mm", mdl("rec_c"), fmt=NUM, font=FGREEN, total=True)
    line("mr", "ROL ex-construção", "R$ mm", mdl("rol_x"), fmt=NUM, font=FGREEN, bold=True, total=True)
    line("mw", "Receita bruta de água e esgoto (base do edital)", "R$ mm",
         lambda y, c: f"=('Rio 1'!{c}{R1['rec_a']}+'Rio 1'!{c}{R1['rec_e']}+'Rio 4'!{c}{R4['rec_a']}+'Rio 4'!{c}{R4['rec_e']})/1000",
         fmt=NUM, font=FGREEN, total=True, txt="Serviços de água e esgoto antes de deduções, PECLD e receita de construção: mesma base do Plano Referencial.")
    line("mb", "EBITDA ex-margem de construção", "R$ mm", mdl("ebitda_x"), fmt=NUM, font=FGREEN, bold=True, total=True)
    line("mmt", "Margem EBITDA / ROL total (com construção)", "%", lambda y, c: f"={c}{rows['mb']}/{c}{rows['mrt']}", fmt=PCT)
    line("mm", "Margem EBITDA ex-margem / ROL ex-construção", "%", lambda y, c: f"={c}{rows['mb']}/{c}{rows['mr']}", fmt=PCT, bold=True)
    line("mc", "Capex", "R$ mm", mdl("capex"), fmt=NUM, font=FGREEN, bold=True, total=True)
    line("mj", "Juros pagos", "R$ mm", lambda y, c: f"=-('Rio 1'!{c}{R1['d_pag']}+'Rio 4'!{c}{R4['d_pag']})/1000", fmt=NUM,
         font=FGREEN, total=True, years=proj)
    line("md", "Dívida líquida", "R$ mm",
         lambda y, c: f"=('Rio 1'!{c}{R1['d_fim']}+'Rio 4'!{c}{R4['d_fim']}-'Rio 1'!{c}{R1['cx']}-'Rio 4'!{c}{R4['cx']})/1000",
         fmt=NUM, font=FGREEN, bold=True, years=[2025] + proj)
    line("ml", "Dívida líquida / EBITDA ex-margem", "x", lambda y, c: f"={c}{rows['md']}/{c}{rows['mb']}", fmt=MULT, bold=True,
         years=[2025] + proj)
    line("mi", "ICSD (definição do modelo)", "x",
         lambda y, c: (f"=('Rio 1'!{c}{R1['fcff']}+'Rio 4'!{c}{R4['fcff']}+'Rio 1'!{c}{R1['f_recfin']}+'Rio 4'!{c}{R4['f_recfin']})"
                       f"/('Rio 1'!{c}{R1['d_pag']}+'Rio 4'!{c}{R4['d_pag']}+'Rio 1'!{c}{R1['d_amort']}+'Rio 4'!{c}{R4['d_amort']})"),
         fmt=MULT, font=FGREEN, years=proj, txt="(FCFF + receitas financeiras) ÷ (juros pagos + amortizações). A escritura deve usar outra definição.")
    line("mf", "Necessidade de funding (aportes ou dívida nova)", "R$ mm", mdl("f_fund"), fmt=NUM, font=FGREEN, total=True, years=proj)
    r += 1
    band("Plano de Negócios Referencial do edital (Blocos 1 + 4, R$ correntes)", FILL_SEC, FSEC)
    line("pa", "Economias de água", "mil", pl("pea1", "pea4"), fmt=NUM, font=FGREEN)
    line("pe", "Economias de esgoto", "mil", pl("pee1", "pee4"), fmt=NUM, font=FGREEN)
    line("pr", "Receita de água e esgoto", "R$ mm", pl("prn1", "prn4"), fmt=NUM, font=FGREEN, total=True,
         txt="O plano não traz EBITDA anual. Margem média de 35 anos: 45% (Bloco 1) e 37% (Bloco 4).")
    line("pc", "Investimentos", "R$ mm", pl("pcn1", "pcn4"), fmt=NUM, font=FGREEN, total=True)
    r += 1
    band("Comparações", FILL_SEC, FSEC)
    line("c0", "ROL ex-construção: modelo ÷ XP base", "%", lambda y, c: f"=IFERROR({c}{rows['mr']}/{c}{rows['xrx']},\"\")", fmt=PCT, bold=True)
    line("c0e", "Receita de água e esgoto: modelo ÷ edital", "%", lambda y, c: f"=IFERROR({c}{rows['mw']}/{c}{rows['pr']},\"\")", fmt=PCT, bold=True)
    line("c0x", "Receita: XP (ROL ex-construção) ÷ edital (receita bruta)", "%",
         lambda y, c: f"=IFERROR({c}{rows['xrx']}/{c}{rows['pr']},\"\")", fmt=PCT,
         txt="Bases diferentes (líquida × bruta): a razão comparável XP ÷ edital fica ~10 p.p. acima do mostrado.")
    line("c1", "EBITDA: modelo ÷ XP base", "%", lambda y, c: f"=IFERROR({c}{rows['mb']}/{c}{rows['xb']},\"\")", fmt=PCT, bold=True)
    line("c1s", "EBITDA: modelo ÷ XP stress", "%", lambda y, c: f"=IFERROR({c}{rows['mb']}/{c}{rows['sb']},\"\")", fmt=PCT)
    ws[f"D{rows['c1']}"] = f"=D{rows['mb']}/D{rows['xb']}"
    ws[f"D{rows['c1s']}"] = f"=D{rows['mb']}/D{rows['sb']}"
    for k in ("c1", "c1s"):
        ws[f"D{rows[k]}"].number_format, ws[f"D{rows[k]}"].font = PCT, FB
    line("c2", "Capex: modelo ÷ XP base", "%", lambda y, c: f"=IFERROR({c}{rows['mc']}/{c}{rows['xc']},\"\")", fmt=PCT, years=proj)
    line("c3", "Capex: XP base ÷ edital", "%", lambda y, c: f"=IFERROR({c}{rows['xc']}/{c}{rows['pc']},\"\")", fmt=PCT, years=proj)
    line("c4", "Capex: modelo ÷ edital", "%", lambda y, c: f"=IFERROR({c}{rows['mc']}/{c}{rows['pc']},\"\")", fmt=PCT, years=proj)
    for k, a, b in (("c0", "mr", "xrx"), ("c0e", "mw", "pr"), ("c0x", "xrx", "pr"), ("c2", "mc", "xc"), ("c3", "xc", "pc"), ("c4", "mc", "pc")):
        ws[f"D{rows[k]}"] = f"=D{rows[a]}/D{rows[b]}"
        ws[f"D{rows[k]}"].number_format, ws[f"D{rows[k]}"].font = PCT, FB
    line("c5", "Economias de água: XP ÷ edital", "%", lambda y, c: f"={c}{rows['xa']}/{c}{rows['pa']}", fmt=PCT, bold=True)
    line("c6", "Economias de água: modelo ÷ edital", "%", lambda y, c: f"={c}{rows['ma']}/{c}{rows['pa']}", fmt=PCT)
    line("c7", "Economias de esgoto: XP ÷ edital", "%", lambda y, c: f"={c}{rows['xe']}/{c}{rows['pe']}", fmt=PCT,
         txt="Critérios podem diferir (plano: economias atendidas; Aegea/XP: economias ativas faturadas).")
    line("c8", "DL/EBITDA: modelo − XP base", "x", lambda y, c: f"={c}{rows['ml']}-{c}{rows['xl']}", fmt=MULT, bold=True, years=[2025] + proj)
    line("c9", "Aportes/funding acumulados: modelo − XP base", "R$ mm",
         lambda y, c: (f"={c}{rows['mf']}-{c}{rows['xp']}" if y == 2026 else f"={ycol(y - 1)}{r}+{c}{rows['mf']}-{c}{rows['xp']}"),
         fmt=NUM, years=proj)
    r += 1
    ws.cell(r, 2, "Leitura: ver cases/aguas_do_rio/notas/xp_vs_modelo_vs_edital.md. A XP converge para a base de clientes do edital "
                  "(partindo de 61% dela) com margem acima da margem média do próprio edital e capex abaixo dele.").font = FNOTE
    for rr, t in note.items():
        ws[f"{NOTE_COL}{rr}"] = t
        ws[f"{NOTE_COL}{rr}"].font = FNOTE
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 52
    ws.column_dimensions["C"].width = 9
    ws.column_dimensions["D"].width = 13
    for c in cols:
        ws.column_dimensions[c].width = 11.5
    for c in ("E", "J", "K", "L"):
        ws.column_dimensions[c].width = 2
    ws.column_dimensions[NOTE_COL].width = 90
    ws.freeze_panes = "E5"
    ws.sheet_view.showGridLines = False


def build_tests(wb, macro):
    ws = wb.create_sheet("Testes de custo")
    ws["B4"] = ("Teste 1: correlação trimestral (1T25-3T26, 7 observações) com ROL ex-construção, volume faturado e economias. "
                "Teste 2: correlação anual (2022-2025, 4 observações). Teste 3: estabilidade do índice (coeficiente de variação em "
                "2024, 2025 e 9M26) como % da ROL, R$/m³ e R$/economia (reais, deflacionados pelo IPCA) e valor fixo real. Menor CV = melhor driver.")
    ws["B4"].font = FNOTE
    ws["B4"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("B4:O4")
    ws.row_dimensions[4].height = 45
    lines = [("Pessoal", "pes"), ("Serviços de terceiros ex-água", "ter"), ("Materiais", "mat"), ("Custo de concessão", "conc"),
             ("Energia elétrica", "ene"), ("PECLD", "pecld"), ("Locação", "loc"), ("Outros", "out")]
    choice = {"pes": ("Fixo × IPCA", "Programa de eficiência; corr. negativa com receita."),
              "ter": ("% da ROL", "Índice mais estável nas duas SPEs; a compra de água CEDAE é modelada à parte (volume produzido × R$/m³)."),
              "mat": ("% da ROL", "Linha pequena; % da ROL estável."),
              "conc": ("% da ROL", "Taxa regulatória/fundo: proporcional à receita por contrato."),
              "ene": ("R$/m³ produzido × IPCA", "Pedido: manter o histórico; consumo e custo unitário ligados ao volume tratado."),
              "pecld": ("% da receita direta", "Inadimplência histórica (9M26); série distorcida por baixas de 2025."),
              "loc": ("Fixo × IPCA", "Contratos de locação; não acompanha receita."),
              "out": ("Fixo × IPCA", "Valor fixo real é o índice mais estável (Rio 4) ou empatado (Rio 1).")}
    r = 6
    for spe, cfg in SPE.items():
        fn = cfg["fonte"]
        f = lambda col, row: f"'{fn}'!{col}{row}"
        ws.cell(r, 2, spe).font = FB
        for col in range(2, 20):
            ws.cell(r, col).fill = FILL_SUB
        r += 1
        heads = ["Linha", "Trim: ROL", "Trim: volume", "Trim: econ.", "Anual: ROL", "Anual: volume", "Anual: econ.",
                 "CV % ROL", "CV R$/m³", "CV R$/econ.", "CV fixo real", "Menor CV", "Escolha", "Racional"]
        for i, h in enumerate(heads):
            c = ws.cell(r, 2 + i, h)
            c.font = FB
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.row_dimensions[r].height = 28
        r += 1
        d24 = f"(1+Macro!$I${macro['ipca']})*(1+Macro!$M${macro['ipca']})"
        d25 = f"(1+Macro!$M${macro['ipca']})"
        agua = {"Q": f"{cfg['agua_share_2024']}*{f('Q', cfg['ter'])}", "R": f"{cfg['agua_2025']}", "U": f"{cfg['agua_9m26']}"}
        for lab, key in lines:
            row = cfg[key]
            ws.cell(r, 2, lab).font = F
            cor = [f"=CORREL({f('F', row)}:{f('L', row)},{f('F', cfg[d])}:{f('L', cfg[d])})" for d in ("rol_x", "vol_t", "eco_t")]
            cor += [f"=CORREL({f('O', row)}:{f('R', row)},{f('O', cfg[d])}:{f('R', cfg[d])})" for d in ("rol_x", "vol_t", "eco_t")]

            def v(col):
                base = f"{f(col, row)}"
                return f"({base}-{agua[col]})" if key == "ter" else base

            ann = {"Q": "", "R": "", "U": "*4/3"}
            dfl = {"Q": d24, "R": d25, "U": "1"}
            rol = {c: f"{f(c, cfg['rol_x'])}" for c in "QRU"}
            vol = {c: f"{f(c, cfg['vol_t'])}" for c in "QRU"}
            eco = {c: f"{f(c, cfg['eco_t'])}" for c in "QRU"}
            series = {
                "rol": [f"{v(c)}/{rol[c]}" for c in "QRU"],
                "m3": [f"{v(c)}/{vol[c]}*{dfl[c]}" for c in "QRU"],
                "eco": [f"{v(c)}{ann[c]}/{eco[c]}*{dfl[c]}" for c in "QRU"],
                "fix": [f"{v(c)}{ann[c]}*{dfl[c]}" for c in "QRU"],
            }
            cvs = [f"=ABS(STDEVP({','.join(s)})/AVERAGE({','.join(s)}))" for s in series.values()]
            for i, fm in enumerate(cor + cvs):
                c = ws.cell(r, 3 + i, fm)
                c.number_format = "0.00"
            c0, c1 = CL(9), CL(12)
            ws.cell(r, 13, f'=INDEX({{"% ROL","R$/m³","R$/econ.","Fixo real"}},MATCH(MIN({c0}{r}:{c1}{r}),{c0}{r}:{c1}{r},0))')
            ws.cell(r, 14, choice[key][0]).font = FB
            ws.cell(r, 15, choice[key][1]).font = FNOTE
            r += 1
        r += 1
    ws.cell(r, 2, "Leitura: as amostras são curtas e têm efeitos não recorrentes (desconto CEDAE set/25-abr/26, baixas de PECLD em 2025, "
                  "reversões no 4T25); as economias quase não variam no período, então a correlação com economias não discrimina. "
                  "A classificação combina o teste de estabilidade com a natureza econômica de cada linha.").font = FNOTE
    ws.cell(r + 1, 2, "Compra de água CEDAE (74% a 81% dos serviços de terceiros) fica fora do teste: é contratual (R$/m³ × IPCA, take or pay até 2027) "
                      "e entra no modelo como volume produzido × custo por m³; o índice de perdas define o volume produzido.").font = FNOTE
    ws.column_dimensions["B"].width = 30
    for i in range(3, 14):
        ws.column_dimensions[CL(i)].width = 10
    ws.column_dimensions["N"].width = 22
    ws.column_dimensions["O"].width = 95
    ws.sheet_view.showGridLines = False


def build_readme(wb):
    ws = wb.active
    ws.title = "Leia-me"
    lines = [
        ("Águas do Rio 1 e Águas do Rio 4 | Modelo de três demonstrações e FCFF (v1)", FTITLE),
        ("", F),
        ("Estrutura", FB),
        ("Abas Rio 1 e Rio 4: 1. premissas (com cronogramas de capex, dívida e IR) → 2. premissas de custos e despesas → 3. operacional → 4. DRE → 5. FCFF e caixa → 6. balanço → 7. indicadores. "
         "Histórico 2021-9M26 vinculado às abas Fonte; projeção 2026E-2056E (até o fim da concessão, sem perpetuidade).", F),
        ("Rio 1+4: soma das SPEs; ICSD consolidado >= 1,05x (covenant das SPEs) e DFL/EBITDA das SPEs contra 4,5x (covenant medido na Aegea). Testes de custo: base da classificação variável/fixo.", F),
        ("Valuation (estrutura das abas Controle-Output, WACC e Comps do modelo Rumo): FCFF desalavancado de cada SPE (EBITDA ex-margem − IR/CS de 34% "
         "sobre o EBIT + D&A − capital de giro − capex − arrendamentos), 2027-56 descontado ao WACC até 31/12/2026, sem perpetuidade; equity = EV − dívida "
         "líquida de dez/26E. WACC: Ke pela curva local no caso base (NTN-B 2045 + beta das comps realavancado × prêmio de mercado do Damodaran, "
         "× inflação da curva B3); alternativa do modelo Rumo (CAPM em US$ com spread soberano, convertido pelo diferencial de inflação) por seletor. Comps: Sabesp, Copasa e Sanepar (CVM e B3). "
         "Sensibilidades por fórmula direta (sem tabela de dados).", F),
        ("Plano x Modelo: Plano de Negócios Referencial do Estado (Blocos 1 e 4, R$ de dez/2018, levado a R$ correntes pelo IPCA) "
         "× realizado e modelo. Só referência para entender os desvios; não é premissa.", F),
        ("XP x Modelo: projeções do início de cobertura da XP (31/07/2026, cenários base e stress, Rio 1 + Rio 4, R$ milhões) "
         "× modelo e Plano Referencial do edital, com razões de EBITDA, capex, economias e alavancagem. Só referência.", F),
        ("", F),
        ("Lógica de projeção", FB),
        ("Receita: economias faturadas (água e esgoto) crescem a uma taxa por ano; volume = economias × volume por economia (LTM 3T26); "
         "receita = volume × tarifa média (9M26), corrigida pelo reajuste tarifário (2027: 14,24% Rio 1 / 12,97% Rio 4; depois IPCA).", F),
        ("Deduções e tributos sobre a receita: % da receita direta (2025 + 9M26). Perdas e inadimplência (PECLD): mantidas no histórico. "
         "Energia: R$/m³ produzido × IPCA.", F),
        ("Compra de água CEDAE: volume produzido (= faturado ÷ (1 − perdas)) × custo por m³ calibrado em 2025 sem desconto × IPCA. "
         "2026 credita o desconto de jan-abr/26.", F),
        ("Receita de construção (ICPC 01): capex ÷ (1 − margem de construção). O custo de construção é igual ao capex, então o efeito no resultado é "
         "só a margem (~2%), que não é caixa e fica fora do EBITDA usado no FCFF. No balanço, o intangível cresce pela receita de construção "
         "e é amortizado linearmente até o fim da concessão (2056).", F),
        ("Custos: classificação em variável (% da ROL ou R$/m³) ou fixo (9M26 anualizado × IPCA), conforme a aba Testes de custo.", F),
        ("Capex: % da ROL (média 2024-9M26) até 2033 (universalização), convergindo linearmente para a manutenção até 2038. Manutenção = amortização da infraestrutura "
         "(proxy, a Aegea não divulga a quebra). Crescimento das economias converge para 0,5% a.a. na mesma janela.", F),
        ("Horizonte: até o fim da concessão (2056), sem perpetuidade. Em 2056 o intangível remanescente é amortizado, o capital de giro é liberado "
         "e todo o caixa é distribuído. Dívida: saldo 2038+ do cronograma amortizado linearmente até 2046. Dividendos: caixa acima do mínimo "
         "quando a DL/EBITDA do ano anterior está abaixo de 3,5x.", F),
        ("IR/CS: 34% sobre o resultado; prejuízo fiscal compensado até 30% do lucro do ano, saldo inicial pela nota de tributos (dez/25).", F),
        ("Dívida: saldo de dez/25, captações de 2026 realizadas, cronograma proforma de amortização; custo = IPCA + juro real implícito "
         "do 9M26; a parte não paga em caixa (correção) é incorporada ao saldo.", F),
        ("Caixa: se o fluxo levar o caixa abaixo do mínimo contratual (Rio 1: R$ 120 mi; Rio 4: R$ 180 mi), a linha 'necessidade de funding' "
         "mostra o aporte ou a dívida nova necessária.", F),
        ("", F),
        ("Fontes", FB),
        ("Planilha de fundamentos 3T26 da Aegea (abas Rio 1, Rio 4, Amortizações, Endividamento, Visão Geral dos Ativos, Reequilíbrios). "
         "ITR 3T26 e DFP 2025 das SPEs (CVM): notas de intangível, tributos diferidos, compra de água e reajuste.", F),
        ("Valuation: B3 (COTAHIST, 14/12/2026), CVM dados abertos (DFP 2025 e ITR 3T26 das comps), U.S. Treasury (curvas nominal e real), "
         "Damodaran (jan/26), ANBIMA (debêntures e NTN-B, 14/12/2026). Atualização: prep_valuation_dados.py.", F),
        ("", F),
        ("Pendências / próximos passos", FB),
        ("1. Atualizar CDI (aba Macro; IPCA já segue a curva B3 de 14/12/2026). 2. Cenário de universalização (crescimento de economias de esgoto e capex do contrato). "
         "3. Saques futuros do BNDES (Rio 1: R$ 3,3 bi; Rio 4: R$ 4,8 bi contratados e não sacados). "
         "4. Definição contratual do covenant. 5. Revisão ordinária (5 anos, nov/26) e fim do take or pay em 2027.", F),
    ]
    lines = lines[2:]
    for i, (t, ft) in enumerate(lines, start=5):
        c = ws.cell(i, 2, t)
        c.font = ft
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["B"].width = 150
    ws.sheet_view.showGridLines = False


# ----------------------------------------------------------------------------------------------- padrão de formatação (modelo Rumo, fonte Calibri)
RF = "Calibri"
NAVY, GRAY1, GRAY2, INFILL = "FF0F243E", "FFD9D9D9", "FFF2F2F2", "FFFFFFCC"
BLUE, GREEN = "FF0066FF", "FF00B050"
MODEL_TITLE = "Águas do Rio 1 e 4 - modelo de crédito (três demonstrações e FCFF)"
SUBTITLE = {"Rio 1": "Águas do Rio 1 (R$ mil, exceto quando indicado)", "Rio 4": "Águas do Rio 4 (R$ mil, exceto quando indicado)",
            "Macro": "Premissas macroeconômicas (% a.a.)", "Rio 1+4": "Águas do Rio 1 + Águas do Rio 4 (R$ mil, consolidação simples)"}
PERIOD_END = {2021: (2021, 12, 31), 2022: (2022, 12, 31), 2023: (2023, 12, 31), 2024: (2024, 12, 31), 2025: (2025, 12, 31),
              "9M25": (2025, 9, 30), "9M26": (2026, 9, 30)}
HLAB_R = {2021: "2021¹", 2022: "2022", 2023: "2023", 2024: "2024", 2025: "2025", "9M25": "9M25", "9M26": "9M26"}
BOX = Border(*(Side(style="thin", color="FF000000"),) * 4)
HIST_IDX = range(5, 12)  # colunas E..K (histórico)


def _rgb(color):
    return color.rgb if color is not None and color.type == "rgb" else None


def _fill(c):
    return c.fill.fgColor.rgb if c.fill is not None and c.fill.fill_type == "solid" else None


def _band(ws, r, text, size, last_col, years=None):
    for col in range(2, last_col + 1):
        c = ws.cell(r, col)
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.font = Font(name=RF, size=11, color="FFFFFFFF")
    c = ws.cell(r, 2, text)
    c.font = Font(name=RF, size=size, bold=True, color="FFFFFFFF")
    for col, v in (years or {}).items():
        c = ws[f"{col}{r}"]
        c.value = v
        c.font = Font(name=RF, size=12, bold=True, color="FFFFFFFF")
        c.alignment = Alignment(horizontal="center")
    ws.row_dimensions[r].height = 20 if size >= 16 else 18


def _restyle_cells(ws, first_body_row, italic_from=None):
    """Troca o padrão Vision pelo padrão Rumo célula a célula, sem mexer em fórmulas."""
    pct_rows = set()
    n_in = {}  # nº de inputs (amarelo) por linha nas colunas de ano: 1 = premissa única (com borda)
    for row in ws.iter_rows(min_row=first_body_row):
        for c in row:
            if _fill(c) == "FFFFFCCB" and c.column >= 5:
                n_in[c.row] = n_in.get(c.row, 0) + 1
    for row in ws.iter_rows(min_row=first_body_row):
        for c in row:
            if c.column >= 4 and isinstance(c.number_format, str) and "%" in c.number_format and c.value is not None:
                pct_rows.add(c.row)
    for row in ws.iter_rows(min_row=first_body_row):
        for c in row:
            f = c.font
            fill = _fill(c)
            col = _rgb(f.color)
            if fill == "FF0C2842":  # seção
                c.fill = PatternFill("solid", fgColor=NAVY)
                c.font = Font(name=RF, size=14, bold=True, color="FFFFFFFF")
                ws.row_dimensions[c.row].height = 18
                continue
            if fill == "FFDCEBF7":  # subseção
                c.fill = PatternFill("solid", fgColor=GRAY1)
                c.font = Font(name=RF, size=12, bold=True, color="FF000000")
                continue
            if fill == "FFEEF4FA":  # cronograma (nível 3)
                c.fill = PatternFill("solid", fgColor=GRAY2)
                c.font = Font(name=RF, size=11, bold=True, color="FF000000")
                continue
            if fill == "FFF2F2F2":  # sombreamento do histórico: o padrão Rumo não usa
                c.fill = PatternFill(fill_type=None)
            italic = bool(f.i)
            if c.row in pct_rows and (italic_from is None or c.row >= italic_from):
                italic = True
            size = 10 if (f.sz and f.sz < 10) else 11
            if fill == "FFFFFCCB" and c.column in HIST_IDX:  # valor histórico digitado: azul, fundo branco
                c.fill = PatternFill(fill_type=None)
                c.font = Font(name=RF, size=11, italic=italic, bold=bool(f.b), color=BLUE)
                c.border = Border()
            elif fill == "FFFFFCCB":  # premissa: amarelo e azul; borda só na premissa única/chave
                c.fill = PatternFill("solid", fgColor=INFILL)
                c.font = Font(name=RF, size=11, italic=True, bold=bool(f.b), color=BLUE)
                single = c.column < 5 or n_in.get(c.row, 0) == 1
                c.border = BOX if single else Border()
            elif col == "FF0000FF":  # número digitado
                c.font = Font(name=RF, size=11, italic=italic, bold=bool(f.b), color=BLUE)
            elif col == "FF008000":  # vínculo com outra aba
                c.font = Font(name=RF, size=11, italic=italic, bold=bool(f.b), color=GREEN)
            elif col == "FF7F7F7F":  # unidade
                c.font = Font(name=RF, size=11, italic=True, color="FF000000")
                c.alignment = Alignment(horizontal="center")
            elif col in ("FF404040",) or (f.sz and f.sz < 10):  # notas
                c.font = Font(name=RF, size=10, italic=True, color="FF404040")
            else:
                c.font = Font(name=RF, size=size, italic=italic, bold=bool(f.b), color=col or "FF000000")
            if c.border is not None and c.border.top is not None and c.border.top.style and fill != "FFFFFCCB":
                c.border = Border()
            if (c.column >= 4 and c.column <= LAST_IDX and c.value is not None and not (c.alignment and c.alignment.wrap_text)
                    and not (isinstance(c.value, str) and not c.value.startswith("=") and len(c.value) > 25)):
                c.alignment = Alignment(horizontal="center")
        lab = ws.cell(row[0].row, 2)
        if lab.row in pct_rows and lab.value and (italic_from is None or lab.row >= italic_from) and _fill(lab) is None:
            lab.font = Font(name=RF, size=11, italic=True, color="FF000000")
            lab.alignment = Alignment(indent=1)


def rumo_style(wb):
    import datetime as _dt
    last = LAST_IDX
    for name in ("Rio 1", "Rio 4"):
        ws = wb[name]
        op_row = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value == "3. Operacional")
        _restyle_cells(ws, 5, italic_from=op_row)
        legend = ws["B2"].value
        ws["B1"] = None
        ws[f"{NOTE_COL}4"].value = None
        for col in ["B", "C", "D", NOTE_COL] + list(HC.values()) + list(PC.values()):
            ws[f"{col}4"].value = None
            ws[f"{col}4"].border = Border()
        years = {HC[p]: HLAB_R[p] for p in HP}
        years.update({PC[y]: f"{y}e" for y in PY})
        _band(ws, 2, MODEL_TITLE, 16, last)
        _band(ws, 3, SUBTITLE[name], 14, last, years)
        for col, v in (("C", "Unidade"), ("D", "Base")):
            ws[f"{col}3"] = v
            ws[f"{col}3"].font = Font(name=RF, size=11, bold=True, color="FFFFFFFF")
            ws[f"{col}3"].alignment = Alignment(horizontal="center")
        ws[f"{NOTE_COL}3"] = "Notas"
        ws[f"{NOTE_COL}3"].font = Font(name=RF, size=12, bold=True, color="FF000000")
        ws[f"{NOTE_COL}4"] = ("R$ mil, exceto quando indicado. Amarelo = premissa projetada ano a ano (com borda: premissa única/chave); "
                                "azul em fundo branco = valor histórico ou número digitado; verde = vínculo com outra aba.")
        ws[f"{NOTE_COL}4"].font = Font(name=RF, size=10, italic=True, color="FF404040")
        ws["B4"] = "Fim do período"
        ws["B4"].font = Font(name=RF, size=11, italic=True)
        for p in HP:
            c = ws[f"{HC[p]}4"]
            c.value = _dt.date(*PERIOD_END[p])
        for y in PY:
            ws[f"{PC[y]}4"].value = _dt.date(y, 12, 31)
        for col in list(HC.values()) + list(PC.values()):
            c = ws[f"{col}4"]
            c.number_format = "[$-416]mmm-yy;@"
            c.font = Font(name=RF, size=11, italic=True)
            c.alignment = Alignment(horizontal="center")
        ws.column_dimensions["A"].width = 3
        ws.column_dimensions["B"].width = 63
        ws.sheet_view.zoomScale = 80
    for name in ("Macro", "Rio 1+4"):
        ws = wb[name]
        note = ws["B2"].value
        _restyle_cells(ws, 5)
        years = {}
        for col in range(5, last + 1):
            v = ws.cell(4, col).value
            if v:
                v = str(v)
                years[CL(col)] = v[:-1] + "e" if v.endswith("E") else v.rstrip("A").replace("A¹", "¹")
            ws.cell(4, col).value = None
        ws["B1"] = None
        ws["B4"] = note
        ws["B4"].font = Font(name=RF, size=10, italic=True, color="FF404040")
        ws["B2"] = None
        _band(ws, 2, MODEL_TITLE, 16, last)
        _band(ws, 3, SUBTITLE[name], 14, last, years)
        ws.sheet_view.zoomScale = 80
    ws = wb["Plano x Modelo"]
    note = ws["B2"].value
    _restyle_cells(ws, 5)
    years = {ycol(y): str(y) for y in PLAN_YEARS}
    years["D"] = "Total 2022-56"
    ws["D4"] = None
    ws["B2"] = None
    ws["B4"] = note
    ws["B4"].font = Font(name=RF, size=10, italic=True, color="FF404040")
    _band(ws, 2, MODEL_TITLE, 16, LAST_IDX)
    _band(ws, 3, "Plano de Negócios Referencial do Estado × realizado e modelo (R$ mil, exceto quando indicado)", 14, LAST_IDX, years)
    ws.sheet_view.zoomScale = 80
    ws = wb["XP x Modelo"]
    note = ws["B2"].value
    _restyle_cells(ws, 5)
    years = {ycol(y): str(y) for y in XP_YEARS}
    years["D"] = "Total 2026-33"
    ws["D4"] = None
    ws["B2"] = None
    ws["B4"] = note
    ws["B4"].font = Font(name=RF, size=10, italic=True, color="FF404040")
    _band(ws, 2, MODEL_TITLE, 16, CI(PC[2033]))
    _band(ws, 3, "XP (início de cobertura, 31/07/2026) × modelo × edital (Rio 1 + Rio 4, R$ milhões, exceto quando indicado)", 14,
          CI(PC[2033]), years)
    ws.sheet_view.zoomScale = 80
    for name, sub_t, last_c, yrs in (("Valuation", "Valuation: FCFF desalavancado por SPE, sem perpetuidade (R$ mil, exceto quando indicado)", LAST_IDX,
                                      {PC[y]: f"{y}e" for y in PY}),
                                     ("WACC", "Custo de capital médio ponderado (WACC)", 12, None),
                                     ("Comps", "Análise de múltiplos de empresas comparáveis (R$ milhões, exceto quando indicado)", 16, None),
                                     ("Suporte WACC", "Suporte WACC: séries de mercado (B3, US Treasury, ANBIMA)", 26, None)):
        ws = wb[name]
        _band(ws, 2, MODEL_TITLE, 16, last_c)
        _band(ws, 3, sub_t, 14, last_c, yrs)
    for name, sub_t, last_c in (("Testes de custo", "Testes de custo: variável ou fixo?", 15),
                                ("Leia-me", "Leia-me: estrutura, lógica de projeção, fontes e pendências", 2)):
        ws = wb[name]
        _restyle_cells(ws, 4)
        _band(ws, 2, MODEL_TITLE, 16, last_c)
        _band(ws, 3, sub_t, 14, last_c)
        ws.sheet_view.zoomScale = 80
    for name in ("Fonte Rio 1", "Fonte Rio 4", "Fonte Amortizações"):
        for row in wb[name].iter_rows():
            for c in row:
                if c.value is not None:
                    f = c.font
                    c.font = Font(name=RF, size=f.sz or 11, bold=f.b, italic=f.i, color=f.color)
    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = None


def dfc_map(ws):
    """Linhas da DFC na aba da fonte, localizadas pelo rótulo (coluna D); Rio 1 e Rio 4 têm posições diferentes."""
    lab = {r: str(ws.cell(r, 4).value).strip().lower() for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 4).value, str)}
    start = next(r for r, t in lab.items() if t.startswith("demonstração de fluxo de caixa"))
    L = {r: t for r, t in lab.items() if r > start}

    def find(prefix, all_=False):
        rs_ = [r for r, t in L.items() if t.startswith(prefix)]
        return rs_ if all_ else rs_[:1]
    fco = find("fluxo de caixa operacional")
    a0 = find("(aumento) / diminuição dos ativos")[0]
    skip = ("aumento / (diminuição) dos passivos", "imposto de renda")
    wc = [r for r, t in L.items() if a0 < r < fco[0] and not t.startswith(skip)]
    m = dict(fco=fco, wc=wc, ir=find("imposto de renda e contribuição social pagos"),
             jur=find("juros pagos sobre empréstimos"), aplic=find("aplicações financeiras, líquidas"),
             jrec=find("juros recebidos"), capex=find("aquisição de imobilizado") + find("aquisição de ativo de contrato"),
             intg=find("aquisição de intangível"), capt=find("empréstimos, financiamentos e debêntures captadas"),
             custo=find("custos relacionados"), pagas=find("empréstimos, financiamentos e debêntures pagas"),
             arr=find("juros pagos sobre arrendamentos") + find("pagamentos de arrendamentos"),
             aporte=find("aumento de capital social") + find("integralização de capital") + find("reserva de capital")
             + find("adiantamento para futuro aumento"),
             dcx=find("aumento (redução) líquido em caixa"))
    assert all(m[k] for k in ("fco", "wc", "jur", "capex", "capt", "dcx")), m
    return m


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    src = load_workbook(SRC, data_only=True)
    wb = Workbook()
    build_readme(wb)
    macro = build_macro(wb)
    R = {}
    for name, cfg in SPE.items():
        cfg["dfcm"] = dfc_map(src[cfg["src"]])
        R[name] = build_spe(wb, name, cfg, macro)
    build_consol(wb, R["Rio 1"], R["Rio 4"])
    prow = build_plano(wb, R, macro)
    build_xp(wb, R, prow)
    build_tests(wb, macro)
    from valuation_abas import build_all
    build_all(wb, R["Rio 1"], R["Rio 4"], macro, PC, PY, LAST_IDX)
    order = ["Leia-me", "Macro", "Rio 1", "Rio 4", "Rio 1+4", "Valuation", "WACC", "Comps", "Plano x Modelo", "XP x Modelo",
             "Testes de custo", "Suporte WACC"]
    wb._sheets = [wb[n] for n in order] + [s for s in wb._sheets if s.title not in order]
    copy_source(wb, src["Rio 1 "], "Fonte Rio 1")
    copy_source(wb, src["Rio 4 "], "Fonte Rio 4")
    copy_source(wb, src["Amortizações"], "Fonte Amortizações")
    rumo_style(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.save(a.out)
    print("ok", a.out)


if __name__ == "__main__":
    main()
