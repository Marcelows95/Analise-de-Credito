"""Modelo integrado Raízen: análise de balanço + três demonstrações projetadas por entidade + recovery (SOTP).

Uso:  python3 build_raizen_modelo_integrado.py [saida.xlsx]

- Histórico: dados abertos CVM (DFP/ITR) em ../dados/raizen_cvm_dfp_itr.csv (gerado por ferramentas/cvm_demonstracoes.py).
- Projeção anual por ano-safra (abr-mar), FY27 = 31/03/2027 (closing) a FY35, separada em Raízen Combustíveis (RSA)
  e Raízen Energia (RESA), com DRE, fluxo de caixa e balanço, cash sweep, PIK, revolver e vencimentos dos títulos.
- Recovery: valor dos títulos = VP dos fluxos que cada entidade consegue pagar; equity = EBITDA × múltiplo − DL do closing.
- Se o LibreOffice estiver instalado, o script roda os 4 cenários do modelo completo e grava os resultados na aba Cenarios.
"""
import csv
import os
import shutil
import subprocess
import sys
import tempfile
from datetime import date

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "Raizen_modelo_integrado_v2.xlsx")
CVM = os.path.join(HERE, "..", "dados", "raizen_cvm_dfp_itr.csv")

BLUE, BOLD = Font(color="0000FF"), Font(bold=True)
HDR = Font(bold=True, color="FFFFFF")
HFILL = PatternFill("solid", fgColor="1F3864")
SFILL = PatternFill("solid", fgColor="D9E1F2")
YFILL = PatternFill("solid", fgColor="FFF2CC")
GFILL = PatternFill("solid", fgColor="E2EFDA")
RFILL = PatternFill("solid", fgColor="F8CBAD")
GREY = Font(color="7F7F7F", size=9)
thin = Side(style="thin", color="BFBFBF")
BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
PCT, BI, X, NUM = "0.0%", "#,##0.0", '0.0"x"', "#,##0"
MULT = X
DT = "dd/mm/yyyy"

FY = ["FY28", "FY29", "FY30", "FY31", "FY32", "FY33", "FY34", "FY35"]
SAFRA = ["27'28", "28'29", "29'30", "30'31", "31'32", "32'33", "33'34", "34'35"]
C0 = 4                      # coluna D = closing (31/03/2027, abertura pro forma)
CY = [C0 + 1 + i for i in range(len(FY))]   # E..L
LC = L(CY[-1])


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14, color="1F3864")
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(italic=True, color="595959")
    ws.column_dimensions["A"].width = 2
    ws.sheet_view.showGridLines = False


def band(ws, row, text, c1=2, c2=None):
    c2 = c2 or CY[-1]
    ws.cell(row, c1, text).font = HDR
    for c in range(c1, c2 + 1):
        ws.cell(row, c).fill = HFILL


def year_header(ws, row, first="Closing\n31/03/27"):
    ws.cell(row, 2, "R$ bilhões").font = BOLD
    c = ws.cell(row, C0, first)
    c.font = BOLD
    c.fill = SFILL
    c.alignment = Alignment(wrap_text=True, horizontal="center")
    for i, col in enumerate(CY):
        c = ws.cell(row, col, f"{FY[i]}\n{SAFRA[i]}")
        c.font = BOLD
        c.fill = SFILL
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    ws.row_dimensions[row].height = 30


# ======================================================================================= dados CVM
def load_cvm():
    rows = list(csv.DictReader(open(CVM, encoding="utf-8")))
    d = {}
    for r in rows:
        d[(r["demonstracao"], r["dt_ini"], r["dt_fim"], r["cd_conta"])] = float(r["valor_rs_mil"]) / 1e6  # R$ bi
    names = {}
    for r in rows:
        names.setdefault((r["demonstracao"], r["cd_conta"]), r["ds_conta"])
    return d, names, rows


def build(selector=None, snapshots=None):
    d, names, rows = load_cvm()
    wb = Workbook()
    N = {}

    # ------------------------------------------------------------------------------- Capa
    cv = wb.active
    cv.title = "Capa"
    title(cv, "Raízen | Modelo integrado: balanço, três demonstrações e recovery da Opção A",
          "Vision Brazil · v2 · base 30/11/2026 · R$ bilhões, salvo indicação")
    capa = [
        ("Pergunta", "Quanto vale, hoje, R$ 1,00 de crédito sujeito da Raízen trocado pelo pacote da Opção A, e a que preço vale comprar?"),
        ("Estrutura", "Hist_* (CVM) → Analise_Balanco → Ponte_PF (dívida antes/depois do plano) → Proj_Combustiveis e Proj_Energia "
                      "(DRE, fluxo de caixa, balanço, cascata de pagamento dos títulos) → Recovery → Sensibilidade / Cenarios / Mercado"),
        ("Integração", "O valor dos títulos RSA/RESA é o VP dos fluxos que cada entidade paga na projeção (juros, amortizações, cash sweep, "
                       "PIK, inadimplência no vencimento). O equity usa a dívida líquida do balanço pro forma no closing."),
        ("Cenário ativo", "Inputs!C5 (1 = Pessimista, 2 = Base, 3 = Otimista, 4 = Plano da companhia)"),
        ("Convenção", "Azul = input; preto = fórmula; amarelo = premissa provisória; vermelho = alerta de checagem."),
        ("Fontes", "CVM DFP/ITR; Plano de RE e anexos (term sheets, Anexo I do cash sweep, Exhibit 5.4); sentença de 30/07/26; "
                   "blowout mai/26 e out/26; RI 2T26/27; Polo Capital nov/26; ANBIMA nov/26; BCB."),
    ]
    for i, (k, v) in enumerate(capa, start=4):
        cv.cell(i, 2, k).font = BOLD
        cv.cell(i, 3, v).alignment = Alignment(wrap_text=True, vertical="top")
        cv.row_dimensions[i].height = 32
    cv.column_dimensions["B"].width = 16
    cv.column_dimensions["C"].width = 140

    # ------------------------------------------------------------------------------- Inputs (escalares)
    ws = wb.create_sheet("Inputs")
    title(ws, "Inputs escalares", "Séries anuais na aba Premissas. Fonte na coluna F.")
    for col, w in zip("BCDEF", (60, 13, 10, 2, 100)):
        ws.column_dimensions[col].width = w

    def inp(row, name, label, value, unit="", src="", fmt=None, prov=False):
        ws.cell(row, 2, label)
        c = ws.cell(row, 3, value)
        c.font = BLUE
        c.border = BOX
        if fmt:
            c.number_format = fmt
        if prov:
            c.fill = YFILL
        ws.cell(row, 4, unit)
        ws.cell(row, 6, src).font = GREY
        N[name] = f"Inputs!$C${row}"

    r = 4
    band(ws, r, "Cenário", 2, 6); r += 1
    inp(r, "scn", "Cenário ativo (1 Pessimista · 2 Base · 3 Otimista · 4 Plano da companhia)", selector or 2, "", "Parâmetros por cenário na aba Premissas", "0"); r += 2
    band(ws, r, "Créditos, datas e troca (Plano cl. 3.2)", 2, 6); r += 1
    inp(r, "claims", "Créditos sujeitos", 65.14, "R$ bi", "Sentença 30/07/26", BI); r += 1
    inp(r, "d_filing", "Data do pedido", date(2026, 3, 10), "", "Sentença", DT); r += 1
    inp(r, "d_close", "Closing (fim do FY27)", date(2027, 3, 31), "", "Longstop cl. 9.4", DT, prov=True); r += 1
    inp(r, "d_buy", "Data de compra", date(2026, 11, 30), "", "", DT); r += 1
    inp(r, "a_rsa", "Títulos RSA por R$ 1,00", 0.374, "R$", "cl. 3.2(i)", "0.000"); r += 1
    inp(r, "a_resa", "Títulos RESA por R$ 1,00", 0.176, "R$", "cl. 3.2(i)", "0.000"); r += 1
    inp(r, "a_units", "Units por R$ 1,00", 0.45, "R$", "cl. 3.2(ii)", "0.000"); r += 1
    inp(r, "w_usd", "Mix de moedas: USD", 0.595, "%", "Polo nota 6 (validar Anexo D)", PCT, prov=True); r += 1
    inp(r, "w_brl", "Mix de moedas: BRL", 0.360, "%", "idem", PCT, prov=True); r += 1
    inp(r, "w_eur", "Mix de moedas: EUR", 0.046, "%", "idem", PCT, prov=True); r += 1
    inp(r, "cdi_acc", "CDI médio entre o pedido e o closing", 0.142, "% a.a.", "BCB SGS 12 (13,7-14,9% a.a. no período)", PCT); r += 2
    band(ws, r, "Cupons e taxas exigidas (term sheets, Anexos I-IV)", 2, 6); r += 1
    inp(r, "c_rsa_usd", "RSA USD", 0.085, "% a.a.", "Anexo II", PCT); r += 1
    inp(r, "s_rsa_brl", "RSA BRL: spread sobre CDI", 0.0275, "% a.a.", "Anexo III", "0.00%"); r += 1
    inp(r, "c_rsa_eur", "RSA EUR", 0.0765, "% a.a.", "cl. 3.2.1.5", "0.00%"); r += 1
    inp(r, "c_resa_usd", "RESA USD", 0.07, "% a.a.", "Anexo I", PCT); r += 1
    inp(r, "s_resa_brl", "RESA BRL: spread sobre CDI", 0.0125, "% a.a.", "Anexo IV (incentivadas: IPCA + 9%)", "0.00%"); r += 1
    inp(r, "c_resa_eur", "RESA EUR", 0.0615, "% a.a.", "cl. 3.2.2.5", "0.00%"); r += 1
    inp(r, "pik_on", "RESA: exerce PIK nos 3 primeiros anos? (1/0)", 1, "", "Anexo I (toggle); blowout assume PIK", "0"); r += 1
    inp(r, "pik_prem", "Prêmio do PIK", 0.02, "% a.a.", "Anexo I", "0.00%"); r += 1
    inp(r, "y_rsa_usd", "RSA: yield exigido USD", 0.08, "% a.a.", "Premissa Vision", PCT, prov=True); r += 1
    inp(r, "ys_rsa_brl", "RSA: spread exigido BRL sobre CDI", 0.02, "% a.a.", "Polo: CDI + 2%", "0.00%"); r += 1
    inp(r, "y_rsa_eur", "RSA: yield exigido EUR", 0.072, "% a.a.", "Premissa Vision", PCT, prov=True); r += 1
    inp(r, "y_resa_usd", "RESA: yield exigido USD", 0.25, "% a.a.", "Polo ~25% em USD", PCT); r += 1
    inp(r, "y_resa_brl", "RESA: yield exigido BRL", 0.39, "% a.a.", "Polo 39% a.a.", PCT); r += 1
    inp(r, "y_resa_eur", "RESA: yield exigido EUR", 0.24, "% a.a.", "Premissa Vision", PCT, prov=True); r += 1
    inp(r, "rec_def", "Recovery do saldo não pago no fim do horizonte (FY35)", 0.40, "%", "Premissa Vision", PCT, prov=True); r += 2
    band(ws, r, "Balanço pro forma no closing (31/03/2027)", 2, 6); r += 1
    inp(r, "cash_cons", "Caixa consolidado no fim do 26'27 (após aporte Shell e transação tributária)", 18.1, "R$ bi", "Blowout out/26 p. 4", BI); r += 1
    inp(r, "cash_en", "Caixa alocado à Raízen Energia (antes do pré-pagamento)", 9.4, "R$ bi", "Blowout mai/26 p. 56: R$ 4,8 bi + Argentina R$ 4,6 bi; divisão a definir (Exhibit 5.4)", BI, prov=True); r += 1
    inp(r, "prepay", "Pré-pagamento dos títulos RESA ao par antes do closing", 3.0, "R$ bi", "Fato relevante 23/11/26", BI); r += 1
    inp(r, "prepay_sa", "% do pré-pagamento pago com caixa da Combustíveis", 0.0, "%", "Premissa: Energia paga com recursos da Argentina", PCT, prov=True); r += 1
    inp(r, "ns_comb", "Dívida não sujeita: Combustíveis", 2.8, "R$ bi", "Blowout mai/26 p. 56", BI); r += 1
    inp(r, "ns_en", "Dívida não sujeita: Energia", 4.0, "R$ bi", "Blowout mai/26 p. 56", BI); r += 1
    inp(r, "noa_comb", "Ativo operacional líquido: Combustíveis", 12.0, "R$ bi", "PROVISÓRIO: só afeta o PL contábil", BI, prov=True); r += 1
    inp(r, "noa_en", "Ativo operacional líquido: Energia", 27.0, "R$ bi", "PROVISÓRIO: consolidado 2T27 ≈ R$ 39 bi", BI, prov=True); r += 2
    band(ws, r, "Liquidez, cash sweep e refinanciamento", 2, 6); r += 1
    inp(r, "minc_comb", "Caixa mínimo: Combustíveis", 2.0, "R$ bi", "Blowout (caixa mínimo de ~R$ 2 bi)", BI); r += 1
    inp(r, "minc_en", "Caixa mínimo: Energia", 4.0, "R$ bi", "Premissa Vision (blowout mantém ~R$ 6 bi)", BI, prov=True); r += 1
    inp(r, "sweep_comb", "Cash sweep RSA: caixa acima de", 3.5, "R$ bi", "Anexo II: R$ 3,5 bi (IPCA) + serviço de 6 meses", BI); r += 1
    inp(r, "rev_cap_comb", "Acesso a refinanciamento: dívida bruta máxima / EBITDA (Combustíveis)", 3.5, "x", "Premissa Vision; blowout assume refinanciamento integral a CDI + 3%", X, prov=True); r += 1
    inp(r, "rev_cap_en", "Acesso a refinanciamento: dívida bruta máxima / EBITDA (Energia)", 2.5, "x", "Premissa Vision; blowout assume revolver de até R$ 17 bi", X, prov=True); r += 1
    inp(r, "rev_spread", "Revolver: spread sobre CDI", 0.03, "% a.a.", "Blowout", "0.00%"); r += 1
    inp(r, "r_ns_comb", "Juros da dívida não sujeita: Combustíveis", 0.09, "% a.a.", "Premissa (ACC/FINEM)", PCT, prov=True); r += 1
    inp(r, "r_ns_en", "Juros da dívida não sujeita: Energia", 0.06, "% a.a.", "Premissa (ACC/FINEM)", PCT, prov=True); r += 1
    inp(r, "asset_sweep", "% da venda de ativos destinado a pré-pagar os títulos", 0.75, "%", "Anexos I e II", PCT); r += 2
    band(ws, r, "Equity", 2, 6); r += 1
    inp(r, "px_conv", "Preço de conversão / aporte", 0.25, "R$/ação", "Blowout p. 50", "0.00"); r += 1
    inp(r, "shell", "Aporte Shell", 3.5, "R$ bi", "Blowout p. 50", BI); r += 1
    inp(r, "agua", "Aporte Aguassanta", 0.5, "R$ bi", "Blowout p. 50 (potencial)", BI); r += 1
    inp(r, "sh_exist", "Ações existentes", 10.35, "bi", "Validar FRE", BI, prov=True); r += 1
    inp(r, "credits_adj", "Excluir créditos fiscais não caixa do EBITDA de valuation? (1/0)", 0, "", "Blowout: R$ 1,6-2,1 bi/ano de créditos PIS/COFINS no EBITDA", "0"); r += 1
    inp(r, "wacc", "WACC Combustíveis (DCF de conferência)", 0.14, "% a.a.", "Premissa Vision", PCT, prov=True); r += 1
    inp(r, "eq_en", "Equity Raízen Energia", 0.0, "R$ bi", "Polo: zero", BI); r += 1
    inp(r, "ke", "Custo do equity (carry das units)", 0.18, "% a.a.", "Premissa Vision", PCT, prov=True); r += 2
    band(ws, r, "Mercado", 2, 6); r += 1
    inp(r, "price", "Preço de compra (% do crédito na data do pedido)", 0.58, "%", "ANBIMA nov/26 (ver Mercado)", PCT, prov=True); r += 1
    inp(r, "rec_stress", "Recovery se o plano cair (status quo ante)", 0.35, "%", "PROVISÓRIO", PCT, prov=True); r += 1

    # ------------------------------------------------------------------------------- Premissas (séries)
    pm = wb.create_sheet("Premissas")
    title(pm, "Premissas anuais por ano-safra (abr-mar)", "Valores em azul; os do blowout de mai/26 (business plan da companhia) estão citados na coluna C.")
    pm.column_dimensions["B"].width = 58
    pm.column_dimensions["C"].width = 22
    for c in range(C0, CY[-1] + 1):
        pm.column_dimensions[L(c)].width = 10
    R = {}

    def series(row, key, label, vals, fmt=BI, src="", prov=False, formula=False):
        pm.cell(row, 2, label)
        pm.cell(row, 3, src).font = GREY
        for i, col in enumerate(CY):
            c = pm.cell(row, col, vals[i] if not callable(vals) else vals(i, col))
            c.number_format = fmt
            if not formula:
                c.font = BLUE
                if prov:
                    c.fill = YFILL
        R[key] = row

    r = 4
    year_header(pm, r, "")
    r += 1
    band(pm, r, "Macro"); r += 1
    series(r, "cdi", "CDI médio (a.a.)", [0.125, 0.11, 0.105, 0.10, 0.10, 0.10, 0.10, 0.10], PCT, "Focus/curva (premissa)", True); r += 1
    series(r, "ipca", "IPCA (a.a.)", [0.045, 0.04, 0.04, 0.04, 0.04, 0.04, 0.04, 0.04], PCT, "Focus (premissa)", True); r += 1
    series(r, "ipca_f", "Fator IPCA acumulado desde o closing",
           lambda i, col: f"=1+{L(col)}{r-1}" if i == 0 else f"={L(col-1)}{r}*(1+{L(col)}{r-1})", "0.000", formula=True); r += 2

    band(pm, r, "Parâmetros por cenário (coluna = cenário 1-4)"); r += 1
    pm.cell(r, 2, "Cenário").font = BOLD
    for j, h in enumerate(["Pessimista", "Base", "Otimista", "Plano Cia."]):
        c = pm.cell(r, C0 + 1 + j, h)
        c.font = BOLD
        c.fill = SFILL
    r += 1
    scn_rows = {}
    for key, label, vals, fmt in [
        ("s_margin", "Margem normalizada Distribuição (R$/m³) · 0 = trajetória da companhia", [150, 210, 240, 0], "0"),
        ("s_mult", "EV/EBITDA Distribuição", [5.0, 6.0, 6.5, 6.0], X),
        ("s_haircut", "Haircut no EBITDA da Energia vs. blowout", [0.35, 0.20, 0.05, 0.0], PCT),
        ("s_ycomb", "Ajuste no yield exigido RSA (p.p.)", [0.02, 0.0, -0.005, 0.0], "0.0%"),
    ]:
        pm.cell(r, 2, label)
        for j, v in enumerate(vals):
            c = pm.cell(r, C0 + 1 + j, v)
            c.font = BLUE
            c.number_format = fmt
        c = pm.cell(r, C0, f"=INDEX({L(C0+1)}{r}:{L(C0+4)}{r},{N['scn']})")
        c.number_format = fmt
        c.fill = GFILL
        scn_rows[key] = f"Premissas!$D${r}"
        r += 1
    pm.cell(r, 2, "Coluna D = valor do cenário ativo").font = GREY
    r += 2
    N.update(scn_rows)

    band(pm, r, "Raízen Combustíveis (Distribuição Brasil)"); r += 1
    series(r, "vol", "Volume (mi m³)", lambda i, col: 30.48 if i == 0 else f"={L(col-1)}{r}*1.02", BI,
           "FY28 calibrado (Polo); +2% a.a. (ganho de share)", True); r += 1
    series(r, "ebitda_bo", "EBITDA blowout (R$ bi)", [6.236, 7.143, 8.104, 9.032, 9.549, 10.103, 10.723, 11.386], BI, "Blowout p. 56"); r += 1
    series(r, "margin", "Margem EBITDA usada (R$/m³)", lambda i, col: f"=IF({N['s_margin']}=0,{L(col)}{r-1}/{L(col)}{r-2}*1000,{N['s_margin']})", "0", formula=True); r += 1
    series(r, "credits", "(-) Créditos fiscais não caixa no EBITDA", [1.628, 1.714, 1.810, 1.913, 1.961, 2.014, 2.072, 2.130], BI, "Blowout p. 56 (DTA/PIS-COFINS)"); r += 1
    series(r, "ga", "(-) G&A corporativo fora do EBITDA", [0.442, 0.468, 0.495, 0.520, 0.545, 0.570, 0.598, 0.628], BI, "Blowout p. 56"); r += 1
    series(r, "dwc", "(-) Investimento em capital de giro", [0.662, 0.580, 0.899, 1.060, 0.716, 0.876, 0.952, 1.010], BI, "Blowout p. 56"); r += 1
    series(r, "capex_m", "(-) Capex de manutenção", [0.974, 1.063, 1.161, 1.267, 1.338, 1.413, 1.498, 1.589], BI, "Blowout p. 56"); r += 1
    series(r, "capex_e", "(-) Capex de expansão", [0.032, 0.034, 0.038, 0.042, 0, 0, 0, 0], BI, "Blowout p. 56"); r += 1
    series(r, "da", "Depreciação e amortização", [0.62, 0.645, 0.67, 0.70, 0.725, 0.755, 0.785, 0.815], BI, "RI: ~R$ 150 mi/trimestre", True); r += 1
    series(r, "tax", "(-) IR/CS caixa", [0, 0, 0, 0, 0, 0, 0, 0], BI, "Blowout: zero (créditos compensam)"); r += 1
    series(r, "ns_am", "(-) Amortização da dívida não sujeita", [0, 0.293, 0, 0, 0, 0, 0, 0], BI, "Blowout p. 56"); r += 1
    series(r, "sales_c", "Venda de ativos", [0, 0, 0, 0, 0, 0, 0, 0], BI, "Logum (nov/26) a incluir", True); r += 2

    band(pm, r, "Raízen Energia (Etanol, Açúcar e Bioenergia)"); r += 1
    series(r, "ebitda_en_bo", "EBITDA blowout (R$ bi)", [4.304, 4.383, 6.412, 7.805, 8.502, 8.459, 8.650, 9.000], BI, "Blowout p. 57 (inclui Argentina, vendida)"); r += 1
    series(r, "ebitda_en", "EBITDA usado (após haircut do cenário)", lambda i, col: f"={L(col)}{r-1}*(1-{N['s_haircut']})", BI, formula=True); r += 1
    series(r, "adv", "(-) Efeitos adversos / forfaiting / adiantamentos", [0.746, 0.626, 0.828, 0.931, 0.910, 0.929, 0.867, 0], BI, "Blowout p. 57"); r += 1
    series(r, "dwc_en", "(-) Investimento em capital de giro", [0.264, 0.212, 0.529, 0.485, 0.359, 0.266, 0.300, 0.336], BI, "Blowout p. 57"); r += 1
    series(r, "capex_en", "(-) Capex de manutenção", [4.829, 5.007, 5.201, 5.388, 5.576, 5.765, 5.964, 6.174], BI, "Blowout p. 57"); r += 1
    series(r, "capex_en_e", "(-) Capex de expansão", [0.048, 0.050, 0.051, 0.053, 0, 0, 0, 0], BI, "Blowout p. 57"); r += 1
    series(r, "tax_en", "(-) IR/CS caixa", [0, 0, 0, 0, 0.158, 0.159, 0.168, 0.301], BI, "Blowout p. 57"); r += 1
    series(r, "da_en", "Depreciação e amortização (inclui amortização de canaviais)", [6.5] * 8, BI, "RI: ~R$ 1,7-1,8 bi/trimestre", True); r += 1
    series(r, "ns_am_en", "(-) Amortização da dívida não sujeita", [0.120, 0.121, 0.053, 0.051, 0.051, 0.052, 0.052, 0.053], BI, "Blowout p. 57"); r += 1
    series(r, "sales_en", "Venda de usinas (gatilho de pré-pagamento de 75%)", [0, 0, 0, 0, 0, 0, 0, 0], BI, "Plano de desinvestimento (cl. 5.5)", True); r += 1
    series(r, "thr_en", "Cash sweep RESA: limite de caixa (R$ bi)", [11.0, 8.4, 7.0, 6.2, 6.2, 6.2, 6.2, 6.2], BI, "Anexo I dos anexos (com venda da Argentina)"); r += 1
    P = {k: f"Premissas!{{c}}${v}" for k, v in R.items()}

    def pr(key, col):
        return f"Premissas!{L(col)}${R[key]}"

    # ------------------------------------------------------------------------------- Histórico (CVM)
    per = [("2022-04-01", "2023-03-31", "FY23\n22'23"), ("2023-04-01", "2024-03-31", "FY24\n23'24"),
           ("2024-04-01", "2025-03-31", "FY25\n24'25"), ("2025-04-01", "2026-03-31", "FY26\n25'26"),
           ("2026-04-01", "2026-09-30", "1S27\nabr-set/26")]
    H = {}

    bp_acc = [("1", None), ("1.01", None), ("1.01.01", None), ("1.01.03", None), ("1.01.04", None), ("1.01.05", None),
              ("1.01.06", None), ("1.01.08.03.01", "Caixa restrito"), ("1.01.08.03.02", "Derivativos (CP)"), ("1.01.08", "Outros ativos circulantes (total)"),
              ("1.02", None), ("1.02.01", None), ("1.02.01.07", "IR/CS diferido ativo"), ("1.02.01.10.03", "Tributos a recuperar (LP)"),
              ("1.02.01.10.04", "Derivativos (LP)"), ("1.02.01.10.01", "Ativos mantidos para venda"), ("1.02.02", None), ("1.02.03", None), ("1.02.04", None),
              ("2", None), ("2.01", None), ("2.01.02", None), ("2.01.04", None), ("2.01.05", None), ("2.01.05.02.04", "Derivativos (CP)"),
              ("2.02", None), ("2.02.01", None), ("2.02.02", None), ("2.02.04", None), ("2.03", None), ("2.03.01", None), ("2.03.09", None)]
    hb = wb.create_sheet("Hist_BP")
    title(hb, "Balanço patrimonial consolidado (CVM DFP/ITR)", "Raízen S.A. · CNPJ 33.453.598/0001-23 · fim de período")
    bp_per = [("2023-03-31", "mar/23"), ("2024-03-31", "mar/24"), ("2025-03-31", "mar/25"), ("2026-03-31", "mar/26"), ("2026-06-30", "jun/26"), ("2026-09-30", "set/26")]
    hb.column_dimensions["B"].width = 14
    hb.column_dimensions["C"].width = 50
    for j, (_, lab) in enumerate(bp_per):
        c = hb.cell(4, 4 + j, lab)
        c.font = BOLD
        c.fill = SFILL
        hb.column_dimensions[L(4 + j)].width = 11
    rr = 5
    for cd, lab in bp_acc:
        demo = "BPA_con" if cd.startswith("1") else "BPP_con"
        hb.cell(rr, 2, cd).font = GREY
        c = hb.cell(rr, 3, ("   " * max(0, cd.count(".") - 1)) + (lab or names.get((demo, cd), cd)))
        if cd.count(".") <= 1:
            c.font = BOLD
        for j, (fim, _) in enumerate(bp_per):
            v = d.get((demo, "", fim, cd))
            cell = hb.cell(rr, 4 + j, round(v, 3) if v is not None else None)
            cell.number_format = BI
            cell.font = BLUE
        H[("BP", cd)] = rr
        rr += 1
    hb.cell(rr + 1, 3, "Checagem: ativo − passivo total").font = GREY
    for j in range(len(bp_per)):
        cl = L(4 + j)
        hb.cell(rr + 1, 4 + j, f"={cl}{H[('BP','1')]}-{cl}{H[('BP','2')]}").number_format = BI

    dre_acc = ["3.01", "3.02", "3.03", "3.04.01", "3.04.02", "3.04.04", "3.04.05", "3.04.06", "3.05", "3.06", "3.06.01",
               "3.06.02", "3.07", "3.08", "3.09", "3.10", "3.11"]
    hd = wb.create_sheet("Hist_DRE")
    title(hd, "DRE consolidada (CVM DFP/ITR)", "Exercícios abr-mar; 1S27 = abr-set/26")
    hd.column_dimensions["B"].width = 10
    hd.column_dimensions["C"].width = 50
    for j, (_, _, lab) in enumerate(per):
        c = hd.cell(4, 4 + j, lab)
        c.font = BOLD
        c.fill = SFILL
        c.alignment = Alignment(wrap_text=True, horizontal="center")
        hd.column_dimensions[L(4 + j)].width = 12
    hd.row_dimensions[4].height = 30
    rr = 5
    for cd in dre_acc:
        hd.cell(rr, 2, cd).font = GREY
        c = hd.cell(rr, 3, ("   " * max(0, cd.count(".") - 1)) + names.get(("DRE_con", cd), cd))
        if cd.count(".") <= 1:
            c.font = BOLD
        for j, (ini, fim, _) in enumerate(per):
            v = d.get(("DRE_con", ini, fim, cd))
            cell = hd.cell(rr, 4 + j, round(v, 3) if v is not None else None)
            cell.number_format = BI
            cell.font = BLUE
        H[("DRE", cd)] = rr
        rr += 1

    # DFC: linhas por palavra-chave (códigos mudam entre anos)
    def dfc_val(ini, fim, keys, prefix="6."):
        tot = 0.0
        found = False
        for rrow in rows:
            if rrow["demonstracao"] != "DFC_MI_con" or rrow["dt_fim"] != fim or rrow["dt_ini"] != ini:
                continue
            if not rrow["cd_conta"].startswith(prefix):
                continue
            ds = rrow["ds_conta"].lower()
            if any(k in ds for k in keys):
                tot += float(rrow["valor_rs_mil"]) / 1e6
                found = True
        return round(tot, 3) if found else None

    dfc_lines = [
        ("Caixa líquido das atividades operacionais", ["caixa líquido atividades operacionais"], "6.01"),
        ("   Depreciação e amortização", ["depreciação e amortização"], "6.01.01"),
        ("   Fornecedores", ["fornecedores"], "6.01.02.08"),
        ("   Convênios com fornecedores (risco sacado)", ["convênios", "fornecedores - conv"], "6.01.02.09"),
        ("   Adiantamentos de clientes", ["adiantamentos de clientes", "adiantamento de clientes"], "6.01.02"),
        ("   Instrumentos financeiros derivativos", ["instrumentos financeiros derivativos"], "6.01.02"),
        ("Caixa líquido das atividades de investimento", ["caixa líquido atividades de investimento"], "6.02"),
        ("   Imobilizado e intangível", ["aquisição de ativos imobilizado"], "6.02"),
        ("   Ativos biológicos (plantio)", ["adições aos ativos biol"], "6.02"),
        ("Caixa líquido das atividades de financiamento", ["caixa líquido atividades de financiamento"], "6.03"),
        ("   Juros pagos (empréstimos)", ["juros pagos sobre empréstimos", "pagamentos de juros sobre empréstimos"], "6.03"),
        ("   Arrendamentos (principal + juros)", ["arrendamento"], "6.03"),
    ]
    hf = wb.create_sheet("Hist_DFC")
    title(hf, "Fluxo de caixa consolidado (CVM DFP/ITR, método indireto)", "Linhas selecionadas por descrição; códigos variam entre anos")
    hf.column_dimensions["B"].width = 4
    hf.column_dimensions["C"].width = 50
    for j, (_, _, lab) in enumerate(per):
        c = hf.cell(4, 4 + j, lab)
        c.font = BOLD
        c.fill = SFILL
        c.alignment = Alignment(wrap_text=True, horizontal="center")
        hf.column_dimensions[L(4 + j)].width = 12
    hf.row_dimensions[4].height = 30
    rr = 5
    for lab, keys, prefix in dfc_lines:
        c = hf.cell(rr, 3, lab)
        if not lab.startswith(" "):
            c.font = BOLD
        for j, (ini, fim, _) in enumerate(per):
            v = dfc_val(ini, fim, keys, prefix)
            cell = hf.cell(rr, 4 + j, v)
            cell.number_format = BI
            cell.font = BLUE
        H[("DFC", lab.strip())] = rr
        rr += 1

    # ------------------------------------------------------------------------------- Análise de balanço
    ab = wb.create_sheet("Analise_Balanco")
    title(ab, "Análise de balanço e qualidade do crédito (consolidado)", "Fórmulas sobre Hist_BP, Hist_DRE e Hist_DFC. Anuais (FY) e set/26 (balanço) / 1S27 anualizado (fluxos).")
    ab.column_dimensions["B"].width = 56
    labs = ["FY23", "FY24", "FY25", "FY26", "1S27/set-26"]
    for j, lab in enumerate(labs):
        c = ab.cell(4, 3 + j, lab)
        c.font = BOLD
        c.fill = SFILL
        ab.column_dimensions[L(3 + j)].width = 13
    bpcol = ["D", "E", "F", "G", "I"]     # mar/23..mar/26, set/26 em Hist_BP
    flcol = ["D", "E", "F", "G", "H"]     # Hist_DRE / Hist_DFC
    ann = [1, 1, 1, 1, 2]                 # anualização do 1S

    def bp(cd, j):
        return f"Hist_BP!{bpcol[j]}{H[('BP', cd)]}"

    def dre(cd, j):
        return f"(Hist_DRE!{flcol[j]}{H[('DRE', cd)]}*{ann[j]})"

    def dfc(lab, j):
        return f"(N(Hist_DFC!{flcol[j]}{H[('DFC', lab)]})*{ann[j]})"

    A = {}
    r = 5

    def arow(key, label, f, fmt=BI, bold=False):
        nonlocal r
        ab.cell(r, 2, label).font = BOLD if bold else Font()
        for j in range(5):
            c = ab.cell(r, 3 + j, f(j))
            c.number_format = fmt
        A[key] = r
        r += 1

    def aref(key, j):
        return f"{L(3+j)}{A[key]}"

    band(ab, r, "Resultado e geração de caixa", 2, 7); r += 1
    arow("rec", "Receita líquida", lambda j: f"={dre('3.01', j)}")
    arow("ebit", "EBIT contábil", lambda j: f"={dre('3.05', j)}")
    arow("da", "(+) D&A", lambda j: f"={dfc('Depreciação e amortização', j)}")
    arow("oth", "(+) Outras despesas operacionais (impairments e baixas)", lambda j: f"=-{dre('3.04.05', j)}")
    arow("othi", "(-) Outras receitas operacionais (ganhos não recorrentes)", lambda j: f"=-{dre('3.04.04', j)}")
    arow("ebitda16", "EBITDA recorrente aproximado (pós-IFRS 16)", lambda j: f"={aref('ebit',j)}+{aref('da',j)}+{aref('oth',j)}+{aref('othi',j)}")
    arow("lease0", "(-) Arrendamentos pagos (principal + juros)", lambda j: f"={dfc('Arrendamentos (principal + juros)', j)}")
    arow("ebitda", "EBITDA recorrente aproximado (pré-IFRS 16)", lambda j: f"={aref('ebitda16',j)}+{aref('lease0',j)}", bold=True)
    arow("mg", "Margem EBITDA", lambda j: f"={aref('ebitda',j)}/{aref('rec',j)}", PCT)
    arow("cfo", "Caixa das operações (CFO)", lambda j: f"={dfc('Caixa líquido das atividades operacionais', j)}")
    arow("capex", "Capex (imobilizado + plantio)", lambda j: f"={dfc('Imobilizado e intangível', j)}+{dfc('Ativos biológicos (plantio)', j)}")
    arow("int", "Juros pagos", lambda j: f"={dfc('Juros pagos (empréstimos)', j)}")
    arow("fcf", "Fluxo de caixa livre após capex, arrendamentos e juros", lambda j: f"={aref('cfo',j)}+{aref('capex',j)}+{aref('lease0',j)}+{aref('int',j)}", bold=True)
    arow("ni", "Lucro líquido", lambda j: f"={dre('3.11', j)}")
    r += 1
    band(ab, r, "Estrutura de capital", 2, 7); r += 1
    arow("debt", "Dívida bruta (empréstimos e financiamentos)", lambda j: f"={bp('2.01.04', j)}+{bp('2.02.01', j)}")
    arow("cash", "Caixa + caixa restrito", lambda j: f"={bp('1.01.01', j)}+{bp('1.01.08.03.01', j)}")
    arow("nd", "Dívida líquida", lambda j: f"={aref('debt',j)}-{aref('cash',j)}", bold=True)
    arow("st", "% da dívida no curto prazo", lambda j: f"={bp('2.01.04', j)}/{aref('debt',j)}", PCT)
    arow("ndx", "Dívida líquida / EBITDA", lambda j: f"=IF({aref('ebitda',j)}>0,{aref('nd',j)}/{aref('ebitda',j)},\"n.m.\")", X)
    arow("cov", "EBITDA / juros pagos", lambda j: f"=IF({aref('int',j)}<0,-{aref('ebitda',j)}/{aref('int',j)},\"n.m.\")", X)
    arow("pl", "Patrimônio líquido", lambda j: f"={bp('2.03', j)}", bold=True)
    arow("ndpl", "Dívida líquida / PL", lambda j: f"=IF({aref('pl',j)}>0,{aref('nd',j)}/{aref('pl',j)},\"PL negativo\")", X)
    r += 1
    band(ab, r, "Passivos que funcionam como dívida (fora da dívida bruta)", 2, 7); r += 1
    arow("forn", "Fornecedores (inclui convênios / risco sacado)", lambda j: f"={bp('2.01.02', j)}")
    arow("conv", "Fluxo de convênios com fornecedores no período", lambda j: f"={dfc('Convênios com fornecedores (risco sacado)', j)}")
    arow("adv", "Fluxo de adiantamentos de clientes no período", lambda j: f"={dfc('Adiantamentos de clientes', j)}")
    arow("deriv", "Derivativos líquidos (passivo − ativo)", lambda j: f"=N({bp('2.01.05.02.04', j)})-N({bp('1.01.08.03.02', j)})-N({bp('1.02.01.10.04', j)})")
    r += 1
    band(ab, r, "Liquidez e capital de giro", 2, 7); r += 1
    arow("lc", "Liquidez corrente", lambda j: f"={bp('1.01', j)}/{bp('2.01', j)}", "0.00")
    arow("ls", "Liquidez seca", lambda j: f"=({bp('1.01', j)}-{bp('1.01.04', j)}-{bp('1.01.05', j)})/{bp('2.01', j)}", "0.00")
    arow("pmr", "Prazo de recebimento (dias de receita)", lambda j: f"={bp('1.01.03', j)}/{aref('rec',j)}*365", "0")
    arow("pme", "Prazo de estoques (dias de receita)", lambda j: f"={bp('1.01.04', j)}/{aref('rec',j)}*365", "0")
    arow("pmp", "Prazo de fornecedores (dias de receita)", lambda j: f"={bp('2.01.02', j)}/{aref('rec',j)}*365", "0")
    arow("cc", "Ciclo de caixa (dias)", lambda j: f"={aref('pmr',j)}+{aref('pme',j)}-{aref('pmp',j)}", "0", bold=True)
    r += 1
    band(ab, r, "Qualidade dos ativos", 2, 7); r += 1
    arow("trib", "Tributos a recuperar (CP + LP)", lambda j: f"={bp('1.01.06', j)}+N({bp('1.02.01.10.03', j)})")
    arow("dta", "IR/CS diferido ativo", lambda j: f"=N({bp('1.02.01.07', j)})")
    arow("bio", "Ativos biológicos", lambda j: f"={bp('1.01.05', j)}")
    arow("ppe", "Imobilizado + intangível", lambda j: f"={bp('1.02.03', j)}+{bp('1.02.04', j)}")
    arow("hfs", "Ativos mantidos para venda", lambda j: f"=N({bp('1.02.01.10.01', j)})")
    r += 1
    band(ab, r, "Altman Z'' (mercados emergentes)", 2, 7); r += 1
    arow("x1", "X1 = capital de giro / ativo", lambda j: f"=({bp('1.01', j)}-{bp('2.01', j)})/{bp('1', j)}", "0.00")
    arow("x2", "X2 = (PL − capital social) / ativo", lambda j: f"=({bp('2.03', j)}-{bp('2.03.01', j)})/{bp('1', j)}", "0.00")
    arow("x3", "X3 = EBIT / ativo", lambda j: f"={aref('ebit',j)}/{bp('1', j)}", "0.00")
    arow("x4", "X4 = PL / passivo exigível", lambda j: f"={bp('2.03', j)}/({bp('2.01', j)}+{bp('2.02', j)})", "0.00")
    arow("z", "Z'' = 3,25 + 6,56·X1 + 3,26·X2 + 6,72·X3 + 1,05·X4", lambda j: f"=3.25+6.56*{aref('x1',j)}+3.26*{aref('x2',j)}+6.72*{aref('x3',j)}+1.05*{aref('x4',j)}", "0.00", bold=True)
    arow("zz", "Zona (>2,6 segura · 1,1–2,6 cinzenta · <1,1 distress)", lambda j: f"=IF({aref('z',j)}>2.6,\"segura\",IF({aref('z',j)}>1.1,\"cinzenta\",\"distress\"))", "@")
    r += 1
    band(ab, r, "Leitura", 2, 7); r += 1
    notes = [
        "1. A crise foi de liquidez antes de ser de solvência: convênios com fornecedores (risco sacado, R$ 9,5 bi em FY26) e adiantamentos de clientes "
        "(R$ 8,5 bi em FY25-26) se desfizeram após os rebaixamentos, um aperto de ~R$ 20 bi que não aparece na dívida bruta. Para crédito, esses passivos são dívida.",
        "2. A dívida líquida subiu de ~R$ 30 bi (mar/23) para ~R$ 57 bi (set/26) e o EBITDA recorrente pré-IFRS 16 caiu de ~R$ 13 bi para ~R$ 7,4 bi em FY25-26: alavancagem de 6,2x em FY25 e 8,2x em FY26.",
        "3. O PL passou de +R$ 18 bi para −R$ 11,5 bi (impairments de R$ 12,5 bi e baixa do IR diferido em FY26). Os créditos tributários (R$ ~11 bi, "
        "PIS/COFINS) viraram o principal ativo não operacional; a monetização deles compõe o EBITDA da Combustíveis (R$ 1,6-2,1 bi/ano não caixa).",
        "4. O fluxo de caixa livre consolidado é negativo desde FY25: a Energia consome caixa (capex de ~R$ 5 bi/ano de manutenção de canavial) e a Distribuição gera.",
        "5. O Z'' ficou em zona segura até FY25 e só caiu para distress em FY26: o indicador atrasou porque o capital de giro financiado por fornecedores (convênios) inflava a liquidez. A melhora do 1S27 vem da margem de pico da Distribuição (R$ 483/m³), não de melhora estrutural.",
        "6. No 1S27 os juros dos créditos sujeitos estão suspensos pela RE: a cobertura EBITDA/juros desse período não é comparável.",
    ]
    for t in notes:
        c = ab.cell(r, 2, t)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ab.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        ab.row_dimensions[r].height = 42
        r += 1

    # ------------------------------------------------------------------------------- Ponte pro forma
    pf = wb.create_sheet("Ponte_PF")
    title(pf, "Ponte da dívida: set/26 (CVM) → closing pro forma (31/03/2027)", "R$ bilhões")
    pf.column_dimensions["B"].width = 62
    for c, w in zip("CDEF", (13, 13, 13, 60)):
        pf.column_dimensions[c].width = w
    for j, h in enumerate(["Consolidado", "Combustíveis", "Energia", "Nota"]):
        c = pf.cell(4, 3 + j, h)
        c.font = HDR
        c.fill = HFILL
    acc = {}
    nm = lambda cur: f"({N['w_usd']}+{N['w_brl']}+{N['w_eur']})"
    fac_rsa = (f"({N['w_usd']}*(1+{N['c_rsa_usd']})^YEARFRAC({N['d_filing']},{N['d_close']},1)+{N['w_brl']}*(1+{N['cdi_acc']}+{N['s_rsa_brl']})^YEARFRAC({N['d_filing']},{N['d_close']},1)"
               f"+{N['w_eur']}*(1+{N['c_rsa_eur']})^YEARFRAC({N['d_filing']},{N['d_close']},1))/{nm(0)}")
    fac_resa = (f"({N['w_usd']}*(1+{N['c_resa_usd']})^YEARFRAC({N['d_filing']},{N['d_close']},1)+{N['w_brl']}*(1+{N['cdi_acc']}+{N['s_resa_brl']})^YEARFRAC({N['d_filing']},{N['d_close']},1)"
                f"+{N['w_eur']}*(1+{N['c_resa_eur']})^YEARFRAC({N['d_filing']},{N['d_close']},1))/{nm(0)}")
    keys = ["debt_set", "claims", "units", "rsa", "resa", "prep", "ns", "gross", "cash", "nd"]
    rw = {k: 5 + i for i, k in enumerate(keys)}
    lines = [
        ("debt_set", "Dívida bruta set/26 (CVM)", f"=Hist_BP!I{H[('BP','2.01.04')]}+Hist_BP!I{H[('BP','2.02.01')]}", None, None, "Inclui créditos sujeitos acruados e dívida não sujeita"),
        ("claims", "Memo: créditos sujeitos extintos (valor no pedido)", f"={N['claims']}", None, None, "Novação (cl. 3.2)"),
        ("units", "Memo: parcela convertida em units (45%)", f"={N['claims']}*{N['a_units']}", None, None, "Vira capital da Raízen S.A."),
        ("rsa", "Títulos RSA no closing (face com juros desde o pedido)", f"=D{rw['rsa']}", f"={N['claims']}*{N['a_rsa']}*{fac_rsa}", 0, "cl. 3.2.1.3"),
        ("resa", "Títulos RESA no closing (face com juros desde o pedido)", f"=E{rw['resa']}", 0, f"={N['claims']}*{N['a_resa']}*{fac_resa}", "cl. 3.2.2"),
        ("prep", "(-) Pré-pagamento RESA ao par", f"=E{rw['prep']}", 0, f"=-{N['prepay']}", "Fato relevante 23/11/26"),
        ("ns", "Dívida não sujeita", f"=D{rw['ns']}+E{rw['ns']}", f"={N['ns_comb']}", f"={N['ns_en']}", "Blowout mai/26"),
        ("gross", "Dívida bruta pro forma", f"=SUM(C{rw['rsa']}:C{rw['ns']})", f"=SUM(D{rw['rsa']}:D{rw['ns']})", f"=SUM(E{rw['rsa']}:E{rw['ns']})",
         "Blowout: ~R$ 30,8 bi (Comb.) e ~R$ 17,0 bi (Energia, antes do pré-pagamento)"),
        ("cash", "(-) Caixa no closing", f"=-({N['cash_cons']}-{N['prepay']})", f"=-({N['cash_cons']}-{N['cash_en']}-{N['prepay']}*{N['prepay_sa']})",
         f"=-({N['cash_en']}-{N['prepay']}*(1-{N['prepay_sa']}))", "Caixa de 26'27 (blowout out/26) dividido entre as entidades"),
        ("nd", "Dívida líquida pro forma", f"=C{rw['gross']}+C{rw['cash']}", f"=D{rw['gross']}+D{rw['cash']}", f"=E{rw['gross']}+E{rw['cash']}", "Polo: ~R$ 22 bi na Raízen S.A."),
    ]
    acc = {}
    for key, lab, cons, comb, en, note in lines:
        rr = rw[key]
        pf.cell(rr, 2, lab).font = BOLD if key in ("gross", "nd", "debt_set") else Font()
        for j, f in enumerate([cons, comb, en]):
            if f is not None:
                pf.cell(rr, 3 + j, f).number_format = BI
        pf.cell(rr, 6, note).font = GREY
        acc[key] = rr
    rr = rw["nd"] + 2
    pf.cell(rr, 2, "Memo: dívida contábil set/26 − créditos sujeitos − dívida não sujeita (acúmulo contábil pós-pedido e outros)").font = GREY
    pf.cell(rr, 3, f"=C{rw['debt_set']}-C{rw['claims']}-C{rw['ns']}").number_format = BI
    PF = {k: v for k, v in acc.items()}

    # ------------------------------------------------------------------------------- Projeções por entidade
    def projection(sheet, ent):
        ps = wb.create_sheet(sheet)
        is_c = ent == "C"
        title(ps, ("Raízen Combustíveis (Raízen S.A.): " if is_c else "Raízen Energia: ") + "três demonstrações e cascata dos títulos " + ("RSA" if is_c else "RESA"),
              "Anual por ano-safra; juros sobre saldos de abertura (sem circularidade). Coluna D = balanço pro forma no closing.")
        ps.column_dimensions["B"].width = 58
        ps.column_dimensions["C"].width = 3
        for col in range(C0, CY[-1] + 1):
            ps.column_dimensions[L(col)].width = 10.5
        year_header(ps, 4)
        X = {}
        spec = []

        def row(key, label, fn, fmt=BI, bold=False, open_val=None, fill=None):
            spec.append(("row", key, label, fn, fmt, bold, open_val, fill))

        def sec(t):
            spec.append(("sec", t))

        def x(key, col):
            return f"{L(col)}{X[key]}"

        def xp(key, col):          # valor do ano anterior (ou abertura)
            return f"{L(col-1)}{X[key]}"

        cdi = lambda col: pr("cdi", col)
        if is_c:
            coupon = lambda col: f"(({N['w_usd']}*{N['c_rsa_usd']}+{N['w_brl']}*({cdi(col)}+{N['s_rsa_brl']})+{N['w_eur']}*{N['c_rsa_eur']})/({N['w_usd']}+{N['w_brl']}+{N['w_eur']}))"
            mat1, mat2 = 4, 6     # FY32 e FY34 (índices em CY)
        else:
            coupon = lambda col: f"(({N['w_usd']}*{N['c_resa_usd']}+{N['w_brl']}*({cdi(col)}+{N['s_resa_brl']})+{N['w_eur']}*{N['c_resa_eur']})/({N['w_usd']}+{N['w_brl']}+{N['w_eur']}))"
            mat1, mat2 = 5, 7     # FY33 e FY35

        # ---- DRE
        sec("DRE")
        if is_c:
            row("vol", "Volume (mi m³)", lambda i, col: f"={pr('vol', col)}")
            row("margin", "Margem EBITDA (R$/m³)", lambda i, col: f"={pr('margin', col)}", "0")
            row("ebitda", "EBITDA ajustado (pré-IFRS 16)", lambda i, col: f"={x('vol',col)}*{x('margin',col)}/1000", bold=True)
            row("ga", "(-) G&A corporativo não alocado", lambda i, col: f"=-{pr('ga', col)}")
        else:
            row("ebitda", "EBITDA ajustado (pré-IFRS 16)", lambda i, col: f"={pr('ebitda_en', col)}", bold=True)
            row("ga", "(-) Efeitos adversos / forfaiting / adiantamentos (despesa caixa)", lambda i, col: f"=-{pr('adv', col)}")
        row("da", "(-) Depreciação e amortização", lambda i, col: f"=-{pr('da' if is_c else 'da_en', col)}")
        row("ebit", "EBIT", lambda i, col: f"={x('ebitda',col)}+{x('ga',col)}+{x('da',col)}", bold=True)
        row("int_t", "(-) Juros dos títulos " + ("RSA" if is_c else "RESA") + " (caixa + PIK)",
            lambda i, col: f"=-({x('int_cash',col)}+{x('pik',col)})")
        row("int_ns", "(-) Juros da dívida não sujeita", lambda i, col: f"=-{xp('ns',col)}*{N['r_ns_comb' if is_c else 'r_ns_en']}")
        row("int_rv", "(-) Juros do revolver", lambda i, col: f"=-{xp('rev',col)}*({cdi(col)}+{N['rev_spread']})")
        row("fin_inc", "(+) Receita financeira (CDI sobre caixa de abertura)", lambda i, col: f"={xp('cash',col)}*{cdi(col)}")
        row("ebt", "Lucro antes do IR", lambda i, col: f"={x('ebit',col)}+{x('int_t',col)}+{x('int_ns',col)}+{x('int_rv',col)}+{x('fin_inc',col)}", bold=True)
        row("tax", "(-) IR/CS (caixa)", lambda i, col: f"=-{pr('tax' if is_c else 'tax_en', col)}")
        row("ni", "Lucro líquido", lambda i, col: f"={x('ebt',col)}+{x('tax',col)}", bold=True)
        spec.append(("blank",))

        # ---- Fluxo de caixa
        sec("Fluxo de caixa")
        if is_c:
            row("cr", "(-) Créditos fiscais reconhecidos no EBITDA (não caixa)", lambda i, col: f"=-{pr('credits', col)}")
        else:
            row("cr", "(-) Itens não caixa no EBITDA", lambda i, col: "=0")
        row("dwc", "(-) Investimento em capital de giro", lambda i, col: f"=-{pr('dwc' if is_c else 'dwc_en', col)}")
        row("cfo", "Fluxo de caixa operacional", lambda i, col: f"={x('ebitda',col)}+{x('ga',col)}+{x('cr',col)}+{x('dwc',col)}+{x('tax',col)}", bold=True)
        row("capex", "(-) Capex (manutenção + expansão)",
            lambda i, col: f"=-({pr('capex_m' if is_c else 'capex_en', col)}+{pr('capex_e' if is_c else 'capex_en_e', col)})")
        row("sales", "(+) Venda de ativos", lambda i, col: f"={pr('sales_c' if is_c else 'sales_en', col)}")
        row("fcff", "Fluxo de caixa livre para a firma (FCFF)", lambda i, col: f"={x('cfo',col)}+{x('capex',col)}+{x('sales',col)}", bold=True)
        row("int_paid", "(-) Juros pagos em caixa (títulos + não sujeita + revolver)",
            lambda i, col: f"=-{x('int_cash',col)}+{x('int_ns',col)}+{x('int_rv',col)}")
        row("fin_inc2", "(+) Receita financeira", lambda i, col: f"={x('fin_inc',col)}")
        row("ns_am", "(-) Amortização da dívida não sujeita", lambda i, col: f"=-MIN({xp('ns',col)},{pr('ns_am' if is_c else 'ns_am_en', col)})")
        row("due", "(-) Vencimento programado dos títulos",
            lambda i, col: f"=-({0.5 if i == mat1 else (1 if i == mat2 else 0)})*({xp('tit',col)}+{x('pik',col)})")
        row("asw", "(-) Pré-pagamento obrigatório (venda de ativos)", lambda i, col: f"=-MIN({xp('tit',col)}+{x('pik',col)}+{x('due',col)},{N['asset_sweep']}*{x('sales',col)})")
        row("cb", "Caixa antes de revolver e sweep", lambda i, col: f"={xp('cash',col)}+{x('fcff',col)}+{x('int_paid',col)}+{x('fin_inc2',col)}+{x('ns_am',col)}+{x('due',col)}+{x('asw',col)}")
        mc = N["minc_comb" if is_c else "minc_en"]
        cap = N["rev_cap_comb" if is_c else "rev_cap_en"]
        row("draw", "(+) Saque do revolver (limitado a dívida bruta ≤ teto × EBITDA)",
            lambda i, col: f"=MIN(MAX(0,{cap}*{x('ebitda',col)}-({xp('tit',col)}+{x('pik',col)}+{x('due',col)}+{x('asw',col)})-({xp('ns',col)}+{x('ns_am',col)})-{xp('rev',col)}),MAX(0,{mc}-{x('cb',col)}))")
        row("unpaid", "Vencimento não pago (falta de liquidez)", lambda i, col: f"=MIN(-{x('due',col)},MAX(0,{mc}-{x('cb',col)}-{x('draw',col)}))", fill=None)
        row("ca", "Caixa após revolver", lambda i, col: f"={x('cb',col)}+{x('draw',col)}+{x('unpaid',col)}")
        if is_c:
            row("thr", "Limite do cash sweep (R$ 3,5 bi × IPCA + 6 meses de juros)",
                lambda i, col: f"=MAX({mc},{N['sweep_comb']}*{pr('ipca_f', col)}+0.5*{x('int_cash',col)})")
        else:
            row("thr", "Limite do cash sweep (Anexo I + 6 meses de juros caixa)",
                lambda i, col: f"=MAX({mc},{pr('thr_en', col)}+0.5*{x('int_cash',col)})")
        row("rv_rep", "(-) Amortização do revolver", lambda i, col: f"=-MIN({xp('rev',col)}+{x('draw',col)},MAX(0,{x('ca',col)}-{mc}))")
        row("sweep", "(-) Cash sweep para os títulos (ao par)",
            lambda i, col: f"=-MIN({xp('tit',col)}+{x('pik',col)}+{x('due',col)}+{x('asw',col)},MAX(0,{x('ca',col)}+{x('rv_rep',col)}-{x('thr',col)}))")
        row("dcash", "Variação de caixa", lambda i, col: f"={x('cash',col)}-{xp('cash',col)}", bold=True)
        spec.append(("blank",))

        # ---- Balanço
        sec("Balanço patrimonial")
        cash0 = f"=-Ponte_PF!{'D' if is_c else 'E'}{PF['cash']}"
        row("cash", "Caixa", lambda i, col: f"={x('ca',col)}+{x('rv_rep',col)}+{x('sweep',col)}", open_val=cash0)
        noa0 = f"={N['noa_comb' if is_c else 'noa_en']}"
        row("noa", "Ativo operacional líquido (imobilizado, intangível, capital de giro, créditos)",
            lambda i, col: f"={xp('noa',col)}-{x('capex',col)}+{x('da',col)}-{x('dwc',col)}-{x('cr',col)}-{x('sales',col)}",
            open_val=noa0)
        row("ta", "Ativo total", lambda i, col: f"={x('cash',col)}+{x('noa',col)}", bold=True, open_val=lambda: f"={L(C0)}{X['cash']}+{L(C0)}{X['noa']}")
        tit0 = f"=Ponte_PF!{'D' if is_c else 'E'}{PF['rsa' if is_c else 'resa']}" + ("" if is_c else f"+Ponte_PF!E{PF['prep']}")
        row("tit", "Títulos " + ("RSA" if is_c else "RESA"),
            lambda i, col: f"={xp('tit',col)}+{x('pik',col)}+{x('due',col)}+{x('unpaid',col)}+{x('asw',col)}+{x('sweep',col)}", open_val=tit0)
        row("ns", "Dívida não sujeita", lambda i, col: f"={xp('ns',col)}+{x('ns_am',col)}", open_val=f"={N['ns_comb' if is_c else 'ns_en']}")
        row("rev", "Revolver / refinanciamento", lambda i, col: f"={xp('rev',col)}+{x('draw',col)}+{x('rv_rep',col)}", open_val=0)
        row("debt", "Dívida bruta", lambda i, col: f"={x('tit',col)}+{x('ns',col)}+{x('rev',col)}", bold=True,
            open_val=lambda: f"={L(C0)}{X['tit']}+{L(C0)}{X['ns']}+{L(C0)}{X['rev']}")
        row("eq", "Patrimônio líquido", lambda i, col: f"={xp('eq',col)}+{x('ni',col)}",
            open_val=lambda: f"={L(C0)}{X['ta']}-{L(C0)}{X['debt']}")
        row("chk", "Checagem: ativo − dívida − PL (deve ser zero)", lambda i, col: f"=ROUND({x('ta',col)}-{x('debt',col)}-{x('eq',col)},6)", "0.000000")
        spec.append(("blank",))

        # ---- Títulos (juros) e indicadores
        sec("Títulos " + ("RSA" if is_c else "RESA") + ": juros e fluxo ao credor")
        row("cpn", "Cupom médio ponderado (a.a.)", lambda i, col: f"={coupon(col)}", "0.00%")
        if is_c:
            row("pikf", "PIK no ano? (1/0)", lambda i, col: "=0", "0")
        else:
            row("pikf", "PIK no ano? (1/0) · 3 primeiros anos", lambda i, col: f"=IF(AND({N['pik_on']}=1,{i}<3),1,0)", "0")
        row("pik", "Juros capitalizados (PIK, cupom + 2%)", lambda i, col: f"=IF({x('pikf',col)}=1,{xp('tit',col)}*({x('cpn',col)}+{N['pik_prem']}),0)")
        row("int_cash", "Juros pagos em caixa", lambda i, col: f"=IF({x('pikf',col)}=1,0,{xp('tit',col)}*{x('cpn',col)})")
        row("flow", "Fluxo ao credor (juros + amortização + pré-pagamentos)",
            lambda i, col: f"={x('int_cash',col)}-{x('due',col)}-{x('unpaid',col)}-{x('asw',col)}-{x('sweep',col)}", bold=True)
        row("term", "(+) Recovery do saldo remanescente no fim do horizonte",
            lambda i, col: (f"={x('tit',col)}*{N['rec_def']}" if i == len(CY) - 1 else "=0"))
        if is_c:
            ylab = f"(({N['w_usd']}*({N['y_rsa_usd']}+{N['s_ycomb']})+{N['w_brl']}*({cdi(C0+1)}+{N['ys_rsa_brl']}+{N['s_ycomb']})+{N['w_eur']}*({N['y_rsa_eur']}+{N['s_ycomb']}))/({N['w_usd']}+{N['w_brl']}+{N['w_eur']}))"
        else:
            ylab = f"(({N['w_usd']}*{N['y_resa_usd']}+{N['w_brl']}*{N['y_resa_brl']}+{N['w_eur']}*{N['y_resa_eur']})/({N['w_usd']}+{N['w_brl']}+{N['w_eur']}))"
        spec.append(("single", "y", "Yield exigido (ponderado por moeda)", lambda: f"={ylab}", "0.00%", False))
        row("df", "Fator de desconto", lambda i, col: f"=1/(1+${L(C0)}${X['y']})^{i+1}", "0.0000")
        row("pv", "Valor presente", lambda i, col: f"=({x('flow',col)}+{x('term',col)})*{x('df',col)}")
        spec.append(("single", "val", "Valor dos títulos no closing (VP, teto na face: resgatável ao par)",
                     lambda: f"=MIN(SUM({L(CY[0])}{X['pv']}:{LC}{X['pv']}),{L(C0)}{X['tit']})", BI, True))
        spec.append(("single", "px", "Preço implícito (% da face no closing)", lambda: f"={L(C0)}{X['val']}/{L(C0)}{X['tit']}", PCT, False))
        spec.append(("blank",))

        sec("Indicadores de crédito")
        row("lev", "Dívida líquida / EBITDA", lambda i, col: f"=({x('debt',col)}-{x('cash',col)})/{x('ebitda',col)}", MULT)
        row("icov", "EBITDA / juros totais", lambda i, col: f"=IF(({x('int_cash',col)}+{x('pik',col)}-{x('int_ns',col)}-{x('int_rv',col)})>0,{x('ebitda',col)}/({x('int_cash',col)}+{x('pik',col)}-{x('int_ns',col)}-{x('int_rv',col)}),\"n.m.\")", MULT)
        row("fcfds", "FCFF / serviço da dívida programado", lambda i, col: f"={x('fcff',col)}/MAX(0.001,-{x('int_paid',col)}-{x('ns_am',col)}-{x('due',col)})", MULT)
        row("flag", "Alerta: vencimento não pago ou caixa abaixo do mínimo",
            lambda i, col: f"=IF(OR({x('unpaid',col)}>0.0001,{x('cash',col)}<{mc}-0.0001),\"ALERTA\",\"ok\")", "@")
        # ---- passada 1: numerar linhas; passada 2: escrever
        r_ = 5
        for it in spec:
            if it[0] in ("row", "single"):
                X[it[1]] = r_
            r_ += 1
        r_ = 5
        for it in spec:
            if it[0] == "sec":
                band(ps, r_, it[1])
            elif it[0] == "row":
                _, key, label, fn, fmt, bold, open_val, fill = it
                ps.cell(r_, 2, label).font = BOLD if bold else Font()
                if open_val is not None:
                    c = ps.cell(r_, C0, open_val() if callable(open_val) else open_val)
                    c.number_format = fmt
                    c.fill = SFILL
                for i, col in enumerate(CY):
                    c = ps.cell(r_, col, fn(i, col))
                    c.number_format = fmt
                    if bold:
                        c.font = BOLD
            elif it[0] == "single":
                _, key, label, fn, fmt, bold = it
                ps.cell(r_, 2, label).font = BOLD if bold else Font()
                c = ps.cell(r_, C0, fn())
                c.number_format = fmt
                c.fill = GFILL
                if bold:
                    c.font = BOLD
            r_ += 1
        return ps, X

    pc_, XC = projection("Proj_Combustiveis", "C")
    pe_, XE = projection("Proj_Energia", "E")

    # ------------------------------------------------------------------------------- Recovery (SOTP integrado)
    rc = wb.create_sheet("Recovery")
    title(rc, "Recovery por R$ 1,00 de crédito sujeito (Opção A), integrado às projeções", "R$ bilhões")
    rc.column_dimensions["B"].width = 64
    for c, w in zip("CDE", (13, 13, 70)):
        rc.column_dimensions[c].width = w
    S = {}
    r = [4]

    def ln(key, label, f, fmt=BI, bold=False, note=""):
        rc.cell(r[0], 2, label).font = BOLD if bold else Font()
        c = rc.cell(r[0], 3, f)
        c.number_format = fmt
        if bold:
            c.font = BOLD
        if note:
            rc.cell(r[0], 5, note).font = GREY
        S[key] = f"Recovery!$C${r[0]}"
        r[0] += 1

    def sec(t):
        band(rc, r[0], t, 2, 5)
        r[0] += 1

    D = L(C0)
    sec("1. Títulos RSA (Raízen Combustíveis)")
    ln("rsa_face", "Face no closing", f"=Proj_Combustiveis!{D}{XC['tit']}", note="Ponte_PF")
    ln("rsa_val", "Valor (VP dos fluxos projetados, teto na face)", f"=Proj_Combustiveis!{D}{XC['val']}", bold=True)
    ln("rsa_px", "Preço implícito", f"=Proj_Combustiveis!{D}{XC['px']}", PCT)
    r[0] += 1
    sec("2. Títulos RESA (Raízen Energia)")
    ln("resa_face", "Face no closing (após pré-pagamento)", f"=Proj_Energia!{D}{XE['tit']}")
    ln("resa_val", "Valor (VP dos fluxos projetados)", f"=Proj_Energia!{D}{XE['val']}", note="Inclui PIK, cash sweep do Anexo I e inadimplência se faltar caixa no vencimento")
    ln("resa_px", "Preço implícito", f"=Proj_Energia!{D}{XE['px']}", PCT, note="Polo: 47% do par")
    ln("prepay", "(+) Pré-pagamento recebido ao par", f"={N['prepay']}")
    ln("resa_tot", "Valor total RESA", f"={S['resa_val']}+{S['prepay']}", bold=True)
    r[0] += 1
    sec("3. Units Raízen S.A.")
    ln("sh_cred", "Ações dos credores (bi)", f"={N['claims']}*{N['a_units']}/{N['px_conv']}")
    ln("stake", "Participação dos credores", f"={S['sh_cred']}/({S['sh_cred']}+({N['shell']}+{N['agua']})/{N['px_conv']}+{N['sh_exist']})", PCT, note="Polo: 81,8%")
    ln("ebitda_v", "EBITDA de valuation (FY28E)", f"=Proj_Combustiveis!{L(CY[0])}{XC['ebitda']}-{N['credits_adj']}*{pr('credits', CY[0])}",
       note="Toggle em Inputs exclui os créditos fiscais não caixa")
    ln("mult", "EV/EBITDA (cenário)", f"={N['s_mult']}", X)
    ln("ev", "EV (múltiplo)", f"={S['ebitda_v']}*{S['mult']}")
    ln("nd", "Dívida líquida no closing (balanço pro forma)", f"=Ponte_PF!D{PF['nd']}")
    ln("eq", "Equity Raízen S.A.", f"=MAX(0,{S['ev']}-{S['nd']})")
    ln("eq_cred", "Parcela dos credores", f"={S['eq']}*{S['stake']}", bold=True)
    tv = f"Proj_Combustiveis!{LC}{XC['ebitda']}*{S['mult']}"
    ln("ev_dcf", "Conferência: EV por DCF (FCFF FY28-35 + valor terminal a múltiplo, WACC)",
       f"=NPV({N['wacc']},Proj_Combustiveis!{L(CY[0])}{XC['fcff']}:{LC}{XC['fcff']})+{tv}/(1+{N['wacc']})^8",
       note="FCFF já desconta os créditos não caixa e o G&A; a diferença para o EV por múltiplo mede o otimismo do múltiplo")
    r[0] += 1
    sec("4. Ações Raízen Energia")
    ln("en_cred", "Parcela dos credores", f"={N['eq_en']}*{S['stake']}", bold=True)
    r[0] += 1
    sec("5. Recovery (% do crédito)")
    rc.cell(r[0], 3, "R$ bi").font = BOLD
    rc.cell(r[0], 4, "% crédito").font = BOLD
    r[0] += 1
    first = r[0]
    for lab, k in [("Títulos RSA", "rsa_val"), ("Equity Raízen S.A. (credores)", "eq_cred"), ("Títulos RESA (incl. pré-pagamento)", "resa_tot"), ("Equity Raízen Energia", "en_cred")]:
        rc.cell(r[0], 2, lab)
        rc.cell(r[0], 3, f"={S[k]}").number_format = BI
        rc.cell(r[0], 4, f"=C{r[0]}/{N['claims']}").number_format = PCT
        r[0] += 1
    rc.cell(r[0], 2, "Recovery total").font = BOLD
    rc.cell(r[0], 3, f"=SUM(C{first}:C{r[0]-1})").number_format = BI
    c = rc.cell(r[0], 4, f"=C{r[0]}/{N['claims']}")
    c.number_format = PCT
    c.font = BOLD
    c.fill = GFILL
    S["rec"] = f"Recovery!$D${r[0]}"
    S["rec_bi"] = f"Recovery!$C${r[0]}"
    r[0] += 1
    rc.cell(r[0], 2, "Memo: Polo Capital")
    rc.cell(r[0], 4, 0.75).number_format = PCT
    r[0] += 2
    sec("6. Retorno ao preço de compra")
    ln("px", "Preço de compra (% do crédito)", f"={N['price']}", PCT)
    ln("moic", "MOIC no closing", f"={S['rec']}/{S['px']}", X)
    ln("carry", "Carry do pacote após o closing", f"=({S['rsa_val']}*Proj_Combustiveis!{D}{XC['y']}+{S['resa_val']}*Proj_Energia!{D}{XE['y']}+{S['prepay']}*{pr('cdi', CY[0])}+{S['eq_cred']}*{N['ke']})/{S['rec_bi']}", PCT)
    ln("irr12", "TIR com saída 12 meses após o closing", f"=({S['moic']}*(1+{S['carry']}))^(1/(YEARFRAC({N['d_buy']},{N['d_close']},1)+1))-1", PCT)
    ln("irr24", "TIR com saída 24 meses após o closing", f"=({S['moic']}*(1+{S['carry']})^2)^(1/(YEARFRAC({N['d_buy']},{N['d_close']},1)+2))-1", PCT, bold=True)
    ln("pmax", "Preço máximo para TIR de 25% a.a. (saída em 24 meses)", f"={S['rec']}*(1+{S['carry']})^2/1.25^(YEARFRAC({N['d_buy']},{N['d_close']},1)+2)", PCT, bold=True)
    r[0] += 1
    sec("7. Alertas da projeção")
    ln("al_c", "Combustíveis: anos com alerta", f"=COUNTIF(Proj_Combustiveis!{L(CY[0])}{XC['flag']}:{LC}{XC['flag']},\"ALERTA\")", "0")
    ln("al_e", "Energia: anos com alerta", f"=COUNTIF(Proj_Energia!{L(CY[0])}{XE['flag']}:{LC}{XE['flag']},\"ALERTA\")", "0")
    ln("rv_c", "Combustíveis: pico do revolver (refinanciamento)", f"=MAX(Proj_Combustiveis!{L(CY[0])}{XC['rev']}:{LC}{XC['rev']})")
    ln("rv_e", "Energia: pico do revolver (refinanciamento)", f"=MAX(Proj_Energia!{L(CY[0])}{XE['rev']}:{LC}{XE['rev']})")
    ln("un_e", "Energia: principal RESA não pago no horizonte", f"=SUM(Proj_Energia!{L(CY[0])}{XE['unpaid']}:{LC}{XE['unpaid']})")
    ln("chk", "Checagem dos balanços (soma dos desvios)", f"=SUMPRODUCT(ABS(Proj_Combustiveis!{L(CY[0])}{XC['chk']}:{LC}{XC['chk']}))+SUMPRODUCT(ABS(Proj_Energia!{L(CY[0])}{XE['chk']}:{LC}{XE['chk']}))", "0.000000")

    # ------------------------------------------------------------------------------- Painel
    pn = wb.create_sheet("Painel", 1)
    title(pn, "Painel", "Resultados do cenário ativo (Inputs!C5) e dos quatro cenários do modelo completo")
    pn.column_dimensions["B"].width = 50
    pn.column_dimensions["C"].width = 14
    items = [("Cenário ativo", f"=INDEX({{\"Pessimista\",\"Base\",\"Otimista\",\"Plano Cia.\"}},{N['scn']})", "@"),
             ("Recovery total (% do crédito)", f"={S['rec']}", PCT),
             ("   Títulos RSA", f"={S['rsa_val']}/{N['claims']}", PCT),
             ("   Equity Raízen S.A.", f"={S['eq_cred']}/{N['claims']}", PCT),
             ("   Títulos RESA (incl. pré-pagamento)", f"={S['resa_tot']}/{N['claims']}", PCT),
             ("Dívida líquida Raízen S.A. no closing (R$ bi)", f"={S['nd']}", BI),
             ("DL/EBITDA Raízen S.A. FY28", f"=Proj_Combustiveis!{L(CY[0])}{XC['lev']}", X),
             ("DL/EBITDA Raízen Energia FY28", f"=Proj_Energia!{L(CY[0])}{XE['lev']}", X),
             ("Preço implícito RSA / RESA", f"=TEXT({S['rsa_px']},\"0%\")&\" / \"&TEXT({S['resa_px']},\"0%\")", "@"),
             ("Pico de refinanciamento (Comb. / Energia, R$ bi)", f"=TEXT({S['rv_c']},\"0.0\")&\" / \"&TEXT({S['rv_e']},\"0.0\")", "@"),
             ("Principal RESA não pago no horizonte (R$ bi)", f"={S['un_e']}", BI),
             ("Preço de compra", f"={N['price']}", PCT),
             ("TIR (saída 24m após o closing)", f"={S['irr24']}", PCT),
             ("Preço máximo para TIR de 25%", f"={S['pmax']}", PCT),
             ("Checagem dos balanços", f"=IF({S['chk']}<0.001,\"ok\",\"ERRO\")", "@")]
    for i, (lab, f, fmt) in enumerate(items, start=4):
        pn.cell(i, 2, lab)
        c = pn.cell(i, 3, f)
        c.number_format = fmt
    pn["C5"].fill = GFILL
    pn["C5"].font = BOLD

    # ------------------------------------------------------------------------------- Sensibilidade
    se = wb.create_sheet("Sensibilidade")
    title(se, "Sensibilidade do recovery: margem × múltiplo",
          "Equity recalculado em forma fechada (EBITDA FY28 × múltiplo − DL do closing); títulos mantidos no valor do cenário ativo.")
    se.column_dimensions["B"].width = 26
    margins = [150, 180, 210, 240, 270, 300]
    mults = [5.0, 5.5, 6.0, 6.5, 7.0]
    se.cell(4, 2, "Margem (R$/m³) \\ EV/EBITDA").font = BOLD
    for j, mu in enumerate(mults):
        c = se.cell(4, 3 + j, mu)
        c.number_format = X
        c.font = BOLD
        c.fill = SFILL
        se.column_dimensions[L(3 + j)].width = 10
    for i, mg in enumerate(margins):
        c = se.cell(5 + i, 2, mg)
        c.font = BOLD
        c.fill = SFILL
        for j in range(len(mults)):
            se.cell(5 + i, 3 + j,
                    f"=({S['rsa_val']}+{S['resa_tot']}+{S['en_cred']}+{S['stake']}*MAX(0,($B{5+i}*Proj_Combustiveis!{L(CY[0])}{XC['vol']}/1000-{N['credits_adj']}*{pr('credits', CY[0])})*{L(3+j)}$4-{S['nd']}))/{N['claims']}").number_format = PCT
    top = 13
    se.cell(top, 2, "TIR (saída 24m) por preço de compra × recovery").font = BOLD
    recs = [0.55, 0.60, 0.65, 0.70, 0.75, 0.80]
    prices = [0.50, 0.55, 0.58, 0.60, 0.65]
    se.cell(top + 1, 2, "Preço \\ Recovery").font = BOLD
    for j, rv in enumerate(recs):
        c = se.cell(top + 1, 3 + j, rv)
        c.number_format = PCT
        c.fill = SFILL
        c.font = BOLD
    for i, pv in enumerate(prices):
        c = se.cell(top + 2 + i, 2, pv)
        c.number_format = PCT
        c.fill = SFILL
        c.font = BOLD
        for j in range(len(recs)):
            se.cell(top + 2 + i, 3 + j, f"=({L(3+j)}${top+1}*(1+{S['carry']})^2/$B{top+2+i})^(1/(YEARFRAC({N['d_buy']},{N['d_close']},1)+2))-1").number_format = PCT

    # ------------------------------------------------------------------------------- Cenarios
    sc = wb.create_sheet("Cenarios")
    title(sc, "Cenários do modelo completo e recovery ponderado",
          "Resultados gerados pelo script rodando o modelo inteiro em cada cenário (LibreOffice). Pesos em azul.")
    sc.column_dimensions["B"].width = 44
    heads = ["Pessimista", "Base", "Otimista", "Plano Cia.", "Plano cai"]
    for j, h in enumerate(heads):
        c = sc.cell(4, 3 + j, h)
        c.font = HDR
        c.fill = HFILL
        sc.column_dimensions[L(3 + j)].width = 13
    weights = [0.20, 0.50, 0.15, 0.10, 0.05]
    sc.cell(5, 2, "Peso")
    for j, w in enumerate(weights):
        c = sc.cell(5, 3 + j, w)
        c.font = BLUE
        c.fill = YFILL
        c.number_format = PCT
    snap_labels = ["Recovery total", "Títulos RSA", "Equity Raízen S.A.", "Títulos RESA", "DL Raízen S.A. no closing (R$ bi)",
                   "Preço RESA (% face)", "Principal RESA não pago (R$ bi)", "Pico revolver Energia (R$ bi)"]
    for i, lab in enumerate(snap_labels):
        sc.cell(6 + i, 2, lab)
        for j in range(4):
            v = snapshots[j][i] if snapshots else None
            c = sc.cell(6 + i, 3 + j, v)
            c.number_format = PCT if i in (0, 1, 2, 3, 5) else BI
    c = sc.cell(6, 7, f"={N['rec_stress']}")
    c.number_format = PCT
    c.fill = YFILL
    sc.cell(15, 2, "Recovery esperado (ponderado)").font = BOLD
    c = sc.cell(15, 3, "=SUMPRODUCT(C5:G5,C6:G6)")
    c.number_format = PCT
    c.font = BOLD
    c.fill = GFILL
    sc.cell(16, 2, "Soma dos pesos")
    sc.cell(16, 3, "=SUM(C5:G5)").number_format = PCT
    sc.cell(17, 2, "MOIC ao preço de compra")
    sc.cell(17, 3, f"=C15/{N['price']}").number_format = X
    sc.cell(18, 2, "TIR esperada (saída 24m, carry do cenário ativo)")
    sc.cell(18, 3, f"=(C17*(1+{S['carry']})^2)^(1/(YEARFRAC({N['d_buy']},{N['d_close']},1)+2))-1").number_format = PCT
    sc.cell(19, 2, "Perda se o plano cair (vs. preço)")
    sc.cell(19, 3, f"=G6/{N['price']}-1").number_format = PCT
    if not snapshots:
        sc.cell(21, 2, "Resultados por cenário vazios: rode o script com o LibreOffice instalado.").font = Font(color="C00000")

    # ------------------------------------------------------------------------------- Mercado
    mk = wb.create_sheet("Mercado")
    title(mk, "Papéis em circulação (ANBIMA, nov/26)", "Mesmo pacote por R$ 1,00 de crédito: preço relevante = PU indicativo ÷ crédito por título no pedido (Anexo D)")
    hdr = ["Papel", "Emissor / devedor", "Tipo", "Remuneração", "Vencimento", "PU PAR atual", "PU indicativo", "% PU PAR atual",
           "Crédito por título em 10/03/26 (Anexo D)", "Preço / crédito", "MOIC no recovery do cenário"]
    for j, h in enumerate(hdr):
        c = mk.cell(4, 2 + j, h)
        c.font = HDR
        c.fill = HFILL
        c.alignment = Alignment(wrap_text=True)
    mk.row_dimensions[4].height = 45
    for j, wdt in enumerate([14, 22, 11, 16, 12, 13, 13, 11, 18, 11, 12]):
        mk.column_dimensions[L(2 + j)].width = wdt
    papers = [
        ("RAIZ13", "Raízen S.A.", "Deb. 12.431", "IPCA + 6,4879%", "15/09/2034", 1101.320938, 631.354045),
        ("RAIZ14", "Raízen S.A.", "Debênture", "DI + 1,30%", "15/07/2030", 1022.539537, 631.498731),
        ("RAIZ23", "Raízen S.A.", "Deb. 12.431", "IPCA + 6,4794%", "15/09/2039", 1101.278379, 586.452762),
        ("RESA14", "Raízen Energia", "Deb. 12.431", "IPCA + 3,5390%", "15/11/2029", 1439.259274, 799.743701),
        ("RESA15", "Raízen Energia", "Deb. 12.431", "IPCA + 5,80%", "15/06/2030", 1424.198058, 747.276721),
        ("RESA17", "Raízen Energia", "Deb. 12.431", "IPCA + 5,9219%", "15/03/2029", 1252.919167, 712.168912),
        ("RESA27", "Raízen Energia", "Deb. 12.431", "IPCA + 5,9645%", "15/03/2032", 1253.415070, 678.279170),
        ("CRA019000GT", "Raízen Energia (Opea)", "CRA", "IPCA + 4,04%", "16/03/2099", None, 789.68969369),
        ("CRA019003V2", "Raízen Energia (Opea)", "CRA", "100% DI", "16/07/2029", None, 587.53996555),
        ("CRA019003V3", "Raízen Energia (Opea)", "CRA", "IPCA + 3,602%", "16/07/2029", None, 808.34357848),
        ("CRA020001P7", "Raízen Energia (True)", "CRA", "IPCA + 5,40%", "15/06/2027", None, 747.59787282),
        ("CRA020001P8", "Raízen Energia (True)", "CRA", "IPCA + 5,80%", "17/06/2030", None, 798.55179075),
        ("CRA022008NB", "Raízen Energia (Opea)", "CRA", "IPCA + 6,5885%", "16/08/2032", None, 653.99034785),
        ("CRA022008ND", "Raízen Energia (Opea)", "CRA", "IPCA + 6,7382%", "17/08/2037", None, 671.18759754),
        ("CRA02300JR5", "Raízen Energia (Opea)", "CRA", "IPCA + 6,0081%", "15/10/2030", None, None),
        ("CRA02300JR6", "Raízen Energia (Opea)", "CRA", "IPCA + 0,0%", "17/10/2033", None, None),
        ("CRA02300JR7", "Raízen Energia (Opea)", "CRA", "Pré 12,2874%", "17/10/2033", None, None),
    ]
    for i, p in enumerate(papers, start=5):
        for j, v in enumerate(p):
            c = mk.cell(i, 2 + j, v)
            if j >= 5 and v is not None:
                c.font = BLUE
                c.number_format = "#,##0.00"
        mk.cell(i, 9, f'=IF(AND(ISNUMBER(G{i}),ISNUMBER(H{i})),H{i}/G{i},"-")').number_format = PCT
        mk.cell(i, 10).fill = YFILL
        mk.cell(i, 11, f'=IF(AND(ISNUMBER(H{i}),ISNUMBER(J{i})),H{i}/J{i},"-")').number_format = PCT
        mk.cell(i, 12, f'=IF(ISNUMBER(K{i}),{S["rec"]}/K{i},"-")').number_format = X
    n = 5 + len(papers) + 1
    for t in ["O PU PAR atual da ANBIMA não serve de denominador: o crédito foi fixado em 10/03/26 (cl. 2.2).",
              "Debêntures 12.431: na parcela RESA recebem 'Novos Instrumentos RESA' a IPCA + 9%, preservando o benefício fiscal.",
              "CRAs: o crédito sujeito é o lastro contra a Raízen Energia; conferir despesas e fundo de reserva do patrimônio separado."]:
        mk.cell(n, 2, "• " + t)
        n += 1

    # ------------------------------------------------------------------------------- Polo (réplica)
    sp = wb.create_sheet("SOTP_Polo")
    title(sp, "Réplica do caso-base da Polo Capital (nov/26)")
    sp.column_dimensions["B"].width = 50
    vals = [("Créditos sujeitos", 65.7), ("Títulos novos Distribuição (valor)", 28.3), ("Títulos novos Energia (47% × 11,5)", "=0.47*11.5"),
            ("EBITDA Distribuição 2027", 6.4), ("EV/EBITDA", 6.0), ("Valor de mercado Raízen S.A.", 19.1), ("Participação dos credores", 0.818)]
    for i, (lab, v) in enumerate(vals, start=4):
        sp.cell(i, 2, lab)
        c = sp.cell(i, 3, v)
        c.font = BLUE
    sp.cell(12, 2, "Recovery (Polo: 75,0%)").font = BOLD
    c = sp.cell(12, 3, "=(C5+C6+C9*C10)/C4")
    c.number_format = PCT
    c.fill = GFILL
    sp.cell(13, 2, "Dívida líquida implícita (EV − market cap)")
    sp.cell(13, 3, "=C7*C8-C9").number_format = BI

    # ------------------------------------------------------------------------------- Pendências
    pdx = wb.create_sheet("Pendencias")
    title(pdx, "Pendências, premissas provisórias e reconciliações")
    pdx.column_dimensions["B"].width = 4
    pdx.column_dimensions["C"].width = 150
    items = [
        "Anexo D (créditos por título na data do pedido): define o preço por R$ de crédito de cada papel (aba Mercado) e o mix de moedas.",
        "Divisão do caixa entre Raízen S.A. e Raízen Energia no closing (Exhibit 5.4 não define): input Inputs 'Caixa alocado à Raízen Energia'.",
        "Ativo operacional líquido por entidade: provisório, afeta só o PL contábil das projeções (não afeta o recovery).",
        "EBITDA da Energia no blowout inclui a Argentina (vendida em set/26): o haircut do cenário cobre esse efeito e a piora de out/26.",
        "Créditos fiscais não caixa no EBITDA da Combustíveis (R$ 1,6-2,1 bi/ano): o múltiplo de mercado aplicado ao EBITDA cheio pode superestimar o equity; ver toggle e DCF de conferência.",
        "Cenário 'plano cai': substituir o recovery provisório de 35% por cascata de liquidação/RJ por entidade.",
        "Fatos relevantes de set-nov/26 (eleição de opções, aumento de capital privado, pré-pagamento): download pela CVM truncado.",
        "PU PAR dos CRAs e termos de securitização.",
        "Taxas exigidas USD/EUR e custo do equity: premissas Vision a validar com comparáveis (bonds de Vibra, Ultrapar, Cosan; distressed LatAm).",
    ]
    for i, t in enumerate(items, start=4):
        pdx.cell(i, 2, i - 3)
        pdx.cell(i, 3, t).alignment = Alignment(wrap_text=True)

    for wsx in wb.worksheets:
        wsx.sheet_view.showGridLines = False
    return wb


def recalc(path, outdir):
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir, path],
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, check=True)
    return os.path.join(outdir, os.path.basename(path))


def read_outputs(path):
    wb = load_workbook(path, data_only=True)
    rc = wb["Recovery"]
    vals = {}
    for row in rc.iter_rows(min_row=4, max_col=4):
        lab = row[1].value
        if lab:
            vals[lab.strip()] = (row[2].value, row[3].value)
    claims = 65.14
    rec = [v for k, v in vals.items() if k == "Recovery total"][0][1]
    rsa = vals["Títulos RSA"][1]
    eq = vals["Equity Raízen S.A. (credores)"][1]
    resa = vals["Títulos RESA (incl. pré-pagamento)"][1]
    nd = vals["Dívida líquida no closing (balanço pro forma)"][0]
    px = vals["Preço implícito"][0] if "Preço implícito" in vals else None
    resa_px = None
    for row in rc.iter_rows(min_row=4, max_col=3):
        if row[1].value == "Preço implícito":
            resa_px = row[2].value      # a última ocorrência é a RESA
    unpaid = vals["Energia: principal RESA não pago no horizonte"][0]
    rv = vals["Energia: pico do revolver (refinanciamento)"][0]
    chk = vals["Checagem dos balanços (soma dos desvios)"][0]
    return [rec, rsa, eq, resa, nd, resa_px, unpaid, rv], chk


if __name__ == "__main__":
    snaps = None
    if shutil.which("soffice"):
        tmp = tempfile.mkdtemp()
        snaps = []
        for k in (1, 2, 3, 4):
            p = os.path.join(tmp, f"scn{k}.xlsx")
            build(selector=k).save(p)
            outd = os.path.join(tmp, f"out{k}")
            os.makedirs(outd, exist_ok=True)
            vals, chk = read_outputs(recalc(p, outd))
            print(f"cenário {k}: recovery={vals[0]:.4f} checagem={chk}")
            snaps.append(vals)
    build(selector=2, snapshots=snaps).save(OUT)
    print("ok", OUT)
