"""Americanas: memória de cálculo do recovery dos credores financeiros na RJ de 2023 (pedido em 19/01/2023).

Uma aba, de cima para baixo: premissas com fonte -> créditos por rota -> pacote da Opção II por R$ 1,00 de crédito ->
valor pelo preço do plano (face) e a mercado na entrega -> recovery por rota e médio -> prazos.
Sem taxa de desconto: cada componente vale pelo preço observado (ação após o lock-up, debênture no primeiro negócio do secundário).

Uso: python3 build_memoria_recovery_rj.py [--out ...]
"""
import argparse
import os
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_memoria_recovery_RJ_2023.xlsx")

AN = "Arial Narrow"
NAVY, GRAY, INFILL = "FF0F243E", "FFD9D9D9", "FFFFFFCC"
NUM, NUM2, NUM4, PCT, DATEF = '#,##0;\\(#,##0\\);\\-', '#,##0.00', '0.0000', '0.0%;\\(0.0%\\);\\-', "dd/mm/yyyy"
thin = Side(style="thin", color="FF000000")


def font(kind="calc", bold=False, italic=False, size=11):
    color = {"calc": "FF000000", "input": "FF0066FF", "note": "FF404040", "white": "FFFFFFFF"}[kind]
    return Font(name=AN, size=10 if kind == "note" else size, bold=bold, italic=italic or kind in ("input", "note"), color=color)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=OUT)
    out = ap.parse_args().out
    wb = Workbook()
    ws = wb.active
    ws.title = "Recovery RJ 2023"
    R = {}
    r = 2

    def band(text, navy=True):
        nonlocal r
        for col in range(2, 7):
            ws.cell(r, col).fill = PatternFill("solid", fgColor=NAVY if navy else GRAY)
        ws.cell(r, 2, text).font = font("white" if navy else "calc", bold=True, size=14 if navy else 12)
        r += 1

    def line(key, label, unit, value, kind="calc", fmt=NUM, src=None, bold=False, top=False):
        nonlocal r
        if key:
            R[key] = r
        ws.cell(r, 2, label).font = font(bold=bold)
        ws.cell(r, 3, unit).font = font(italic=True)
        ws.cell(r, 3).alignment = Alignment(horizontal="center")
        if value is not None:
            v = value
            if isinstance(v, str) and v.startswith("="):
                for k in sorted(R, key=len, reverse=True):
                    v = v.replace("{" + k + "}", f"$D${R[k]}")
            c = ws.cell(r, 4, v)
            c.number_format = fmt
            c.font = font(kind, bold=bold)
            c.alignment = Alignment(horizontal="right")
            if kind == "input":
                c.fill = PatternFill("solid", fgColor=INFILL)
                c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            elif top:
                c.border = Border(top=thin)
        if src:
            ws.cell(r, 5, src).font = font("note")
        r += 1

    def gap():
        nonlocal r
        r += 1

    band("Americanas | Memória de cálculo do recovery dos credores financeiros na RJ de 2023")
    ws.cell(r, 2, "R$ milhões, exceto quando indicado. Azul com fundo amarelo = dado de fonte ou premissa; preto = cálculo. "
                  "Sem taxa de desconto: cada componente é avaliado pelo preço observado na entrega.").font = font("note")
    r += 2

    band("1. Créditos financeiros e o que foi entregue (DFP 2024, nota 1.1)", navy=False)
    line("acoes", "Créditos capitalizados em ações (Opção II)", "R$ mm", 12007, "input", src="DFP 2024, nota 1.1 (movimentação da dívida)")
    line("deb", "Créditos trocados por debêntures da 22ª emissão (Opção II)", "R$ mm", 1841, "input", src="DFP 2024, nota 1.1; cl. 6.2.6.3 do plano (R$ 1 de debênture por R$ 1 de crédito)")
    line("recompra", "Créditos recomprados em dinheiro (Opção II)", "R$ mm", 933, "input", src="DFP 2024, nota 1.1; cl. 6.2.6.4")
    line("leilao_pg", "Pagamento do leilão reverso", "R$ mm", 2037, "input", src="DFP 2024, nota 1.1")
    line("leilao_desc", "Desconto no leilão reverso", "%", 0.70, "input", PCT, src="Premissa: o mínimo do plano (cl. 6.2.2). Desconto maior = mais crédito retirado no leilão")
    line("op1_liq", "Opções I e Geral: créditos líquidos do deságio", "R$ mm", 114, "input", src="DFP 2024, nota 1.1")
    line("op1_desc", "Opções I e Geral: deságio médio", "%", 0.75, "input", PCT, src="Premissa: média dos deságios de 70% e 80% das duas opções")
    line("haircut", "Haircut total das dívidas financeiras", "R$ mm", 12203, "input", src="DFP 2024, nota 1.1")
    gap()
    line("leilao_face", "Créditos retirados no leilão reverso (face)", "R$ mm", "={leilao_pg}/(1-{leilao_desc})")
    line("op1_face", "Créditos das Opções I e Geral (face)", "R$ mm", "={op1_liq}/(1-{op1_desc})")
    line("desagio2", "Deságio da Opção II (haircut − leilão − Opções I e Geral)", "R$ mm",
         "={haircut}-({leilao_face}-{leilao_pg})-({op1_face}-{op1_liq})",
         src="A companhia não divulga o deságio da Opção II; sai por diferença do haircut total")
    line("op2_face", "Créditos da Opção II (face, pós-leilão)", "R$ mm", "={acoes}+{deb}+{recompra}+{desagio2}", bold=True, top=True)
    line("total_face", "Créditos financeiros totais (face)", "R$ mm", "={op2_face}+{leilao_face}+{op1_face}", bold=True,
         src="Ordem de grandeza: credores financeiros de ~R$ 30 bi dos ~R$ 43 bi da lista do pedido")
    gap()

    band("2. Pacote da Opção II por R$ 1,00 de crédito (pro rata para todos os credores)", navy=False)
    line("p_acoes", "Pago em ações (cl. 5.1.2)", "R$", "={acoes}/{op2_face}", fmt=NUM4)
    line("p_deb", "Pago em debêntures, R$ 1 por R$ 1 (cl. 6.2.6.3)", "R$", "={deb}/{op2_face}", fmt=NUM4,
         src="Bancos recebem a série prioritária (AMERE2); debenturistas e bondholders, a simples (AMERF2/AMERG2)")
    line("p_cash", "Pago em dinheiro (recompra, cl. 6.2.6.4)", "R$", "={recompra}/{op2_face}", fmt=NUM4)
    line("p_perda", "Deságio (perdido)", "R$", "=1-{p_acoes}-{p_deb}-{p_cash}", fmt=NUM4)
    line(None, "Total", "R$", "={p_acoes}+{p_deb}+{p_cash}+{p_perda}", fmt=NUM4, bold=True, top=True)
    gap()

    band("3. Preços para avaliar o pacote", navy=False)
    line("px_emis", "Preço de emissão das ações novas", "R$/ação", 1.30, "input", NUM2, src="Plano (aumento de capital); R$ 130 após o grupamento de 100:1 de 26/08/2024")
    line("px_lock", "Preço da ação no 1º pregão livre após o lock-up (14/08/2024)", "R$/ação", 0.33, "input", NUM2,
         src="B3, AMER3, antes do grupamento (R$ 33 depois)")
    line("bonus", "Bônus de subscrição por ação nova", "#", "=1/3", "input", NUM4, src="Plano: 1 bônus a cada 3 ações novas")
    line("px_bonus", "Preço de exercício do bônus", "R$/ação", 0.01, "input", NUM2, src="Plano (R$ 1,00 após o grupamento)")
    line("vn_f2", "VN da AMERF2 no início da rentabilidade (25/09/2024)", "R$/deb", 102.18909, "input", NUM4, src="SND/B3")
    line("pu_f2", "PU da curva da AMERF2 em 24/01/2025", "R$/deb", 106.91111806, "input", NUM4, src="SND/B3 (dados/americanas_22a_pu_historico.csv)")
    line("neg_f2", "Primeiro negócio da AMERF2 no secundário (24/01/2025, 7.217 debêntures)", "% do PU", 0.3914, "input", PCT,
         src="B3, negócios do balcão (dados/americanas_22a_negocios_secundario.csv). A AMERE2 não teve negócio representativo: "
             "usa o mesmo preço (conservador para os bancos, que têm prioridade no sweep)")
    line("v_deb", "Valor de mercado de R$ 1,00 de debênture recebida", "R$", "={neg_f2}*{pu_f2}/{vn_f2}", fmt=NUM4,
         src="% do PU × PU ÷ VN inicial: R$ 1 de face na entrega valia ~R$ 0,41 no primeiro negócio")
    gap()

    band("4. Recovery de R$ 1,00 de crédito na Opção II", navy=False)
    ws.cell(r, 4, "Preço do plano").font = font(bold=True)
    ws.cell(r, 5, "A mercado na entrega").font = font(bold=True)
    for col in (4, 5):
        ws.cell(r, col).alignment = Alignment(horizontal="right")
        ws.cell(r, col).border = Border(bottom=thin)
    r += 1
    rows4 = []

    def two(key, label, plan, mkt, bold=False, top=False, unit="R$"):
        nonlocal r
        R[key] = r
        ws.cell(r, 2, label).font = font(bold=bold)
        ws.cell(r, 3, unit).font = font(italic=True)
        ws.cell(r, 3).alignment = Alignment(horizontal="center")
        for col, v in ((4, plan), (5, mkt)):
            for k in sorted(R, key=len, reverse=True):
                if k == key:
                    continue
                v = v.replace("{" + k + "}", f"$D${R[k]}")
            v = v.replace("{COL}", "D" if col == 4 else "E")
            c = ws.cell(r, col, v)
            c.number_format, c.font = NUM4, font(bold=bold)
            c.alignment = Alignment(horizontal="right")
            if top:
                c.border = Border(top=thin)
        rows4.append(r)
        r += 1

    two("n_acoes", "Ações recebidas (quantidade, antes do grupamento)", "={p_acoes}/{px_emis}", "={p_acoes}/{px_emis}", unit="ações")
    two("v_acoes", "Valor das ações", "={p_acoes}", f"=E{r - 1}*{{px_lock}}")
    two("v_bonus", "Valor dos bônus de subscrição (intrínseco)", "=0", f"=E{r - 2}*{{bonus}}*MAX({{px_lock}}-{{px_bonus}},0)")
    two("v_debs", "Valor das debêntures", "={p_deb}", "={p_deb}*{v_deb}")
    two("v_cash", "Dinheiro (recompra)", "={p_cash}", "={p_cash}")
    rt = r
    two("rec2", "Recovery da Opção II", f"=SUM(D{rt - 4}:D{rt - 1})", f"=SUM(E{rt - 4}:E{rt - 1})", bold=True, top=True)
    note = r
    ws.cell(note, 2, "Preço do plano: ação a R$ 1,30 e debênture ao par (é o recovery 'de face' que o plano anuncia). "
                     "A mercado: ação a R$ 0,33 após o lock-up (−75% sobre a emissão), bônus pelo valor intrínseco, "
                     "debênture a ~41% da face no primeiro negócio.").font = font("note")
    r += 2

    band("5. Recovery por rota e médio dos credores financeiros", navy=False)
    hdr = r
    for col, t in ((3, "Créditos (face)"), (4, "Recovery"), (5, "Valor recebido (R$ mm)"), (6, "Forma e prazo")):
        c = ws.cell(r, col, t)
        c.font = font(bold=True)
        c.alignment = Alignment(horizontal="right" if col < 6 else "left")
        c.border = Border(bottom=thin)
    r += 1
    routes = [
        ("Leilão reverso", "={leilao_face}", "=1-{leilao_desc}", "Dinheiro, à vista, com desconto de 70% (mínimo do plano)"),
        ("Opções I e Geral", "={op1_face}", "=1-{op1_desc}", "Nominal; pagamento em prazo longo (o valor presente é menor)"),
        ("Opção II (bancos, debenturistas, bonds)", "={op2_face}", f"=$E${R['rec2']}",
         "A mercado: ações após o lock-up, bônus, debêntures no 1º negócio e recompra"),
    ]
    rr0 = r
    for lab, face, rec, txt in routes:
        ws.cell(r, 2, lab).font = font()
        for col, v, fmt in ((3, face, NUM), (4, rec, PCT)):
            for k in sorted(R, key=len, reverse=True):
                v = v.replace("{" + k + "}", f"$D${R[k]}")
            c = ws.cell(r, col, v)
            c.number_format, c.font = fmt, font()
        c = ws.cell(r, 5, f"=C{r}*D{r}")
        c.number_format, c.font = NUM, font()
        ws.cell(r, 6, txt).font = font("note")
        r += 1
    ws.cell(r, 2, "Total / médio ponderado").font = font(bold=True)
    for col, v, fmt in ((3, f"=SUM(C{rr0}:C{r - 1})", NUM), (5, f"=SUM(E{rr0}:E{r - 1})", NUM), (4, f"=E{r}/C{r}", PCT)):
        c = ws.cell(r, col, v)
        c.number_format, c.font, c.border = fmt, font(bold=True), Border(top=thin)
    R["rec_medio"] = r
    r += 1
    ws.cell(r, 2, "Memória: a Opção II pelo preço do plano").font = font(italic=True)
    c = ws.cell(r, 4, f"=$D${R['rec2']}")
    c.number_format, c.font = PCT, font(italic=True)
    r += 2

    band("6. Prazos", navy=False)
    dates = [("Fato relevante (inconsistências contábeis)", date(2023, 1, 11)), ("Pedido de recuperação judicial", date(2023, 1, 19)),
             ("Aprovação do plano na AGC", date(2023, 12, 19)), ("Homologação do plano", date(2024, 2, 26)),
             ("Emissão das debêntures da 22ª emissão", date(2024, 7, 26)), ("1º pregão livre das ações após o lock-up", date(2024, 8, 14)),
             ("Início da rentabilidade das debêntures (entrega)", date(2024, 9, 25)), ("Primeiro negócio da AMERF2 no secundário", date(2025, 1, 24))]
    d0 = None
    for lab, d in dates:
        ws.cell(r, 2, lab).font = font()
        c = ws.cell(r, 4, d)
        c.number_format, c.font = DATEF, font("input")
        c.fill = PatternFill("solid", fgColor=INFILL)
        if lab.startswith("Pedido"):
            d0 = r
        if d0 and r > d0:
            c = ws.cell(r, 5, f"=ROUND((D{r}-$D${d0})/30.4375,0)")
            c.number_format, c.font = '0" meses após o pedido"', font()
        r += 1
    r += 1
    ws.cell(r, 2, "Leitura: o plano anunciava ~67% de recovery de face para a Opção II; a mercado, na entrega (~19-20 meses após o pedido), "
                  "o pacote valia ~26%. O credor que saiu no leilão reverso recebeu 30% em dinheiro, antes dos demais. "
                  "Fontes: DFP 2024 (nota 1.1), Plano de RJ consolidado (16/07/2024), B3 (AMER3 e negócios da 22ª emissão), SND.").font = font("note")
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 66
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 15
    ws.column_dimensions["E"].width = 22
    ws.column_dimensions["F"].width = 60
    ws.sheet_view.showGridLines = False
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    print("ok", out)


if __name__ == "__main__":
    main()
