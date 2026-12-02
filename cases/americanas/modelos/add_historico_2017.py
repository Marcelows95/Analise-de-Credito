"""Americanas: insere 2017A-2020A no modelo ajustado pelo usuário (base: modelos/base/Vision_Brazil_-_Americanas_modelo_v2_ajustado.xlsx).

- Todas as colunas a partir de D andam 4 posições para a direita (fórmulas traduzidas; nada do arquivo do usuário é reescrito).
- Novas colunas D-G = 2017A-2020A:
    · linhas com fórmula na coluna de 2021A: mesma fórmula replicada;
    · linhas com dado na coluna de 2021A: dado do período (três demonstrações: ../dados/americanas_3s_bruto.csv pelo mapeamento de
      build_historico_3s.py; premissas: notas explicativas em ../dados/americanas_notas_dre.csv);
    · linhas de variação (fórmula só a partir de 2022A): fórmula replicada para 2018A-2021A.
- Fonte: B2W Companhia Digital (mesmo CNPJ da Americanas S.A. até a reestruturação de 2021), DFP de cada ano pela entrega mais recente
  (2017 reapresentado na DFP 2018); balanço de 31/12/2020 reapresentado na DFP 2022 (saldo de abertura de 2021 após a fraude).

Uso: python3 add_historico_2017.py [--base arquivo.xlsx] [--out saida.xlsx]
"""
import argparse
import copy
import csv
import os
import shutil
import sys
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "ferramentas"))
sys.path.insert(0, HERE)
from vision_xlsx import recalc  # noqa: E402
import build_historico_3s as H  # noqa: E402

BASE = os.path.join(HERE, "base", "Vision_Brazil_-_Americanas_modelo_v2_ajustado.xlsx")
NOTAS = os.path.join(HERE, "..", "dados", "americanas_notas_dre.csv")
OUT = os.path.join(HERE, "Vision_Brazil_-_Americanas_modelo_v3.xlsx")
NEW = ["2017", "2018", "2019", "2020"]
SHIFT = 4

# linhas de premissas com dado das notas (rótulo no início da linha -> item ou função dos itens)
PREM = {"Receita bruta (líquida de devoluções)": lambda n, y: n[("rb_bruta", y)] + n[("devol", y)],
        "Memo: devoluções e descontos": lambda n, y: -n[("devol", y)] / n[("rb_bruta", y)],
        "(-) Tributos sobre vendas e serviços": "trib", "Despesas com pessoal": "pessoal", "Outras despesas (honorários": "outras_desp",
        "Despesas e serviços com operações comerciais": "comerciais", "Depreciação e amortização (nas despesas)": "da_nat",
        "Rendimento de caixa e aplicações": "rf_tvm", "Descontos financeiros obtidos": "rf_desc", "Outras receitas financeiras": "rf_outras",
        "Juros de empréstimos, debêntures": "df_juros", "Encargos de arrendamento": "df_arr", "Outras despesas financeiras": "df_outras"}


def load_notas():
    return {(r["item"], r["periodo"]): float(r["valor_rs_mm"]) for r in csv.DictReader(open(NOTAS, encoding="utf-8"))}


def row_keys(ws):
    """Linha do arquivo -> (demonstração, chave do modelo) para as linhas de dado das três demonstrações (pela ordem dos rótulos)."""
    blocks, cur = {}, None
    for r in range(1, ws.max_row + 1):
        lab = str(ws.cell(r, 2).value or "").strip()
        if lab.startswith("1. Demonstração do resultado"):
            cur = "DRE"
        elif lab.startswith("2. Balanço patrimonial"):
            cur = "BP"
        elif lab.startswith("3. Demonstração dos fluxos de caixa"):
            cur = "DFC"
        if cur:
            blocks.setdefault(cur, []).append(r)
    seqs = {"DRE": [("DRE", k, lab) for k, lab, *_ in H.DRE],
            "BP": [("BPA", k, lab) for s in ("AC", "ANC") for k, lab, *_ in H.BPA[s]] + [("BPP", k, lab) for s in ("PC", "PNC", "PL") for k, lab, *_ in H.BPP[s]],
            "DFC": [("DFC", k, lab) for s in ("OP", "INV", "FIN") for k, lab, *_ in H.DFC[s]]}
    out = {}
    for blk, rows in blocks.items():
        seq, i = seqs[blk], 0
        for r in rows:
            lab = str(ws.cell(r, 2).value or "").strip()
            v = ws.cell(r, 4).value
            if blk == "DRE" and lab == "EBIT publicado":
                out[r] = ("REP", "DRE", "ebit")
                continue
            if blk == "DRE" and lab == "Lucro líquido publicado":
                out[r] = ("REP", "DRE", "ll")
                continue
            if not isinstance(v, (int, float)):
                continue
            for j in range(i, len(seq)):
                if seq[j][2] == lab:
                    out[r] = ("VAL",) + seq[j][:2]
                    i = j + 1
                    break
    return out


def build(base, out):
    vals, rep, alt, best, unm = H.load()
    N = load_notas()
    bw = load_workbook(base)
    bs = bw.active
    wb = Workbook()
    ws = wb.active
    ws.title = bs.title
    keys = row_keys(bs)

    # 1) cópia deslocada
    for row in bs.iter_rows(min_row=1, max_row=bs.max_row):
        for c in row:
            if c.value is None and not c.has_style:
                continue
            col = c.column + (SHIFT if c.column >= 4 else 0)
            nc = ws.cell(c.row, col)
            v = c.value
            if isinstance(v, str) and v.startswith("="):
                v = Translator(v, origin=c.coordinate).translate_formula(f"{CL(col)}{c.row}")
            nc.value = v
            if c.has_style:
                nc.font, nc.fill, nc.border = copy.copy(c.font), copy.copy(c.fill), copy.copy(c.border)
                nc.number_format, nc.alignment = c.number_format, copy.copy(c.alignment)
    for k, dim in bs.column_dimensions.items():
        idx = dim.min if dim.min else None
        letter = k
        from openpyxl.utils import column_index_from_string as CI
        n = CI(letter)
        ws.column_dimensions[CL(n + SHIFT if n >= 4 else n)].width = dim.width
    for n in range(4, 4 + SHIFT):
        ws.column_dimensions[CL(n)].width = bs.column_dimensions["D"].width or 11

    # 2) novas colunas D-G
    filled, missing = 0, []
    for r in range(1, bs.max_row + 1):
        old_d, old_e = bs.cell(r, 4), bs.cell(r, 5)
        lab = str(bs.cell(r, 2).value or "").strip()
        for i, y in enumerate(NEW):
            col = 4 + i
            cell = ws.cell(r, col)
            if old_d.has_style:
                cell.font, cell.fill, cell.border = copy.copy(old_d.font), copy.copy(old_d.fill), copy.copy(old_d.border)
                cell.number_format, cell.alignment = old_d.number_format, copy.copy(old_d.alignment)
            v = old_d.value
            if r == 3:
                cell.value = f"{y}A"
            elif isinstance(v, str) and v.startswith("="):
                src = ws.cell(r, 4 + SHIFT).value                       # fórmula de 2021A já deslocada
                cell.value = Translator(src, origin=f"{CL(4 + SHIFT)}{r}").translate_formula(f"{CL(col)}{r}")
            elif isinstance(v, (int, float)):
                val = None
                if r in keys:
                    kind, q, k = keys[r]
                    if kind == "REP":
                        val = rep.get((q, y, k))
                    else:
                        val = vals.get((q, y, k), 0.0)
                else:
                    for pre, item in PREM.items():
                        if lab.startswith(pre):
                            try:
                                val = item(N, y) if callable(item) else N[(item, y)]
                            except KeyError:
                                val = None
                            break
                    else:
                        missing.append((r, lab))
                if val is not None:
                    cell.value = round(val, 1) if abs(val) >= 1 else round(val, 4)
                    filled += 1
            elif v is None and isinstance(old_e.value, str) and old_e.value.startswith("=") and i >= 1:
                src = ws.cell(r, 5 + SHIFT).value                       # fórmula de 2022A já deslocada
                cell.value = Translator(src, origin=f"{CL(5 + SHIFT)}{r}").translate_formula(f"{CL(col)}{r}")
        # variação de 2021A contra 2020A (antes sem base)
        if old_d.value is None and isinstance(old_e.value, str) and old_e.value.startswith("=") and "taxa implícita" not in lab:
            h = ws.cell(r, 4 + SHIFT)
            h.value = Translator(ws.cell(r, 5 + SHIFT).value, origin=f"{CL(5 + SHIFT)}{r}").translate_formula(f"{CL(4 + SHIFT)}{r}")
            if old_e.has_style:
                h.font, h.number_format = copy.copy(old_e.font), old_e.number_format

    ws["B4"] = ("Realizado: 2017A-3T26 · Projetado: 4T26E-2031E (fundo cinza) · 2017A-2020A: B2W Companhia Digital (antecessora jurídica; "
                "só o digital); 2021A inclui o varejo físico da LASA a partir de jun/21; balanço de 2020 reapresentado na DFP 2022")
    ws.freeze_panes = bs.freeze_panes
    ws.sheet_view.showGridLines = bs.sheet_view.showGridLines
    ws.sheet_view.zoomScale = bs.sheet_view.zoomScale
    for r, d in bs.row_dimensions.items():
        if d.height:
            ws.row_dimensions[r].height = d.height
    wb.save(out)
    if shutil.which("soffice"):
        tmp = tempfile.mkdtemp()
        shutil.copy(recalc(out, tmp), out)
        shutil.rmtree(tmp, ignore_errors=True)
    return filled, missing


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--base", default=BASE)
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    filled, missing = build(a.base, a.out)
    print("ok", a.out, "| células preenchidas:", filled, "| linhas de dado sem fonte:", missing)
