"""Extrai as demonstrações financeiras de uma companhia aberta dos dados abertos da CVM (DFP e ITR).

Uso:
    python3 cvm_demonstracoes.py --cnpj 33.453.598/0001-23 --pasta <pasta_com_zips_extraidos> --saida raizen_cvm.csv

A pasta deve conter os CSVs extraídos de
    https://dados.cvm.gov.br/dados/CIA_ABERTA/DOC/DFP/DADOS/dfp_cia_aberta_AAAA.zip
    https://dados.cvm.gov.br/dados/CIA_ABERTA/DOC/ITR/DADOS/itr_cia_aberta_AAAA.zip

Saída: CSV longo (fonte, demonstracao, dt_ini, dt_fim, cd_conta, ds_conta, valor em R$ mil), com a versão mais recente de
cada documento e apenas o exercício "ÚLTIMO" (o período corrente de cada entrega).

Com --comparativos, inclui também o exercício "PENÚLTIMO" (comparativo) de cada entrega e aplica a regra de conflito do roteiro:
para o mesmo período e conta, vale a entrega mais recente (data de referência maior; depois, versão maior). É assim que entram
as reapresentações (ex.: Americanas 2021-22). As divergências entre entregas vão para <saida>_conflitos.csv.
"""
import argparse
import csv
import glob
import os
from collections import defaultdict

DEMOS = ["BPA_con", "BPP_con", "DRE_con", "DFC_MI_con", "DFC_MD_con"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--cnpj", required=True)
    ap.add_argument("--pasta", required=True)
    ap.add_argument("--saida", required=True)
    ap.add_argument("--comparativos", action="store_true", help="inclui o PENÚLTIMO e resolve pela entrega mais recente")
    a = ap.parse_args()
    if a.comparativos:
        return comparativos(a)

    linhas = {}
    for demo in DEMOS:
        for f in sorted(glob.glob(os.path.join(a.pasta, f"*_cia_aberta_{demo}_*.csv"))):
            fonte = "DFP" if os.path.basename(f).startswith("dfp") else "ITR"
            with open(f, encoding="latin1") as fh:
                for r in csv.DictReader(fh, delimiter=";"):
                    if r["CNPJ_CIA"] != a.cnpj or r["ORDEM_EXERC"] != "ÚLTIMO":
                        continue
                    esc = 1 if r["ESCALA_MOEDA"] == "MIL" else 0.001
                    dt_ini = r.get("DT_INI_EXERC", "")
                    chave = (fonte, demo, dt_ini, r["DT_FIM_EXERC"], r["CD_CONTA"])
                    versao = int(r["VERSAO"])
                    if chave in linhas and linhas[chave][0] >= versao:
                        continue
                    linhas[chave] = (versao, r["DS_CONTA"], float(r["VL_CONTA"]) * esc)

    with open(a.saida, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["fonte", "demonstracao", "dt_ini", "dt_fim", "cd_conta", "ds_conta", "valor_rs_mil"])
        for (fonte, demo, ini, fim, cd), (_, ds, v) in sorted(linhas.items(), key=lambda x: (x[0][1], x[0][3], x[0][4])):
            w.writerow([fonte, demo, ini, fim, cd, ds, round(v, 1)])
    print(f"{len(linhas)} linhas -> {a.saida}")


def comparativos(a):
    todos = defaultdict(dict)   # (demo, ini, fim, conta) -> {(dt_refer, versao): (fonte, ds, valor)}
    for demo in DEMOS:
        for f in sorted(glob.glob(os.path.join(a.pasta, f"*_cia_aberta_{demo}_*.csv"))):
            fonte = "DFP" if os.path.basename(f).startswith("dfp") else "ITR"
            with open(f, encoding="latin1") as fh:
                for r in csv.DictReader(fh, delimiter=";"):
                    if r["CNPJ_CIA"] != a.cnpj or r["ORDEM_EXERC"] not in ("ÚLTIMO", "PENÚLTIMO"):
                        continue
                    esc = 1 if r["ESCALA_MOEDA"] == "MIL" else 0.001
                    k = (demo, r.get("DT_INI_EXERC", ""), r["DT_FIM_EXERC"], r["CD_CONTA"])
                    todos[k][(r["DT_REFER"], int(r["VERSAO"]))] = (f"{fonte} {r['DT_REFER']}", r["DS_CONTA"], float(r["VL_CONTA"]) * esc)
    saida, conf = [], []
    for (demo, ini, fim, cd), ents in todos.items():
        chaves = sorted(ents)
        fonte, ds, v = ents[chaves[-1]]
        saida.append([fonte, demo, ini, fim, cd, ds, round(v, 1)])
        for ch in chaves[:-1]:
            f2, _, v2 = ents[ch]
            if abs(v2 - v) > max(1.0, 0.005 * abs(v)):
                conf.append([demo, ini, fim, cd, ds, fonte, round(v, 1), f2, round(v2, 1), round(v - v2, 1)])
    saida.sort(key=lambda x: (x[1], x[3], x[2], x[4]))
    with open(a.saida, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["fonte", "demonstracao", "dt_ini", "dt_fim", "cd_conta", "ds_conta", "valor_rs_mil"])
        w.writerows(saida)
    base = os.path.splitext(a.saida)[0]
    with open(base + "_conflitos.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["demonstracao", "dt_ini", "dt_fim", "cd_conta", "ds_conta", "fonte_usada", "valor_usado", "outra_fonte", "valor_outra", "diferenca"])
        w.writerows(sorted(conf, key=lambda x: (x[0], x[2], x[3])))
    print(f"{len(saida)} linhas -> {a.saida}; {len(conf)} divergências -> {base}_conflitos.csv")


if __name__ == "__main__":
    main()
