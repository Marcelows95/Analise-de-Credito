"""Extrai as demonstrações financeiras de uma companhia aberta dos dados abertos da CVM (DFP e ITR).

Uso:
    python3 cvm_demonstracoes.py --cnpj 33.453.598/0001-23 --pasta <pasta_com_zips_extraidos> --saida raizen_cvm.csv

A pasta deve conter os CSVs extraídos de
    https://dados.cvm.gov.br/dados/CIA_ABERTA/DOC/DFP/DADOS/dfp_cia_aberta_AAAA.zip
    https://dados.cvm.gov.br/dados/CIA_ABERTA/DOC/ITR/DADOS/itr_cia_aberta_AAAA.zip

Saída: CSV longo (fonte, demonstracao, dt_ini, dt_fim, cd_conta, ds_conta, valor em R$ mil), com a versão mais recente de
cada documento e apenas o exercício "ÚLTIMO" (o período corrente de cada entrega).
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
    a = ap.parse_args()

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


if __name__ == "__main__":
    main()
