"""Americanas: FCO e FCFF trimestrais (1T22 a 3T26) a partir da DFC consolidada da CVM (ITR e DFP).

Entrada: americanas_cvm_dfc_itr_dfp.csv (linhas da Americanas extraídas dos arquivos abertos da CVM,
itr_cia_aberta_DFC_MI_con_2023-2026 e dfp_cia_aberta_DFC_MI_con_2021-2025).
Saída: americanas_fco_fcff_trimestral.csv (R$ milhões).

Regras:
  - última versão de cada documento; cada período acumulado vem do documento mais recente que o traz (reapresentações);
  - trimestre = acumulado do ano − acumulado até o trimestre anterior, tirado do documento do trimestre anterior com o mesmo
    ano de referência (ex.: 6M22 do ITR de jun/23 − 3M22 do ITR de mar/23; 4T25 = DFP 2025 − 9M25 do ITR de set/25);
  - risco sacado é dívida com bancos: sai do FCO (FCO ex-risco sacado), como na dívida bruta do deck;
  - FCFF = FCO ex-risco sacado + juros pagos de empréstimos e debêntures − capex (imobilizado e intangível)
    − arrendamentos (principal); os juros de arrendamento já estão no FCO, então o FCFF é depois do aluguel.
"""
import collections
import csv
import os

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "americanas_cvm_dfc_itr_dfp.csv")
OUT = os.path.join(HERE, "americanas_fco_fcff_trimestral.csv")
CAMPOS = ["fco", "rs_op", "jur_emp", "jur_arr", "capex", "arr", "cgo", "wc"]


def cls(cd, ds):
    ds = ds.lower()
    if cd == "6.01":
        return "fco"
    if cd == "6.01.01":
        return "cgo"
    if cd == "6.01.02":
        return "wc"
    if cd.startswith("6.01.") and "juros" in ds and "empréstimo" in ds and ("pago" in ds or "liquida" in ds):
        return "jur_emp"
    if cd.startswith("6.01.") and "juros" in ds and "arrendamento" in ds:
        return "jur_arr"
    if cd.startswith("6.01.") and "risco sacado" in ds:
        return "rs_op"
    if cd.startswith("6.02.") and cd.count(".") == 2 and ("imobilizado" in ds or "intangível" in ds):
        return "capex"
    if cd.startswith("6.03.") and cd.count(".") == 2 and "arrendamento" in ds:
        return "arr"
    return None


def main():
    rows = list(csv.DictReader(open(SRC, encoding="utf-8"), delimiter=";"))
    ver = collections.defaultdict(int)
    for r in rows:
        k = (r["FONTE"], r["DT_REFER"])
        ver[k] = max(ver[k], int(r["VERSAO"]))
    acc = collections.defaultdict(lambda: collections.defaultdict(float))      # (doc, ini, fim) -> campo
    docs = collections.defaultdict(set)                                       # (ini, fim) -> refs
    for r in rows:
        if int(r["VERSAO"]) != ver[(r["FONTE"], r["DT_REFER"])]:
            continue
        c = cls(r["CD_CONTA"], r["DS_CONTA"])
        if c:
            acc[(r["DT_REFER"], r["DT_INI_EXERC"], r["DT_FIM_EXERC"])][c] += float(r["VL_CONTA"]) / 1000
            docs[(r["DT_INI_EXERC"], r["DT_FIM_EXERC"])].add(r["DT_REFER"])

    def ytd(y, m, ref=None):
        k = (f"{y}-01-01", f"{y}-{m}")
        if k not in docs:
            return None, None
        ref = ref or max(docs[k])
        return acc[(ref, *k)], ref

    out = []
    for y in range(2022, 2027):
        for i, m in enumerate(["03-31", "06-30", "09-30", "12-31"]):
            cur, ref = ytd(y, m)
            if cur is None:
                continue
            if i == 0:
                prev = {}
            else:                                                      # trimestre anterior do documento do mesmo ano de referência
                pm = ["03-31", "06-30", "09-30"][i - 1]
                prev, _ = ytd(y, pm, f"{ref[:4]}-{pm}")
            d = {c: cur.get(c, 0) - prev.get(c, 0) for c in CAMPOS}
            d["fco_ex_rs"] = d["fco"] - d["rs_op"]
            d["fcff"] = d["fco_ex_rs"] - d["jur_emp"] + d["capex"] + d["arr"]
            out.append({"trimestre": f"{i + 1}T{str(y)[2:]}", "doc_ref": ref, **{k: round(v, 1) for k, v in d.items()}})
    with open(OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(out[0]))
        w.writeheader()
        w.writerows(out)
    for o in out:
        print(o["trimestre"], o["doc_ref"], o["fco"], o["fco_ex_rs"], o["fcff"])


if __name__ == "__main__":
    main()
