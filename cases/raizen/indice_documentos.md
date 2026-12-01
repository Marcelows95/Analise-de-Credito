# Raízen: índice de documentos

Os PDFs não são versionados (guardar em `referencias/privado/raizen/`). Origem: **[T]** enviado pelo time; **[CVM]** dados abertos/RAD; **[RI]** site de RI; **[M]** mercado.

| Data | Documento | Origem | Uso | Pontos-chave extraídos |
|---|---|---|---|---|
| 05/06/2026 | Plano de Recuperação Extrajudicial (corpo, 133 p., evento 91) | T | E6, E9 | Opções A/B/C (cl. 3.2–3.4); juros na face desde o pedido; PIK RESA; longstop 31/03/27 (cl. 9.4); governança (cl. 7) |
| 30/07/2026 | Sentença de homologação (6 p.) | T | E6 | Créditos sujeitos de R$ 65,14 bi; intercompany de R$ 33,49 bi; adesão de 81,6%; sem impugnações |
| mai/2026 | Material de blowout (68 p.) | T | E2, E7, E8 | Mercado e informalidade; termos (p. 50–55); business plan por unidade (p. 56–59); alavancagem pós-transação |
| out/2026 | Atualização do blowout (5 p.) | T | E7 | Transação tributária (R$ 22,4 bi → R$ 2,5 bi em caixa); FCF 26'27E de R$ 7,3 bi; caixa final de R$ 18,1 bi |
| 2T26/27 | Planilha de fundamentos do RI | T | E4 | DRE, BP, DFC, dívida por instrumento, dados por segmento |
| nov/2026 | Carta Polo Capital "Raízen: o valor do outro lado da RE" | T | Só referência de mercado (nunca fonte) | SOTP 75%; sensibilidade margem × múltiplo |
| nov/2026 | PUs ANBIMA: 7 debêntures e 9 CRAs (prints) | T/M | E0, E9 | PU PAR e PU indicativo |
| 2026 | Índice IPE CVM (fatos relevantes e comunicados) | CVM | E1, E3 | Cronologia completa de fev a nov/26 |
| FY23-1S27 | DFP e ITR (dados abertos CVM) → `dados/raizen_cvm_dfp_itr.csv` | CVM | E4, E7 | BP, DRE e DFC consolidados |
| jun/2026 | Anexos do plano (55 p.): term sheets RSA/RESA (USD e BRL), Anexo I (cash sweep), reembolso Cosan/Shell, Exhibit 5.4 (segregação) | T | E6, E7, E9 | Garantias, sweep, covenants, resgate ao par, divisão 68/32 da dívida |
| 2026 | Séries BCB: IPCA (SGS 433) e DI (SGS 12) | BCB | E9 | Acúmulo de indexadores desde o pedido |

| 05/06/2026 | Plano de RE completo (275 p.), com Anexo D (lista de créditos sujeitos por credor e emissão) | T | E5, E9 | Crédito total por emissão de debêntures e CRAs; mix de moedas 59,5% USD / 36,0% BRL / 4,6% EUR (PTAX 03/06/26) |

| 1T19-4T25 | Série histórica do RI, versão FY24/25 (resultados segmentados, BP Raízen S.A. e Raízen Energia, DFC, dívida, investimentos) | T | E4, E7 | Ver `dados/raizen_ri_series_trimestrais.csv` (fonte HIST25) |
| 1T19-4T26 | Série histórica do RI, versão FY25/26 (DRE por segmento inclusive Argentina e outros segmentos, volumes, preços, agroindustrial, BP, DFC, dívida, ROACE) | T | E4, E7 | Fonte HIST26; base do histórico do modelo v2 |

> Regra de conflito entre planilhas do RI: vale a do trimestre mais recente (2T27 > série FY25/26 > série FY24/25). Divergências na aba `Conflitos RI` do modelo.

## Pendentes
- Quantidade em circulação de cada debênture e CRA (para crédito por título a partir do Anexo D)
- Fatos relevantes de 30/09, 30/10, 02/11, 06/11 e 23/11/2026: o download pela CVM veio truncado
- PU PAR dos CRAs e termos de securitização
- Lista de credores aderentes (Anexo A) e materiais de eleição
