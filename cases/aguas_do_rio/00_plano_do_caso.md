# Águas do Rio 1 e Águas do Rio 4: plano do caso

## Objetivo
Modelo de três demonstrações com FCFF, separado para cada SPE (Águas do Rio 1 e Águas do Rio 4), com histórico desde 2021 e projeção de 2026 a 2037. O objetivo é avaliar a capacidade de pagamento das debêntures e a alavancagem contra o covenant.

## Arquivos
| Arquivo | Conteúdo |
|---|---|
| `dados/aegea_fundamentos_e_planilhas_3t26.xlsx` | Planilha de fundamentos da Aegea (3T26). É a fonte de todo o histórico. |
| `modelos/build_aguas_do_rio_modelo.py` | Gerador do modelo (openpyxl, fórmulas vivas). |
| `modelos/Vision_Brazil_-_Aguas_do_Rio_1_e_4_modelo_v1.xlsx` | Modelo: abas Leia-me, Macro, Rio 1, Rio 4, Rio 1+4, Testes de custo e Fontes. |

## Fontes
- **Planilha de fundamentos Aegea 3T26.**
  - Operacional, DRE, balanço, DFC, capex e dívida.
  - Cronograma de amortizações (aba Amortizações).
- **ITR 3T26 e DFP 2025 das duas SPEs**, baixados da CVM/RAD (CVM 26735 e 26743). O catálogo de RI da Aegea só lista documentos até o 1T24. Das DFs saíram:
  - compra de água da CEDAE e o desconto de 24,13%;
  - o reajuste publicado em 01/11/2026;
  - a amortização da outorga;
  - os prejuízos fiscais;
  - o covenant.

## Metodologia (resumo)
- **Macro.** IPCA de 2026 = realizado jan–nov (BCB) × dez implícito; 2027 em diante = inflação implícita da curva B3 (TaxaSwap, curva IAS, 14/12/2026). CDI segue como premissa.
- **Volume.**
  - Economias faturadas (água e esgoto) crescem pelo CAGR de dez/24 a set/26.
  - Volume por economia fica constante no nível LTM 3T26.
  - 2022 e 2023 não são comparáveis por causa da revisão cadastral de 2024.
- **Receita.**
  - Receita = volume × tarifa média (9M26).
  - 2027: reajuste publicado de 14,24% (Rio 1) e 12,97% (Rio 4).
  - Depois de 2027: IPCA do ano anterior.
  - Cancelamentos, tributos, perdas e energia seguem o histórico, como pedido.
- **Receita de construção (ICPC 01).**
  - Projetada como capex ÷ (1 − margem de construção 9M26).
  - Custo de construção = capex.
  - O efeito no EBITDA é só a margem (~2% da receita de construção).
  - Os indicadores e o FCFF usam o **EBITDA ex-margem de construção**. O capex entra uma única vez, como saída de caixa.
- **Custos.** A aba "Testes de custo" traz as correlações (trimestral e anual) e o CV dos índices. Classificação adotada:
  - Compra de água CEDAE: R$/m³ produzido × IPCA. O desconto de jan–abr/26 entra só em 2026.
  - Energia: R$/m³ produzido × IPCA.
  - Serviços de terceiros ex-água, materiais e custo de concessão: % da ROL.
  - PECLD: % da receita direta.
  - Pessoal, locação e outros: fixos (9M26 anualizado) × IPCA.
- **Capex.**
  - Média 2024–9M26 em % da ROL até 2033 (meta de universalização).
  - Depois de 2033, só manutenção.
  - Manutenção (proxy) = amortização da infraestrutura existente (ex-outorga) ÷ ROL. O restante é expansão.
- **Dívida.**
  - Amortizações seguem o cronograma da Aegea.
  - Custo = IPCA + juro real implícito do 9M26.
  - Juros em caixa = % pago em caixa no 9M26 × custo nominal calibrado com o IPCA 12m de set/26. A correção monetária acima disso incorpora ao saldo.
- **Funding.** Sem novas captações projetadas. O déficit para manter o caixa mínimo aparece em "Necessidade de funding".
- **IR/CS.** 34%, com compensação de prejuízo fiscal limitada a 30% do lucro tributável.

## Principais resultados (v1, IPCA da curva B3 de 14/12/2026)
| | 2026E | 2027E | 2030E | 2033E |
|---|---|---|---|---|
| DL/EBITDA Rio 1 | 8,6x | 7,3x | 5,9x | 4,1x |
| DL/EBITDA Rio 4 | 6,0x | 5,5x | 5,7x | 4,9x |
| DL/EBITDA Rio 1+4 (covenant 4,0x) | 7,0x | 6,2x | 5,8x | 4,5x |
| ICSD Rio 1+4 | 0,59x | 0,66x | 0,46x | 0,51x |
| Funding acumulado Rio 1 (R$ mi) | 0 | 124 | 1.921 | 3.923 |
| Funding acumulado Rio 4 (R$ mi) | 0 | 0 | 1.402 | 4.389 |

## Pendências
- [x] IPCA: realizado até nov/26 (BCB) e inflação implícita da curva B3 (índice IPCA sintético, arquivo TaxaSwap de 14/12/2026).
- [ ] Validar o CDI (premissa; o DI futuro da B3 implica 13,5% a 14,5% a.a.).
- [ ] Validar o crescimento das economias contra as metas contratuais de universalização.
- [ ] Incluir os desembolsos das linhas BNDES ainda não sacadas (Rio 1 R$ 3,3 bi; Rio 4 R$ 4,8 bi), que devem cobrir boa parte do funding.
- [ ] Modelar o fim do desconto/take-or-pay com a CEDAE e a revisão tarifária ordinária.
- [ ] Usar a definição contratual de EBITDA e de dívida líquida do covenant (escritura).
- [ ] Detalhar o balanço das SPEs se houver mais informação.
