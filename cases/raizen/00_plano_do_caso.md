# Raízen (RE): caso-base do projeto

> **Status (01/12/2026): caso em pausa.** Pelo plano (cl. 4.2.2 e 4.2.5), a B3 bloqueia debêntures e CRAs por 120 dias a partir de 2 dias úteis antes do fim da
> eleição (provavelmente ~27/11/26 a ~27/03/27; datas exatas nos Materiais de Eleição). A cessão privada é permitida após a homologação sem anuência (cl. 11.7.2),
> mas sem registro na B3 durante o bloqueio; os títulos novos serão livremente negociáveis na B3 após o closing e as units têm lock-up de 12 meses (cl. 5.3).
> Retomar com a rota "instrumentos novos no secundário" após o closing ou com parecer sobre cessão privada.
> Base: 30/11/2026. Roteiro aplicado etapa a etapa (`docs/02_roteiro_analise.md`).
> **Modelo principal (v2): `modelos/Vision_Brazil_-_Raizen_modelo_integrado_v2.xlsx`**, gerado por `modelos/build_raizen_modelo_integrado.py`: uma aba vertical (`Modelo`) da
> companhia ao título — operacional e DRE por segmento (planilha do RI), DRE/balanço/DFC consolidados e por entidade, FCFF por segmento, cascata da dívida reestruturada
> (RSA na Raízen S.A., RESA na Raízen Energia), recovery e precificação do papel no secundário. Abas `Dados RI` e `Dados CVM` só com dados brutos. Ver "Modelo integrado v2" abaixo.
> Modelos v1 (substituídos, mantidos porque o deck v1 lê deles): `modelos/Vision_Brazil_-_Raizen_financial_model_v1.xlsx`, no padrão dos modelos Oncoclínicas v4 e Alliança v7 (Fin model, DCF, Capacidade de pagamento, Recovery, Support-->, Macro, WACC, DRE/BP/DFC).
> Gerado por `modelos/build_raizen_financial_model.py` a partir do template Alliança (fora do git) e dos dados CVM em `dados/`.
> Precificação: `modelos/Aquisicao_Raizen_Opcao_A_v1.xlsx`, no padrão do modelo CRI Itaú (Oncoclínicas), só a Opção A, gerado por `modelos/build_raizen_pricing_model.py`.
> Documentos usados: `indice_documentos.md`.

## Resumo
| | |
|---|---|
| **Situação** | RE homologada em 30/07/2026 (3ª Vara de Falências e RJ de SP, proc. 4037759-13.2026.8.26.0100), adesão de 81,6%, sem impugnações. Em implementação: transação tributária (28/10), AGE (30/10), eleição de opções (desde 02/11), pré-pagamento de R$ 3 bi da RESA (23/11). Prazo-limite para o closing: 31/03/2027. |
| **Pacote (Opção A)** | Por R$ 1,00 de crédito: R$ 0,374 em títulos RSA (Distribuição) + R$ 0,176 em títulos RESA (Energia) + R$ 0,45 em units Raízen S.A. a R$ 0,25/ação |
| **Recovery Vision (base)** | **70,8%**: RSA 41,8% + equity Raízen S.A. 21,0% + RESA 8,0% (inclui o pré-pagamento ao par) |
| **Recovery por cenário** | Pessimista 40,2% · Base 70,8% · Otimista 84,3% · Plano da companhia 72,0% · Plano cai 35% (provisório) → **ponderado 65,0%** |
| **Referência de mercado (Polo Capital)** | 75,0% (réplica: 75,1%). Só comparação, nunca fonte de premissa ou dado. A diferença está na RESA: 23% da face no base e 37% no plano da companhia, contra 47% na Polo |
| **Retorno a 58% do crédito** | MOIC de 1,22x (base) e 1,12x (ponderado); TIR de 21,9% (base) e 17,6% (ponderada) com saída 24 meses após o closing |
| **Preço máximo (TIR de 25%)** | **~55% do crédito** no caso-base; ~50% com a ponderação dos cenários |
| **Leitura** | A RSA recebe tudo, mas por refinanciamento: com o CDI da curva (~14%), o FCFF da Distribuição não cobre nem os juros, e os vencimentos de 2032-34 exigem ~R$ 23 bi novos. A RESA depende de refinanciamento ou venda da Energia. O equity depende do múltiplo: o DCF dá EV de R$ 16,6 bi contra R$ 38,1 bi a 6x. **Compra só abaixo de ~55% do crédito.** |

## Modelo integrado v2 (base histórica do RI; cenário base, RAIZ13 a 57,3% do crédito)
**Dados:** série trimestral 1T23-2T27 montada das planilhas do RI (série histórica até o 4T25 e até o 4T26 e fundamentos do 2T27). Em conflito vale a planilha
do trimestre mais recente; 317 divergências registradas na aba `Conflitos RI` (a principal: 1T26-2T26 reapresentados no 2T27 sem a Argentina). O histórico
consolidado fica na base ex-Argentina, com a Argentina em linha própria. CVM só para conciliação e Z''. Blowout só como sanity check e cenário Plano Cia.

**Premissas calibradas no histórico (em vez do plano):**
- Distribuição: 2S27E na margem do 2S26A (R$ 230/m³); 2028E+ na margem normalizada do cenário (base R$ 210/m³; média FY23-FY26 = R$ 173/m³);
  despesas, IFRS 15 e capex por m³ do histórico; créditos fiscais não caixa = variação média dos impostos a recuperar FY23-FY26 (R$ 27/m³ ≈ R$ 0,8 bi/ano,
  contra R$ 1,6 bi/ano no plano); capital de giro de 4,5% da receita; IR caixa de 3,9% do EBITDA ajustado; G&A corporativo já alocado aos segmentos (base 2T27).
- EAB: EBITDA ajustado por t de açúcar equivalente (pessimista = últimos 12 meses R$ 325/t · base R$ 401/t · otimista = FY26 R$ 477/t; média FY23-FY26 = R$ 611/t);
  volume de 8,4 mi t em 2027E (quebra de safra do 1S27) voltando ao nível do FY26 em 2029E; capex recorrente por t do histórico (R$ 578-619/t).
- Caixa no closing: set/26 (RI) + 2S27E Vision + eventos (transação tributária, Shell, ACCs) = **R$ 15,2 bi antes do pré-pagamento, contra R$ 18,1 bi no blowout**.

| | Pessimista | Base | Otimista | Plano Cia.* | Plano cai |
|---|---|---|---|---|---|
| Peso | 20% | 50% | 15% | 10% | 5% |
| Recovery da Opção A | 40,0% | **67,6%** | 79,1% | 67,3% | 35% |
| TIR Cenário II (saída mar/29) | 1,1% | **27,1%** | 39,3% | 32,1% | −21,9% |
| TIR Cenário I (até o vencimento) | 12,4% | **24,6%** | 33,1% | 28,3% | −21,9% |

\* EBITDA do plano da companhia; capex, capital de giro e demais itens pela base histórica.

- **Base:** RSA 42,0% + equity Raízen S.A. 19,3% + RESA 6,3% (pré-pagamento de R$ 3 bi + valor residual). Ponderado: recovery de 62,2%, MOIC de 1,43x, TIR média de 21,8%.
- **Preço máximo para TIR de 25%:** 59,0% do crédito (Cenário II) e 56,8% (Cenário I). TIR × preço (II / I): 50%: 37,6% / 30,7% · 55%: 30,2% / 26,4% · 60%: 23,8% / 22,7%.
- **Sanity check contra o plano:** EBITDA 26/27 Vision R$ 13,04 bi × blowout R$ 13,1 bi; EBITDA da Distribuição em linha em 2028E e 9-36% abaixo depois (margem
  constante); EBITDA da EAB 18% abaixo em 2028E e ~40% abaixo a partir de 2030E (o plano supõe recuperação de margem que o histórico não mostra); capex 16-39% acima.
- **Leitura:** pelo histórico, a EAB não cobre o próprio capex (FY24-FY26: EBITDA de R$ 4,4-7,3 bi contra capex de R$ 6,8-10,1 bi). Na projeção a Raízen Energia
  deixa de pagar juros a partir de 2031E e os vencimentos de 2033/35, com necessidade de liquidez não coberta crescente: a RESA vale pouco além do pré-pagamento em
  todos os cenários e o valor da Opção A está na RSA e no equity da Distribuição. A Raízen S.A. gera FCFF de R$ 2,9-3,8 bi/ano e desalavanca para 1,6x em 2035E.

---|---|---|---|---|---|
| Peso | 20% | 50% | 15% | 10% | 5% |
| Recovery da Opção A | 37,5% | **70,5%** | 84,5% | 72,3% | 35% |
| TIR Cenário II (saída mar/29) | −3,8% | **29,0%** | 44,3% | 36,7% | −21,9% |
| TIR Cenário I (até o vencimento) | 10,7% | **25,9%** | 36,5% | 31,5% | −21,9% |

- **Ponderado:** recovery de 64,4%, MOIC de 1,46x e TIR média de 22,9% (Cenário II).
- **Preço máximo para TIR de 25%:** 60,5% do crédito (Cenário II) e 58,6% (Cenário I), no caso-base.
- **TIR × preço (base, II / I):** 45%: 48,7% / 37,1% · 50%: 39,7% / 31,9% · 55%: 32,1% / 27,6% · 60%: 25,6% / 24,1% · 65%: 20,0% / 21,1%.
- **O que mudou contra o v1:** (i) a DRE de cada segmento sai da planilha do RI (receita, CPV, despesas, IFRS 15/16, efeitos do ativo biológico e pontuais,
  reconciliados ao EBITDA ajustado e ao EBIT do RI); (ii) balanço e DFC por entidade a partir do closing, com check zero; (iii) **inadimplência de juros**: sem caixa,
  os juros deixam de ser pagos e capitalizam no saldo. No base, a Raízen Energia deixa de pagar R$ 3,0 bi de juros (2031-34) e R$ 21,9 bi de principal; no pessimista
  (R$ 150/m³ e 5,0x) a própria RSA entra em default a partir de 2031, o que leva o recovery de 40% (v1) para 37,5%; (iv) o fluxo do papel é derivado da cascata da entidade
  (juros e principal pro rata), não de premissas próprias.
- **Limitação:** fluxos anuais em 31/03 (juros semestrais somados no fim do ano), o que reduz a TIR em relação ao modelo mensal v1 (31,6% no base).

---

## E0 — Triagem ✅
- Papéis líquidos: 7 debêntures (RAIZ13, RAIZ14, RAIZ23; RESA14, RESA15, RESA17, RESA27) e 9 CRAs (Opea/True, devedora Raízen Energia).
  Todos recebem o **mesmo pacote** por R$ 1,00 de crédito: escolhe-se o papel mais barato por R$ de crédito.
- Recovery implícito no preço (~55–60%) abaixo da estimativa grosseira (~70–75%): **avançar**.

## E1 — Coleta ✅ (com pendências)
Plano (corpo, 133 p.), sentença, blowout de mai/26 e out/26, planilha de fundamentos do RI (2T26/27), índice IPE da CVM,
PUs ANBIMA, anexos do plano (term sheets) e plano completo com o Anexo D. Carta da Polo apenas como referência de mercado. **Faltam:** quantidade em circulação por papel e os fatos relevantes de set–nov/26.
O servidor da CVM corta as transferências; os PDFs vieram truncados.

## E2 — Setor
- **Distribuição:** oligopólio, margem cíclica. Hoje no pico: R$ 483/m³ no 1S26/27 contra R$ 163/m³ um ano antes (RI). A margem EBITDA do mercado foi
  de R$ 96/m³ (20/21) a R$ 178/m³ (24/25), média de ~R$ 140/m³ (blowout mai/26). Os motores são o crack spread, com diesel importado e subvenção, e o combate
  à informalidade (blowout: ~20% do mercado irregular). **Normalização Vision: R$ 210/m³**, em linha com o plano da companhia para 2028E (R$ 206/m³, blowout p. 56).
  *A levantar de fonte primária:* participação de mercado (ANP) e spreads de Vibra e Ultrapar no secundário (ANBIMA).
- **Açúcar e etanol:** ciclo desfavorável. Preço médio do açúcar próprio caiu 23% a/a (R$ 1.921/t no 1S); há excedente de etanol de milho.
  Capex de manutenção alto e rígido (plantio e tratos).

## E3 — Companhia e causa-raiz
- **Crise financeira e de alocação de capital, concentrada em um segmento:** a dívida da Energia triplicou entre 2023 e 2026, com capex pesado,
  E2G e juros acima de 12% a.a. Prejuízo de R$ 18,4 bi na safra 25/26 e consumo de R$ 7,2 bi de caixa entre abr e dez/25 (sentença).
- A **Distribuição** (Shell) é o ativo bom e o **money-good** da tese. A **Energia** está em turnaround, com fluxo de caixa sustentável negativo até 28'29 (blowout).
- **Governança pós-plano:** conselho com 7 membros (4 indicados pelos credores, incluindo o presidente, e 3 pela Shell); comitê de transição de credores; CRO (Lorival Luz).
  Credores com ~81,6% da Raízen S.A.; Shell e Aguassanta com ~11,1%; acionistas atuais com ~7,2%.

## E4 — Análise de balanço (CVM DFP/ITR, aba `Analise_Balanco`)
| R$ bi | FY23 | FY24 | FY25 | FY26 | set/26 |
|---|---|---|---|---|---|
| EBITDA recorrente pré-IFRS 16 (aprox.) | 13,0 | 12,2 | 7,4 | 7,4 | 13,0 (1S anualizado) |
| Dívida líquida | 30,3 | 31,8 | 46,1 | 60,3 | 56,8 |
| DL/EBITDA | 2,3x | 2,6x | 6,2x | 8,2x | 4,4x |
| Fornecedores (inclui convênios) | 21,5 | 24,0 | 21,8 | 7,7 | 5,0 |
| Patrimônio líquido | 22,9 | 22,1 | 18,2 | −8,3 | −11,5 |
| FCF após capex, arrendamentos e juros | −2,2 | 2,6 | −12,6 | −20,0 | 1,4 (1S anualizado) |
| Altman Z'' | 4,6 | 4,5 | 4,6 | −1,3 | −0,4 |

1. **Crise de liquidez antes de solvência:** convênios com fornecedores (risco sacado; −R$ 9,5 bi em FY26) e adiantamentos de clientes (−R$ 8,5 bi em FY25-26)
   se desfizeram após os rebaixamentos, um aperto de ~R$ 20 bi fora da dívida bruta. Para crédito, esses passivos são dívida (mesma lição de Americanas).
2. **Alavancagem:** a dívida líquida quase dobrou (R$ 30 bi → R$ 57 bi) enquanto o EBITDA pré-IFRS 16 caiu de ~R$ 13 bi para ~R$ 7,4 bi.
3. **Erosão patrimonial:** impairments de R$ 12,5 bi e baixa de R$ 3,8 bi de IR diferido em FY26. Os créditos tributários (~R$ 11,6 bi) são o principal ativo não operacional.
4. **O Z'' atrasou:** ficou em zona segura até FY25 porque o capital de giro financiado por fornecedores inflava a liquidez; só acusou distress em FY26.
5. **Arrendamentos (IFRS 16) de ~R$ 3,5-4,2 bi/ano** ficam fora da dívida líquida: a alavancagem "pós-IFRS 16" subestima o risco.

## E5 — Estrutura de capital e credores
- Créditos sujeitos de **R$ 65,14 bi** + intercompany de R$ 33,49 bi (tratados à parte). Mix de moedas 59,5% USD / 36,0% BRL / 4,6% EUR (Anexo D, créditos de terceiros de R$ 64,7 bi à PTAX de 03/06/26).
- **Fora do plano:** ACCs, FINEM/BNDES, derivativos e a transação tributária (R$ 2,5 bi em caixa). No blowout, dívida não sujeita de ~R$ 2,8 bi (Combustíveis) e ~R$ 4,0 bi (Energia).
- **Pós-closing (blowout, mar/27E):** Combustíveis com dívida bruta de ~R$ 30,8 bi e DL/EBITDA de 4,8x; Energia com ~R$ 17,0 bi e 2,2x (antes da venda da Argentina).
- **CRAs:** o crédito sujeito é o lastro contra a Raízen Energia. Verificar despesas e fundo de reserva do patrimônio separado e o repasse integral do pacote pela securitizadora.

## E6 — Processo e plano
| Opção | Termos | Leitura |
|---|---|---|
| **A** | R$ 0,374 em **RSA**: notes USD 8,5% / debêntures CDI + 2,75% / term loan EUR 7,65%; 50% em 31/03/2032 e 50% em 31/03/2034; garantias (lubrificantes e terminais).<br>R$ 0,176 em **RESA**: USD 7,0% / CDI + 1,25% / IPCA + 9% (incentivadas) / EUR 6,15%; 50% em 2033 e 50% em 2035; **PIK opcional por 3 anos** (+2% a.a.).<br>R$ 0,45 em **units** a R$ 0,25/ação. Face dos títulos acumula juros desde o pedido. | Opção de referência |
| **B (padrão)** | Deságio de 80%; parcela única em 31/03/2047; TR para BRL (sem correção para USD/EUR) | VP ≈ 1–2% do crédito (20% em 2047 descontado a ~15% a.a.): **nunca deixar cair na B** |
| **C** | min(75% do crédito; R$ 9.750) em caixa até o closing; teto global de R$ 150 mi, rateado dos menores para os maiores | Para créditos ≤ R$ 13 mil, 75% em caixa em ~4 meses supera a A. Excesso de demanda vai para a A |

- **Condições suspensivas:** transação tributária federal (✅ 28/10), acordo de reembolso dos acionistas, planos de segregação e desinvestimento.
- **Prazo-limite (cl. 9.4):** 31/03/2027, prorrogável uma vez por 6 meses só para a cond. 9.1.5. Se não for cumprido, o plano é resolvido e os créditos voltam ao status quo ante (cenário "plano cai").
- **Lock-up** de até 12 meses para credores e acionistas (blowout p. 55): o equity não é realizável no closing.
- **Segregação** em Raízen S.A. (Distribuição) e Raízen Energia até 31/12/2027, sem garantia cruzada.

## E7 — Projeções e capacidade de pagamento (abas `Fin model` e `Capacidade de pagamento`)
O `Fin model` segue o padrão Vision: premissas por negócio, resultado financeiro, dívida "sem RE" (posição por instrumento) e "com RE" (cascata dos títulos RSA e RESA),
PL, DRE, balanço (capital empregado), fluxo de caixa e indicadores, com análise de balanço. Histórico 2023A-2026A da CVM; 2027E = safra 26/27 (blowout out/26) e balanço
pro forma no closing; projeção 2028E-2035E. Inclui cupons, PIK da RESA, cash sweep (RSA acima de R$ 3,5 bi × IPCA; RESA pela tabela do Anexo I), pré-pagamento com venda de
ativos, vencimentos de 2032-35 e refinanciamento limitado a dívida bruta/EBITDA de 3,5x (Raízen S.A.) e 2,5x (Raízen Energia). CDI e IPCA da aba Macro.
Balanço e caixa fecham em todos os anos e cenários.

- **Closing:** dívida líquida da Raízen S.A. de **R$ 21,4 bi** (referência de mercado, Polo: ~R$ 22 bi). Caixa de R$ 8,7 bi (RSA) e R$ 6,4 bi (Energia).
- **Raízen S.A. (margem de R$ 210/m³):** FCFF de R$ 1,9-2,6 bi/ano (conversão de 27-41% do EBITDA). O cash sweep de 2028E pré-paga ~R$ 3,9 bi.
  Com o CDI da curva (~14%), **o FCFF não cobre os juros dos títulos** (cobertura de 0,7-1,0x antes dos vencimentos). Os vencimentos de 2032 e 2034 exigem
  **~R$ 23 bi de refinanciamento**, com DL/EBITDA de ~3,0-3,2x. A RSA é paga, mas é crédito de refinanciamento.
- **Raízen Energia (EBITDA do plano −20%):** FCFF negativo até 2034E. O PIK leva a RESA de R$ 9,6 bi para R$ 13,5 bi. O caixa fica negativo em 2031-34E e
  **R$ 20,3 bi de vencimentos não são pagos** sem refinanciamento acima de 2,5x. No plano da companhia (sem haircut) paga tudo, com refinanciamento de ~R$ 11 bi.

## E8 — Valuation e recovery (abas `DCF` e `Recovery`)
| Componente | Vision (base) | Ref. de mercado (Polo) | Comentário |
|---|---|---|---|
| Títulos RSA | 41,8% | 43,0% | VP dos fluxos projetados, teto no par (resgatáveis ao par sem prêmio) |
| Equity Raízen S.A. | 21,0% | 23,7% | R$ 6,35 bi × 6,0x − DL de R$ 21,4 bi; credores com 81,6% |
| Títulos RESA (+ pré-pagamento) | 8,0% | 8,3% | R$ 3 bi ao par + saldo a 23% da face (PIK, yield de 39%, inadimplência no vencimento) |
| **Total** | **70,8%** | **75,0%** | |

- **DCF (WACC da aba WACC: 15,0% Raízen S.A., 16,1% Energia; g de 4,5%):** EV de R$ 16,6 bi para a Raízen S.A., contra R$ 38,1 bi pelo múltiplo de 6x.
  O DCF não sustenta equity para os credores (EV < DL). O recovery do equity depende do múltiplo de mercado aplicado a um EBITDA que vira pouco caixa.
- **Sensibilidade (aba Recovery):** R$ 150/m³ a 5,0x = 51%; R$ 210/m³ a 6,0x = 71%; R$ 240/m³ a 6,5x = 82%; R$ 300/m³ a 6,0x = 91%.

## E9 — Precificação (modelo `Aquisicao_Raizen_Opcao_A_v1.xlsx`, padrão CRI Itaú)
Aba `Model A`: inputs do ativo (papel escolhido na aba `Papéis`), inputs da RE (Opção A) e de aquisição. A grade mensal (nov/26 a jun/35) traz a correção por CDI e IPCA
(curvas das abas CDI/IPCA), saldos e juros de 4 séries (RSA 2032/2034 a CDI + 2,75%; RESA 2033/2035 a IPCA + 9% para incentivadas ou CDI + 1,25%, com PIK e
pré-pagamento de 47% da série 2033 no closing), units (1,8 ação por R$ 1 de crédito, vendidas no fim do lock-up), fluxo do fundo com saída e sem saída,
valor de saída pelo retorno do comprador (RSA com teto no par) e quatro tabelas de dados do Excel.

**RAIZ13** (incentivada), compra a 57,3% do crédito (PU indicativo ÷ PU PAR), crédito por título = PU PAR atual (aproximação até termos a quantidade em circulação):

| | Resultado |
|---|---|
| TIR com saída em mar/29 (comprador da RESA a 39%) | 31,6% a.a. (CDI + 15,7%; IPCA + 23,7%); MOIC de 1,62x; duration de 1,8 ano |
| TIR levando até o vencimento (fluxo contratual) | 28,3% a.a. (26,0% se a RESA pagar só 40% do principal) |
| Recovery no closing às taxas exigidas | 75,0% do crédito (RSA no par + RESA a 39% + ações a R$ 0,117) |
| Saída implícita em mar/29 | 47% do crédito (RSA no par; RESA a 45% do saldo) |

| TIR (saída mar/29) | Comprador RESA a 30% | 39% | 50% |
|---|---|---|---|
| Compra a 50% | 45,0% | 42,6% | 40,7% |
| Compra a 57,3% | 33,8% | 31,6% | 29,7% |
| Compra a 65% | 24,5% | 22,3% | 20,5% |

- **Maior sensibilidade:** o preço por ação. A R$ 0,25 (preço de emissão), a TIR até o vencimento vai a 42,9%; a R$ 0,117 (equity pelo Fin model), fica em 28,3%.
- **Diferença em relação ao Fin model:** aqui a TIR é calculada fluxo a fluxo (cupons, cash sweep e venda das ações em mar/28). No Fin model ela era uma aproximação por carry; o valor de referência passa a ser este.
- **Ressalva:** o Anexo D traz o crédito total por emissão (aba `Papéis`), mas não a quantidade em circulação. Se o crédito por título no pedido for menor que o PU PAR atual,
  o preço por R$ de crédito é maior que 57%, e a TIR, menor. Preencher a coluna "Quantidade em circulação".
- **Eleição:** Opção A, exceto lotes pequenos elegíveis à C. O prazo de eleição está em curso desde 02/11/26, com risco operacional de cair na B.

## E10 — Riscos e catalisadores
**Riscos:** normalização mais rápida da margem (crack spread, fim da subvenção, volta da informalidade); divisão do caixa na segregação, incluindo
quem financia o pré-pagamento da RESA; refinanciamento de 2032 e 2034; PIK e queima de caixa da Energia; lock-up e liquidez das units; não fechamento até 31/03/27;
diluição se os minoritários subscreverem o aumento de capital privado; mudança de controle no contrato de marca Shell (gatilho de 25% das ONs por bloco).
**Catalisadores:** fim do período de eleição; crédito dos títulos novos (após 18/12/26); pré-pagamento de R$ 3 bi; closing; resultados do 3T26/27 (margem/m³);
segregação; processo competitivo para investidor na Raízen Combustíveis (blowout p. 55).

## Próximos passos
1. ✅ Anexo D recebido (crédito total por emissão). Falta a **quantidade em circulação** de cada papel para chegar ao crédito por título (aba Papéis do modelo de precificação).
2. Ler os anexos 3.2.1 e 3.2.2 (garantias, cash sweep, covenants) e os fatos de set–nov/26 (eleição, aumento de capital, pré-pagamento).
3. Construir a cascata do cenário "plano cai" (E8) para substituir o recovery provisório de 35%.
4. Refinar a projeção da Energia: separar a Argentina do EBITDA do blowout, modelar a venda de usinas (pré-paga 75% da RESA ao par) e a inadimplência de juros.
5. ✅ Deck de comitê v1: `deck/VisionBrazil_Raizen_v1.pptx` (25 slides, padrão Vision), gerado por `deck/build_raizen_deck.py` a partir dos modelos recalculados e de `deck/precificacao_cenarios.json`. Regerar após cada revisão dos modelos.
