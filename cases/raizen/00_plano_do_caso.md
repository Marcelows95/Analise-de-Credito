# Raízen (RE): caso-base do projeto

> Base: 30/11/2026. Roteiro aplicado etapa a etapa (`docs/02_roteiro_analise.md`).
> Modelo: `modelos/Raizen_modelo_integrado_v2.xlsx` (gerado por `modelos/build_raizen_modelo_integrado.py`; dados CVM em `dados/`).
> Documentos usados: `indice_documentos.md`.

## Resumo
| | |
|---|---|
| **Situação** | RE homologada em 30/07/2026 (3ª Vara de Falências e RJ de SP, proc. 4037759-13.2026.8.26.0100), adesão de 81,6%, sem impugnações. Em implementação: transação tributária (28/10), AGE (30/10), eleição de opções (desde 02/11), pré-pagamento de R$ 3 bi da RESA (23/11). Prazo-limite para o closing: 31/03/2027. |
| **Pacote (Opção A)** | Por R$ 1,00 de crédito: R$ 0,374 em títulos RSA (Distribuição) + R$ 0,176 em títulos RESA (Energia) + R$ 0,45 em units Raízen S.A. a R$ 0,25/ação |
| **Modelo** | `modelos/Raizen_modelo_integrado_v2.xlsx`: análise de balanço (CVM) + três demonstrações por entidade (FY28-35) + recovery integrado |
| **Recovery Vision (base)** | **70,9%**: RSA 42,0% + equity Raízen S.A. 21,3% + RESA 7,6% (inclui o pré-pagamento ao par) |
| **Recovery por cenário** | Pessimista 39,4% · Base 70,9% · Otimista 84,3% · Plano da companhia 71,6% · Plano cai 35% (provisório) → **ponderado 64,9%** |
| **Polo Capital** | 75,0%. A diferença está na RESA: Vision 20% da face (base) e 34% (plano da companhia) contra 47% na Polo |
| **Retorno a 58% do crédito** | MOIC de 1,22x (base) e 1,12x (ponderado); TIR de 21,6% (base) e ~17% (ponderada) com saída 24 meses após o closing |
| **Preço máximo (TIR de 25%)** | **~54% do crédito** no caso-base |
| **Leitura** | A RSA é money-good, desde que a Combustíveis refinancie ~R$ 20 bi em 2032-34 (alavancagem projetada de ~2,8x, plausível). A RESA depende de a Energia ser refinanciada ou vendida: a geração própria não paga os vencimentos. O equity depende de o mercado pagar 6x um EBITDA que só ~35-40% vira caixa. **Compra só abaixo de ~54% do crédito**; a 58%, o retorno base de ~22% não remunera o risco de cauda. |

---

## E0 — Triagem ✅
- Papéis líquidos: 7 debêntures (RAIZ13, RAIZ14, RAIZ23; RESA14, RESA15, RESA17, RESA27) e 9 CRAs (Opea/True, devedora Raízen Energia).
  Todos recebem o **mesmo pacote** por R$ 1,00 de crédito: escolhe-se o papel mais barato por R$ de crédito.
- Recovery implícito no preço (~55–60%) abaixo da estimativa grosseira (~70–75%): **avançar**.

## E1 — Coleta ✅ (com pendências)
Plano (corpo, 133 p.), sentença, blowout de mai/26 e out/26, planilha de fundamentos do RI (2T26/27), índice IPE da CVM,
PUs ANBIMA, carta da Polo. **Faltam:** Anexo D (créditos por título), anexos 3.2.1/3.2.2 (term sheets) e os fatos relevantes de set–nov/26.
O servidor da CVM corta as transferências; os PDFs vieram truncados.

## E2 — Setor
- **Distribuição:** oligopólio (as 3 maiores com ~59% do mercado), margem cíclica. Hoje no pico: R$ 483/m³ no 1S26/27 contra
  R$ 163/m³ um ano antes e média de R$ 143/m³ em 2019–25. Os motores são o crack spread, com diesel importado e subvenção, e o combate à informalidade
  (blowout: ~20% do mercado irregular; as 3 maiores podem absorver ~3 p.p. cada). Pares Vibra e Ultrapar captam a CDI + 0,7%.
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
- Créditos sujeitos de **R$ 65,14 bi** + intercompany de R$ 33,49 bi (tratados à parte). Mix de moedas ~60% USD / 36% BRL / 5% EUR (Polo; validar no Anexo D).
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

## E7 — Três demonstrações projetadas e capacidade de pagamento (abas `Proj_Combustiveis` e `Proj_Energia`)
Projeção anual FY28-35 por entidade a partir do balanço pro forma no closing (aba `Ponte_PF`), com as premissas do blowout e o cenário Vision:
cupons dos títulos, PIK da RESA (3 anos), cash sweep (RSA acima de R$ 3,5 bi × IPCA; RESA pela tabela do Anexo I), pré-pagamento com venda de ativos,
vencimentos de 2032-35 e refinanciamento limitado a dívida bruta/EBITDA de 3,5x (Combustíveis) e 2,5x (Energia). Os balanços fecham nos 4 cenários.

- **Balanço pro forma no closing:** dívida bruta de R$ 30,1 bi na Combustíveis (blowout: ~R$ 30,8 bi) e de R$ 13,7 bi na Energia após o pré-pagamento.
  Caixa de R$ 8,7 bi e R$ 6,4 bi. **Dívida líquida da Raízen S.A.: R$ 21,4 bi** (Polo: ~R$ 22 bi).
- **Combustíveis (margem de R$ 210/m³):** FCFF de R$ 2,0-2,7 bi/ano. O cash sweep de FY28 pré-paga R$ 4 bi. Os juros consomem quase todo o resto,
  e **os vencimentos de 2032 e 2034 são refinanciados (~R$ 20 bi)**, com DL/EBITDA de ~2,8x. RSA paga integralmente; preço no teto do par.
- **Energia (EBITDA do blowout −20%):** FCFF negativo até FY34 (capex de manutenção de R$ 4,8-6,2 bi/ano). O PIK leva a RESA de R$ 9,7 bi para R$ 13,2 bi.
  O caixa fica negativo em FY31-32 e **R$ 18,9 bi de vencimentos não são pagos** sem refinanciamento acima de 2,5x. Sem haircut (plano da companhia),
  paga tudo, mas depende de revolver de ~R$ 11 bi. **A RESA é um crédito de refinanciamento ou de venda da Energia, não de geração de caixa.**

## E8 — Valuation e recovery (aba `Recovery`)
| Componente | Vision (base) | Polo | Comentário |
|---|---|---|---|
| Títulos RSA | 42,0% | 43,0% | VP dos fluxos projetados, teto no par (resgatável ao par sem prêmio) |
| Equity Raízen S.A. | 21,3% | 23,7% | R$ 6,4 bi × 6,0x − DL de R$ 21,4 bi; credores com 81,7% |
| Títulos RESA (+ pré-pagamento) | 7,6% | 8,3% | R$ 3 bi recebidos ao par + saldo a 20% da face (PIK, yield de 39%, inadimplência no vencimento) |
| **Total** | **70,9%** | **75,0%** | |

- **Qualidade do EBITDA:** o DCF da Combustíveis (FCFF FY28-35 + terminal a 6x, WACC de 14%) dá EV de R$ 26,3 bi contra R$ 38,4 bi pelo múltiplo.
  Excluir os créditos fiscais não caixa do EBITDA de valuation (toggle em Inputs) reduz o recovery em ~12 p.p.
- **Sensibilidade (recovery total):** R$ 150/m³ a 5,0x = 51%; R$ 210/m³ a 6,0x = 71%; R$ 240/m³ a 6,5x = 82%; R$ 300/m³ a 6,0x = 92%.

## E9 — Precificação
- O pacote é igual para todos os papéis: compra-se o mais barato por R$ de crédito (aba `Mercado`, após o Anexo D).
- A 58% do crédito: TIR de 21,6% no base e ~17% ponderada (saída 24m após o closing); perda de ~40% se o plano cair.
- **Preço máximo para TIR de 25%: ~54% do crédito** (base). Com a cauda ponderada, o preço-teto cai para ~50%.
- **Eleição:** Opção A, exceto lotes pequenos elegíveis à C. O prazo de eleição está em curso desde 02/11/26, com risco operacional de cair na B.

## E10 — Riscos e catalisadores
**Riscos:** normalização mais rápida da margem (crack spread, fim da subvenção, volta da informalidade); divisão do caixa na segregação, incluindo
quem financia o pré-pagamento da RESA; refinanciamento de 2032 e 2034; PIK e queima de caixa da Energia; lock-up e liquidez das units; não fechamento até 31/03/27;
diluição se os minoritários subscreverem o aumento de capital privado; mudança de controle no contrato de marca Shell (gatilho de 25% das ONs por bloco).
**Catalisadores:** fim do período de eleição; crédito dos títulos novos (após 18/12/26); pré-pagamento de R$ 3 bi; closing; resultados do 3T26/27 (margem/m³);
segregação; processo competitivo para investidor na Raízen Combustíveis (blowout p. 55).

## Próximos passos
1. Receber o **Anexo D** e calcular o preço por R$ de crédito de cada debênture e CRA (aba Mercado), o que define o papel a comprar.
2. Ler os anexos 3.2.1 e 3.2.2 (garantias, cash sweep, covenants) e os fatos de set–nov/26 (eleição, aumento de capital, pré-pagamento).
3. Construir a cascata do cenário "plano cai" (E8) para substituir o recovery provisório de 35%.
4. Refinar a projeção da Energia: separar a Argentina do EBITDA do blowout, modelar a venda de usinas (pré-paga 75% da RESA ao par) e a inadimplência de juros.
5. Montar o deck de comitê no formato `docs/05_entregaveis.md`.
