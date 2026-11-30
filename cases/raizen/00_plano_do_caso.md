# Raízen (RE): caso-base do projeto

> Base: 30/11/2026. Roteiro aplicado etapa a etapa (`docs/02_roteiro_analise.md`).
> Modelo: `modelos/Raizen_recovery_SOTP_v1.xlsx` (gerado por `modelos/build_raizen_recovery.py`).
> Documentos usados: `indice_documentos.md`.

## Resumo
| | |
|---|---|
| **Situação** | RE homologada em 30/07/2026 (3ª Vara de Falências e RJ de SP, proc. 4037759-13.2026.8.26.0100), adesão de 81,6%, sem impugnações. Em implementação: transação tributária celebrada (28/10), AGE (30/10), período de eleição de opções aberto (02/11), pré-pagamento de R$ 3 bi da RESA anunciado (23/11). Prazo-limite para o fechamento: 31/03/2027. |
| **Pacote (Opção A)** | Por R$ 1,00 de crédito: R$ 0,374 em títulos RSA (Distribuição) + R$ 0,176 em títulos RESA (Energia) + R$ 0,45 em units Raízen S.A. a R$ 0,25/ação |
| **Recovery Vision (base)** | **71,7%** do crédito: RSA 42,9% + equity Raízen S.A. 18,7% + RESA 10,1% + equity Energia 0% |
| **Recovery ponderado** | **69,7%** (pessimista 47,6% · base 71,7% · otimista 95,0% · plano cai 35%, provisório) |
| **Polo Capital** | 75,0% (réplica no modelo: 75,1%) |
| **Mercado (ANBIMA, nov/26)** | 53–62% do PU PAR atual; o preço por R$ de crédito depende do Anexo D (pendente) |
| **Retorno a 58% do crédito** | MOIC 1,20x (ponderado); TIR ~25% a.a. com saída 24 meses após o closing |
| **Preço máximo (TIR 25%, saída em 24m)** | ~59% do crédito no caso-base |
| **Leitura preliminar** | Assimetria positiva, mas **menor que a da carta da Polo** e muito sensível a margem, dívida líquida no closing e PIK da Energia. Compra faz sentido abaixo de ~55% do crédito; acima de ~60%, o retorno fica próximo do custo de oportunidade de distressed. |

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

## E4 — Financeiro histórico (RI, 2T26/27)
| R$ mi | 1T26 | 2T26 | 1T27 | 2T27 |
|---|---|---|---|---|
| EBITDA aj. Distribuição | 959 | 1.357 | 3.541 | 3.618 |
| Margem Distribuição (R$/m³) | 142 | 182 | 493 | 473 |
| EBITDA aj. Energia (EAB) | 814 | 1.808 | 301 | 754 |
| Dívida bruta consolidada | 63.061 | 68.612 | 68.972 | 68.871 |
| Dívida líquida consolidada | 49.220 | 53.438 | 56.870 | 55.681 |
| Patrimônio líquido | 16.830 | 14.419 | −10.603 | −11.537 |

Composição da dívida (2T27): bonds USD/EUR (~R$ 32 bi), PPE (R$ 12 bi), CRA (R$ 7,8 bi), debêntures (R$ 7,1 bi), CPR-F (R$ 4,3 bi), term loan, ACC, BNDES.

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

## E7 — Capacidade de pagamento (blowout + ajustes)
- **Combustíveis:** fluxo de caixa sustentável (após juros) de −R$ 0,16 bi em 26'27 e de R$ 0,7–2,5 bi/ano depois; DL/EBITDA cai de 4,8x para 2,8x em 30'31.
  **Os vencimentos de 2032 e 2034 (R$ 14,4 e 14,7 bi) dependem de refinanciamento**, que o blowout assume como revolver a CDI + 3%. É o risco de refinanciamento da RSA.
  O pico de margem de 26'27 reduz a DL no closing: no modelo, R$ 23,5 bi contra R$ 25,3 bi no blowout.
- **Energia:** EBITDA de R$ 4,3–4,4 bi em 27'28–28'29 contra capex de manutenção de ~R$ 5 bi. Fluxo negativo até 28'29, coberto por caixa e desinvestimentos
  (Argentina R$ 4,6 bi, Caarapó, Logum). Vencimentos de 2033 e 2035 também dependem de refinanciamento. **O PIK é provável.**

## E8 — Valuation e recovery (modelo)
| Componente | Vision | Polo | Por que difere |
|---|---|---|---|
| Títulos RSA | 42,9% | 43,0% | face com juros desde o pedido (~R$ 27,3 bi) × preço de 102% (cupom acima da taxa exigida de CDI + 2%) |
| Equity Raízen S.A. | 18,7% | 23,7% | DL de R$ 23,5 bi no closing (Vision) contra R$ 19,3 bi no fim de 2027 (implícita na Polo); 6,0x × R$ 6,4 bi em ambos |
| Títulos RESA | 10,1% | 8,3% | Vision inclui o pré-pagamento de R$ 3 bi ao par e a face de ~R$ 12,7 bi; PIK a 39% a.a. leva o preço a ~37% (Polo: 47%, sem PIK) |
| Equity Energia | 0% | 0% | conservador |
| **Total** | **71,7%** | **75,0%** | |

Sensibilidade (Vision, recovery total): R$ 150/m³ e 5,0x = 53%; R$ 210/m³ e 6,0x = 72%; R$ 240/m³ e 6,5x = 83%; R$ 300/m³ e 6,0x = 92%.

## E9 — Precificação
- O pacote é **igual para todos os papéis**: a escolha é pelo menor preço por R$ de crédito (aba Mercado, após o Anexo D).
- Ao preço de 58% do crédito: MOIC de 1,24x no caso-base e 1,20x ponderado; TIR ~26% (base) e ~25% (ponderada) com saída 24 meses após o closing, com carry de ~18% a.a. do pacote.
- **Preço máximo** para TIR de 25% com saída em 24m: ~59% (base). No cenário pessimista (47,6%) a perda é de ~18% a 58%; se o plano cair (35%, provisório), a perda é de ~40%.
- **Eleição:** Opção A (exceto lotes pequenos elegíveis à C). Prazo de eleição em curso desde 02/11/26: **risco operacional de cair na B**.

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
4. Modelo financeiro completo (M1) da Raízen Combustíveis com o business plan do blowout × caso Vision e a capacidade de refinanciar 2032/2034.
5. Montar o deck de comitê no formato `docs/05_entregaveis.md`.
