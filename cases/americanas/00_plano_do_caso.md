# Americanas S.A. (AMER3): próximo caso (backtest)

## Por que Americanas
1. **Desfecho conhecido** (plano aprovado em dez/23, homologado em fev/24, RJ encerrada em 2026): permite **backtest**. Rodamos o roteiro com
   a informação disponível em cada data de decisão e comparamos o preço justo estimado com o recovery realizado.
2. **Cobre os casos difíceis do roteiro:** fraude contábil (balanço precisa ser refeito), passivo oculto (risco sacado), RJ com AGC e opções múltiplas,
   leilão reverso, conversão de dívida em ações, aporte de acionistas, credores no exterior (bonds) e debêntures locais com e sem garantia.
3. **Companhia aberta com farta informação pública** (RI, CVM, imprensa) para testar a coleta automatizada.

## Fatos levantados até agora
Status: ✅ confirmado em mais de uma fonte nas buscas · 🔶 a validar na fonte primária (plano aditado, fatos relevantes, autos).

| Data | Evento | Status |
|---|---|---|
| 11/01/2023 | Fato relevante: "inconsistências em lançamentos contábeis" de ~R$ 20 bi (ligadas a risco sacado/fornecedores); saída do CEO | ✅ (valor) / 🔶 (detalhes) |
| 19/01/2023 | Pedido de RJ com dívida de ~R$ 43 bi; vencimento antecipado automático das debêntures | ✅ |
| mar/2023 | 1ª versão do plano: aporte de R$ 10 bi dos acionistas de referência, conversão de até R$ 10 bi, leilão reverso de até R$ 2,5 bi com desconto mínimo de 70%, opções de reestruturação (incl. 80% de deságio em 20 anos) | 🔶 |
| nov–dez/2023 | Acordo (PSA) com os principais bancos (Bradesco, BTG, Itaú, Santander: >35% da dívida) | ✅ |
| 19/12/2023 | AGC aprova o plano: ~91,1% por cabeça e ~97,2% por valor | ✅ |
| 26/02/2024 | Homologação pela 4ª Vara Empresarial do Rio de Janeiro | ✅ |
| 2024 | Capitalização de R$ 24 bi: R$ 12 bi dos acionistas de referência (Lemann, Telles, Sicupira) + R$ 12 bi de conversão de créditos dos bancos; leilão reverso de R$ 2 bi com deságio mínimo de 70%; emissão de debêntures novas para credores | ✅ (R$ 24 bi) / 🔶 (demais termos) |
| 2024 | Grupamento de ações | 🔶 (proporção e data) |
| 25/03/2026 | Venda da Uni.Co (Imaginarium/Puket) e pedido de encerramento da RJ | ✅ |
| 2026 | Encerramento da RJ decretado (~3 anos e 9 meses após o fato relevante); objeções de bondholders no exterior | ✅ / 🔶 (data exata) |

**Instrumentos (preliminar, 🔶):**
- Debêntures 17ª emissão (~R$ 2 bi, quirografária, agente Oliveira Trust): negociada com desconto de ~98% sobre a curva logo após o pedido.
- Debêntures 18ª emissão (~R$ 1 bi, com garantia, agente Vortx); há também emissão com agente Pentágono.
- Bonds no exterior (notes em USD) e CCBs/linhas bancárias (maior parte da classe III).
- Não identificamos CRI/CRA da Americanas até aqui; a confirmar na lista de credores.

**Operacional (imprensa, 🔶):** 2025 com receita líquida de R$ 12,3 bi e EBITDA ajustado de R$ 1,1 bi (+11,6%); 2T26 com EBITDA ajustado de R$ 145 mi (−51,5% a/a) e dívida líquida de ~R$ 1 bi em jun/26.

## Datas de decisão do backtest
| # | Data | Informação disponível | Pergunta do roteiro |
|---|---|---|---|
| D1 | fim de jan/2023 | Fato relevante, pedido de RJ, último ITR "não confiável" | Quanto vale o papel **sem plano**? (E3–E5, E8 estresse) Preço de mercado ≈ 2–5% PU 🔶 |
| D2 | mar–abr/2023 | 1º plano, lista de credores | Recovery por opção do plano v1 × estresse; probabilidade de aprovação |
| D3 | nov–dez/2023 | PSA com bancos, plano final, DFPs reapresentadas | Recovery por opção do plano final; opção ótima para a 17ª e a 18ª |
| D4 | fev/2024 | Homologação | Preço máximo de compra com p_homologação = 1; hold × venda |
| D5 | 2024–25 | Pós-capitalização, instrumentos novos negociando | Precificar os instrumentos novos (dívida e ações) |
| D6 | 2026 | Encerramento da RJ | **Recovery realizado** por instrumento × nossas estimativas em D1–D5 |

## Pontos de análise específicos do caso
1. **Refazer o balanço:** reclassificar risco sacado e forfait como dívida financeira; refazer o EBITDA (descontos de fornecedores, VPC); usar as DFPs reapresentadas de 2021–22.
2. **Setor:** varejo omnicanal brasileiro com juros altos; competição no e-commerce (marketplaces internacionais, Mercado Livre, Magalu); lojas físicas como core pós-RJ.
3. **Valor de liquidação × going concern:** estoques, recebíveis de cartão (antecipados?), lojas alugadas, marcas, créditos fiscais; bens e participações vendáveis (Hortifruti Natural da Terra, Uni.Co).
4. **Credores não sujeitos e extraconcursais:** cessões fiduciárias de recebíveis de cartão, DIP, fornecedores-parceiros.
5. **Opções do plano:** leilão reverso (deságio mínimo de 70%, teto de recursos e rateio), conversão, novos instrumentos de longo prazo, opção padrão.
6. **Garantia da 18ª emissão:** sujeito × não sujeito e cobertura da garantia.
7. **Bondholders no exterior:** reconhecimento (Chapter 15) e tratamento equivalente.

## Pedido de documentos (Americanas)
**Públicos (o agente coleta quando a rede permitir, ou o time envia):**
- [ ] DFPs 2020–2025 (incluindo as **reapresentações** de 2021–22) e ITRs 2023–2026
- [ ] Fatos relevantes de 11/01/2023 em diante; relatório do comitê independente sobre as inconsistências
- [ ] Escrituras e aditamentos das debêntures (17ª, 18ª e demais) e das debêntures novas do plano; editais e atas das assembleias de debenturistas
- [ ] Indenture dos bonds e documentos do Chapter 15
- [ ] Histórico de PU e negócios das debêntures (ANBIMA/B3) de jan/2023 a hoje; histórico de AMER3

**Autos (PDF via OAB):**
- [ ] Petição inicial da RJ e da tutela cautelar
- [ ] Relação de credores (devedora e administrador judicial) e quadro-geral
- [ ] Plano: todas as versões e aditivos, com anexos (laudos de viabilidade e de avaliação, art. 53)
- [ ] PSA com os bancos (se juntado)
- [ ] Ata e mapa de votação da AGC de 19/12/2023
- [ ] Decisão de homologação (26/02/2024) e recursos relevantes
- [ ] Edital e resultado do leilão reverso; listas de eleição de opções
- [ ] RMAs do administrador judicial (amostra trimestral)
- [ ] Decisão de encerramento e objeções

## Próximos passos
1. Receber ou coletar os documentos acima e montar `indice_documentos.md`.
2. Rodar E2–E6 com informação até **D3** (dez/2023), que é o ponto de maior assimetria com plano conhecido.
3. Construir M1 (financeiro com balanço refeito) e M2 (precificação da 17ª e da 18ª por opção do plano).
4. Backtest D1–D6 e calibrar o roteiro (o que o roteiro teria acertado ou errado e por quê).
5. Com o roteiro calibrado, especificar os módulos do agente.

## Fontes das buscas iniciais
InfoMoney (linha do tempo), Agência Brasil (homologação), Mais Retorno (pedido de RJ e plano v1), Money Times e Trademap (debêntures),
Folha PE (participação dos acionistas de referência), Bloomberg Línea e InvestNews (encerramento e resultados 2025–26), plano no RI (mziq).
Os detalhes 🔶 serão conferidos nos documentos primários.
