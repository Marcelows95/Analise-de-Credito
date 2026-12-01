# Americanas S.A. (AMER3): caso em andamento (backtest)

> Roteiro: `docs/02_roteiro_analise.md` (rev. 2, com as lições da Raízen). Caso Raízen em pausa (papéis bloqueados na B3 durante a eleição e a implementação).
> Status: ✅ confirmado em mais de uma fonte · 🔶 a validar na fonte primária (plano e aditivos, fatos relevantes, autos, planilhas do RI).

## Por que Americanas
1. **Desfecho conhecido** (plano aprovado em dez/23, homologado em fev/24, RJ encerrada em 2026): permite **backtest**. Rodamos o roteiro com a
   informação disponível em cada data de decisão e comparamos o preço justo e a rota de compra com o que de fato aconteceu.
2. **Cobre os casos difíceis do roteiro:** fraude contábil (balanço refeito), passivo oculto (risco sacado), RJ com AGC e várias opções, leilão reverso,
   conversão de dívida em ações, aporte de acionistas, bonds no exterior, debêntures com e sem garantia, venda de ativos (Hortifruti, Uni.Co).
3. **Companhia aberta com farta informação pública** para testar a coleta e a base de dados do RI.

## O que a Raízen muda neste caso
| Lição (Raízen) | Aplicação em Americanas |
|---|---|
| Negociabilidade é gate da E0 (bloqueio de 120 dias na B3 na Raízen) | Em cada data do backtest: o papel estava negociando? Houve bloqueio para eleição, conversão ou leilão reverso? Cessão permitida? Quando os instrumentos novos e as ações passaram a negociar? 🔶 |
| Série histórica do RI como base; em conflito vence a planilha mais recente | Para a análise atual, sim: as **reapresentadas** prevalecem. **No backtest, usar a safra de dados de cada data** (D1 só tem os números pré-fraude); a diferença entre a versão original e a reapresentada é a medida da fraude e vai para a aba de conflitos |
| Base ex-descontinuadas | Hortifruti Natural da Terra e Uni.Co (vendidas) saem da base da projeção, em linha própria, como a Argentina na Raízen |
| Plano da companhia (laudo de viabilidade) só como sanity check | Projeção pelo histórico refeito; laudo e business plan do plano entram como cenário "Plano Cia." e comparação |
| Autofinanciamento por segmento | Lojas físicas × digital (1P/3P) × Ame: quem gera e quem consome caixa depois do fim do risco sacado |
| Itens não caixa no EBITDA | VPC e descontos de fornecedores (o centro da fraude); créditos fiscais; medir pelo caixa e pela variação de saldos |
| Inadimplência de juros na cascata | Testar se as debêntures novas do plano pagam juros com o FCFF projetado em cada data |
| Fonte primária; cartas de gestoras só como referência | Imprensa e relatórios de bancos usados nas buscas iniciais só para localizar fatos; todo número vem de RI, CVM, autos ou B3/ANBIMA |

## Fatos levantados até agora
| Data | Evento | Status |
|---|---|---|
| 11/01/2023 | Fato relevante: "inconsistências em lançamentos contábeis" de ~R$ 20 bi (risco sacado/fornecedores); saída do CEO | ✅ (valor) / 🔶 (detalhes) |
| 19/01/2023 | Pedido de RJ com dívida de ~R$ 43 bi; vencimento antecipado automático das debêntures | ✅ |
| mar/2023 | 1ª versão do plano: aporte de R$ 10 bi dos acionistas de referência, conversão de até R$ 10 bi, leilão reverso de até R$ 2,5 bi com desconto mínimo de 70%, opções de reestruturação (incl. 80% de deságio em 20 anos) | 🔶 |
| nov–dez/2023 | Acordo (PSA) com os principais bancos (Bradesco, BTG, Itaú, Santander: >35% da dívida) | ✅ |
| 19/12/2023 | AGC aprova o plano: ~91,1% por cabeça e ~97,2% por valor | ✅ |
| 26/02/2024 | Homologação pela 4ª Vara Empresarial do Rio de Janeiro | ✅ |
| 2024 | Capitalização de R$ 24 bi (R$ 12 bi dos acionistas de referência + R$ 12 bi de conversão de créditos de bancos); leilão reverso de R$ 2 bi com deságio mínimo de 70%; debêntures novas para credores | ✅ (R$ 24 bi) / 🔶 (termos) |
| 2024 | Grupamento de ações | 🔶 |
| 25/03/2026 | Venda da Uni.Co (Imaginarium/Puket) e pedido de encerramento da RJ | ✅ |
| 2026 | Encerramento da RJ (~3 anos e 9 meses após o fato relevante); objeções de bondholders no exterior | ✅ / 🔶 |

**Instrumentos (preliminar, 🔶):** debêntures 17ª emissão (~R$ 2 bi, quirografária, Oliveira Trust; ~98% de desconto sobre a curva logo após o pedido);
18ª emissão (~R$ 1 bi, com garantia, Vortx); emissão com agente Pentágono; bonds em USD; CCBs e linhas bancárias. Sem CRI/CRA identificado até aqui.

## Datas de decisão do backtest
| # | Data | Informação disponível (safra de dados) | Perguntas do roteiro | Rota de compra a testar |
|---|---|---|---|---|
| D1 | fim de jan/2023 | Fato relevante, pedido de RJ, ITR 3T22 original (não confiável) | Valor sem plano (E3–E5, E8 estresse); quanto da dívida "oculta" cabe no estresse; preço ≈ 2–5% do PU 🔶 | Debêntures atuais na B3 (negociando?) |
| D2 | mar–abr/2023 | 1º plano, lista de credores | Recovery por opção do plano v1 × estresse; probabilidade de aprovação | Debêntures atuais; cessão |
| D3 | nov–dez/2023 | PSA com bancos, plano final, DFPs 2021–22 reapresentadas | Recovery por opção do plano final; opção ótima para a 17ª e a 18ª; leilão reverso × conversão × debênture nova | Debêntures atuais (antes de eventual bloqueio para eleição) |
| D4 | fev/2024 | Homologação | Preço máximo com p_homologação = 1; hold × venda; **janela de negociação até a eleição e o closing** | Debêntures atuais × cessão × aguardar instrumentos novos |
| D5 | 2024–25 | Pós-capitalização, instrumentos novos e ações negociando | Precificar os instrumentos novos (dívida e ações) pela cascata do modelo integrado | Instrumentos novos no secundário |
| D6 | 2026 | Encerramento da RJ | **Recovery realizado** por instrumento × estimativas D1–D5; acerto do roteiro e das rotas | — |

## Plano de trabalho no roteiro rev. 2
1. **E0 / negociabilidade:** levantar, para a 17ª, a 18ª e os instrumentos novos, os períodos de negociação e de bloqueio na B3, as regras de cessão do plano
   e da escritura, a mecânica de eleição (inclusive leilão reverso) e o lock-up das ações. Montar a linha do tempo de negociabilidade.
2. **E1 / base de dados:** extrair todas as versões das planilhas de dados do RI (antes e depois da reapresentação) para o CSV longo; resolver a série
   trimestral 1T20–último trimestre por segmento com a regra de precedência; aba de conflitos com **original × reapresentado** (mede a fraude);
   conciliar com a CVM (DFPs originais e reapresentadas de 2021–22). Para o backtest, guardar a safra de cada data.
3. **E4 / balanço refeito:** reclassificar risco sacado e forfait como dívida; refazer o EBITDA sem VPC e descontos indevidos; dívida total ajustada em cada data.
4. **E2–E3:** varejo omnicanal com juros altos; competição no e-commerce; lojas físicas como core pós-RJ; autofinanciamento por canal.
5. **E5–E6:** quadro de credores por classe e moeda; garantia da 18ª (sujeita × não sujeita, cobertura); cessões fiduciárias de recebíveis de cartão; DIP;
   bondholders (Chapter 15); tabela de opções do plano final parametrizada (leilão reverso com teto e rateio, conversão, debêntures novas, opção padrão).
6. **E7–E9:** modelo integrado na estrutura vertical (`docs/04_modelos.md`), com uma entidade principal e venda de ativos (Hortifruti, Uni.Co) na cascata;
   precificação por rota em cada data de decisão.
7. **Backtest (D6):** tabela preço de mercado × nosso preço justo × recovery realizado por data, com a explicação dos erros; calibrar o roteiro.

## Pedido de documentos (Americanas)
**Públicos (o agente coleta o que a rede permitir — dados abertos da CVM funcionam neste ambiente — ou o time envia):**
- [ ] **Planilhas de dados históricos do RI (todas as versões, inclusive anteriores à reapresentação) e planilha de fundamentos do último trimestre**
- [ ] DFPs 2020–2025 (originais e **reapresentadas** de 2021–22) e ITRs 2023–2026; releases de resultado
- [ ] Fatos relevantes de 11/01/2023 em diante; relatório do comitê independente sobre as inconsistências
- [ ] Escrituras e aditamentos das debêntures (17ª, 18ª e demais) e das debêntures novas do plano; editais e atas de assembleias de debenturistas
- [ ] **Comunicados da B3 e dos agentes fiduciários sobre bloqueio/suspensão de negociação** das debêntures; quantidade em circulação por série
- [ ] Indenture dos bonds e documentos do Chapter 15
- [ ] Histórico de PU e negócios das debêntures (ANBIMA/B3) de jan/2023 a hoje; histórico de AMER3 (com o grupamento)

**Autos (PDF via OAB):**
- [ ] Petição inicial da RJ e da tutela cautelar
- [ ] Relação de credores (devedora e administrador judicial) e quadro-geral
- [ ] Plano: todas as versões e aditivos, com anexos (laudos de viabilidade e de avaliação, art. 53) — laudos só como sanity check
- [ ] PSA com os bancos (se juntado)
- [ ] Ata e mapa de votação da AGC de 19/12/2023
- [ ] Decisão de homologação (26/02/2024) e recursos relevantes
- [ ] **Materiais de eleição**, edital e resultado do leilão reverso; listas de eleição de opções; regras de cessão e de bloqueio
- [ ] RMAs do administrador judicial (amostra trimestral)
- [ ] Decisão de encerramento e objeções

## Próximos passos
1. Receber ou coletar os documentos acima e montar `indice_documentos.md` e a pasta `dados/` (CSV da série do RI, com o mesmo extrator da Raízen).
2. Montar a linha do tempo de negociabilidade dos papéis (E0) — define em quais datas do backtest a compra era executável.
3. Rodar E1–E6 com informação até **D3** (dez/2023), o ponto de maior assimetria com plano conhecido.
4. Construir o modelo integrado com balanço refeito e a precificação da 17ª e da 18ª por opção e por rota.
5. Backtest D1–D6 e calibração do roteiro; depois, especificar os módulos do agente.

## Fontes das buscas iniciais (só para localizar fatos)
InfoMoney (linha do tempo), Agência Brasil (homologação), Mais Retorno (pedido de RJ e plano v1), Money Times e Trademap (debêntures),
Folha PE (participação dos acionistas de referência), Bloomberg Línea e InvestNews (encerramento e resultados 2025–26), plano no RI (mziq).
Os detalhes 🔶 serão conferidos nos documentos primários; nenhum número de imprensa entra nos modelos.
