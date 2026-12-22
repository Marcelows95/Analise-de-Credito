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

## Estrutura do modelo e base de dados (definido em 01/12/2026)
- **Modelo anual com abertura trimestral só de 2025 e 2026.** Colunas: 2021A, 2022A, 2023A, 2024A · 1T25, 2T25, 3T25, 4T25 → 2025A ·
  1T26, 2T26, 3T26 (realizados), 4T26E → 2026E · 2027E em diante (anual). Mesma estrutura vertical do modelo integrado da Raízen
  (premissas → operação/DRE → três demonstrações → FCFF → dívida reestruturada → recovery → precificação do papel).
- **Fontes:** não há planilha de dados do RI da Americanas. A base gerencial (KPIs, GMV, lojas, EBITDA ajustado, quebras do release) vem dos **PDFs de
  release de resultados**; a base contábil (DRE, BP, DFC) vem dos **dados abertos da CVM** (`dados/americanas_cvm_dfp_itr.csv`, já extraído).
  Em conflito vale o documento mais recente (release ou DFP/ITR que reapresenta o período).
- **Reapresentações (CVM, já mapeadas):** 543 divergências entre entregas em `dados/americanas_cvm_dfp_itr_conflitos.csv`. 2021 original → reapresentado:
  PL de +R$ 15,9 bi → −R$ 12,6 bi; EBIT de +R$ 0,76 bi → −R$ 4,49 bi; lucro de +R$ 0,54 bi → −R$ 6,24 bi; fornecedores +R$ 2,3 bi.
  É a medida contábil da fraude; o modelo usa o reapresentado e mostra o original na conciliação.
- **Cobertura CVM:** DFP 2020-2025 (2025 entregue em 25/03/2026) e ITR 1T25-3T26. O 4T de cada ano = ano − 9M.
- **Releases recebidos (PDF, não commitados):** 4T21, 2022, 2023 e 6M24, 2024, 2025, 1T26, 2T26 e 3T26. Extraídos para
  `dados/americanas_releases.csv` (536 valores com página) e `dados/americanas_releases_conflitos.csv` (53 conflitos entre versões; vale o mais recente).
  Faltam os releases trimestrais de 2025 (1T25-3T25): os trimestres de 2025 vêm das comparações dos releases de 2026 e da CVM.

## Precificação das debêntures da 22ª emissão (03/12/2026)
- **v3 (03/12/2026):** `modelos/Vision_Brazil_-_Americanas_precificacao_22a_emissao_v3.xlsx`, gerada por
  `modelos/build_americanas_recovery_rj.py` sobre a v2 ajustada pelo usuário (`modelos/base/..._v2_ajustado.xlsx`).
  - Só AMERE2 e AMERF2, as séries em reais.
  - A aba da AMERF2 é uma cópia da AMERE2 revisada, com estas premissas:
    - CDI 13,75%, sem cash sweep, comprador a CDI + 10% e recovery de 50%;
    - preço da AMERF2 em 40% do PAR (ajuste do usuário).
  - Nova aba Recovery RJ: R$ 1,00 de crédito pré-RJ vira R$ 1,00 de debênture (cl. 6.2.6.3).
    - Cenário conservador: só o fluxo contratual (CDI realizado e depois a curva), sem sweep, ações ou recompra.
    - Desconto a IPCA + 20%: recovery de 79,7% (AMERE2) e 76,5% (AMERF2) em 25/09/2024; 54,5% e 52,4% na data do pedido de RJ.
    - TIR do fluxo: 17,8% nominal, cerca de IPCA + 12,6%.
    - O principal com juros incorporados na carência (1,3553 por R$ 1) bate com o SND da AMERF2 (138,50 ÷ 102,19).
  - Pacote da Opção II, sem leilão reverso e sem recompra:
    - 86,7% do crédito virou ações e 13,3% debêntures (R$ 12.007 e R$ 1.841 mi, DFP 2024).
    - Ações a R$ 130 pós-grupamento (R$ 1,30), com 1 bônus a cada 3 ações.
    - Base de R$ 33 por ação (R$ 0,33 em 14/08/2024) a 100%: recovery de 39,7% (AMERE2) e 39,3% (AMERF2) na data-base;
      27% na data do pedido de RJ.
    - Ao preço atual de R$ 4,27: cerca de 14%.
- **Arquivo:** `modelos/Vision_Brazil_-_Americanas_precificacao_22a_emissao_v2.xlsx` (v2: eventos pagos; v1 mantida), gerado por `modelos/build_americanas_pricing_model.py`.
  - Usa o template de precificação da Oncoclínicas ("Aquisição CRI Itaú Proposta 2 v5", fora do git), no mesmo padrão da Raízen.
  - Abas: Resumo, uma aba Model por série (AMERE2, AMERF2, AMERG2) e as abas de curva e calendário do template.
- **Eventos pagos (v2, 03/12/2026):** `dados/americanas_22a_eventos.csv`, tirado do SND/B3 (PU de eventos e agenda), com os eventos
  informados pela emissora e pelo agente fiduciário (Vórtx). O portal de operações da Vórtx é renderizado em JS e não abriu daqui.
  - AMERE2: juros de 26/10/2026 de R$ 4,4997/deb (R$ 56,0 mi) e oito amortizações extraordinárias desde dez/25, somando R$ 1,8349/deb
    (R$ 22,8 mi). As de 2026 até set/26 somam R$ 17,1 mi, o que bate com o ITR; a de 22/10 soma R$ 974 mil, o que bate com o fato relevante.
    Em 23/12/2025 houve juros de carência de R$ 17,88/deb incorporados ao VNU, sem pagamento.
  - AMERF2: juros de R$ 5,8604/deb (R$ 28,3 mi).
  - AMERG2: juros de R$ 2,4623/deb (R$ 3,5 mi) e um "evento genérico" de R$ 0,0767/deb em 23/11/2026, de natureza não informada.
  - Os juros das três séries somam R$ 87,7 mi, contra R$ 88 mi no ITR.
  - Agenda: juros no dia 26 de jan/abr/jul/out até o vencimento.
  - O VNU de cada aba deduz as amortizações pagas após 30/09/2026 e entre a data-base e a aquisição.
  - O CDI do período foi calibrado em 13,7% a.a., implícito no cupom pago. Com isso, modelo e pago diferem em menos de 1%.
  - O VNU da AMERF2 (R$ 138,51) bate com o VN do SND (R$ 138,50).
- **Histórico desde a emissão (v2, 03/12/2026):** bloco a partir da linha 124 de cada aba Model, de jul/24 a nov/26, por debênture.
  - Saldo (VNU + juros) parte do VN do SND no início da rentabilidade (25/09/2024: R$ 79,46 / 102,19 / 111,27).
  - Juros pelo CDI diário (128%) ou 8,35% a.a. com a PTAX diária; base em `dados/bcb_cdi_ptax_diario.csv`, aba Hist BCB (SGS 12 e 1).
  - Subtrai os eventos pagos da tabela de eventos e mostra o fluxo pago e o saldo da série em R$ mi.
  - Em 30/09/2026 o saldo da série difere do ITR em R$ +0,6 / +0,7 / −0,2 mi.
- **Termos:** Plano de RJ (cl. 6.2.6.3) e ITR 3T26, nota 20.
  - Emissão em 26/07/2024; carência até jul/26; juros trimestrais a partir de 26/10/2026 (R$ 88 mi pagos nessa data).
  - AMERE2: 128% do CDI, jul/28, prioritária no cash sweep e nas garantias.
  - AMERF2: 128% do CDI, jul/29.
  - AMERG2: PTAX + 8,35%, jul/29.
  - Saldos em set/26: R$ 1.363 / 689 / 174 mi; quantidades: 12.442.937 / 4.827.464 / 1.404.158.
- **Mecânica:** timeline mensal em dias úteis.
  - PU PAR = VNU após o cupom de 26/10 + juros acumulados.
  - Cenário adimplente e cenário de inadimplência: default em jul/27 e recovery de 52% em 24 meses, vindos do modelo da companhia.
  - Fluxo esperado ponderado pela probabilidade de inadimplência (50%, premissa) e saída no secundário pelo retorno exigido do comprador.
  - Saídas: TIR, MOIC, spread sobre o CDI, preço máximo para a TIR-alvo de 20%, e quatro tabelas de sensibilidade (tabelas de dados do Excel).
- **Resultado com preços provisórios** (AMERE2 a 85% do PU PAR; F2 e G2 a 70%):
  - TIR adimplente de 32% / 39% / 26%;
  - TIR esperada de 6% / 18% / 10%;
  - preço máximo esperado para 20% a.a. de 70% / 68% / 57% do PU PAR.
- **Pendências:** PU ANBIMA ou último negócio de cada série; cronograma do cash sweep (Uni.Co e HNT); probabilidade de default e recovery
  calibrados no modelo da companhia; curva DI atualizada; escritura assinada (prioridade e eventos de vencimento antecipado).

## Modelo v3: histórico desde 2017 (02/12/2026)
- **Arquivo:** `modelos/Vision_Brazil_-_Americanas_modelo_v3.xlsx`, gerado por `modelos/add_historico_2017.py`.
  - Parte do v2 ajustado pelo usuário (`modelos/base/Vision_Brazil_-_Americanas_modelo_v2_ajustado.xlsx`) e insere 2017A a 2020A.
  - As colunas existentes ficaram idênticas, salvo as variações de 2021A contra 2020A, que passam a ter base.
- **Fonte de 2017 a 2020:** B2W Companhia Digital, mesmo CNPJ da Americanas S.A. e antecessora jurídica (PDFs das DFPs 2017 a 2020 e dados
  abertos da CVM). Vale a entrega mais recente: 2017 reapresentado na DFP 2018; balanço de 31/12/2020 reapresentado na DFP 2022 (fraude).
  O ativo passa de R$ 22,6 bi para R$ 16,6 bi.
- **Conferência:** EBIT, lucro, ativo = passivo + PL e atividades do fluxo batem com os publicados. As notas (receita, natureza das despesas,
  financeiro) fecham com a DRE.
- **Quebra de perímetro:** de 2017 a 2020 é só o digital (B2W). 2021 inclui o varejo físico da LASA a partir de jun/21; 2022 em diante é o combinado.
  O consolidado da Lojas Americanas (que consolidava a B2W) de 2017 a 2020 está extraído em `dados/lasa_cvm_dfp_2017_2021.csv` como alternativa
  comparável, ainda não usado no modelo.

## Modelo v2: premissas e projeções da DRE (01/12/2026)
- **Arquivo:** `modelos/Vision_Brazil_-_Americanas_modelo_v2.xlsx`, gerado por `modelos/build_premissas_dre.py`.
  - Parte da base ajustada pelo usuário (`modelos/base/Americanas_3_demonstracoes_ajustado.xlsx`) e cria por cima dela a seção de premissas.
  - A dinâmica segue o modelo da Oncoclínicas: linha de valor seguida da linha de premissa; histórico calculado; projeção em azul com fundo amarelo.
- **Breakdown da Americanas:**
  - receita bruta por canal (físico, O2O, 3P, outros) × (1 + IPCA) × (1 + crescimento real);
  - tributos sobre vendas em % da receita bruta, chegando à receita líquida;
  - CMV pela margem bruta;
  - SG&A por natureza: pessoal e outras com IPCA mais crescimento real; despesas comerciais e D&A em % da receita; repartição em vendas e G&A;
  - financeiro por natureza sobre saldos de referência;
  - IR com compensação de prejuízo fiscal (alíquota efetiva de 23,8%).
- **Dados das notas explicativas:** `dados/americanas_notas_dre.csv`. Os checks históricos contra a DRE dão zero.
- **Pendências:**
  - notas de 2024 e 2025 no perímetro reapresentado (falta o PDF da DFP 2025);
  - premissas de crescimento por canal a calibrar;
  - projeção do balanço (capital de giro, capex e D&A, dívida) para substituir os saldos de referência provisórios.

## Base histórica em três demonstrações (refeita do zero em 01/12/2026)
- **Arquivo:** `modelos/Americanas_historico_3_demonstracoes.xlsx`. É gerado por `modelos/build_historico_3s.py` a partir de `dados/americanas_3s_bruto.csv`,
  que por sua vez sai de `dados/extrair_3s.py`.
- **Formato:** DRE, balanço e fluxo de caixa consolidados, anuais de 2021 a 2025, mais 1T26, 2T26, 3T26 e 9M26.
- **Fontes:** PDFs das DFPs 2022, 2023 e 2024 e dos ITRs 1T26, 2T26 e 3T26. A DRE e o fluxo de 2025 vêm da DFP 2025 pelos dados abertos da CVM
  (o PDF não foi enviado). A DFP 2021 enviada é a original, de antes da reapresentação, e aparece só na aba de conflitos.
- **Regra de conflito:** vale o documento mais recente.
- **Conferência:** os checks dão zero. EBIT e lucro batem com os publicados; o ativo bate com o passivo + PL e com o publicado; as atividades operacional,
  de investimento e de financiamento batem com as publicadas.
- O modelo v1 abaixo fica como referência anterior; o novo modelo será montado sobre esta base.

## Modelo v1 (`modelos/Vision_Brazil_-_Americanas_modelo_v1.xlsx`, gerado por `modelos/build_americanas_modelo.py`)
- **Três demonstrações integradas**, com histórico completo em todas as colunas (2021-24 anual; 1T25-3T26 trimestral):
  - **DRE e breakdown de receitas e custos pelos releases:** GMV (físico, digital, outros), receita bruta por canal (2025-26), receita líquida
    por segmento (varejo, HNT, Uni.Co; varejo comparável), CMV, lucro bruto, SG&A sem D&A, outras, EBITDA, despesas da RJ, ajustes, EBITDA ajustado,
    arrendamentos, ex-IFRS 16, extemporâneos, D&A, financeiro, IR, descontinuadas e lucro. O lucro bate com a CVM em todos os períodos.
  - **Balanço pela CVM:** caixa e aplicações, recebíveis, estoques, tributos a recuperar, ativos mantidos para venda, depósitos judiciais,
    imobilizado (com direito de uso) e intangível; fornecedores, risco sacado, dívida, arrendamentos, obrigações fiscais, passivos do PRJ (release),
    provisões, passivos de descontinuadas e PL. "Outros" por diferença do total publicado.
  - **Fluxo de caixa pela CVM** (operacional antes e depois do capital de giro, capex, aplicações, venda de ativos, captações, amortizações,
    arrendamentos, aumento de capital) e **fluxo projetado pelo método indireto**, que fecha o balanço (check zero em todas as colunas).
- **Regra de dados:** CVM com só a entrega mais recente de cada data (misturar entregas somava contas duas vezes: fornecedores LP de 2024 e capex de 2025);
  releases com o mais recente prevalecendo (2021 do release 2022, 2022 do release 2023, 2023 do release 2024, 2024-25 do release 2025).
- **Projeção pré-IFRS 16** a partir do 4T26E: arrendamentos pagos no EBITDA ajustado ex-IFRS 16; direito de uso e passivo de arrendamento constantes.
  Capital de giro pela receita (saldos de dez/25); tributos parcelados e passivos do PRJ quitados pelos cronogramas; tributos a recuperar constantes
  (monetização como upside); caixa negativo = antecipação dos recebíveis de cartão (R$ 0,7 bi).
- **PRJ consolidado (16/07/2024) recebido**, com a minuta da escritura da 22ª emissão (anexo 6.2.6.3(ii)). O que ele muda no modelo:
  - **Séries confirmadas:** AMERE2 = prioritária em real (128% do CDI, bullet no 48º mês = jul/28); AMERF2 = simples em real (128% do CDI, 60º mês);
    AMERG2 = simples em dólar (8,35%, 60º mês). Carência de 24 meses com juros incorporados; juros trimestrais a partir do 27º mês. Sem covenants.
  - **Prioridade só nas garantias:** a prioridade da AMERE2 vale sobre o produto da excussão das ações das SPEs Uni.Co e HNT (escritura 4.15.2),
    no cash sweep e no resgate facultativo (6.2.1). Uni.Co já foi vendida e a HNT está sendo vendida em lojas ao Oba. **Num default, fora disso,
    a AMERE2 concorre pro rata com AMERF2, AMERG2 e os demais quirografários.** A premissa de prioridade absoluta do v1 estava errada.
  - **Cash sweep só de UPIs** (HNT, Uni.Co, AME, Digital) e de pontos da HNT: os R$ 169 mi a receber de Uni.Co e HNT vão para as debêntures, com a AMERE2
    primeiro; a venda de imóveis (R$ 130 mi) fica com a companhia. Faixas: até R$ 1 bi acumulado vai para o sweep; de R$ 1 bi a R$ 2 bi fica com a companhia.
  - **Vencimento antecipado automático** por qualquer falta de pagamento, sem prazo de cura (7.1(i)); cross-default acima de R$ 50 mi; pedido de RJ ou RE.
  - **Restrições:** dívida nova limitada a R$ 750 mi (corrigidos pelo IPCA), sem garantia real, fora a antecipação de recebíveis; ônus limitados a
    R$ 200 mi (marcas fora do limite); sem dividendos. O refinanciamento do modelo passou a respeitar essa cesta.
- **Outros ajustes do v1:** o fluxo de caixa de 12 meses do release do 3T26 (resultado operacional −441, capital de giro +408, capex −162, outros +8 = −187)
  não tem linha financeira. O resultado financeiro contábil além dos juros (−2,8% da receita) é quase todo AVP e correção de passivos, sem caixa, e saiu.
  Ficou um custo de antecipação de recebíveis de −0,5% da receita (premissa). A liquidez passou a contar os recebíveis de cartão (R$ 0,7 bi em set/26).
- **Resultado (base: +3% real, SG&A −1 p.p./ano até 2029, margem bruta estável, sem aporte):** EBITDA ajustado ex-IFRS 16 negativo no horizonte
  (2026E −R$ 466 mi; 2028E −R$ 298 mi); o caixa (com os recebíveis de cartão) não cobre os juros de 2027 → **default em 2027**. Capital necessário para pagar
  tudo em dia até o vencimento da AMERE2: ~R$ 3,6 bi. PL fica negativo em 2030E.
- **AMERE2:** recebe ~R$ 10 por R$ 100 do sweep em 2027 e o recovery em 2028. EV de 0,25x a receita, fornecedores e risco sacado do balanço projetado
  concorrendo e AMERE2 pari passu → recovery de 52% para todas as séries.

| Cenário | Recovery AMERE2 | TIR a 90% do par | Preço máximo (TIR 20%) |
|---|---|---|---|
| Pessimista (0% real, sem ganho de margem, EV 0,15x) | 27% | −42% | 30% |
| Base (EV 0,25x) | 52% | −18% | 49% |
| Otimista (+5% real, margem +0,5 p.p./ano, EV 0,35x) | 78% | 4% | 72% |

- **Leitura:** pelo PRJ, a AMERE2 não é um crédito protegido. É um crédito quirografário com recebimento antecipado do sweep, e o valor depende do EV
  numa nova reestruturação e de quantos credores concorrem. Sensibilidades no modelo: prioridade absoluta (`rc_prio` = 1) e fornecedores fora do concurso.
- **Premissas a preencher:** PU indicativo da AMERE2 (ANBIMA); a escritura **assinada** da 22ª emissão (o PRJ traz só a minuta) e os contratos de garantia;
  o cronograma de recebimento de Uni.Co e HNT; curvas de DI e IPCA; eventual aporte dos acionistas (linha `p_eq`).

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
0. Modelo v1 do caso atual (AMERE2) revisado com o PRJ consolidado; conferir a escritura assinada e preencher o PU antes de recomendar compra.
1. Receber ou coletar os documentos acima e montar `indice_documentos.md` e a pasta `dados/` (CSV da série do RI, com o mesmo extrator da Raízen).
2. Montar a linha do tempo de negociabilidade dos papéis (E0) — define em quais datas do backtest a compra era executável.
3. Rodar E1–E6 com informação até **D3** (dez/2023), o ponto de maior assimetria com plano conhecido.
4. Construir o modelo integrado com balanço refeito e a precificação da 17ª e da 18ª por opção e por rota.
5. Backtest D1–D6 e calibração do roteiro; depois, especificar os módulos do agente.

## Fontes das buscas iniciais (só para localizar fatos)
InfoMoney (linha do tempo), Agência Brasil (homologação), Mais Retorno (pedido de RJ e plano v1), Money Times e Trademap (debêntures),
Folha PE (participação dos acionistas de referência), Bloomberg Línea e InvestNews (encerramento e resultados 2025–26), plano no RI (mziq).
Os detalhes 🔶 serão conferidos nos documentos primários; nenhum número de imprensa entra nos modelos.

## Deck de comitê v1 (03/12/2026)
- **Arquivo:** `deck/VisionBrazil_Americanas_v1.pptx`, gerado por `deck/build_americanas_deck.py`.
  - Reaproveita as classes de slide do deck da Raízen e o template Alliança v5 (fora do git).
  - Para rodar: `PPTX_SKILL=<skill pptx> python3 deck/build_americanas_deck.py`.
- **Fonte dos números:** valores calculados da precificação v3 ajustada pelo usuário (`modelos/base/..._v3_ajustado.xlsx`), mais a base histórica
  em três demonstrações, os releases e os eventos do SND.
- **Roteiro (foco nas debêntures e no preço de aquisição):**
  - sumário executivo;
  - overview da companhia e da RJ;
  - plano: opções da classe III e termos da 22ª emissão;
  - causas da crise e momento atual;
  - debêntures emitidas e secundário (este último ainda é placeholder);
  - recovery do credor pré-RJ: só debêntures e pacote da Opção II;
  - precificação: resumo, sensibilidades e preço máximo;
  - conclusão;
  - anexo com DRE, balanço, fluxo de caixa e metodologia.
- **Pendente:** números do secundário. Com eles, atualizar o preço (D35 das abas Model) e regerar o deck.

## Deck de comitê v2 (03/12/2026)
- **Arquivo:** `deck/VisionBrazil_Americanas_v2.pptx`. É a revisão do v1 com base no deck Oncoclínicas v6 e nas notas do usuário.
- **Ordem do usuário:** overview, causas da crise, RJ, plano, termos, linha do tempo, emitidas, momento atual, secundário, recovery, precificação, conclusão.
  Os títulos ficaram sem numeração de seção, como na Oncoclínicas.
- **Layouts da Oncoclínicas:**
  - linha do tempo com etapas e colchetes tracejados (RJ e debêntures);
  - opções de pagamento com rótulo navy e painel de texto;
  - tabela de termos com a linha "% PU no secundário";
  - um slide por série para o secundário (a preencher);
  - aquisição em Cenário I (até o vencimento) e Cenário II (venda no secundário).
- **Novos:**
  - Linha do tempo e pagamentos: realizados pelo SND e projetados pela precificação v3.
  - Evolução do saldo: PU reconstruído pelo CDI diário. Bate com o SND: AMERF2 em R$ 138,50 em jul/26; PU PAR de dez/26 a 0,1% do modelo.
  - Momento atual com FCFF (caixa operacional + juros de dívida pagos − capex − arrendamentos) contra os juros de 2027E (~R$ 340 mi).
  - Pacote da Opção II em gráfico empilhado por preço da ação.
  - Preço máximo em gráficos por PD e recovery.
  - Recovery só debêntures a partir de IPCA + 15%.

## Deck de comitê v3 (secundário)

- Negócios da B3 recebidos (dados/Historico_AMERF2_AMERE2.xlsx), extraídos para `dados/americanas_22a_negocios_secundario.csv` e `dados/americanas_22a_pu_historico.csv`.
- Slides AMERF2 e AMERE2 preenchidos: card da série, quantidade mensal com % do PU ponderado e bolhas por negócio (data × % do PU, tamanho = quantidade).
- AMERF2: último negócio em 03/12/2026, 436 mil debêntures a 40,0% do PU (R$ 24,6 mi), o que confirma a premissa de 40%. Em set-out/26 negociou a 12-20%. Ponderado: 39,7% em 2025 e 25,1% em 2026.
- AMERE2: 4 registros (dois pares, 14 debêntures) em 2025; sem formação de preço. É precificada por analogia com a AMERF2.
- Os volumes estão como registrados pela B3: negócios intermediados aparecem em pares.

## Recovery do credor pré-RJ refeito (precificação v4 e deck v4)

- **Erro corrigido:** "só debêntures" (80%/77%) não era o recovery do crédito; era o valor de R$ 1 de debênture na entrega (IPCA + 20%).
  Nenhum credor trocou 100% do crédito por debêntures. Na Opção II, o saldo pós-leilão de cada credor foi pago em cascata:
  - ações (cl. 5.1.2);
  - debêntures, a R$ 1 por R$ 1 (cl. 6.2.6.3);
  - recompra em dinheiro (cl. 6.2.6.4);
  - o resto é deságio.
- **Rateio:** tudo é pro rata do saldo, então a proporção ações:debêntures (86,7%:13,3%) é a mesma para todos os credores.
  - Bancos recebem a série prioritária (AMERE2) no lugar da simples (cl. 6.2.6.3.2).
  - Debenturistas e bondholders recebem a AMERF2/AMERG2.
- **Créditos da Opção II pós-leilão (estimados): R$ 21,9 bi,** pela movimentação da dívida da DFP 2024 (nota 1.1):
  - haircut de R$ 12.203 mi, menos o leilão reverso (R$ 2.037 mi a 70% de desconto) e as Opções I e Geral, dá deságio de R$ 7.108 mi;
  - somam-se ações (R$ 12.007 mi), debêntures (R$ 1.841 mi) e recompra (R$ 933 mi).
- **Por R$ 1,00 de crédito:** 54,9% em ações, 8,4% em debêntures, 4,3% em dinheiro e 32,5% de deságio.
  - Com a ação após o lock-up (R$ 0,33 em 14/08/2024) e as debêntures a IPCA + 20%: recovery de 29,4% para bancos (AMERE2) e 29,1% para debenturistas (AMERF2).
  - Trazido à data do pedido: ~20%.
  - Sem sensibilidade ao preço da ação, por decisão do usuário.
- **Planilha:** a v4 só altera a aba Recovery RJ da v3. A edição foi feita no XML, com fórmulas e valores em cache, e as data tables das abas Model foram preservadas. As fórmulas foram conferidas por recálculo de uma cópia no LibreOffice.
- **Deck v4:** os dois slides de recovery viraram um só, com a cascata por R$ 1,00 de crédito (banco × debenturista). Sumário e metodologia foram atualizados.

- Deck v4: retirado o cenário de saída no secundário dos slides de precificação (papéis curtos; tese é carregar até o vencimento). Slide "Cenário II" removido; "Cenário I" virou "até o vencimento".

## Precificação v5 (AMERF2 replicada da AMERE2 revisada) e slides de preço refeitos

- **Base:** a v4 revisada pelo usuário. Na aba Model AMERE2 houve:
  - coluna nova (a timeline começa em H);
  - linha de PU ANBIMA removida;
  - premissas novas: quantidade 1, recovery de 30% na data do default, venda no secundário desligada;
  - três data tables novas, com preços de 20% a 50%:
    - TIR adimplente × preço (H59:N59);
    - TIR de inadimplência, recovery × preço (I63:O70);
    - TIR esperada, PD × preço (I74:O78).
- **AMERF2:** clonada no XML a partir da AMERE2 revisada, com fórmulas, estilos e data tables. As premissas e os eventos próprios da série vieram da AMERF2 anterior:
  - ticker, série, prioridade, vencimento, quantidade, saldo e texto do cash sweep;
  - eventos SND;
  - data de saída igual ao próprio vencimento.
- **Resumo:** a coluna D agora espelha a C, trocando só a aba.
- **Correção:** D23 tinha `ISNUMBER(#REF!)` (sobra da linha ANBIMA apagada); simplificado nas duas abas, sem mudar o valor.
- **Valores em cache da AMERF2:** recalculados no LibreOffice, forçando o recálculo, só numa cópia na scratchpad.
  - Na AMERE2, o LibreOffice reproduz o Excel com erro de até 1e-8.
  - A linha H59:N59 dá #VALUE! no LibreOffice; foi calculada rodando o modelo a cada preço.
  - O arquivo final mantém as data tables do Excel e fullCalcOnLoad.
- **Deck:** os slides 14-17 (resumo, TIR × preço, sensibilidades e preço máximo) foram refeitos a partir dessas tabelas.
  - A 40%: TIR esperada de 84% (AMERE2) e 63% (AMERF2); default dá −7%; teto de 65,7% e 65,0%.
  - Pagamentos projetados agora usam a quantidade adquirida da célula D36.

## Precificação v6 (recovery com defasagem de 24 meses)

- Com o recovery recebido na data do default (defasagem 0), o fluxo esperado devolvia a maior parte do capital em jul/27, antes do vencimento, e inflava a TIR esperada (AMERE2 com PD 80%: 43%).
- Na v6, D49 = 24 meses nas abas Model AMERE2 e Model AMERF2 (recovery em jul/29), em linha com o prazo da própria RJ da Americanas (pedido em jan/23, entrega dos novos títulos ~18-24 meses depois). As tabelas de dados foram preservadas.
- A 40% do PU PAR: TIR no default (1,9%); TIR esperada com PD 50% de 60,0% (AMERE2) e 47,6% (AMERF2); AMERE2 com PD 80%: 20,7%. O MOIC não muda com a defasagem.
- Deck v5 (`deck/VisionBrazil_Americanas_v5.pptx`): é a versão editada pelo usuário, com só as tabelas dos slides 13 a 15 atualizadas. Gráfico, subtítulos e notas de fonte continuam com os números da v5.

## Precificação v7 (saída pela venda da dívida reestruturada) e deck v6 (antes × depois da RJ)

- **Nova lógica de saída no default** (pedido do usuário): no cenário base a companhia reestrutura a dívida com 30% de recovery, a IPCA + 20%, com duration de 7 anos (juros capitalizados, bullet). No dia seguinte à reestruturação a dívida nova é negociada a IPCA + 30%, e esse preço define a saída.
  - Preço da dívida nova = ((1 + 20%) ÷ (1 + 30%))^7 = 57,1% da face (o IPCA se cancela).
  - Recovery de saída = 30% × 57,1% = 17,1% do crédito no default, recebido na reestruturação (default em 26/07/2027 + 24 meses = 26/07/2029).
  - AMERE2: crédito de R$ 108,80/deb. e saída de R$ 18,64. AMERF2: R$ 142,26 e R$ 24,37.
- **Planilha** `modelos/Vision_Brazil_-_Americanas_precificacao_22a_emissao_v7.xlsx`, gerada por `modelos/build_americanas_pricing_v7.py` a partir da v6 ajustada, com openpyxl:
  - data tables, imagem da capa e fórmula matricial preservadas; fullCalcOnLoad ligado;
  - Model D56:D58 com as premissas novas (cupom, duration, taxa de saída); D59 = preço, D60 = recovery de saída, D61 = valor por debênture;
  - linha 29 do fluxo de default passa a usar D60 em vez de D48;
  - Resumo, linhas 45 a 49, com as premissas novas;
  - D46 da AMERE2 voltou a 50% (estava em 80%, sobra de teste na v6).
- **Resultados a 40% do PU PAR** (recalculados no LibreOffice numa cópia):

  | | AMERE2 | AMERF2 |
  |---|---|---|
  | TIR adimplente | 127,2% | 85,7% |
  | TIR no default | (20,1%) | (20,1%) |
  | TIR esperada (PD 50%) | 54,6% | 43,1% |
  | MOIC esperado | 1,90x | 2,10x |
  | Preço-teto esperado para 20% a.a. | 57,6% | 56,9% |

  - A linha H59:N59 continua dando #VALUE! no LibreOffice; no Excel recalcula normalmente. Ela não muda, porque a TIR adimplente não depende do recovery.
- **Deck v6** `deck/VisionBrazil_Americanas_v6.pptx`, gerado por `deck/build_americanas_deck_v6.py` a partir do v5 editado pelo usuário:
  - slides 6 a 8 novos, de antes × depois da RJ:
    - a nova Americanas (tabela 2022 × 2025 × set/26 e o que ficou, o que saiu, o que ainda pesa);
    - tamanho (receita, EBITDA ajustado e GMV por canal);
    - passivo (dívida, risco sacado e fornecedores de R$ 45,4 bi para R$ 5,1 bi; PL; juros);
  - slide 16 novo: cenário de saída (cascata por R$ 100 de crédito, premissas por série e sensibilidade taxa de venda × duration);
  - slides 17 a 19 de precificação e sensibilidades atualizados com a v7 (gráfico, tabela, subtítulo e notas de fonte);
  - páginas renumeradas.

## Notícia 15/12/2026: acordo com a Receita Federal (Broadcast)

- **Acordo:** cobre R$ 7,5 bi de débitos tributários federais que ainda estavam na esfera administrativa (Carf), de um passivo federal estimado em R$ 10 bi (75%). A divisão:

  | Parcela | R$ bi |
  |---|---|
  | Desconto de multas, juros e encargos | 3,5 |
  | Créditos de prejuízo fiscal | 2,8 |
  | Pagamento em caixa | 1,2 |

  - O pagamento em caixa é em 10 anos, com parcelas progressivas corrigidas por Selic + 1%: ~R$ 2,6 mi/mês (~R$ 31 mi/ano) nos 3 primeiros anos, com degraus nos anos 4-6 e 7-10.
  - A primeira parcela é em dez/26.
- **Resultado e saldos:**
  - Impacto negativo de ~R$ 1,2 bi no resultado do 4T26, porque quase não havia provisão; o PL de set/26, de R$ 3,8 bi, cairia para ~R$ 2,6 bi antes do resultado operacional do 4T.
  - Ficam fora do acordo ~R$ 2,5 bi de contingências federais: aduaneiras e processos com boa chance no Carf, segundo o CFO.
- **Dados operacionais da matéria:**
  - 1.445 lojas em set/26, ante 1.880 no início de 2023;
  - 9M26: receita bruta de R$ 11,2 bi (+8,3%), SSS de +8,7%, prejuízo de R$ 955 mi (R$ 227 mi no 9M25);
  - 3T26: receita líquida de R$ 2.966 mi (+10,3%);
  - consumo de caixa de ~R$ 200 mi nos 12 meses até set/26, ante ~R$ 500 mi um ano antes;
  - RJ encerrada por decisão judicial em out/26.
- **Leitura para as debêntures da 22ª:**
  1. **Cauda reduzida:** o acordo tira a maior contingência não provisionada, que poderia forçar um novo pedido. Leve positivo para a PD.
  2. **Caixa:** o desembolso de 2027-2029 (~R$ 30 mi/ano) é pequeno perto dos ~R$ 340 mi/ano de juros das debêntures. A tese de liquidez não muda: caixa de R$ 454 mi em set/26 e geração ainda negativa.
  3. **Num novo default:** o parcelamento tributário fica fora de uma RJ e pesa mais de 2030 em diante (~R$ 1,1 bi + Selic em 7 anos, ou ~R$ 150-250 mi/ano). Isso coincide com a vida da dívida reestruturada da nossa saída (7 anos a partir de jul/29) e é mais um motivo para o mercado precificar essa dívida a taxa alta (IPCA + 30%).
  4. **Escudo fiscal menor:** o uso de R$ 2,8 bi em créditos consome parte do prejuízo fiscal acumulado (R$ 6 bi segundo o CFO).
  5. **Covenants:** verificar na escritura da 22ª se há algum covenant de PL ou de alavancagem afetado pela perda de R$ 1,2 bi no 4T26.
- **Precificação v7:** sem alteração de premissas (PD de 50%, recovery de 30% a IPCA + 20% e saída a IPCA + 30%).

## Precificação v8 e deck v7: dívida reestruturada a 128% do CDI

- **Mudança (pedido do usuário):** a dívida nova da reestruturação passa a pagar 128% do CDI, a mesma remuneração das debêntures da 22ª, em vez de IPCA + 20%. Continua com face de 30% do crédito, 7 anos, juros capitalizados e bullet, vendida a IPCA + 30% no dia seguinte.
- **Preço:** como cupom e desconto estão em indexadores diferentes, o preço usa as curvas forward da ANBIMA (aba IPCA, ETTJ pré e IPCA) de jul/29 a jul/36:

  | Item | Valor |
  |---|---|
  | CDI forward | 12,9% a.a. |
  | Juro real forward | 6,8% a.a. |
  | Inflação implícita | 5,7% a.a. |
  | Cupom efetivo de 128% do CDI | 16,8% a.a. (≈ IPCA + 10,5%) |
  | Preço = (1,168 ÷ (1,057 × 1,30))^7 | 32,0% da face (era 57,1%) |
  | Recovery de saída | 9,6% do crédito (era 17,1%) |
  | Saída por debênture | R$ 10,44 (AMERE2) e R$ 13,65 (AMERF2) |

- **Planilha** `modelos/Vision_Brazil_-_Americanas_precificacao_22a_emissao_v8.xlsx`, gerada por `modelos/build_americanas_pricing_v8.py` a partir da v7, com openpyxl:
  - data tables preservadas; fullCalcOnLoad ligado;
  - D56 = 128% do CDI; D59 com a nova fórmula de preço; D62:D66 com CDI forward, juro real forward, cupom efetivo, inflação forward e cupom equivalente em IPCA +;
  - Resumo, linhas 50 a 52, com esses valores.
- **Resultados a 40% do PU PAR:**

  | | AMERE2 | AMERF2 |
  |---|---|---|
  | TIR adimplente | 127,2% | 85,7% |
  | TIR no default | (35,4%) | (35,4%) |
  | TIR esperada | 51,2% | 40,3% |
  | MOIC | 1,80x | 2,01x |
  | Preço-teto esperado | 55,2% | 54,5% |

  Na v7, as TIRs no default e esperadas eram de (20,1%), 54,6% e 43,1%.
- **Deck v7** `deck/VisionBrazil_Americanas_v7.pptx`, gerado por `deck/build_americanas_deck_v7.py`:
  - slide 16 com a cascata (100 → 30 → 9,6), as premissas forward e a sensibilidade de taxa de venda × % do CDI;
  - slides 17 a 19 atualizados com a v8.
- **Slide 15 (recovery pré-RJ) refeito no deck v7** (`slide_recovery` em `deck/build_americanas_deck_v7.py`), com a memória de cálculo explícita:
  - tabela por R$ 1,00 de crédito com face recebida × quantidade × preço na entrega = valor:
    - ações: 0,422 ação × R$ 0,33 = R$ 0,139;
    - bônus: 0,141 × R$ 0,32 = R$ 0,045;
    - debêntures: R$ 0,084 × 0,80 / 0,77 = R$ 0,067 / R$ 0,064;
    - dinheiro: R$ 0,043;
  - ponte da AMERE2: R$ 1,000 − deságio de R$ 0,325 − queda da ação de R$ 0,409 + bônus de R$ 0,045 − desconto da debênture de R$ 0,017 = R$ 0,294.
  - Números iguais aos do v5 (aba Recovery RJ da precificação v5).
- **Slide 15 passou a usar preço de mercado** (pedido do usuário), com os números da memória de cálculo da RJ (`modelos/Vision_Brazil_-_Americanas_memoria_recovery_RJ_2023.xlsx`):
  - debênture pelo 1º negócio da AMERF2 (39,1% do PU em 24/01/25): R$ 0,41 por R$ 1 de face, ou R$ 0,034 por R$ 1,00 de crédito;
  - recovery a mercado de 26,1% (R$ 0,261), igual para as duas séries, porque a AMERE2 não teve negócio representativo e usa o preço da AMERF2;
  - preço do plano (ação a R$ 1,30 e debênture ao par) ao lado: 67,5%;
  - ponte: R$ 1,000 − deságio de R$ 0,325 − queda da ação de R$ 0,409 + bônus de R$ 0,045 − desconto da debênture de R$ 0,050 = R$ 0,261.
  - O desconto a IPCA + 20% saiu do slide.

## Precificação v9 e deck v8: nova RJ só alonga a dívida; cenários de haircut

- **Mudança (pedido do usuário):** o recovery de 30% de face na nova reestruturação era agressivo demais. No caso base, a Americanas só alonga a dívida para 7 anos mantendo 128% do CDI, sem haircut. Cenários de haircut de face de 10%, 20% e 30%. A saída continua sendo a venda da dívida nova no dia seguinte a IPCA + 30%.
- **Planilha** `modelos/Vision_Brazil_-_Americanas_precificacao_22a_emissao_v9.xlsx`, gerada por `modelos/build_americanas_pricing_v9.py` a partir da v8:
  - D48 passou a ser o haircut de face (base 0%);
  - D60 = (1 − D48) × D59;
  - a data table I63:O70 varia o haircut de 0% a 35%;
  - o argumento `--haircut` gera as cópias dos cenários.
- **Preço da dívida nova:** 32,0% da face, sem mudança (curvas forward ANBIMA, 128% do CDI ≈ IPCA + 10,5%, vendida a IPCA + 30%).
- **Resultados a 40% do PU PAR** (cada cenário rodado no modelo e recalculado no LibreOffice):

  | Haircut | Recovery de saída | TIR no default | TIR esperada AMERE2 | TIR esperada AMERF2 | Preço-teto esperado E2 / F2 |
  |---|---|---|---|---|---|
  | 0% (base) | 32,0% | 0,4% | 60,8% | 48,3% | 62,2% / 61,5% |
  | 10% | 28,8% | (3,4%) | 59,6% | 47,2% | 61,2% / 60,5% |
  | 20% | 25,6% | (7,5%) | 58,2% | 46,1% | 60,2% / 59,5% |
  | 30% | 22,4% | (11,9%) | 56,9% | 45,0% | 59,2% / 58,5% |

  O cenário de 30% de haircut equivale a um recovery de 70% de face.
- **Deck v8** `deck/VisionBrazil_Americanas_v8.pptx`, gerado por `deck/build_americanas_deck_v8.py`:
  - slide 16 com a decomposição de R$ 100 de crédito (valor de saída, desconto a IPCA + 30% e haircut) por cenário, premissas do caso base e tabela de cenários;
  - slides 17 a 19 no caso base sem haircut;
  - a tabela de default do slide 18 passou a variar o haircut, com o destaque na linha de 0%.

## Precificação v10 e deck v9: duration de 5 anos e sensibilidade da taxa de saída

- **Mudanças (pedido do usuário):**
  - a duration da dívida nova passa de 7 para 5 anos;
  - nova sensibilidade da taxa de venda (IPCA + 20% a 40%) cruzada com o haircut (0% a 30%).
- **Caso base:** sem haircut, 128% do CDI por 5 anos, vendida a IPCA + 30% em jul/29.
  - Curvas forward de jul/29 a jul/34: CDI de 13,0% e inflação implícita de 5,8%; cupom efetivo de 16,9% (≈ IPCA + 10,5%).
  - Preço de 44,4% da face (era 32,0% com 7 anos), que é também o recovery de saída: R$ 48,28 por debênture na AMERE2 e R$ 63,13 na AMERF2.
  - A 40% do PU PAR: TIR no default de 13,2%; TIR esperada de 65,6% (AMERE2) e 52,4% (AMERF2).
- **Planilha** `modelos/Vision_Brazil_-_Americanas_precificacao_22a_emissao_v10.xlsx`, gerada por `modelos/build_americanas_pricing_v10.py` a partir da v9. Blocos novos nas abas Model, com taxa de saída × haircut:
  - Q61: recovery de saída, por fórmula;
  - Q68: TIR no default (tabela de dados, r1 = D58, r2 = D48);
  - Q75: TIR esperada (tabela de dados).

  O LibreOffice calcula as tabelas novas. Quatro pontos foram conferidos rodando o modelo direto (haircut de 10%, 20% e 30% a IPCA + 30%; haircut de 20% a IPCA + 25%) e bateram.
- **Recovery de saída por taxa de venda, sem haircut:**

  | Taxa de venda | IPCA + 20% | IPCA + 30% | IPCA + 40% |
  |---|---|---|---|
  | Recovery | 66,2% | 44,4% | 30,6% |

  Com haircut de 30%: 46,4%, 31,1% e 21,4%. A TIR esperada fica acima de 44,6% (AMERF2) em todos os cenários da grade.
- **Deck v9** `deck/VisionBrazil_Americanas_v9.pptx`, gerado por `deck/build_americanas_deck_v9.py`:
  - slide 16 de cenários de haircut com duration de 5 anos;
  - slide 17 novo: quatro grades de taxa de venda × haircut (recovery, TIR no default, TIR esperada AMERE2 e AMERF2);
  - slides 18 a 20 de precificação e sensibilidades no novo caso base.

## Precificação v11 e deck v10: sensibilidade ao preço de entrada (até 40% do PU PAR)

- **Mudança (pedido do usuário):** sensibilizar o preço de entrada, pagando no máximo 40% do PAR.
- **Planilha** `modelos/Vision_Brazil_-_Americanas_precificacao_22a_emissao_v11.xlsx`, gerada por `modelos/build_americanas_pricing_v11.py` a partir da v10:
  - as tabelas de dados existentes (adimplente, default × haircut e esperada × PD) passam a ir de 10% a 40% do PAR;
  - blocos novos com preço × taxa de saída, sem haircut: Y61 com a TIR esperada e Y70 com a TIR no default (tabelas de dados, r1 = D35, r2 = D58);
  - argumentos `--preco`, `--taxa` e `--haircut` para rodar cenários.

  A TIR adimplente a cada preço vem de rodar o modelo, porque a linha H59 dá #VALUE! no LibreOffice: 727,0% a 10% e 429,5% a 15%. O ponto de 25% / IPCA + 35% foi conferido rodando o modelo direto e bateu.
- **Resultados (sem haircut):**
  - TIR esperada a 40% do PAR: 60%-73% (AMERE2) e 48%-59% (AMERF2) entre IPCA + 20% e IPCA + 40%.
  - TIR no default a 40%: de 31% (IPCA + 20%) a (1%) (IPCA + 40%).
  - Preço-teto para TIR esperada de 20%: 61,8%-72,8% (E2) e 61,1%-72,1% (F2). Pelo default: 26,7%-48,8%, e 35,3% no caso base.
- **Deck v10** `deck/VisionBrazil_Americanas_v10.pptx`, gerado por `deck/build_americanas_deck_v10.py`:
  - slide 18 novo: TIR esperada E2 e F2 e TIR no default por preço × taxa de venda, mais o preço-teto por taxa de venda;
  - slides 20 e 21 de sensibilidade com preços de 10% a 40%, com o destaque movido para a coluna de 40%.

## Precificação v12 e deck v11 (16/12/2026): decisão pelo retorno no default

Pedido: desconsiderar o retorno esperado e usar o retorno no default para decidir preço e investimento.

- **Precificação v12** (`modelos/build_americanas_pricing_v12.py`, a partir da v11). Novas tabelas de dados nas abas Model:
  - Y79: preço-teto (TIR no default = TIR-alvo de 20%), taxa de saída × haircut (canto J49);
  - Y88: preço-teto por TIR-alvo (15% a 30%) × haircut, a IPCA + 30%;
  - Y96: MOIC no default, taxa × preço.
  - Y70 (TIR no default, preço × taxa) passa a usar o haircut de D48; as grades com haircut de 10%, 20% e 30% vêm de rodadas com `--haircut`.
- **Deck v11** (`deck/build_americanas_deck_v11.py`, reaproveita o v10):
  - sai a TIR esperada dos slides 16 a 19;
  - sai o slide de TIR esperada × PD;
  - slide 18: quatro grades de TIR no default, preço × taxa, uma por haircut, com verde onde a TIR é ≥ 20%;
  - slide 19: TIR no default, MOIC e preço-teto, mais o gráfico da TIR no default por preço;
  - a nota de premissas do anexo foi atualizada.
- **Números** (default jul/27, reestruturação e venda em jul/29, 128% do CDI, 5 anos; AMERE2 = AMERF2 no default):

| Haircut | Recovery | TIR default a 40% | MOIC | Preço-teto 20% a.a. (IPCA + 30%) |
|---|---|---|---|---|
| 0% | 44,4% | 13,2% | 1,32x | 35,3% |
| 10% | 39,9% | 8,9% | 1,21x | 32,5% |
| 20% | 35,5% | 4,3% | 1,10x | 29,8% |
| 30% | 31,1% | −0,7% | 0,99x | 27,0% |

  - Preço-teto por taxa de saída, sem haircut (IPCA + 20/25/30/35/40): 48,8 / 41,2 / 35,3 / 30,5 / 26,7%.
  - No pior canto da grade (IPCA + 40% e haircut de 30%), o preço-teto é 21,0%.

## Deck v12 (17/12/2026): geração de caixa trimestral no bloco antes e depois

- **Novo slide 9**, "Antes e depois da RJ | geração de caixa": FCO ex-risco sacado e FCFF por trimestre, de 1T22 a 3T26, com a ponte anual do FCO ao FCFF.
- **Dados:**
  - `dados/americanas_cvm_dfc_itr_dfp.csv`: DFC consolidada da CVM, com os ITRs de 2023 a 2026 (os de 2023 e 2024 foram baixados agora) e as DFPs de 2021 a 2025.
  - `dados/extrair_fco_fcff_trimestral.py` gera `dados/americanas_fco_fcff_trimestral.csv`.
- **Regras:**
  - versão mais recente de cada documento;
  - trimestre = acumulado do ano − acumulado até o trimestre anterior, no mesmo ano de referência;
  - 4T25 = DFP 2025 − 9M25 original;
  - o risco sacado sai do FCO (é dívida bancária);
  - FCFF = FCO ex-risco sacado + juros pagos de dívida − capex − arrendamentos (principal).
- **Conferência:** as somas anuais do FCO reportado batem com as DFPs (2022 −6.075, 2023 −233, 2024 −3.582). A soma de 2025, 619, difere da DFP (561) porque o 1T-3T25 foi reapresentado no ITR 2026.
- **Números (FCFF, R$ milhões):**

| 2022 | 2023 | 2024 | 2025 | 9M26 | 12 meses até 3T26 |
|---|---|---|---|---|---|
| −7.777 | −945 | −4.061 | −210 | −809 | −297 |

  - Desde 2025, só o 4T25 teve FCFF positivo.
- **Slide 13 (anual) alinhado:** a linha passou a "Caixa operacional ex-risco sacado", e o FCFF e o gráfico seguem a série trimestral. Mudam 2024 (−4.012 → −4.061), 2025 (−9 → −210), 1T26 (−543 → −465), 2T26 (−112 → −113), 3T26 (−92 → −231) e 9M26 (−747 → −809). O builder confere juros, capex e arrendamentos contra a série.
- `deck/build_americanas_deck_v12.py` reaproveita o v11.

## Precificação v13 (18/12/2026): modelo inteiro na lógica de saída

`modelos/build_americanas_pricing_v13.py`, a partir da v12.

- **Saída no secundário** (abas Model, linhas 34 a 41 e 52 a 55):
  - sai o comprador a CDI + 10%;
  - o fluxo adimplente restante passa a ser vendido como a dívida nova do default, a IPCA + taxa de saída (D40 = D58 = 30%);
  - usa a inflação implícita forward da ETTJ ANBIMA entre a saída e o vencimento (D54);
  - taxa nominal D41 = (1 + D54) × (1 + D40) − 1.
- **Caso de referência:** venda em jul/27, antes do default (D37, com D39 = 1).
  - Valor de saída: 87,1% do crédito (AMERE2) e 77,2% (AMERF2).
  - TIR com saída: 331% e 265%.
  - Preço-teto para 20% a.a.: 87% e 79% do PU PAR.
  - Nova célula H49: preço máximo para a TIR-alvo com essa saída.
- **Resumo reorganizado:**
  - primeiro, o retorno no default (TIR 13,2%, MOIC 1,32x, preço-teto 35,3%) e as premissas da saída no default;
  - depois, como referência, o adimplente, a saída no secundário e a TIR esperada.
- **Rótulos:** atualizados no bloco do default, nos retornos e na nota da sensibilidade de haircut.
- **Sem mudança:** as tabelas de dados da v12 e os números do default.

## Deck v13 (18/12/2026): linha do tempo e premissas da precificação

- **Base:** o v12 editado pelo usuário (`deck/VisionBrazil_Americanas_v12_usuario.pptx`, 24 slides, sem os slides de precificação e sensibilidade do template).
- **Builder:** `deck/build_americanas_deck_v13.py` insere, depois do slide 17 (Cenário de Saída | Taxa de Venda e Haircut), o slide 18 "Precificação | Linha do Tempo e Premissas", com:
  - linha do tempo: aquisição 03/12/26 → cupons de jan/27 e abr/27 → default em jul/27 → vencimento original da AMERE2 em jul/28 → reestruturação e venda em jul/29 → vencimento da dívida nova em jul/34;
  - fluxo por debênture no default (AMERE2: −43,12; +4,59; +4,12; +48,28), com MOIC de 1,32x e TIR de 13,2%;
  - tabela de premissas com caso base e sensibilidades.
- **Outros ajustes:** o título do slide 8 foi corrigido ("Fepois" → "Depois") e as páginas foram renumeradas.
- **Valores:** precificação v13.

## Precificação v14 e deck v14 (18/12/2026): TIR-alvo em IPCA + 20%

- **Pedido:** a TIR-alvo passa a ser real, IPCA + 20% a.a., em vez de 20% nominal.
- **Modelo** (`modelos/build_americanas_pricing_v14.py`):
  - D51 = TIR-alvo real (0,20);
  - D68 = inflação implícita da ETTJ ANBIMA até jul/29 (5,4% a.a.);
  - D69 = TIR-alvo nominal (26,5%), usada no XNPV dos preços máximos;
  - a tabela de dados Y88 passa a mostrar a TIR-alvo de IPCA + 15% a 30%;
  - o Resumo ganha a TIR no default deflacionada (IPCA + 7,4%).
- **Preço-teto no default** (venda a IPCA + 30%):

| Haircut | 0% | 10% | 20% | 30% |
|---|---|---|---|---|
| v13 (20% nominal) | 35,3% | 32,5% | 29,8% | 27,0% |
| v14 (IPCA + 20%) | 31,6% | 29,2% | 26,8% | 24,4% |

  - Na grade inteira, vai de 43,4% (venda a IPCA + 20%, sem haircut) a 19,2% (IPCA + 40%, haircut de 30%).
- **Deck v14** (`deck/build_americanas_deck_v14.py`, sobre o v13): atualiza os preços-teto e rótulos dos slides 16 a 19 e as fontes.
- **Email:** `email_resumo_operacao.md` atualizado, com proposta de preço até ~32% do PU PAR, ou de 24% a 27% com proteção contra haircut.

## Precificação v15 e deck v15 (21/12/2026): fluxo da dívida reestruturada e cenários I e II

- **Pedido:** refazer o modelo com uma seção do fluxo da nova dívida da reestruturação. Cenário base: comprar a x% (40%) e receber nos moldes reestruturados. Cenário II: sair a mercado em 2 a 3 anos a IPCA + 20%. Slides no formato exato da Oncoclínicas.
- **Modelo** (`modelos/build_americanas_pricing_v15.py`; abas Model, linhas 107 em diante):
  - **Premissas.** Crédito no default (D52), congelado até a reestruturação (jul/29). Dívida nova com face = crédito × (1 − haircut), 128% do CDI, 5 anos e juros capitalizados na carência (D116 = 60 meses, ou seja, bullet). A carência pode ser alterada para simular cupons.
  - **Fluxo trimestral** (dia 26 de jan, abr, jul e out, até out/36):
    - cupons da 22ª até o default;
    - CDI forward e índice de inflação implícita pela ETTJ ANBIMA;
    - saldo, juros, amortização e saldo do crédito.
  - **Cenário I:** carrega até o vencimento.
  - **Cenário II:** vende na data D126 a IPCA + D127. O valor presente do fluxo restante é calculado pela inflação implícita entre a saída e cada pagamento e pela taxa real, com dias úteis/252.
  - **Tabelas de dados** (linhas 141 em diante): TIR do cenário I por preço × haircut, nominal e em IPCA +. TIR nominal, TIR em IPCA + e PU de saída do cenário II por taxa de saída × data de saída (jul/28 a jul/30).
  - **Resumo:** cenários I e II no topo; a saída no default da v14 fica como referência.
- **Resultados a 40% do PU PAR** (iguais nas duas séries):

| Cenário | TIR nominal | TIR em IPCA + | MOIC |
|---|---|---|---|
| I: carrega até jul/34 | 28,5% | IPCA + 21,6% | 5,71x |
| II: venda em jul/29 a IPCA + 20% | 31,4% | IPCA + 24,6% | 1,87x |

  - **Cenário I:** a dívida nova da AMERF2 tem face de R$ 142,26 e paga R$ 310,76 em jul/34.
  - **Cenário II:** o valor de saída é R$ 94,27, ou 66,3% do saldo.
  - **Sensibilidade do cenário I:** TIR de 34,7% a 30% do PU PAR e de 24,1% a 50%. A 40% com haircut de 30%, 22,7%.
  - **Sensibilidade do cenário II:** venda a IPCA + 20% dá TIR de 34,5% em jul/28 e de 30,1% em jul/30.
  - **Checagem de consistência:** a IPCA + 30% em jul/29, o cenário II dá 13,3%, em linha com os 13,2% da saída no default da v14.
- **Deck v15** (`deck/build_americanas_deck_v15.py`):
  - Copia os slides 19 e 20 da Oncoclínicas v6 (`referencias/privado/templates`, fora do git), com o mesmo layout, gráfico e tabelas.
  - Os dois slides novos entram como 20 e 21, depois de "Preço de entrada". A numeração das páginas foi refeita.
  - Slide 20: gráfico de bolhas com a TIR por preço de 10% a 100%; as bolhas até o caso base mostram também a TIR em IPCA +, e o caso base fica em destaque.
  - Slide 21: as duas sensibilidades da Oncoclínicas, com o caso base (jul/29, IPCA + 20%) na mesma posição destacada.
  - Os rótulos do gráfico são texto fixo, e o gráfico tem planilha embutida.

## Deck v16 (21/12/2026): sem os slides da lógica anterior

- **Removidos** (eram os slides 16 a 19 do v15), todos baseados na venda da dívida nova a IPCA + 30% na reestruturação:
  - "Cenário de Saída | Reestruturação da Dívida";
  - "Cenário de Saída | Taxa de Venda e Haircut";
  - "Precificação | Linha do Tempo e Premissas";
  - "Preço de entrada | TIR no default".
- **Precificação no deck:** fica só nos slides 16 e 17, "Aquisição de Debêntures | Cenário I" e "Cenário II".
- **Outros ajustes:**
  - páginas renumeradas (23 slides);
  - premissas a validar do slide de metodologia atualizadas para a lógica nova.
- **Builder:** `deck/build_americanas_deck_v16.py`.

## Precificação v16 (21/12/2026): só a modelagem da dívida reestruturada

- **Pedido:** deixar no modelo somente a modelagem nova, com os Cenários I e II.
- **Builder:** `modelos/build_americanas_pricing_v16.py`, a partir da v15.
- **Abas Model:**

| Linhas | Conteúdo |
|---|---|
| 1 a 31 | Termos da 22ª e timeline mensal (cupons até o default e crédito); cash sweep |
| 33 a 38 | Aquisição |
| 45 a 74 | Premissas do default e da dívida nova (agora inputs próprios: D46 default, D47 meses até a reestruturação, D50 haircut, D52 % do CDI, D53 prazo, D55 carência); Cenário I (D60 a D62); Cenário II (D65 saída, D66 taxa, D69 a D74 resultados) |
| 45 a 70, colunas G a AV | Fluxo trimestral |
| 77 a 138 | Tabelas de dados |
| 142 a 166 | Eventos SND/B3; o VNU (D22) aponta para esse bloco |

- **O que saiu:**
  - cenário adimplente;
  - saída no secundário antes do default;
  - venda da dívida nova a IPCA + 30% na reestruturação;
  - retorno esperado;
  - tabelas de dados antigas;
  - abas Recovery RJ (a memória está em `memoria_recovery_RJ_2023.xlsx`), Hist BCB, TR e Suporte.
- **Resumo:** termos, eventos, aquisição, default e dívida nova, Cenário I e Cenário II.
- **Conferência:** resultados e tabelas idênticos aos da v15. O recálculo não mostra nenhum erro de fórmula; os erros antigos de G59 saíram junto com o bloco removido.

## Modelo v4: three-statement model até 2034E (gerencial pré-IFRS 16)

- **Arquivo:** `modelos/Vision_Brazil_-_Americanas_modelo_v4.xlsx`, gerado por `modelos/build_americanas_modelo_v4.py` a partir do v3.
- **Estrutura:** DRE, balanço e DFC projetados em 4T26E, 2026E (9M26 + 4T26E) e 2027E-2034E (colunas W:Y novas, com as premissas de 2031E).
  - Nova seção 4 (linhas 258-362):
    - datas e CDI do período;
    - capital de giro em dias de 2025A: clientes 43,5; estoques 75,2; fornecedores 110,5; risco sacado 12,5;
    - imobilizado e intangível: capex de 1,5% da receita (30% intangível), D&A de 22% a.a. do saldo inicial (implícito no 9M26);
    - arrendamentos;
    - cronograma da dívida por série: AMERE2 R$ 1.363 mm bullet jul/28; AMERF2 R$ 689 mm jul/29; AMERG2 por diferença, PTAX + 8,35% com câmbio pelo diferencial de inflação; empréstimos rolados; refinanciamento de 0% do vencimento como input;
    - EBITDA gerencial, FCFF e indicadores.
  - Demais contas do balanço constantes em 3T26. Prejuízos acumulados = saldo anterior + lucro. Caixa = resultado da DFC, sem revolver; o caixa negativo custa CDI × 128%.
- **Pré-IFRS 16:**
  - aluguel no SG&A: 4T26E = pagamentos do 3T26 (R$ 200 mm), corrigido pelo IPCA;
  - sem depreciação do direito de uso e sem encargos de arrendamento;
  - direito de uso e passivo de arrendamento constantes.
- **Check do balanço:** zero em todos os períodos projetados. Sem erros no recálculo.
- **Leitura com as premissas operacionais do v3:**
  - EBITDA gerencial de −R$ 497 mm em 2027E, que só fica positivo em 2034E;
  - caixa de −R$ 748 mm já em 2027E e de −R$ 3,1 bi em 2028E, após o bullet da AMERE2;
  - a companhia não paga a AMERE2 sem refinanciamento ou novo aporte, o que é coerente com o cenário de default em jul/27 da precificação.
  - As margens do v3 foram calibradas no EBITDA IFRS 16 e precisam de revisão na visão gerencial.
- **Recalibração das margens (pré-IFRS 16):**
  - margem bruta de 26,5% em 2027E e 27,0% a partir de 2028E, no nível de 2025A (27,0%) e do 9M26 (26,8%). O usuário vetou 30%: a companhia nunca sustentou esse nível; o 32,1% de 2024A no histórico é pontual;
  - pessoal com crescimento real de −3% em 2027E e −2% em 2028E;
  - despesas comerciais de 8,2% para 7,5% da receita em 2029E (nível do 2T26).
  - **EBITDA gerencial e caixa:**
    - EBITDA gerencial de −R$ 348 mm em 2027E; positivo só em 2030E (R$ 53 mm); R$ 489 mm (2,2%) em 2034E.
    - Prejuízo em todos os anos. Caixa de −R$ 7,5 bi em 2034E.
    - FCFF positivo só a partir de 2032E. DL/EBITDA de 15x em 2034E.
    - Sem margem bruta maior, a geração de caixa não paga a dívida no horizonte.
- **Versão final do v4 = revisão do usuário (22/12/2026), commitada como `modelos/Vision_Brazil_-_Americanas_modelo_v4.xlsx`.** O builder agora grava em `_v4_gerado.xlsx` e não sobrescreve essa versão. As próximas versões partem do xlsx revisado.
  - Linha 6 removida: as linhas abaixo dela subiram uma; a seção 4 começa na linha 257.
  - **Ajustes do usuário:**
    - IPCA de 4,5% a.a. em todos os anos;
    - crescimento real do O2O de 5% (era 10%);
    - margem bruta de 27,0% no 4T26E, 28,0% em 2027E e 27,0% a partir de 2028E;
    - outras despesas com −50% real em 2027E;
    - outras despesas financeiras de 1,0% da receita a partir de 2027E;
    - estoques em 70 dias e fornecedores em 120 dias.
  - **Resultado:**
    - EBITDA gerencial de R$ 70 mm (0,5%) em 2027E e R$ 701 mm (3,1%) em 2034E;
    - lucro positivo a partir de 2030E;
    - FCFF positivo desde 2027E;
    - caixa mínimo de −R$ 1,7 bi em 2029E e −R$ 0,4 bi em 2034E;
    - DL/EBITDA de 0,4x em 2034E;
    - check do balanço zerado.
