# 01 — Arcabouço teórico: análise de crédito distressed (público)

> Base conceitual que sustenta cada etapa do roteiro (`02_roteiro_analise.md`).
> Escopo: compra, no mercado secundário, de títulos de dívida de companhias abertas brasileiras
> em estresse (CRIs, CRAs, debêntures), em RJ, RE ou próximas disso.

---

## 1. O que é "distressed" e qual é o jogo

**Definição operacional (Altman):** título que negocia com yield ≥ 1.000 bps acima do título soberano de prazo
equivalente, ou, na prática brasileira, com PU < ~70–80% do PU par, ou cujo emissor está em RJ/RE ou em
renegociação (waiver, standstill, vencimento antecipado declarado).

**Pergunta central de todo o processo:**

> *Quanto vale, em valor presente, o que eu vou receber por R$ 1,00 de crédito, em cada cenário,
> e qual a probabilidade de cada cenário? Isso é maior do que o preço que estou pagando, com margem de segurança?*

Três estratégias clássicas (Moyer, *Distressed Debt Analysis*; Whitman & Diz, *Distress Investing*):

| Estratégia | Horizonte | Fonte de retorno | Exemplo nos nossos casos |
|---|---|---|---|
| **Trading / passiva** | meses | re-rating do preço com catalisadores (homologação, venda de ativo, resultado) | Oncoclínicas, cenário II: compra a 15% PU e venda após o plano |
| **Hold to recovery** | 2–10 anos | fluxos do plano descontados ao preço de compra | Oncoclínicas, cenário I: Opção A até o vencimento |
| **Ativa / fulcrum** | 1–3 anos | conversão em equity, governança, controle | Raízen: credores ficam com 81,8% da Raízen S.A. |

Nosso foco inicial são as duas primeiras. A terceira entra quando o papel-alvo for o **fulcrum security**
(seção 5.3).

---

## 2. Abordagem top-down: os cinco níveis

O roteiro desce do macro ao instrumento. Cada nível responde uma pergunta e filtra o seguinte.

```
1. Macro & setor ........ o setor sobrevive e gera caixa no ciclo? (múltiplos, margens normais)
2. Companhia ............ a crise é operacional, financeira, de evento ou fraude? O negócio tem valor como going concern?
3. Capacidade de pagamento  o FCFF normalizado serve a dívida pós-plano? Quanto de dívida é sustentável?
4. Estrutura & processo . quem recebe o quê (waterfall), quem decide (quórum), quando (cronograma), com que risco jurídico?
5. Instrumento .......... quanto vale o MEU papel (recovery + fluxos do plano) e qual a TIR ao preço de hoje?
```

### 2.1 Setor (nível 1)
- **Estrutura e ciclo:** Porter (5 forças), posição no ciclo, sensibilidade a juros, câmbio e commodities.
  Ex.: na Raízen, a margem/m³ da distribuição está no topo do ciclo (R$ 473–493/m³ contra média de R$ 143/m³ em 2019–25),
  e a Polo **normaliza para R$ 210/m³**. A regra é não extrapolar pico de ciclo.
- **Recovery depende do setor:** a literatura empírica (Acharya, Bharath & Srinivasan, 2007) mostra que **condições do setor
  no momento do default** são determinante robusto do recovery. Quando o setor inteiro está em estresse, os ativos saem com desconto (fire sale, Shleifer & Vishny, 1992).
- **Comparáveis:** múltiplos EV/EBITDA, alavancagem e margens dos pares (como nos slides de concorrentes de Oncoclínicas e Alliança).
  Eles balizam o múltiplo de saída e o "EBITDA sustentável".
- **Regulação e contrapartes:** ANS/glosas (saúde), ANP/informalidade (combustíveis), concentração de clientes ou pagadores
  (Unimed/FERJ na Oncoclínicas).

### 2.2 Companhia e causa-raiz da crise (nível 2)
Classificar a crise define quanto do valor operacional sobrevive:

| Tipo de crise | Característica | Recovery típico | Casos |
|---|---|---|---|
| **Financeira** (negócio bom, balanço ruim) | EBITDA positivo, alavancagem excessiva, juros altos | **alto**: a reestruturação só troca dívida por equity ou prazo | Raízen Distribuição |
| **Choque de evento / contraparte** | perda pontual de caixa ou ativos | médio-alto, se o core estiver preservado | Oncoclínicas (Master, Unimed/FERJ) |
| **Operacional** | perda de competitividade, margem estrutural menor | baixo-médio: precisa de turnaround | Alliança (verticalização das operadoras), Raízen Energia |
| **Fraude / governança** | números não confiáveis, passivos ocultos | muito incerto: o primeiro trabalho é refazer o balanço | Americanas (risco sacado, "inconsistências contábeis") |

### 2.3 Capacidade de pagamento (nível 3)
- **FCFF normalizado** = EBITDA ajustado − IR sobre EBIT − capex de manutenção − arrendamentos (IFRS 16) ± capital de giro.
- **Dívida sustentável** = FCFF normalizado / (custo da dívida nova − g) ou, por múltiplo, alavancagem-alvo × EBITDA (ex.: 3,0x).
  O excesso de dívida sobre a dívida sustentável é o que **precisa** sofrer haircut ou virar equity.
- **Cobertura do serviço do plano** ano a ano (FCFF / serviço), como na aba "Capacidade de pagamento" do modelo Alliança.
  Anos com cobertura < 1,0x indicam necessidade de novo dinheiro, venda de ativos ou novo default.
- **Runway de liquidez**: caixa livre (sem o vinculado), consumo mensal e meses até zerar (aba "Liquidez 2026-27" da Alliança).

### 2.4 Estrutura de capital e processo (nível 4): ver seções 4 e 5.

### 2.5 Instrumento (nível 5): ver seção 6.

---

## 3. Modelos de previsão de default e de leitura do mercado

Servem como **diagnóstico** e **checagem cruzada**, nunca como substitutos da análise fundamental.

### 3.1 Altman Z''-Score (versão para mercados emergentes / não industriais)
```
Z'' = 3,25 + 6,56·X1 + 3,26·X2 + 6,72·X3 + 1,05·X4
X1 = capital de giro / ativo total        X2 = lucros retidos / ativo total
X3 = EBIT / ativo total                   X4 = PL contábil / passivo total
Zonas: > 2,6 seguro | 1,1–2,6 cinzenta | < 1,1 distress
```
O EM Score (Altman, 1995/2005) mapeia Z'' para um rating equivalente e ajusta por exposição cambial,
posição no setor e risco soberano. Use para triagem e para a série histórica (em que ano a companhia "entrou" em distress).

### 3.2 Modelo estrutural (Merton / KMV): distância ao default
Para companhias **abertas** temos valor de mercado e volatilidade da ação:
```
DD = [ ln(V/D) + (μ − σ²/2)·T ] / (σ·√T)      PD ≈ N(−DD)
V, σ = valor e volatilidade dos ativos (resolvidos a partir de market cap e vol. da ação); D = dívida de curto + ½ longo prazo
```
Útil para acompanhar a deterioração antes do pedido e para comparar com o preço dos títulos.

### 3.3 Probabilidade de default e recovery implícitos no preço
"Triângulo de crédito": `spread ≈ PD × (1 − R)`. Dado o preço do título, extraímos o par (PD, R) que o mercado precifica.
Para um título que já deu default, o **preço é o recovery esperado pelo mercado descontado**, e nosso trabalho é provar que ele está errado.

### 3.4 Outros
- Ohlson O-score (logit), Moody's RiskCalc e indicadores de liquidez e cobertura (EBITDA/juros, DL/EBITDA, liquidez corrente),
  como na tabela de indicadores dos decks.
- **Sinais qualitativos:** troca de auditor ou CFO, ressalvas, atraso de ITR/DFP, crescimento de risco sacado/forfait,
  aumento de "outras obrigações", partes relacionadas (Alliança: R$ 532,6 mi em 2025), mudança de controle com cláusula de vencimento antecipado (Siemens/Alliança).

---

## 4. Arcabouço jurídico brasileiro (Lei 11.101/2005, reformada pela Lei 14.112/2020)

> A análise jurídica final é sempre validada por advogado (OAB) com acesso aos autos. Aqui está o mínimo que o analista precisa dominar.

### 4.1 Instrumentos de reestruturação
| | **Recuperação Extrajudicial (RE)**, arts. 161–167 | **Recuperação Judicial (RJ)**, arts. 47–72 | **Falência**, arts. 75–160 |
|---|---|---|---|
| Quem vota | só as classes/espécies abrangidas pelo plano | AGC por classe | — |
| Quórum | **> metade** dos créditos de cada espécie abrangida (art. 163, pós-reforma); pode protocolar com 1/3 e completar em 90 dias | classes II e III: maioria do valor **e** de cabeça entre presentes; I e IV: por cabeça (art. 45) | — |
| Prazo típico | 3–8 meses até a homologação | 1–2 anos até a homologação, mais supervisão (art. 61) | anos; recovery historicamente baixo |
| Arrasto | vincula os dissidentes da espécie abrangida | vincula todos os sujeitos; **cram down** possível (art. 58 §1º) | ordem legal (art. 83) |
| Exemplos | Oncoclínicas, Alliança, Raízen | Americanas | — |

### 4.2 Pontos que movem o recovery
- **Créditos sujeitos × não sujeitos:** a propriedade fiduciária (alienação ou cessão fiduciária) fica **fora** da RJ
  (art. 49 §3º; jurisprudência majoritária do STJ, condicionada a **registro** válido). ACC/ACE (art. 86) e créditos
  tributários (equacionados por transação, como na Raízen: R$ 22,4 bi encerrados por cerca de 15% em caixa) também ficam fora.
  Garantia fiduciária bem constituída transforma um crédito quirografário em um crédito que **não sofre haircut**.
- **Classes (art. 41):** I trabalhista; II garantia real (até o valor do bem); III quirografário; IV ME/EPP.
  Debêntures quirografárias e o lastro de CRI/CRA sem garantia real caem na **classe III**.
- **DIP financing (arts. 69-A a 69-F):** extraconcursal e com prioridade. Dilui o recovery de quem não participa e é
  oportunidade para quem pode aportar.
- **Plano alternativo dos credores (art. 56 §4º–6º):** pós-reforma, credores podem propor plano se o do devedor for rejeitado.
- **Consolidação substancial (art. 69-J):** mistura patrimônios do grupo. Afeta credores de SPEs ou subsidiárias com balanço melhor.
- **Stay period:** 180 dias prorrogáveis uma vez (art. 6º §4º).
- **Ordem na falência (art. 83/84):** extraconcursais → trabalhistas (até 150 SM) → garantia real (até o valor do bem) →
  tributários → quirografários → multas → subordinados. Isso define o **cenário de estresse** do recovery.
- **Ausência de APR rígida na prática:** como em Chapter 11, há desvios da *absolute priority rule* (Franks & Torous, 1989;
  Weiss, 1990; Eberhart, Moore & Roenfeldt, 1990). Acionistas e credores menores costumam reter valor para viabilizar o acordo.
  Ex.: na Raízen, os acionistas atuais ficam com 7,2%.

### 4.3 Especificidades de CRI, CRA e debêntures
| Tema | Debênture | CRI / CRA |
|---|---|---|
| Crédito na RJ/RE | o próprio título | o **lastro** (debênture, CCB, CPR-F, NC) contra a devedora; o titular do certificado tem direito sobre o **patrimônio separado** (Lei 14.430/2022) |
| Quem vota no plano | agente fiduciário, conforme deliberação da assembleia de debenturistas (Lei 6.404, arts. 68 e 71) | securitizadora, conforme deliberação da assembleia de titulares |
| Garantias típicas | fiança, cessão fiduciária de recebíveis, AF de ações ou imóveis | AF de imóveis (CRI), cessão fiduciária de recebíveis, aval, fundo de reserva, coobrigação |
| Pontos de atenção | vencimento antecipado automático × não automático; cross default; subordinação | fundo de reserva e despesas no PS (consomem recovery); multisséries com subordinação; risco do cedente × devedor; aditamentos para refletir o plano |

**Checklist de documentos do instrumento:** escritura ou termo de securitização e aditamentos, contratos de garantia
(com registro), atas de assembleias, relatórios anuais do agente fiduciário, PU e fluxo na ANBIMA/B3.

---

## 5. Valuation em distress e recovery

### 5.1 Métodos de valor da firma
1. **Going concern: DCF (FCFF / WACC)**, como nos modelos de Oncoclínicas e Alliança. Em distress:
   - o WACC sobe (beta realavancado, Kd de mercado e não contratual); use **WACC × g em grade** (Alliança: 13,2–17,2% × 3–7%);
   - cheque **valor terminal / EV**. Se for > 100% (Alliança: 118%), o valor depende inteiramente da perpetuidade, o que é sinal de alerta;
   - **dois casos de projeção:** caso da companhia (plano/laudo, art. 53) × caso próprio (premissas Vision), como nos decks.
     Gilson, Hotchkiss & Ruback (2000) mostram que projeções de planos de reorganização são **enviesadas** pelos incentivos de quem as produz.
2. **Múltiplos de saída:** EV = EBITDA normalizado de emergência × múltiplo de pares com desconto
   (Raízen: 6,0x, similar a Vibra). É a abordagem de recovery das agências: default simulado, EBITDA de emergência × múltiplo.
3. **Liquidação (piso):** NOLV por classe de ativo (caixa 100%, recebíveis 50–85%, estoques 30–60%, imobilizado com laudo,
   intangível ~0) − custos de falência. É a âncora do cenário "plano falha".
4. **SOTP (soma das partes):** quando o plano **separa** negócios ou cria veículos (NewCo de ativos estressados na Opção B
   da Oncoclínicas, cisão Raízen S.A. × Raízen Energia). Cada pedaço é avaliado com seu próprio método e taxa, e o recovery do
   credor é a soma do que ele recebe de cada pedaço (ver 5.4).
5. **Damodaran: ajuste por probabilidade de distress:**
   `Valor = V_going concern × (1 − p_distress) + V_liquidação × p_distress`.

### 5.2 Waterfall
Distribuir o valor da firma (líquido de custos, DIP e extraconcursais) pela prioridade das classes:
```
Valor distribuível
 − extraconcursais (DIP, fiduciários até o valor da garantia, despesas)
 − trabalhistas / garantia real (até o bem)
 = valor para quirografários  →  recovery_III = min(1, valor / créditos classe III)
 − ...  →  resíduo para equity
```
Rodar a cascata **por entidade jurídica** quando não houver consolidação substancial.

### 5.3 Fulcrum security
É a classe em que o valor "acaba", parcialmente paga e tipicamente convertida em equity. Se nosso papel é o fulcrum,
o upside está no **equity pós-plano** e na governança, como na Raízen, em que os credores indicam 4 de 7 conselheiros.
Teste o fulcrum com sensibilidade de valuation (± múltiplo, ± EBITDA).

### 5.4 Recovery: definições e fórmulas
- **Recovery de mercado:** preço ~30 dias após o default (convenção Moody's).
- **Recovery final (ultimate):** VP do que o credor efetivamente recebe na emergência ou na liquidação.
- **Recovery sob o plano, opção k:**
  ```
  R_k = [ Σ_t CF_k,t / (1 + r_k)^t  +  N_ações_k × P_ação_pós  +  outros ativos_k ] / Crédito (face)
  ```
  em que `r_k` é a taxa de desconto **adequada ao risco do novo instrumento** (Polo: dívida nova da distribuição a CDI+2%,
  dívida da Energia a 39% a.a. de yield, equity da Energia = 0).
- **SOTP do recovery (Raízen, Polo):** 43,0% (dívida Distribuição) + 23,7% (equity Distribuição) + 8,3% (dívida Energia a 47% do par) + 0% (equity Energia) = **75,0%**, contra compra a ~50% do par.
- **Recovery esperado ponderado por cenários:**
  ```
  E[R] = p_homologação × R_plano(opção ótima) + p_falha × R_estresse(falência ou novo plano)
  ```
- **Evidência empírica:** recovery de títulos *senior unsecured* nos EUA historicamente na faixa de 35–45% do face (estudos Moody's e S&P);
  trocas de dívida (*distressed exchanges*) recuperam mais que falências (S&P: 77% × 59% em média descontada). Recovery e PD são
  **negativamente correlacionados** ao longo do ciclo (Altman, Brady, Resti & Sironi, 2005). No Brasil, os dados são escassos:
  falências em SP recuperam em média ~6% da dívida (Observatório da Insolvência, ABJ/PUC-SP); processos de recuperação ~25% em média,
  com duração de ~4 anos (estudo UFMG); deságio médio de ~47% para credores com garantia real em planos de RJ (ABJ). Esses números
  servem de **prior** para o cenário de estresse, e o caso específico sempre prevalece.

---

## 6. Precificação do instrumento

### 6.1 Princípio
```
Preço justo (% PU par) = Σ_cenários p_s × Σ_t CF_s,t / (1 + y_s)^t
TIR ao preço de mercado: resolve  P_mercado = Σ_t E[CF_t] / (1 + TIR)^t
```
- Os **fluxos** vêm das condições do plano (opção a opção) ou da cascata de estresse.
- A **taxa** reflete o risco do instrumento **pós-reestruturação**: spread de pares saudáveis + prêmio de "saída de reestruturação"
  para dívida money-good; 25–40% a.a. para dívida que continua distressed (patamar LatAm citado pela Polo).
- Indexadores: projetar CDI, IPCA e TR por curva (abas Macro/SELIC/IPCA/TR dos modelos) e reportar a TIR em **IPCA+**, **CDI+** e nominal.

### 6.2 As duas lentes de retorno (modelo de precificação Oncoclínicas)
1. **Hold to maturity:** compra a X% PU, recebe os fluxos da opção eleita até o fim. Resultados: TIR, spread sobre IPCA/CDI, MOIC, duration.
2. **Venda no secundário:** compra a X% PU e vende na data T ao preço que dá ao **comprador** uma TIR de Y% (IPCA+).
   Resultados: TIR do fundo e **PU de saída implícito**. Grades: (yield do comprador × data de saída) e (preço de compra × data de saída).
   O caso de referência (Oncoclínicas, Opção A, compra a 15% PU, saída jan/30, comprador a IPCA+40%) dá **TIR de 51,8% a.a.**
   com PU de saída implícito de ~33,8%.

### 6.3 Eleição de opção
Para cada opção do plano (A/B/C/D…), calcule o VP à taxa-alvo, a TIR ao preço de compra, a duration, a liquidez do novo
instrumento e a exposição a equity. Considere a **opção padrão** (quem não elege cai nela; na Alliança, a Opção B), limites e rateios
(leilões reversos com teto de recursos) e condições suspensivas (Oncoclínicas: 150 dias). A recomendação é a opção que maximiza o
**retorno ajustado a risco** dado o mandato do fundo (prazo, liquidez, se pode ou não carregar ações).

### 6.4 Preço máximo de compra
```
P_max = Σ_s p_s × VP(fluxos_s @ hurdle)
```
O hurdle é parâmetro do comitê (ex.: IPCA+25% para distressed com processo homologado; mais alto antes da homologação).
**Margem de segurança** = P_max / P_mercado − 1. Ela também deve ser positiva no cenário de estresse.

### 6.5 Riscos específicos de precificação
Liquidez do secundário (volumes baixos; PU ANBIMA indicativo ≠ preço executável), assimetria de informação, risco jurídico
(impugnações, recursos, cram down), atraso de calendário (cada ano de atraso derruba a TIR), diluição por DIP ou novo dinheiro,
tributação do ganho de deságio, marcação a mercado no fundo e risco de contraparte do agente fiduciário/securitizadora.

---

## 7. Bibliografia de base

**Livros**
- Moyer, S. — *Distressed Debt Analysis: Strategies for Speculative Investors* (J. Ross, 2005). Roteiro prático: valuation, waterfall, plano, trading.
- Altman, E., Hotchkiss, E. & Wang, W. — *Corporate Financial Distress, Restructuring, and Bankruptcy* (4ª ed., Wiley, 2019).
- Whitman, M. & Diz, F. — *Distress Investing: Principles and Technique* (Wiley, 2009).
- Gilson, S. — *Creating Value Through Corporate Restructuring* (2ª ed., Wiley, 2010). Casos.
- Damodaran, A. — *The Dark Side of Valuation* (cap. sobre empresas em distress) e *Investment Valuation*.
- Rosenberg, H. — *The Vulture Investors* (Wiley, 2000).
- Moody's / S&P / Fitch — metodologias de recovery rating e estudos anuais de default e recovery.

**Artigos**
- Altman (1968), *Financial Ratios, Discriminant Analysis and the Prediction of Corporate Bankruptcy*, JF. Altman, Hartzell & Peck (1995), *Emerging Markets Corporate Bonds: A Scoring System* (Z''/EM Score).
- Merton (1974), *On the Pricing of Corporate Debt*, JF; Crosbie & Bohn (KMV), *Modeling Default Risk*.
- Altman, Brady, Resti & Sironi (2005), *The Link between Default and Recovery Rates*, J. Business.
- Acharya, Bharath & Srinivasan (2007), *Does Industry-wide Distress Affect Defaulted Firms? Evidence from Creditor Recoveries*, JFE.
- Gilson, Hotchkiss & Ruback (2000), *Valuation of Bankrupt Firms*, RFS.
- Franks & Torous (1989); Weiss (1990); Eberhart, Moore & Roenfeldt (1990): desvios da regra de prioridade absoluta.
- Shleifer & Vishny (1992), *Liquidation Values and Debt Capacity*, JF.
- Hotchkiss (1995), *Postbankruptcy Performance and Management Turnover*, JF: empresas que saem de reorganização tendem a performar abaixo dos pares, o que pesa contra projeções otimistas.

**Brasil**
- Lei 11.101/2005, com alterações da Lei 14.112/2020; Lei 14.430/2022 (securitização); Lei 6.404/1976 (debêntures, arts. 52–74); Res. CVM 60 (securitizadoras) e 17 (agente fiduciário).
- Observatório da Insolvência, ABJ / NEPI PUC-SP: relatórios de RJ e de falências em SP.
- Literatura sobre cessão fiduciária de recebíveis na RJ (art. 49 §3º) e jurisprudência do STJ.
- Cartas de gestoras (ex.: Polo Capital, *Raízen: o valor do outro lado da RE*, nov/26) como referência de prática de mercado.

> Nota de fontes: os números empíricos brasileiros acima vieram de buscas
> (Conjur/ABJ, Migalhas/ABJ, repositório UFMG) e devem ser conferidos nos relatórios originais antes de entrar em material externo.
