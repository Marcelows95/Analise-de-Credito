# 06 — O que cada caso de referência ensina

## Oncoclínicas (RE, nov/26): **modelo-base de precificação**
- **Situação:** RE protocolada em 13/07/26, processamento em 04/08/26, plano atualizado em 29/10/26, quórum em 30/10/26; homologação estimada em ~fev/27.
  Créditos abrangidos de R$ 5,70 bi (CRIs R$ 1,68 bi; debêntures R$ 1,49 bi; bancos R$ 0,17 bi; outros R$ 2,36 bi).
- **Causa-raiz:** choques de contraparte (Unimed/FERJ, Banco Master: ~R$ 1,30 bi de provisões e perdas) sobre um balanço já alavancado (DL/EBITDA 14,7x em 2024).
- **Opções:** A (debêntures: Série A com 70% do crédito, IPCA + 7,75% e capitalização; Série B com 30%, 2037–40, com pagamento alternativo em ações),
  B (quotas de NewCo com ativos estressados + debênture conversível), C (20% em debênture bullet em 15 anos, com quitação do restante), D (100% em debênture IPCA + 3% com amortização em 2037–40).
- **Lições:** (1) precificar **cada opção** em aba própria; (2) separar **hold** × **venda no secundário** e reportar o PU de saída implícito;
  (3) comparar **premissas próprias × companhia** (o EBITDA próprio fica 12% a 100% abaixo); (4) o equity pode valer ~zero (equity value R$ 68 mi pelo DCF)
  enquanto a dívida ainda tem valor, porque o credor está acima do acionista; (5) fatores societários (OPA/poison pill) podem criar opcionalidade.

## Alliança (RE, nov/26): **modelo-base de capacidade de pagamento**
- **Situação:** RE em 05/08/26, adesão de 56,0% na lista retificada; créditos sujeitos de R$ 1.153,2 mi. Opções: A (conversão a R$ 1,00/ação),
  **B padrão** (remissão de 70%; 30% em 11 parcelas anuais a TR + 2%), C (até R$ 15 mil à vista), parceiros estratégicos.
- **Causa-raiz:** operacional e financeira (expansão com dívida, glosas, verticalização das operadoras) + gatilho de **mudança de controle** (vencimento antecipado Siemens).
- **Lições:** (1) **o plano pode não fechar**: o FCFF de 2027–31E soma R$ −9,8 mi, a cobertura < 1x até 2030 e é preciso EV de R$ 563 mi (2,9x o atual) só para zerar o equity.
  É o caso típico de "RJ 2" e o recovery deve ser ancorado no estresse; (2) dívida **fora do plano** (debêntures Cura, dívida residual) consome o caixa antes do credor do plano;
  (3) caixa livre ≠ caixa total (R$ 17,1 mi livres de R$ 116,7 mi); (4) VT/EV > 100% é sinal de alerta.

## Raízen (RE, nov/26): **caso-base do projeto** e modelo-base de SOTP do recovery
Análise completa em `cases/raizen/00_plano_do_caso.md`. A seguir, a leitura da carta da Polo Capital.
- **Situação:** RE homologada em 30/07/26, adesão de 81,6% sobre R$ 65,7 bi; closing previsto até 31/03/27; cisão em Raízen S.A. (Distribuição) e Raízen Energia (açúcar e etanol), sem garantia cruzada.
- **Troca:** por R$ 1,00 de face → R$ 0,374 dívida nova da Distribuição + R$ 0,176 dívida nova da Energia + R$ 0,45 em ações (units Raízen S.A. + ações Energia).
  Credores ficam com 81,8% da Raízen S.A.; Shell/Aguassanta aportam até R$ 4,0 bi.
- **Precificação da Polo (recovery 75% contra compra a ~50% do par):**
  | Componente | Método | Recovery |
  |---|---|---|
  | Dívida nova Distribuição | spread de pares + prêmio (CDI + 2% contra CDI + 0,7% de Vibra/Ultrapar) | 43,0% |
  | Equity Raízen S.A. (81,8%) | margem normalizada R$ 210/m³ → EBITDA R$ 6,4 bi × 6,0x − DL | 23,7% |
  | Dívida nova Energia | yield distressed LatAm de 39% → 47% do par | 8,3% |
  | Equity Energia | conservador: zero | 0,0% |
- **Lições:** (1) quando o plano entrega **vários instrumentos**, precifique cada um com taxa e método próprios e some; (2) **normalizar margem de pico**;
  (3) sensibilidade margem × múltiplo; (4) explicitar as **opcionalidades** (upside risks) sem colocá-las no caso-base; (5) eventos (transação tributária, pré-pagamento) reprecificam a tese.

## Americanas (RJ, 2023–26): **próximo caso (backtest)**
Ver `cases/americanas/00_plano_do_caso.md`. Por ter desfecho conhecido, permite **backtest** do roteiro em cada data de decisão.

### Lições adicionais tiradas da Raízen (análise Vision)
1. **Ler o plano, não só a carta:** a face dos títulos novos acumula juros desde o pedido; isso explica a dívida da Distribuição valer 43% com alocação de 37,4%.
2. **PIK destrói valor quando o mercado exige yield alto:** com PIK, a RESA vale ~37% da face a 39% a.a. (sem PIK, ~46%).
3. **O denominador é o crédito na data do pedido** (Anexo D), não o PU PAR atual da ANBIMA. Quando o pacote é igual para todos, compra-se o papel mais barato por R$ de crédito.
4. **Opção padrão punitiva** (B: 20% em 2047) torna a eleição dentro do prazo um risco operacional crítico.
5. **Opção de caixa com teto** (C: 75%, até R$ 9.750) pode ser arbitragem para lotes pequenos.
6. **Caixa na segregação:** quem financia pagamentos pré-cisão (ex.: pré-pagamento da RESA) move valor entre os instrumentos do mesmo credor.
