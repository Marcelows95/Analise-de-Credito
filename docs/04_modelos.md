# 04 — Modelos

Os modelos usam como base os arquivos de referência (Oncoclínicas v4, Alliança v7 e a precificação "Aquisição CRI Itaú Proposta 2 v5", que é o modelo de
precificação usado na Oncoclínicas). Convenção de cores herdada da capa do modelo de precificação: **azul** = input fixo, **preto** = fórmula,
**verde** = link para outra aba, **vermelho** = link para outro arquivo. Valores em R$ milhões, salvo nos modelos de precificação (R$ e % PU).

Um caso tem **dois arquivos Excel**: (1) modelo financeiro da companhia e (2) modelo de precificação do papel.

---

## M1 — Modelo financeiro da companhia (`<Empresa>_financial_model_vX.xlsx`)

| Aba | Conteúdo | Origem no exemplo | Etapa |
|---|---|---|---|
| `Fin model` | Premissas operacionais (volume × ticket, deduções, custos por unidade, SG&A real), capital de giro em dias, PCE/glosas, imobilizado, **dívida "sem RE" × "com RE"** (haircut, novo cronograma por opção), PL; DRE, BP e DFC projetados; FCFF; indicadores; *balance check* | Oncoclínicas e Alliança | E4, E7 |
| `DCF` | FCFF → VP; perpetuidade (Gordon); EV → equity; grade WACC × g; **ponte EV → equity com as obrigações do plano**; "EV necessário para equity zero"; memo VT/EV | Alliança (versão mais completa) | E8 |
| `WACC` | Ke = Rf (T-Bond 20a) + β realavancado × ERP + risco-país, convertido para BRL por diferencial de inflação; Kd de mercado por instrumento; estrutura-alvo | Oncoclínicas | E8 |
| `Capacidade de pagamento` | FCFF × serviço das obrigações do plano (por opção) e da dívida fora do plano; coberturas; liquidez acumulada com custo do déficit a CDI; VP do serviço × EV; recursos novos necessários | Alliança | E7 |
| `Liquidez CP` | Runway mensal de 12–18 meses: caixa livre × vinculado, fluxo juntado aos autos, captações, necessidade de recursos | Alliança "Liquidez 2026-27" | E7 |
| `Waterfall` *(novo)* | Valor distribuível por cenário (going concern, liquidação) → cascata por classe/entidade → recovery por instrumento; fulcrum | — | E8 |
| `SOTP` *(novo)* | Valor por negócio/veículo e por instrumento recebido (dívida nova a yield-alvo, equity a múltiplo × participação) → recovery total | Lógica da carta Polo/Raízen | E8 |
| `Comps` *(novo)* | Pares: receita, margem, DL/EBITDA, EV/EBITDA, spread de dívida | slides de concorrentes | E2, E8 |
| `Cenários` *(novo)* | Painel com caso Cia. × caso próprio × estresse; seletor de cenário que move todo o modelo | slides "Vision × Cia." | E7 |
| Suporte | `Macro`, `SELIC`, `IPCA`, `Inflation IPCA`, `T Bond`, `DRE`/`BP`/`DFC` históricos (CVM), `Feriados` | ambos | — |

**Saídas-chave para o deck:** DRE e FC (caso próprio × Cia.), valuation, tabela de capacidade de pagamento, indicadores, balanço histórico.

---

## M2 — Modelo de precificação do papel (`<Empresa>_precificacao_<papel>_vX.xlsx`)

Base: modelo Oncoclínicas (abas `Model A`, `Model C`, `Model D`, `Model RJ`). Uma aba por opção do plano, mais as abas de estresse.
Linha do tempo **mensal** em colunas (datas de pagamento em dias úteis) e inputs no bloco à esquerda.

### Inputs (bloco à esquerda)
1. **Ativo:** PU atual (par), pré ou pós, indexador (Pré/CDI/IPCA/TR), spread, vencimento, taxa de referência (LTN/NTN-B), spread sobre a referência.
2. **Plano, por opção:** % do crédito em cada série; cronograma de amortização (% do saldo em cada data); indexador da série; capitalização (sim/não, até quando, taxa); juros e cronograma de pagamento; deságio; conversão em ações (preço por ação, data, preço médio 90d × preço na data); "pagamento alternativo" (ex.: série B em ações); parcela única; carência.
3. **Aquisição:** data de compra, data de homologação, data de transferência dos ativos/closing, **preço de compra (% PU)**, quantidade, data de saída, **yield do comprador na saída (IPCA+)**, flag de venda na saída.

### Cálculos (colunas mensais)
- Suporte de correção: dias úteis, fatores Pré/CDI/IPCA/TR e capitalização por período.
- Saldo de cada série (BoP → acréscimo de índice → capitalização → amortização → juros → EoP) e saldo de juros.
- Fluxo do fundo (aquisição, recebimentos, ações recebidas e sua venda, venda do título na saída) → **TIR**, NPV, duration, spreads sobre NTN-B/IPCA e CDI.
- Fluxo do **comprador** na saída → VP ao yield exigido → **valor de saída e PU de saída implícito** (com check).
- Retorno **hold to maturity** e diferença em relação à saída antecipada.

### Grades de sensibilidade (tabelas de dados)
- TIR × (yield do comprador × data de saída) com preço fixo;
- PU de saída implícito × (yield do comprador × data de saída);
- TIR × (preço de compra × yield do comprador) com data fixa;
- TIR × (preço de compra × data de saída) com yield fixo.

### Abas adicionais propostas
| Aba | Função |
|---|---|
| `Resumo opções` | Para cada opção: VP ao hurdle, TIR ao preço, MOIC, duration, % em equity, liquidez; opção ótima × opção padrão |
| `Estresse` | Recovery de falência/nova reestruturação (vindo do `Waterfall` do M1) com prazo de recebimento → TIR de estresse |
| `Cenários ponderados` | p_homologação, p_falha e outros → E[TIR], **preço máximo de compra** ao hurdle, margem de segurança |
| `Mercado` | Histórico de negócios (quantidade, PU, % par) por série, como nos slides de apêndice da Oncoclínicas |

---

## M3 — Ficha de triagem (planilha ou formulário curto)
Campos: papel, emissor, setor, situação do processo, % PU, volume 90d, garantia, classe, recovery implícito, prior de recovery, Z'', decisão (avançar ou não) e motivo.

---

## Padrões de qualidade dos modelos
- Sem números fixos em células de fórmula; toda premissa tem fonte (documento, página, evento do processo) em comentário ou coluna de fonte.
- `Balance check` = 0 e check de reconciliação do fluxo do plano entre M1 e M2 (como o "Memo: diferença (deve ser zero)" da Alliança).
- Datas em dias úteis (calendário ANBIMA); convenção 252 para CDI e pro rata para IPCA (dia útil ou mês cheio, documentar).
- Versionamento `vN` no nome do arquivo e log de alterações na capa.

---

## Estrutura integrada (v2, padrão a partir da Raízen)
Uma única aba de cálculo, linear e vertical, da companhia ao papel — cada bloco só usa o que está acima ou na própria seção da dívida:
1. **Premissas gerais:** curvas (IPCA, CDI), seletor de cenário e parâmetros por cenário (uma linha por cenário, ativo por `CHOOSE`).
2. **Segmentos:** dados operacionais e DRE gerencial de cada segmento com as quebras do RI (receita, CPV e despesas sem D&A, outras, IFRS 15/16, ativo biológico, pontuais
   → EBITDA ajustado → D&A → EBIT), com check contra o RI; investimentos por segmento; plano da companhia e itens fora do EBITDA.
3. **DRE consolidada e por entidade** · 4. **FCFF por segmento** · 5. **Dívida reestruturada:** termos do plano, balanço de abertura e cascata por entidade
   (juros, PIK, vencimentos, venda de ativos, refinanciamento limitado por alavancagem, cash sweep, inadimplência de principal e de juros) e capacidade de pagamento.
6. **DFC consolidado** e 7. **Balanço** consolidado (capital empregado) e por entidade, com checks · 8. **Indicadores de crédito** (inclui Z'').
9. **Valuation e recovery:** VP dos títulos às taxas exigidas (teto no par), equity por múltiplo, DCF de conferência, cenários rodados pelo script e sensibilidades.
10. **Precificação do papel:** tabela ANBIMA × Anexo D, fluxo do papel por R$ 100 de crédito derivado da cascata, Cenário II (venda na saída) e Cenário I (até o vencimento),
    TIR (XIRR), MOIC, preço máximo para a TIR-alvo (XNPV) e TIR × preço.
Colunas: histórico anual e semestral por segmento (série trimestral do RI), ano do evento e projeção.
**Camada de dados:** aba `Dados RI` com a série trimestral resolvida (extrator `extrair_series_ri.py` + resolvedor `ri_series.py`: mapeamento de linhas
equivalentes entre versões das planilhas, regra "trimestre mais recente vence", base ex-descontinuadas), aba `Conflitos RI` com todas as divergências e
aba `Dados CVM` para conciliação e Z''. Projeção calibrada no histórico; plano da companhia só em sanity check e cenário.

## Implementação v1: Raízen (`cases/raizen/modelos/build_raizen_financial_model.py`, substituída pela estrutura integrada)
O modelo é **gerado a partir do template Alliança v7** (abas de mercado e formatação preservadas) e segue o padrão Vision:
- **Fin model:** linhas 4-9 com balance check, IPCA, CDI, taxa do refinanciamento, cenário e flag do closing (links para Macro); seções Premissas (por negócio),
  Resultado financeiro, Dívida sem RE / com RE (cascata dos títulos), Imobilizado e capital empregado, PL, DRE, Balanço, Fluxo de Caixa e Indicadores (com análise de balanço e Z'').
  Histórico (A) ligado às abas DRE/BP/DFC (dados CVM), projeções (E) em preto, links em verde, premissas em azul sobre amarelo.
- **DCF:** premissas do Plano de RE (créditos, opções A/B/C, acúmulo da face, units, balanço de abertura, liquidez e refinanciamento) e FCFF por entidade com WACC da aba WACC.
- **Capacidade de pagamento:** FCFF × serviço dos títulos e da dívida fora do plano, coberturas, refinanciamento, vencimentos não pagos e resumo.
- **Recovery:** cenários (seletor), fluxos aos credores e VP, SOTP do recovery, retorno, cenários do modelo completo (rodados pelo script), sensibilidades, mercado e réplica da Polo.
- **Support-->, WACC, Macro e abas de mercado:** dados do blowout, RI, sentença e anexos; WACC no layout do template (comparáveis a preencher).
