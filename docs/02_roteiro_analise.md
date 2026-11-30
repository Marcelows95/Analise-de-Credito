# 02 — Roteiro de análise: passo a passo

> Fluxo **top-down** do setor ao instrumento, desenhado para virar a sequência de módulos do agente.
> Cada etapa tem: **objetivo**, **entradas**, **análises**, **saída** (o que alimenta a etapa seguinte) e **gate** (critério para seguir).
> Teoria de suporte: `01_arcabouco_teorico.md`. Informações necessárias: `03_checklist_informacoes.md`.
> Modelos: `04_modelos.md`. Entregáveis: `05_entregaveis.md`.

```
E0 Triagem ─► E1 Coleta ─► E2 Setor ─► E3 Companhia & crise ─► E4 Financeiro histórico
   ─► E5 Estrutura de capital & credores ─► E6 Processo & plano ─► E7 Projeções & capacidade de pagamento
   ─► E8 Valuation & recovery ─► E9 Precificação do papel ─► E10 Riscos & recomendação ─► E11 Entregáveis ─► E12 Monitoramento
```

---

## E0 — Triagem (1 página, ≤ 1 dia)
**Objetivo:** decidir se vale gastar a análise completa.
- **Entradas:** papel (código CETIP/B3), PU indicativo e últimos negócios (ANBIMA/B3), fato relevante mais recente.
- **Análises:**
  - preço (% PU par), volume negociado, quantidade disponível × tamanho de posição desejado;
  - situação: pré-RJ (waiver, vencimento antecipado), RE/RJ protocolada, plano aprovado ou homologado, pós-homologação;
  - recovery implícito no preço × prior de recovery do tipo de crise (`01`, §2.2) e da estrutura (garantia fiduciária? classe III?);
  - Altman Z'' e indicadores básicos (DL/EBITDA, liquidez corrente).
- **Saída:** ficha de triagem (template em `05_entregaveis.md`).
- **Gate:** (i) liquidez mínima para o tamanho alvo; (ii) assimetria visível (preço < recovery estimado de forma grosseira);
  (iii) ausência de *deal breaker* (ex.: fraude sem balanço refeito e sem perspectiva de refazê-lo; papel sem informação pública).

## E1 — Coleta e organização de dados
**Objetivo:** montar a "data room" do caso.
- Fontes públicas (RI, CVM, B3, ANBIMA, agente fiduciário) **mais** os PDFs do processo enviados pelo time (acesso via OAB).
  Lista completa em `03_checklist_informacoes.md`.
- **Saída:** pasta do caso (`cases/<empresa>/`) com o índice de documentos, a linha do tempo bruta e as séries financeiras padronizadas (DRE, BP, DFC de 5–6 anos + ITRs).
- **Gate:** DFP/ITR mais recentes, plano (ou minuta) e lista de credores disponíveis. Sem eles, a análise segue só como "pré-processo".

## E2 — Macro e setor (top-down nível 1)
**Objetivo:** saber se o setor gera caixa no ciclo e qual é o "normal" de margem e múltiplo.
- **Análises:**
  - drivers de demanda e longo prazo (ex.: saúde: envelhecimento, beneficiários ANS, incidência de câncer; combustíveis: volume, crack spread, informalidade);
  - estrutura competitiva (concentração, verticalização, poder de clientes e fornecedores), regulação e risco político;
  - ciclo: onde estamos e qual a margem **normalizada** (média do ciclo, não o pico);
  - comparáveis: receita, margem EBITDA, DL/EBITDA, EV/EBITDA, custo de dívida dos pares (Vibra/Ultrapar a CDI+0,7% na carta da Raízen);
  - macro relevante: Selic/CDI, IPCA, câmbio, commodities.
- **Saída:** 2–3 slides de setor e a tabela de comparáveis, que alimentam o múltiplo de saída (E8) e as premissas de margem (E7).
- **Gate:** tese setorial "neutra ou melhor" **ou** preço que já precifique setor estruturalmente ruim.

## E3 — Companhia e causa-raiz da crise (nível 2)
**Objetivo:** entender o negócio, como chegou ao distress e se o core sobrevive.
- **Análises:**
  - overview: modelo de negócio, escala operacional (unidades, volumes), mix de receita, destaques financeiros;
  - **trajetória e linha do tempo da crise** (formato dos slides 3–6 da Oncoclínicas e 3–7 da Alliança);
  - **classificação da causa-raiz:** financeira, evento/contraparte, operacional ou fraude (`01`, §2.2);
  - estrutura acionária, controle e governança: quem manda, disputas societárias (OPA/poison pill na Oncoclínicas), mudança de controle e cláusulas disparadas;
  - histórico de preço da ação com os eventos (o mercado acionário como termômetro);
  - qualidade da gestão e alinhamento (gestão nova? acionista aporta?).
- **Saída:** narrativa da crise (1 parágrafo) e a classificação da causa-raiz, que define o prior de recovery.
- **Gate:** o negócio tem valor como going concern? Se não, a análise segue pelo valor de liquidação.

## E4 — Análise financeira histórica e qualidade dos números
**Objetivo:** chegar a um EBITDA e a uma dívida **verdadeiros**.
- **Análises:**
  - DRE, BP e DFC de 5–6 anos padronizados (formato das abas DRE/BP/DFC dos modelos);
  - **normalização do EBITDA:** contábil × ajustado divulgado × nosso ajustado; IFRS 16 (EBITDA ex-arrendamento); não recorrentes; provisões (PCE/glosas);
  - **dívida total ajustada:** empréstimos, debêntures, CRI/CRA, arrendamentos, risco sacado/forfait, fornecedores vencidos,
    parcelamentos tributários, contingências prováveis, contas a pagar por aquisições, partes relacionadas;
  - capital de giro: prazos de recebimento, pagamento e estoque; tendência; consumo;
  - caixa **livre** × **vinculado/restrito** (Alliança: R$ 17,1 mi livres de R$ 116,7 mi);
  - indicadores: DL/EBITDA, EBITDA/despesa financeira, DL/PL, liquidez corrente e seca, Z'';
  - *red flags* de qualidade: ressalvas e ênfases do auditor, reapresentações, impairments (Alliança: R$ 728 mi em 2025), partes relacionadas.
- **Saída:** tabela de indicadores históricos e a ponte de EBITDA e de dívida.
- **Gate:** números confiáveis o bastante para projetar. Caso contrário, haircut explícito e cenário de estresse dominante.

## E5 — Estrutura de capital e mapa de credores
**Objetivo:** saber quem tem o quê, com qual garantia, e quem decide.
- **Análises:**
  - quadro da dívida por instrumento: emissão, série, código, vencimento, indexador e spread, volume, saldo, garantias, agente
    fiduciário/securitizadora, **sujeito ou não** ao plano, classe (formato do slide 9 da Oncoclínicas);
  - créditos sujeitos por espécie (CRIs, debêntures, bancos, fornecedores, outros), excluindo intercompany;
  - garantias: registro, valor do colateral e cobertura (LTV), fiança e aval de controladora;
  - mapa de poder: concentração dos credores (bancos, fundos, PF), quórum necessário, **bloqueadores**, credores estratégicos (fornecedores-chave);
  - dívida **fora** do plano (extraconcursal, fiduciária, DIP, novos financiamentos: as debêntures "Cura" na Alliança), que tem prioridade sobre o nosso fluxo;
  - para CRI/CRA: estrutura do patrimônio separado, fundo de reserva, despesas, ordem de pagamentos entre séries, lastro.
- **Saída:** **quadro de credores e instrumentos** e a ficha técnica do(s) papel(éis)-alvo.
- **Gate:** o papel-alvo foi identificado com seu tratamento no plano (sujeito, classe, opção padrão).

## E6 — Processo de reestruturação e plano
**Objetivo:** mapear o que o credor recebe, quando e com que risco de não acontecer.
- **Análises:**
  - instrumento (RE ou RJ), vara, número do processo, administrador judicial;
  - **cronograma:** pedido → processamento → plano (versões) → quórum/AGC → edital → impugnações → homologação → eleição de opções → condições suspensivas → closing (formato do slide 7 da Oncoclínicas, com base no art. 164);
  - **opções de pagamento**, uma a uma: % do crédito, instrumento novo, indexador, juros (pagos ou capitalizados), carência, amortização, vencimento, conversão em ações (preço por ação, diluição), NewCo/dação, leilão reverso (teto, deságio mínimo), opção padrão, prazo de eleição;
  - novo dinheiro (DIP, aumento de capital, *backstop*), venda de UPIs, cisões;
  - governança pós-plano (conselho, covenants, cash sweep);
  - **riscos processuais:** impugnações, recursos, consolidação substancial, credores dissidentes relevantes, credores não sujeitos executando garantias, transação tributária pendente;
  - probabilidade de homologação e de cumprimento (p_homologação, p_falha).
- **Saída:** tabela de opções parametrizada, que é o input direto do modelo de precificação (E9), e a linha do tempo com datas estimadas.
- **Gate:** termos do plano conhecidos (mesmo que em minuta). Se não houver plano, precificar por cenários de reestruturação típicos + estresse.

## E7 — Projeções e capacidade de pagamento (nível 3)
**Objetivo:** testar se a companhia paga o que o plano promete.
- **Análises:**
  - modelo integrado (DRE, BP, DFC) com **dois casos**: caso da companhia (plano/laudo de viabilidade) × **caso próprio**, com premissas Vision (comparativo como nos slides 14–16 da Oncoclínicas);
  - drivers operacionais (volume × ticket; margem/m³ etc.), margem normalizada da E2, capex de manutenção, capital de giro;
  - dívida "sem RE" × "com RE" (haircut, novo cronograma), juros capitalizados × pagos;
  - **FCFF** e **cobertura do serviço do plano e da dívida fora do plano**, ano a ano; liquidez acumulada com custo do déficit;
  - runway de liquidez de curto prazo (mensal, 12–18 meses) com os fluxos juntados no processo;
  - **dívida sustentável** × dívida pós-plano: o plano é suficiente ou haverá uma "RJ 2"?
  - estresse: margem −X p.p., volume −Y%, atraso de 12 meses, CDI +Z.
- **Saída:** FCFF por cenário, tabela de cobertura, necessidade de novo dinheiro, veredito de **sustentabilidade do plano**.
- **Gate:** se o plano não fecha nem no caso próprio, o recovery deve ser ancorado em reestruturação adicional ou em liquidação.

## E8 — Valuation e recovery (nível 4)
**Objetivo:** quanto vale a firma e quanto disso chega a cada classe e instrumento.
- **Análises:**
  - EV going concern: DCF (WACC com Ke por CAPM + risco-país, Kd de mercado; grade WACC × g) e múltiplos de pares com desconto;
  - **valor de liquidação** (NOLV por classe de ativo − custos);
  - **SOTP** quando houver segmentos separáveis, cisão ou NewCo (método Raízen/Polo);
  - **ponte EV → equity**: dívida residual fora do plano, novos instrumentos do plano, parceiros e fornecedores, provisões (formato do slide 13 da Alliança); "EV necessário para equity zero";
  - **waterfall** por entidade → recovery por classe; identificação do **fulcrum**;
  - recovery do nosso papel em cada cenário: (a) plano cumprido, por opção; (b) plano falha → falência ou nova reestruturação (cascata de estresse);
  - sensibilidade do recovery a múltiplo × EBITDA ou margem (tabela da Polo: margem/m³ × EV/EBITDA).
- **Saída:** tabela de recovery por cenário e opção + E[R] ponderado.
- **Gate:** E[R] > preço de mercado com margem mínima definida pelo comitê.

## E9 — Precificação do papel (nível 5)
**Objetivo:** transformar recovery e fluxos em TIR e em preço máximo de compra.
- **Análises (modelo de precificação, base: modelo Oncoclínicas/CRI Itaú):**
  - para **cada opção** do plano: fluxo de caixa mensal do investidor (aquisição, correção, capitalização, juros, amortizações, ações recebidas e sua venda);
  - **Cenário I, hold to maturity:** TIR nominal, spread IPCA+ e CDI+, MOIC, duration;
  - **Cenário II, venda no secundário:** TIR dada a data de saída e o yield exigido pelo comprador; PU de saída implícito;
  - grades: preço de compra × data de saída; yield do comprador × data de saída; preço de compra × yield de saída;
  - **eleição de opção ótima** (`01`, §6.3) e comparação com a opção padrão;
  - **preço máximo de compra** ao hurdle, ponderado por cenários; margem de segurança;
  - cenário de estresse: TIR se o plano falhar, ou seja, perda máxima ao preço de compra.
- **Saída:** recomendação de preço (faixa), opção a eleger e retorno esperado e de estresse.

## E10 — Riscos, catalisadores e recomendação
- **Riscos:** jurídicos, de execução, de setor e ciclo, de governança, de liquidez do papel, de diluição, de calendário, de informação.
  Para cada um: mitigante e impacto na TIR (sensibilidade).
- **Catalisadores:** homologação, fim do prazo de impugnações, eleição de opções, closing, venda de ativo, transação tributária, resultados trimestrais, OPA.
- **"O que precisa ser verdade":** de 3 a 5 premissas que sustentam a tese, cada uma com um indicador de monitoramento.
- **Recomendação:** comprar, não comprar ou aguardar o gatilho; preço-teto; tamanho (função de liquidez, perda no estresse e concentração); estratégia de saída.

## E11 — Entregáveis
Deck de comitê, modelo financeiro, modelo de precificação e memo de crédito. Ver `05_entregaveis.md`.

## E12 — Monitoramento pós-compra
- Acompanhamento do processo (movimentações, prazos, impugnações), assembleias de titulares e votos.
- **Eleição da opção dentro do prazo** (é um risco operacional; perder o prazo leva à opção padrão).
- Resultados trimestrais × caso próprio (desvio > X% dispara revisão), covenants do plano, cumprimento dos pagamentos.
- Remarcação mensal do preço justo e revisão da tese a cada catalisador.

---

### Matriz etapa × fonte × modelo × slide

| Etapa | Fonte principal | Modelo / aba | Slide do deck |
|---|---|---|---|
| E2 | IBGE, reguladores, RI dos pares | Comps | Panorama setorial, concorrentes |
| E3 | RI, fatos relevantes, FRE | — | Overview, trajetória, eventos, acionistas, preço da ação |
| E4 | DFP/ITR | Fin model: DRE/BP/DFC, indicadores | Balanço, indicadores |
| E5 | Escrituras, termos, lista de credores | Quadro de dívida | Debêntures e CRIs (ficha) |
| E6 | Plano, petição, decisões (PDF/OAB) | Inputs do plano | Cronograma, opções de pagamento |
| E7 | Laudo de viabilidade, fluxo juntado aos autos | Fin model, capacidade de pagamento, liquidez | DRE/FC (Vision × Cia.), capacidade de pagamento |
| E8 | Comps, laudo de avaliação | DCF, WACC, waterfall, SOTP | Valuation, ponte EV → equity, recovery |
| E9 | PU ANBIMA/B3, curvas | Precificação por opção | Cenários I e II, sensibilidades |
| E10 | — | Sensibilidades | Riscos, recomendação |
