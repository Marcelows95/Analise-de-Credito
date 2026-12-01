# 02 — Roteiro de análise: passo a passo

> Fluxo **top-down** do setor ao instrumento, desenhado para virar a sequência de módulos do agente.
> Cada etapa tem: **objetivo**, **entradas**, **análises**, **saída** (o que alimenta a etapa seguinte) e **gate** (critério para seguir).
> Teoria de suporte: `01_arcabouco_teorico.md`. Informações necessárias: `03_checklist_informacoes.md`.
> Modelos: `04_modelos.md`. Entregáveis: `05_entregaveis.md`. Lições dos casos: `06_licoes_dos_casos.md`.
> Revisão 2 (dez/26): incorpora o caso Raízen (regras de dados, modelo integrado, inadimplência de juros, negociabilidade dos papéis).

```
E0 Triagem (inclui negociabilidade) ─► E1 Coleta e base de dados ─► E2 Setor ─► E3 Companhia & crise ─► E4 Histórico financeiro
   ─► E5 Estrutura de capital & credores ─► E6 Processo & plano ─► E7 Modelo integrado & capacidade de pagamento
   ─► E8 Valuation & recovery ─► E9 Precificação do papel (por rota de compra) ─► E10 Riscos & recomendação ─► E11 Entregáveis ─► E12 Monitoramento
```

## Regras transversais (valem para todas as etapas)
1. **Fonte primária ou premissa Vision.** Todo número vem de documento primário (plano e anexos, autos, RI, CVM, B3, ANBIMA, BCB, reguladores)
   ou é premissa própria, identificada como tal. Cartas de gestoras e research são só **referência do que o mercado pratica**
   (comparação de recovery, taxas e múltiplos), nunca fonte de número do modelo ou do deck.
2. **Hierarquia de dados históricos.** Base = planilhas de dados do RI (séries trimestrais por segmento). Em conflito entre planilhas, vale a do
   **trimestre mais recente** (ela traz as reapresentações). CVM (DFP/ITR) serve para conciliação e para o que o RI não abre (ex.: capital social para o Z'').
   Toda divergência é registrada (aba `Conflitos`), com os dois valores.
3. **Material da companhia é sanity check.** Blowout, laudo de viabilidade e business plan não são insumo da projeção: entram como cenário
   "Plano da companhia" e numa seção de comparação Vision × plano. Itens sem série histórica (ex.: cronograma de dívida não sujeita) podem usar o plano,
   sinalizados como "premissa sem série histórica".
4. **Base comparável.** Operações descontinuadas e ativos vendidos saem da base histórica da projeção (linha própria); reapresentações são
   tratadas trimestre a trimestre para não misturar bases no mesmo ano.
5. **Rastreabilidade.** Dados brutos extraídos para CSV versionado (`cases/<empresa>/dados/`), com script de extração; modelos gerados por script;
   cada número do deck concilia com uma célula do modelo.

---

## E0 — Triagem (1 página, ≤ 1 dia)
**Objetivo:** decidir se vale gastar a análise completa **e se o papel pode ser comprado**.
- **Entradas:** papel (código B3), PU indicativo e últimos negócios (ANBIMA/B3), fato relevante mais recente, comunicados da B3 e do agente fiduciário.
- **Análises:**
  - preço como **% do crédito na data do pedido** (lista de credores / anexo do plano), não % do PU PAR atual; volume negociado × tamanho desejado;
  - situação: pré-RJ (waiver, vencimento antecipado), RE/RJ protocolada, plano aprovado ou homologado, eleição em curso, pós-closing;
  - **negociabilidade (gate novo):** o papel está bloqueado na B3? Planos de RE/RJ costumam autorizar a B3 a bloquear os papéis do mercado de capitais
    durante a eleição e a implementação (Raízen: 120 dias a partir de 2 dias úteis antes do fim da eleição, cl. 4.2.2). Verificar: período de bloqueio,
    cessão permitida fora da bolsa (e com que anuência), indicação de cessionário na eleição, quando os instrumentos novos passam a negociar e lock-up das ações;
  - recovery implícito no preço × prior de recovery do tipo de crise (`01`, §2.2) e da estrutura;
  - Altman Z'' e indicadores básicos (DL/EBITDA, liquidez corrente).
- **Saída:** ficha de triagem (template em `05_entregaveis.md`) com a **rota de compra viável**: (a) papel atual na B3; (b) cessão privada do crédito;
  (c) instrumentos novos no secundário após o closing.
- **Gate:** (i) rota de compra executável no prazo do fundo; (ii) liquidez mínima para o tamanho alvo; (iii) assimetria visível;
  (iv) ausência de *deal breaker* (ex.: fraude sem balanço refeito; papel sem informação pública).

## E1 — Coleta e base de dados
**Objetivo:** montar a "data room" do caso e a base histórica única.
- **Fontes:** RI (planilhas de dados históricos e de fundamentos do trimestre, releases), CVM, B3, ANBIMA, agente fiduciário/securitizadora,
  **mais** os PDFs do processo enviados pelo time (acesso via OAB). Lista completa em `03_checklist_informacoes.md`.
- **Base de dados (padrão Raízen):**
  - extrair todas as planilhas do RI para um CSV longo (fonte, aba, linha, rótulo, período, valor);
  - resolver a série trimestral item a item com a regra de precedência (trimestre mais recente vence), mapeando linhas equivalentes entre versões
    (rótulos e sinais mudam entre planilhas; D&A pode vir positivo numa e negativo noutra);
  - gerar a aba de conflitos e a base ex-descontinuadas; conciliar anos fechados com a CVM;
  - histórico mínimo: **3 anos completos + o ano corrente** por trimestre (ex.: 1T23–2T27), com quebra por segmento sempre que o RI abrir.
- **Saída:** `cases/<empresa>/` com índice de documentos, linha do tempo, CSV da série resolvida, conflitos registrados.
- **Gate:** planilhas do RI (ou DFP/ITR), plano (ou minuta) e lista de credores disponíveis. Sem eles, a análise segue só como "pré-processo".

## E2 — Macro e setor (top-down nível 1)
**Objetivo:** saber se o setor gera caixa no ciclo e qual é o "normal" de margem e múltiplo.
- **Análises:**
  - drivers de demanda e longo prazo; estrutura competitiva (concentração, poder de clientes e fornecedores), regulação e risco político;
  - ciclo: onde estamos e qual a margem **normalizada** — ancorada no histórico da própria companhia (média de 3–4 anos, semestre comparável)
    e dos pares, não no pico nem no plano da companhia;
  - comparáveis: receita, margem, DL/EBITDA, EV/EBITDA, spreads da dívida dos pares no secundário (ANBIMA);
  - macro: Selic/CDI, IPCA, câmbio, commodities (curvas de mercado com data-base explícita).
- **Saída:** tabela de comparáveis e faixa de margem normalizada, que alimentam os cenários (E7) e o múltiplo (E8).
- **Gate:** tese setorial "neutra ou melhor" **ou** preço que já precifique setor estruturalmente ruim.

## E3 — Companhia e causa-raiz da crise (nível 2)
**Objetivo:** entender o negócio, como chegou ao distress e se o core sobrevive.
- **Análises:** overview e escala operacional; **linha do tempo da crise**; **causa-raiz** (financeira, evento/contraparte, operacional, fraude);
  estrutura acionária, controle e governança; preço da ação com eventos; gestão e alinhamento do acionista (aporta?).
- **Pergunta-chave da Raízen:** cada segmento se autofinancia? (EBITDA − capex − capital de giro por segmento, no histórico). Um segmento que não cobre
  o próprio capex consome o caixa que pagaria a dívida — e define quem é o credor fraco quando há segregação.
- **Saída:** narrativa da crise, classificação da causa-raiz (prior de recovery) e diagnóstico de autofinanciamento por segmento.
- **Gate:** o negócio tem valor como going concern? Se não, a análise segue pelo valor de liquidação.

## E4 — Análise financeira histórica e qualidade dos números
**Objetivo:** chegar a um EBITDA e a uma dívida **verdadeiros**, por segmento.
- **Análises:**
  - DRE gerencial por segmento (receita, CPV e despesas **sem D&A**, outras, IFRS 15/16, ativo biológico, efeitos pontuais → EBITDA ajustado → EBIT),
    **reconciliada com o RI** (check = 0); balanço e fluxo de caixa consolidados; anos e semestres (o semestre corrente contra o mesmo semestre do ano anterior);
  - normalização do EBITDA: contábil × ajustado divulgado × nosso; IFRS 16 (pré-IFRS 16 para crédito); itens não caixa dentro do EBITDA
    (ex.: créditos fiscais reconhecidos — medir pela variação do saldo de impostos a recuperar);
  - **dívida total ajustada:** empréstimos, debêntures, CRI/CRA, arrendamentos, risco sacado/convênios, adiantamentos de clientes e forfait,
    fornecedores vencidos, parcelamentos e transações tributárias, contingências prováveis, partes relacionadas;
  - capital de giro (prazos, % da receita) e sua sazonalidade; caixa **livre** × restrito;
  - indicadores: DL/EBITDA, EBITDA/juros, liquidez, Z'' (Raízen: zona segura até FY25 porque o capital de giro financiado por fornecedores inflava a liquidez);
  - *red flags*: ressalvas e ênfases do auditor, **reapresentações** (o conflito entre planilhas já mostra onde estão), impairments, partes relacionadas.
- **Saída:** histórico por segmento, ponte de EBITDA e de dívida, e as **premissas calibradas** (unitárias e % da receita) que vão para a E7.
- **Gate:** números confiáveis o bastante para projetar. Caso contrário, haircut explícito e cenário de estresse dominante.

## E5 — Estrutura de capital e mapa de credores
**Objetivo:** saber quem tem o quê, com qual garantia, e quem decide.
- **Análises:**
  - quadro da dívida por instrumento: emissão, série, código, vencimento, indexador, saldo, garantias, agente fiduciário/securitizadora, **sujeito ou não**, classe;
  - créditos sujeitos por espécie e **por moeda** (lista de credores / anexo do plano), excluindo intercompany; crédito por título = crédito da emissão ÷ quantidade em circulação;
  - garantias (registro, cobertura), mapa de poder (quórum, bloqueadores, credores estratégicos);
  - dívida **fora** do plano (extraconcursal, fiduciária, DIP, ACCs, novos financiamentos), que tem prioridade sobre o nosso fluxo;
  - para CRI/CRA: patrimônio separado, quem vota e quem elege a opção (assembleia de titulares), ordem de pagamentos, lastro.
- **Saída:** quadro de credores e instrumentos e a ficha técnica do(s) papel(éis)-alvo.
- **Gate:** papel-alvo identificado com seu tratamento no plano (sujeito, classe, opção padrão, quem elege).

## E6 — Processo de reestruturação e plano
**Objetivo:** mapear o que o credor recebe, quando, com que risco — e quando o papel pode ser negociado.
- **Análises:**
  - instrumento (RE ou RJ), vara, processo, administrador judicial; **cronograma** até o closing, com condições suspensivas e longstop;
  - **opções de pagamento**, uma a uma: % do crédito, instrumento novo, moeda, indexador, juros (pagos ou PIK), **acúmulo da face desde o pedido**,
    amortização, vencimento, cash sweep, garantias, resgate antecipado (ao par? com prêmio?), conversão em ações (preço, diluição, lock-up),
    leilão reverso, opção padrão, prazo e mecânica de eleição;
  - **cláusulas de negociação:** bloqueio na B3, cessão de créditos (antes/depois da homologação, com/sem anuência), indicação de cessionário,
    negociabilidade dos instrumentos novos, lock-up das ações e exceções;
  - novo dinheiro, venda de ativos, cisões e **segregação** (quem fica com caixa e dívida não sujeita, quem financia pagamentos antes da cisão);
  - riscos processuais; probabilidade de homologação e de cumprimento.
- **Saída:** tabela de opções parametrizada (input da E7–E9), linha do tempo e **janela de negociabilidade** do papel.
- **Gate:** termos do plano conhecidos (mesmo que em minuta). Sem plano, precificar por cenários de reestruturação típicos + estresse.

## E7 — Modelo integrado e capacidade de pagamento (nível 3)
**Objetivo:** testar se cada entidade paga o que o plano promete. Estrutura do modelo em `04_modelos.md` (aba única vertical).
- **Projeção:**
  - segmentos com drivers do histórico: volume × margem unitária (cenários ancorados em LTM, último ano e média do ciclo), despesas e capex por unidade,
    capital de giro em % da receita, IR caixa em % do EBITDA;
  - **ano do evento** = semestre realizado + semestre projetado na sazonalidade do ano anterior; caixa no closing por ponte a partir do último balanço
    (eventos: transação tributária, aporte, pagamento de dívida não sujeita) — comparar com o número da companhia;
  - DRE, balanço e fluxo de caixa consolidados **e por entidade** a partir do closing, com checks (balanço, caixa, reconciliação com o RI) iguais a zero.
- **Dívida reestruturada por entidade (cascata):** juros e PIK, vencimentos, venda de ativos, refinanciamento limitado por alavancagem, cash sweep,
  **inadimplência de principal e de juros** (sem caixa, os juros capitalizam e saem do fluxo ao credor) e necessidade de liquidez não coberta.
- **Saídas de crédito:** FCFF por segmento, cobertura do serviço, pico de refinanciamento, principal e juros não pagos, DL/EBITDA por entidade;
  sanity check Vision × plano da companhia (EBITDA, capex, FCFF, caixa no closing).
- **Gate:** se o plano não fecha nem no caso próprio, ancorar o recovery em reestruturação adicional ou liquidação daquela entidade.

## E8 — Valuation e recovery (nível 4)
**Objetivo:** quanto vale cada instrumento recebido, por R$ 1,00 de crédito.
- **Análises:**
  - instrumentos de dívida novos: VP dos fluxos **da cascata** (já com inadimplência) às taxas exigidas por moeda; **teto no par** se resgatáveis sem prêmio;
    recovery do principal remanescente no fim do horizonte;
  - equity recebido: EV por múltiplo (margem normalizada) − dívida líquida da entidade × participação dos credores; DCF de conferência;
  - **SOTP** por instrumento e entidade; waterfall e fulcrum quando houver liquidação;
  - cenários (pessimista, base, otimista, plano da companhia, plano cai) **recalculados no modelo completo** e ponderados;
  - sensibilidade margem × múltiplo.
- **Saída:** recovery por cenário e por instrumento + E[R] ponderado.
- **Gate:** E[R] > preço de mercado com margem mínima definida pelo comitê.

## E9 — Precificação do papel (nível 5), por rota de compra
**Objetivo:** transformar recovery e fluxos em TIR e em preço máximo de compra **na rota executável** (E0/E6).
- **Rotas:**
  - (a) **papel atual** comprado antes do bloqueio ou após a reabertura: fluxo = pacote do plano por R$ de crédito;
  - (b) **cessão privada** durante o bloqueio: mesmo fluxo + desconto por risco jurídico/operacional e exigência de eleição e indicação do cessionário;
  - (c) **instrumentos novos no secundário** após o closing: cada instrumento com preço e taxa próprios; ações respeitando o lock-up.
- **Análises:** fluxo do papel derivado da cascata da entidade (pro rata de juros pagos, principal, PIK, juros não pagos); Cenário I (até o vencimento)
  e Cenário II (venda na saída ao yield do comprador, RSA com teto no saldo); TIR (XIRR), MOIC, spread sobre CDI; **preço máximo** para a TIR-alvo (XNPV);
  TIR × preço; venda das ações no fim do lock-up; eleição da opção ótima; perda no estresse.
- **Saída:** preço-teto por rota, opção a eleger, retorno esperado e de estresse.

## E10 — Riscos, catalisadores e recomendação
- **Riscos:** jurídicos, de execução do plano, **de execução da compra** (bloqueio, cessão, prazo de eleição), setor e ciclo, governança, liquidez,
  diluição e lock-up, calendário, informação (reapresentações). Para cada um: mitigante e impacto na TIR.
- **Catalisadores:** homologação, eleição, fim do bloqueio, closing e entrega dos instrumentos, fim do lock-up, venda de ativos, transação tributária, resultados.
- **"O que precisa ser verdade":** 3 a 5 premissas com indicador de monitoramento.
- **Recomendação:** comprar, não comprar ou aguardar o gatilho (ex.: reabertura da negociação); preço-teto por rota; tamanho; saída.

## E11 — Entregáveis
Deck de comitê, modelo integrado, memo de crédito. Ver `05_entregaveis.md`.

## E12 — Monitoramento pós-compra
- Processo, prazos, assembleias e votos; **eleição dentro do prazo** (perder leva à opção padrão — Raízen: Opção B vale ~2% do crédito).
- Bloqueios e liberações na B3; crédito dos instrumentos novos; lock-up.
- Resultados trimestrais × caso próprio (desvio > X% dispara revisão); atualização da série do RI e da aba de conflitos a cada trimestre.
- Remarcação mensal do preço justo e revisão da tese a cada catalisador.

---

### Matriz etapa × fonte × modelo × slide

| Etapa | Fonte principal | Modelo / bloco | Slide do deck |
|---|---|---|---|
| E0 | ANBIMA/B3, comunicados B3, plano (cláusulas de bloqueio e cessão) | Ficha de triagem | Sumário, papéis-alvo |
| E1 | Planilhas do RI, CVM, autos | Dados RI, Conflitos, Dados CVM | — |
| E2 | Reguladores, RI dos pares, ANBIMA | Premissas e cenários | Setor, concorrentes |
| E3 | RI, fatos relevantes, FRE | Histórico por segmento (autofinanciamento) | Overview, trajetória, crise |
| E4 | Série do RI resolvida | Segmentos (DRE gerencial), balanço, DFC, indicadores | Balanço, indicadores |
| E5 | Escrituras, termos, lista de credores | Termos do plano, papéis | Debêntures e CRIs/CRAs |
| E6 | Plano, decisões, materiais de eleição | Termos do plano, janela de negociação | Cronograma, opções, negociabilidade |
| E7 | Série do RI, plano (só comparação) | Segmentos, três demonstrações, FCFF, cascata, sanity check | Financials, capacidade de pagamento |
| E8 | Comps, curvas | Valuation e recovery, cenários | Valuation, recovery |
| E9 | PU ANBIMA/B3, curvas | Precificação do papel por rota | Cenários I e II, sensibilidades |
| E10 | — | Sensibilidades | Riscos, recomendação |
