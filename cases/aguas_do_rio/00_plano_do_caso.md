# Águas do Rio 1 e Águas do Rio 4: plano do caso

## Objetivo
Modelo de três demonstrações com FCFF, separado para cada SPE (Águas do Rio 1 e Águas do Rio 4), com histórico desde 2021 e projeção de 2026 até o fim da concessão (2056), sem perpetuidade. O objetivo é avaliar a capacidade de pagamento das debêntures e a alavancagem contra o covenant.

## Arquivos
| Arquivo | Conteúdo |
|---|---|
| `dados/aegea_fundamentos_e_planilhas_3t26.xlsx` | Planilha de fundamentos da Aegea (3T26). É a fonte de todo o histórico. |
| `modelos/build_aguas_do_rio_modelo.py` | Gerador do modelo (openpyxl, fórmulas vivas). |
| `modelos/Vision_Brazil_-_Aguas_do_Rio_1_e_4_modelo_v1.xlsx` | Modelo: abas Leia-me, Macro, Rio 1, Rio 4, Rio 1+4, Testes de custo e Fontes. |

## Fontes
- **Planilha de fundamentos Aegea 3T26.**
  - Operacional, DRE, balanço, DFC, capex e dívida.
  - Cronograma de amortizações (aba Amortizações).
- **ITR 3T26 e DFP 2025 das duas SPEs**, baixados da CVM/RAD (CVM 26735 e 26743). O catálogo de RI da Aegea só lista documentos até o 1T24. Das DFs saíram:
  - compra de água da CEDAE e o desconto de 24,13%;
  - o reajuste publicado em 01/11/2026;
  - a amortização da outorga;
  - os prejuízos fiscais;
  - o covenant.

## Metodologia (resumo)
- **Macro.** IPCA de 2026 = realizado jan–nov (BCB) × dez implícito; 2027 em diante = inflação implícita da curva B3 (TaxaSwap, curva IAS, 14/12/2026). CDI segue como premissa.
- **Volume.**
  - Economias faturadas (água e esgoto) crescem pelo CAGR de dez/24 a set/26.
  - Volume por economia fica constante no nível LTM 3T26.
  - 2022 e 2023 não são comparáveis por causa da revisão cadastral de 2024.
- **Receita.**
  - Receita = volume × tarifa média (9M26).
  - 2027: reajuste publicado de 14,24% (Rio 1) e 12,97% (Rio 4).
  - Depois de 2027: IPCA do ano anterior.
  - Cancelamentos, tributos, perdas e energia seguem o histórico, como pedido.
- **Receita de construção (ICPC 01).**
  - Projetada como capex ÷ (1 − margem de construção 9M26).
  - Custo de construção = capex.
  - O efeito no EBITDA é só a margem (~2% da receita de construção).
  - Os indicadores e o FCFF usam o **EBITDA ex-margem de construção**. O capex entra uma única vez, como saída de caixa.
- **Custos.** A aba "Testes de custo" traz as correlações (trimestral e anual) e o CV dos índices. Classificação adotada:
  - Compra de água CEDAE: R$/m³ produzido × IPCA. O desconto de jan–abr/26 entra só em 2026.
  - Energia: R$/m³ produzido × IPCA.
  - Serviços de terceiros ex-água, materiais e custo de concessão: % da ROL.
  - PECLD: % da receita direta.
  - Pessoal, locação e outros: fixos (9M26 anualizado) × IPCA.
- **Capex.**
  - Média 2024–9M26 em % da ROL até 2033 (meta de universalização).
  - Depois de 2033, só manutenção.
  - Manutenção (proxy) = amortização da infraestrutura existente (ex-outorga) ÷ ROL. O restante é expansão.
- **Dívida.**
  - Amortizações seguem o cronograma da Aegea.
  - Custo = IPCA + juro real implícito do 9M26.
  - Juros em caixa = % pago em caixa no 9M26 × custo nominal calibrado com o IPCA 12m de set/26. A correção monetária acima disso incorpora ao saldo.
- **Funding.** Sem novas captações projetadas. O déficit para manter o caixa mínimo aparece em "Necessidade de funding".
- **IR/CS.** 34%, com compensação de prejuízo fiscal limitada a 30% do lucro tributável.

## Horizonte e estabilização (v1)
- Projeção até 2056 (fim da concessão), sem valor terminal. Em 2056: intangível remanescente amortizado (reversão sem indenização), capital de giro liberado e todo o caixa distribuído.
- Crescimento das economias: CAGR histórico até 2033; converge linearmente para 0,5% a.a. até 2038.
- Capex: média 2024–9M26 (% da ROL) até 2033; converge para a manutenção (~4% da ROL) até 2038.
- Dívida: cronograma da Aegea até 2037; saldo 2038+ amortizado linearmente até 2046 (premissa).
- Dividendos: caixa acima do mínimo quando a DL/EBITDA do ano anterior é ≤ 3,5x.
- Custos e despesas: seção própria nas abas Rio 1 e Rio 4 (2. Premissas de custos e despesas), com índice e direcionador por linha; a DRE só puxa o resultado.

## Principais resultados (v1, IPCA da curva B3 de 14/12/2026)
| | 2026E | 2030E | 2033E | 2036E | 2040E |
|---|---|---|---|---|---|
| DL/EBITDA Rio 1 | 8,6x | 5,3x | 4,1x | 3,0x | 1,7x |
| DL/EBITDA Rio 4 | 6,0x | 5,5x | 4,9x | 4,2x | 2,6x |
| DL/EBITDA Rio 1+4 (covenant 4,0x) | 7,0x | 5,4x | 4,5x | 3,9x | 2,2x |
| ICSD Rio 1+4 | 0,59x | 0,47x | 0,51x | 1,07x | 1,33x |

Funding acumulado (aportes ou dívida nova para manter o caixa mínimo): Rio 1 R$ 4,3 bi e Rio 4 R$ 5,2 bi, concentrado em 2027–2035. Covenant consolidado atendido a partir de 2036. Dívida quitada em 2046.

## Pendências
- [x] IPCA: realizado até nov/26 (BCB) e inflação implícita da curva B3 (índice IPCA sintético, arquivo TaxaSwap de 14/12/2026).
- [ ] Validar o CDI (premissa; o DI futuro da B3 implica 13,5% a 14,5% a.a.).
- [ ] Validar o crescimento das economias contra as metas contratuais de universalização e a taxa de longo prazo (0,5% a.a.).
- [ ] Validar o prazo do saldo 2038+ da dívida (premissa: quitação linear até 2046) e a política de dividendos.
- [ ] Incluir os desembolsos das linhas BNDES ainda não sacadas (Rio 1 R$ 3,3 bi; Rio 4 R$ 4,8 bi), que devem cobrir boa parte do funding.
- [ ] Modelar o fim do desconto/take-or-pay com a CEDAE e a revisão tarifária ordinária.
- [ ] Usar a definição contratual de EBITDA e de dívida líquida do covenant (escritura).
- [ ] Detalhar o balanço das SPEs se houver mais informação.

## Comparação com a XP e previsões de RJ/RE (dez/2026)
- **`notas/xp_vs_modelo_vs_edital.md`:** compara o início de cobertura da XP (31/07/2026; cenários base e stress) com o modelo v1 e o Plano Referencial do edital.
  - A XP usa a curva de economias de água do edital: 3,815 mi em 2031, número idêntico ao do plano.
  - Margem de 57,6% em 2033, acima da margem média do próprio edital (45% e 37%).
  - Desconto da CEDAE mantido e capex 2026-33 de R$ 13,5 bi, contra R$ 18,9 bi no edital e R$ 16,2 bi no modelo.
  - EBITDA de 2033: R$ 9,5 bi na XP contra R$ 4,2 bi no modelo. DL/EBITDA de 2033: 1,1x contra 4,6x.
  - Aportes: R$ 2,3 bi na XP contra funding de ~R$ 9,5 bi no modelo.
- **`notas/recuperacao_judicial_extrajudicial.md`:** edital, contrato e planos não regulam RJ/RE da concessionária.
  - Só a falência decretada extingue a concessão (cl. 39.1.6 e 45; indenização à massa).
  - Mecanismos contratuais: caducidade por perda das condições econômicas (42.2.1), com indenização do saldo de financiamentos paga direto aos financiadores (42.8); intervenção (38); step-in dos financiadores para reestruturação financeira (15.4, 20.5, 20.10).
  - Nas dívidas (FRE), pedido de RJ/RE da SPE, da Rio Investimentos ou da Aegea é evento de vencimento antecipado (debêntures e BNDES).
- Aba `XP x Modelo` no modelo v1 (dados da XP em `modelos/xp_dados.py`; modelo e edital vinculados por fórmula).
- [ ] Obter a escritura completa: definição de ICSD (a XP mostra 1,42x em 2025 contra 1,12x no FRE), gatilhos de RJ/RE e prazos de cura.

## Deck de comitê (dez/2026)
- `deck/build_aguas_do_rio_deck.py` gera `deck/VisionBrazil_AguasDoRio_v1.pptx` no padrão Vision (template Alliança v5 fora do git, classes do deck Raízen).
- v1: seções 1-4 montadas (setor, marco regulatório, leilão da CEDAE, Aegea). Números da Aegea lidos da planilha de fundamentos 3T26.
- [ ] Validar com fonte primária: indicadores SNIS 2022 (84,9% / 56,0% / 52,2% / 37,8%), necessidade de investimento ABCON/KPMG, valores das desestatizações e o aumento de capital da Aegea de 2026 (até R$ 2,1 bi; Equipav 50,3%, GIC 35,7%, Itaúsa 14,0%).
- Seção 5 (Águas do Rio) montada: visão geral por bloco, metas, cadastro e inadimplência, regulação e reequilíbrio, edital × realizado.
- Seção 6 (análise financeira) montada: histórico, trimestral, dívida e amortização, projeção Vision, Vision × XP × edital.
- Seção 6 agora abre com metas e obrigações da concessão e um slide por KPI do edital × realizado (economias de água e esgoto, receita, capex, perdas, inadimplência, margem EBITDA) e a síntese, que saiu da seção 5. A confirmar: metas oficiais do Anexo III (o slide usa os Planos Referenciais) e a integralização do capital social mínimo.
- Seção 7 (debêntures) montada: emissões (SND), estrutura e garantias, covenants, preço ANBIMA de 24/12/2026 com taxa implícita.
- Sumário executivo (2 slides) antes da agenda.
- Seção 8 (cenários) montada: Vision × XP base × XP stress, fontes de funding, valor da concessão (DCF e múltiplos), recuperação na extinção (indenização estimada de bens reversíveis) e retorno por cenário a 60% do par.
- [ ] Confirmar: reajuste de nov/26 aprovado pela Agenersa (imprensa diz abaixo do pedido); decisão de ago/26 sobre o desconto CEDAE; queda do gatilho de alavancagem da Aegea (Itaú BBA).

- Deck v1 reestruturado no padrão do deck da Oncoclínicas (60 slides em 8 blocos com divisórias numeradas: setor, Aegea, Águas do Rio, o que aconteceu, edital × realizado, debêntures, secundário e cenários, projeções; edital × realizado só com gráficos; sem agenda, sumário ou divisórias de seção):
  overview Águas do Rio e Aegea, trajetória, estrutura acionária, edital × realizado, debêntures, financials
  (DRE, fluxo de caixa, valuation, balanço e indicadores a partir de `modelos/deck_modelo_dados.py`, gerado por
  `modelos/extrai_modelo_deck.py` de uma cópia recalculada do modelo v1), cenários e sensibilidade de aquisição
  (RIS414). No apêndice: uma página por emissão, concorrentes, portfólio Aegea, ficha, metas, leilão, setor e marco.
  A ordem dos slides é dada por `ORDEM` no builder. Fontes adicionais: apresentação institucional Aegea (nov/26),
  release e webcast 3T26, DFs set/26 (Aegea, Rio 1, Rio 4), FRE 2026 (Rio 1, Rio 4, Aegea).
  Correções: outorga 65/15/20 (FRE); covenant da Aegea ≤ 4,0x nas dívidas da holding (FRE Aegea, 3,78x em dez/25).
  Pendente: histórico de preço por série (só um dia de ANBIMA); percentuais de amortização das escrituras.
- Layout atualizado para o padrão das apresentações Vision de dez/26 (FIDC Distressed, Multi-Strategy Pipeline e
  Special Situations; cópias em referencias/privado/templates/layout_dez26): divisórias em duas faixas ("Seção N" +
  título), cards brancos com contorno, sombra e badge numerado, KPIs em faixa clara com valor em cima, subtítulo
  escuro e fonte no rodapé à esquerda. Implementado na classe `Deck` do builder (sobrescreve a do deck da Raízen).
- Slide "Análise de concorrentes" refeito no formato do deck da Oncoclínicas (colunas por empresa; DL/EBITDA, receita e
  EBITDA com margem, 2022-25 e LTM 3T26): Águas do Rio, Aegea (societário), Sabesp, Copasa e Sanepar. Dados da CVM em
  `modelos/concorrentes_dados.py`, gerado por `modelos/prep_concorrentes.py` (DFP 2023/2025 e ITR 2026, dados abertos).
- 30/12/26: Excel de suporte (VisionBrazil_AguasDoRio_v1_suporte.xlsx) gerado por deck/build_excel_suporte.py a partir do pptx: 45 abas, 46 gráficos nativos com dados e 39 tabelas, mais índice.
