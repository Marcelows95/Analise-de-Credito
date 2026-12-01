# Análise de Crédito Distressed: CRIs, CRAs e Debêntures

Base metodológica e, em seguida, sistema (agente) de análise de crédito para **aquisição de créditos estressados no mercado secundário**
de companhias abertas brasileiras em RJ, RE ou pré-reestruturação.

**Abordagem:** top-down (setor → companhia → capacidade de pagamento → estrutura e processo → instrumento) e precificação do papel por
(1) **recovery esperado em cenário de estresse** e (2) **novas condições do plano de recuperação**, com o modelo de precificação da Oncoclínicas como base.

## Documentos
| Arquivo | Conteúdo |
|---|---|
| [`docs/01_arcabouco_teorico.md`](docs/01_arcabouco_teorico.md) | Teoria: distressed, top-down, previsão de default (Z'', Merton), Lei 11.101/14.112, CRI/CRA/debêntures, valuation em distress, waterfall, fulcrum, recovery, precificação, bibliografia |
| [`docs/02_roteiro_analise.md`](docs/02_roteiro_analise.md) | Passo a passo E0–E12 com regras transversais de dados, objetivo, entradas, análises, saídas e gates (rev. 2, com as lições da Raízen) |
| [`docs/03_checklist_informacoes.md`](docs/03_checklist_informacoes.md) | O que coletar (público × autos via OAB × mercado × interno) e como enviar PDFs |
| [`docs/04_modelos.md`](docs/04_modelos.md) | Especificação do modelo financeiro (M1), do modelo de precificação (M2) e da triagem (M3) |
| [`docs/05_entregaveis.md`](docs/05_entregaveis.md) | Estrutura do deck de comitê, memo, ficha de triagem e monitoramento |
| [`docs/06_licoes_dos_casos.md`](docs/06_licoes_dos_casos.md) | Oncoclínicas, Alliança, Raízen (Polo): o que cada caso ensina |
| [`cases/raizen/00_plano_do_caso.md`](cases/raizen/00_plano_do_caso.md) | **Caso-base (Raízen, RE homologada):** roteiro E0–E10 aplicado, recovery e retorno |
| [`cases/raizen/modelos/`](cases/raizen/modelos/) | **`Vision_Brazil_-_Raizen_modelo_integrado_v2.xlsx` (modelo principal)**: uma aba vertical da companhia (histórico trimestral do RI desde 2023 por segmento, três demonstrações por entidade, FCFF) à dívida reestruturada por segmento, ao recovery e à precificação do papel no secundário, gerada por `build_raizen_modelo_integrado.py`. v1 (substituídos): `Vision_Brazil_-_Raizen_financial_model_v1.xlsx` no padrão Oncoclínicas/Alliança (Fin model, DCF, Capacidade de pagamento, Recovery e abas de suporte); `Aquisicao_Raizen_Opcao_A_v1.xlsx` no padrão CRI Itaú (precificação da Opção A); scripts geradores |
| [`cases/raizen/deck/`](cases/raizen/deck/) | `VisionBrazil_Raizen_v1.pptx`: deck de comitê no padrão Vision (Oncoclínicas v6 / Alliança v5), gerado por `build_raizen_deck.py` a partir dos modelos recalculados |
| [`ferramentas/cvm_demonstracoes.py`](ferramentas/cvm_demonstracoes.py) | Extrai DFP/ITR de qualquer companhia aberta dos dados abertos da CVM |
| [`cases/americanas/00_plano_do_caso.md`](cases/americanas/00_plano_do_caso.md) | Próximo caso: backtest de uma RJ com desfecho conhecido |

## Material confidencial
Decks, modelos, cartas e PDFs dos autos **não** são versionados. Use `referencias/privado/` (ignorado pelo git). O gerador do modelo Raízen usa o modelo Alliança v7 como template em `referencias/privado/templates/`.

## Roadmap
1. ✅ Roteiro, arcabouço teórico, especificação de modelos e entregáveis (este commit).
2. ⏸️ Caso Raízen (em pausa: papéis bloqueados na B3 durante a eleição e a implementação): modelo integrado v2 com histórico do RI, deck v1.
3. 🔄 Caso Americanas: backtest D1–D6 com o roteiro revisado (rev. 2).
4. ⏳ Calibrar o roteiro com o backtest e com novos casos.
5. ⏳ Desenhar o agente: um módulo por etapa, com contratos de entrada e saída, gates com aprovação humana e geração automática de modelos e deck.
