# Dashboard Executivo de Análise de Vendas no Power BI: Medidas DAX, Formatação Semafórica, Tema JSON e Arquitetura de Interações

![Power BI](https://img.shields.io/badge/Microsoft_Power_BI-Desktop_(PBIR)-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)
![DAX](https://img.shields.io/badge/DAX-Medidas_%26_Sem%C3%A1foros_Din%C3%A2micos-0F766E?style=for-the-badge)
![UX/UI](https://img.shields.io/badge/BI_UX-Cross--Filtering_%26_Tema_JSON-2563EB?style=for-the-badge)

> Refatoração completa de um relatório legado de **Análise de Vendas no Microsoft Power BI Desktop (`.pbix`)**, transformando visuais desconexos em um **painel executivo de alta densidade informacional**, com novas medidas **DAX**, formatação condicional semafórica dinâmica contra metas de margem e crescimento anual (*YoY*), tema JSON padronizado, interações cruzadas (*Cross-Filtering*) e governança de filtros globais.

---

## Arquivos Essenciais do Projeto

O projeto é o arquivo `.pbix` em `reports/`. Os arquivos `.html` em `src/` são apenas a fonte da documentação em PDF. Os scripts de `src/` foram escritos para a estrutura de pastas original e devem ser executados a partir da raiz do repositório, ajustando os caminhos se necessário.

| Arquivo | O que é |
| :--- | :--- |
| [`reports/Analise_de_Vendas.pbix`](reports/Analise_de_Vendas.pbix) | **Dashboard final**: abre direto no Power BI Desktop, com modelo, medidas DAX e visuais. |
| [`original/Analise_de_Vendas_Original.pbix`](original/Analise_de_Vendas_Original.pbix) | Relatório de partida, para comparar o antes e o depois. |
| [`original/layout_original.json e diagram_original.json`](original/layout_original.json) | Layout e diagrama do modelo do relatório original, extraídos do `.pbix`. |
| [`theme/Tema_Corporativo.json`](theme/Tema_Corporativo.json) | Tema de cores e tipografia importado no Power BI. |
| [`src/construir_layout_pbix.ps1 e src/construir_pbir.ps1`](src/construir_layout_pbix.ps1) | Scripts que montam o layout dos visuais do relatório evoluído. |
| [`src/layout_gerado.json`](src/layout_gerado.json) | Layout dos visuais gerado por esses scripts. |
| [`docs/Documentacao_Tecnica_PowerBI_Analise_Vendas.pdf`](docs/Documentacao_Tecnica_PowerBI_Analise_Vendas.pdf) | Documentação completa: medidas DAX, escolha dos visuais, interações e filtros. |

---

## Sumário

1. [Problema de Negócio e Diagnóstico Antes vs. Depois](#1-problema-de-negócio-e-diagnóstico-antes-vs-depois)
2. [Engenharia DAX e Arquitetura Visual (Didático)](#2-engenharia-dax-e-arquitetura-visual-didático)
3. [Comparativo Visual: Relatório Legado vs. Painel Evoluído](#3-comparativo-visual-relatório-legado-vs-painel-evoluído)
4. [Estrutura do Repositório](#4-estrutura-do-repositório)
5. [Como Abrir e Explorar o Projeto](#5-como-abrir-e-explorar-o-projeto)
6. [Documentação Técnica Anexa (PDF)](#6-documentação-técnica-anexa-pdf)
7. [Competências Demonstradas](#7-competências-demonstradas)

---

## 1. Problema de Negócio e Diagnóstico Antes vs. Depois

Gestores comerciais precisam bater o olho em um painel de vendas e identificar em segundos: **faturamento acumulado, volume vendido, ticket médio, crescimento ano contra ano (YoY), aderência à meta de margem, sazonalidade mensal, mix por categoria e quais produtos puxam ou destroem a rentabilidade**.

O arquivo original ([`original/Analise_de_Vendas_Original.pbix`](original/Analise_de_Vendas_Original.pbix)) apresentava limitações comuns em relatórios iniciais: ausência de hierarquia visual clara (padrão de leitura em Z), falta de medida de ticket médio por item, ausência de sinalização visual imediata para desvios de meta de margem e uso de *cross-highlighting* padrão que dificultava a leitura proporcional em séries temporais.

O relatório evoluído ([`reports/Analise_de_Vendas.pbix`](reports/Analise_de_Vendas.pbix)) redesenha toda a experiência analítica seguindo padrões corporativos de UX para BI.

---

## 2. Engenharia DAX e Arquitetura Visual (Didático)

```mermaid
flowchart TD
    MODEL[("Modelo Semântico Power BI<br/>Fato Vendas + Dimensões + Tabela Métricas")]
    DAX1["m. Valor Médio<br/>DIVIDE([Valor de Venda], [Quantidade de Itens], 0)"]
    DAX2["n. Cor Crescimento A.A.<br/>Semáforo Dinâmico YoY (#00875A / #C92A2A)"]
    DAX3["o. Cor Margem vs Meta & p. Cor Fundo Margem<br/>Contraste Acessível Texto + Célula"]
    THEME["Tema_Corporativo.json<br/>Paleta Institucional, Tipografia e Bordas"]
    UX["Arquitetura Visual em Z + Cross-Filtering Total<br/>KPI Cards → Série Temporal / Histograma / Donut → Matriz Ordenada"]

    MODEL --> DAX1 & DAX2 & DAX3
    DAX1 & DAX2 & DAX3 --> UX
    THEME --> UX
```

### 2.1. Medidas DAX Criadas na Tabela Dedicada `Métricas`

| Medida DAX | Expressão | Papel Técnico e Analítico |
| :--- | :--- | :--- |
| **`m. Valor Médio`** | `DIVIDE([a. Valor de Venda], [b. Quantidade de Itens], 0)` | Calcula o preço/valor médio por unidade vendida tratando divisão por zero de forma nativa no motor VertiPaq (superior a `IF(denom=0, ...)` por evitar dupla avaliação de subárvore). |
| **`n. Cor Crescimento A.A.`** | `IF([i. Crescimento de Venda A.A.] >= 0, "#00875A", "#C92A2A")` | Retorna código hexadecimal dinâmico (*Field Value Formatting*) para destacar instantaneamente expansão (`verde escuro`) ou retração (`vermelho escuro`) anual. |
| **`o. Cor Margem vs Meta`** | `IF([k. Margem] >= [l. Meta de Margem], "#00875A", "#C92A2A")` | Cor semafórica de primeiro plano para comparação direta entre margem realizada e meta estipulada. |
| **`p. Cor Fundo Margem`** | `IF([k. Margem] >= [l. Meta de Margem], "#E6F4EA", "#FCE8E6")` | Cor suave pastel para o fundo da célula na tabela detalhada, preservando legibilidade máxima sem poluição visual. |

### 2.2. *Cross-Filtering* vs. *Cross-Highlighting* e Filtros Globais
- **Por que alterar interações para *Cross-Filter*?** No comportamento padrão do Power BI (*Cross-Highlight*), clicar em uma categoria pequena (ex.: *Infantil*) mantém a escala total do eixo Y do gráfico geral e pinta apenas uma fatia minúscula na base das barras, tornando impossível enxergar a tendência sazonal daquela categoria. Ao configurar **filtragem cruzada real (*Cross-Filter*)** entre todos os visuais, os eixos reescalam dinamicamente para revelar a curva exata do segmento clicado.
- **Bloco de Filtros em Todas as Páginas**: dimensões estratégicas de corte ficam padronizadas no painel *Filters on all pages*, garantindo persistência de contexto.

---

## 3. Comparativo Visual: Relatório Legado vs. Painel Evoluído

| Antes — Relatório Original (`v1`) | Depois — Painel Evoluído (Filtro Temporal: 2015) |
| :---: | :---: |
| ![Relatório Original](prints/01_relatorio_original_v1.jpg) | ![Painel Evoluído 2015](prints/02_relatorio_evoluido_filtro_ano2015.jpg) |

### Prova de Interação Cruzada entre Visuais e Painel de Filtros Globais (Categoria: Infantil)
![Interação Categoria Infantil](prints/03_relatorio_evoluido_filtro_infantil_filtros_globais.jpg)

---

## 4. Estrutura do Repositório

```text
power-bi-analise-vendas/
├── README.md                                                     # Documentação técnica, DAX e arquitetura UX
├── assets/
│   └── logo_infnet_pbi.png                                       # Ativo visual do cabeçalho executivo
├── docs/
│   └── Documentacao_Tecnica_PowerBI_Analise_Vendas.pdf           # Relatório técnico completo com decisões de design e evidências
├── original/
│   ├── Analise_de_Vendas_Original.pbix                           # Arquivo .pbix legado original para comparação antes/depois
│   ├── layout_original.json                                      # Layout dos visuais do relatório original
│   └── diagram_original.json                                     # Diagrama do modelo do relatório original
├── prints/                                                       # Capturas de tela comparativas e testes de interação cruzada
├── reports/
│   └── Analise_de_Vendas.pbix                                    # Dashboard executivo final evoluído no Power BI Desktop
├── src/
│   ├── construir_layout_pbix.ps1                                 # Monta o layout dos visuais do relatório evoluído
│   ├── construir_pbir.ps1                                        # Gera as definições de página e visuais (formato PBIR)
│   ├── layout_gerado.json                                        # Layout dos visuais gerado pelos scripts
│   └── relatorio_documentacao_powerbi.html                       # Código-fonte HTML da documentação técnica
└── theme/
    └── Tema_Corporativo.json                                     # Tema JSON customizado importado no Power BI
```

---

## 5. Como Abrir e Explorar o Projeto

1. Instale o **Microsoft Power BI Desktop** (versão recente compatível com formato PBIR).
2. Abra [`reports/Analise_de_Vendas.pbix`](reports/Analise_de_Vendas.pbix).
3. Clique em qualquer ano na evolução temporal ou fatia de categoria para testar o redimensionamento dinâmico por *Cross-Filtering* e observe a formatação semafórica da tabela detalhada ordenada por Valor de Venda.
4. Opcionalmente, abra [`original/Analise_de_Vendas_Original.pbix`](original/Analise_de_Vendas_Original.pbix) lado a lado para comparar a evolução estrutural.

---

## 6. Documentação Técnica Anexa (PDF)

- 📄 [**Documentacao_Tecnica_PowerBI_Analise_Vendas.pdf**](docs/Documentacao_Tecnica_PowerBI_Analise_Vendas.pdf) — Documentação passo a passo das medidas DAX, escolhas de gráficos para evolução/distribuição/composição, matriz de interações e paleta cromática.

---

## 7. Competências Demonstradas

- Desenvolvimento de medidas **DAX** e formatação condicional baseada em expressões (*Field Value*).
- Arquitetura de **UX/UI para Dashboards Executivos** (hierarquia em Z, temas JSON corporativos, *Cross-Filtering* e governança do painel de filtros).
- Refatoração orientada a negócios de relatórios legados no **Power BI Desktop**.

---

### Contexto Acadêmico e Autoria

Projeto desenvolvido na graduação em **Engenharia de Dados — Instituto Infnet** (disciplina de *Visualização de Dados e Dashboards com Power BI*).

- **Autor:** [@moraescodecase](https://github.com/moraescodecase)
