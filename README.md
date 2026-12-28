# Painel de vendas e margem no Power BI: antes e depois

![Power BI](https://img.shields.io/badge/Power%20BI-Desktop-F2C811?logo=powerbi&logoColor=black)
![DAX](https://img.shields.io/badge/DAX-medidas-0F766E)
![Design](https://img.shields.io/badge/Design-tema%20JSON-2563EB)

Redesenho de um relatório de vendas no **Power BI**. O original mostrava totais; o novo mostra se cada categoria, fabricante e produto atinge a meta de margem de 20%.

Desenvolvido na graduação em Engenharia de Dados da faculdade **Infnet**.

![Painel depois do redesenho](docs/painel_depois.png)

| 122.051 | 5,88 milhões | 12,9% | 317 de 634 |
|:---:|:---:|:---:|:---:|
| itens vendidos | em vendas | margem (meta: 20%) | produtos com prejuízo |

## Problema de negócio

Quem gerencia vendas precisa saber, em poucos segundos:

- As vendas dão a margem esperada?
- Quais categorias e fabricantes puxam o resultado para baixo?
- Quais produtos precisam de atenção?

## Antes e depois

![Relatório original](docs/painel_antes.png)

| | Antes | Depois |
|---|---|---|
| **Indicadores principais** | Só na linha de total da tabela | Cinco cartões no topo |
| **Margem** | Não aparecia | Comparada à meta, com cor verde ou vermelha |
| **Fabricantes** | Gráfico de radar, difícil de comparar | Filtro em todas as páginas |
| **Evolução** | Tabela por ano | Gráfico de vendas e margem |
| **Produtos** | Não apareciam | Tabela ordenada por venda |

## Principais resultados

### Só a categoria Social passa da meta

Ela responde por 84% das vendas, com margem de 20,5%. As outras três são vendidas abaixo do custo.

![Margem por categoria](docs/margem_categoria.png)

### Um fabricante sustenta o resultado

A FashionStore tem metade das vendas e margem de 36,1%. Florenza, AlecrimStore e Aliqui dão prejuízo.

![Margem por fabricante](docs/margem_fabricante.png)

### Metade dos produtos dá prejuízo

São 317 produtos vendidos abaixo do custo. Juntos, eles consomem 820 mil de margem, mais do que o lucro total de 760 mil.

![Produtos por faixa de margem](docs/produtos_margem.png)

## Como foi feito

```mermaid
flowchart LR
    A[Relatório original] --> B[Novas medidas DAX]
    A --> C[Tema de cores]
    B --> D[Novo layout]
    C --> D
    D --> E[Filtros entre<br/>os visuais]
    E --> F[Painel final]
```

**Medidas criadas:**

| Medida | Para que serve |
|---|---|
| `m. Valor Médio` | Valor médio por item, com `DIVIDE` para evitar erro de divisão por zero |
| `n. Cor Crescimento A.A.` | Verde quando a venda cresce sobre o ano anterior, vermelho quando cai |
| `o. Cor Margem vs Meta` | Cor do texto conforme a meta de margem |
| `p. Cor Fundo Margem` | Cor de fundo da célula na tabela de produtos |

**Filtrar em vez de destacar:** por padrão, clicar em uma categoria só realça uma parte das barras. O painel foi configurado para filtrar todos os visuais, e assim a escala se ajusta à seleção. Abaixo, o resultado do clique em Infantil:

![Painel filtrado pela categoria Infantil](docs/painel_filtro_infantil.png)

## Limitações

- O volume é muito desigual: de 2001 a 2014 são cerca de 380 itens por ano, contra 78.320 em 2015. Por isso, o crescimento anual exibido em 2015 (mais de 11.000%) não tem leitura de negócio.
- A base é de exercício e não informa a moeda.
- A margem usa um custo fixo por produto para todos os anos.

## Estrutura do repositório

| Pasta | Conteúdo |
|---|---|
| `reports/` | Painel final (`.pbix`) |
| `original/` | Relatório de partida, para comparação |
| `theme/` | Tema de cores em JSON |
| `src/` | Scripts em PowerShell que montaram o layout |
| `assets/` | Logotipo usado no cabeçalho |
| `docs/` | Imagens deste README e o script que gera os gráficos |

## Como abrir

Abra `reports/Analise_de_Vendas.pbix` no Power BI Desktop. Os dados já estão no arquivo.

Os scripts de `src/` registram como o layout foi montado e usam caminhos da máquina original.

**Refazer os gráficos:** o script lê o próprio `.pbix`.

```bash
pip install -r docs/requirements.txt
python docs/gerar_graficos.py
```

## Outros projetos

- [Competitividade no setor aéreo com Power BI e SSRS (ANAC, 2024)](https://github.com/moraescodecase/power-bi-ssrs-competitividade-aviacao)
- [Relatório paginado de pedidos de venda (SSRS)](https://github.com/moraescodecase/ssrs-relatorio-pedidos-venda-adventureworks)
- [Data Warehouse e BI de vendas de ponta a ponta (SSIS, SSAS e SSRS)](https://github.com/moraescodecase/ETL_AdventureWorks_DW)

## Autor

João Paulo Moraes, [@moraescodecase](https://github.com/moraescodecase)
