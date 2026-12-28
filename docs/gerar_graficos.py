"""Gráficos do README, calculados do modelo de reports/Analise_de_Vendas.pbix.

pip install -r docs/requirements.txt
python docs/gerar_graficos.py
"""

from pathlib import Path

import matplotlib.pyplot as plt
import pandas as pd
from pbixray import PBIXRay

RAIZ = Path(__file__).resolve().parent.parent
SAIDA = RAIZ / "docs"
AZUL, CINZA, TINTA, TINTA_SUAVE, VERMELHO = "#2a78d6", "#b9b8b2", "#0b0b0b", "#52514e", "#c2410c"
plt.rcParams["text.parse_math"] = False  # "$" é cifrão, não fórmula


def br(valor: float, casas: int = 1) -> str:
    return f"{valor:,.{casas}f}".replace(",", "_").replace(".", ",").replace("_", ".")


def salvar(fig, nome: str, titulo: str, subtitulo: str, nota: str) -> None:
    """Aplica título, subtítulo e fonte no mesmo lugar em todos os gráficos e salva o PNG."""
    altura = fig.get_figheight()
    fig.get_layout_engine().set(rect=(0, 0.42 / altura, 1, 1 - 1.3 / altura))
    fig.text(0.015, 1 - 0.14 / altura, titulo, va="top", fontsize=14, fontweight="bold", color=TINTA)
    fig.text(0.015, 1 - 0.48 / altura, subtitulo, va="top", fontsize=10.5, color=TINTA_SUAVE)
    fig.text(0.015, 0.12 / altura, nota, fontsize=8.5, color=TINTA_SUAVE)
    fig.savefig(SAIDA / f"{nome}.png", dpi=150, facecolor="white")
    plt.close(fig)


def limpar(ax, eixo_valor: str) -> None:
    """Remove o eixo de valores (os números já estão nas marcas) e as bordas."""
    getattr(ax, f"{eixo_valor}axis").set_visible(False)
    ax.spines[["top", "right", "left", "bottom"]].set_visible(False)
    ax.tick_params(length=0, labelsize=10)


def barras_h(ax, nomes, valores, rotulos, cores, folga: float = 1.3) -> None:
    marcas = ax.barh(list(nomes), list(valores), color=cores, height=0.66)
    ax.bar_label(marcas, rotulos, padding=5, fontsize=10, color=TINTA)
    ax.invert_yaxis()
    ax.set_xlim(0, max(valores) * folga)
    limpar(ax, "x")


def barras_v(ax, nomes, valores, rotulos, cores, folga: float = 1.18) -> None:
    marcas = ax.bar(list(nomes), list(valores), color=cores, width=0.68)
    ax.bar_label(marcas, rotulos, padding=3, fontsize=9.5, color=TINTA)
    ax.set_ylim(0, max(valores) * folga)
    limpar(ax, "y")

META = 20
FONTE = "Fonte: modelo de reports/Analise_de_Vendas.pbix. Margem = (venda − custo) ÷ venda."


def carregar() -> pd.DataFrame:
    modelo = PBIXRay(str(RAIZ / "reports" / "Analise_de_Vendas.pbix"))
    df = modelo.get_table("Vendas").merge(modelo.get_table("Produtos"), on="ID do Produto", validate="many_to_one")
    df["Categorias"] = df["Categorias"].replace({"Intima": "Íntima"})
    df["venda"] = df["Valor de Venda"].astype(float)
    df["custo"] = df["Custo"].astype(float) * df["Unidades"].astype(float)
    return df


def margem(df: pd.DataFrame, coluna: str) -> pd.DataFrame:
    tabela = df.groupby(coluna)[["venda", "custo"]].sum()
    tabela["margem"] = (1 - tabela["custo"] / tabela["venda"]).round(6) * 100  # evita −0 por ponto flutuante
    tabela["parte"] = tabela["venda"] / tabela["venda"].sum() * 100
    return tabela.sort_values("margem", ascending=False)


def margem_por(df: pd.DataFrame, coluna: str, nome: str, titulo: str, subtitulo: str) -> None:
    tabela = margem(df, coluna)
    fig, ax = plt.subplots(figsize=(9.5, 0.55 * len(tabela) + 1.9), layout="constrained")
    ax.barh(tabela.index, tabela["margem"], height=0.62,
            color=[AZUL if m >= META else CINZA if m >= 0 else VERMELHO for m in tabela["margem"]])
    for i, linha in enumerate(tabela.itertuples()):
        ax.text(max(linha.margem, META) + 2, i, f"{br(linha.margem)}%  ({br(linha.parte)}% das vendas)".replace("-", "−"),
                va="center", fontsize=10, color=TINTA)
    ax.plot([META, META], [-0.45, len(tabela) - 0.5], color=TINTA_SUAVE, linestyle="--", linewidth=1.1)
    ax.text(META, -0.62, "meta 20%", ha="center", fontsize=9, color=TINTA_SUAVE)
    ax.axvline(0, color=CINZA, linewidth=0.8)
    ax.set_xlim(tabela["margem"].min() - 5, tabela["margem"].max() + 45)
    ax.set_ylim(len(tabela) - 0.5, -0.9)
    limpar(ax, "x")
    salvar(fig, nome, titulo, subtitulo, FONTE)


def produtos(df: pd.DataFrame) -> None:
    tabela = margem(df, "ID do Produto")
    faixa = pd.cut(tabela["margem"], [float("-inf"), 0, META, float("inf")], right=False,
                   labels=["Prejuízo", "Abaixo da meta", "Na meta ou acima"])
    contagem = faixa.value_counts().reindex(["Na meta ou acima", "Abaixo da meta", "Prejuízo"])
    perda = -(tabela["venda"] - tabela["custo"])[tabela["margem"] < 0].sum()
    fig, ax = plt.subplots(figsize=(9, 3.4), layout="constrained")
    barras_h(ax, contagem.index, contagem, [f"{v}  ({br(v / len(tabela) * 100)}%)" for v in contagem],
             [AZUL, CINZA, VERMELHO])
    salvar(fig, "produtos_margem", "Metade dos produtos dá prejuízo",
           f"{len(tabela)} produtos vendidos. Os que dão prejuízo consomem {br(perda / 1e3, 0)} mil de margem", FONTE)


def main() -> None:
    plt.switch_backend("Agg")
    df = carregar()
    margem_por(df, "Categorias", "margem_categoria", "Só a categoria Social passa da meta de margem",
               "Margem por categoria de produto")
    margem_por(df, "Fabricante", "margem_fabricante", "Um fabricante sustenta o resultado; três vendem com prejuízo",
               "Margem por fabricante")
    produtos(df)


if __name__ == "__main__":
    main()
