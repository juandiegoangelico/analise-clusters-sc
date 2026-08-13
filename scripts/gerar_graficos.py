# -*- coding: utf-8 -*-
"""Gera os gráficos (PNG) usados no relatório Word, a partir dos artefatos
já calculados por analise_clusters_sc.py."""
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 11,
    "axes.spines.top": False,
    "axes.spines.right": False,
})

import os
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # raiz do repositório
PROCESSED = os.path.join(BASE_DIR, "data", "processed")
OUT = os.path.join(BASE_DIR, "figures")
os.makedirs(OUT, exist_ok=True)
CORES = ["#2E5C8A", "#C0392B", "#27884B", "#8E44AD"]

# 1) Cotovelo + Silhueta
tabela_k = pd.read_csv(f"{PROCESSED}/escolha_k.csv")

fig, ax1 = plt.subplots(figsize=(7.5, 4.2))
ax1.plot(tabela_k["k"], tabela_k["inercia_wcss"], "o-", color=CORES[0], linewidth=2, label="Inércia (WCSS)")
ax1.set_xlabel("Número de clusters (K)")
ax1.set_ylabel("Inércia (WCSS)", color=CORES[0])
ax1.tick_params(axis="y", labelcolor=CORES[0])
ax1.axvline(3, color="gray", linestyle="--", linewidth=1, alpha=0.7)

ax2 = ax1.twinx()
ax2.plot(tabela_k["k"], tabela_k["silhueta_media"], "s-", color=CORES[1], linewidth=2, label="Silhueta média")
ax2.set_ylabel("Coeficiente de Silhueta médio", color=CORES[1])
ax2.tick_params(axis="y", labelcolor=CORES[1])

plt.title("Método do Cotovelo e Coeficiente de Silhueta — Escolha de K")
fig.tight_layout()
plt.savefig(f"{OUT}/fig_elbow_silhueta.png", dpi=180)
plt.close()

# 2) Dispersão PCA colorida por cluster
df = pd.read_csv(f"{PROCESSED}/dados_limpos_com_clusters.csv")
nomes_cluster = {0: "Pequeno porte / renda mais baixa",
                  1: "Polos urbanos consolidados",
                  2: "Cidades médias em consolidação"}
df["nome_cluster"] = df["cluster_kmeans"].map(nomes_cluster)

fig, ax = plt.subplots(figsize=(7.5, 5.5))
for i, (cl, grp) in enumerate(df.groupby("cluster_kmeans")):
    ax.scatter(grp["pca_1"], grp["pca_2"], s=28, alpha=0.75, color=CORES[cl],
               label=f"Cluster {cl} — {nomes_cluster[cl]} (n={len(grp)})")
for _, row in df.nlargest(6, "populacao_2022").iterrows():
    ax.annotate(row["municipio"], (row["pca_1"], row["pca_2"]), fontsize=8,
                xytext=(4, 4), textcoords="offset points")
ax.set_xlabel("Componente Principal 1")
ax.set_ylabel("Componente Principal 2")
ax.set_title("Municípios de SC no espaço das duas primeiras componentes principais")
ax.legend(loc="upper left", fontsize=8.5, framealpha=0.9)
fig.tight_layout()
plt.savefig(f"{OUT}/fig_pca_clusters.png", dpi=180)
plt.close()

# 3) Perfil dos clusters (radar-like: barras agrupadas padronizadas)
perfil = pd.read_csv(f"{PROCESSED}/perfil_clusters.csv", index_col=0)
vars_plot = ["PIB per capita (R$)", "Densidade populacional (hab/km²)",
             "Salário médio (salários mínimos)", "% da população ocupada",
             "Renda média (R$)", "IDHM", "IDEB médio (Iniciais/Finais/Médio)"]
z = (perfil[vars_plot] - perfil[vars_plot].mean()) / perfil[vars_plot].std()

fig, ax = plt.subplots(figsize=(9, 5))
x = range(len(vars_plot))
width = 0.25
for i, cl in enumerate(z.index):
    ax.bar([p + i * width for p in x], z.loc[cl], width=width, color=CORES[cl],
           label=f"Cluster {cl} (n={int(perfil.loc[cl, 'Nº de municípios'])})")
ax.axhline(0, color="black", linewidth=0.8)
ax.set_xticks([p + width for p in x])
ax.set_xticklabels(vars_plot, rotation=30, ha="right", fontsize=8.5)
ax.set_ylabel("Desvio padrão em relação à média geral dos clusters")
ax.set_title("Perfil relativo dos clusters (variáveis padronizadas)")
ax.legend(fontsize=9)
fig.tight_layout()
plt.savefig(f"{OUT}/fig_perfil_clusters.png", dpi=180)
plt.close()

# 4) Distribuição do IDHM por cluster (boxplot)
fig, ax = plt.subplots(figsize=(7, 4.5))
data = [df.loc[df["cluster_kmeans"] == c, "idhm"].dropna() for c in sorted(df["cluster_kmeans"].unique())]
bp = ax.boxplot(data, patch_artist=True, labels=[f"Cluster {c}" for c in sorted(df["cluster_kmeans"].unique())])
for patch, c in zip(bp["boxes"], sorted(df["cluster_kmeans"].unique())):
    patch.set_facecolor(CORES[c])
    patch.set_alpha(0.6)
ax.set_ylabel("IDHM")
ax.set_title("Distribuição do IDHM por cluster")
fig.tight_layout()
plt.savefig(f"{OUT}/fig_boxplot_idhm.png", dpi=180)
plt.close()

# 5) Mapa de calor de correlação
corr = pd.read_csv(f"{PROCESSED}/matriz_correlacao.csv", index_col=0)
fig, ax = plt.subplots(figsize=(8.5, 7.5))
im = ax.imshow(corr.values, cmap="RdBu_r", vmin=-1, vmax=1)
ax.set_xticks(range(len(corr.columns)))
ax.set_xticklabels(corr.columns, rotation=60, ha="right", fontsize=7.5)
ax.set_yticks(range(len(corr.index)))
ax.set_yticklabels(corr.index, fontsize=7.5)
for i in range(len(corr.index)):
    for j in range(len(corr.columns)):
        ax.text(j, i, f"{corr.values[i, j]:.1f}", ha="center", va="center", fontsize=6)
plt.colorbar(im, ax=ax, shrink=0.8, label="Correlação de Pearson")
ax.set_title("Matriz de correlação entre indicadores socioeconômicos")
fig.tight_layout()
plt.savefig(f"{OUT}/fig_correlacao.png", dpi=180)
plt.close()

print("Gráficos gerados com sucesso.")
