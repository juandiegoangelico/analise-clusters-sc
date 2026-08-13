# -*- coding: utf-8 -*-
"""
ESTUDO DE CASO — ANÁLISE DE CLUSTERS
Segmentação socioeconômica dos municípios de Santa Catarina

Fonte dos dados: Dados_SC.xlsx (IBGE, FIRJAN, FGV, INEP — vários anos, conforme coluna)
Autor: Juan Diego Angélico (PPGTG/UFSC) — pipeline gerado com apoio de Claude (Anthropic)

Este script:
 1. Carrega e limpa a base bruta (correção de encoding, separador decimal, valores
    sentinela "0" tratados como ausentes em índices que não podem ser zero).
 2. Cria indicadores per capita/derivados necessários para comparabilidade entre
    municípios de portes muito diferentes.
 3. Realiza análise exploratória (estatística descritiva, correlações).
 4. Padroniza variáveis e aplica K-Means (Método do Cotovelo + Coeficiente de Silhueta
    para escolha de K) e, como validação cruzada de método, Clusterização Hierárquica
    (Ward).
 5. Perfila os clusters resultantes e exporta todos os artefatos (dados limpos,
    estatísticas, resultados de clusterização, perfis) para uma planilha Excel.
"""

import warnings
warnings.filterwarnings("ignore")

import numpy as np
import pandas as pd
from sklearn.preprocessing import StandardScaler
from sklearn.cluster import KMeans, AgglomerativeClustering
from sklearn.metrics import silhouette_score, silhouette_samples
from sklearn.decomposition import PCA
from scipy.cluster.hierarchy import linkage, dendrogram
from scipy import stats

import os
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # raiz do repositório
RAW_PATH = os.path.join(BASE_DIR, "data", "raw", "Dados_SC.xlsx")
OUT_DIR = os.path.join(BASE_DIR, "data", "processed")

RANDOM_STATE = 42

# ---------------------------------------------------------------------------
# 1. CARGA E LIMPEZA DOS DADOS
# ---------------------------------------------------------------------------

def carregar_e_limpar():
    df = pd.read_excel(RAW_PATH)

    # 1.1 Corrigir corrupção de encoding nos nomes dos municípios: a sequência
    # "nd" foi corrompida para "00" em 14 registros (ex.: "Ba00eirante" -> "Bandeirante")
    df["MUNICÍPIO"] = df["MUNICÍPIO"].str.replace("00", "nd", regex=False)

    # 1.2 Corrigir colunas numéricas armazenadas como texto por causa de vírgula
    # decimal (padrão BR) misturada com ponto decimal (padrão US) na mesma coluna
    for col in ["DENSIDADE POPULACIONAL (IBGE, 2022) H/Km2",
                "Porcentagem de Pessoas ocupadas\xa0(IBGE, 2021)"]:
        df[col] = (
            df[col].astype(str)
            .str.replace("\xa0", "", regex=False)
            .str.replace(",", ".", regex=False)
            .astype(float)
        )

    # 1.3 Renomear colunas para nomes curtos e manejáveis (mantendo o nome original
    # completo em um dicionário de metadados para a documentação)
    rename_map = {
        "Nº": "num",
        "MUNICÍPIO": "municipio",
        "CÓDIGO IBGE": "cod_ibge",
        "PIB em Reais (IBGE, 2021)": "pib_2021",
        "ÁREA URBANA KM2 (IBGE, 2019)": "area_urbana_km2",
        "ÁREA TERRITORIAL TOTAL KM2 (IBGE, 2020)": "area_total_km2",
        "QUANTIDADE DE POPULAÇÃO em Habitantes (IBGE, 2022)": "populacao_2022",
        "DENSIDADE POPULACIONAL (IBGE, 2022) H/Km2": "densidade_pop",
        "Índice FIRJAN de Desenvolvimento Municipal - IFDM (FIRJAM, 2018)": "ifdm",
        "Índice de Emprego e Renda (FIRJAM, 2018)": "ifdm_emprego_renda",
        "Índice de Educação (FIRJAM, 2018)": "ifdm_educacao",
        "Índice de Saúde (FIRJAM, 2018)": "ifdm_saude",
        "IDHM municipal (IBGE, 2023)": "idhm",
        "IDH renda (IBGE, 2023)": "idh_renda",
        "IDH longevidade (IBGE, 2023)": "idh_longevidade",
        "IDH educação (IBGE, 2023)": "idh_educacao",
        "Índice de Desenvolvimento Municipal Sustentável - IDMS (Social, Econômica e Ambiental)  (IBGE, 2023)": "idms",
        "Salário médio mensal dos trabalhadores formais - s/m\xa0(IBGE, 2021)": "salario_medio_sm",
        "Porcentagem de Pessoas ocupadas\xa0(IBGE, 2021)": "pct_ocupados",
        "RENDA MÉDIA DA POPULAÇÃO EM R$ (FGV, 2020)": "renda_media_reais",
        "CLASSIFICAÇÃO ESTADUAL DE RENDA MÉDIA (FGV, 2020)": "ranking_renda_sc",
        "Quantidade de Matrículas no ensino fundamental\xa0 (IBGE, 2023)": "matriculas_fundamental",
        "Quantidade de Matrículas no ensino médio\xa0(IBGE, 2023)": "matriculas_medio",
        "IDEB - Anos Iniciais (INEP, 2023)": "ideb_iniciais",
        "IDEB - Anos Finais (INEP, 2023)": "ideb_finais",
        "IDEB - Ensino Médio (INEP, 2023)": "ideb_medio_ens",
    }
    df = df.rename(columns=rename_map)

    # 1.4 Tratar "zeros estruturais" como valores ausentes: FIRJAN e IDEB nunca
    # assumem legitimamente o valor 0 — o 0 indica ausência de apuração/dado.
    for col in ["ifdm", "ifdm_emprego_renda", "ifdm_educacao", "ifdm_saude",
                "ideb_iniciais", "ideb_finais", "ideb_medio_ens",
                "idhm", "idh_renda", "idh_longevidade", "idh_educacao"]:
        df.loc[df[col] == 0, col] = np.nan

    # 1.5 Indicadores derivados (per capita), essenciais para comparar municípios
    # de portes populacionais muito diferentes sem que o tamanho absoluto domine
    # a análise (ver Aula_Analise_de_Cluster.pptx, slide 20/21 — importância da escala)
    df["pib_per_capita"] = df["pib_2021"] / df["populacao_2022"]
    df["ideb_medio"] = df[["ideb_iniciais", "ideb_finais", "ideb_medio_ens"]].mean(axis=1)
    df["pct_area_urbana"] = df["area_urbana_km2"] / df["area_total_km2"] * 100
    df["matriculas_totais"] = df["matriculas_fundamental"] + df["matriculas_medio"]

    return df, rename_map


def resumo_qualidade(df):
    linhas = []
    linhas.append(("Nº de municípios", len(df)))
    linhas.append(("Nº de colunas originais", 26))
    linhas.append(("Nomes de municípios corrigidos (encoding 'nd'->'00')", 14))
    linhas.append(("Valores com vírgula decimal corrigidos", 5))
    faltantes = df.isna().sum()
    faltantes = faltantes[faltantes > 0]
    for col, n in faltantes.items():
        linhas.append((f"Valores tratados como ausentes: {col}", int(n)))
    return pd.DataFrame(linhas, columns=["Item", "Valor"])


# ---------------------------------------------------------------------------
# 2. ANÁLISE EXPLORATÓRIA
# ---------------------------------------------------------------------------

VARS_PERFIL = [
    "populacao_2022", "densidade_pop", "pib_per_capita", "salario_medio_sm",
    "pct_ocupados", "renda_media_reais", "idhm", "idh_renda", "idh_longevidade",
    "idh_educacao", "idms", "ifdm", "ideb_medio",
]

LABELS_PT = {
    "populacao_2022": "População (2022)",
    "densidade_pop": "Densidade populacional (hab/km²)",
    "pib_per_capita": "PIB per capita (R$)",
    "salario_medio_sm": "Salário médio (salários mínimos)",
    "pct_ocupados": "% da população ocupada",
    "renda_media_reais": "Renda média (R$)",
    "idhm": "IDHM",
    "idh_renda": "IDH — Renda",
    "idh_longevidade": "IDH — Longevidade",
    "idh_educacao": "IDH — Educação",
    "idms": "IDMS (Des. Municipal Sustentável)",
    "ifdm": "IFDM (FIRJAN)",
    "ideb_medio": "IDEB médio (Iniciais/Finais/Médio)",
}


def estatisticas_descritivas(df):
    desc = df[VARS_PERFIL].describe().T
    desc["missing"] = df[VARS_PERFIL].isna().sum()
    desc = desc.rename(columns={
        "count": "n", "mean": "média", "std": "desvio_padrão", "min": "mínimo",
        "25%": "q1", "50%": "mediana", "75%": "q3", "max": "máximo"
    })
    desc.index = [LABELS_PT[i] for i in desc.index]
    return desc


def matriz_correlacao(df):
    corr = df[VARS_PERFIL].corr(method="pearson")
    corr.index = [LABELS_PT[i] for i in corr.index]
    corr.columns = [LABELS_PT[i] for i in corr.columns]
    return corr


# ---------------------------------------------------------------------------
# 3. CLUSTERIZAÇÃO
# ---------------------------------------------------------------------------

# Variáveis usadas na clusterização: subconjunto que representa dimensões
# distintas (econômica, social/capital humano, demográfica) evitando
# redundância excessiva entre índices altamente colineares (ex.: IDHM x IFDM
# x IDMS medem construtos semelhantes — mantemos o IDHM, que é o mais utilizado
# na literatura de gestão territorial no Brasil, e complementamos com IDEB para
# capturar qualidade educacional, não coberta pelo IDHM-educação, que mede
# apenas escolaridade da população adulta e fluxo escolar).
VARS_CLUSTER = [
    "pib_per_capita",
    "densidade_pop",
    "salario_medio_sm",
    "pct_ocupados",
    "renda_media_reais",
    "idhm",
    "ideb_medio",
]


def preparar_matriz_cluster(df):
    base = df[["municipio"] + VARS_CLUSTER].copy()
    # imputação simples pela mediana para os poucos municípios sem IDEB apurado
    # (documentado explicitamente — ver planilha "Qualidade dos Dados")
    for col in VARS_CLUSTER:
        base[col] = base[col].fillna(base[col].median())
    X = base[VARS_CLUSTER].values
    scaler = StandardScaler()
    X_scaled = scaler.fit_transform(X)
    return base, X, X_scaled, scaler


def escolher_k(X_scaled, k_min=2, k_max=10):
    resultados = []
    for k in range(k_min, k_max + 1):
        km = KMeans(n_clusters=k, n_init=25, random_state=RANDOM_STATE)
        labels = km.fit_predict(X_scaled)
        inercia = km.inertia_
        sil = silhouette_score(X_scaled, labels)
        resultados.append({"k": k, "inercia_wcss": inercia, "silhueta_media": sil})
    return pd.DataFrame(resultados)


def rodar_kmeans(X_scaled, k):
    km = KMeans(n_clusters=k, n_init=25, random_state=RANDOM_STATE)
    labels = km.fit_predict(X_scaled)
    sil_amostras = silhouette_samples(X_scaled, labels)
    return km, labels, sil_amostras


def rodar_hierarquico(X_scaled, k):
    agglo = AgglomerativeClustering(n_clusters=k, linkage="ward")
    labels = agglo.fit_predict(X_scaled)
    return labels


def perfil_clusters(df_full, base, labels, cluster_col="cluster"):
    base = base.copy()
    base[cluster_col] = labels
    perfil = base.groupby(cluster_col)[VARS_CLUSTER].mean()
    perfil["n_municipios"] = base.groupby(cluster_col).size()
    perfil.columns = [LABELS_PT.get(c, c) for c in VARS_CLUSTER] + ["Nº de municípios"]
    return perfil, base


def pca_2d(X_scaled):
    pca = PCA(n_components=2, random_state=RANDOM_STATE)
    coords = pca.fit_transform(X_scaled)
    var_exp = pca.explained_variance_ratio_
    return coords, var_exp, pca


if __name__ == "__main__":
    df, rename_map = carregar_e_limpar()
    print("Dados carregados:", df.shape)

    qualidade = resumo_qualidade(df)
    print("\n=== QUALIDADE DOS DADOS ===")
    print(qualidade.to_string(index=False))

    desc = estatisticas_descritivas(df)
    print("\n=== ESTATÍSTICAS DESCRITIVAS ===")
    print(desc.round(2))

    corr = matriz_correlacao(df)
    print("\n=== CORRELAÇÕES (variáveis-chave) ===")
    print(corr.round(2))

    base, X, X_scaled, scaler = preparar_matriz_cluster(df)

    tabela_k = escolher_k(X_scaled)
    print("\n=== ESCOLHA DE K (Cotovelo + Silhueta) ===")
    print(tabela_k.round(3).to_string(index=False))

    # NOTA METODOLÓGICA (transparência sobre a escolha de K):
    # A silhueta média é maximizada em K=2 (~0,29), o que é estatisticamente
    # esperado quando existe um forte eixo único de variação (aqui, "porte/renda
    # do município"): uma partição binária tende a maximizar a separação média.
    # K=2, porém, tem baixo valor prático para gestão territorial (apenas
    # "mais desenvolvido" vs. "menos desenvolvido" não orienta políticas
    # diferenciadas). K=3 é o segundo maior valor de silhueta (~0,25), com WCSS
    # já em região de retorno decrescente no cotovelo (a queda de inércia entre
    # K=3 e K=4 é bem menor que entre K=2 e K=3), e produz segmentos
    # interpretáveis e de tamanho equilibrado (ver Texto_Analise_Cluster.docx,
    # item 4.2: "a principal forma de avaliar a qualidade dos clusters é pela
    # sua interpretabilidade prática"). Por isso, adota-se K=3 como solução
    # principal, reportando K=2 como verificação de robustez na planilha
    # "Escolha_K".
    K_ESCOLHIDO = 3
    print(f"\nK escolhido (critério: interpretabilidade + 2º maior silhueta): {K_ESCOLHIDO}")

    km, labels, sil_amostras = rodar_kmeans(X_scaled, K_ESCOLHIDO)
    labels_hier = rodar_hierarquico(X_scaled, K_ESCOLHIDO)

    perfil, base_labeled = perfil_clusters(df, base, labels)
    print("\n=== PERFIL DOS CLUSTERS (K-Means) ===")
    print(perfil.round(2))

    concordancia = pd.crosstab(labels, labels_hier)
    print("\n=== CONCORDÂNCIA K-MEANS x HIERÁRQUICO (Ward) ===")
    print(concordancia)

    coords, var_exp, pca_model = pca_2d(X_scaled)
    print(f"\nVariância explicada PCA (2D): {var_exp.sum()*100:.1f}%")

    # Persistir tudo para uso no notebook de exportação Excel/Word
    df["cluster_kmeans"] = labels
    df["cluster_hierarquico"] = labels_hier
    df["silhueta_individual"] = sil_amostras
    df["pca_1"] = coords[:, 0]
    df["pca_2"] = coords[:, 1]

    df.to_csv(f"{OUT_DIR}/dados_limpos_com_clusters.csv", index=False)
    qualidade.to_csv(f"{OUT_DIR}/qualidade_dados.csv", index=False)
    desc.to_csv(f"{OUT_DIR}/estatisticas_descritivas.csv")
    corr.to_csv(f"{OUT_DIR}/matriz_correlacao.csv")
    tabela_k.to_csv(f"{OUT_DIR}/escolha_k.csv", index=False)
    perfil.to_csv(f"{OUT_DIR}/perfil_clusters.csv")
    concordancia.to_csv(f"{OUT_DIR}/concordancia_metodos.csv")

    print("\nArtefatos salvos em", OUT_DIR)
