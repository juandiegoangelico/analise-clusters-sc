# -*- coding: utf-8 -*-
"""Monta a planilha Excel final do estudo de caso, a partir dos artefatos CSV
gerados por analise_clusters_sc.py, seguindo os padrões da skill xlsx
(fonte profissional, formatação de números, documentação de premissas)."""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference, Series
from openpyxl.chart.marker import Marker
from openpyxl.drawing.image import Image as XLImage

import os
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # raiz do repositório
PROCESSED = os.path.join(BASE_DIR, "data", "processed")
FIGURES = os.path.join(BASE_DIR, "figures")
OUTPUTS = os.path.join(BASE_DIR, "outputs")
os.makedirs(OUTPUTS, exist_ok=True)

FONTE = "Arial"
AZUL_ESCURO = "1F3864"
AZUL_CLARO = "D9E2F3"
BRANCO = "FFFFFF"

fonte_titulo = Font(name=FONTE, size=14, bold=True, color=BRANCO)
fonte_cabecalho = Font(name=FONTE, size=10, bold=True, color=BRANCO)
fonte_normal = Font(name=FONTE, size=10)
fonte_nota = Font(name=FONTE, size=9, italic=True, color="595959")
preenchimento_titulo = PatternFill("solid", fgColor=AZUL_ESCURO)
preenchimento_cabecalho = PatternFill("solid", fgColor=AZUL_ESCURO)
preenchimento_zebra = PatternFill("solid", fgColor=AZUL_CLARO)
borda_fina = Border(*[Side(style="thin", color="BFBFBF")] * 4)


def estilizar_titulo(ws, texto, ncols, row=1):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    cel = ws.cell(row=row, column=1, value=texto)
    cel.font = fonte_titulo
    cel.fill = preenchimento_titulo
    cel.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 26


def escrever_df(ws, df, start_row, index=True, zebra=True):
    """Escreve um DataFrame formatado a partir de start_row, retorna a próxima linha livre."""
    ncols = len(df.columns) + (1 if index else 0)
    header_row = start_row
    col_offset = 1
    if index:
        idx_name = df.index.name or ""
        cel = ws.cell(row=header_row, column=1, value=idx_name)
        cel.font = fonte_cabecalho
        cel.fill = preenchimento_cabecalho
        cel.border = borda_fina
        col_offset = 2
    for j, col in enumerate(df.columns):
        cel = ws.cell(row=header_row, column=col_offset + j, value=str(col))
        cel.font = fonte_cabecalho
        cel.fill = preenchimento_cabecalho
        cel.alignment = Alignment(horizontal="center", wrap_text=True)
        cel.border = borda_fina

    for i, (idx, row) in enumerate(df.iterrows()):
        r = header_row + 1 + i
        if index:
            cel = ws.cell(row=r, column=1, value=idx)
            cel.font = fonte_normal
            cel.border = borda_fina
        for j, col in enumerate(df.columns):
            val = row[col]
            cel = ws.cell(row=r, column=col_offset + j, value=val)
            cel.font = fonte_normal
            cel.border = borda_fina
            if isinstance(val, float):
                cel.number_format = "#,##0.00"
        if zebra and i % 2 == 1:
            for c in range(1, ncols + 1):
                ws.cell(row=r, column=c).fill = preenchimento_zebra
    return header_row + len(df) + 2


def autofit(ws, max_width=45, min_width=10):
    for col_cells in ws.columns:
        length = max((len(str(c.value)) for c in col_cells if c.value is not None), default=0)
        col_letter = get_column_letter(col_cells[0].column)
        ws.column_dimensions[col_letter].width = min(max(length + 2, min_width), max_width)


wb = Workbook()
wb.remove(wb.active)

# ---------------------------------------------------------------------
# 0. CAPA / SUMÁRIO
# ---------------------------------------------------------------------
ws = wb.create_sheet("Sumário")
estilizar_titulo(ws, "ESTUDO DE CASO — ANÁLISE DE CLUSTERS", 6)
ws.cell(row=2, column=1, value="Segmentação socioeconômica dos 295 municípios de Santa Catarina").font = Font(name=FONTE, size=12, bold=True)
linhas_sumario = [
    "",
    "Base alternativa (autorizada pelo enunciado): Dados_SC.xlsx — indicadores socioeconômicos municipais.",
    "Fontes primárias: IBGE, FIRJAN, FGV e INEP (anos variam por indicador, indicados em cada coluna).",
    "",
    "Abas deste arquivo:",
    "  1. Qualidade_Dados — tratamento e limpeza aplicados à base bruta",
    "  2. Dados_Limpos — base tratada, com indicadores derivados e clusters atribuídos",
    "  3. Estatisticas_Descritivas — estatísticas por variável",
    "  4. Correlacoes — matriz de correlação de Pearson",
    "  5. Escolha_K — método do cotovelo e coeficiente de silhueta (K = 2 a 10)",
    "  6. Perfil_Clusters — médias das variáveis por cluster (K-Means, K=3)",
    "  7. Concordancia_Metodos — comparação K-Means x Clusterização Hierárquica (Ward)",
    "  8. Graficos — visualizações consolidadas",
    "",
    "Metodologia completa e discussão de resultados: ver documento Word anexo.",
    "Script de geração (reprodutível): analise_clusters_sc.py.",
]
for i, txt in enumerate(linhas_sumario, start=3):
    ws.cell(row=i, column=1, value=txt).font = fonte_normal if not txt.startswith("  ") else fonte_normal
autofit(ws)
ws.column_dimensions["A"].width = 100
ws.sheet_view.showGridLines = False

# ---------------------------------------------------------------------
# 1. QUALIDADE DOS DADOS
# ---------------------------------------------------------------------
ws = wb.create_sheet("Qualidade_Dados")
estilizar_titulo(ws, "TRATAMENTO E LIMPEZA DOS DADOS BRUTOS", 3)
qualidade = pd.read_csv(f"{PROCESSED}/qualidade_dados.csv")
prox = escrever_df(ws, qualidade.set_index("Item"), start_row=3)
notas = [
    "Notas metodológicas:",
    "• 14 nomes de municípios continham corrupção de encoding (sequência 'nd' virou '00', ex.: 'Ba00eirante' -> 'Bandeirante'). Corrigidos por substituição de texto.",
    "• 5 valores em 'Densidade populacional' e '% pessoas ocupadas' usavam vírgula decimal (padrão BR) misturada com ponto decimal (padrão US) na mesma coluna. Convertidos para ponto.",
    "• Índices que teoricamente nunca assumem valor 0 (IFDM e subíndices, IDHM e subíndices, IDEB) tiveram seus registros com valor 0 recodificados como ausentes (dado não apurado), evitando que municípios sem apuração fossem lidos como 'piores' que todos os demais.",
    "• Casos identificados: Balneário Rincão, Nova Erechim, Pescaria Brava e Petrolândia sem apuração FIRJAN 2018 (municípios emancipados após a base FIRJAN); ausência de IDEB no Ensino Médio em 109 municípios (muitos não possuem rede de ensino médio ou tiveram dado suprimido por baixo nº de alunos).",
    "• Para a clusterização, os poucos valores ausentes remanescentes foram imputados pela mediana da respectiva variável (documentado no script analise_clusters_sc.py, função preparar_matriz_cluster).",
]
for i, txt in enumerate(notas):
    ws.cell(row=prox + i, column=1, value=txt).font = fonte_nota
autofit(ws)
ws.sheet_view.showGridLines = False

# ---------------------------------------------------------------------
# 2. DADOS LIMPOS + CLUSTERS
# ---------------------------------------------------------------------
ws = wb.create_sheet("Dados_Limpos")
df_full = pd.read_csv(f"{PROCESSED}/dados_limpos_com_clusters.csv")
nomes_cluster = {0: "Pequeno porte / renda mais baixa", 1: "Polo urbano consolidado",
                  2: "Cidade média em consolidação"}
df_full["perfil_cluster"] = df_full["cluster_kmeans"].map(nomes_cluster)
cols_exportar = [
    "municipio", "cod_ibge", "populacao_2022", "densidade_pop", "pib_2021",
    "pib_per_capita", "salario_medio_sm", "pct_ocupados", "renda_media_reais",
    "ranking_renda_sc", "idhm", "idh_renda", "idh_longevidade", "idh_educacao",
    "idms", "ifdm", "ideb_medio", "cluster_kmeans", "perfil_cluster",
    "cluster_hierarquico",
]
df_export = df_full[cols_exportar].rename(columns={
    "municipio": "Município", "cod_ibge": "Código IBGE", "populacao_2022": "População (2022)",
    "densidade_pop": "Densidade pop. (hab/km²)", "pib_2021": "PIB (R$, 2021)",
    "pib_per_capita": "PIB per capita (R$)", "salario_medio_sm": "Salário médio (s.m.)",
    "pct_ocupados": "% ocupados", "renda_media_reais": "Renda média (R$)",
    "ranking_renda_sc": "Ranking estadual renda", "idhm": "IDHM", "idh_renda": "IDH Renda",
    "idh_longevidade": "IDH Longevidade", "idh_educacao": "IDH Educação", "idms": "IDMS",
    "ifdm": "IFDM", "ideb_medio": "IDEB médio", "cluster_kmeans": "Cluster (K-Means)",
    "perfil_cluster": "Perfil do cluster", "cluster_hierarquico": "Cluster (Hierárquico)",
})
estilizar_titulo(ws, "BASE TRATADA — 295 MUNICÍPIOS DE SANTA CATARINA COM CLUSTERS ATRIBUÍDOS", len(df_export.columns) + 1)
escrever_df(ws, df_export.set_index("Município"), start_row=3)
ws.freeze_panes = "B4"
autofit(ws, max_width=28)
ws.sheet_view.showGridLines = False

# ---------------------------------------------------------------------
# 3. ESTATÍSTICAS DESCRITIVAS
# ---------------------------------------------------------------------
ws = wb.create_sheet("Estatisticas_Descritivas")
desc = pd.read_csv(f"{PROCESSED}/estatisticas_descritivas.csv", index_col=0)
estilizar_titulo(ws, "ESTATÍSTICAS DESCRITIVAS — INDICADORES SOCIOECONÔMICOS (295 MUNICÍPIOS)", len(desc.columns) + 1)
escrever_df(ws, desc, start_row=3)
autofit(ws)
ws.sheet_view.showGridLines = False

# ---------------------------------------------------------------------
# 4. CORRELAÇÕES
# ---------------------------------------------------------------------
ws = wb.create_sheet("Correlacoes")
corr = pd.read_csv(f"{PROCESSED}/matriz_correlacao.csv", index_col=0)
estilizar_titulo(ws, "MATRIZ DE CORRELAÇÃO DE PEARSON", len(corr.columns) + 1)
escrever_df(ws, corr, start_row=3, zebra=False)
autofit(ws, max_width=22)
ws.sheet_view.showGridLines = False

# ---------------------------------------------------------------------
# 5. ESCOLHA DE K (com gráfico nativo)
# ---------------------------------------------------------------------
ws = wb.create_sheet("Escolha_K")
tabela_k = pd.read_csv(f"{PROCESSED}/escolha_k.csv")
estilizar_titulo(ws, "ESCOLHA DO NÚMERO DE CLUSTERS (K) — MÉTODO DO COTOVELO E SILHUETA", 3)
prox = escrever_df(ws, tabela_k.set_index("k"), start_row=3)
ws.cell(row=prox, column=1, value=("K=3 foi adotado como solução principal por equilibrar coesão estatística "
                                    "(2º maior valor de silhueta) e interpretabilidade prática para gestão territorial. "
                                    "Ver justificativa completa no relatório Word, seção 4.2.")).font = fonte_nota

chart1 = LineChart()
chart1.title = "Inércia (WCSS) por K"
chart1.y_axis.title = "WCSS"
chart1.x_axis.title = "K"
data = Reference(ws, min_col=2, min_row=3, max_row=3 + len(tabela_k))
cats = Reference(ws, min_col=1, min_row=4, max_row=3 + len(tabela_k))
chart1.add_data(data, titles_from_data=True)
chart1.set_categories(cats)
chart1.height, chart1.width = 8, 14
ws.add_chart(chart1, "F3")

chart2 = LineChart()
chart2.title = "Silhueta média por K"
chart2.y_axis.title = "Silhueta média"
chart2.x_axis.title = "K"
data2 = Reference(ws, min_col=3, min_row=3, max_row=3 + len(tabela_k))
chart2.add_data(data2, titles_from_data=True)
chart2.set_categories(cats)
chart2.height, chart2.width = 8, 14
ws.add_chart(chart2, "F19")

autofit(ws)
ws.sheet_view.showGridLines = False

# ---------------------------------------------------------------------
# 6. PERFIL DOS CLUSTERS (com gráfico nativo)
# ---------------------------------------------------------------------
ws = wb.create_sheet("Perfil_Clusters")
perfil = pd.read_csv(f"{PROCESSED}/perfil_clusters.csv", index_col=0)
perfil.index = [f"Cluster {i} — {nomes_cluster[i]}" for i in perfil.index]
estilizar_titulo(ws, "PERFIL MÉDIO DOS CLUSTERS (K-MEANS, K=3)", len(perfil.columns) + 1)
escrever_df(ws, perfil, start_row=3, zebra=False)
autofit(ws, max_width=26)

chart3 = BarChart()
chart3.type = "col"
chart3.title = "Nº de municípios por cluster"
data3 = Reference(ws, min_col=9, min_row=3, max_row=6)
cats3 = Reference(ws, min_col=1, min_row=4, max_row=6)
chart3.add_data(data3, titles_from_data=True)
chart3.set_categories(cats3)
chart3.height, chart3.width = 8, 14
ws.add_chart(chart3, "A10")

chart4 = BarChart()
chart4.type = "col"
chart4.title = "PIB per capita médio por cluster (R$)"
data4 = Reference(ws, min_col=2, min_row=3, max_row=6)
chart4.add_data(data4, titles_from_data=True)
chart4.set_categories(cats3)
chart4.height, chart4.width = 8, 14
ws.add_chart(chart4, "H10")

ws.sheet_view.showGridLines = False

# ---------------------------------------------------------------------
# 7. CONCORDÂNCIA ENTRE MÉTODOS
# ---------------------------------------------------------------------
ws = wb.create_sheet("Concordancia_Metodos")
conc = pd.read_csv(f"{PROCESSED}/concordancia_metodos.csv", index_col=0)
conc.index = [f"K-Means cluster {i}" for i in conc.index]
conc.columns = [f"Hierárquico {c}" for c in conc.columns]
estilizar_titulo(ws, "TABELA DE CONTINGÊNCIA — K-MEANS x CLUSTERIZAÇÃO HIERÁRQUICA (WARD)", len(conc.columns) + 1)
prox = escrever_df(ws, conc, start_row=3, zebra=False)
ws.cell(row=prox, column=1,
        value=("Leitura: concordância majoritária entre os dois métodos (municípios classificados de forma "
               "semelhante nas duas técnicas), com divergências concentradas em municípios de perfil intermediário "
               "— resultado esperado e reportado com transparência no relatório Word, seção 4.4.")).font = fonte_nota
autofit(ws)
ws.sheet_view.showGridLines = False

# ---------------------------------------------------------------------
# 8. GRÁFICOS (imagens consolidadas)
# ---------------------------------------------------------------------
ws = wb.create_sheet("Graficos")
estilizar_titulo(ws, "VISUALIZAÇÕES DA ANÁLISE DE CLUSTERS", 10)
ws.sheet_view.showGridLines = False
imagens = [
    ("fig_elbow_silhueta.png", "A3"),
    ("fig_pca_clusters.png", "A25"),
    ("fig_perfil_clusters.png", "A50"),
    ("fig_boxplot_idhm.png", "A72"),
    ("fig_correlacao.png", "A94"),
]
for fname, anchor in imagens:
    img = XLImage(f"{FIGURES}/{fname}")
    img.width, img.height = img.width * 0.72, img.height * 0.72
    ws.add_image(img, anchor)

wb.save(f"{OUTPUTS}/Estudo_de_Caso_Analise_Clusters_SC.xlsx")
print("Excel salvo.")
