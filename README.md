# Análise de Clusters — Municípios de Santa Catarina

Estudo de caso de **Análise de Clusters (K-Means)** aplicado a indicadores socioeconômicos dos 295 municípios de Santa Catarina, desenvolvido como exercício acadêmico do PPGTG/UFSC (Programa de Pós-Graduação em Engenharia de Transportes e Gestão Territorial).

> Este trabalho é uma adaptação expressamente autorizada do estudo de caso original, que propunha a aplicação da técnica sobre o dataset [Wholesale Customers](https://archive.ics.uci.edu/dataset/292/wholesale+customers) (UCI Machine Learning Repository). A adaptação de escopo — de clientes de um distribuidor atacadista para municípios catarinenses — está documentada na Seção 1.1 do relatório.

## Principais resultados

- **3 clusters** identificados via K-Means sobre 7 indicadores padronizados (PIB per capita, densidade populacional, salário médio, % de ocupados, renda média, IDHM e IDEB médio), validados por Clusterização Hierárquica (Ward) e PCA.
- **Cluster 0 — Pequeno porte / renda mais baixa** (161 municípios): menor renda e emprego formal, porém 2º melhor IDEB médio.
- **Cluster 1 — Polos urbanos consolidados** (13 municípios, incl. Joinville, Florianópolis, Blumenau, Itajaí): maior renda, PIB per capita e IDHM — porém o **pior IDEB médio** dos três grupos.
- **Cluster 2 — Cidades médias em consolidação** (121 municípios): posição intermediária, melhor IDEB médio dos três clusters.
- Achado central: **relação inversa entre desenvolvimento econômico/urbano e desempenho educacional básico (IDEB)** — detalhado na Seção 7 do relatório (insights para gestão territorial).

## Estrutura do repositório

```
├── data/
│   ├── raw/                  # Base bruta original (Dados_SC.xlsx)
│   └── processed/            # Dados limpos, com clusters atribuídos, e tabelas de apoio (CSV)
├── figures/                  # Gráficos gerados (PNG) usados no relatório
├── outputs/                  # Entregáveis finais
│   ├── Estudo_de_Caso_Analise_Clusters_SC.xlsx   # Planilha completa (dados, estatísticas, gráficos nativos)
│   └── Estudo_de_Caso_Analise_Clusters_SC.docx   # Relatório acadêmico completo
├── scripts/
│   ├── analise_clusters_sc.py   # Pipeline principal: limpeza, EDA, K-Means, hierárquico, PCA
│   ├── gerar_graficos.py        # Gera os gráficos (PNG) usados no relatório
│   ├── gerar_excel.py           # Monta a planilha Excel final
│   └── gerar_word.js            # Monta o relatório Word final (docx-js)
└── requirements.txt
```

## Como reproduzir

```bash
pip install -r requirements.txt

# 1. Limpeza, análise exploratória e clusterização
python scripts/analise_clusters_sc.py

# 2. Gráficos
python scripts/gerar_graficos.py

# 3. Planilha Excel final
python scripts/gerar_excel.py

# 4. Relatório Word final (requer Node.js + docx)
npm install docx
node scripts/gerar_word.js
```

Todos os scripts usam caminhos relativos à raiz do repositório, portanto funcionam a partir de qualquer diretório de trabalho, desde que executados com o repositório clonado.

## Fontes dos dados

Indicadores extraídos e consolidados de: **IBGE** (PIB, população, densidade, IDHM, IDMS, matrículas, salário/ocupação), **FIRJAN** (IFDM, 2018), **FGV Social** (renda média e ranking estadual, 2020) e **INEP** (IDEB, 2023). Sem valores ausentes declarados na base bruta — porém a Seção 2 do relatório documenta zeros estruturais e erros de digitação identificados e tratados durante a limpeza.

## Metodologia (resumo)

1. **Limpeza**: correção de 14 nomes de municípios corrompidos por erro de encoding, padronização de separador decimal, e recodificação de zeros estruturais (IFDM, IDHM, IDEB) como dados ausentes.
2. **Padronização** (Z-score) das 7 variáveis de clusterização.
3. **Escolha de K**: Método do Cotovelo + Coeficiente de Silhueta (K=2 a 10). Adotado K=3 (2º maior valor de silhueta), priorizando interpretabilidade prática sobre o ótimo estatístico puro (K=2) — trade-off documentado na Seção 5.1 do relatório.
4. **K-Means** (scikit-learn, n_init=25) como método principal, com **Clusterização Hierárquica** (ligação de Ward) como verificação cruzada de robustez.
5. **PCA** para visualização 2D (60,7% da variância explicada pelas duas primeiras componentes).

Metodologia completa, tabelas, gráficos e discussão de resultados: ver `outputs/Estudo_de_Caso_Analise_Clusters_SC.docx`.

## Autor

Juan Diego Angélico — PPGTG/UFSC (Programa de Pós-Graduação em Engenharia de Transportes e Gestão Territorial)

## Licença dos dados

Os dados socioeconômicos utilizados provêm de fontes públicas (IBGE, FIRJAN, FGV, INEP). Este repositório reúne e processa esses dados para fins acadêmicos.
