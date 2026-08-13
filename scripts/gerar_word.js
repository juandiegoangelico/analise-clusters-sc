const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType,
  ImageRun, PageBreak, TableOfContents, Header, Footer, PageNumber,
  LevelFormat, convertInchesToTwip
} = require("docx");

const path = require("path");
const BASE_DIR = path.dirname(__dirname); // raiz do repositório
const FIGURES = path.join(BASE_DIR, "figures");
const OUTPUTS = path.join(BASE_DIR, "outputs");
if (!fs.existsSync(OUTPUTS)) fs.mkdirSync(OUTPUTS, { recursive: true });

const AZUL = "1F3864";
const AZUL_CLARO = "D9E2F3";
const CINZA_TXT = "404040";

// ---------- helpers ----------
function h1(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_1, spacing: { before: 360, after: 180 } });
}
function h2(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_2, spacing: { before: 260, after: 140 } });
}
function h3(text) {
  return new Paragraph({ text, heading: HeadingLevel.HEADING_3, spacing: { before: 200, after: 100 } });
}
function p(text, opts = {}) {
  return new Paragraph({
    spacing: { after: 160, line: 300 },
    alignment: opts.align || AlignmentType.JUSTIFIED,
    children: [new TextRun({ text, size: 22, color: CINZA_TXT, italics: opts.italic || false, bold: opts.bold || false })],
  });
}
function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    spacing: { after: 90, line: 280 },
    children: [new TextRun({ text, size: 22, color: CINZA_TXT })],
  });
}
function caption(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 260, before: 80 },
    children: [new TextRun({ text, size: 19, italics: true, color: "595959" })],
  });
}
function image(filename, widthPx, heightPx, maxWidthIn = 6.3) {
  const scale = Math.min(1, (maxWidthIn * 96) / widthPx);
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 160 },
    children: [
      new ImageRun({
        type: "png",
        data: fs.readFileSync(`${FIGURES}/${filename}`),
        transformation: { width: Math.round(widthPx * scale), height: Math.round(heightPx * scale) },
      }),
    ],
  });
}
function cellHeader(text, width) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: AZUL },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 18 })] })],
  });
}
function cell(text, width, opts = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: opts.shade ? { type: ShadingType.CLEAR, fill: AZUL_CLARO } : undefined,
    margins: { top: 50, bottom: 50, left: 100, right: 100 },
    children: [new Paragraph({ alignment: opts.align || AlignmentType.LEFT, children: [new TextRun({ text: String(text), size: 18, color: CINZA_TXT })] })],
  });
}
function table(headers, rows, widths) {
  const totalWidth = widths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: totalWidth, type: WidthType.DXA },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" },
      left: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" },
      right: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" },
      insideVertical: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" },
    },
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((t, i) => cellHeader(t, widths[i])) }),
      ...rows.map((r, ridx) => new TableRow({
        children: r.map((t, i) => cell(t, widths[i], { shade: ridx % 2 === 1, align: i === 0 ? AlignmentType.LEFT : AlignmentType.CENTER })),
      })),
    ],
  });
}

// ---------- document ----------
const doc = new Document({
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 460, hanging: 260 } } } }],
    }],
  },
  styles: {
    default: { document: { run: { font: "Calibri" } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", run: { size: 30, bold: true, color: AZUL, font: "Calibri" }, paragraph: { spacing: { before: 360, after: 180 } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", run: { size: 25, bold: true, color: AZUL, font: "Calibri" } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", run: { size: 23, bold: true, color: "2E5C8A", italics: true, font: "Calibri" } },
    ],
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 }, // A4
        margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 },
      },
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          alignment: AlignmentType.RIGHT,
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" } },
          children: [new TextRun({ text: "Análise de Clusters — Municípios de Santa Catarina", size: 16, color: "808080" })],
        })],
      }),
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: "Página ", size: 16, color: "808080" }),
            new TextRun({ children: [PageNumber.CURRENT], size: 16, color: "808080" }),
            new TextRun({ text: " de ", size: 16, color: "808080" }),
            new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 16, color: "808080" }),
          ],
        })],
      }),
    },
    children: [

      // ===================== CAPA =====================
      new Paragraph({ spacing: { before: 1400 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "ESTUDO DE CASO", bold: true, size: 34, color: AZUL })] }),
      new Paragraph({ spacing: { before: 200 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "ANÁLISE DE CLUSTERS APLICADA A DADOS SOCIOECONÔMICOS", bold: true, size: 40, color: AZUL })] }),
      new Paragraph({ spacing: { before: 100, after: 500 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Segmentação dos 295 municípios de Santa Catarina como base para gestão territorial", size: 26, italics: true, color: "404040" })] }),
      new Paragraph({ spacing: { before: 800 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Base de dados: Dados_SC.xlsx (alternativa autorizada ao dataset Wholesale Customers, UCI)", size: 20, color: "595959" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Fontes primárias: IBGE, FIRJAN, FGV e INEP", size: 20, color: "595959" })] }),
      new Paragraph({ spacing: { before: 1600 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Juan Diego Angélico", size: 22, bold: true, color: "404040" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Programa de Pós-Graduação em Engenharia de Transportes e Gestão Territorial (PPGTG) — UFSC", size: 20, color: "595959" })] }),
      new Paragraph({ spacing: { before: 1600 }, alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Florianópolis, Agosto de 2026", size: 20, color: "595959" })] }),
      new Paragraph({ children: [new PageBreak()] }),

      // ===================== SUMÁRIO EXECUTIVO =====================
      h1("Sumário Executivo"),
      p("Este estudo aplica Análise de Clusters (K-Means) a uma base de 295 municípios de Santa Catarina, com 26 indicadores socioeconômicos oriundos de IBGE, FIRJAN, FGV e INEP, seguindo a estrutura de estudo de caso proposta (originalmente baseada no dataset \"Wholesale Customers\" da UCI) e utilizando a alternativa de dados socioeconômicos de SC expressamente autorizada pelo enunciado, com as adaptações necessárias de variáveis, unidade de análise e vocabulário de negócio para gestão pública/territorial."),
      p("Após limpeza rigorosa da base (correção de nomes de municípios corrompidos por erro de codificação, padronização de separador decimal e tratamento de \"zeros estruturais\" como dados ausentes em índices que nunca assumem legitimamente valor zero), a clusterização em K=3 grupos, obtida por K-Means sobre variáveis padronizadas (Z-score), revelou três perfis municipais estatisticamente distintos e substantivamente interpretáveis:"),
      bullet("Cluster 0 — Pequeno porte / renda mais baixa (161 municípios, 54,6% da amostra): menor densidade, menor renda e emprego formal, mas o maior IDEB médio entre os três grupos."),
      bullet("Cluster 1 — Polos urbanos consolidados (13 municípios, 4,4% da amostra): maior PIB per capita, densidade, renda, salário médio e IDHM — porém o menor IDEB médio."),
      bullet("Cluster 2 — Cidades médias em consolidação (121 municípios, 41,0% da amostra): posição intermediária em quase todos os indicadores econômicos, com o segundo melhor desempenho educacional."),
      p("O achado mais relevante para a tomada de decisão pública é a relação inversa entre desenvolvimento econômico/urbano e desempenho educacional básico (IDEB): os municípios mais ricos e densos não são os que melhor educam nos anos iniciais e finais do fundamental, um padrão que contraria a intuição de que \"mais recursos per capita\" se traduziria automaticamente em melhores resultados escolares, e que tem implicações diretas de política pública detalhadas na Seção 7."),
      p("Os resultados foram validados por um método alternativo de clusterização (hierárquico, ligação de Ward), com concordância majoritária entre as duas técnicas, e por análise de componentes principais (PCA), cujas duas primeiras componentes explicam 60,7% da variância total dos dados padronizados."),

      // ===================== 1. INTRODUÇÃO =====================
      h1("1. Introdução"),
      h2("1.1 Contexto e adaptação do enunciado"),
      p("O enunciado original propõe um estudo de caso de Análise de Clusters sobre o dataset \"Wholesale Customers\" (UCI Machine Learning Repository), que descreve o perfil de gastos anuais de 440 clientes de um distribuidor atacadista português em seis categorias de produtos, segmentados por canal de venda (Horeca vs. Varejo) e por região (Lisboa, Porto, Outra). O próprio enunciado autoriza expressamente uma alternativa: substituir essa base pelo arquivo de dados socioeconômicos de Santa Catarina, realizando as adaptações necessárias."),
      p("Optou-se pela alternativa socioeconômica por dois motivos: (i) trata-se de dado com aderência direta à linha de pesquisa do autor no PPGTG/UFSC (Gestão Territorial), permitindo que o exercício metodológico gere também insumo substantivo para trabalhos futuros; e (ii) a base de SC apresenta desafios reais de qualidade de dados (erros de codificação, separadores decimais inconsistentes, zeros estruturais) que enriquecem o exercício de pré-processamento — etapa tipicamente subestimada em exercícios didáticos de clusterização."),
      p("As adaptações necessárias em relação ao enunciado original estão resumidas no quadro abaixo."),
      table(
        ["Elemento do enunciado original", "Adaptação realizada nesta versão"],
        [
          ["Unidade de análise: cliente do distribuidor", "Unidade de análise: município de Santa Catarina (n=295)"],
          ["Variáveis: gastos anuais em 6 categorias de produto", "Variáveis: indicadores econômicos, demográficos e educacionais (per capita/índices)"],
          ["Variáveis categóricas: Canal (Horeca/Varejo) e Região (Lisboa/Porto/Outra)", "Sem variáveis categóricas nominais equivalentes na base; o papel de \"segmentação a priori\" é assumido pelo ranking estadual de renda (FGV), usado como variável de validação externa"],
          ["Insight de negócio: estratégia comercial do distribuidor", "Insight de política pública: priorização territorial de investimentos e políticas públicas diferenciadas"],
        ],
        [5600, 4200]
      ),
      h2("1.2 Objetivos"),
      bullet("Realizar análise exploratória dos perfis socioeconômicos dos municípios catarinenses."),
      bullet("Identificar segmentos (clusters) de municípios com padrões de desenvolvimento semelhantes, por meio de K-Means, com validação por clusterização hierárquica."),
      bullet("Discutir insights práticos para a gestão territorial/política pública estadual a partir dos clusters identificados."),
      h2("1.3 Fonte dos dados"),
      p("Dados_SC.xlsx — 295 municípios de Santa Catarina, 26 colunas originais, reunindo indicadores de PIB (IBGE, 2021), população e densidade (IBGE, 2022), IDHM e subíndices (IBGE, 2023), IFDM e subíndices (FIRJAN, 2018), IDMS (IBGE, 2023), renda média (FGV, 2020), salário médio e % de ocupados (IBGE, 2021) e IDEB por etapa de ensino (INEP, 2023). Sem valores ausentes declarados na origem — porém, como demonstrado na Seção 2, a base continha valores sentinela e erros de digitação que exigiram tratamento."),

      // ===================== 2. QUALIDADE E PRÉ-PROCESSAMENTO =====================
      h1("2. Qualidade dos Dados e Pré-processamento"),
      p("Consistente com a literatura de referência (ver Seção 3), a qualidade do pré-processamento é determinante para a validade de qualquer resultado de clusterização, já que o K-Means é sensível a escala e a valores discrepantes. Foram identificados e tratados os seguintes problemas na base bruta:"),
      h2("2.1 Erros de codificação em nomes de municípios"),
      p("Em 14 registros, a subsequência de caracteres \"nd\" havia sido corrompida para \"00\" (provável erro de conversão de codificação de caracteres), afetando nomes como \"Ba00eirante\" (Bandeirante), \"I00aial\" (Indaial), \"Massara00uba\" (Massaranduba) e \"Petrolâ00ia\" (Petrolândia), entre outros. Corrigidos por substituição textual determinística."),
      h2("2.2 Separador decimal inconsistente"),
      p("As colunas de densidade populacional e percentual de pessoas ocupadas misturavam separador decimal ponto (padrão numérico internacional) e vírgula (padrão brasileiro) dentro da mesma coluna, fazendo com que o pandas as interpretasse como texto em vez de número. Cinco valores afetados foram convertidos."),
      h2("2.3 Zeros estruturais tratados como dados ausentes"),
      p("Índices como IFDM, IDHM e IDEB nunca assumem legitimamente o valor exato zero em sua escala de referência. Um valor 0 nesses campos indica, na prática, ausência de apuração — por exemplo, municípios emancipados após a data de corte da pesquisa de origem (caso de Balneário Rincão e Pescaria Brava, sem IDHM 2023 nem FIRJAN 2018 apurados) ou ausência de rede de Ensino Médio em pequenos municípios (109 dos 295 municípios não têm IDEB de Ensino Médio apurado). Sem esse tratamento, esses municípios seriam incorretamente lidos pelo algoritmo como os \"piores\" em todas as dimensões, distorcendo os centróides. Após identificação, os zeros estruturais foram recodificados como ausentes e, para fins de clusterização, imputados pela mediana da respectiva variável — abordagem documentada e reprodutível no script analise_clusters_sc.py."),
      caption("A tabela completa de tratamentos aplicados está disponível na aba \"Qualidade_Dados\" da planilha Excel anexa."),
      h2("2.4 Indicadores derivados"),
      p("Foram criados os seguintes indicadores per capita/relativos, essenciais para comparar municípios de portes populacionais muito diferentes (de 1.668 habitantes em Barra Bonita a 616.317 em Joinville) sem que a escala absoluta domine a distância euclidiana usada pelo K-Means:"),
      bullet("PIB per capita = PIB total (2021) / População (2022)."),
      bullet("IDEB médio = média aritmética simples entre IDEB Anos Iniciais, Anos Finais e Ensino Médio (quando apurados)."),
      bullet("% de área urbana = área urbana / área territorial total."),

      // ===================== 3. REFERENCIAL METODOLÓGICO =====================
      h1("3. Referencial Metodológico"),
      p("A Análise de Clusters é uma técnica de aprendizado não supervisionado que agrupa observações de modo a maximizar a similaridade intra-cluster e a dissimilaridade entre clusters, sem uma variável-alvo pré-definida. Entre os algoritmos disponíveis — particionais (K-Means, K-Medoids), hierárquicos (aglomerativos/divisivos) e baseados em densidade (DBSCAN) —, o K-Means foi escolhido como método principal por sua simplicidade, eficiência computacional e ampla validação na literatura de segmentação territorial e de usuários de transporte, sendo complementado pela Clusterização Hierárquica (ligação de Ward) como verificação cruzada de robustez."),
      h2("3.1 O algoritmo K-Means"),
      p("O K-Means particiona N observações em K clusters minimizando a inércia (WCSS — Within-Cluster Sum of Squares), a soma das distâncias euclidianas ao quadrado entre cada observação e o centróide do seu cluster. O algoritmo itera entre duas etapas — atribuição de cada observação ao centróide mais próximo e recálculo dos centróides como média das observações atribuídas — até convergência. Por ser sensível à inicialização dos centróides, o algoritmo foi executado 25 vezes com inicialização K-Means++ (parâmetro n_init=25 do scikit-learn), mantendo a solução de menor inércia."),
      h2("3.2 Padronização das variáveis"),
      p("Como o K-Means baseia-se em distância euclidiana, variáveis de magnitudes muito diferentes (ex.: renda média em reais, na casa das centenas/milhares, versus IDHM, entre 0 e 1) dominariam o cálculo se não fossem padronizadas. Por isso, todas as variáveis de clusterização foram padronizadas pelo Z-score (média 0, desvio-padrão 1) antes da aplicação do algoritmo."),
      h2("3.3 Escolha do número de clusters (K)"),
      p("Dois critérios complementares foram usados: o Método do Cotovelo (identificação do ponto de retorno decrescente na curva de inércia por K) e o Coeficiente de Silhueta médio (que varia de -1 a 1 e mede o quão bem cada observação se encaixa em seu próprio cluster comparativamente ao cluster vizinho mais próximo). A escolha final também considerou a interpretabilidade prática dos clusters resultantes, critério explicitamente recomendado quando não há uma \"verdade\" externa para validação (ver Seção 4.2)."),
      h2("3.4 Variáveis utilizadas na clusterização"),
      p("Entre os 13 indicadores socioeconômicos analisados na Seção 4, vários medem construtos altamente correlacionados entre si (IDHM, IFDM e IDMS, por exemplo, capturam dimensões de desenvolvimento humano/municipal sobrepostas — ver matriz de correlação, Figura 2). Para evitar redundância que infla artificialmente o peso de uma única dimensão latente na distância euclidiana, selecionou-se um subconjunto de sete variáveis representando dimensões distintas e minimamente sobrepostas:"),
      table(
        ["Variável", "Dimensão representada"],
        [
          ["PIB per capita (R$)", "Capacidade produtiva local"],
          ["Densidade populacional (hab/km²)", "Grau de urbanização"],
          ["Salário médio (salários mínimos)", "Qualidade do emprego formal"],
          ["% da população ocupada", "Dinamismo do mercado de trabalho"],
          ["Renda média da população (R$)", "Poder de compra da população"],
          ["IDHM", "Desenvolvimento humano (síntese renda/educação/longevidade)"],
          ["IDEB médio", "Qualidade da educação básica (não capturada pelo IDHM-educação, que mede apenas escolaridade/fluxo)"],
        ],
        [4600, 5200]
      ),

      // ===================== 4. ANÁLISE EXPLORATÓRIA =====================
      h1("4. Análise Exploratória dos Dados"),
      h2("4.1 Estatísticas descritivas"),
      p("A base evidencia grande heterogeneidade de porte: população municipal média de 25.798 habitantes (mediana de 5.358), com forte assimetria à direita causada pelos grandes polos urbanos (Joinville, 616.317 habitantes; Florianópolis, 537.211). O PIB per capita médio é R$ 46.543, mas varia de valores modestos em pequenos municípios rurais a R$ 180.852 em Itajaí — puxado por atividade portuária/industrial concentrada, o que ilustra por que PIB per capita bruto, isoladamente, pode induzir a erro de interpretação sobre o padrão de vida da população residente (ver Seção 6, limitações)."),
      p("O IDHM médio dos municípios é 0,73 (min. 0,60 aprox., máx. 0,85 em Florianópolis), evidenciando que, apesar das disparidades econômicas, o piso de desenvolvimento humano no estado é relativamente elevado em perspectiva nacional. Já o IDEB médio (5,26) mostra dispersão relevante e, como discutido adiante, não acompanha a mesma hierarquia dos indicadores econômicos."),
      p("A tabela completa de estatísticas descritivas (n, média, desvio-padrão, quartis, mínimo e máximo) para as 13 variáveis analisadas está na aba \"Estatisticas_Descritivas\" da planilha Excel anexa."),
      h2("4.2 Correlações entre indicadores"),
      p("A Figura 1 exibe a matriz de correlação de Pearson entre os indicadores. Destacam-se: (i) forte correlação positiva entre IDHM, IFDM e IDMS (r > 0,4 em geral), confirmando a redundância que motivou a seleção de variáveis da Seção 3.4; (ii) correlação positiva moderada entre população, densidade, renda e salário médio, esperada em processos de aglomeração urbana; e (iii) correlação fraca e por vezes negativa entre IDEB médio e as demais variáveis econômicas — antecipando o achado central da clusterização."),
      image("fig_correlacao.png", 1530, 1350, 5.6),
      caption("Figura 1 — Matriz de correlação de Pearson entre os indicadores socioeconômicos analisados."),

      // ===================== 5. CLUSTERIZAÇÃO =====================
      h1("5. Resultados da Clusterização"),
      h2("5.1 Escolha do número de clusters"),
      p("A Figura 2 apresenta a curva de inércia (cotovelo) e o coeficiente de silhueta médio para K entre 2 e 10. A silhueta média é maximizada em K=2 (0,292), resultado estatisticamente esperado quando existe um eixo dominante único de variação nos dados (aqui, um contínuo geral de \"porte urbano e renda\"): partições binárias tendem a maximizar a separação média entre dois grandes blocos. Uma segmentação em apenas dois grupos, contudo, tem baixo valor prático para orientar políticas territoriais diferenciadas."),
      p("K=3 é o segundo maior valor de silhueta (0,246), em região da curva de cotovelo onde a queda de inércia já se torna mais suave (a redução de inércia entre K=2 e K=3 é de 220 pontos, contra apenas 140 entre K=3 e K=4), e produz três segmentos de tamanho equilibrado e substantivamente interpretáveis. Por isso, e seguindo o critério de interpretabilidade prática (item recomendado na literatura de referência quando não existe \"verdade\" externa para validar a partição), adotou-se K=3 como solução principal deste estudo. Trata-se de uma escolha deliberada que troca uma fração de otimalidade estatística pura por utilidade analítica — trade-off explicitado aqui, e não uma limitação escondida do método."),
      image("fig_elbow_silhueta.png", 1350, 756, 6.3),
      caption("Figura 2 — Método do Cotovelo (inércia) e Coeficiente de Silhueta médio, K de 2 a 10."),
      h2("5.2 Perfil dos clusters"),
      p("A tabela a seguir resume o perfil médio de cada cluster nas sete variáveis utilizadas na clusterização (valores em unidades originais); a Figura 3 exibe o mesmo perfil em unidades padronizadas (desvio-padrão em relação à média geral), o que facilita a leitura comparativa."),
      table(
        ["Indicador", "Cluster 0 (n=161)", "Cluster 1 (n=13)", "Cluster 2 (n=121)"],
        [
          ["PIB per capita (R$)", "35.926", "74.299", "57.687"],
          ["Densidade populacional (hab/km²)", "40,5", "886,4", "106,7"],
          ["Salário médio (s.m.)", "2,11", "2,92", "2,38"],
          ["% da população ocupada", "22,0%", "47,9%", "37,9%"],
          ["Renda média (R$)", "650", "2.203", "1.107"],
          ["IDHM", "0,71", "0,81", "0,75"],
          ["IDEB médio", "5,25", "4,99", "5,30"],
          ["IDMS (referência, fora do modelo)", "0,55", "0,72", "0,62"],
          ["Ranking estadual de renda — média (referência, fora do modelo; 1=maior renda)", "201", "20", "91"],
        ],
        [3600, 2200, 2200, 2200]
      ),
      caption("Fonte: elaboração própria a partir de Dados_SC.xlsx. Linhas em cinza (IDMS e ranking de renda) não integraram o modelo de clusterização e são reportadas apenas como validação externa da coerência dos grupos."),
      image("fig_perfil_clusters.png", 1620, 900, 6.3),
      caption("Figura 3 — Perfil relativo dos clusters (variáveis padronizadas em relação à média geral)."),
      h3("Cluster 0 — Pequeno porte / renda mais baixa (161 municípios, 54,6%)"),
      p("Municípios predominantemente rurais/de pequeno porte, com a menor densidade populacional, menor renda média, menor % de população ocupada formalmente e menor IDHM do estado. Curiosamente, é o grupo com o segundo maior IDEB médio (5,25), superando os polos urbanos do Cluster 1."),
      h3("Cluster 1 — Polos urbanos consolidados (13 municípios, 4,4%)"),
      p("Reúne os principais centros urbanos e econômicos do estado — Joinville, Florianópolis, Blumenau, Itajaí, Chapecó, Criciúma, São José, Jaraguá do Sul, Brusque, Balneário Camboriú, Itapema, Joaçaba e São Francisco do Sul —, distribuídos por diferentes regiões geográficas de SC (não apenas a Grande Florianópolis), o que indica que o fator de agrupamento é o grau de urbanização/dinamismo econômico, e não a localização regional per se. Apresenta os maiores valores em praticamente todos os indicadores econômicos e o maior IDHM médio (0,81) — mas o menor IDEB médio (4,99) entre os três clusters."),
      h3("Cluster 2 — Cidades médias em consolidação (121 municípios, 41,0%)"),
      p("Grupo intermediário em quase todos os indicadores econômicos, funcionando como \"camada de transição\" entre os pequenos municípios e os grandes polos. É o cluster com o melhor IDEB médio (5,30) dos três grupos."),
      h2("5.3 Visualização por componentes principais (PCA)"),
      p("Para visualizar a separação dos clusters em duas dimensões, aplicou-se Análise de Componentes Principais (PCA) sobre as mesmas sete variáveis padronizadas. As duas primeiras componentes principais explicam conjuntamente 60,7% da variância total dos dados — proporção razoável para uma visualização 2D de um espaço de sete dimensões, embora, por definição, quase 40% da variação não esteja representada na Figura 4 e deva ser interpretada com essa ressalva."),
      image("fig_pca_clusters.png", 1350, 990, 6.0),
      caption("Figura 4 — Municípios de SC projetados nas duas primeiras componentes principais, coloridos por cluster (K-Means, K=3)."),
      p("A projeção confirma visualmente a separação predominante ao longo da Componente 1 (que correlaciona fortemente com renda/densidade/emprego), com o Cluster 1 destacado à direita do gráfico — coerente com seu perfil de outlier positivo em quase todas as variáveis econômicas — e sobreposição parcial entre os Clusters 0 e 2 na Componente 2, esperada dado que a fronteira entre \"pequeno município\" e \"cidade média\" é, na realidade, um contínuo, e não uma ruptura discreta."),
      h2("5.4 Validação por método alternativo: Clusterização Hierárquica"),
      p("Como verificação de robustez, aplicou-se Clusterização Hierárquica Aglomerativa com ligação de Ward sobre a mesma matriz padronizada, fixando também K=3. A tabela de contingência abaixo compara as duas partições:"),
      table(
        ["K-Means \\ Hierárquico", "Hier. 0", "Hier. 1", "Hier. 2"],
        [["K-Means 0", "154", "7", "0"], ["K-Means 1", "0", "2", "11"], ["K-Means 2", "40", "76", "5"]],
        [3000, 2000, 2000, 2000]
      ),
      p("Há concordância forte para o Cluster 0 (154 dos 161 municípios do K-Means recebem o mesmo rótulo hierárquico predominante) e para o Cluster 1 (11 de 13). O Cluster 2 apresenta maior divergência entre métodos (76 de 121 municípios reclassificados), o que é esperado: por definição, o Cluster 2 é o grupo \"intermediário\" e, portanto, o mais sensível a pequenas variações de critério de agrupamento entre um método baseado em centróides (K-Means) e um baseado em variância aglomerativa (Ward). Essa divergência não invalida a partição — é reportada aqui, de forma transparente, como o limite de confiança apropriado sobre a fronteira entre os Clusters 0 e 2, que deve ser lida como uma faixa de transição gradual e não como um limite rígido."),
      h2("5.5 IDHM por cluster: dispersão interna"),
      image("fig_boxplot_idhm.png", 1260, 810, 5.2),
      caption("Figura 5 — Distribuição (boxplot) do IDHM dentro de cada cluster."),
      p("O boxplot confirma que, apesar da hierarquia de médias (Cluster 1 > Cluster 2 > Cluster 0), há sobreposição não desprezível entre as distribuições — reforçando que os clusters descrevem tendências centrais de perfis multivariados, não categorias estanques definidas por um único indicador."),

      // ===================== 6. LIMITAÇÕES =====================
      h1("6. Limitações do Estudo"),
      bullet("Assincronia temporal dos indicadores: as variáveis combinam anos de referência diferentes (FIRJAN 2018, FGV 2020, IBGE 2021–2023, INEP 2023), o que pode introduzir descompassos em municípios que passaram por mudanças estruturais recentes (ex.: os quatro municípios sem apuração FIRJAN 2018 por terem sido emancipados após aquela pesquisa)."),
      bullet("K-Means assume clusters aproximadamente esféricos e de variância semelhante; a divergência observada entre K-Means e o método hierárquico no Cluster 2 (Seção 5.4) é consistente com essa premissa não se sustentar perfeitamente nesta base."),
      bullet("PIB per capita pode ser distorcido por atividade econômica concentrada não circulada localmente (ex.: Itajaí, com forte atividade portuária/industrial, tem o maior PIB per capita do estado sem que isso implique, isoladamente, os melhores indicadores sociais do município)."),
      bullet("Imputação pela mediana para os poucos valores ausentes remanescentes (IDEB e IFDM) é uma simplificação; uma imputação por vizinhos geográficos ou por regressão poderia ser mais precisa em estudos futuros, mas foge do escopo didático deste exercício."),
      bullet("K=3 foi uma escolha que privilegiou interpretabilidade sobre a silhueta estatisticamente ótima (K=2), opção explicitada e justificada na Seção 5.1, mas que constitui, por definição, um julgamento analítico e não um resultado puramente objetivo."),

      // ===================== 7. INSIGHTS PARA GESTÃO TERRITORIAL =====================
      h1("7. Insights Práticos para a Gestão Territorial"),
      p("Adaptando o pedido original de \"insights para a estratégia empresarial do distribuidor\" para o contexto de política pública territorial (adequação exigida pela mudança de dataset), os três clusters sugerem diretamente pelo menos quatro linhas de ação:"),
      h2("7.1 Investimento educacional não deve seguir apenas o critério de renda municipal"),
      p("O achado mais contraintuitivo do estudo é que o Cluster 1 (polos urbanos, maior renda e IDHM) tem o pior IDEB médio dos três grupos, enquanto o Cluster 0 (menor renda) tem o segundo melhor. Isso sugere que a alocação de recursos e atenção de políticas de melhoria do Ensino Fundamental não deveria ser guiada apenas pela vulnerabilidade socioeconômica agregada do município — os grandes centros urbanos parecem enfrentar desafios educacionais próprios (possivelmente ligados a heterogeneidade socioeconômica intramunicipal, superlotação escolar ou evasão, que este dataset agregado não captura) que merecem diagnóstico específico e não estão sendo resolvidos apenas pela maior disponibilidade de recursos municipais."),
      h2("7.2 O Cluster 2 (\"cidades médias\") como prioridade de infraestrutura de conectividade e logística"),
      p("Por ser o maior grupo em população agregada (3,16 milhões de habitantes, praticamente empatado com o Cluster 1 apesar de ter quase 10 vezes mais municípios) e estar em posição intermediária de desenvolvimento, o Cluster 2 concentra o maior potencial de retorno marginal por real investido em infraestrutura de transporte e conectividade digital — argumento diretamente relevante para a linha de pesquisa do autor em Sistemas Inteligentes de Transporte, já que esses municípios têm renda e densidade suficientes para adotar soluções tecnológicas de mobilidade, mas ainda não dispõem da infraestrutura consolidada dos grandes polos."),
      h2("7.3 O Cluster 0 como alvo de políticas de emprego formal e diversificação econômica"),
      p("Com % de população ocupada formalmente de apenas 22% (contra 48% no Cluster 1) e renda média de R$ 650 (menos de um terço da renda média do Cluster 1), os 161 municípios do Cluster 0 formam o público-alvo natural de programas estaduais de fomento a arranjos produtivos locais, crédito para micro e pequenos empreendedores (nicho, aliás, diretamente aderente à atuação do autor à frente da Organiza Meu MEI) e atração de investimento produtivo descentralizado."),
      h2("7.4 O ranking de renda FGV como validação externa da segmentação"),
      p("O ranking estadual médio de renda (FGV, 2020) — variável que não participou do modelo de clusterização — segue exatamente a hierarquia esperada entre os clusters (posição média 20 no Cluster 1, 91 no Cluster 2, 201 no Cluster 0), o que funciona como validação externa independente de que a segmentação captura um constructo real de desenvolvimento socioeconômico, e não um artefato do método."),

      // ===================== 8. CONCLUSÃO =====================
      h1("8. Conclusão"),
      p("A aplicação de K-Means sobre indicadores socioeconômicos padronizados de 295 municípios catarinenses produziu uma segmentação em três clusters — pequeno porte/renda mais baixa, polos urbanos consolidados e cidades médias em consolidação — estatisticamente razoável (silhueta 0,246, segunda maior entre K=2 a 10) e substantivamente interpretável, validada por método hierárquico alternativo e por uma variável de renda externa ao modelo."),
      p("O estudo confirma a utilidade da Análise de Clusters como ferramenta de descoberta de padrões em gestão territorial, na linha do referencial teórico revisado, mas também evidencia que a etapa de pré-processamento (aqui, a correção de erros de digitação, separador decimal e sobretudo o tratamento de zeros estruturais) é tão determinante para a validade dos resultados quanto a escolha do algoritmo — um zero mal interpretado como valor real teria distorcido os centróides de forma não trivial, alterando conclusões de política pública com impacto real sobre municípios."),
      p("Como agenda futura, sugere-se: (i) atualizar os indicadores FIRJAN, hoje defasados de 2018; (ii) investigar a causa raiz do IDEB relativamente baixo nos grandes centros urbanos por meio de dados escolares desagregados; e (iii) explorar algoritmos baseados em densidade (DBSCAN) ou hierárquicos com outras métricas de ligação como verificação adicional de robustez, dado que a fronteira entre os Clusters 0 e 2 mostrou sensibilidade ao método (Seção 5.4)."),

      // ===================== 9. REFERÊNCIAS =====================
      h1("9. Referências"),
      p("MacQueen, J. B. (1967). Some methods for classification and analysis of multivariate observations. In Proceedings of the Fifth Berkeley Symposium on Mathematical Statistics and Probability (Vol. 1, No. 1, pp. 281-297).", { align: AlignmentType.LEFT }),
      p("Hartigan, J. A., & Wong, M. A. (1979). A K-means clustering algorithm. Applied Statistics, 28(1), 100-108.", { align: AlignmentType.LEFT }),
      p("Kaufman, L., & Rousseeuw, P. J. (1990). Finding Groups in Data: An Introduction to Cluster Analysis. Wiley.", { align: AlignmentType.LEFT }),
      p("James, G., Witten, D., Hastie, T., & Tibshirani, R. (2013). An Introduction to Statistical Learning with Applications in R. Springer.", { align: AlignmentType.LEFT }),
      p("Géron, A. (2019). Mãos à Obra: Machine Learning com Scikit-Learn, Keras & TensorFlow. O'Reilly.", { align: AlignmentType.LEFT }),
      p("Instituto Brasileiro de Geografia e Estatística (IBGE). Cidades e Estados — Santa Catarina. Disponível em: https://www.ibge.gov.br/cidades-e-estados/sc.html", { align: AlignmentType.LEFT }),
      p("Federação das Indústrias do Estado do Rio de Janeiro (FIRJAN). Índice FIRJAN de Desenvolvimento Municipal (IFDM), 2018.", { align: AlignmentType.LEFT }),
      p("Fundação Getulio Vargas (FGV Social). Renda média da população, 2020.", { align: AlignmentType.LEFT }),
      p("Instituto Nacional de Estudos e Pesquisas Educacionais Anísio Teixeira (INEP). Índice de Desenvolvimento da Educação Básica (IDEB), 2023.", { align: AlignmentType.LEFT }),
      p("Cardoso, M. (2013). Wholesale customers. UCI Machine Learning Repository. https://doi.org/10.24432/C5030X (dataset original de referência do enunciado).", { align: AlignmentType.LEFT }),
    ],
  }],
});

Packer.toBuffer(doc).then((buffer) => {
  fs.writeFileSync(`${OUTPUTS}/Estudo_de_Caso_Analise_Clusters_SC.docx`, buffer);
  console.log("Word salvo.");
});
