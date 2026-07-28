# Painel de Concluintes — UNICEPLAC

Dashboard estático, responsivo e pronto para GitHub Pages, adaptado para a planilha de concluintes do período **2023/1 a 2025/2**.

A aplicação lê `dados.xlsx` diretamente no navegador, identifica a tabela mesmo no formato de tabela dinâmica, consolida cursos repetidos sob códigos diferentes e recalcula todos os indicadores após cada filtro. Não há backend, banco de dados, coleta de telemetria ou etapa de build obrigatória.

## Visões e indicadores

- Visão consolidada por denominação de curso e visão detalhada por código.
- Filtros por curso/código e por presença de concluintes.
- KPIs: total de concluintes, cursos ativos, média, mediana, maior curso, Top 5 e quantidade de cursos para atingir 80% do total.
- Ranking horizontal dos cursos.
- Gráfico de Pareto com linha acumulada e referência de 80%.
- Gráfico de rosca com Top 5 versus demais cursos.
- Distribuição dos cursos por faixas de concluintes.
- Curva de Lorenz e índice de Gini adaptado à concentração de concluintes.
- Quartis, desvio-padrão e coeficiente de variação.
- Tabela ordenável e exportação CSV em formato pt-BR.
- Carregamento local de outra planilha, sem envio do arquivo a servidores.

## Estrutura

```text
painel-concluintes-uniceplac/
├── index.html
├── dados.xlsx
├── README.md
├── .nojekyll
├── assets/
│   ├── logo-horizontal.png
│   ├── logo-vertical.png
│   └── logo-vertical-branca.png
├── css/
│   └── style.css
├── scss/
│   └── style.scss
└── js/
    └── app.js
```

## Publicar no GitHub Pages

1. Crie um repositório no GitHub.
2. Envie **todo o conteúdo desta pasta** para a raiz do repositório.
3. Abra **Settings → Pages**.
4. Em **Build and deployment**, escolha **Deploy from a branch**.
5. Selecione a branch `main` e a pasta `/ (root)`.
6. Salve.

Por linha de comando:

```bash
git init
git add .
git commit -m "Painel de concluintes UNICEPLAC"
git branch -M main
git remote add origin https://github.com/SEU_USUARIO/SEU_REPOSITORIO.git
git push -u origin main
```

## Testar localmente

Abrir o `index.html` com duplo clique normalmente bloqueia o `fetch()` da planilha. Use um servidor local:

```bash
python -m http.server 8080
```

Depois acesse `http://localhost:8080`.

## Atualizar a base

Substitua `dados.xlsx` por uma nova planilha e mantenha uma linha de cabeçalho que contenha:

- código do curso (`CODCURSO`, `CÓDIGO` ou equivalente);
- nome do curso (`NOME`, `CURSO` ou equivalente);
- uma coluna com a palavra `CONCLUÍDO` ou `CONCLUÍDOS`.

O parser procura automaticamente essas colunas e ignora linhas de total geral. A estrutura atual de células mescladas da planilha anexada é suportada.

Para trocar o nome do arquivo, altere a constante `DATA_FILE` no início de `js/app.js`.

## Tratamento dos dados

- Denominações iguais são consolidadas por uma chave sem acentos e com espaços normalizados.
- Os códigos originais são preservados e listados na tabela.
- Valores zero são mantidos.
- Valores negativos são convertidos para zero, por segurança.
- O total do painel é calculado pela soma das linhas. Caso exista um “Total Geral” divergente, o painel mostra um aviso.
- As estatísticas são recalculadas sobre o recorte filtrado.
- O índice de Gini é usado apenas como medida descritiva de concentração entre cursos; não representa desigualdade social ou avaliação de qualidade acadêmica.

## Dependências

As versões estão fixadas no `index.html`:

- Chart.js 4.5.1: https://www.chartjs.org/
- SheetJS CE 0.20.3: https://docs.sheetjs.com/

As bibliotecas são carregadas por CDN. Por isso, o navegador precisa de internet ao abrir o painel. A planilha e os cálculos permanecem locais no navegador.

## Referências de visualização

- Documentação de barras e gráficos mistos do Chart.js: https://www.chartjs.org/docs/latest/charts/bar.html
- Gráficos de rosca do Chart.js: https://www.chartjs.org/docs/latest/charts/doughnut
- Estrutura de Pareto: https://help.tableau.com/current/pro/desktop/pt-br/pareto.htm
- Linha acumulada em Pareto: https://www.ibm.com/docs/pt-br/watsonx/saas?topic=types-pareto-charts
- Conceito de curva de Lorenz e Gini: https://databank.worldbank.org/metadataglossary/world-development-indicators/series/SI.POV.GINI
- Publicação no GitHub Pages: https://docs.github.com/pages/getting-started-with-github-pages/creating-a-github-pages-site

## Observação

A base entregue é agregada por curso e não contém dados pessoais de alunos. Antes de publicar bases futuras, confirme que não há nomes, matrículas, documentos ou outros dados pessoais.
