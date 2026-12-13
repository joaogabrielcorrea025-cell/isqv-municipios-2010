# ISQV — Indicador Sintético de Qualidade de Vida dos municípios brasileiros, 2010

Material de reprodução do Trabalho de Curso **"Indicador Sintético de Qualidade de
Vida dos Municípios do Brasil em 2010: uma aplicação da Análise Fatorial Exploratória"**,
apresentado ao Bacharelado em Estatística e Ciência de Dados da Universidade Federal
de Mato Grosso em dezembro de 2026.

Autor: João Gabriel Correa de Alcantara

## Arquivos

| Arquivo | Conteúdo |
|---|---|
| `TCC_2_Codigo_completo.R` | Script único com toda a análise, em onze blocos: base de dados, seleção dos indicadores, estrutura fatorial, construção do indicador, validação, sensibilidade e análise territorial |
| `Base_final_ISQV.csv` | ISQV, as quatro dimensões, classes e posições dos 5.565 municípios |
| `Resultados_TCC.xlsx` | Todas as tabelas geradas pela análise, uma por aba |

## Dados

Atlas do Desenvolvimento Humano no Brasil (PNUD), referentes ao Censo Demográfico
de 2010 do IBGE, acessados pelo pacote `abjData` da Associação Brasileira de
Jurimetria. É necessária a versão de desenvolvimento do pacote, única que contém
a taxa de analfabetismo da população de 18 anos ou mais:

```r
install.packages("remotes")
remotes::install_github("abjur/abjData")
```

## Como reproduzir

Requer R 4.5.1 e os pacotes `abjData`, `psych`, `GPArotation`, `openxlsx`,
`ggplot2`, `scales`, `sf`, `ggspatial` e `geobr`.

1. Ajuste a variável `pasta_saida`, no BLOCO 0, para uma pasta do seu computador.
2. Rode o script do início ao fim.

A semente aleatória está fixada em 2026. Os mapas usam a malha municipal de 2010
do IBGE, baixada pelo pacote `geobr` na primeira execução.

## Licença

MIT. Os dados de origem são públicos e de autoria do PNUD e do IBGE.
