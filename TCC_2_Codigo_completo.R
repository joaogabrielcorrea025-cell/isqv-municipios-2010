# ==============================================================================
#  TCC – Análise Fatorial Exploratória na construção de um Indicador Sintético
#  de Qualidade de Vida (ISQV) para os municípios brasileiros – 2010
#
#  SCRIPT ÚNICO: análise completa + Excel de resultados + pasta de gráficos
#
#  Autor: João Gabriel Correa de Alcantara
#  Orientador: Prof. Dr. Ulisses Carlos Silva Ferreira
#
#  DADOS: pacote abjData (Associação Brasileira de Jurimetria), tabela pnud_muni,
#         ano 2010, 5.565 municípios (Atlas do Desenvolvimento Humano – PNUD).
#         O indicador t_analf18m só existe na versão do GitHub:
#           install.packages("remotes"); remotes::install_github("abjur/abjData")
#
#  INDICADORES (12): e_anosestudo, t_atraso_2_basico, t_flmed, p_med, p_formal, ren0,
#                    espvida, t_analf18m, rdpc, t_banagua, parede, t_luz
#
#  SAÍDA (pasta C:/Users/joao.alcantara/Documents/tcc/Resultados):
#    Resultados_TCC.xlsx   – todas as tabelas (a aba 00 lista cada procedimento e sua referência)
#    Base_final_ISQV.xlsx  – ISQV, dimensões e posições dos 5.565 municípios (também em .csv)
#    Graficos/             – todas as figuras do TCC em .jpg (sem título; o título vai no LaTeX)
#
#  MAPAS: usam a malha municipal do IBGE de 2010. Deixe o arquivo
#         malha_municipios_2010.rds dentro da pasta Resultados; se ele não existir,
#         o script tenta baixá-lo pelo pacote geobr (precisa de internet).
#
#  BLOCOS
#   0  Configuração, critérios e funções       6  Construção do ISQV
#   1  Base de dados e 33 candidatos           7  Validação externa e sensibilidade
#   2  Redundância entre candidatos            7B Comparação com a especificação inicial
#   3  Fatorabilidade e número de fatores      8  Regiões, UFs, Theil e mesorregiões
#   4  Solução fatorial, ajuste e resíduos     9  Conferência e ambiente
#   5  Confiabilidade e robustez               9B Conferência das correções da banca
#                                              10 Excel   |   11 Gráficos e mapas
#
#  REPRODUTIBILIDADE: set.seed(2026), análise paralela sequencial (mc.cores = 1),
#  rotação Oblimin com 20 pontos de partida.
# ==============================================================================


# ==============================================================================
# BLOCO 0 – CONFIGURAÇÃO, CRITÉRIOS E FUNÇÕES AUXILIARES
# ==============================================================================

rm(list = ls())
graphics.off()

pacotes <- c("abjData", "psych", "GPArotation", "openxlsx", "ggplot2", "scales", "sf", "ggspatial")
faltando <- pacotes[!pacotes %in% rownames(installed.packages())]
if (length(faltando) > 0) install.packages(faltando)
suppressMessages({ library(psych); library(GPArotation); library(openxlsx); library(ggplot2); library(scales) })
options(mc.cores = 1)
set.seed(2026)

# ---- Caminhos -----------------------------------------------------------------
pasta_saida <- "C:/Users/joao.alcantara/Documents/tcc/Resultados/Githhub"
pasta_graf  <- file.path(pasta_saida, "Graficos")
dir.create(pasta_graf, showWarnings = FALSE, recursive = TRUE)
arquivo_excel <- file.path(pasta_saida, "Resultados_TCC.xlsx")

FAZER_MAPAS <- TRUE       # FALSE: gera só os gráficos (sem mapas)
RODAR_BUSCA <- FALSE      # TRUE: refaz a busca de conjuntos do BLOCO 3 (cerca de 15 a 30 minutos)

# ---- Indicadores do ISQV --------------------------------------------------------
VARS <- c("e_anosestudo", "t_atraso_2_basico", "t_flmed",    # educação
          "p_med", "p_formal", "ren0",                        # trabalho
          "espvida", "t_analf18m", "rdpc",                    # renda e longevidade
          "t_banagua", "parede", "t_luz")                     # condições domiciliares

# ---- Critérios (definidos antes da análise; referências na aba 00 do Excel) ----
R_REDUNDANCIA   <- 0.90   # Field, Miles e Field (2012)
DET_MIN         <- 1e-5   # Field, Miles e Field (2012)
KMO_MIN         <- 0.70   # Matos e Rodrigues (2019, p. 44); Hongyu (2018)
MSA_MIN         <- 0.50   # Hair et al. (2009, p. 110); Hongyu (2018)
CARGA_MIN       <- 0.40   # Hair et al. (2009, p. 120, Tabela 3-2)
COMUN_MIN       <- 0.40   # Figueiredo Filho et al. (2014); Matos e Rodrigues (2019, p. 58)
MIN_POR_FATOR   <- 3      # Hair et al. (2009)
N_ITER_PARALELA <- 100    # réplicas da análise paralela de Horn (1965)
N_ROTACOES      <- 20     # pontos de partida da Oblimin (padrão do psych 2.6.5)

# ---- Classes do ISQV (faixas de 0,10, na lógica do IDHM – PNUD, 2013) -----------
LIMITES_CLASSES <- c(0, 0.30, 0.40, 0.50, 0.60, 0.70, 0.80, 1)
ROTULOS_CLASSES <- c("Muito baixo (< 0,30)", "Baixo (0,30 a 0,40)",
                     "M\u00e9dio-baixo (0,40 a 0,50)", "M\u00e9dio (0,50 a 0,60)",
                     "M\u00e9dio-alto (0,60 a 0,70)", "Alto (0,70 a 0,80)",
                     "Muito alto (\u2265 0,80)")

# ---- Funções auxiliares --------------------------------------------------------
excel <- list()
guardar <- function(nome, df) excel[[nome]] <<- as.data.frame(df)

ajustar <- function(v, k, dados = base, rot = "oblimin", fm = "pa", inicios = N_ROTACOES)
  suppressWarnings(suppressMessages(fa(dados[v], nfactors = k, fm = fm, rotate = rot,
                                       scores = "regression", n.rotations = inicios)))
congruencia <- function(a, b) min(apply(abs(factor.congruence(a, b, digits = 6)), 1, max))
minmax      <- function(x) (x - min(x)) / (max(x) - min(x))

# ---- Aba 00: cada procedimento, como foi feito e a referência que o sustenta ---
guardar("00_Metodos_e_referencias", data.frame(stringsAsFactors = FALSE, rbind(
  c("Dados", "Atlas do Desenvolvimento Humano 2010, 5.565 munic\u00EDpios", "abjData::pnud_muni", "PNUD (2013); Trecenti e Witkoski (2022)"),
  c("Padroniza\u00E7\u00E3o", "Matriz de correla\u00E7\u00E3o de Pearson (vari\u00E1veis padronizadas)", "cor()", "Hair et al. (2009)"),
  c("Redund\u00E2ncia", "Nenhum par com |r| > 0,90", "R_REDUNDANCIA", "Field, Miles e Field (2012)"),
  c("Multicolinearidade", "Determinante de R >= 0,00001", "DET_MIN", "Field, Miles e Field (2012)"),
  c("Fatorabilidade global", "KMO >= 0,70 (m\u00EDnimo 0,50; ideal >= 0,70)", "KMO_MIN", "Kaiser (1974); Matos e Rodrigues (2019, p. 43-44); Hongyu (2018)"),
  c("Fatorabilidade individual", "MSA >= 0,50", "MSA_MIN", "Hair et al. (2009, p. 110); Hongyu (2018)"),
  c("Esfericidade", "Teste de Bartlett, p < 0,05", "cortest.bartlett()", "Matos e Rodrigues (2019, p. 43); Hair et al. (2009, p. 110)"),
  c("N\u00FAmero de fatores", "Kaiser, scree, vari\u00E2ncia acumulada e an\u00E1lise paralela (100 r\u00E9plicas, PC e FA)", "fa.parallel()", "Horn (1965); Matos e Rodrigues (2019, p. 28-32); Hongyu (2018)"),
  c("Admissibilidade", "Sem caso Heywood (comunalidade < 1) e >= 2 indicadores salientes por fator", "BLOCO 3.4", "Hair et al. (2009, p. 604); Matos e Rodrigues (2019, p. 22)"),
  c("Extra\u00E7\u00E3o", "Fatores principais (PAF)", "fa(fm = 'pa')", "Matos e Rodrigues (2019, p. 27 e 33); Hair et al. (2009)"),
  c("Rota\u00E7\u00E3o", "Oblimin, 20 pontos de partida (compara\u00E7\u00E3o: Varimax e Promax)", "fa(rotate = 'oblimin')", "Bernaards e Jennrich (2005); Matos e Rodrigues (2019, p. 37-39); Revelle (2026)"),
  c("Interpreta\u00E7\u00E3o", "Matriz padr\u00E3o; carga saliente >= 0,40; sem carga cruzada", "CARGA_MIN", "Hair et al. (2009, p. 119-120); Matos e Rodrigues (2019, p. 21 e 45)"),
  c("Comunalidade", "h2 >= 0,40", "COMUN_MIN", "Figueiredo Filho et al. (2014); Matos e Rodrigues (2019, p. 58); Hair et al. (2009, p. 121)"),
  c("Ajuste", "RMSR, % de res\u00EDduos > 0,05, TLI e RMSEA (IC 90%)", "BLOCO 4", "Field, Miles e Field (2012); Tucker e Lewis (1973); Browne e Cudeck (1993); Hu e Bentler (1999); Hair et al. (2009, p. 573)"),
  c("Confiabilidade", "Alfa de Cronbach padronizado (>= 0,70)", "BLOCO 5", "Cronbach (1951); Hair et al. (2009, p. 126)"),
  c("Estabilidade", "Congru\u00EAncia de Tucker entre m\u00E9todos, metades e regi\u00F5es (>= 0,95 igual; 0,85-0,94 semelhante)", "factor.congruence()", "Lorenzo-Seva e Ten Berge (2006)"),
  c("Escores", "M\u00E9todo de regress\u00E3o (escores refinados); determina\u00E7\u00E3o dos escores", "fa(scores = 'regression')", "Grice (2001); DiStefano, Zhu e M\u00EEndril\u0103 (2009); Matos e Rodrigues (2019, p. 23-25)"),
  c("Normaliza\u00E7\u00E3o", "Min-max de cada dimens\u00E3o (0 a 1)", "minmax()", "OECD (2008); Juli\u00E3o e Lima (2020, p. 16-17)"),
  c("Agrega\u00E7\u00E3o", "M\u00E9dia simples das 4 dimens\u00F5es (pesos iguais)", "rowMeans()", "OECD (2008)"),
  c("Classes", "Faixas fixas de 0,10 (l\u00F3gica do IDHM), estendidas at\u00E9 0,30", "LIMITES_CLASSES", "PNUD (2013)"),
  c("Valida\u00E7\u00E3o externa", "Correla\u00E7\u00E3o de Pearson e de Spearman com IDHM e Gini", "BLOCO 7", "Figueiredo Filho et al. (2014, p. 193)"),
  c("Sensibilidade", "Pesos pela vari\u00E2ncia, escore z, percentil e escores n\u00E3o refinados", "BLOCO 7", "OECD (2008); DiStefano, Zhu e M\u00EEndril\u0103 (2009)"),
  c("Compara\u00E7\u00E3o territorial", "Mediana e quartis do ISQV por regi\u00E3o, UF e mesorregi\u00E3o", "BLOCO 8", "Elabora\u00E7\u00E3o pr\u00F3pria (o munic\u00EDpio \u00E9 a unidade de an\u00E1lise)"),
  c("Desigualdade", "\u00CDndice de Theil-T decomposto entre e dentro das regi\u00F5es", "BLOCO 8", "Theil (1967)"),
  c("Software", "R; psych; GPArotation; sf; ggplot2; openxlsx", "BLOCO 9", "R Core Team (2025); Revelle (2026); Bernaards e Jennrich (2005); Pebesma (2018); Wickham (2016)")
)))
names(excel[["00_Metodos_e_referencias"]]) <- c("Etapa", "Procedimento", "Onde_no_codigo", "Referencia")


# ==============================================================================
# BLOCO 1 – BASE DE DADOS (abjData) E INDICADORES CANDIDATOS
# ==============================================================================

data("pnud_muni",   package = "abjData")
data("pnud_siglas", package = "abjData")
base <- as.data.frame(pnud_muni[pnud_muni$ano == 2010, ])
base <- base[order(base$codmun7), ]; rownames(base) <- NULL
dic  <- as.data.frame(pnud_siglas); dic$sigla <- tolower(dic$sigla)
if (!"t_analf18m" %in% names(base)) stop(
  "O abjData instalado n\u00E3o tem a vari\u00E1vel t_analf18m. Atualize: remotes::install_github('abjur/abjData') ",
  "e reinicie o R.")

uf_tab <- data.frame(
  uf    = c(11,12,13,14,15,16,17,21,22,23,24,25,26,27,28,29,31,32,33,35,41,42,43,50,51,52,53),
  sigla = c("RO","AC","AM","RR","PA","AP","TO","MA","PI","CE","RN","PB","PE","AL","SE","BA",
            "MG","ES","RJ","SP","PR","SC","RS","MS","MT","GO","DF"))
base$UF     <- uf_tab$sigla[match(base$uf, uf_tab$uf)]
base$Regiao <- c("Norte", "Nordeste", "Sudeste", "Sul", "Centro-Oeste")[base$uf %/% 10]

# 33 candidatos (critérios conceituais C1 a C5)
# Sentido: 1 = maior valor é mais favorável; -1 = maior valor é menos favorável
candidatos <- data.frame(
  Variavel = c("espvida", "mort1",
               "e_anosestudo", "t_analf18m", "t_flfund", "t_flmed", "t_flpre", "t_flsuper",
               "t_atraso_2_basico", "t_freq0a3", "t_fundin_todos", "p_med",
               "rdpc", "rdpc1", "pmpob", "pind", "gini",
               "t_ativ", "t_des", "p_formal", "trabcc", "ren0", "renocup", "t_nestuda_ntrab_mmeio",
               "t_agua", "t_banagua", "t_dens", "t_lixo", "t_luz", "agua_esgoto", "parede",
               "t_rmaxidoso", "t_ocupdesloc_1"),
  Aspecto  = c(rep("Sa\u00FAde", 2), rep("Educa\u00E7\u00E3o", 10), rep("Renda e pobreza", 5),
               rep("Trabalho", 7), rep("Domic\u00EDlio", 7), rep("Vulnerabilidade", 2)),
  Sentido  = c(1, -1,  1, -1, 1, 1, 1, 1, -1, 1, -1, 1,  1, 1, -1, -1, -1,
               1, -1, 1, 1, -1, 1, -1,  1, 1, -1, 1, 1, -1, -1,  -1, -1),
  stringsAsFactors = FALSE)
candidatos$Nome <- dic$nome_curto[match(candidatos$Variavel, dic$sigla)]
sentido <- setNames(candidatos$Sentido, candidatos$Variavel)

Xc <- base[candidatos$Variavel]
guardar("01_Verificacao", data.frame(
  Item  = c("Fonte dos dados", "Munic\u00EDpios (2010)", "Valores ausentes nos candidatos",
            "C\u00F3digos de munic\u00EDpio duplicados", "Indicadores candidatos"),
  Valor = c("abjData (pnud_muni)", nrow(base), sum(is.na(Xc)), sum(duplicated(base$codmun7)), nrow(candidatos))))
guardar("02_Candidatos", candidatos[, c("Variavel", "Nome", "Aspecto", "Sentido")])
cat("BLOCO 1 conclu\u00EDdo:", nrow(base), "munic\u00EDpios e", nrow(candidatos), "candidatos\n")


# ==============================================================================
# BLOCO 2 – REDUNDÂNCIA ENTRE OS CANDIDATOS
# ==============================================================================

Rc <- cor(Xc); Rc[lower.tri(Rc, diag = TRUE)] <- NA
idx <- which(abs(Rc) > R_REDUNDANCIA, arr.ind = TRUE)
redundantes <- data.frame(Variavel_1 = rownames(Rc)[idx[, 1]], Variavel_2 = colnames(Rc)[idx[, 2]],
                          Correlacao = round(Rc[idx], 3))
guardar("03_Pares_redundantes", redundantes)     # não podem entrar juntos no mesmo conjunto
cat("BLOCO 2 conclu\u00EDdo:", nrow(redundantes), "pares redundantes entre os candidatos\n")


# ==============================================================================
# BLOCO 3 – SELEÇÃO DO CONJUNTO E NÚMERO DE FATORES
# ==============================================================================

# 3.1 Avaliação de um conjunto candidato segundo todos os critérios
avaliar_conjunto <- function(v, k) {
  R <- cor(base[v]); km <- KMO(R)
  f  <- ajustar(v, k); L <- unclass(f$loadings); h <- f$communality
  ml <- ajustar(v, k, fm = "ml")
  dono <- apply(abs(L), 1, which.max); mx <- apply(abs(L), 1, max)
  grupo <- candidatos$Aspecto[match(v, candidatos$Variavel)]
  grupo[grupo %in% c("Sa\u00FAde", "Renda e pobreza")] <- "Socioecon\u00F4mico"
  maj <- sapply(seq_len(k), function(j) { t <- table(grupo[dono == j])
  if (length(t) && max(t) / sum(t) >= 0.6) names(which.max(t)) else NA })
  c(Sem_redundancia   = !any(abs(R[upper.tri(R)]) > R_REDUNDANCIA),
    Determinante      = det(R) >= DET_MIN,
    KMO               = km$MSA >= KMO_MIN,
    MSA_individual    = min(km$MSAi) >= MSA_MIN,
    Sem_Heywood_PAF   = max(h) < 1,
    Sem_Heywood_ML    = max(ml$communality) < 1,
    Comunalidade      = min(h) >= COMUN_MIN,
    Carga_saliente    = all(mx >= CARGA_MIN),
    Sem_carga_cruzada = !any(rowSums(abs(L) >= CARGA_MIN) > 1),
    Tres_por_fator    = all(tabulate(dono, k) >= MIN_POR_FATOR),
    Coerencia_fatores = !any(is.na(maj)) && !any(duplicated(maj)))
}

# 3.2 Busca sistemática (opcional; RODAR_BUSCA <- TRUE). Procedimento usado na seleção:
#     busca local estocástica (acrescentar, retirar ou trocar um indicador por passo), 60 partidas
#     por número de fatores (3 e 4) e 350 passos por partida. Cada conjunto recebe uma penalidade
#     pelo número de critérios violados; entre os que violam zero critérios, a pontuação é
#     TLI - 3 x max(0; RMSEA - 0,06) + 0,004 x (indicadores - 11).
#     Na busca, a rotação usa um único ponto de partida (n.rotations = 1), como na busca original;
#     o conjunto escolhido é reestimado depois com N_ROTACOES pontos de partida (BLOCOS 3.4 e 4).
if (RODAR_BUSCA) {
  OBRIG <- c("rdpc", "espvida", "e_anosestudo")                  # renda, longevidade e educação
  SAN   <- c("t_banagua", "agua_esgoto", "t_agua")               # ao menos um de saneamento
  DOM   <- candidatos$Variavel[candidatos$Aspecto == "Domic\u00EDlio"]
  GRUPO <- setNames(candidatos$Aspecto, candidatos$Variavel)
  GRUPO[GRUPO %in% c("Sa\u00FAde", "Renda e pobreza")] <- "Socioecon\u00F4mico"
  red_list <- lapply(seq_len(nrow(redundantes)), function(i) unlist(redundantes[i, 1:2]))
  R0 <- cor(base[candidatos$Variavel]); todos <- candidatos$Variavel
  violacoes <- function(v, k) {
    viol <- 5 * (!all(OBRIG %in% v)) + max(0, 11 - length(v)) +
      3 * sum(sapply(red_list, function(p) all(p %in% v))) +
      max(0, 3 - sum(v %in% DOM)) + 2 * (!any(v %in% SAN))
    Rv <- R0[v, v]; if (det(Rv) < DET_MIN) viol <- viol + 3
    f <- tryCatch(suppressWarnings(suppressMessages(fa(Rv, k, n.obs = nrow(base), fm = "pa", rotate = "oblimin", n.rotations = 1))),
                  error = function(e) NULL)
    if (is.null(f)) return(list(viol = 99))
    if (tryCatch(KMO(Rv)$MSA, error = function(e) 0) < KMO_MIN) viol <- viol + 3
    L <- unclass(f$loadings); h <- f$communality; dono <- apply(abs(L), 1, which.max)
    viol <- viol + 5 * (max(h) >= .99) + sum(h < COMUN_MIN) + sum(apply(abs(L), 1, max) < CARGA_MIN) +
      sum(rowSums(abs(L) >= CARGA_MIN) > 1) + sum(pmax(0, MIN_POR_FATOR - tabulate(dono, k)))
    maj <- sapply(1:k, function(j) { x <- GRUPO[names(dono)[dono == j]]; if (!length(x)) return(NA)
    t <- table(x); if (max(t) / sum(t) >= .6) names(which.max(t)) else NA })
    viol <- viol + 2 * sum(is.na(maj)) + 2 * sum(duplicated(na.omit(maj)))
    if (viol == 0) { ml <- tryCatch(suppressWarnings(suppressMessages(fa(Rv, k, n.obs = nrow(base), fm = "ml", rotate = "oblimin", n.rotations = 1))),
                                    error = function(e) NULL)
    if (is.null(ml) || max(ml$communality) >= .99) viol <- viol + 2 }
    list(viol = viol, TLI = f$TLI, RMSEA = f$RMSEA[1])
  }
  pontuar <- function(v, k) { a <- violacoes(v, k)
  if (a$viol > 0) -10 - a$viol else a$TLI - 3 * max(0, a$RMSEA - 0.06) + 0.004 * (length(v) - 11) }
  INICIAIS <- list(c("espvida", "e_anosestudo", "t_analf18m", "t_flmed", "t_atraso_2_basico", "rdpc", "t_ativ",
                     "t_lixo", "parede", "t_dens", "agua_esgoto"),
                   c("e_anosestudo", "espvida", "p_formal", "parede", "pmpob", "rdpc", "t_analf18m",
                     "t_atraso_2_basico", "t_banagua", "t_flmed", "t_luz"))
  achados <- list()
  for (k in 3:4) for (semente in 1:60) {
    set.seed(semente)
    v <- if (semente %% 2 == 0) INICIAIS[[1 + (semente %/% 2) %% 2]] else
      unique(c(OBRIG, sample(SAN, 1), sample(setdiff(todos, OBRIG), sample(8:12, 1))))
    sc <- pontuar(v, k); melhor <- list(v = sort(v), s = sc)
    for (it in 1:350) {
      w <- v; livres <- setdiff(w, OBRIG); tipo <- sample(c("add", "rem", "swap"), 1)
      if (tipo == "add" && length(w) < 18) w <- c(w, sample(setdiff(todos, w), 1))
      if (tipo == "rem" && length(livres)) w <- setdiff(w, sample(livres, 1))
      if (tipo == "swap" && length(livres)) w <- c(setdiff(w, sample(livres, 1)), sample(setdiff(todos, w), 1))
      s2 <- pontuar(w, k); temp <- max(0.002, 0.05 * (1 - it / 350))
      if (s2 > sc || runif(1) < exp((s2 - sc) / temp)) { v <- w; sc <- s2 }
      if (sc > melhor$s) melhor <- list(v = sort(v), s = sc)
    }
    if (melhor$s > -5) achados[[length(achados) + 1]] <- data.frame(
      Fatores = k, Indicadores = length(melhor$v), Pontuacao = melhor$s, Conjunto = paste(melhor$v, collapse = ", "))
  }
  set.seed(2026)
  busca <- do.call(rbind, achados); busca <- busca[!duplicated(busca[c("Fatores", "Conjunto")]), ]
  busca <- busca[order(-busca$Pontuacao), ]
  guardar("04_Busca_sistematica", busca)
  print(table(busca$Fatores)); print(head(busca, 10))
}

# 3.3 Conjunto selecionado (definido no BLOCO 0) – estatísticas descritivas e correlações
X <- base[VARS]
guardar("05_Descritivas", data.frame(
  Variavel = VARS, Nome = candidatos$Nome[match(VARS, candidatos$Variavel)],
  Media = colMeans(X), DP = apply(X, 2, sd), Minimo = apply(X, 2, min), Q1 = apply(X, 2, quantile, .25),
  Mediana = apply(X, 2, median), Q3 = apply(X, 2, quantile, .75), Maximo = apply(X, 2, max),
  CV_pct = 100 * apply(X, 2, sd) / colMeans(X), Assimetria = apply(X, 2, skew), row.names = NULL))
R <- cor(X)
guardar("06_Correlacoes", data.frame(Variavel = VARS, round(R, 3), row.names = NULL))

# 3.4 Número de fatores: Kaiser, scree, análise paralela e admissibilidade (1 a 5)
ev <- eigen(R)$values
pa <- suppressMessages(fa.parallel(X, fm = "pa", fa = "both", n.iter = N_ITER_PARALELA, plot = FALSE))
solucoes <- do.call(rbind, lapply(1:5, function(k) {
  f <- ajustar(VARS, k); L <- unclass(f$loadings)
  dono <- apply(abs(L), 1, which.max); sal <- apply(abs(L), 1, max) >= CARGA_MIN
  min_sal <- min(sapply(seq_len(k), function(j) sum(dono == j & sal)))
  data.frame(Fatores = k, Maior_comunalidade = max(f$communality), Menor_salientes_por_fator = min_sal,
             TLI = f$TLI, RMSEA = f$RMSEA[1], RMSR = f$rms,
             Admissivel = ifelse(max(f$communality) < 1 && min_sal >= 2, "Sim", "N\u00E3o"))
}))
limite_k <- max(pa$nfact, sum(ev > 1))
K <- max(solucoes$Fatores[solucoes$Admissivel == "Sim" & solucoes$Fatores <= limite_k])
guardar("07_Criterios_n_fatores", data.frame(
  Criterio = c("Kaiser (autovalor > 1)", "An\u00E1lise paralela \u2013 componentes", "An\u00E1lise paralela \u2013 fatores",
               "Decis\u00E3o: maior solu\u00E7\u00E3o admiss\u00EDvel"),
  Fatores = c(sum(ev > 1), pa$ncomp, pa$nfact, K)))
guardar("08_Solucoes_1_a_5_fatores", solucoes)
guardar("09_Autovalores", data.frame(
  Ordem = seq_along(ev), Autovalor = ev, Variancia_acumulada_pct = 100 * cumsum(ev) / length(ev),
  PC_observado = pa$pc.values, PC_simulado = pa$pc.sim, FA_observado = pa$fa.values, FA_simulado = pa$fa.sim))
criterios_ok <- avaliar_conjunto(VARS, K)
guardar("10_Criterios_conjunto_final", data.frame(Criterio = names(criterios_ok),
                                                  Atende = ifelse(criterios_ok, "Sim", "N\u00E3o")))
if (!all(criterios_ok)) warning("O conjunto final n\u00E3o atende a todos os crit\u00E9rios: ",
                                paste(names(criterios_ok)[!criterios_ok], collapse = ", "))
cat("BLOCO 3 conclu\u00EDdo:", length(VARS), "indicadores |", K, "fatores | crit\u00E9rios atendidos:",
    sum(criterios_ok), "de", length(criterios_ok), "\n")


# ==============================================================================
# BLOCO 4 – SOLUÇÃO FATORIAL FINAL, ORIENTAÇÃO E RESÍDUOS
# ==============================================================================

afe <- ajustar(VARS, K)
kmo <- KMO(R); bt <- cortest.bartlett(R, n = nrow(base))

# Cada dimensão é identificada por uma variável-âncora; o sinal do fator é ajustado
# para que valores MAIORES indiquem condição MAIS favorável.
ancoras <- data.frame(Dimensao = c("Educacao", "Trabalho", "Renda_Longevidade", "Domicilio"),
                      Nome     = c("Educa\u00E7\u00E3o", "Trabalho", "Renda e longevidade", "Condi\u00E7\u00F5es domiciliares"),
                      Ancora   = c("e_anosestudo", "p_formal", "espvida", "t_banagua"),
                      stringsAsFactors = FALSE)
orientar <- function(f, v) {
  L   <- unclass(f$loadings)
  col <- sapply(ancoras$Ancora, function(a) which.max(abs(L[a, ])))
  if (any(duplicated(col))) stop("Duas \u00E2ncoras no mesmo fator \u2013 revisar a solu\u00E7\u00E3o.")
  sinal <- sign(L[cbind(match(ancoras$Ancora, rownames(L)), col)]) * sentido[ancoras$Ancora]
  S_estr <- L %*% f$Phi
  R2  <- diag(t(S_estr) %*% solve(cor(base[v]), S_estr))          # determinação (Grice, 2001)
  P   <- sweep(L[, col, drop = FALSE], 2, sinal, `*`)
  esc <- sweep(f$scores[, col, drop = FALSE], 2, sinal, `*`)
  Phi <- f$Phi[col, col] * outer(sinal, sinal)
  S   <- sweep(S_estr[, col, drop = FALSE], 2, sinal, `*`)
  colnames(P) <- colnames(esc) <- colnames(Phi) <- rownames(Phi) <- colnames(S) <- ancoras$Dimensao
  list(P = P, S = S, escores = esc, Phi = Phi, R2 = R2[col])
}
o <- orientar(afe, VARS)

res_v <- afe$residual[upper.tri(afe$residual)]
guardar("11_Ajuste_final", data.frame(
  Medida = c("Indicadores", "Fatores", "KMO global", "Menor MSA", "Indicador de menor MSA",
             "Bartlett qui-quadrado", "Bartlett gl", "Bartlett p-valor", "Determinante de R",
             "RMSR", "Res\u00EDduos > 0,05 (%)", "Maior res\u00EDduo absoluto", "TLI", "RMSEA",
             "RMSEA \u2013 IC 90% inferior", "RMSEA \u2013 IC 90% superior", "Qui-quadrado do modelo", "gl do modelo",
             "Vari\u00E2ncia comum explicada (%)", "Maior comunalidade", "Menor comunalidade", "Casos Heywood"),
  Valor  = c(length(VARS), K, round(kmo$MSA, 3), round(min(kmo$MSAi), 3), names(which.min(kmo$MSAi)),
             round(bt$chisq, 1), bt$df, signif(bt$p.value, 3), signif(det(R), 3),
             round(afe$rms, 4), round(100 * mean(abs(res_v) > 0.05), 1), round(max(abs(res_v)), 3),
             round(afe$TLI, 3), round(afe$RMSEA[1], 3), round(afe$RMSEA[2], 3), round(afe$RMSEA[3], 3),
             round(afe$STATISTIC, 1), afe$dof, round(100 * sum(afe$communality) / length(VARS), 1),
             round(max(afe$communality), 3), round(min(afe$communality), 3),
             ifelse(any(afe$communality >= 1), "Sim", "N\u00E3o"))))
guardar("11b_MSA_individual", data.frame(Variavel = names(kmo$MSAi), MSA = round(kmo$MSAi, 3), row.names = NULL))

principal <- apply(abs(o$P), 1, which.max)
cargas <- data.frame(Variavel = rownames(o$P), Nome = candidatos$Nome[match(rownames(o$P), candidatos$Variavel)],
                     round(o$P, 3), Comunalidade = round(afe$communality[rownames(o$P)], 3),
                     Especificidade = round(1 - afe$communality[rownames(o$P)], 3),
                     Dimensao = ancoras$Nome[principal], row.names = NULL)
guardar("12_Cargas_fatoriais", cargas[order(principal, -apply(abs(o$P), 1, max)), ])
guardar("12b_Matriz_estrutura", data.frame(Variavel = rownames(o$S), round(o$S, 3), row.names = NULL))
guardar("13_Correlacao_dimensoes", data.frame(Dimensao = ancoras$Nome, round(o$Phi, 3), row.names = NULL))
cat("BLOCO 4 conclu\u00EDdo: KMO =", round(kmo$MSA, 3), "| TLI =", round(afe$TLI, 3),
    "| RMSEA =", round(afe$RMSEA[1], 3), "\n")


# ==============================================================================
# BLOCO 5 – CONFIABILIDADE E ROBUSTEZ
# ==============================================================================

alfa_padronizado <- function(v, s) { Rm <- cor(base[v]) * outer(s, s); k <- length(v); k / (k - 1) * (1 - k / sum(Rm)) }
guardar("14_Confiabilidade", do.call(rbind, lapply(seq_len(K), function(j) {
  v <- rownames(o$P)[principal == j]
  data.frame(Dimensao = ancoras$Nome[j], Indicadores = paste(v, collapse = ", "),
             Alfa_Cronbach = alfa_padronizado(v, sign(o$P[v, j])), Determinacao_escores = o$R2[j])
})))

cruzadas <- sapply(c(varimax = "varimax", oblimin = "oblimin", promax = "promax"), function(r) {
  L <- unclass(ajustar(VARS, K, rot = r, inicios = if (r == "oblimin") N_ROTACOES else 1)$loadings)
  sum(rowSums(abs(L) >= CARGA_MIN) > 1)
})
f_minres <- ajustar(VARS, K, fm = "minres"); f_ml <- ajustar(VARS, K, fm = "ml")
set.seed(2026)
sorteios <- replicate(20, sample(nrow(base), nrow(base) / 2), simplify = FALSE)
metades  <- sapply(sorteios, function(i)
  congruencia(ajustar(VARS, K, dados = base[i, ]), ajustar(VARS, K, dados = base[-i, ])))
guardar("15_Robustez", data.frame(
  Teste = c("Congru\u00EAncia PAF x MinRes", "Maior comunalidade \u2013 MinRes",
            "Congru\u00EAncia PAF x M\u00E1xima verossimilhan\u00E7a", "Maior comunalidade \u2013 M\u00E1xima verossimilhan\u00E7a",
            "Metades aleat\u00F3rias: congru\u00EAncia m\u00EDnima", "Metades aleat\u00F3rias: congru\u00EAncia m\u00E9dia",
            "Cargas cruzadas \u2013 Varimax", "Cargas cruzadas \u2013 Oblimin", "Cargas cruzadas \u2013 Promax"),
  Resultado = c(congruencia(afe, f_minres), max(f_minres$communality),
                congruencia(afe, f_ml), max(f_ml$communality),
                min(metades), mean(metades), cruzadas)))
regioes_nomes <- c("Sul", "Sudeste", "Centro-Oeste", "Nordeste", "Norte")
guardar("16_Congruencia_regioes", do.call(rbind, lapply(regioes_nomes, function(r) {
  fr <- ajustar(VARS, K, dados = base[base$Regiao == r, ])
  data.frame(Regiao = r, Municipios = sum(base$Regiao == r), Congruencia = congruencia(afe, fr),
             Menor_comunalidade = min(fr$communality), Indicador = names(which.min(fr$communality)))
})))
cat("BLOCO 5 conclu\u00EDdo\n")


# ==============================================================================
# BLOCO 6 – CONSTRUÇÃO DO ISQV
# ==============================================================================
# Cada dimensão é reescalonada para 0 a 1 (min-max) e o ISQV é a média simples.

dim01 <- apply(o$escores, 2, minmax)
ISQV  <- rowMeans(dim01)

mun <- data.frame(codmun7 = base$codmun7, Municipio = base$municipio, UF = base$UF,
                  Regiao = base$Regiao, Populacao = base$pesotot, dim01, ISQV = ISQV)
mun$Classe         <- cut(mun$ISQV, LIMITES_CLASSES, labels = ROTULOS_CLASSES, right = FALSE, include.lowest = TRUE)
mun$Ranking_Brasil <- rank(-mun$ISQV, ties.method = "min")
mun$Ranking_UF     <- ave(-mun$ISQV, mun$UF, FUN = function(x) rank(x, ties.method = "min"))
mun$Ranking_IDHM   <- rank(-base$idhm, ties.method = "min")
mun$IDHM           <- base$idhm
mun <- mun[order(mun$Ranking_Brasil), ]

guardar("17_Municipios_ISQV", mun)
guardar("18_Distribuicao_ISQV", data.frame(
  Estatistica = c("M\u00EDnimo", "1\u00BA quartil", "Mediana", "M\u00E9dia", "3\u00BA quartil", "M\u00E1ximo", "Desvio-padr\u00E3o", "Assimetria"),
  Valor = c(quantile(ISQV, c(0, .25, .5)), mean(ISQV), quantile(ISQV, c(.75, 1)), sd(ISQV), skew(ISQV))))
guardar("19_Classes_ISQV", as.data.frame(table(Classe = mun$Classe), responseName = "Municipios"))
guardar("19b_Distribuicao_dimensoes", data.frame(
  Dimensao = ancoras$Nome, Minimo = apply(dim01, 2, min), Q1 = apply(dim01, 2, quantile, .25),
  Mediana = apply(dim01, 2, median), Media = colMeans(dim01), Q3 = apply(dim01, 2, quantile, .75),
  Maximo = apply(dim01, 2, max), Assimetria = apply(dim01, 2, skew), row.names = NULL))
cat("BLOCO 6 conclu\u00EDdo: ISQV entre", round(min(ISQV), 3), "e", round(max(ISQV), 3), "\n")


# ==============================================================================
# BLOCO 7 – VALIDAÇÃO EXTERNA, SENSIBILIDADE E DISCORDÂNCIAS
# ==============================================================================

correl <- function(x, y) c(Pearson = cor(x, y), Spearman = cor(x, y, method = "spearman"))
guardar("20_Validacao", data.frame(
  Comparacao = c("ISQV x IDHM", "ISQV x IDHM Renda", "ISQV x IDHM Educa\u00E7\u00E3o", "ISQV x IDHM Longevidade",
                 "ISQV x \u00CDndice de Gini", paste(ancoras$Nome, "x IDHM")),
  rbind(correl(ISQV, base$idhm), correl(ISQV, base$idhm_r), correl(ISQV, base$idhm_e),
        correl(ISQV, base$idhm_l), correl(ISQV, base$gini),
        t(sapply(seq_len(K), function(j) correl(dim01[, j], base$idhm))))))

top100 <- function(x) order(-x)[1:100]
comparar <- function(x, versao) data.frame(
  Versao = versao, Spearman_ISQV = cor(x, ISQV, method = "spearman"),
  Top100_em_comum = length(intersect(top100(x), top100(ISQV))),
  Spearman_IDHM = cor(x, base$idhm, method = "spearman"))
pesos_var <- colSums(o$P^2) / sum(o$P^2)
guardar("21_Sensibilidade", rbind(
  comparar(ISQV, "Principal (pesos iguais; min-max)"),
  comparar(as.numeric(dim01 %*% pesos_var), "Pesos pela vari\u00E2ncia de cada fator"),
  comparar(rowMeans(scale(o$escores)), "Normaliza\u00E7\u00E3o por escore z"),
  comparar(rowMeans(apply(o$escores, 2, rank)), "Normaliza\u00E7\u00E3o por percentil"),
  comparar(rowMeans(apply(sapply(seq_len(K), function(j) {        # média dos indicadores salientes
    v <- rownames(o$P)[principal == j]; rowMeans(sweep(scale(base[v]), 2, sign(o$P[v, j]), `*`)) }), 2, minmax)),
    "Escores pela m\u00E9dia dos indicadores de cada dimens\u00E3o")))

guardar("22_Influencia_variaveis", do.call(rbind, lapply(VARS, function(v) {
  vv <- setdiff(VARS, v); f <- ajustar(vv, K); L <- unclass(f$loadings)
  dono <- apply(abs(L), 1, which.max)
  s <- sapply(seq_len(K), function(j) { a <- names(dono)[dono == j]; if (!length(a)) return(1)
  a <- a[which.max(abs(L[a, j]))]; sign(L[a, j]) * sentido[a] })
  iv <- rowMeans(apply(sweep(f$scores, 2, s, `*`), 2, minmax))
  data.frame(Variavel_retirada = v, Spearman_ISQV = cor(iv, ISQV, method = "spearman"),
             TLI = f$TLI, RMSEA = f$RMSEA[1], Maior_comunalidade = max(f$communality))
})))

mun$Diferenca_IDHM <- mun$Ranking_IDHM - mun$Ranking_Brasil     # > 0: melhor posição no ISQV
cols_disc <- c("Municipio", "UF", "Regiao", "Populacao", "ISQV", "Ranking_Brasil", "Ranking_IDHM", "Diferenca_IDHM")
ord <- order(mun$Diferenca_IDHM)
guardar("22b_Discordancias_resumo", data.frame(
  Medida = c("Diferen\u00E7a absoluta m\u00E9dia de posi\u00E7\u00E3o", "Diferen\u00E7a absoluta mediana",
             "Maior diferen\u00E7a absoluta", "Munic\u00EDpios com diferen\u00E7a > 1.000 posi\u00E7\u00F5es"),
  Valor = c(mean(abs(mun$Diferenca_IDHM)), median(abs(mun$Diferenca_IDHM)),
            max(abs(mun$Diferenca_IDHM)), sum(abs(mun$Diferenca_IDHM) > 1000))))
guardar("22c_Caem_no_ISQV", head(mun[ord, cols_disc], 20))
guardar("22d_Sobem_no_ISQV", head(mun[rev(ord), cols_disc], 20))
perfil_grupo <- function(d, nome) data.frame(
  Grupo = nome, Municipios = nrow(d), Populacao_mediana = median(d$Populacao),
  t(apply(d[ancoras$Dimensao], 2, median)),
  Pct_Norte_Nordeste = 100 * mean(d$Regiao %in% c("Norte", "Nordeste")))
guardar("22e_Perfil_discordancias", rbind(
  perfil_grupo(mun[head(ord, 100), ], "100 que mais caem no ISQV"),
  perfil_grupo(mun[head(rev(ord), 100), ], "100 que mais sobem no ISQV"),
  perfil_grupo(mun, "Brasil")))
colunas <- c("Ranking_Brasil", "Municipio", "UF", "Populacao", "ISQV", "Ranking_IDHM")
guardar("23_Maiores_ISQV", head(mun[colunas], 20))
guardar("24_Menores_ISQV", tail(mun[colunas], 20))
cat("BLOCO 7 conclu\u00EDdo: ISQV x IDHM =", round(cor(ISQV, base$idhm), 3), "\n")


# ==============================================================================
# BLOCO 7B – COMPARAÇÃO COM O MODELO ANTERIOR (15 indicadores, 3 fatores)
# ==============================================================================

V_ANT <- c("rdpc", "rdpc1", "p_formal", "espvida", "pmpob", "t_ativ", "t_agua", "e_anosestudo",
           "t_atraso_2_basico", "t_flmed", "t_banagua", "parede", "t_lixo", "agua_esgoto", "t_dens")
f_ant <- ajustar(V_ANT, 3); L_ant <- unclass(f_ant$loadings); anc_ant <- c("rdpc", "e_anosestudo", "t_banagua")
c_ant <- sapply(anc_ant, function(a) which.max(abs(L_ant[a, ])))
isqv_ant <- rowMeans(apply(sweep(f_ant$scores[, c_ant], 2, sign(L_ant[cbind(match(anc_ant, rownames(L_ant)), c_ant)]), `*`), 2, minmax))
R_ant <- cor(base[V_ANT])
modelo_resumo <- function(nome, k, v, f, Rm, i) data.frame(
  Modelo = nome, Dimensoes = k, Indicadores = length(v), KMO = KMO(Rm)$MSA, Determinante = det(Rm),
  TLI = f$TLI, RMSEA = f$RMSEA[1], RMSR = f$rms, Menor_comunalidade = min(f$communality),
  Maior_comunalidade = max(f$communality), ISQV_x_IDHM = cor(i, base$idhm), ISQV_x_Gini = cor(i, base$gini),
  Congruencia_Norte = congruencia(f, ajustar(v, k, dados = base[base$Regiao == "Norte", ])))
guardar("25_Comparacao_modelo_anterior", rbind(
  modelo_resumo("Anterior (15 indicadores)", 3, V_ANT, f_ant, R_ant, isqv_ant),
  modelo_resumo("Conjunto A (12 indicadores)", K, VARS, afe, R, ISQV)))
guardar("25b_Ranking_anterior_x_atual", data.frame(
  Medida = c("Spearman entre os rankings", "Munic\u00EDpios em comum entre os 100 primeiros",
             "Diferen\u00E7a absoluta m\u00E9dia de posi\u00E7\u00E3o"),
  Valor = c(cor(isqv_ant, ISQV, method = "spearman"), length(intersect(top100(isqv_ant), top100(ISQV))),
            mean(abs(rank(-isqv_ant) - rank(-ISQV))))))
cat("BLOCO 7B conclu\u00EDdo: Spearman com o modelo anterior =", round(cor(isqv_ant, ISQV, method = "spearman"), 3), "\n")


# ==============================================================================
# BLOCO 8 – COMPARAÇÃO ENTRE REGIÕES E UFs, THEIL E MESORREGIÕES
# ==============================================================================

# Medida resumo única: MEDIANA dos municípios (o município é a unidade de análise), com quartis.
resumo_grupo <- function(var) do.call(rbind, lapply(split(mun, mun[[var]]), function(d) data.frame(
  Grupo = d[[var]][1], Municipios = nrow(d), Mediana = median(d$ISQV),
  Q1 = quantile(d$ISQV, .25), Q3 = quantile(d$ISQV, .75), Minimo = min(d$ISQV), Maximo = max(d$ISQV),
  Pct_ISQV_abaixo_040 = 100 * mean(d$ISQV < 0.40), Pct_ISQV_acima_070 = 100 * mean(d$ISQV >= 0.70))))
regioes <- resumo_grupo("Regiao"); regioes <- regioes[order(-regioes$Mediana), ]
estados <- resumo_grupo("UF");     estados <- estados[order(-estados$Mediana), ]
names(regioes)[1] <- "Regiao"; names(estados)[1] <- "UF"
guardar("26_Regioes", regioes)
guardar("27_Estados", estados)

perfil <- sapply(split(as.data.frame(dim01), base$Regiao), function(d) apply(d, 2, median))
guardar("28_Perfil_dimensoes", data.frame(Dimensao = ancoras$Nome, perfil[, regioes$Regiao], row.names = NULL))

x <- ISQV; mu <- mean(x)
T_total <- mean((x / mu) * log(x / mu))
T_entre <- sum(sapply(split(x, base$Regiao), function(g) length(g) / length(x) * (mean(g) / mu) * log(mean(g) / mu)))
guardar("29_Theil", data.frame(Componente = c("Theil-T total", "Entre regi\u00F5es (%)", "Dentro das regi\u00F5es (%)"),
                               Valor = c(T_total, 100 * T_entre / T_total, 100 * (1 - T_entre / T_total))))
# 8B Mesorregiões geográficas do IBGE no RS e em MG (contrastes internos citados no texto)
data("cadmun", package = "abjData")
nomes_meso <- c(
  "4301" = "Noroeste Rio-grandense", "4302" = "Nordeste Rio-grandense", "4303" = "Centro Ocidental Rio-grandense",
  "4304" = "Centro Oriental Rio-grandense", "4305" = "Metropolitana de Porto Alegre",
  "4306" = "Sudoeste Rio-grandense", "4307" = "Sudeste Rio-grandense",
  "3101" = "Noroeste de Minas", "3102" = "Norte de Minas", "3103" = "Jequitinhonha", "3104" = "Vale do Mucuri",
  "3105" = "Tri\u00E2ngulo Mineiro/Alto Parana\u00EDba", "3106" = "Central Mineira", "3107" = "Metropolitana de Belo Horizonte",
  "3108" = "Vale do Rio Doce", "3109" = "Oeste de Minas", "3110" = "Sul/Sudoeste de Minas",
  "3111" = "Campo das Vertentes", "3112" = "Zona da Mata")
mun$Mesorregiao <- nomes_meso[as.character(cadmun$MESOCOD[match(mun$codmun7 %/% 10, cadmun$MUNCOD)])]
meso <- do.call(rbind, lapply(split(mun[!is.na(mun$Mesorregiao), ], mun$Mesorregiao[!is.na(mun$Mesorregiao)]), function(d)
  data.frame(UF = d$UF[1], Mesorregiao = d$Mesorregiao[1], Municipios = nrow(d), Mediana_ISQV = median(d$ISQV),
             Pct_ISQV_acima_070 = 100 * mean(d$ISQV >= 0.70), t(apply(d[ancoras$Dimensao], 2, median)))))
meso <- meso[order(meso$UF, -meso$Mediana_ISQV), ]
guardar("29b_Mesorregioes_RS_MG", meso)

cat("BLOCO 8 conclu\u00EDdo: desigualdade entre regi\u00F5es =", round(100 * T_entre / T_total, 1), "%\n")


# ==============================================================================
# BLOCO 9 – CONFERÊNCIA DOS NÚMEROS DO TEXTO E REGISTRO DO AMBIENTE
# ==============================================================================

v3 <- function(x) formatC(x, format = "f", digits = 3, decimal.mark = ",")
v1 <- function(x) formatC(x, format = "f", digits = 1, decimal.mark = ",")
alf <- excel[["14_Confiabilidade"]]; creg <- excel[["16_Congruencia_regioes"]]
conf <- data.frame(stringsAsFactors = FALSE, rbind(
  c("Candidatos / pares redundantes", paste(nrow(candidatos), nrow(redundantes), sep = " / "), "02 e 03"),
  c("KMO / menor MSA", paste(v3(kmo$MSA), v3(min(kmo$MSAi)), sep = " / "), "11_Ajuste_final"),
  c("Determinante de R", signif(det(R), 3), "11_Ajuste_final"),
  c("Kaiser / paralela (fatores) / decis\u00E3o", paste(sum(ev > 1), pa$nfact, K, sep = " / "), "07_Criterios_n_fatores"),
  c("Primeiro autovalor", v3(ev[1]), "09_Autovalores"),
  c("TLI / RMSEA / RMSR", paste(v3(afe$TLI), v3(afe$RMSEA[1]), v3(afe$rms), sep = " / "), "11_Ajuste_final"),
  c("Soma das comunalidades (% da vari\u00E2ncia total)", v1(100 * sum(afe$communality) / length(VARS)), "11_Ajuste_final"),
  c("Comunalidade m\u00EDnima / m\u00E1xima", paste(v3(min(afe$communality)), v3(max(afe$communality)), sep = " / "), "12_Cargas_fatoriais"),
  c("Correla\u00E7\u00F5es entre dimens\u00F5es (m\u00EDn. a m\u00E1x.)", paste(v3(min(o$Phi[upper.tri(o$Phi)])), "a", v3(max(o$Phi[upper.tri(o$Phi)]))), "13_Correlacao_dimensoes"),
  c("Alfas (Educa\u00E7\u00E3o / Trabalho / Renda e long. / Domic\u00EDlio)", paste(v3(alf$Alfa_Cronbach), collapse = " / "), "14_Confiabilidade"),
  c("Metades: m\u00EDnima / m\u00E9dia", paste(v3(min(metades)), v3(mean(metades)), sep = " / "), "15_Robustez"),
  c("Congru\u00EAncia por regi\u00E3o (S, SE, CO, NE, N)", paste(v3(creg$Congruencia), collapse = " / "), "16_Congruencia_regioes"),
  c("ISQV: m\u00EDnimo / mediana / m\u00E9dia / m\u00E1ximo", paste(v3(min(ISQV)), v3(median(ISQV)), v3(mean(ISQV)), v3(max(ISQV)), sep = " / "), "18_Distribuicao_ISQV"),
  c("ISQV x IDHM / x Gini", paste(v3(cor(ISQV, base$idhm)), v3(cor(ISQV, base$gini)), sep = " / "), "20_Validacao"),
  c("Spearman com a especifica\u00E7\u00E3o inicial", v3(cor(isqv_ant, ISQV, method = "spearman")), "25b_Ranking_anterior_x_atual"),
  c("Theil: entre regi\u00F5es (%)", v1(100 * T_entre / T_total), "29_Theil")))
names(conf) <- c("Numero", "Valor_calculado", "Aba_de_origem")
guardar("30_Conferencia_texto", conf)
pv <- function(p) if (requireNamespace(p, quietly = TRUE)) as.character(packageVersion(p)) else "n\u00E3o instalado"
guardar("31_Ambiente", data.frame(
  Item  = c("Data da execu\u00E7\u00E3o", "Vers\u00E3o do R", "Sistema", "psych", "GPArotation", "abjData", "sf", "ggplot2", "geobr", "Semente"),
  Valor = c(format(Sys.time(), "%d/%m/%Y %H:%M"), R.version.string, paste(Sys.info()[c("sysname", "release")], collapse = " "),
            pv("psych"), pv("GPArotation"), pv("abjData"), pv("sf"), pv("ggplot2"), pv("geobr"), "2026")))
if (pv("psych") != "2.6.5") message("Aviso: o TCC descreve o psych 2.6.5 (20 pontos de partida na Oblimin). ",
                                    "Vers\u00E3o instalada: ", pv("psych"), ". O script fixa n.rotations = 20 de qualquer forma.")
cat("BLOCO 9 conclu\u00EDdo\n")


# ==============================================================================
# BLOCO 9B – CONFERÊNCIA DAS CORREÇÕES APONTADAS NA DEFESA
# ==============================================================================
# Recalcula os números citados nas correções do texto. Não altera nenhum resultado.

# 9B.1 Indicadores por solução: só entram os que têm carga principal >= 0,40,
#      de modo que a soma pode ser inferior ao total de indicadores.
guardar("32_Contagem_por_solucao", do.call(rbind, lapply(1:5, function(k) {
  L <- unclass(ajustar(VARS, k)$loadings)
  dono <- apply(abs(L), 1, which.max); mx <- apply(abs(L), 1, max); sal <- mx >= CARGA_MIN
  data.frame(Fatores = k, Por_fator = paste(tabulate(dono[sal], k), collapse = "-"),
             Salientes = sum(sal), Abaixo_de_040 = sum(!sal),
             Quais = if (all(sal)) "nenhum" else paste(names(mx)[!sal], collapse = ", "))
})))

# 9B.2 Com rotação oblíqua a comunalidade é diag(L Phi L'), e não a soma das cargas
#      ao quadrado; as duas são calculadas aqui e comparadas com o valor publicado.
h_pub <- afe$communality[rownames(o$P)]; h_obl <- diag(o$P %*% o$Phi %*% t(o$P))
guardar("33_Comunalidade_obliqua", data.frame(
  Variavel = rownames(o$P), h2_publicado = round(h_pub, 3),
  h2_soma_cargas2 = round(rowSums(o$P^2), 3), h2_L_Phi_Lt = round(h_obl, 3),
  row.names = NULL))

# 9B.3 As duas medidas de variância citadas no texto não são comparáveis entre si.
guardar("34_Variancia_ACP_x_AFE", data.frame(
  Medida = c("Acumulada dos 4 primeiros componentes principais (%)",
             "M\u00E9dia das comunalidades da solu\u00E7\u00E3o de 4 fatores (%)"),
  Valor  = round(c(100 * sum(ev[1:4]) / length(ev),
                   100 * sum(afe$communality) / length(VARS)), 1)))

# 9B.4 Assimetria de cada indicador x efeito de retirá-lo da solução (BLOCO 7).
infl  <- excel[["22_Influencia_variaveis"]]
assim <- apply(base[VARS], 2, skew)[infl$Variavel_retirada]
guardar("35_Assimetria_x_influencia", data.frame(
  Variavel = infl$Variavel_retirada, Assimetria = round(assim, 2),
  Spearman_sem_ela = round(infl$Spearman_ISQV, 4), row.names = NULL)[order(-abs(assim)), ])

# 9B.5 Autovalores observados e simulados nas duas versões da análise paralela.
guardar("36_Analise_paralela", data.frame(
  Ordem = seq_along(ev), PC_observado = round(pa$pc.values, 3), PC_simulado = round(pa$pc.sim, 3),
  FA_observado = round(pa$fa.values, 3), FA_simulado = round(pa$fa.sim, 3)))

# 9B.6 Versões instaladas, para conferir o ano das referências dos pacotes.
guardar("37_Versoes_pacotes", data.frame(
  Pacote = c("abjData", "psych", "GPArotation", "sf", "ggplot2", "geobr"),
  Versao = sapply(c("abjData", "psych", "GPArotation", "sf", "ggplot2", "geobr"), pv),
  row.names = NULL))

for (n in c("32_Contagem_por_solucao", "33_Comunalidade_obliqua", "35_Assimetria_x_influencia",
            "36_Analise_paralela", "37_Versoes_pacotes")) { cat("\n", n, "\n"); print(excel[[n]]) }
cat("\nBLOCO 9B conclu\u00EDdo: h2 m\u00E9dia publicada =", round(100 * mean(h_pub), 1),
    "% | diag(L Phi L\') =", round(100 * mean(h_obl), 1),
    "% | soma das cargas ao quadrado =", round(100 * mean(rowSums(o$P^2)), 1), "%\n")


# ==============================================================================
# BLOCO 10 – EXPORTAÇÃO PARA EXCEL
# ==============================================================================

wb  <- createWorkbook()
cab <- createStyle(textDecoration = "bold", fgFill = "#245C6B", fontColour = "#FFFFFF", wrapText = TRUE)
for (n in names(excel)) {
  addWorksheet(wb, n); writeData(wb, n, excel[[n]], headerStyle = cab)
  freezePane(wb, n, firstRow = TRUE); setColWidths(wb, n, cols = seq_len(ncol(excel[[n]])), widths = "auto")
}
saveWorkbook(wb, arquivo_excel, overwrite = TRUE)

base_final <- data.frame(
  Posicao_Brasil = mun$Ranking_Brasil, Codigo_IBGE = mun$codmun7, Municipio = mun$Municipio,
  UF = mun$UF, Regiao = mun$Regiao, Mesorregiao_RS_MG = mun$Mesorregiao, Populacao_2010 = mun$Populacao,
  Dim_Educacao = round(mun$Educacao, 4), Dim_Trabalho = round(mun$Trabalho, 4),
  Dim_Renda_Longevidade = round(mun$Renda_Longevidade, 4), Dim_Domicilio = round(mun$Domicilio, 4),
  ISQV = round(mun$ISQV, 4), Classe_ISQV = mun$Classe, Posicao_na_UF = mun$Ranking_UF,
  IDHM = mun$IDHM, Posicao_IDHM = mun$Ranking_IDHM, Diferenca_posicao = mun$Diferenca_IDHM)
wb2 <- createWorkbook(); addWorksheet(wb2, "ISQV_municipios")
writeData(wb2, "ISQV_municipios", base_final, headerStyle = cab)
freezePane(wb2, "ISQV_municipios", firstRow = TRUE)
setColWidths(wb2, "ISQV_municipios", cols = seq_len(ncol(base_final)), widths = "auto")
saveWorkbook(wb2, file.path(pasta_saida, "Base_final_ISQV.xlsx"), overwrite = TRUE)
con <- file(file.path(pasta_saida, "Base_final_ISQV.csv"), open = "wb")   # UTF-8 com BOM: abre certo no Excel
writeBin(as.raw(c(0xEF, 0xBB, 0xBF)), con)
write.table(base_final, con, sep = ";", dec = ",", row.names = FALSE, fileEncoding = "UTF-8")
close(con)
cat("BLOCO 10 conclu\u00EDdo:", arquivo_excel, "\n")


# ==============================================================================
# BLOCO 11 – GRÁFICOS E MAPAS (sem título; o título e a fonte ficam no LaTeX)
# ==============================================================================

autov     <- excel[["09_Autovalores"]]
nomes_dim <- setNames(ancoras$Nome, ancoras$Dimensao)

CORES_7 <- c("#EFF6F8", "#D5E7EC", "#A9CCD5", "#75A9B7", "#438392", "#245C6B", "#123B49")
COR_PRINCIPAL <- "#245C6B"; COR_MEDIA <- "#438392"; COR_CLARA <- "#A9CCD5"
PALETA_CLASSES <- setNames(CORES_7, ROTULOS_CLASSES)

tema_grafico <- theme_classic(base_size = 11, base_family = "serif") +
  theme(axis.text  = element_text(color = "black"),
        axis.line  = element_line(color = "black", linewidth = 0.4),
        axis.ticks = element_line(color = "black", linewidth = 0.4),
        panel.grid.major.y = element_line(color = "grey90", linewidth = 0.3),
        legend.position = "bottom", legend.title = element_blank(),
        plot.margin = margin(8, 12, 8, 8))
virgula <- function(casas = 2) label_number(accuracy = 10^-casas, decimal.mark = ",", big.mark = ".")
salvar_grafico <- function(g, nome, largura = 6.3, altura = 4) {
  ggsave(file.path(pasta_graf, paste0(nome, ".jpg")), g, width = largura, height = altura,
         units = "in", dpi = 300, bg = "white", quality = 95)
  cat("  Figura salva:", paste0(nome, ".jpg"), "\n")
}

# 1.1 Scree plot e análise paralela
d_scree <- rbind(
  data.frame(n = autov$Ordem, valor = autov$PC_observado, serie = "Componentes \u2013 dados observados"),
  data.frame(n = autov$Ordem, valor = autov$PC_simulado,  serie = "Componentes \u2013 dados simulados"),
  data.frame(n = autov$Ordem, valor = autov$FA_observado, serie = "Fatores \u2013 dados observados"),
  data.frame(n = autov$Ordem, valor = autov$FA_simulado,  serie = "Fatores \u2013 dados simulados"))
d_scree$serie <- factor(d_scree$serie, levels = unique(d_scree$serie))
g <- ggplot(d_scree, aes(n, valor, color = serie, linetype = serie, shape = serie)) +
  geom_hline(yintercept = 1, color = "grey60", linewidth = 0.3) +
  geom_line(linewidth = 0.6) +
  geom_point(data = subset(d_scree, grepl("observados", serie)), size = 1.8) +
  scale_color_manual(values = c(COR_PRINCIPAL, COR_PRINCIPAL, COR_MEDIA, COR_MEDIA)) +
  scale_linetype_manual(values = c("solid", "dashed", "solid", "dotted")) +
  scale_shape_manual(values = c(16, NA, 17, NA)) +
  scale_x_continuous(breaks = autov$Ordem) + scale_y_continuous(labels = virgula(0)) +
  labs(x = "N\u00FAmero do fator ou componente", y = "Autovalor") +
  guides(color = guide_legend(nrow = 2), linetype = guide_legend(nrow = 2), shape = guide_legend(nrow = 2)) +
  tema_grafico
salvar_grafico(g, "Scree_plot_analise_paralela", altura = 4.2)

# 1.2 Distribuição do ISQV
g <- ggplot(mun, aes(ISQV)) +
  geom_histogram(binwidth = 0.02, boundary = 0, fill = COR_MEDIA, color = "white", linewidth = 0.2) +
  scale_x_continuous(labels = virgula(1), breaks = seq(0, 1, 0.1)) +
  scale_y_continuous(expand = expansion(mult = c(0, 0.05))) +
  labs(x = "ISQV", y = "N\u00FAmero de munic\u00EDpios") + tema_grafico
salvar_grafico(g, "Distribuicao_ISQV", altura = 3.6)

# 1.3 ISQV x IDHM
g <- ggplot(mun, aes(IDHM, ISQV)) +
  geom_point(color = COR_PRINCIPAL, alpha = 0.25, size = 0.7) +
  geom_smooth(method = "lm", formula = y ~ x, se = FALSE, color = "black", linewidth = 0.5,
              linetype = "dashed") +
  scale_x_continuous(labels = virgula(1), breaks = seq(0, 1, 0.1)) +
  scale_y_continuous(labels = virgula(1), breaks = seq(0, 1, 0.2)) +
  labs(x = "IDHM", y = "ISQV") + tema_grafico
salvar_grafico(g, "Dispersao_ISQV_IDHM", altura = 4)

# 1.4 ISQV por região
mun$Regiao <- factor(mun$Regiao, levels = regioes$Regiao)
g <- ggplot(mun, aes(Regiao, ISQV)) +
  geom_boxplot(fill = COR_CLARA, color = COR_PRINCIPAL, outlier.size = 0.6, outlier.alpha = 0.5,
               width = 0.6, linewidth = 0.4) +
  scale_y_continuous(labels = virgula(1), breaks = seq(0, 1, 0.1)) +
  labs(x = NULL, y = "ISQV") + tema_grafico
salvar_grafico(g, "Boxplot_ISQV_regioes", altura = 3.8)

# 1.5 Mediana de cada dimensão por região
d_perfil <- data.frame(Regiao = rep(colnames(perfil), each = nrow(perfil)),
                       Dimensao = rep(nomes_dim[rownames(perfil)], ncol(perfil)),
                       Mediana = as.vector(perfil))
d_perfil$Regiao   <- factor(d_perfil$Regiao, levels = regioes$Regiao)
d_perfil$Dimensao <- factor(d_perfil$Dimensao, levels = nomes_dim)
g <- ggplot(d_perfil, aes(Regiao, Mediana, fill = Dimensao)) +
  geom_col(position = position_dodge(0.85), width = 0.8, color = COR_PRINCIPAL, linewidth = 0.2) +
  geom_text(aes(label = number(Mediana, accuracy = 0.01, decimal.mark = ",")),
            position = position_dodge(0.85), vjust = -0.4, size = 2.2, family = "serif") +
  scale_fill_manual(values = c(CORES_7[7], CORES_7[5], CORES_7[3], CORES_7[2])) +
  guides(fill = guide_legend(nrow = 2)) +
  scale_y_continuous(labels = virgula(1), breaks = seq(0, 1, 0.2), limits = c(0, 1),
                     expand = expansion(mult = c(0, 0.03))) +
  labs(x = NULL, y = "Mediana da dimens\u00E3o") + tema_grafico
salvar_grafico(g, "Mediana_dimensoes_regioes", altura = 3.8)
cat("Gr\u00E1ficos conclu\u00EDdos\n")


# ---- Mapas ---------------------------------------------------------------------
# Convenções: classes fixas de 0,10 na escala do ISQV (iguais em todos os mapas);
# escala sequencial azul-petróleo; projeção policônica SIRGAS 2000 (EPSG 5880);
# limites estaduais, legenda, escala gráfica e indicação do norte.

if (FAZER_MAPAS) {
  suppressMessages(library(sf)); sf_use_s2(FALSE)
  # A malha municipal do IBGE fica salva em Versão final/malha_municipios_2010.rds.
  # Se o arquivo não existir, ela é baixada pelo pacote geobr (precisa de internet).
  malha_rds <- file.path(pasta_saida, "malha_municipios_2010.rds")
  options(timeout = 600)                    # downloads lentos não são interrompidos
  malha <- tryCatch({
    if (file.exists(malha_rds)) readRDS(malha_rds) else {
      if (!requireNamespace("geobr", quietly = TRUE)) install.packages("geobr")
      cat("Baixando a malha municipal do IBGE (geobr)...\n")
      m <- geobr::read_municipality(year = 2010, showProgress = FALSE); saveRDS(m, malha_rds); m }
  }, error = function(e) NULL)
  
  if (is.null(malha)) stop(paste0(
    "\n\n*** OS MAPAS N\u00C3O FORAM GERADOS ***\n",
    "A malha municipal n\u00E3o foi encontrada nem baixada (a rede pode estar bloqueando o geobr).\n",
    "Solu\u00E7\u00E3o: copie o arquivo malha_municipios_2010.rds para a pasta\n  ", pasta_saida,
    "\ne rode o script de novo. O Excel e os gr\u00E1ficos j\u00E1 foram salvos.\n"))
  
  if (!is.null(malha)) {
    malha <- st_transform(malha, 5880)
    malha$codmun7 <- as.numeric(malha$code_muni)
    malha$UF <- uf_tab$sigla[match(as.numeric(malha$code_state), uf_tab$uf)]
    
    # Contorno dos estados: une os municípios, fecha pequenas falhas da malha
    # (expande e recolhe 250 m), remove anéis internos e ilhas oceânicas < 50 km²
    contorno <- function(g) {
      u <- st_union(st_buffer(st_set_precision(st_make_valid(g), 10), 250))
      p <- st_cast(st_buffer(u, -250), "POLYGON")
      p <- p[as.numeric(st_area(p)) > 50e6]
      st_union(st_sfc(lapply(p, function(x) st_polygon(list(x[[1]]))), crs = st_crs(g)))
    }
    estados_sf <- do.call(rbind, lapply(split(malha, malha$UF), function(d)
      st_sf(UF = d$UF[1], geometry = contorno(st_geometry(d)))))
    estados_sf$Regiao <- mun$Regiao[match(estados_sf$UF, mun$UF)]
    
    mapa <- merge(malha["codmun7"], mun[c("codmun7", "Regiao", "Classe")], by = "codmun7")
    cat("Munic\u00EDpios associados \u00E0 malha:", nrow(mapa), "de", nrow(mun), "\n")
    
    tema_mapa <- theme_void(base_family = "serif") +
      theme(legend.title = element_text(size = 9, face = "bold"),
            legend.text = element_text(size = 8), legend.key.size = unit(0.42, "cm"),
            legend.key = element_rect(color = "grey40", linewidth = 0.2),
            plot.margin = margin(4, 4, 4, 4))
    
    elementos_cartograficos <- function(g) {        # escala gráfica e norte
      if (!requireNamespace("ggspatial", quietly = TRUE)) return(g)
      g2 <- g +
        ggspatial::annotation_scale(location = "bl", style = "ticks", width_hint = 0.2,
                                    text_family = "serif", text_cex = 0.7, line_width = 0.5) +
        ggspatial::annotation_north_arrow(location = "tr", which_north = "true",
                                          height = unit(0.8, "cm"), width = unit(0.6, "cm"),
                                          style = ggspatial::north_arrow_orienteering(
                                            text_family = "serif", text_size = 7))
      if (tryCatch({ ggplotGrob(g2); TRUE }, error = function(e) FALSE)) g2 else g
    }
    
    mapa_isqv <- function(d, est, rotulos = FALSE, borda_municipal = NA) {
      bb <- st_bbox(est)
      g <- ggplot() +
        geom_sf(data = d, aes(fill = Classe), color = borda_municipal, linewidth = 0.03,
                show.legend = TRUE) +        # desenha na legenda também as classes ausentes
        geom_sf(data = est, fill = NA, color = "grey20", linewidth = 0.3, show.legend = FALSE) +
        scale_fill_manual(values = PALETA_CLASSES, limits = ROTULOS_CLASSES, drop = FALSE,
                          name = "ISQV",
                          guide = guide_legend(reverse = TRUE)) +
        coord_sf(crs = st_crs(5880), datum = NA, xlim = bb[c(1, 3)], ylim = bb[c(2, 4)]) +
        tema_mapa
      if (rotulos) g <- g + geom_sf_label(data = est, aes(label = UF), family = "serif", size = 2.6,
                                          fontface = "bold", fill = "white", alpha = 0.85,
                                          label.size = 0, label.padding = unit(0.1, "lines"))
      elementos_cartograficos(g)
    }
    
    altura_mapa <- function(est, largura = 6.3, legenda = 1.9) {   # altura pela proporção da área
      bb <- st_bbox(est)
      min(7, max(3.5, (largura - legenda) * (bb[4] - bb[2]) / (bb[3] - bb[1]) + 0.3))
    }
    
    salvar_grafico(mapa_isqv(mapa, estados_sf), "Mapa_ISQV_Brasil", altura = altura_mapa(estados_sf))
    for (r in regioes$Regiao) {
      est_r <- estados_sf[estados_sf$Regiao == r, ]
      salvar_grafico(mapa_isqv(mapa[mapa$Regiao == r, ], est_r, rotulos = TRUE, borda_municipal = "white"),
                     paste0("Mapa_ISQV_Regiao_", gsub("-", "_", r)), altura = altura_mapa(est_r))
    }
    
    # As quatro dimensões, com as mesmas classes de 0,10 (painel 2 x 2)
    longo <- do.call(rbind, lapply(names(nomes_dim), function(v) data.frame(
      codmun7 = mun$codmun7, Dimensao = nomes_dim[[v]],
      Classe = cut(mun[[v]], LIMITES_CLASSES, labels = ROTULOS_CLASSES, right = FALSE, include.lowest = TRUE))))
    longo$Dimensao <- factor(longo$Dimensao, levels = nomes_dim)
    mapa_dim <- merge(malha["codmun7"], longo, by = "codmun7")
    bb <- st_bbox(estados_sf)
    g <- ggplot() +
      geom_sf(data = mapa_dim, aes(fill = Classe), color = NA, show.legend = TRUE) +
      geom_sf(data = estados_sf, fill = NA, color = "grey20", linewidth = 0.15, show.legend = FALSE) +
      scale_fill_manual(values = PALETA_CLASSES, limits = ROTULOS_CLASSES, drop = FALSE, name = NULL) +
      facet_wrap(~ Dimensao, ncol = 2) +
      coord_sf(crs = st_crs(5880), datum = NA, xlim = bb[c(1, 3)], ylim = bb[c(2, 4)]) +
      tema_mapa + theme(legend.position = "bottom", strip.text = element_text(size = 10, face = "bold")) +
      guides(fill = guide_legend(nrow = 2, reverse = TRUE))
    salvar_grafico(g, "Mapa_dimensoes_ISQV", altura = 7)
    cat("Mapas conclu\u00EDdos\n")
  }
}




# Galeria das figuras no painel Viewer (para conferência)
figs <- list.files(pasta_graf, pattern = "\\.jpg$")
html <- c("<!DOCTYPE html><html><head><meta charset='utf-8'><style>",
          "body{font-family:Georgia,serif;margin:24px} img{max-width:100%;border:1px solid #ddd;margin:6px 0 26px}",
          "</style></head><body><h2>TCC \u2013 Figuras geradas</h2>",
          paste0("<p><b>", figs, "</b><br><img src='", figs, "'></p>"), "</body></html>")
con <- file(file.path(pasta_graf, "galeria.html"), open = "wb"); writeLines(enc2utf8(html), con, useBytes = TRUE); close(con)
v <- getOption("viewer"); if (!is.null(v)) v(file.path(pasta_graf, "galeria.html"))

cat("\n=== CONCLU\u00CDDO ===\nExcel:", arquivo_excel,
    "\nBase final:", file.path(pasta_saida, "Base_final_ISQV.xlsx"),
    "\nGr\u00E1ficos:", pasta_graf, "\n")