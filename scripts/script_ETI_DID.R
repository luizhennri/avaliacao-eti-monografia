# =============================================================================
# ANÁLISE ETI - SAÍDAS CRUAS DOS MODELOS (Y1 = SAEB, Y2 = PROPORÇÃO INTEGRAL EF)
# =============================================================================
#
# Estrutura esperada de pastas para reprodutibilidade:
#   raiz_do_projeto/
#     ├── scripts/
#     │     └── rodar_analise_eti.R
#     ├── dados_brutos/
#     │     ├── base_analise_eti.xlsx
#     │     ├── base_censo_escolar_2019_2025.xlsx
#     │     ├── base_saeb_2019_2025.xlsx
#     │     ├── base_censo_ibge_2022.xlsx
#     │     └── base_ideb_ensino_fundamental.xlsx
#     ├── saidas/   (criada automaticamente pelo script)
#     │     ├── Tabelas de Resultados.txt
#     │     └── *.png
#     └── requirements.txt   (gerado automaticamente na Seção 12)
#
# Esta versão grava todas as saídas originais das estimações em
# "saidas/Tabelas de Resultados.txt":
#   - fixest::feols  -> summary() de cada modelo (Modelos A e B)
#   - fixest::wald   -> teste de Wald das interações pré-tratamento (Modelo B)
#   - stats::glm     -> summary() do logit, AME (método delta) e balanceamento
#   - did::att_gt    -> summary() com os ATT(g,t) e o teste de pré-tendência
#   - did::aggte     -> summary() com o efeito médio pós-tratamento
#   - Seção 11       -> testes de robustez (R1 a R4)
# Os gráficos (Seção 10) são salvos em "saidas/" quando GERAR_GRAFICOS = TRUE.
# Os requisitos e versões do ambiente R são gravados em "requirements.txt".
#
# ┌───────────────────────────────────────────────────────────────────────┐
# │ DESFECHOS                                                             │
# └───────────────────────────────────────────────────────────────────────┘
#   Y1 = notas do SAEB, 9º ano, rede municipal, padronizadas em desvios-padrão
#        por ano (z_MT = Matemática, z_LP = Português).
#   Y2 = proporção de matrículas em tempo integral do ensino fundamental no
#        total de matrículas do ensino fundamental, rede municipal:
#           Y2_it = QT_MAT_FUND_INT_it / QT_MAT_FUND_it   (escala de 0 a 1)
#
# ┌───────────────────────────────────────────────────────────────────────┐
# │ RECORTES (definem TRAT)                                               │
# └───────────────────────────────────────────────────────────────────────┘
#   "Declarou" = coluna "Ciclo X - declaração" numérica e maior que zero.
#   "Cresceu"  = QT_MAT_FUND_INT aumentou (>) no ciclo (2023->2024; 2024->2025).
#   Recorte 1: Tratamento = declarou em qualquer ciclo.
#              Controle   = não declarou em nenhum.
#   Recorte 2: Tratamento = declarou nos dois ciclos E cresceu nos dois.
#              Controle   = não declarou em nenhum. Demais excluídos.
#   Recorte 3: Tratamento = declarou nos dois ciclos.
#              Controle   = não declarou em nenhum. Demais excluídos.
#   Recorte 4: Tratamento = declarou nos dois ciclos.
#              Controle   = declarou só no Ciclo 2 (adotantes tardios).
#
# ┌───────────────────────────────────────────────────────────────────────┐
# │ MODELO A - DiD clássico (2 grupos x antes/depois)                     │
# └───────────────────────────────────────────────────────────────────────┘
#     Y_it = α + β·TRAT_i + γ·DEPOIS_t + δ·(TRAT_i × DEPOIS_t) + ε_it
#     DEPOIS_t = 1 se t = 2025. δ = estimador de diferenças-em-diferenças.
#
# ┌───────────────────────────────────────────────────────────────────────┐
# │ MODELO B - dummies de ano interagidas com o tratamento                │
# └───────────────────────────────────────────────────────────────────────┘
#     Y_it = α + β·TRAT_i + Σ_a γ_a·D_a,t + Σ_a δ_a·(TRAT_i × D_a,t) + ε_it
#     a = cada ano diferente do ano-base (2023).
#
# ┌───────────────────────────────────────────────────────────────────────┐
# │ DiD COM IPW - did::att_gt com est_method = "ipw"                      │
# └───────────────────────────────────────────────────────────────────────┘
#   Escore de propensão (logit), X = (log_pop, IDEB 2019, proporção 2019):
#     p(X_i) = P(TRAT_i = 1 | X_i)
#            = 1 / (1 + exp(-(γ0 + γ1·log_pop_i + γ2·IDEB2019_i + γ3·prop2019_i)))
#   Pesos:
#     w_i = 1                     se TRAT_i = 1
#     w_i = p(X_i) / (1 - p(X_i)) se TRAT_i = 0
#   Grupo tratado: g = G_Y1 (2025) em Y1 e g = G_Y2 (2024) em Y2. Controle: g = 0.
# =============================================================================

# -----------------------------------------------------------------------------
# 0. PACOTES
# -----------------------------------------------------------------------------
pacotes_necessarios <- c("readxl", "dplyr", "tidyr", "fixest", "ggplot2", "did")
pacotes_faltando <- pacotes_necessarios[
  !vapply(pacotes_necessarios, requireNamespace, logical(1), quietly = TRUE)
]
if (length(pacotes_faltando) > 0) {
  stop("Instale os pacotes antes de rodar: install.packages(c(",
       paste0('"', pacotes_faltando, '"', collapse = ", "), "))")
}

library(readxl)
library(dplyr)
library(tidyr)
library(fixest)
library(ggplot2)
library(did)

options(readxl.show_progress = FALSE)

# -----------------------------------------------------------------------------
# 1. CAMINHOS RELATIVOS, CONSTANTES E CONFIGURAÇÃO
# -----------------------------------------------------------------------------
detectar_raiz_projeto <- function() {
  # 1. Diretório de trabalho atual é a raiz do projeto
  if (dir.exists("dados_brutos")) {
    return(".")
  }
  # 2. Diretório de trabalho atual é a pasta scripts/
  if (dir.exists(file.path("..", "dados_brutos"))) {
    return("..")
  }
  # 3. Fallback via caminho do arquivo aberto no RStudio
  if (requireNamespace("rstudioapi", quietly = TRUE) && rstudioapi::isAvailable()) {
    caminho_script <- tryCatch(
      rstudioapi::getSourceEditorContext()$path,
      error = function(e) ""
    )
    if (nzchar(caminho_script)) {
      raiz_cand <- dirname(dirname(caminho_script))
      if (dir.exists(file.path(raiz_cand, "dados_brutos"))) {
        return(raiz_cand)
      }
    }
  }
  # 4. Fallback via Rscript --file=...
  args_cmd <- commandArgs(trailingOnly = FALSE)
  arg_file <- grep("^--file=", args_cmd, value = TRUE)
  if (length(arg_file) == 1) {
    caminho_script <- normalizePath(sub("^--file=", "", arg_file), mustWork = FALSE)
    raiz_cand <- dirname(dirname(caminho_script))
    if (dir.exists(file.path(raiz_cand, "dados_brutos"))) {
      return(raiz_cand)
    }
  }
  return(".")
}

RAIZ_PROJETO <- detectar_raiz_projeto()
DIR_BASES    <- file.path(RAIZ_PROJETO, "dados_brutos")
DIR_SAIDAS   <- file.path(RAIZ_PROJETO, "saidas")
dir.create(DIR_SAIDAS, recursive = TRUE, showWarnings = FALSE)

ARQUIVO_ETI        <- file.path(DIR_BASES, "base_analise_eti.xlsx")
ARQUIVO_CENSO      <- file.path(DIR_BASES, "base_censo_escolar_2019_2025.xlsx")
ARQUIVO_SAEB       <- file.path(DIR_BASES, "base_saeb_2019_2025.xlsx")
ARQUIVO_CENSO_2022 <- file.path(DIR_BASES, "base_censo_ibge_2022.xlsx")
ARQUIVO_IDEB       <- file.path(DIR_BASES, "base_ideb_ensino_fundamental.xlsx")

ARQUIVO_RESULTADOS   <- file.path(DIR_SAIDAS, "Tabelas de Resultados.txt")
ARQUIVO_REQUIREMENTS <- file.path(RAIZ_PROJETO, "requirements.txt")

arquivos_entrada <- c(
  ARQUIVO_ETI,
  ARQUIVO_CENSO,
  ARQUIVO_SAEB,
  ARQUIVO_CENSO_2022,
  ARQUIVO_IDEB
)
arquivos_ausentes <- arquivos_entrada[!file.exists(arquivos_entrada)]
if (length(arquivos_ausentes) > 0) {
  stop("Arquivos de dados não encontrados:\n  - ",
       paste(arquivos_ausentes, collapse = "\n  - "),
       "\nVerifique se a pasta 'dados_brutos' está na raiz do projeto.")
}

ABA_ETI_ADESAO <- "Base ETI_Ciclo_1_e_2"

ABAS_SAEB <- c(`2019` = "Municípios 2019",
               `2021` = "Municípios 2021",
               `2023` = "Municípios 2023",
               `2025` = "Municípios 2025")

ANOS_CENSO <- 2019:2025

# Grade de anos de Y1 (SAEB)
ANOS_Y1  <- c(2019, 2021, 2023, 2025)
BASE_Y1  <- 2023                 # ano omitido no Modelo B
ANTES_Y1 <- c(2019, 2021, 2023)  # "antes" do Modelo A

# Grade de anos de Y2 (proporção de tempo integral no Fundamental)
ANOS_Y2  <- 2019:2025
BASE_Y2  <- 2023                 # ano omitido no Modelo B
ANTES_Y2 <- 2019:2023            # "antes" do Modelo A

ANO_POS  <- 2025                 # DEPOIS = 1 em 2025
LABEL_Y2 <- "Y2 Proporção integral EF"

# Numerador e denominador de Y2
NUM_Y2 <- "mat_int_fund"
DEN_Y2 <- "mat_fund"

# Covariáveis do IPW (patamar estrutural pré-pandemia de 2019 e porte)
ETAPA_IDEB  <- "Ensino Fundamental Anos Iniciais"
ANO_IDEB    <- 2019
ANO_PROP    <- 2019
COVARIAVEIS <- c("log_pop", "ideb_2019", "prop_2019")

# Configuração do did
G_Y1        <- 2025   # primeiro ano de SAEB com o programa em andamento
G_Y2        <- 2024   # primeiro ano de Censo Escolar com o programa em andamento
BASE_DID    <- 2023   # ano-base (último ano antes do programa)
TRIM_PS_MAX <- 0.99   # restrição de suporte comum (Crump et al., 2009)

METODO_DID            <- "ipw"   # "ipw", "dr" ou "reg"
PAINEL_NAO_BALANCEADO <- TRUE    # TRUE = mantém municípios sem todos os anos
BOOTSTRAP_DID         <- FALSE   # FALSE na estimação principal; TRUE na Robustez 3
SEMENTE_DID           <- 12345

# Opções gerais
EF_MUNICIPIO        <- FALSE   # FALSE na estimação principal; TRUE na Robustez 1
GERAR_GRAFICOS      <- TRUE    # FALSE = só as saídas cruas, sem gráficos
RODAR_ROBUSTEZ      <- TRUE    # TRUE = executa Seção 11 (testes de robustez)
PREFIXO_GRAFICO     <- "event_study"          # Modelo B
PREFIXO_GRAFICO_DID <- "did_ipw_event_study"  # DiD com IPW
PREFIXO_GRAFICO_PS  <- "ps_balanceamento"     # Distribuição do escore de propensão

# -----------------------------------------------------------------------------
# 2. FUNÇÕES DE LEITURA E PREPARAÇÃO
# -----------------------------------------------------------------------------

ler_censo <- function(arquivo, sheet) {
  df    <- read_excel(arquivo, sheet = sheet, progress = FALSE)
  nomes <- names(df)
  df    <- df[, !duplicated(nomes)]
  return(df)
}

preparar_censo_municipal <- function(df, ano) {
  
  faltando <- setdiff(c("QT_MAT_FUND_INT", "QT_MAT_FUND"), names(df))
  if (length(faltando) > 0) {
    stop(sprintf("Censo %s: colunas ausentes: %s", ano,
                 paste(faltando, collapse = ", ")))
  }
  
  df %>%
    mutate(
      TP_DEPENDENCIA  = as.numeric(TP_DEPENDENCIA),
      CO_MUNICIPIO    = as.character(as.numeric(CO_MUNICIPIO)),
      QT_MAT_FUND_INT = suppressWarnings(as.numeric(QT_MAT_FUND_INT)),
      QT_MAT_FUND     = suppressWarnings(as.numeric(QT_MAT_FUND))
    ) %>%
    filter(TP_DEPENDENCIA == 3) %>%
    group_by(CO_MUNICIPIO, SG_UF, NO_MUNICIPIO) %>%
    summarise(
      mat_int_fund = sum(replace_na(QT_MAT_FUND_INT, 0), na.rm = TRUE),
      mat_fund     = sum(replace_na(QT_MAT_FUND, 0),     na.rm = TRUE),
      .groups = "drop"
    ) %>%
    mutate(ano_censo = ano)
}

preparar_saeb <- function(arquivo, sheet, ano) {
  read_excel(arquivo, sheet = sheet, progress = FALSE) %>%
    filter(DEPENDENCIA_ADM == "Municipal", LOCALIZACAO == "Total") %>%
    mutate(
      CO_MUNICIPIO = as.character(as.numeric(CO_MUNICIPIO)),
      MEDIA_9_MT   = suppressWarnings(as.numeric(MEDIA_9_MT)),
      MEDIA_9_LP   = suppressWarnings(as.numeric(MEDIA_9_LP)),
      ANO_SAEB     = as.integer(ano)
    ) %>%
    select(ANO_SAEB, CO_MUNICIPIO, NO_MUNICIPIO, MEDIA_9_MT, MEDIA_9_LP) %>%
    group_by(ANO_SAEB, CO_MUNICIPIO) %>%
    summarise(
      NO_MUNICIPIO = first(NO_MUNICIPIO),
      MEDIA_9_MT   = mean(MEDIA_9_MT, na.rm = TRUE),
      MEDIA_9_LP   = mean(MEDIA_9_LP, na.rm = TRUE),
      .groups = "drop"
    )
}

padronizar_saeb <- function(df) {
  df %>% mutate(z_MT = as.numeric(scale(MEDIA_9_MT)),
                z_LP = as.numeric(scale(MEDIA_9_LP)))
}

preparar_adesao_eti <- function(arquivo, sheet = ABA_ETI_ADESAO) {
  abas_eti <- excel_sheets(arquivo)
  aba_alvo <- if (sheet %in% abas_eti) sheet else abas_eti[1]
  
  read_excel(arquivo, sheet = aba_alvo, progress = FALSE) %>%
    filter(`Rede de ensino` == "Municipal") %>%
    mutate(
      CO_MUNICIPIO  = as.character(as.numeric(`Código IBGE`)),
      valor_decl_c1 = suppressWarnings(as.numeric(`Ciclo 1 - declaração`)),
      valor_decl_c2 = suppressWarnings(as.numeric(`Ciclo 2 - declaração`)),
      d_declarou_c1 = as.integer(!is.na(valor_decl_c1) & valor_decl_c1 > 0),
      d_declarou_c2 = as.integer(!is.na(valor_decl_c2) & valor_decl_c2 > 0)
    ) %>%
    select(CO_MUNICIPIO, d_declarou_c1, d_declarou_c2)
}

# -----------------------------------------------------------------------------
# 3. CARREGAMENTO DOS DADOS
# -----------------------------------------------------------------------------
cat("Carregando bases de dados...\n")

mun_lista <- lapply(ANOS_CENSO, function(a) {
  preparar_censo_municipal(ler_censo(ARQUIVO_CENSO, paste("Base Censo", a)), a)
})
names(mun_lista) <- ANOS_CENSO

saeb_lista <- lapply(names(ABAS_SAEB), function(a) {
  padronizar_saeb(preparar_saeb(ARQUIVO_SAEB, ABAS_SAEB[[a]], as.integer(a)))
})
saeb_long <- bind_rows(saeb_lista)

adesao_eti <- preparar_adesao_eti(ARQUIVO_ETI, ABA_ETI_ADESAO)

# -----------------------------------------------------------------------------
# 4. BASE DE STATUS (declaração + crescimento por ciclo)
# -----------------------------------------------------------------------------

cresc_c1 <- mun_lista[["2023"]] %>%
  select(CO_MUNICIPIO, mat_2023 = mat_int_fund) %>%
  full_join(mun_lista[["2024"]] %>% select(CO_MUNICIPIO, mat_2024 = mat_int_fund),
            by = "CO_MUNICIPIO") %>%
  mutate(
    mat_2023     = coalesce(as.numeric(mat_2023), 0),
    mat_2024     = coalesce(as.numeric(mat_2024), 0),
    d_cresceu_c1 = as.integer(mat_2024 > mat_2023)
  )

cresc_c2 <- mun_lista[["2024"]] %>%
  select(CO_MUNICIPIO, mat_2024 = mat_int_fund) %>%
  full_join(mun_lista[["2025"]] %>% select(CO_MUNICIPIO, mat_2025 = mat_int_fund),
            by = "CO_MUNICIPIO") %>%
  mutate(
    mat_2024     = coalesce(as.numeric(mat_2024), 0),
    mat_2025     = coalesce(as.numeric(mat_2025), 0),
    d_cresceu_c2 = as.integer(mat_2025 > mat_2024)
  )

base_status <- adesao_eti %>%
  left_join(cresc_c1 %>% select(CO_MUNICIPIO, d_cresceu_c1), by = "CO_MUNICIPIO") %>%
  left_join(cresc_c2 %>% select(CO_MUNICIPIO, d_cresceu_c2), by = "CO_MUNICIPIO") %>%
  mutate(
    d_cresceu_c1 = coalesce(d_cresceu_c1, 0L),
    d_cresceu_c2 = coalesce(d_cresceu_c2, 0L)
  )

# -----------------------------------------------------------------------------
# 5. RECORTES (definem TRAT)
# -----------------------------------------------------------------------------

grupo_recorte1 <- base_status %>%
  mutate(
    d_tratamento = as.integer(d_declarou_c1 == 1 | d_declarou_c2 == 1),
    grupo = ifelse(d_tratamento == 1, "Tratamento", "Controle")
  )

grupo_recorte2 <- base_status %>%
  filter(
    (d_declarou_c1 == 0 & d_declarou_c2 == 0) |
      (d_declarou_c1 == 1 & d_declarou_c2 == 1 &
         d_cresceu_c1 == 1 & d_cresceu_c2 == 1)
  ) %>%
  mutate(
    d_tratamento = as.integer(d_declarou_c1 == 1 & d_declarou_c2 == 1 &
                                d_cresceu_c1 == 1 & d_cresceu_c2 == 1),
    grupo = ifelse(d_tratamento == 1, "Tratamento", "Controle")
  )

grupo_recorte3 <- base_status %>%
  filter(
    (d_declarou_c1 == 0 & d_declarou_c2 == 0) |
      (d_declarou_c1 == 1 & d_declarou_c2 == 1)
  ) %>%
  mutate(
    d_tratamento = as.integer(d_declarou_c1 == 1 & d_declarou_c2 == 1),
    grupo = ifelse(d_tratamento == 1, "Tratamento", "Controle")
  )

grupo_recorte4 <- base_status %>%
  filter(
    (d_declarou_c1 == 0 & d_declarou_c2 == 1) |
      (d_declarou_c1 == 1 & d_declarou_c2 == 1)
  ) %>%
  mutate(
    d_tratamento = as.integer(d_declarou_c1 == 1 & d_declarou_c2 == 1),
    grupo = ifelse(d_tratamento == 1, "Tratamento", "Controle")
  )

recortes_lista <- list(
  "Recorte 1" = grupo_recorte1,
  "Recorte 2" = grupo_recorte2,
  "Recorte 3" = grupo_recorte3,
  "Recorte 4" = grupo_recorte4
)

# -----------------------------------------------------------------------------
# 6. PAINÉIS EM FORMATO LONGO
# -----------------------------------------------------------------------------

Y1_VARS <- c("Y1 Matemática (z)" = "z_MT", "Y1 Português (z)" = "z_LP")

montar_painel_y1 <- function(grupos_df, y_var) {
  saeb_long %>%
    select(CO_MUNICIPIO, ano = ANO_SAEB, y = all_of(y_var)) %>%
    inner_join(grupos_df %>% select(CO_MUNICIPIO, trat = d_tratamento),
               by = "CO_MUNICIPIO") %>%
    filter(!is.na(y))
}

y2_long <- bind_rows(lapply(names(mun_lista), function(a) {
  mun_lista[[a]] %>%
    group_by(CO_MUNICIPIO) %>%
    summarise(num = sum(.data[[NUM_Y2]], na.rm = TRUE),
              den = sum(.data[[DEN_Y2]], na.rm = TRUE),
              .groups = "drop") %>%
    mutate(ano = as.integer(a))
})) %>%
  filter(ano %in% ANOS_Y2) %>%
  mutate(y = ifelse(den > 0, num / den, NA_real_)) %>%
  select(CO_MUNICIPIO, ano, y)

montar_painel_y2 <- function(grupos_df) {
  y2_long %>%
    inner_join(grupos_df %>% select(CO_MUNICIPIO, trat = d_tratamento),
               by = "CO_MUNICIPIO") %>%
    filter(!is.na(y))
}

# -----------------------------------------------------------------------------
# 7. COVARIÁVEIS DO IPW (TAMANHO, IDEB 2019, PROPORÇÃO INTEGRAL 2019)
# -----------------------------------------------------------------------------

pop_2022 <- read_excel(ARQUIVO_CENSO_2022, progress = FALSE) %>%
  mutate(
    CO_MUNICIPIO = as.character(suppressWarnings(as.numeric(CD_MUN))),
    pop_2022     = suppressWarnings(as.numeric(V01006))
  ) %>%
  filter(!is.na(CO_MUNICIPIO), !is.na(pop_2022), pop_2022 > 0) %>%
  transmute(CO_MUNICIPIO, log_pop = log(pop_2022))

ideb_bruto <- read_excel(ARQUIVO_IDEB, progress = FALSE)

col_ideb <- grep(as.character(ANO_IDEB), names(ideb_bruto), value = TRUE)
if (length(col_ideb) != 1) {
  stop("Não encontrei uma coluna única do IDEB ", ANO_IDEB,
       ". Colunas com esse ano: ", paste(col_ideb, collapse = " | "))
}

ideb_filtrado <- ideb_bruto %>%
  filter(trimws(`TIPO REDE`) == "Municipal", trimws(ETAPA) == ETAPA_IDEB)

if (nrow(ideb_filtrado) == 0) {
  stop("Nenhuma linha com TIPO REDE = Municipal e ETAPA = '", ETAPA_IDEB, "'. ",
       "Valores de ETAPA na base: ",
       paste(unique(ideb_bruto$ETAPA), collapse = " | "))
}

ideb_2019 <- ideb_filtrado %>%
  mutate(
    CO_MUNICIPIO = as.character(suppressWarnings(as.numeric(`COD MUNICIPIO`))),
    ideb_2019    = suppressWarnings(
      as.numeric(gsub(",", ".", as.character(.data[[col_ideb]])))
    )
  ) %>%
  filter(!is.na(CO_MUNICIPIO), !is.na(ideb_2019)) %>%
  distinct(CO_MUNICIPIO, .keep_all = TRUE) %>%
  select(CO_MUNICIPIO, ideb_2019)

prop_2019 <- mun_lista[[as.character(ANO_PROP)]] %>%
  transmute(
    CO_MUNICIPIO,
    prop_2019 = ifelse(.data[[DEN_Y2]] > 0,
                       .data[[NUM_Y2]] / .data[[DEN_Y2]], NA_real_)
  )

covariaveis <- base_status %>%
  select(CO_MUNICIPIO) %>%
  left_join(pop_2022,  by = "CO_MUNICIPIO") %>%
  left_join(ideb_2019, by = "CO_MUNICIPIO") %>%
  left_join(prop_2019, by = "CO_MUNICIPIO")

XFORMLA_DID <- as.formula(paste("~", paste(COVARIAVEIS, collapse = " + ")))

# Inicia a gravação em "Tabelas de Resultados.txt" apenas após a leitura das bases
while (sink.number() > 0) sink()
con_resultados <- file(ARQUIVO_RESULTADOS, open = "wt", encoding = "UTF-8")
sink(con_resultados, split = TRUE)

cat("Base de status construída. N municípios:", nrow(base_status), "\n\n")

cat("Contagens por recorte:\n")
print(
  bind_rows(lapply(names(recortes_lista), function(r) {
    count(recortes_lista[[r]], grupo) %>% mutate(Recorte = r)
  })) %>%
    select(Recorte, grupo, n)
)

cat("\nProporção Y2 (Integral do Fundamental / Total E. Fundamental) por ano:\n")
print(
  y2_long %>%
    semi_join(base_status, by = "CO_MUNICIPIO") %>%
    group_by(ano) %>%
    summarise(n       = sum(!is.na(y)),
              media   = mean(y, na.rm = TRUE),
              mediana = median(y, na.rm = TRUE),
              maximo  = max(y, na.rm = TRUE),
              .groups = "drop")
)

cat("\nResumo das covariáveis do IPW (municípios da lista do ETI):\n")
print(summary(covariaveis[, COVARIAVEIS]))
cat(sprintf("Municípios com as três covariáveis: %d de %d\n",
            sum(complete.cases(covariaveis[, COVARIAVEIS])), nrow(covariaveis)))
cat("O DiD com IPW usa só os municípios com as três covariáveis completas.\n")

# -----------------------------------------------------------------------------
# 8. MODELOS A E B (SEM PESOS) - SAÍDAS CRUAS DO fixest
# -----------------------------------------------------------------------------

estimar_modelos <- function(painel, anos, ano_base, anos_antes, ano_pos,
                            label_y, label_rec, ef_municipio = EF_MUNICIPIO) {
  
  painel <- painel %>% filter(ano %in% anos)
  
  cat("\n", strrep("=", 70), "\n", sep = "")
  cat(sprintf("[%s | %s] observações: %d | municípios: %d | EF município: %s\n",
              label_rec, label_y, nrow(painel), n_distinct(painel$CO_MUNICIPIO),
              ifelse(ef_municipio, "SIM", "NÃO")))
  cat(strrep("=", 70), "\n", sep = "")
  
  anos_nao_base <- setdiff(anos, ano_base)
  for (a in anos_nao_base) {
    painel[[paste0("d_",  a)]] <- as.integer(painel$ano == a)
    painel[[paste0("tx_", a)]] <- painel$trat * painel[[paste0("d_", a)]]
  }
  
  sufixo_ef <- if (ef_municipio) " | CO_MUNICIPIO" else ""
  
  # MODELO A: Y = α + β·TRAT + γ·DEPOIS + δ·(TRAT×DEPOIS)
  pa <- painel %>%
    filter(ano %in% c(anos_antes, ano_pos)) %>%
    mutate(depois      = as.integer(ano == ano_pos),
           trat_depois = trat * depois)
  
  m_a <- feols(as.formula(paste0("y ~ trat + depois + trat_depois", sufixo_ef)),
               data = pa, cluster = ~CO_MUNICIPIO)
  
  # MODELO B: Y = α + β·TRAT + Σ γ_a·D_a + Σ δ_a·(TRAT×D_a)
  termos_b <- c("trat", paste0("d_", anos_nao_base), paste0("tx_", anos_nao_base))
  m_b <- feols(as.formula(paste0("y ~ ", paste(termos_b, collapse = " + "),
                                 sufixo_ef)),
               data = painel, cluster = ~CO_MUNICIPIO)
  
  cat("\n--- MODELO A (DiD 2x2) ---\n")
  print(summary(m_a))
  
  cat("\n--- MODELO B (dummies de ano interagidas com TRAT; ref. ", ano_base,
      ") ---\n", sep = "")
  print(summary(m_b))
  
  anos_pre <- intersect(anos_nao_base, anos_antes)
  p_pre    <- NA_real_
  if (length(anos_pre) > 0) {
    cat("\n--- Teste de Wald: interações pré-tratamento = 0 (anos ",
        paste(anos_pre, collapse = ", "), ") ---\n", sep = "")
    p_pre <- tryCatch({
      w <- wald(m_b, keep = paste0("^tx_(", paste(anos_pre, collapse = "|"), ")$"))
      p <- as.numeric(w$p)
      if (length(p) == 1) p else NA_real_
    }, error = function(e) {
      cat("wald() indisponível:", conditionMessage(e), "\n")
      NA_real_
    })
  }
  
  invisible(list(m_a = m_a, m_b = m_b, p_pre = p_pre, ano_base = ano_base,
                 label_y = label_y, label_rec = label_rec))
}

cat("\n\n", strrep("#", 70), "\n", sep = "")
cat("## MODELOS A E B (fixest) - Y1 E Y2, POR RECORTE\n")
cat(strrep("#", 70), "\n", sep = "")

resultados <- list()

for (rec in names(recortes_lista)) {
  g <- recortes_lista[[rec]]
  
  for (nome_y in names(Y1_VARS)) {
    painel <- montar_painel_y1(g, Y1_VARS[[nome_y]])
    resultados[[paste(rec, nome_y)]] <- estimar_modelos(
      painel, ANOS_Y1, BASE_Y1, ANTES_Y1, ANO_POS, nome_y, rec
    )
  }
  
  painel <- montar_painel_y2(g)
  resultados[[paste(rec, "Y2")]] <- estimar_modelos(
    painel, ANOS_Y2, BASE_Y2, ANTES_Y2, ANO_POS, LABEL_Y2, rec
  )
}

# -----------------------------------------------------------------------------
# 9. DiD COM IPW - SAÍDAS CRUAS DO did
# -----------------------------------------------------------------------------

# 9.1 Balanceamento das covariáveis e diagnóstico de suporte comum
balanco_ipw <- function(grupos_df, label_rec) {
  
  d <- grupos_df %>%
    select(CO_MUNICIPIO, trat = d_tratamento) %>%
    inner_join(covariaveis, by = "CO_MUNICIPIO") %>%
    as.data.frame()
  d <- d[complete.cases(d[, COVARIAVEIS]), ]
  
  ps_fit <- glm(as.formula(paste("trat ~", paste(COVARIAVEIS, collapse = " + "))),
                data = d, family = binomial())
  d$ps <- fitted(ps_fit)
  
  n_fora_trat <- sum(d$trat == 1 & d$ps > TRIM_PS_MAX)
  n_fora_ctrl <- sum(d$trat == 0 & d$ps > TRIM_PS_MAX)
  
  d_sup <- d[d$ps <= TRIM_PS_MAX, ]
  d_sup$w <- ifelse(d_sup$trat == 1, 1, d_sup$ps / (1 - d_sup$ps))
  
  idx_t <- d_sup$trat == 1
  idx_c <- d_sup$trat == 0
  
  tab <- do.call(rbind, lapply(COVARIAVEIS, function(v) {
    x     <- d_sup[[v]]
    dp    <- sqrt((var(x[idx_t]) + var(x[idx_c])) / 2)
    m_t   <- mean(x[idx_t])
    m_c   <- mean(x[idx_c])
    m_c_w <- weighted.mean(x[idx_c], d_sup$w[idx_c])
    data.frame(
      covariavel     = v,
      media_trat     = m_t,
      media_ctrl     = m_c,
      media_ctrl_ipw = m_c_w,
      dpm_antes      = (m_t - m_c) / dp,
      dpm_depois     = (m_t - m_c_w) / dp,
      stringsAsFactors = FALSE
    )
  }))
  
  # Base preparada para o gráfico de distribuição do escore de propensão
  df_antes <- data.frame(
    Recorte = label_rec,
    etapa   = "Antes do IPW (sem pesos)",
    grupo   = ifelse(d$trat == 1, "Tratamento", "Controle"),
    ps      = d$ps,
    w_raw   = 1,
    stringsAsFactors = FALSE
  )
  df_depois <- data.frame(
    Recorte = label_rec,
    etapa   = sprintf("Depois do IPW (ponderado, ps ≤ %.2f)", TRIM_PS_MAX),
    grupo   = ifelse(d_sup$trat == 1, "Tratamento", "Controle"),
    ps      = d_sup$ps,
    w_raw   = d_sup$w,
    stringsAsFactors = FALSE
  )
  ps_plot_df <- bind_rows(df_antes, df_depois) %>%
    group_by(Recorte, etapa, grupo) %>%
    mutate(peso_plot = w_raw / sum(w_raw)) %>%
    ungroup()
  
  cat("\n", strrep("=", 70), "\n", sep = "")
  cat(sprintf("[%s] logit do escore de propensão | tratados: %d | controles: %d\n",
              label_rec, sum(idx_t), sum(idx_c)))
  cat(sprintf("Suporte comum (ps <= %.2f): excluídos %d tratados e %d controles\n",
              TRIM_PS_MAX, n_fora_trat, n_fora_ctrl))
  cat(strrep("=", 70), "\n", sep = "")
  print(summary(ps_fit))
  
  calcular_ame_logit <- function(modelo_glm) {
    X       <- model.matrix(modelo_glm)
    p       <- fitted(modelo_glm)
    b       <- coef(modelo_glm)
    phi     <- p * (1 - p)
    ame     <- mean(phi) * b
    dphi_db <- colMeans((phi * (1 - 2 * p)) * X)
    J       <- diag(mean(phi), length(b)) + outer(b, dphi_db)
    se_ame  <- sqrt(diag(J %*% vcov(modelo_glm) %*% t(J)))
    z_val   <- ame / se_ame
    p_val   <- 2 * pnorm(-abs(z_val))
    stars   <- ifelse(p_val < 0.001, "***",
                      ifelse(p_val < 0.01, "**",
                             ifelse(p_val < 0.05, "*", "")))
    
    res <- data.frame(
      variavel  = names(b),
      formatado = gsub("\\.", ",", sprintf("%.4f%s (%.4f)", ame, stars, se_ame)),
      stringsAsFactors = FALSE
    )
    res[res$variavel != "(Intercept)", ]
  }
  
  cat("\n--- Efeitos Marginais Médios (AME - Método Delta) ---\n")
  print(calcular_ame_logit(ps_fit), row.names = FALSE)
  
  cat(sprintf("Escore no suporte comum: mínimo %.3f, máximo %.3f | tamanho efetivo dos controles: %.0f\n",
              min(d_sup$ps), max(d_sup$ps), sum(d_sup$w[idx_c])^2 / sum(d_sup$w[idx_c]^2)))
  print(tab, row.names = FALSE)
  
  invisible(list(tab = tab, ps_plot = ps_plot_df))
}

cat("\n\n", strrep("#", 70), "\n", sep = "")
cat("## BALANCEAMENTO DAS COVARIÁVEIS - ANTES E DEPOIS DO IPW\n")
cat(strrep("#", 70), "\n", sep = "")

balanco <- lapply(names(recortes_lista), function(r) {
  balanco_ipw(recortes_lista[[r]], r)
})

# 9.2 did::att_gt e did::aggte
estimar_did_ipw <- function(painel, g_tratado, anos, label_y, label_rec,
                            metodo_did = METODO_DID,
                            painel_nao_balanceado = PAINEL_NAO_BALANCEADO,
                            bootstrap_did = BOOTSTRAP_DID) {
  
  d <- painel %>%
    filter(ano %in% anos) %>%
    inner_join(covariaveis, by = "CO_MUNICIPIO") %>%
    mutate(id = as.numeric(CO_MUNICIPIO),
           g  = ifelse(trat == 1, g_tratado, 0)) %>%
    as.data.frame()
  d <- d[complete.cases(d[, c("y", COVARIAVEIS)]), ]
  
  n_fora_trat <- 0L
  n_fora_ctrl <- 0L
  if (TRIM_PS_MAX < 1) {
    ps_sub <- d %>%
      distinct(id, trat, across(all_of(COVARIAVEIS)))
    fit_sub <- suppressWarnings(
      glm(as.formula(paste("trat ~", paste(COVARIAVEIS, collapse = " + "))),
          data = ps_sub, family = binomial())
    )
    ps_sub$ps_tmp <- fitted(fit_sub)
    n_fora_trat <- sum(ps_sub$trat == 1 & ps_sub$ps_tmp > TRIM_PS_MAX)
    n_fora_ctrl <- sum(ps_sub$trat == 0 & ps_sub$ps_tmp > TRIM_PS_MAX)
    ids_validos <- ps_sub$id[ps_sub$ps_tmp <= TRIM_PS_MAX]
    d <- d %>% filter(id %in% ids_validos)
  }
  
  n_trat <- n_distinct(d$id[d$trat == 1])
  n_ctrl <- n_distinct(d$id[d$trat == 0])
  
  cat("\n", strrep("=", 70), "\n", sep = "")
  cat(sprintf("[%s | %s] DiD (%s | bootstrap: %s) | obs: %d | tratados: %d | controles: %d\n",
              label_rec, label_y, metodo_did,
              ifelse(bootstrap_did, "SIM", "NÃO"),
              nrow(d), n_trat, n_ctrl))
  cat(sprintf("Filtro de suporte comum (ps <= %.2f): excluídos %d tratados e %d controles\n",
              TRIM_PS_MAX, n_fora_trat, n_fora_ctrl))
  cat(strrep("=", 70), "\n", sep = "")
  
  if (n_trat < 20 || n_ctrl < 20) {
    cat("AVISO: poucos municípios em algum grupo. Estimação pulada.\n")
    return(NULL)
  }
  
  res <- tryCatch(
    att_gt(
      yname                  = "y",
      tname                  = "ano",
      idname                 = "id",
      gname                  = "g",
      xformla                = XFORMLA_DID,
      data                   = d,
      est_method             = metodo_did,
      control_group          = "nevertreated",
      base_period            = "universal",
      allow_unbalanced_panel = painel_nao_balanceado,
      bstrap                 = bootstrap_did,
      cband                  = bootstrap_did,
      print_details          = FALSE
    ),
    error = function(e) {
      cat("ERRO em att_gt:", conditionMessage(e), "\n")
      NULL
    }
  )
  if (is.null(res)) return(NULL)
  
  cat("\n--- att_gt: ATT(g,t) relativo ao ano-base ---\n")
  summary(res)
  
  ag <- tryCatch(aggte(res, type = "simple", na.rm = TRUE),
                 error = function(e) {
                   cat("ERRO em aggte:", conditionMessage(e), "\n")
                   NULL
                 })
  if (!is.null(ag)) {
    cat("\n--- aggte (simple): efeito médio nos anos pós-tratamento ---\n")
    summary(ag)
  }
  
  invisible(list(res = res, ag = ag, label_y = label_y, label_rec = label_rec))
}

cat("\n\n", strrep("#", 70), "\n", sep = "")
cat("## DiD COM IPW (did::att_gt) - Y1 E Y2, POR RECORTE\n")
cat(strrep("#", 70), "\n", sep = "")

set.seed(SEMENTE_DID)
resultados_did <- list()

for (rec in names(recortes_lista)) {
  g <- recortes_lista[[rec]]
  
  for (nome_y in names(Y1_VARS)) {
    painel <- montar_painel_y1(g, Y1_VARS[[nome_y]])
    resultados_did[[paste(rec, nome_y)]] <- estimar_did_ipw(
      painel, G_Y1, ANOS_Y1, nome_y, rec
    )
  }
  
  painel <- montar_painel_y2(g)
  resultados_did[[paste(rec, "Y2")]] <- estimar_did_ipw(
    painel, G_Y2, ANOS_Y2, LABEL_Y2, rec
  )
}

### -----------------------------------------------------------------------------
### 10. GRÁFICOS DE EVENT STUDY E ESCORE DE PROPENSÃO (OPCIONAL: GERAR_GRAFICOS)
### -----------------------------------------------------------------------------
if (GERAR_GRAFICOS) {
  niveis_y   <- c(names(Y1_VARS), LABEL_Y2)
  niveis_rec <- names(recortes_lista)
  
  # Tema tipográfico ampliado para boa legibilidade na monografia
  tema_graficos <- theme_minimal(base_size = 15) +
    theme(
      legend.position = "bottom",
      legend.text     = element_text(size = 14),
      legend.title    = element_text(size = 14, face = "bold"),
      strip.text      = element_text(size = 15, face = "bold"),
      axis.title      = element_text(size = 14, face = "bold"),
      axis.text       = element_text(size = 13, colour = "grey20"),
      panel.spacing   = unit(1.4, "lines")
    )
  
  # ---- 10.1 Gráficos de distribuição do escore de propensão -----------------
  niveis_etapa <- c(
    "Antes do IPW (sem pesos)",
    sprintf("Depois do IPW (ponderado, ps ≤ %.2f)", TRIM_PS_MAX)
  )
  
  ps_todos <- bind_rows(lapply(balanco, `[[`, "ps_plot")) %>%
    mutate(
      Recorte = factor(Recorte, levels = niveis_rec),
      etapa   = factor(etapa, levels = niveis_etapa),
      grupo   = factor(grupo, levels = c("Tratamento", "Controle"))
    )
  
  grafico_ps <- function(dados, rec) {
    dados <- dados %>% filter(Recorte == rec)
    if (nrow(dados) == 0) return(NULL)
    
    ggplot(dados, aes(x = ps, weight = peso_plot, fill = grupo, colour = grupo)) +
      geom_density(alpha = 0.35, linewidth = 0.9, na.rm = TRUE) +
      geom_vline(xintercept = TRIM_PS_MAX, linetype = "dashed",
                 colour = "grey30", linewidth = 0.7) +
      facet_wrap(~ etapa, nrow = 1, scales = "free_y") +
      scale_fill_manual(
        values = c("Tratamento" = "#C62828", "Controle" = "#37474F"),
        name   = NULL
      ) +
      scale_colour_manual(
        values = c("Tratamento" = "#C62828", "Controle" = "#37474F"),
        name   = NULL
      ) +
      scale_x_continuous(limits = c(0, 1), breaks = seq(0, 1, by = 0.2)) +
      scale_y_continuous(expand = expansion(mult = c(0.02, 0.12))) +
      labs(
        x = "Escore de propensão estimado",
        y = "Densidade"
      ) +
      tema_graficos
  }
  
  for (rec in niveis_rec) {
    gr_ps <- grafico_ps(ps_todos, rec)
    if (is.null(gr_ps)) next
    print(gr_ps)
    arquivo_ps <- sprintf("%s_%s.png", PREFIXO_GRAFICO_PS,
                          gsub(" ", "_", tolower(rec)))
    caminho_ps <- file.path(DIR_SAIDAS, arquivo_ps)
    ggsave(caminho_ps, gr_ps, width = 12, height = 5, dpi = 300)
    cat("Gráfico de escore de propensão salvo em:", caminho_ps, "\n")
  }
  
  # ---- 10.2 Preparação e gráficos de Event Study --------------------------
  preparar_evento <- function(df) {
    df %>%
      mutate(
        fase    = factor(ifelse(ano < ano_base, "Pré",
                                ifelse(ano == ano_base, "Referência", "Pós")),
                         levels = c("Pré", "Referência", "Pós")),
        Y       = factor(Y, levels = niveis_y),
        Recorte = factor(Recorte, levels = niveis_rec)
      )
  }
  
  evento_b <- bind_rows(lapply(resultados, function(r) {
    ct    <- coeftable(r$m_b)
    nomes <- rownames(ct)[grepl("^tx_", rownames(ct))]
    est   <- as.numeric(ct[nomes, 1])
    ep    <- as.numeric(ct[nomes, 2])
    rbind(
      data.frame(Y = r$label_y, Recorte = r$label_rec,
                 ano = as.integer(sub("^tx_", "", nomes)),
                 est = est, ic_inf = est - 1.96 * ep, ic_sup = est + 1.96 * ep,
                 ano_base = r$ano_base, stringsAsFactors = FALSE),
      data.frame(Y = r$label_y, Recorte = r$label_rec, ano = r$ano_base,
                 est = 0, ic_inf = 0, ic_sup = 0,
                 ano_base = r$ano_base, stringsAsFactors = FALSE)
    )
  })) %>%
    preparar_evento()
  
  resultados_did_validos <- Filter(Negate(is.null), resultados_did)
  evento_did <- NULL
  if (length(resultados_did_validos) > 0) {
    evento_did <- bind_rows(lapply(resultados_did_validos, function(r) {
      d <- data.frame(Y = r$label_y, Recorte = r$label_rec,
                      ano = r$res$t, est = r$res$att, ep = r$res$se,
                      stringsAsFactors = FALSE)
      d <- d[d$ano != BASE_DID, ]
      d <- data.frame(Y = d$Y, Recorte = d$Recorte, ano = d$ano, est = d$est,
                      ic_inf = d$est - 1.96 * d$ep, ic_sup = d$est + 1.96 * d$ep,
                      ano_base = BASE_DID, stringsAsFactors = FALSE)
      rbind(d, data.frame(Y = r$label_y, Recorte = r$label_rec, ano = BASE_DID,
                          est = 0, ic_inf = 0, ic_sup = 0, ano_base = BASE_DID,
                          stringsAsFactors = FALSE))
    })) %>%
      preparar_evento()
  }
  
  grafico_evento <- function(dados, rec) {
    dados <- dados %>% filter(Recorte == rec)
    if (nrow(dados) == 0) return(NULL)
    
    ggplot(dados, aes(x = ano, y = est)) +
      geom_hline(yintercept = 0, linetype = "dashed", colour = "grey50", linewidth = 0.7) +
      geom_vline(aes(xintercept = ano_base + 0.5), linetype = "dotted",
                 colour = "grey30", linewidth = 0.7) +
      geom_line(colour = "grey60", linewidth = 0.8, na.rm = TRUE) +
      geom_errorbar(aes(ymin = ic_inf, ymax = ic_sup, colour = fase),
                    width = 0.18, linewidth = 0.85, na.rm = TRUE) +
      geom_point(aes(colour = fase), size = 2.8, na.rm = TRUE) +
      facet_wrap(~ Y, nrow = 1, scales = "free") +
      scale_colour_manual(values = c("Pré" = "#546E7A", "Referência" = "black",
                                     "Pós" = "#C62828"), name = NULL) +
      scale_x_continuous(breaks = function(x) seq(ceiling(x[1]), floor(x[2]), by = 1)) +
      scale_y_continuous(expand = expansion(mult = c(0.08, 0.12))) +
      labs(
        x = "Ano",
        y = "Coeficiente"
      ) +
      tema_graficos
  }
  
  salvar_graficos <- function(dados, prefixo) {
    for (rec in niveis_rec) {
      gr <- grafico_evento(dados, rec)
      if (is.null(gr)) next
      print(gr)
      arquivo <- sprintf("%s_%s.png", prefixo, gsub(" ", "_", tolower(rec)))
      caminho_saida <- file.path(DIR_SAIDAS, arquivo)
      ggsave(caminho_saida, gr, width = 14, height = 4.8, dpi = 300)
      cat("Gráfico salvo em:", caminho_saida, "\n")
    }
  }
  
  salvar_graficos(evento_b, PREFIXO_GRAFICO)
  
  if (!is.null(evento_did)) {
    salvar_graficos(evento_did, PREFIXO_GRAFICO_DID)
  }
}

# -----------------------------------------------------------------------------
# 11. TESTES DE ROBUSTEZ (OPCIONAL: RODAR_ROBUSTEZ)
# -----------------------------------------------------------------------------
# Esta seção executa quatro verificações complementares de sensibilidade:
#   R1. Efeitos fixos de município nas regressões OLS (Modelos A e B)
#   R2. Estimador Duplamente Robusto (Sant'Anna e Zhao, 2020: est_method = "dr")
#   R3. Inferência via Bootstrap Multiplicador (Callaway e Sant'Anna, 2021: bstrap = TRUE)
#   R4. Painel estritamente balanceado no SAEB (municípios presentes em todos os anos)
# Todas as saídas são gravadas diretamente em "saidas/Tabelas de Resultados.txt".

executar_robustez <- function() {
  set.seed(SEMENTE_DID)
  
  # R1: Efeitos Fixos de Município (Modelos A e B)
  cat("\n\n", strrep("#", 70), "\n", sep = "")
  cat("## ROBUSTEZ 1: EFEITOS FIXOS DE MUNICÍPIO (MODELOS A E B)\n")
  cat(strrep("#", 70), "\n", sep = "")
  
  for (rec in names(recortes_lista)) {
    g <- recortes_lista[[rec]]
    for (nome_y in names(Y1_VARS)) {
      painel <- montar_painel_y1(g, Y1_VARS[[nome_y]])
      estimar_modelos(painel, ANOS_Y1, BASE_Y1, ANTES_Y1, ANO_POS,
                      paste0(nome_y, " [EF Mun]"), rec, ef_municipio = TRUE)
    }
    painel <- montar_painel_y2(g)
    estimar_modelos(painel, ANOS_Y2, BASE_Y2, ANTES_Y2, ANO_POS,
                    paste0(LABEL_Y2, " [EF Mun]"), rec, ef_municipio = TRUE)
  }
  
  # R2: Estimador Duplamente Robusto (Sant'Anna e Zhao, 2020)
  cat("\n\n", strrep("#", 70), "\n", sep = "")
  cat("## ROBUSTEZ 2: DiD DUPLAMENTE ROBUSTO (est_method = 'dr')\n")
  cat(strrep("#", 70), "\n", sep = "")
  
  for (rec in names(recortes_lista)) {
    g <- recortes_lista[[rec]]
    for (nome_y in names(Y1_VARS)) {
      painel <- montar_painel_y1(g, Y1_VARS[[nome_y]])
      estimar_did_ipw(painel, G_Y1, ANOS_Y1, paste0(nome_y, " [DR]"), rec,
                      metodo_did = "dr")
    }
    painel <- montar_painel_y2(g)
    estimar_did_ipw(painel, G_Y2, ANOS_Y2, paste0(LABEL_Y2, " [DR]"), rec,
                    metodo_did = "dr")
  }
  
  # R3: Inferência via Bootstrap Multiplicador (bstrap = TRUE)
  cat("\n\n", strrep("#", 70), "\n", sep = "")
  cat("## ROBUSTEZ 3: INFERÊNCIA POR REAMOSTRAGEM MULTIPLICADORA (bstrap = TRUE)\n")
  cat(strrep("#", 70), "\n", sep = "")
  
  set.seed(SEMENTE_DID)
  for (rec in names(recortes_lista)) {
    g <- recortes_lista[[rec]]
    for (nome_y in names(Y1_VARS)) {
      painel <- montar_painel_y1(g, Y1_VARS[[nome_y]])
      estimar_did_ipw(painel, G_Y1, ANOS_Y1, paste0(nome_y, " [Bootstrap]"), rec,
                      metodo_did = "ipw", bootstrap_did = TRUE)
    }
    painel <- montar_painel_y2(g)
    estimar_did_ipw(painel, G_Y2, ANOS_Y2, paste0(LABEL_Y2, " [Bootstrap]"), rec,
                    metodo_did = "ipw", bootstrap_did = TRUE)
  }
  
  # R4: Painel Estritamente Balanceado no SAEB (Y1)
  cat("\n\n", strrep("#", 70), "\n", sep = "")
  cat("## ROBUSTEZ 4: PAINEL ESTRITAMENTE BALANCEADO NO SAEB (2019-2025)\n")
  cat(strrep("#", 70), "\n", sep = "")
  
  for (rec in names(recortes_lista)) {
    g <- recortes_lista[[rec]]
    for (nome_y in names(Y1_VARS)) {
      painel_bal <- montar_painel_y1(g, Y1_VARS[[nome_y]]) %>%
        group_by(CO_MUNICIPIO) %>%
        filter(n_distinct(ano) == length(ANOS_Y1)) %>%
        ungroup()
      
      estimar_modelos(painel_bal, ANOS_Y1, BASE_Y1, ANTES_Y1, ANO_POS,
                      paste0(nome_y, " [Painel Bal]"), rec, ef_municipio = FALSE)
      
      estimar_did_ipw(painel_bal, G_Y1, ANOS_Y1,
                      paste0(nome_y, " [DiD-IPW Painel Bal]"), rec,
                      metodo_did = "ipw", painel_nao_balanceado = FALSE)
    }
  }
}

if (RODAR_ROBUSTEZ) {
  executar_robustez()
}

# -----------------------------------------------------------------------------
# 12. FECHAMENTO DAS SAÍDAS E GERAÇÃO DO requirements.txt
# -----------------------------------------------------------------------------
while (sink.number() > 0) sink()
close(con_resultados)

versoes_pacotes <- vapply(pacotes_necessarios, function(pkg) {
  sprintf("%-10s == %s", pkg, as.character(packageVersion(pkg)))
}, character(1))

linhas_req <- c(
  "# =============================================================================",
  "# REQUISITOS COMPUTACIONAIS E VERSÕES UTILIZADAS - ANÁLISE ETI",
  "# =============================================================================",
  sprintf("# Data de execução : %s", format(Sys.time(), "%Y-%m-%d %H:%M:%S")),
  sprintf("# Versão do R      : %s", R.version.string),
  sprintf("# Plataforma       : %s", R.version$platform),
  sprintf("# Sistema Operac.  : %s %s", Sys.info()[["sysname"]], Sys.info()[["release"]]),
  "",
  "# -----------------------------------------------------------------------------",
  "# 1. PACOTES PRINCIPAIS E VERSÕES EXATAS",
  "# -----------------------------------------------------------------------------",
  versoes_pacotes,
  "",
  "# Comando para instalação dos pacotes:",
  sprintf("# install.packages(c(%s))",
          paste0('"', pacotes_necessarios, '"', collapse = ", ")),
  "",
  "# -----------------------------------------------------------------------------",
  "# 2. DETALHES COMPLETOS DA SESSÃO R (sessionInfo)",
  "# -----------------------------------------------------------------------------",
  capture.output(sessionInfo())
)

con_req <- file(ARQUIVO_REQUIREMENTS, open = "wt", encoding = "UTF-8")
writeLines(linhas_req, con = con_req)
close(con_req)

cat("\nExecução concluída!\n")
cat(" - Tabelas de resultados salvas em :", ARQUIVO_RESULTADOS, "\n")
cat(" - Requisitos e versões salvos em  :", ARQUIVO_REQUIREMENTS, "\n")

# =============================================================================
# FIM DO SCRIPT
# =============================================================================