# ============================================================
# STATCAL ONLINE - Panel Financial Descriptive, Correlation,
# and Regression Assumption Analyzer
# R Shiny Version
# ============================================================
# Required packages:
# install.packages(c(
#   "shiny", "shinydashboard", "DT", "readxl", "dplyr", "ggplot2",
#   "shinycssloaders", "scales", "openxlsx"
# ))
#
# Shinylive-friendly note:
# This version avoids heavy regression helper packages such as car, lmtest,
# and moments. VIF, Jarque-Bera, Breusch-Pagan, Durbin-Watson, and Runs
# diagnostics are computed with base R to reduce WebAssembly dependency issues.

required_packages <- c(
  "shiny", "shinydashboard", "DT", "readxl", "dplyr", "ggplot2",
  "shinycssloaders", "scales", "openxlsx"
)

missing_packages <- required_packages[!vapply(required_packages, requireNamespace, logical(1), quietly = TRUE)]
if (length(missing_packages) > 0) {
  stop(
    "Please install the following R packages first: ",
    paste(missing_packages, collapse = ", "),
    call. = FALSE
  )
}

library(shiny)
library(shinydashboard)
library(DT)
library(readxl)
library(dplyr)
library(ggplot2)
library(shinycssloaders)
library(scales)
library(openxlsx)

# ============================================================
# CONSTANTS
# ============================================================

APP_NAME <- "STATCAL ONLINE"
APP_TITLE <- "Panel Financial Descriptive, Correlation, and Regression Assumption Analyzer"
APP_UPDATED <- "Last updated on June 20, 2026"
WEBSITE_URL <- "https://statcal.com/"
STATCAL_ONLINE_URL <- "https://statcal.com/statcal%20online.html"
TRAINING_DATA_URL <- "https://drive.google.com/drive/folders/1eSO-VTzOEp_znJ3SQiFqORyWq6Gbp_-m?usp=sharing"
SAMPLE_DATA_PATH <- "data keuangan.xlsx"
FINANCIAL_URL_COL <- "Financial Statement URL"
ID_COL <- "Kode Emiten"
TIME_COL <- "Year"

THEMES <- list(
  "White Publication" = list(
    figure_facecolor = "white", axes_facecolor = "white", text_color = "#111111",
    grid_color = "#D9D9D9", spine_color = "#222222", point_color = "#1F4E79"
  ),
  "Light Gray Editorial" = list(
    figure_facecolor = "#F7F7F7", axes_facecolor = "#FFFFFF", text_color = "#111111",
    grid_color = "#D0D0D0", spine_color = "#333333", point_color = "#1F4E79"
  ),
  "Warm Ivory Journal" = list(
    figure_facecolor = "#FBF7EF", axes_facecolor = "#FFFDF8", text_color = "#1F1F1F",
    grid_color = "#DDD4C4", spine_color = "#3A3A3A", point_color = "#8B4513"
  ),
  "Cool Blue Scientific" = list(
    figure_facecolor = "#F3F7FB", axes_facecolor = "#FFFFFF", text_color = "#0B1F33",
    grid_color = "#C8D6E5", spine_color = "#1F4E79", point_color = "#1F4E79"
  ),
  "Dark Navy Presentation" = list(
    figure_facecolor = "#0B1320", axes_facecolor = "#111C2E", text_color = "#FFFFFF",
    grid_color = "#3B4A5F", spine_color = "#B8C7D9", point_color = "#BBE1FA"
  ),
  "Minimal Scopus Style" = list(
    figure_facecolor = "#FFFFFF", axes_facecolor = "#FFFFFF", text_color = "#111111",
    grid_color = "#EAEAEA", spine_color = "#111111", point_color = "#1F4E79"
  )
)

CORR_PALETTES <- list(
  "Blue-White-Red Classic" = list(colors = c("#2166AC", "#F7F7F7", "#B2182B"), values = c(-1, 0, 1)),
  "Navy-White-Orange" = list(colors = c("#053061", "#F7F7F7", "#B35806"), values = c(-1, 0, 1)),
  "Teal-White-Purple" = list(colors = c("#018571", "#F7F7F7", "#762A83"), values = c(-1, 0, 1)),
  "Scientific Blue-Yellow-Red" = list(colors = c("#313695", "#74ADD1", "#FFFFBF", "#F46D43", "#A50026"), values = c(-1, -0.5, 0, 0.5, 1)),
  "High-Contrast Journal" = list(colors = c("#081D58", "#2B8CBE", "#F7F7F7", "#F03B20", "#67000D"), values = c(-1, -0.5, 0, 0.5, 1)),
  "Soft Publication Pastel" = list(colors = c("#92C5DE", "#F7F7F7", "#F4A582"), values = c(-1, 0, 1))
)

# ============================================================
# HELPER FUNCTIONS
# ============================================================

clean_dataframe <- function(df) {
  names(df) <- trimws(gsub("\\s+", " ", as.character(names(df))))
  df <- df[rowSums(is.na(df)) < ncol(df), , drop = FALSE]
  unnamed_cols <- grepl("^unnamed", tolower(names(df)))
  if (any(unnamed_cols)) {
    keep_unnamed <- vapply(df[unnamed_cols], function(x) !all(is.na(x)), logical(1))
    drop_names <- names(df)[unnamed_cols][!keep_unnamed]
    if (length(drop_names) > 0) df <- df[, !names(df) %in% drop_names, drop = FALSE]
  }
  rownames(df) <- NULL
  as.data.frame(df)
}

make_display_safe <- function(df) {
  df <- as.data.frame(df)
  for (nm in names(df)) {
    if (is.factor(df[[nm]])) df[[nm]] <- as.character(df[[nm]])
  }
  df
}

to_numeric_vector <- function(x) {
  if (is.numeric(x)) return(as.numeric(x))
  txt <- as.character(x)
  txt <- gsub(",", "", txt, fixed = TRUE)
  txt <- gsub("−", "-", txt, fixed = TRUE)
  txt <- gsub("—", "", txt, fixed = TRUE)
  txt <- trimws(txt)
  txt[txt %in% c("", "nan", "NaN", "None", "NaT", "-", "N/A", "NA", "n/a", "na")] <- NA
  convert_one <- function(v) {
    if (is.na(v) || v == "") return(NA_real_)
    negative <- FALSE
    if (grepl("^\\(.*\\)$", v)) {
      negative <- TRUE
      v <- sub("^\\(", "", sub("\\)$", "", v))
    }
    multiplier <- 1
    last_char <- tolower(substr(v, nchar(v), nchar(v)))
    if (last_char == "k") {
      multiplier <- 1000; v <- substr(v, 1, nchar(v) - 1)
    } else if (last_char == "m") {
      multiplier <- 1000000; v <- substr(v, 1, nchar(v) - 1)
    } else if (last_char == "b") {
      multiplier <- 1000000000; v <- substr(v, 1, nchar(v) - 1)
    } else if (last_char == "t") {
      multiplier <- 1000000000000; v <- substr(v, 1, nchar(v) - 1)
    }
    v <- trimws(gsub("%", "", v, fixed = TRUE))
    out <- suppressWarnings(as.numeric(v))
    if (is.na(out)) return(NA_real_)
    out <- out * multiplier
    if (negative) out <- -out
    out
  }
  vapply(txt, convert_one, numeric(1))
}

detect_numeric_columns <- function(df, min_valid_ratio = 0.45) {
  numeric_cols <- character(0)
  for (nm in names(df)) {
    non_null <- sum(!is.na(df[[nm]]))
    if (non_null == 0) next
    numeric_v <- to_numeric_vector(df[[nm]])
    valid_ratio <- sum(!is.na(numeric_v)) / max(non_null, 1)
    if (valid_ratio >= min_valid_ratio) numeric_cols <- c(numeric_cols, nm)
  }
  numeric_cols
}

sorted_unique_values <- function(x) {
  vals <- unique(x[!is.na(x)])
  vals[order(as.character(vals))]
}

default_numeric_columns <- function(cols, n = 4) {
  valid <- cols[!tolower(trimws(cols)) %in% c("year", "tahun")]
  if (length(valid) == 0) return(character(0))
  preferred <- intersect(c("Earning per Share", "Return on Asset (ROA)", "Return on Equity (ROE)", "Debt to Asset Ratio (DAR)", "Debt to Equity Ratio (DER)"), valid)
  if (length(preferred) > 0) return(preferred[seq_len(min(n, length(preferred)))])
  valid[seq_len(min(n, length(valid)))]
}

safe_number <- function(x, default_value, min_value = NULL, max_value = NULL) {
  out <- suppressWarnings(as.numeric(x))
  if (length(out) == 0 || is.na(out) || !is.finite(out)) out <- default_value
  if (!is.null(min_value)) out <- max(out, min_value)
  if (!is.null(max_value)) out <- min(out, max_value)
  out
}

safe_min <- function(x) if (all(is.na(x))) NA_real_ else min(x, na.rm = TRUE)
safe_max <- function(x) if (all(is.na(x))) NA_real_ else max(x, na.rm = TRUE)
safe_mean <- function(x) if (all(is.na(x))) NA_real_ else mean(x, na.rm = TRUE)
safe_sd <- function(x) if (sum(!is.na(x)) > 1) sd(x, na.rm = TRUE) else NA_real_

round_numeric_df <- function(df, digits) {
  df <- as.data.frame(df)
  numeric_cols <- vapply(df, is.numeric, logical(1))
  df[numeric_cols] <- lapply(df[numeric_cols], round, digits = digits)
  df
}

get_theme <- function(theme_name) {
  if (is.null(theme_name) || length(theme_name) == 0 || is.na(theme_name) || !(theme_name %in% names(THEMES))) {
    return(THEMES[["White Publication"]])
  }
  THEMES[[theme_name]]
}

safe_theme_bg <- function(theme_name) {
  tryCatch(get_theme(theme_name)$figure_facecolor, error = function(e) "white")
}

legend_position_value <- function(position_label) {
  if (is.null(position_label) || position_label == "None / Hide legend") return("none")
  tolower(position_label)
}

statcal_theme_gg <- function(theme_name,
                             title_size = 16,
                             subtitle_size = 11,
                             axis_title_size = 11,
                             axis_text_size = 9,
                             panel_title_size = 11,
                             legend_title_size = 10,
                             legend_text_size = 9,
                             legend_position = "Right",
                             x_text_angle = 45) {
  th <- get_theme(theme_name)
  theme_minimal(base_size = axis_text_size) +
    theme(
      plot.background = element_rect(fill = th$figure_facecolor, color = NA),
      panel.background = element_rect(fill = th$axes_facecolor, color = NA),
      panel.grid.major = element_line(color = th$grid_color, linewidth = 0.35),
      panel.grid.minor = element_line(color = th$grid_color, linewidth = 0.15),
      axis.text = element_text(color = th$text_color, size = axis_text_size),
      axis.text.x = element_text(angle = x_text_angle, hjust = ifelse(x_text_angle == 0, 0.5, 1), color = th$text_color, size = axis_text_size),
      axis.title = element_text(color = th$text_color, face = "bold", size = axis_title_size),
      plot.title = element_text(color = th$text_color, face = "bold", size = title_size),
      plot.subtitle = element_text(color = th$text_color, size = subtitle_size),
      strip.text = element_text(color = th$text_color, face = "bold", size = panel_title_size),
      legend.text = element_text(color = th$text_color, size = legend_text_size),
      legend.title = element_text(color = th$text_color, face = "bold", size = legend_title_size),
      legend.background = element_rect(fill = th$figure_facecolor, color = NA),
      legend.position = legend_position_value(legend_position)
    )
}

# ============================================================
# DESCRIPTIVE STATISTICS
# ============================================================

compute_descriptive_statistics <- function(df, numeric_cols, digits = 3) {
  validate(need(length(numeric_cols) >= 1, "Please select at least one numeric variable."))
  rows <- lapply(numeric_cols, function(nm) {
    x <- to_numeric_vector(df[[nm]])
    data.frame(
      Variable = nm,
      N = sum(!is.na(x)),
      Minimum = safe_min(x),
      Maximum = safe_max(x),
      Mean = safe_mean(x),
      `Standard Deviation` = safe_sd(x),
      check.names = FALSE
    )
  })
  round_numeric_df(dplyr::bind_rows(rows), digits)
}

compute_grouped_descriptive_statistics <- function(df, numeric_cols, group_cols, digits = 3) {
  validate(need(length(numeric_cols) >= 1, "Please select at least one numeric variable."))
  if (is.null(group_cols) || length(group_cols) == 0 || identical(group_cols, "None")) {
    return(compute_descriptive_statistics(df, numeric_cols, digits))
  }
  group_cols <- group_cols[group_cols %in% names(df)]
  if (length(group_cols) == 0) return(compute_descriptive_statistics(df, numeric_cols, digits))
  rows <- lapply(numeric_cols, function(nm) {
    tmp <- df[, group_cols, drop = FALSE]
    tmp$.value <- to_numeric_vector(df[[nm]])
    out <- tmp %>%
      group_by(across(all_of(group_cols))) %>%
      summarise(
        N = sum(!is.na(.value)),
        Minimum = safe_min(.value),
        Maximum = safe_max(.value),
        Mean = safe_mean(.value),
        `Standard Deviation` = safe_sd(.value),
        .groups = "drop"
      )
    out <- as.data.frame(out)
    cbind(out[, group_cols, drop = FALSE], Variable = nm, out[, setdiff(names(out), group_cols), drop = FALSE])
  })
  round_numeric_df(dplyr::bind_rows(rows), digits)
}

# ============================================================
# CORRELATION
# ============================================================

compute_correlation_results <- function(df, numeric_cols, method = "pearson", digits = 3) {
  validate(need(length(numeric_cols) >= 2, "Please select at least two numeric variables."))
  num_df <- as.data.frame(lapply(numeric_cols, function(nm) to_numeric_vector(df[[nm]])))
  names(num_df) <- numeric_cols
  corr <- suppressWarnings(cor(num_df, use = "pairwise.complete.obs", method = method))
  pvals <- matrix(NA_real_, nrow = length(numeric_cols), ncol = length(numeric_cols), dimnames = list(numeric_cols, numeric_cols))
  for (i in seq_along(numeric_cols)) {
    for (j in seq_along(numeric_cols)) {
      pair <- num_df[, c(i, j), drop = FALSE]
      pair <- pair[complete.cases(pair), , drop = FALSE]
      if (nrow(pair) >= 3 && sd(pair[[1]]) > 0 && sd(pair[[2]]) > 0) {
        test <- tryCatch(cor.test(pair[[1]], pair[[2]], method = method), error = function(e) NULL)
        if (!is.null(test)) pvals[i, j] <- test$p.value
      }
    }
  }
  list(
    corr = round(corr, digits),
    pvals = round(pvals, digits),
    corr_table = cbind(Variable = rownames(corr), as.data.frame(round(corr, digits), check.names = FALSE)),
    pval_table = cbind(Variable = rownames(pvals), as.data.frame(round(pvals, digits), check.names = FALSE))
  )
}

get_corr_palette <- function(palette_name) {
  if (is.null(palette_name) || !(palette_name %in% names(CORR_PALETTES))) {
    return(CORR_PALETTES[["Blue-White-Red Classic"]])
  }
  CORR_PALETTES[[palette_name]]
}

correlation_fill_scale <- function(palette_name) {
  pal <- get_corr_palette(palette_name)
  ggplot2::scale_fill_gradientn(
    colors = pal$colors,
    values = scales::rescale(pal$values, to = c(0, 1), from = c(-1, 1)),
    limits = c(-1, 1),
    na.value = "grey90",
    name = "Correlation"
  )
}

create_correlation_heatmap <- function(corr_matrix,
                                       title,
                                       theme_name,
                                       palette_name,
                                       show_values = TRUE,
                                       value_digits = 3,
                                       value_label_size = 3,
                                       legend_position = "Right",
                                       title_size = 16,
                                       axis_text_size = 9,
                                       legend_title_size = 10,
                                       legend_text_size = 9,
                                       x_text_angle = 45) {
  th <- get_theme(theme_name)
  corr_df <- as.data.frame(as.table(corr_matrix), stringsAsFactors = FALSE)
  names(corr_df) <- c("Var1", "Var2", "Correlation")
  p <- ggplot(corr_df, aes(x = Var2, y = Var1, fill = Correlation)) +
    geom_tile(color = "white", linewidth = 0.4) +
    correlation_fill_scale(palette_name) +
    labs(title = title, x = NULL, y = NULL, fill = "Correlation") +
    coord_fixed() +
    statcal_theme_gg(
      theme_name = theme_name,
      title_size = title_size,
      subtitle_size = 10,
      axis_title_size = 10,
      axis_text_size = axis_text_size,
      panel_title_size = 10,
      legend_title_size = legend_title_size,
      legend_text_size = legend_text_size,
      legend_position = legend_position,
      x_text_angle = x_text_angle
    ) +
    theme(panel.grid = element_blank())
  if (show_values) {
    fmt <- paste0("%.", value_digits, "f")
    p <- p + geom_text(aes(label = ifelse(is.na(Correlation), "", sprintf(fmt, Correlation))), size = value_label_size, color = th$text_color)
  }
  p
}

# ============================================================
# REGRESSION AND ASSUMPTION TESTS
# ============================================================

significance_stars <- function(p_value) {
  ifelse(is.na(p_value), "",
         ifelse(p_value < 0.001, "***",
                ifelse(p_value < 0.01, "**",
                       ifelse(p_value < 0.05, "*",
                              ifelse(p_value < 0.10, "†", "")))))
}

significance_decision <- function(p_value, alpha) {
  ifelse(is.na(p_value), "Not available", ifelse(p_value < alpha, "Significant", "Not significant"))
}

assumption_decision <- function(p_value, alpha, ok_message, problem_message) {
  ifelse(is.na(p_value), "Not available", ifelse(p_value >= alpha, ok_message, problem_message))
}

prepare_regression_data <- function(df, dependent_col, independent_cols) {
  reg_df <- data.frame(Source_Row = seq_len(nrow(df)), check.names = FALSE)
  for (id_col in intersect(c(ID_COL, "Nama Perusahan", TIME_COL), names(df))) {
    reg_df[[id_col]] <- df[[id_col]]
  }
  reg_df$Y <- to_numeric_vector(df[[dependent_col]])
  for (i in seq_along(independent_cols)) {
    reg_df[[paste0("X", i)]] <- to_numeric_vector(df[[independent_cols[i]]])
  }
  required <- c("Y", paste0("X", seq_along(independent_cols)))
  mapping <- data.frame(
    Model_Term = c("(Intercept)", paste0("X", seq_along(independent_cols))),
    Variable = c("Intercept", independent_cols),
    stringsAsFactors = FALSE
  )
  reg_df <- reg_df[complete.cases(reg_df[, required, drop = FALSE]), , drop = FALSE]
  attr(reg_df, "mapping") <- mapping
  rownames(reg_df) <- NULL
  reg_df
}

fit_ols_regression <- function(df, dependent_col, independent_cols) {
  validate(need(!is.null(dependent_col), "Please select a dependent variable."))
  validate(need(length(independent_cols) >= 1, "Please select at least one independent variable."))
  reg_df <- prepare_regression_data(df, dependent_col, independent_cols)
  validate(need(nrow(reg_df) >= length(independent_cols) + 2, "Not enough complete observations for the selected regression model."))
  formula_text <- paste("Y ~", paste(paste0("X", seq_along(independent_cols)), collapse = " + "))
  model <- lm(as.formula(formula_text), data = reg_df)
  list(model = model, reg_df = reg_df, mapping = attr(reg_df, "mapping"))
}

term_to_variable <- function(terms, mapping) {
  out <- mapping$Variable[match(terms, mapping$Model_Term)]
  out[is.na(out)] <- terms[is.na(out)]
  out
}

model_fit_summary_table <- function(model, dependent_col, decimal_digits) {
  smry <- summary(model)
  fstat <- smry$fstatistic
  f_value <- if (!is.null(fstat)) unname(fstat[1]) else NA_real_
  f_p <- if (!is.null(fstat)) pf(fstat[1], fstat[2], fstat[3], lower.tail = FALSE) else NA_real_
  rmse <- sqrt(mean(residuals(model)^2, na.rm = TRUE))
  out <- data.frame(
    `Dependent Variable` = dependent_col,
    N = length(model$residuals),
    `R-Squared` = smry$r.squared,
    `Adjusted R-Squared` = smry$adj.r.squared,
    `F-statistic` = f_value,
    `Prob(F-statistic)` = f_p,
    AIC = AIC(model),
    BIC = BIC(model),
    RMSE = rmse,
    `DF Model` = length(coef(model)) - 1,
    `DF Residual` = df.residual(model),
    check.names = FALSE
  )
  round_numeric_df(out, decimal_digits)
}

regression_coefficient_table <- function(model, mapping, alpha, decimal_digits) {
  coef_mat <- summary(model)$coefficients
  ci <- tryCatch(
    confint(model, level = 1 - alpha),
    error = function(e) matrix(NA_real_, nrow = nrow(coef_mat), ncol = 2, dimnames = list(rownames(coef_mat), c("Lower", "Upper")))
  )
  out <- data.frame(
    Variable = term_to_variable(rownames(coef_mat), mapping),
    Coefficient = coef_mat[, 1],
    `Std. Error` = coef_mat[, 2],
    `t-statistic` = coef_mat[, 3],
    `p-value` = coef_mat[, 4],
    Significance = significance_stars(coef_mat[, 4]),
    Decision = significance_decision(coef_mat[, 4], alpha),
    `CI Lower` = ci[, 1],
    `CI Upper` = ci[, 2],
    check.names = FALSE
  )
  round_numeric_df(out, decimal_digits)
}

# ============================================================
# BASE R DIAGNOSTIC HELPERS FOR SHINYLIVE COMPATIBILITY
# ============================================================
# These functions replace car::vif(), lmtest::bptest(), lmtest::dwtest(),
# and moments::jarque.test() so that shinylive::export() does not need
# additional heavy WebAssembly dependencies such as car, Deriv, doBy, or forecast.

manual_jarque_bera_test <- function(x) {
  x <- x[is.finite(x)]
  n <- length(x)
  if (n < 3 || stats::sd(x) == 0) {
    return(list(statistic = NA_real_, p.value = NA_real_))
  }
  z <- (x - mean(x)) / stats::sd(x)
  skewness <- mean(z^3)
  kurtosis <- mean(z^4)
  jb <- n / 6 * (skewness^2 + ((kurtosis - 3)^2) / 4)
  p_value <- stats::pchisq(jb, df = 2, lower.tail = FALSE)
  list(statistic = jb, p.value = p_value)
}

manual_vif <- function(reg_df, independent_cols) {
  x_cols <- paste0("X", seq_along(independent_cols))
  if (length(x_cols) <= 1) {
    out <- rep(1, length(x_cols))
    names(out) <- x_cols
    return(out)
  }
  out <- numeric(length(x_cols))
  names(out) <- x_cols
  for (target in x_cols) {
    predictors <- setdiff(x_cols, target)
    f <- stats::as.formula(paste(target, "~", paste(predictors, collapse = " + ")))
    fit <- tryCatch(stats::lm(f, data = reg_df), error = function(e) NULL)
    if (is.null(fit)) {
      out[target] <- NA_real_
    } else {
      r2 <- tryCatch(summary(fit)$r.squared, error = function(e) NA_real_)
      out[target] <- ifelse(is.finite(r2) && r2 < 1, 1 / (1 - r2), NA_real_)
    }
  }
  out
}

manual_breusch_pagan_test <- function(model) {
  e <- stats::residuals(model)
  X <- stats::model.matrix(model)
  if (ncol(X) <= 1 || length(e) <= ncol(X)) {
    return(list(statistic = NA_real_, parameter = NA_real_, p.value = NA_real_))
  }
  aux_df <- as.data.frame(X[, -1, drop = FALSE])
  aux_df$.e2 <- e^2
  fit <- tryCatch(stats::lm(.e2 ~ ., data = aux_df), error = function(e) NULL)
  if (is.null(fit)) {
    return(list(statistic = NA_real_, parameter = NA_real_, p.value = NA_real_))
  }
  r2 <- tryCatch(summary(fit)$r.squared, error = function(e) NA_real_)
  n <- length(e)
  df <- ncol(X) - 1
  lm_stat <- n * r2
  p_value <- ifelse(is.finite(lm_stat), stats::pchisq(lm_stat, df = df, lower.tail = FALSE), NA_real_)
  list(statistic = lm_stat, parameter = df, p.value = p_value)
}

manual_durbin_watson_test <- function(model, alpha) {
  e <- stats::residuals(model)
  e <- e[is.finite(e)]
  if (length(e) < 3 || sum(e^2) == 0) {
    return(data.frame(
      Test = "Durbin-Watson",
      Statistic = NA_real_,
      Runs = NA_real_,
      `p-value` = NA_real_,
      Decision = "Not available",
      check.names = FALSE
    ))
  }
  dw <- sum(diff(e)^2) / sum(e^2)
  decision <- if (is.na(dw)) {
    "Not available"
  } else if (dw < 1.5) {
    "Potential positive autocorrelation"
  } else if (dw > 2.5) {
    "Potential negative autocorrelation"
  } else {
    "No serious autocorrelation indicated by DW rule of thumb"
  }
  data.frame(
    Test = "Durbin-Watson",
    Statistic = dw,
    Runs = NA_real_,
    `p-value` = NA_real_,
    Decision = decision,
    check.names = FALSE
  )
}


normality_tests <- function(residuals, alpha, decimal_digits) {
  residuals <- residuals[is.finite(residuals)]
  if (length(residuals) < 3) {
    return(data.frame(Test = character(), Statistic = numeric(), `p-value` = numeric(), Decision = character(), Note = character(), check.names = FALSE))
  }
  z <- if (sd(residuals) > 0) (residuals - mean(residuals)) / sd(residuals) else residuals
  rows <- list()
  ks <- suppressWarnings(tryCatch(stats::ks.test(z, "pnorm"), error = function(e) NULL))
  rows[[length(rows) + 1]] <- data.frame(
    Test = "Kolmogorov-Smirnov",
    Statistic = if (is.null(ks)) NA_real_ else unname(ks$statistic),
    `p-value` = if (is.null(ks)) NA_real_ else ks$p.value,
    Decision = if (!is.null(ks)) assumption_decision(ks$p.value, alpha, "Normal residuals", "Non-normal residuals") else "Not available",
    Note = "Based on standardized residuals using ks.test().",
    check.names = FALSE
  )
  jb <- tryCatch(manual_jarque_bera_test(residuals), error = function(e) NULL)
  rows[[length(rows) + 1]] <- data.frame(
    Test = "Jarque-Bera",
    Statistic = if (is.null(jb)) NA_real_ else unname(jb$statistic),
    `p-value` = if (is.null(jb)) NA_real_ else jb$p.value,
    Decision = if (!is.null(jb)) assumption_decision(jb$p.value, alpha, "Normal residuals", "Non-normal residuals") else "Not available",
    Note = "Computed with a base R Jarque-Bera formula for Shinylive compatibility.",
    check.names = FALSE
  )
  shapiro_values <- if (length(residuals) > 5000) residuals[1:5000] else residuals
  sw <- tryCatch(stats::shapiro.test(shapiro_values), error = function(e) NULL)
  rows[[length(rows) + 1]] <- data.frame(
    Test = "Shapiro-Wilk",
    Statistic = if (is.null(sw)) NA_real_ else unname(sw$statistic),
    `p-value` = if (is.null(sw)) NA_real_ else sw$p.value,
    Decision = if (!is.null(sw)) assumption_decision(sw$p.value, alpha, "Normal residuals", "Non-normal residuals") else "Not available",
    Note = if (length(residuals) > 5000) "Computed on first 5000 residuals due to shapiro.test() limitation." else "Computed using shapiro.test().",
    check.names = FALSE
  )
  round_numeric_df(dplyr::bind_rows(rows), decimal_digits)
}

multicollinearity_diagnostics <- function(model, reg_df, independent_cols, decimal_digits) {
  if (length(independent_cols) == 1) {
    vif_df <- data.frame(
      Variable = independent_cols,
      VIF = 1,
      Tolerance = 1,
      `Common Rule` = "Acceptable",
      check.names = FALSE
    )
  } else {
    vif_values <- tryCatch(manual_vif(reg_df, independent_cols), error = function(e) rep(NA_real_, length(independent_cols)))
    model_terms <- names(vif_values)
    if (is.null(model_terms)) model_terms <- paste0("X", seq_along(independent_cols))
    mapping <- attr(reg_df, "mapping")
    original_names <- term_to_variable(model_terms, mapping)
    vif_df <- data.frame(
      Variable = original_names,
      VIF = as.numeric(vif_values),
      Tolerance = 1 / as.numeric(vif_values),
      `Common Rule` = ifelse(as.numeric(vif_values) > 10, "Potential multicollinearity", "Acceptable"),
      check.names = FALSE
    )
  }
  x_cols <- paste0("X", seq_along(independent_cols))
  corr_df <- as.data.frame(round(cor(reg_df[, x_cols, drop = FALSE], use = "pairwise.complete.obs"), decimal_digits))
  names(corr_df) <- independent_cols
  corr_df <- cbind(Variable = independent_cols, corr_df)
  list(vif = round_numeric_df(vif_df, decimal_digits), corr = corr_df)
}

runs_test <- function(residuals, alpha) {
  residuals <- residuals[is.finite(residuals)]
  med <- median(residuals)
  signs <- residuals > med
  signs <- signs[residuals != med]
  n1 <- sum(signs)
  n2 <- length(signs) - n1
  if (n1 == 0 || n2 == 0 || length(signs) < 2) {
    runs <- NA_real_; z_stat <- NA_real_; p_value <- NA_real_
  } else {
    runs <- 1 + sum(signs[-1] != signs[-length(signs)])
    expected_runs <- 1 + (2 * n1 * n2) / (n1 + n2)
    variance_runs <- (2 * n1 * n2 * (2 * n1 * n2 - n1 - n2)) / (((n1 + n2)^2) * (n1 + n2 - 1))
    z_stat <- if (variance_runs > 0) (runs - expected_runs) / sqrt(variance_runs) else NA_real_
    p_value <- if (is.finite(z_stat)) 2 * pnorm(abs(z_stat), lower.tail = FALSE) else NA_real_
  }
  data.frame(
    Test = "Runs Test",
    Statistic = z_stat,
    Runs = runs,
    `p-value` = p_value,
    Decision = ifelse(!is.na(p_value) && p_value >= alpha, "No autocorrelation pattern detected", "Autocorrelation pattern detected"),
    check.names = FALSE
  )
}

autocorrelation_tests <- function(model, alpha, decimal_digits) {
  dw_df <- manual_durbin_watson_test(model, alpha)
  round_numeric_df(dplyr::bind_rows(runs_test(residuals(model), alpha), dw_df), decimal_digits)
}

glejser_test <- function(model, reg_df, independent_cols, alpha, decimal_digits) {
  glejser_df <- reg_df
  glejser_df$ABS_RESID <- abs(residuals(model))
  formula_text <- paste("ABS_RESID ~", paste(paste0("X", seq_along(independent_cols)), collapse = " + "))
  gmodel <- lm(as.formula(formula_text), data = glejser_df)
  coef_mat <- summary(gmodel)$coefficients
  mapping <- attr(reg_df, "mapping")
  coef_df <- data.frame(
    Variable = term_to_variable(rownames(coef_mat), mapping),
    Coefficient = coef_mat[, 1],
    `t-statistic` = coef_mat[, 3],
    `p-value` = coef_mat[, 4],
    Decision = significance_decision(coef_mat[, 4], alpha),
    check.names = FALSE
  )
  smry <- summary(gmodel)
  fstat <- smry$fstatistic
  f_value <- if (!is.null(fstat)) unname(fstat[1]) else NA_real_
  f_p <- if (!is.null(fstat)) pf(fstat[1], fstat[2], fstat[3], lower.tail = FALSE) else NA_real_
  summary_df <- data.frame(
    Test = "Glejser Test",
    Statistic = f_value,
    `p-value` = f_p,
    Decision = ifelse(!is.na(f_p) && f_p < alpha, "Heteroskedasticity detected", "No heteroskedasticity detected"),
    check.names = FALSE
  )
  list(coef = round_numeric_df(coef_df, decimal_digits), summary = round_numeric_df(summary_df, decimal_digits))
}

heteroskedasticity_tests <- function(model, reg_df, independent_cols, alpha, decimal_digits) {
  bp <- tryCatch(manual_breusch_pagan_test(model), error = function(e) NULL)
  rows <- list(data.frame(
    Test = "Breusch-Pagan",
    Statistic = if (is.null(bp)) NA_real_ else unname(bp$statistic),
    `p-value` = if (is.null(bp)) NA_real_ else bp$p.value,
    Decision = if (!is.null(bp) && !is.na(bp$p.value) && bp$p.value < alpha) "Heteroskedasticity detected" else "No heteroskedasticity detected",
    check.names = FALSE
  ))
  glejser <- glejser_test(model, reg_df, independent_cols, alpha, decimal_digits)
  rows[[length(rows) + 1]] <- glejser$summary
  list(summary = round_numeric_df(dplyr::bind_rows(rows), decimal_digits), glejser_coef = glejser$coef)
}

outlier_influence_table <- function(model, reg_df, decimal_digits) {
  studentized <- tryCatch(rstudent(model), error = function(e) rep(NA_real_, length(residuals(model))))
  leverage <- tryCatch(hatvalues(model), error = function(e) rep(NA_real_, length(residuals(model))))
  cooks <- tryCatch(cooks.distance(model), error = function(e) rep(NA_real_, length(residuals(model))))
  n <- nrow(reg_df)
  p <- length(coef(model))
  leverage_cutoff <- 2 * p / max(n, 1)
  cooks_cutoff <- 4 / max(n, 1)
  out <- data.frame(Source_Row = reg_df$Source_Row, check.names = FALSE)
  for (id_col in intersect(c(ID_COL, "Nama Perusahan", TIME_COL), names(reg_df))) {
    out[[id_col]] <- reg_df[[id_col]]
  }
  out$Residual <- residuals(model)
  out$Fitted_Value <- fitted(model)
  out$Studentized_Residual <- studentized
  out$Leverage <- leverage
  out$Cooks_Distance <- cooks
  out$Residual_Outlier <- abs(studentized) > 3
  out$High_Leverage <- leverage > leverage_cutoff
  out$Influential_by_Cook <- cooks > cooks_cutoff
  out$Any_Flag <- out$Residual_Outlier | out$High_Leverage | out$Influential_by_Cook
  out$Rule <- sprintf("|Studentized residual| > 3; leverage > %.4f; Cook's D > %.4f", leverage_cutoff, cooks_cutoff)
  names(out) <- gsub("_", " ", names(out))
  round_numeric_df(out, decimal_digits)
}

plot_regression_diagnostics <- function(model, theme_name, show_grid = TRUE) {
  th <- get_theme(theme_name)
  old_par <- par(no.readonly = TRUE)
  on.exit(par(old_par))
  par(mfrow = c(1, 2), bg = th$figure_facecolor, col.axis = th$text_color, col.lab = th$text_color, col.main = th$text_color)
  plot(
    fitted(model), residuals(model),
    pch = 19, col = th$point_color,
    main = "Residuals vs Fitted Values",
    xlab = "Fitted value", ylab = "Residual"
  )
  abline(h = 0, lty = 2, col = th$spine_color, lwd = 2)
  if (show_grid) grid(col = th$grid_color)
  qqnorm(residuals(model), pch = 19, col = th$point_color, main = "Normal Q-Q Plot")
  qqline(residuals(model), col = th$spine_color, lwd = 2)
  if (show_grid) grid(col = th$grid_color)
}

# ============================================================
# STATIC EXPORT HELPERS
# ============================================================

write_error_png <- function(file, message, width = 8, height = 5, dpi = 300, bg = "white") {
  width <- safe_number(width, 8, 3, 20)
  height <- safe_number(height, 5, 3, 20)
  dpi <- safe_number(dpi, 300, 72, 1500)
  grDevices::png(filename = file, width = width, height = height, units = "in", res = dpi, bg = bg)
  on.exit(grDevices::dev.off(), add = TRUE)
  graphics::par(bg = bg, mar = c(1, 1, 1, 1))
  graphics::plot.new()
  graphics::text(0.5, 0.62, "STATCAL ONLINE", cex = 1.6, font = 2)
  graphics::text(0.5, 0.50, "PNG export could not be generated.", cex = 1.1)
  graphics::text(0.5, 0.40, paste("Reason:", message), cex = 0.8)
}

make_static_export_dir <- function() {
  export_dir <- file.path(getwd(), "www", "statcal_exports")
  if (!dir.exists(export_dir)) {
    dir.create(export_dir, recursive = TRUE, showWarnings = FALSE)
  }
  export_dir
}

make_static_export_dir()

make_export_filename <- function(prefix, ext = "png", dpi = NULL) {
  stamp <- format(Sys.time(), "%Y%m%d_%H%M%S")
  if (!is.null(dpi)) paste0(prefix, "_", dpi, "dpi_", stamp, ".", ext) else paste0(prefix, "_", stamp, ".", ext)
}

make_static_href <- function(filename) {
  paste0("statcal_exports/", utils::URLencode(filename, reserved = TRUE))
}

export_ggplot_static_png <- function(plot_function, prefix, width, height, dpi, bg = "white") {
  export_dir <- make_static_export_dir()
  width <- safe_number(width, 8, 3, 30)
  height <- safe_number(height, 6, 3, 30)
  dpi <- safe_number(dpi, 1200, 72, 1500)
  bg <- ifelse(is.null(bg) || length(bg) == 0 || is.na(bg), "white", bg)
  filename <- make_export_filename(prefix, "png", dpi)
  out_file <- file.path(export_dir, filename)
  result <- tryCatch({
    plot_object <- plot_function()
    if (!inherits(plot_object, "ggplot")) stop("The selected output is not a ggplot object. Please check the selected variables.")
    grDevices::png(
      filename = out_file,
      width = width,
      height = height,
      units = "in",
      res = dpi,
      bg = bg,
      type = ifelse(.Platform$OS.type == "windows", "windows", "cairo")
    )
    print(plot_object)
    grDevices::dev.off()
    if (!file.exists(out_file) || file.info(out_file)$size <= 0) stop("The PNG file was not created.")
    list(ok = TRUE, message = "PNG file has been generated successfully.", file = normalizePath(out_file, winslash = "/", mustWork = FALSE), href = make_static_href(filename), filename = filename)
  }, error = function(e) {
    while (grDevices::dev.cur() > 1) try(grDevices::dev.off(), silent = TRUE)
    write_error_png(out_file, conditionMessage(e), width = width, height = height, dpi = min(dpi, 600), bg = bg)
    list(ok = FALSE, message = paste("PNG export failed, but an error PNG was generated:", conditionMessage(e)), file = normalizePath(out_file, winslash = "/", mustWork = FALSE), href = make_static_href(filename), filename = filename)
  })
  result
}

export_base_static_png <- function(plot_function, prefix, width, height, dpi, bg = "white") {
  export_dir <- make_static_export_dir()
  width <- safe_number(width, 8, 3, 30)
  height <- safe_number(height, 6, 3, 30)
  dpi <- safe_number(dpi, 1200, 72, 1500)
  bg <- ifelse(is.null(bg) || length(bg) == 0 || is.na(bg), "white", bg)
  filename <- make_export_filename(prefix, "png", dpi)
  out_file <- file.path(export_dir, filename)
  result <- tryCatch({
    grDevices::png(filename = out_file, width = width, height = height, units = "in", res = dpi, bg = bg, type = ifelse(.Platform$OS.type == "windows", "windows", "cairo"))
    plot_function()
    grDevices::dev.off()
    if (!file.exists(out_file) || file.info(out_file)$size <= 0) stop("The PNG file was not created.")
    list(ok = TRUE, message = "PNG file has been generated successfully.", file = normalizePath(out_file, winslash = "/", mustWork = FALSE), href = make_static_href(filename), filename = filename)
  }, error = function(e) {
    while (grDevices::dev.cur() > 1) try(grDevices::dev.off(), silent = TRUE)
    write_error_png(out_file, conditionMessage(e), width = width, height = height, dpi = min(dpi, 600), bg = bg)
    list(ok = FALSE, message = paste("PNG export failed, but an error PNG was generated:", conditionMessage(e)), file = normalizePath(out_file, winslash = "/", mustWork = FALSE), href = make_static_href(filename), filename = filename)
  })
  result
}

static_export_link_ui <- function(result, button_label = "Download generated file", open_label = "Open file in new tab", preview_image = FALSE) {
  if (is.null(result)) {
    return(tags$p("Click Generate first, then the download link will appear here."))
  }
  ui <- tagList(
    tags$p(if (isTRUE(result$ok)) result$message else result$message),
    tags$a(href = result$href, download = result$filename, target = "_blank", class = "btn btn-success", icon("download"), button_label),
    tags$span(" "),
    tags$a(href = result$href, target = "_blank", class = "btn btn-info", icon("external-link-alt"), open_label),
    tags$p(style = "font-size: 12px; margin-top: 8px; color: #555;", paste("Generated file:", result$filename)),
    tags$p(style = "font-size: 11px; color: #777; word-break: break-all;", paste("Local file path:", result$file))
  )
  if (preview_image) ui <- tagList(ui, tags$img(src = result$href, style = "max-width: 100%; margin-top: 8px; border: 1px solid #ddd;"))
  ui
}

safe_sheet_name <- function(name) {
  name <- as.character(name)
  invalid_chars <- c("\\", "/", "?", "*", "[", "]", ":")
  for (ch in invalid_chars) name <- gsub(ch, "_", name, fixed = TRUE)
  name <- trimws(substr(name, 1, 31))
  ifelse(nchar(name) == 0, "Sheet", name)
}

write_table_sheet <- function(wb, sheet_name, df) {
  sheet_name <- safe_sheet_name(sheet_name)
  openxlsx::addWorksheet(wb, sheet_name)
  df <- make_display_safe(as.data.frame(df))
  openxlsx::writeData(wb, sheet_name, df)
  if (ncol(df) > 0) {
    openxlsx::setColWidths(wb, sheet_name, cols = 1:ncol(df), widths = "auto")
    header_style <- openxlsx::createStyle(textDecoration = "bold", fgFill = "#D9EAF7", border = "Bottom")
    openxlsx::addStyle(wb, sheet_name, header_style, rows = 1, cols = 1:ncol(df), gridExpand = TRUE)
    openxlsx::freezePane(wb, sheet_name, firstRow = TRUE)
  }
}

export_excel_static_file <- function(export_function, prefix) {
  export_dir <- make_static_export_dir()
  filename <- make_export_filename(prefix, "xlsx")
  out_file <- file.path(export_dir, filename)
  result <- tryCatch({
    export_function(out_file)
    if (!file.exists(out_file) || file.info(out_file)$size <= 0) stop("The Excel file was not created.")
    list(ok = TRUE, message = "Excel file has been generated successfully.", file = normalizePath(out_file, winslash = "/", mustWork = FALSE), href = make_static_href(filename), filename = filename)
  }, error = function(e) {
    list(ok = FALSE, message = paste("Excel export failed:", conditionMessage(e)), file = normalizePath(out_file, winslash = "/", mustWork = FALSE), href = make_static_href(filename), filename = filename)
  })
  result
}

# ============================================================
# UI
# ============================================================

legend_choices <- c("Right", "Left", "Top", "Bottom", "None / Hide legend")

ui <- dashboardPage(
  dashboardHeader(title = APP_NAME, titleWidth = "100%"),
  dashboardSidebar(disable = TRUE),
  dashboardBody(
    tags$head(
      tags$style(HTML("\n        .content-wrapper, .right-side { background-color: #f7f9fb; }\n        .box { border-radius: 10px; }\n        .statcal-title { font-size: 24px; font-weight: 700; color: #1F4E79; }\n        .statcal-subtitle { font-size: 18px; font-weight: 600; color: #333333; }\n        .statcal-note { line-height: 1.6; text-align: justify; }\n      "))
    ),
    fluidRow(
      box(
        width = 12, status = "primary", solidHeader = TRUE,
        title = "STATCAL ONLINE for Panel Financial Descriptive, Correlation, and Regression Assumption Analyzer",
        div(class = "statcal-title", APP_TITLE),
        div(class = "statcal-subtitle", APP_UPDATED),
        tags$p(class = "statcal-note",
               "This R Shiny application is designed for panel financial data analysis. Users can filter companies and years, calculate descriptive statistics, generate correlation matrices with p-values, estimate multiple linear regression models, evaluate classical assumption tests, and export tables or diagnostic graphics for scientific reporting."
        ),
        tags$p(
          tags$b("Website: "), tags$a(href = WEBSITE_URL, target = "_blank", WEBSITE_URL), tags$br(),
          tags$b("STATCAL ONLINE Page: "), tags$a(href = STATCAL_ONLINE_URL, target = "_blank", STATCAL_ONLINE_URL), tags$br(),
          tags$b("Training Data: "), tags$a(href = TRAINING_DATA_URL, target = "_blank", "Open Google Drive Folder")
        )
      )
    ),
    tabsetPanel(
      id = "main_tabs",
      tabPanel(
        "1. Data & Filters",
        br(),
        fluidRow(
          box(width = 12, title = "Data Input and Flexible Filters", status = "primary", solidHeader = TRUE,
              fileInput("uploaded_file", "Upload Excel file", accept = c(".xlsx", ".xls")),
              uiOutput("sheet_ui"),
              uiOutput("filter_ui"))
        ),
        fluidRow(
          valueBoxOutput("metric_original_rows", width = 3),
          valueBoxOutput("metric_filtered_rows", width = 3),
          valueBoxOutput("metric_columns", width = 3),
          valueBoxOutput("metric_numeric", width = 3)
        ),
        fluidRow(
          box(width = 12, title = "Dataset Preview", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("data_preview")))
        ),
        fluidRow(
          box(width = 12, title = "Financial Statement URL List", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              shinycssloaders::withSpinner(DTOutput("financial_url_table")))
        )
      ),
      tabPanel(
        "2. Descriptive Statistics",
        br(),
        fluidRow(
          box(width = 6, title = "Variable Selection", status = "primary", solidHeader = TRUE,
              uiOutput("desc_numeric_ui")),
          box(width = 4, title = "Split / Group Settings", status = "primary", solidHeader = TRUE,
              uiOutput("desc_group_ui")),
          box(width = 2, title = "Digits", status = "primary", solidHeader = TRUE,
              sliderInput("desc_digits", "Decimal digits", min = 0, max = 8, value = 3, step = 1))
        ),
        fluidRow(
          box(width = 12, title = "Univariate Descriptive Statistics", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("desc_table")))
        ),
        fluidRow(
          box(width = 12, title = "Grouped / Split Descriptive Statistics", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("grouped_desc_table")))
        )
      ),
      tabPanel(
        "3. Correlation Matrix",
        br(),
        fluidRow(
          box(width = 4, title = "Correlation Variables", status = "primary", solidHeader = TRUE,
              uiOutput("corr_numeric_ui")),
          box(width = 4, title = "Correlation Settings", status = "primary", solidHeader = TRUE,
              selectInput("corr_method", "Method", choices = c("Pearson" = "pearson", "Spearman" = "spearman"), selected = "pearson"),
              sliderInput("corr_digits", "Decimal digits", min = 0, max = 8, value = 3, step = 1),
              checkboxInput("corr_show_values", "Show values in heatmap", value = TRUE),
              sliderInput("corr_value_label_size", "Heatmap value label size", min = 2, max = 8, value = 3, step = 0.2)),
          box(width = 4, title = "Heatmap Style", status = "primary", solidHeader = TRUE,
              textInput("corr_title", "Title", value = "Correlation Heatmap of Financial Variables"),
              selectInput("corr_theme", "Background theme", choices = names(THEMES), selected = "White Publication"),
              selectInput("corr_palette", "Color palette", choices = names(CORR_PALETTES), selected = "Blue-White-Red Classic"),
              selectInput("corr_legend_position", "Legend position", choices = legend_choices, selected = "Right"))
        ),
        fluidRow(
          box(width = 12, title = "Correlation Heatmap", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(plotOutput("corr_heatmap", height = "650px")))
        ),
        fluidRow(
          box(width = 6, title = "Correlation Matrix", status = "info", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("corr_matrix_table"))),
          box(width = 6, title = "Correlation p-values", status = "info", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("corr_pvalue_table")))
        )
      ),
      tabPanel(
        "4. Regression & Assumption Tests",
        br(),
        fluidRow(
          box(width = 3, title = "Dependent Variable", status = "primary", solidHeader = TRUE,
              uiOutput("reg_dependent_ui")),
          box(width = 5, title = "Independent Variables", status = "primary", solidHeader = TRUE,
              uiOutput("reg_independent_ui")),
          box(width = 2, title = "Alpha and Digits", status = "primary", solidHeader = TRUE,
              selectInput("reg_alpha", "Alpha", choices = c("0.10" = 0.10, "0.05" = 0.05, "0.01" = 0.01), selected = 0.05),
              sliderInput("reg_digits", "Decimal digits", min = 0, max = 8, value = 4, step = 1)),
          box(width = 2, title = "Diagnostic Plot", status = "primary", solidHeader = TRUE,
              selectInput("reg_theme", "Plot theme", choices = names(THEMES), selected = "White Publication"),
              checkboxInput("reg_show_grid", "Show grid", value = TRUE))
        ),
        fluidRow(
          box(width = 6, title = "Model Fit Summary", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("reg_model_fit"))),
          box(width = 6, title = "Coefficient Estimates", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("reg_coefficients")))
        ),
        fluidRow(
          box(width = 6, title = "Residual Normality Tests", status = "primary", solidHeader = TRUE,
              tags$p("Normality tests: Kolmogorov-Smirnov, Shapiro-Wilk, and Jarque-Bera."),
              shinycssloaders::withSpinner(DTOutput("normality_table"))),
          box(width = 6, title = "Multicollinearity: VIF and Tolerance", status = "primary", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("vif_table")))
        ),
        fluidRow(
          box(width = 6, title = "Heteroskedasticity Tests", status = "primary", solidHeader = TRUE,
              tags$p("Heteroskedasticity tests: Glejser and Breusch-Pagan."),
              shinycssloaders::withSpinner(DTOutput("hetero_table"))),
          box(width = 6, title = "Autocorrelation Tests", status = "primary", solidHeader = TRUE,
              tags$p("Autocorrelation tests: Durbin-Watson and Runs Test."),
              shinycssloaders::withSpinner(DTOutput("autocorr_table")))
        ),
        fluidRow(
          box(width = 6, title = "Glejser Test Coefficients", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              shinycssloaders::withSpinner(DTOutput("glejser_coefficients"))),
          box(width = 6, title = "Correlation among Independent Variables", status = "info", solidHeader = TRUE, collapsible = TRUE, collapsed = TRUE,
              shinycssloaders::withSpinner(DTOutput("independent_corr_table")))
        ),
        fluidRow(
          valueBoxOutput("metric_residual_outliers", width = 4),
          valueBoxOutput("metric_high_leverage", width = 4),
          valueBoxOutput("metric_influential_cook", width = 4)
        ),
        fluidRow(
          box(width = 12, title = "Outlier and Influential Observation Detection", status = "danger", solidHeader = TRUE,
              shinycssloaders::withSpinner(DTOutput("outlier_table")))
        ),
        fluidRow(
          box(width = 12, title = "Residual Diagnostic Plots", status = "warning", solidHeader = TRUE,
              shinycssloaders::withSpinner(plotOutput("reg_diagnostic_plot", height = "460px")))
        )
      ),
      tabPanel(
        "5. Export",
        br(),
        fluidRow(
          box(width = 12, title = "Export Settings", status = "primary", solidHeader = TRUE,
              fluidRow(
                column(4, selectInput("export_dpi", "PNG resolution / DPI", choices = c(300, 600, 900, 1200, 1500), selected = 1200)),
                column(4, numericInput("export_width", "Export width (inches)", value = 8, min = 4, max = 30, step = 0.5)),
                column(4, numericInput("export_height", "Export height (inches)", value = 6, min = 3, max = 30, step = 0.5))
              ),
              tags$p(tags$b("Default DPI: "), "1200 DPI for publication-ready output."))
        ),
        fluidRow(
          box(width = 4, title = "Correlation Heatmap PNG", status = "warning", solidHeader = TRUE,
              actionButton("generate_corr_png", "Generate Correlation PNG", icon = icon("image")),
              br(), br(), uiOutput("corr_static_download_ui")),
          box(width = 4, title = "Regression Diagnostic PNG", status = "warning", solidHeader = TRUE,
              actionButton("generate_regression_png", "Generate Regression PNG", icon = icon("image")),
              br(), br(), uiOutput("regression_static_download_ui")),
          box(width = 4, title = "All Tables Excel", status = "success", solidHeader = TRUE,
              actionButton("generate_excel", "Generate All Tables Excel", icon = icon("file-excel")),
              br(), br(), uiOutput("excel_static_download_ui"),
              br(), downloadButton("download_excel_fallback", "Fallback Download Excel"))
        )
      )
    )
  )
)

# ============================================================
# SERVER
# ============================================================

server <- function(input, output, session) {
  corr_export_result <- reactiveVal(NULL)
  regression_export_result <- reactiveVal(NULL)
  excel_export_result <- reactiveVal(NULL)
  
  output$corr_static_download_ui <- renderUI({
    static_export_link_ui(corr_export_result(), "Download Correlation Heatmap PNG", "Open PNG in new tab", preview_image = TRUE)
  })
  
  output$regression_static_download_ui <- renderUI({
    static_export_link_ui(regression_export_result(), "Download Regression Diagnostic PNG", "Open PNG in new tab", preview_image = TRUE)
  })
  
  output$excel_static_download_ui <- renderUI({
    static_export_link_ui(excel_export_result(), "Download All Tables Excel", "Open Excel file in new tab", preview_image = FALSE)
  })
  
  current_excel_path <- reactive({
    if (!is.null(input$uploaded_file)) {
      input$uploaded_file$datapath
    } else if (file.exists(SAMPLE_DATA_PATH)) {
      SAMPLE_DATA_PATH
    } else {
      NULL
    }
  })
  
  output$sheet_ui <- renderUI({
    path <- current_excel_path()
    if (is.null(path)) return(helpText("Please upload an Excel file to start the analysis."))
    sheets <- readxl::excel_sheets(path)
    selectInput("sheet_name", "Worksheet", choices = sheets, selected = sheets[1])
  })
  
  data_raw <- reactive({
    path <- current_excel_path()
    req(path)
    sheets <- readxl::excel_sheets(path)
    sheet <- input$sheet_name
    if (is.null(sheet) || !(sheet %in% sheets)) sheet <- sheets[1]
    clean_dataframe(readxl::read_excel(path, sheet = sheet))
  })
  
  numeric_columns <- reactive({
    detect_numeric_columns(data_raw())
  })
  
  output$filter_ui <- renderUI({
    df <- data_raw()
    ui_list <- list()
    if (ID_COL %in% names(df)) {
      codes <- sorted_unique_values(df[[ID_COL]])
      ui_list <- c(ui_list, list(column(6, selectizeInput("filter_emitent", "Select Kode Emiten", choices = codes, selected = codes, multiple = TRUE))))
    }
    if (TIME_COL %in% names(df)) {
      years <- sorted_unique_values(df[[TIME_COL]])
      ui_list <- c(ui_list, list(column(6, selectizeInput("filter_year", "Select Year", choices = years, selected = years, multiple = TRUE))))
    }
    if (length(ui_list) == 0) return(helpText("Kode Emiten and Year columns were not found."))
    do.call(fluidRow, ui_list)
  })
  
  filtered_data <- reactive({
    df <- data_raw()
    if (ID_COL %in% names(df) && !is.null(input$filter_emitent) && length(input$filter_emitent) > 0) {
      df <- df[df[[ID_COL]] %in% input$filter_emitent, , drop = FALSE]
    }
    if (TIME_COL %in% names(df) && !is.null(input$filter_year) && length(input$filter_year) > 0) {
      df <- df[df[[TIME_COL]] %in% input$filter_year, , drop = FALSE]
    }
    df
  })
  
  output$metric_original_rows <- renderValueBox({
    valueBox(nrow(data_raw()), "Original rows", icon = icon("table"), color = "blue")
  })
  output$metric_filtered_rows <- renderValueBox({
    valueBox(nrow(filtered_data()), "Rows after filtering", icon = icon("filter"), color = "green")
  })
  output$metric_columns <- renderValueBox({
    valueBox(ncol(data_raw()), "Columns", icon = icon("columns"), color = "yellow")
  })
  output$metric_numeric <- renderValueBox({
    valueBox(length(numeric_columns()), "Detected numeric variables", icon = icon("calculator"), color = "purple")
  })
  
  output$data_preview <- renderDT({
    DT::datatable(make_display_safe(filtered_data()), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$financial_url_table <- renderDT({
    df <- filtered_data()
    if (!(FINANCIAL_URL_COL %in% names(df))) {
      return(DT::datatable(data.frame(Message = "Financial Statement URL column was not found.")))
    }
    url_cols <- intersect(c(ID_COL, "Nama Perusahan", TIME_COL, FINANCIAL_URL_COL), names(df))
    DT::datatable(make_display_safe(df[, url_cols, drop = FALSE]), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$desc_numeric_ui <- renderUI({
    nums <- numeric_columns()
    selectizeInput("desc_numeric_cols", "Select numeric variables", choices = nums, selected = default_numeric_columns(nums, n = 4), multiple = TRUE)
  })
  
  output$desc_group_ui <- renderUI({
    df <- data_raw()
    defaults <- intersect(c(TIME_COL, ID_COL), names(df))
    selectizeInput("desc_group_cols", "Split/group by", choices = c("None", names(df)), selected = defaults, multiple = TRUE)
  })
  
  desc_table_data <- reactive({
    req(input$desc_numeric_cols)
    compute_descriptive_statistics(filtered_data(), input$desc_numeric_cols, input$desc_digits)
  })
  
  grouped_desc_table_data <- reactive({
    req(input$desc_numeric_cols)
    groups <- input$desc_group_cols
    groups <- groups[groups != "None"]
    compute_grouped_descriptive_statistics(filtered_data(), input$desc_numeric_cols, groups, input$desc_digits)
  })
  
  output$desc_table <- renderDT({
    DT::datatable(make_display_safe(desc_table_data()), options = list(scrollX = TRUE, pageLength = 15))
  })
  
  output$grouped_desc_table <- renderDT({
    DT::datatable(make_display_safe(grouped_desc_table_data()), options = list(scrollX = TRUE, pageLength = 15))
  })
  
  output$corr_numeric_ui <- renderUI({
    nums <- numeric_columns()
    selectizeInput("corr_numeric_cols", "Select numeric variables", choices = nums, selected = default_numeric_columns(nums, n = 5), multiple = TRUE)
  })
  
  corr_results <- reactive({
    req(input$corr_numeric_cols)
    compute_correlation_results(filtered_data(), input$corr_numeric_cols, method = input$corr_method, digits = input$corr_digits)
  })
  
  corr_plot_object <- reactive({
    res <- corr_results()
    create_correlation_heatmap(
      corr_matrix = res$corr,
      title = input$corr_title,
      theme_name = input$corr_theme,
      palette_name = input$corr_palette,
      show_values = input$corr_show_values,
      value_digits = input$corr_digits,
      value_label_size = input$corr_value_label_size,
      legend_position = input$corr_legend_position
    )
  })
  
  output$corr_heatmap <- renderPlot({
    corr_plot_object()
  })
  
  output$corr_matrix_table <- renderDT({
    DT::datatable(make_display_safe(corr_results()$corr_table), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$corr_pvalue_table <- renderDT({
    DT::datatable(make_display_safe(corr_results()$pval_table), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$reg_dependent_ui <- renderUI({
    nums <- numeric_columns()
    preferred <- intersect(c("Return on Asset (ROA)", "Net Income", "Return on Equity (ROE)", "Earning per Share"), nums)
    selected <- if (length(preferred) > 0) preferred[1] else nums[1]
    selectInput("reg_dependent", "Dependent variable", choices = nums, selected = selected)
  })
  
  output$reg_independent_ui <- renderUI({
    nums <- numeric_columns()
    dep <- input$reg_dependent
    choices <- setdiff(nums, dep)
    preferred <- intersect(c("Earning per Share", "Return on Equity (ROE)", "Debt to Asset Ratio (DAR)", "Debt to Equity Ratio (DER)", "Total Assets", "Total Liabilities", "Total Equity"), choices)
    selected <- if (length(preferred) > 0) preferred[seq_len(min(3, length(preferred)))] else choices[seq_len(min(3, length(choices)))]
    selectizeInput("reg_independent", "Independent variables", choices = choices, selected = selected, multiple = TRUE)
  })
  
  regression_results <- reactive({
    req(input$reg_dependent, input$reg_independent)
    fit_ols_regression(filtered_data(), input$reg_dependent, input$reg_independent)
  })
  
  reg_tables <- reactive({
    res <- regression_results()
    alpha <- as.numeric(input$reg_alpha)
    digits <- input$reg_digits
    h <- heteroskedasticity_tests(res$model, res$reg_df, input$reg_independent, alpha, digits)
    mc <- multicollinearity_diagnostics(res$model, res$reg_df, input$reg_independent, digits)
    list(
      model_fit = model_fit_summary_table(res$model, input$reg_dependent, digits),
      coefficients = regression_coefficient_table(res$model, res$mapping, alpha, digits),
      normality = normality_tests(residuals(res$model), alpha, digits),
      vif = mc$vif,
      independent_corr = mc$corr,
      hetero = h$summary,
      glejser_coef = h$glejser_coef,
      autocorr = autocorrelation_tests(res$model, alpha, digits),
      outliers = outlier_influence_table(res$model, res$reg_df, digits),
      reg_data = res$reg_df
    )
  })
  
  output$reg_model_fit <- renderDT({
    DT::datatable(reg_tables()$model_fit, options = list(dom = "t", scrollX = TRUE))
  })
  
  output$reg_coefficients <- renderDT({
    DT::datatable(reg_tables()$coefficients, options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$normality_table <- renderDT({
    DT::datatable(reg_tables()$normality, options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$vif_table <- renderDT({
    DT::datatable(make_display_safe(reg_tables()$vif), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$independent_corr_table <- renderDT({
    DT::datatable(make_display_safe(reg_tables()$independent_corr), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$hetero_table <- renderDT({
    DT::datatable(make_display_safe(reg_tables()$hetero), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$glejser_coefficients <- renderDT({
    DT::datatable(make_display_safe(reg_tables()$glejser_coef), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$autocorr_table <- renderDT({
    DT::datatable(make_display_safe(reg_tables()$autocorr), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  outlier_data <- reactive({
    reg_tables()$outliers
  })
  
  output$metric_residual_outliers <- renderValueBox({
    od <- outlier_data()
    valueBox(sum(od[["Residual Outlier"]], na.rm = TRUE), "Residual outliers", icon = icon("exclamation-triangle"), color = "red")
  })
  
  output$metric_high_leverage <- renderValueBox({
    od <- outlier_data()
    valueBox(sum(od[["High Leverage"]], na.rm = TRUE), "High leverage", icon = icon("balance-scale"), color = "yellow")
  })
  
  output$metric_influential_cook <- renderValueBox({
    od <- outlier_data()
    valueBox(sum(od[["Influential by Cook"]], na.rm = TRUE), "Influential by Cook", icon = icon("bullseye"), color = "purple")
  })
  
  output$outlier_table <- renderDT({
    od <- outlier_data()
    flagged <- od[od[["Any Flag"]], , drop = FALSE]
    if (nrow(flagged) == 0) flagged <- data.frame(Message = "No flagged observations were detected using the selected diagnostic rules.")
    DT::datatable(make_display_safe(flagged), options = list(scrollX = TRUE, pageLength = 10))
  })
  
  output$reg_diagnostic_plot <- renderPlot({
    res <- regression_results()
    plot_regression_diagnostics(res$model, input$reg_theme, input$reg_show_grid)
  })
  
  observeEvent(input$generate_corr_png, {
    result <- export_ggplot_static_png(
      plot_function = function() corr_plot_object(),
      prefix = "statcal_online_panel_financial_correlation_heatmap",
      width = input$export_width,
      height = input$export_height,
      dpi = input$export_dpi,
      bg = safe_theme_bg(input$corr_theme)
    )
    corr_export_result(result)
  })
  
  observeEvent(input$generate_regression_png, {
    result <- export_base_static_png(
      plot_function = function() {
        res <- regression_results()
        plot_regression_diagnostics(res$model, input$reg_theme, input$reg_show_grid)
      },
      prefix = "statcal_online_panel_financial_regression_diagnostic",
      width = input$export_width,
      height = input$export_height,
      dpi = input$export_dpi,
      bg = safe_theme_bg(input$reg_theme)
    )
    regression_export_result(result)
  })
  
  build_export_metadata <- reactive({
    data.frame(
      Item = c("Application", "Export Time", "Rows After Filtering", "Selected Kode Emiten", "Selected Years", "Training Data URL"),
      Value = c(APP_TITLE, as.character(Sys.time()), as.character(nrow(filtered_data())), paste(input$filter_emitent, collapse = ", "), paste(input$filter_year, collapse = ", "), TRAINING_DATA_URL),
      stringsAsFactors = FALSE
    )
  })
  
  export_current_excel <- function(file) {
    wb <- openxlsx::createWorkbook()
    write_table_sheet(wb, "Export Info", build_export_metadata())
    write_table_sheet(wb, "Filtered Data", filtered_data())
    write_table_sheet(wb, "Descriptive", desc_table_data())
    write_table_sheet(wb, "Grouped Descriptive", grouped_desc_table_data())
    write_table_sheet(wb, "Correlation Matrix", corr_results()$corr_table)
    write_table_sheet(wb, "Correlation p-values", corr_results()$pval_table)
    rt <- reg_tables()
    write_table_sheet(wb, "Regression Model Fit", rt$model_fit)
    write_table_sheet(wb, "Regression Coefficients", rt$coefficients)
    write_table_sheet(wb, "Normality Tests", rt$normality)
    write_table_sheet(wb, "VIF Tolerance", rt$vif)
    write_table_sheet(wb, "Independent Correlation", rt$independent_corr)
    write_table_sheet(wb, "Heteroskedasticity", rt$hetero)
    write_table_sheet(wb, "Glejser Coefficients", rt$glejser_coef)
    write_table_sheet(wb, "Autocorrelation", rt$autocorr)
    write_table_sheet(wb, "Outlier Influence", rt$outliers)
    write_table_sheet(wb, "Regression Data", rt$reg_data)
    openxlsx::saveWorkbook(wb, file, overwrite = TRUE)
  }
  
  observeEvent(input$generate_excel, {
    result <- export_excel_static_file(
      export_function = function(path) export_current_excel(path),
      prefix = "statcal_online_panel_financial_tables"
    )
    excel_export_result(result)
  })
  
  output$download_excel_fallback <- downloadHandler(
    filename = function() paste0("statcal_online_panel_financial_tables_", format(Sys.time(), "%Y%m%d_%H%M%S"), ".xlsx"),
    contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    content = function(file) {
      export_current_excel(file)
    }
  )
}

shinyApp(ui = ui, server = server)
