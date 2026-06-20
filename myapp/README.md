# STATCAL ONLINE Panel Financial Descriptive, Correlation, and Regression Assumption Analyzer

This R Shiny application analyzes panel financial data from IDX companies.

## Features

- Upload Excel data or use the included sample dataset.
- Flexible filters for Kode Emiten and Year.
- Univariate descriptive statistics: minimum, maximum, mean, and standard deviation.
- Grouped descriptive statistics by Year, Kode Emiten, or other variables.
- Correlation matrix and p-values with publication-style heatmap.
- Multiple linear regression.
- Classical assumption tests:
  - Kolmogorov-Smirnov, Shapiro-Wilk, and Jarque-Bera normality tests.
  - VIF and tolerance for multicollinearity.
  - Glejser and Breusch-Pagan tests for heteroskedasticity.
  - Durbin-Watson and Runs Test for autocorrelation.
- Export correlation heatmap and regression diagnostic plots as PNG.
- Export all tables to Excel.

## Required packages

```r
install.packages(c(
  "shiny", "shinydashboard", "DT", "readxl", "dplyr", "ggplot2",
  "shinycssloaders", "lmtest", "car", "moments", "scales", "openxlsx"
))
```

## Run

```r
shiny::runApp(".")
```

## Training Data URL

https://drive.google.com/drive/folders/1eSO-VTzOEp_znJ3SQiFqORyWq6Gbp_-m?usp=sharing
