# One family per category after a two-way ANOVA (and two-way RM): R values for test_reference_r.py. Run here: Rscript r_family.R > r_family.json
.libPaths(c(path.expand("~/Library/R/explot-check"), .libPaths())); suppressMessages({library(emmeans); library(afex); library(jsonlite)})
afex_options(include_aov = TRUE); out <- list()
for (id in sprintf("tw%02d", 0:6)) { d <- read.csv(file.path("data", paste0(id, ".csv"))); d$cat <- factor(d$cat); d$grp <- factor(d$grp)
  fit <- lm(v ~ cat * grp, d, contrasts = list(cat = contr.sum, grp = contr.sum))
  for (adj in c("tukey", "dunnettx")) { e <- emmeans(fit, ~ grp | cat)
    pr <- if (adj == "tukey") pairs(e, reverse = TRUE, adjust = "tukey") else contrast(e, "trt.vs.ctrl", ref = 1, adjust = "mvt")
    if (adj == "tukey") out[[paste0(id, ".tukey")]] <- summary(pr)$p.value
    else { set.seed(1); out[[paste0(id, ".dunnett")]] <- summary(pr)$p.value } } }
for (id in sprintf("sp%02d", 0:4)) { d <- read.csv(file.path("data", paste0(id, ".csv")))
  a <- aov_ez("subj", "v", d, between = "grp", within = "time")
  out[[paste0(id, ".sidak")]] <- summary(pairs(emmeans(a, ~ grp | time, model = "multivariate"), reverse = TRUE, adjust = "sidak"))$p.value }
cat(toJSON(out, digits = NA))
