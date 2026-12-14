# Round 2 of the comparison with R (tests/test_reference_r.py): 73 data sets in many designs, made by
# explot_side.py (seed 7777). Run in this folder: Rscript r_side.R  (about 10 minutes: high-precision
# multivariate t integrals). Packages: jsonlite PMCMRplus car afex emmeans outliers survival mvtnorm.
.libPaths(c(path.expand("~/Library/R/explot-check"), .libPaths()))
suppressPackageStartupMessages({
  library(jsonlite); library(PMCMRplus); library(car); library(afex); library(emmeans)
  library(outliers); library(survival); library(mvtnorm)
})
options(contrasts = c("contr.sum", "contr.poly"))
emm_options(msg.interaction = FALSE)
afex_options(include_aov = TRUE)
M <- fromJSON("manifest.json", simplifyVector = FALSE)
out <- list()
put <- function(k, v) out[[k]] <<- unname(as.numeric(v))
smm <- function(c, m, df) integrate(function(s) sapply(s, function(u) (2*pnorm(c*u)-1)^m * dchisq(u^2*df, df) * 2*u*df),
                                    0, Inf, rel.tol = 1e-12)$value
pairsP <- function(pm) { g <- c(colnames(pm), tail(rownames(pm), 1)); r <- c()
  for (i in 1:(length(g) - 1)) for (j in (i + 1):length(g)) r <- c(r, pm[g[j], g[i]]); r }
welch <- function(a, b) { va <- var(a)/length(a); vb <- var(b)/length(b)
  list(d = mean(a) - mean(b), se = sqrt(va + vb), df = (va + vb)^2/(va^2/(length(a)-1) + vb^2/(length(b)-1))) }
hs <- function(p) { m <- length(p); o <- order(p); adj <- numeric(m); run <- 0
  for (r in seq_along(o)) { run <- max(run, 1 - (1 - p[o[r]])^(m - r + 1)); adj[o[r]] <- min(run, 1) }; adj }
dunnett_exact <- function(tvals, lam, df) { R <- outer(lam, lam); diag(R) <- 1
  sapply(abs(tvals), function(t) { set.seed(1); 1 - pmvt(lower = rep(-t, length(lam)), upper = rep(t, length(lam)),
         corr = R, df = df, algorithm = GenzBretz(maxpts = 2e6, abseps = 1e-9))[1] }) }

gehan <- function(t, e, g) {     # Gehan-Breslow-Wilcoxon: log-rank weighted by the number at risk
  g <- factor(g); K <- nlevels(g); Z <- numeric(K); V <- matrix(0, K, K)
  for (tt in sort(unique(t[e == 1]))) { atrisk <- t >= tt; n <- sum(atrisk); d <- sum(t == tt & e == 1); if (n < 2) next
    nk <- tapply(atrisk, g, sum); dk <- tapply(t == tt & e == 1, g, sum)
    Z <- Z + n * (dk - d * nk / n); V <- V + n^2 * d * (n - d) / (n - 1) * (diag(nk / n) - outer(nk / n, nk / n)) }
  Z <- Z[-K]; V <- V[-K, -K, drop = FALSE]; chi <- as.numeric(t(Z) %*% solve(V) %*% Z)
  c(chi, pchisq(chi, K - 1, lower.tail = FALSE)) }

for (m in M) {
  id <- m$id; d <- read.csv(file.path("data", paste0(id, ".csv")))
  P <- function(k, v) put(paste0(id, ".", k), v)
  if (m$kind == "oneway") {
    d$g <- factor(d$g); G <- levels(d$g); k <- length(G); V <- function(x) d$v[d$g == x]
    if (k == 2) {
      for (alt in c("two.sided", "greater")) { s <- if (alt == "two.sided") "" else "_greater"
        t <- t.test(V("G1"), V("G2"), var.equal = TRUE, alternative = alt); P(paste0("student", s, ".p"), t$p.value)
        if (s == "") P("student.est", c(-diff(t$estimate), t$conf.int))
        t <- t.test(V("G1"), V("G2"), alternative = alt); P(paste0("welch", s, ".p"), t$p.value)
        if (s == "") P("welch.est", c(-diff(t$estimate), t$conf.int))
        w <- suppressWarnings(wilcox.test(V("G1"), V("G2"), conf.int = TRUE, alternative = alt)); P(paste0("mwu", s, ".p"), w$p.value)
        if (s == "") P("mwu.est", c(w$estimate, w$conf.int)) }
      next
    }
    P("anova", unlist(oneway.test(v ~ g, d, var.equal = TRUE)[c("statistic", "p.value")]))
    P("welch_anova", unlist(oneway.test(v ~ g, d)[c("statistic", "p.value")]))
    P("kw", unlist(kruskal.test(v ~ g, d)[c("statistic", "p.value")]))
    fit <- aov(v ~ g, d); tk <- TukeyHSD(fit)$g
    P("tukey.p", tk[, "p adj"]); P("tukey.ci", c(-tk[, "upr"], -tk[, "lwr"]))
    P("gh.p", pairsP(gamesHowellTest(v ~ g, d)$p.value))
    P("t2.p", pairsP(tamhaneT2Test(v ~ g, d, welch = TRUE)$p.value))
    P("scheffe.p", pairsP(scheffeTest(v ~ g, d)$p.value))
    P("dunn.p", pairsP(kwAllPairsDunnTest(v ~ g, d, p.adjust.method = "bonferroni")$p.value))
    P("conover.p", pairsP(kwAllPairsConoverTest(v ~ g, d, p.adjust.method = "holm")$p.value))
    P("nemenyi.p", pairsP(kwAllPairsNemenyiTest(v ~ g, d, dist = "Tukey")$p.value))
    mp <- k * (k - 1) / 2; t3p <- c(); lo <- list(gh = c(), t3 = c(), t2 = c()); hi <- lo
    for (i in 1:(k - 1)) for (j in (i + 1):k) { w <- welch(V(G[i]), V(G[j]))
      t3p <- c(t3p, 1 - smm(abs(w$d / w$se), mp, w$df))
      cr <- list(gh = qtukey(0.95, k, w$df) / sqrt(2), t3 = uniroot(function(c) smm(c, mp, w$df) - 0.95, c(0.5, 60), tol = 1e-10)$root,
                 t2 = qt(1 - (1 - 0.95^(1 / mp)) / 2, w$df))
      for (nm in names(cr)) { lo[[nm]] <- c(lo[[nm]], w$d - cr[[nm]] * w$se); hi[[nm]] <- c(hi[[nm]], w$d + cr[[nm]] * w$se) } }
    P("t3.p", t3p); for (nm in names(lo)) P(paste0(nm, ".ci"), c(lo[[nm]], hi[[nm]]))
    ns <- table(d$g); mse <- sum(resid(fit)^2) / fit$df.residual; dfe <- fit$df.residual; mu <- tapply(d$v, d$g, mean)
    lam <- sqrt(ns[-1] / (ns[-1] + ns[1])); se <- sqrt(mse * (1 / ns[-1] + 1 / ns[1])); dd <- mu[1] - mu[-1]
    P("dunnett.p", dunnett_exact(dd / se, lam, dfe))
    R <- outer(lam, lam); diag(R) <- 1; set.seed(1)
    cq <- qmvt(0.95, tail = "both.tails", corr = R, df = dfe, algorithm = GenzBretz(maxpts = 2e6, abseps = 1e-7))$quantile
    P("dunnett.ci", c(dd - cq * se, dd + cq * se))
    P("dunn_ctl.p", kwManyOneDunnTest(v ~ g, d, p.adjust.method = "bonferroni")$p.value[, 1])
    P("t3_ctl.p", sapply(G[-1], function(g) { w <- welch(V("G1"), V(g)); 1 - smm(abs(w$d / w$se), k - 1, w$df) }))
  } else if (m$kind == "paired") {
    d$g <- factor(d$g); d$s <- factor(d$s); G <- levels(d$g); k <- length(G)
    wide <- reshape(d, idvar = "s", timevar = "g", direction = "wide"); W <- function(x) wide[[paste0("v.", x)]]
    if (k == 2) {
      t <- t.test(W("G1"), W("G2"), paired = TRUE); P("paired.p", t$p.value); P("paired.est", c(t$estimate, t$conf.int))
      t <- t.test(log(W("G1")), log(W("G2")), paired = TRUE); P("ratio.p", t$p.value); P("ratio.est", exp(c(t$estimate, t$conf.int)))
      w <- suppressWarnings(wilcox.test(W("G1"), W("G2"), paired = TRUE, conf.int = TRUE))
      P("wsr.p", w$p.value); P("wsr.est", c(w$estimate, w$conf.int))
      next
    }
    a <- suppressMessages(aov_ez("s", "v", d, within = "g"))
    gg <- anova(a, correction = "GG"); nn <- anova(a, correction = "none")
    P("rm", c(gg$F, summary(a)$pval.adjustments[, "GG eps"], gg$`Pr(>F)`, nn$`Pr(>F)`))
    pr <- c(); for (i in 1:(k - 1)) for (j in (i + 1):k) pr <- c(pr, t.test(W(G[i]), W(G[j]), paired = TRUE)$p.value)
    P("rm_pairs.p_raw", pr); P("rm_pairs.p", 1 - (1 - pr)^length(pr))
    f <- friedman.test(v ~ g | s, d); P("friedman", c(f$statistic, f$p.value))
    P("fr_conover.p", pairsP(frdAllPairsConoverTest(d$v, d$g, d$s, p.adjust.method = "holm")$p.value))
    P("fr_nemenyi.p", pairsP(frdAllPairsNemenyiTest(d$v, d$g, d$s)$p.value))
  } else if (m$kind == "twoway") {
    d$cat <- factor(d$cat); d$grp <- factor(d$grp); b <- nlevels(d$grp)
    fit <- lm(v ~ cat * grp, d); an <- Anova(fit, type = 3)
    P("anova", c(t(an[c("cat:grp", "cat", "grp"), c("F value", "Pr(>F)")])))
    e <- emmeans(fit, ~ grp | cat)
    if (b == 2) P("sidak.p_raw", summary(pairs(e, adjust = "none"))$p.value)
    else {
      P("tukey.p_within", summary(pairs(e, adjust = "tukey"))$p.value)
      ns <- table(d$cat, d$grp); mse <- sigma(fit)^2; dfe <- df.residual(fit); dp <- c()
      for (c in levels(d$cat)) { n <- ns[c, ]; mu <- tapply(d$v[d$cat == c], d$grp[d$cat == c], mean)
        lam <- sqrt(n[-1] / (n[-1] + n[1])); dp <- c(dp, dunnett_exact((mu[1] - mu[-1]) / sqrt(mse * (1 / n[-1] + 1 / n[1])), lam, dfe)) }
      P("dunnett.p_within", dp)
    }
    if (b == 2) { pr <- sapply(levels(d$cat), function(c) t.test(v ~ grp, d[d$cat == c, ])$p.value)
      P("sep_holm.p_raw", pr); P("sep_holm.p", hs(pr)) }
  } else if (m$kind == "split") {
    d$grp <- factor(d$grp); d$time <- factor(d$time)
    a <- suppressMessages(aov_ez("subj", "v", d, between = "grp", within = "time"))
    g <- anova(a, correction = "GG")
    P("anova", c(t(as.matrix(g[c("grp", "time", "grp:time"), c("F", "num Df", "den Df", "Pr(>F)")]))))
    P("sidak.p_raw", summary(pairs(emmeans(a, ~ grp | time, model = "multivariate"), adjust = "none"))$p.value)
  } else if (m$kind == "onesample") {
    v <- d$v; mu <- m$mu
    if (grepl("Ratio", m$test)) { t <- t.test(log(v / mu)); P("p", t$p.value); P("ci", exp(t$conf.int)) }
    else if (grepl("Wilcoxon", m$test)) P("p", suppressWarnings(wilcox.test(v, mu = mu))$p.value)
    else { t <- t.test(v, mu = mu); P("p", t$p.value); P("ci", t$conf.int - mu) }
  } else if (m$kind == "table") {
    t <- as.matrix(d); dimnames(t) <- NULL
    if (all(dim(t) == 2)) P("p", fisher.test(t)$p.value)
    else { ex <- suppressWarnings(chisq.test(t, correct = FALSE))$expected
      if (mean(ex < 5) > 0.2 || any(ex < 1)) { set.seed(1); P("p", chisq.test(t, simulate.p.value = TRUE, B = 2e5)$p.value) }
      else P("p", chisq.test(t, correct = FALSE)$p.value) }
  } else if (m$kind == "survival") {
    s <- survdiff(Surv(t, e) ~ g, d); P("logrank", c(s$chisq, pchisq(s$chisq, length(s$n) - 1, lower.tail = FALSE)))
    P("gehan", gehan(d$t, d$e, d$g))
    km <- survfit(Surv(t, e) ~ 1, d[d$g == "G1", ], conf.type = "log-log"); ev <- km$n.event > 0
    P("km", c(km$surv[ev], km$lower[ev], km$upper[ev]))
    if (m$k == 2) { cx <- coxph(Surv(t, e) ~ as.numeric(g == "G2"), d)          # G2 vs G1, Efron ties
      P("hr", exp(c(coef(cx), confint(cx)))) }
  } else if (m$kind == "cor") {
    p <- cor.test(d$x, d$y); P("pearson", c(p$estimate, p$p.value))
    s <- cor.test(d$x, d$y, method = "spearman", exact = FALSE); P("spearman", c(s$estimate, s$p.value))
  } else if (m$kind == "grubbs") {
    g <- grubbs.test(d$v, type = 10, two.sided = TRUE); P("grubbs", c(g$statistic[1], g$p.value))
  } else if (m$kind == "fit") {
    st <- list(fi00 = c(0, 1, 3e-7, 100), fi01 = c(100, 1.6, 1e-6, 5), fi02 = c(10, 0.7, 5e-8, 60))[[id]]  # simulated
    nl <- nls(y ~ D + (A - D) / (1 + (x / C)^B), d, start = list(A = st[1], B = st[2], C = st[3], D = st[4]),
              control = nls.control(maxiter = 1000))
    s <- summary(nl)$coefficients; P("est", s[, 1]); P("se", s[, 2]); P("ss", sum(resid(nl)^2))
  } else if (m$kind == "multi") {
    n <- m$n; p <- apply(d, 1, function(r) t.test(r[(n + 1):(2 * n)], r[1:n])$p.value)
    P("p", p); P("bh", p.adjust(p, "BH")); P("hs", hs(p))
    q <- 0.05; q1 <- q / (1 + q); bh <- p.adjust(p, "BH"); r1 <- sum(bh <= q1); mm <- length(p)
    P("bky_reject", if (r1 == 0) rep(0, mm) else if (r1 == mm) rep(1, mm) else as.numeric(bh <= q1 * mm / (mm - r1)))
  }
}
write(toJSON(out, digits = NA), "r_results.json")
cat(length(out), "results\n")
