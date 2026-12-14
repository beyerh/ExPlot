# R side of the ExPlot comparison (see explot_side.py). Packages: jsonlite PMCMRplus car afex emmeans multcomp
# outliers survival coin mvtnorm. Run in this folder: Rscript r_side.R
.libPaths(c(path.expand("~/Library/R/explot-check"), .libPaths()))
suppressPackageStartupMessages({
  library(jsonlite); library(PMCMRplus); library(car); library(afex); library(emmeans)
  library(multcomp); library(outliers); library(survival); library(coin)
})
afex_options(include_aov = TRUE)
D <- function(n) read.csv(file.path("data", paste0(n, ".csv")))
out <- list()
put <- function(k, v) out[[k]] <<- unname(as.numeric(v))
pairsP <- function(pm) {   # PMCMRplus lower-triangular matrix -> A-B, A-C, A-D, B-C, B-D, C-D
  g <- c(colnames(pm), tail(rownames(pm), 1)); r <- c()
  for (i in 1:(length(g) - 1)) for (j in (i + 1):length(g)) r <- c(r, pm[g[j], g[i]])
  r
}

# two groups
two <- D("two"); A <- two$v[two$g == "A"]; B <- two$v[two$g == "B"]
t <- t.test(A, B, var.equal = TRUE); put("student.p", t$p.value); put("student.ci", t$conf.int)
t <- t.test(A, B); put("welch.p", t$p.value); put("welch.ci", t$conf.int)
w <- wilcox.test(A, B, conf.int = TRUE, exact = TRUE); put("mwu.p", w$p.value)
put("mwu.hl", c(w$estimate, w$conf.int))
pr <- D("paired"); pr <- pr[order(pr$s), ]; PA <- pr$v[pr$g == "A"]; PB <- pr$v[pr$g == "B"]
t <- t.test(PA, PB, paired = TRUE); put("paired.p", t$p.value); put("paired.est", c(t$estimate, t$conf.int))
t <- t.test(log(PA), log(PB), paired = TRUE); put("ratio.p", t$p.value)
put("ratio.est", exp(c(t$estimate, t$conf.int)))
w <- wilcox.test(PA, PB, paired = TRUE, conf.int = TRUE, exact = TRUE); put("wsr.p", w$p.value)
put("wsr.est", c(w$estimate, w$conf.int))
one <- D("one")$v
t <- t.test(one, mu = 100); put("one_t.p", t$p.value); put("one_t.ci", t$conf.int - 100)
t <- t.test(log(one / 100)); put("one_ratio.p", t$p.value); put("one_ratio.ci", exp(t$conf.int))
put("one_w.p", wilcox.test(one, mu = 100, exact = TRUE)$p.value)

# k groups
k4 <- D("k4"); k4$g <- factor(k4$g)
o <- oneway.test(v ~ g, k4, var.equal = TRUE); put("anova.p", o$p.value); put("anova.stat", o$statistic)
o <- oneway.test(v ~ g, k4); put("welch_anova.p", o$p.value); put("welch_anova.stat", o$statistic)
o <- kruskal.test(v ~ g, k4); put("kw.p", o$p.value); put("kw.stat", o$statistic)
fit <- aov(v ~ g, k4); tk <- TukeyHSD(fit)$g
put("tukey.p", tk[, "p adj"]); put("tukey.ci", c(-tk[, "upr"], -tk[, "lwr"]))
put("gh.p", pairsP(gamesHowellTest(v ~ g, k4)$p.value))
put("t2.p", pairsP(tamhaneT2Test(v ~ g, k4, welch = TRUE)$p.value))
put("t3.p", pairsP(dunnettT3Test(v ~ g, k4)$p.value))
put("scheffe.p", pairsP(scheffeTest(v ~ g, k4)$p.value))
put("dunn.p", pairsP(kwAllPairsDunnTest(v ~ g, k4, p.adjust.method = "bonferroni")$p.value))
put("conover.p", pairsP(kwAllPairsConoverTest(v ~ g, k4, p.adjust.method = "holm")$p.value))
put("nemenyi.p", pairsP(kwAllPairsNemenyiTest(v ~ g, k4, dist = "Tukey")$p.value))
set.seed(1)
gl <- summary(glht(fit, linfct = mcp(g = "Dunnett")), test = adjusted("single-step"))
put("dunnett.p", gl$test$pvalues)
put("dunn_ctl.p", kwManyOneDunnTest(v ~ g, k4, p.adjust.method = "bonferroni")$p.value[, 1])
em <- pairs(emmeans(fit, "g"), adjust = "none"); ems <- summary(em)
put("sidak_sel.p_raw", ems$p.value[ems$contrast %in% c("A - B", "C - D")])

# repeated measures
rm <- D("rm"); rm$g <- factor(rm$g); rm$s <- factor(rm$s)
a <- aov_ez("s", "v", rm, within = "g")
gg <- anova(a, correction = "GG"); nn <- anova(a, correction = "none")
put("rm.F", gg$F); put("rm.p_gg", gg$`Pr(>F)`); put("rm.p", nn$`Pr(>F)`)
put("rm.eps", summary(a)$pval.adjustments[, "GG eps"])
rmw <- reshape(rm, idvar = "s", timevar = "g", direction = "wide")
pp <- c(); g <- c("A", "B", "C", "D")
for (i in 1:3) for (j in (i + 1):4) pp <- c(pp, t.test(rmw[[paste0("v.", g[i])]], rmw[[paste0("v.", g[j])]], paired = TRUE)$p.value)
put("rm_paired.p_raw", pp)
put("friedman.p", friedman.test(v ~ g | s, rm)$p.value)
put("friedman_conover.p", pairsP(frdAllPairsConoverTest(rm$v, rm$g, rm$s, p.adjust.method = "holm")$p.value))
put("friedman_nemenyi.p", pairsP(frdAllPairsNemenyiTest(rm$v, rm$g, rm$s)$p.value))

# two-way
tw <- D("tw"); tw$cat <- factor(tw$cat); tw$grp <- factor(tw$grp, levels = c("C", "T1", "T2"))
options(contrasts = c("contr.sum", "contr.poly"))
lm2 <- lm(v ~ cat * grp, tw); an <- Anova(lm2, type = 3)
put("tw.F", an[c("cat:grp", "cat", "grp"), "F value"]); put("tw.p", an[c("cat:grp", "cat", "grp"), "Pr(>F)"])
e <- emmeans(lm2, ~ grp | cat)
put("tw_tukey.p_within", summary(pairs(e, adjust = "tukey"))$p.value)
put("tw_dunnett.p_within", summary(contrast(e, "trt.vs.ctrl", ref = 1, adjust = "mvt"))$p.value)
tw2 <- droplevels(tw[tw$grp != "T2", ]); lm3 <- lm(v ~ cat * grp, tw2)
put("tw2_sidak.p_raw", summary(pairs(emmeans(lm3, ~ grp | cat), adjust = "none"))$p.value)

# two-way repeated measures (split plot)
tr <- D("twrm"); tr$geno <- factor(tr$geno, levels = c("WT", "KO")); tr$week <- factor(tr$week)
a2 <- aov_ez("mouse", "v", tr, between = "geno", within = "week")
g2 <- anova(a2, correction = "GG")
out[["twrm.afex"]] <- list(terms = rownames(g2), F = g2$F, df1 = g2$`num Df`, df2 = g2$`den Df`, p = g2$`Pr(>F)`)
em2 <- summary(pairs(emmeans(a2, ~ geno | week, model = "multivariate"), adjust = "none"))
put("twrm_sidak.p_raw", em2$p.value); put("twrm_sidak.df", em2$df)

# Holm-Šídák
pv <- c(0.01, 0.04, 0.03, 0.2, 0.005); m <- length(pv); o <- order(pv); adj <- numeric(m); run <- 0
for (r in seq_along(o)) { run <- max(run, 1 - (1 - pv[o[r]])^(m - r + 1)); adj[o[r]] <- min(run, 1) }
put("holm_sidak", adj)

# Grubbs
gr <- grubbs.test(D("grubbs")$v, type = 10, two.sided = TRUE); put("grubbs", c(gr$statistic[1], gr$p.value))

# contingency
put("fisher.p", fisher.test(matrix(c(12, 3, 5, 14), 2))$p.value)
put("chi2.p", chisq.test(matrix(c(20, 10, 15, 15, 18, 15, 10, 22, 15), 3), correct = FALSE)$p.value)

# survival
sv <- D("surv")
sd <- survdiff(Surv(t, e) ~ g, sv); put("logrank", c(sd$chisq, pchisq(sd$chisq, 1, lower.tail = FALSE)))
gb <- logrank_test(Surv(t, e) ~ factor(g), sv, type = "Gehan-Breslow")
put("gehan", c(statistic(gb)^2, pvalue(gb)))
km <- survfit(Surv(t, e) ~ 1, sv[sv$g == "A", ], conf.type = "log-log"); ev <- km$n.event > 0
put("km.surv", km$surv[ev]); put("km.lo", km$lower[ev]); put("km.hi", km$upper[ev])
cx <- coxph(Surv(t, e) ~ as.numeric(g == "B"), sv)          # B vs A; Efron ties
put("hr", exp(c(coef(cx), confint(cx))))

# correlation
cd <- D("cor"); put("pearson.p", cor.test(cd$x, cd$y)$p.value)
put("spearman.p", cor.test(cd$x, cd$y, method = "spearman")$p.value)

# 4PL
fd <- D("fit"); st <- c(2, 1.1, 6e-7, 100)        # starting values near the simulated curve (bottom A, top D)
nl <- nls(y ~ D + (A - D) / (1 + (x / C)^B), fd, start = list(A = st[1], B = st[2], C = st[3], D = st[4]),
          control = nls.control(maxiter = 500))
s <- summary(nl)$coefficients; put("fit.est", s[, 1]); put("fit.se", s[, 2]); put("fit.ss", sum(resid(nl)^2))

# many t-tests
mt <- D("multi"); p <- apply(mt, 1, function(r) t.test(r[4:6], r[1:3])$p.value)
put("multi.p", p); put("multi.bh", p.adjust(p, "BH"))
m <- length(p); o <- order(p); adj <- numeric(m); run <- 0
for (r in seq_along(o)) { run <- max(run, 1 - (1 - p[o[r]])^(m - r + 1)); adj[o[r]] <- min(run, 1) }
put("multi.hs", adj)
q <- 0.05; q1 <- q / (1 + q); r1 <- sum(p.adjust(p, "BH") <= q1)        # two-stage BKY (2006): rejections
m0 <- m - r1; rej <- if (r1 == 0) rep(FALSE, m) else if (r1 == m) rep(TRUE, m) else p.adjust(p, "BH") <= q1 * m / m0
put("multi.bky_reject", as.numeric(rej))

# exact extras: one-way Dunnett at high precision, T3 and Games-Howell intervals, T3 vs control, Šídák pairs
library(mvtnorm)
smm <- function(c, m, df) integrate(function(s) sapply(s, function(u) (2*pnorm(c*u)-1)^m * dchisq(u^2*df, df) * 2*u*df), 0, Inf, rel.tol=1e-12)$value
G <- c("A","B","C","D"); V <- function(x) k4$v[k4$g == x]
welch <- function(a, b) { va <- var(a)/length(a); vb <- var(b)/length(b)
  list(d = mean(a) - mean(b), se = sqrt(va + vb), df = (va + vb)^2/(va^2/(length(a)-1) + vb^2/(length(b)-1))) }
t3ci <- c(); ghci <- c(); lo3 <- c(); lo_gh <- c()
for (i in 1:3) for (j in (i+1):4) { w <- welch(V(G[i]), V(G[j]))
  c3 <- uniroot(function(c) smm(c, 6, w$df) - 0.95, c(1, 50), tol = 1e-10)$root
  cg <- qtukey(0.95, 4, w$df) / sqrt(2)
  lo3 <- c(lo3, w$d - c3 * w$se); t3ci <- c(t3ci, w$d + c3 * w$se)
  lo_gh <- c(lo_gh, w$d - cg * w$se); ghci <- c(ghci, w$d + cg * w$se) }
put("t3.ci", c(lo3, t3ci))
e3 <- c(); for (i in 1:3) for (j in (i+1):4) { w <- welch(V(G[i]), V(G[j])); e3 <- c(e3, 1 - smm(abs(w$d / w$se), 6, w$df)) }
put("t3_exact.p", e3)       # PMCMRplus rounds the df and integrates by simulation: this is the exact value; put("gh.ci", c(lo_gh, ghci))
tc <- c(); for (j in 2:4) { w <- welch(V("A"), V(G[j])); tc <- c(tc, 1 - smm(abs(w$d / w$se), 3, w$df)) }
put("t3_ctl.p", tc)
pr2 <- ems$p.value[ems$contrast %in% c("A - B", "C - D")]; put("sidak_sel.p", 1 - (1 - pr2)^2)
ns <- table(k4$g); mse <- sum(resid(fit)^2) / fit$df.residual; dfe <- fit$df.residual
lam <- sqrt(ns[2:4] / (ns[2:4] + ns[1])); Rm <- outer(lam, lam); diag(Rm) <- 1
dp <- c(); for (j in 2:4) { t <- abs(mean(V("A")) - mean(V(G[j]))) / sqrt(mse * (1/ns[j] + 1/ns[1]))
  set.seed(1); dp <- c(dp, 1 - pmvt(lower = rep(-t, 3), upper = rep(t, 3), corr = Rm, df = dfe,
                                    algorithm = GenzBretz(maxpts = 2e6, abseps = 1e-9))[1]) }
put("dunnett.p", dp)

write(toJSON(out, digits = NA, auto_unbox = FALSE), "r_results.json")
cat(length(out), "results\n")
