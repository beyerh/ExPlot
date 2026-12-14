"""Ready-to-paste methods text for the current graph, and the software versions to cite."""


def versions():
    """ExPlot, Python, the statistics packages, and the graphics packages."""
    from .provenance import package_version, versions as stats_versions
    out = stats_versions()
    for name in ("matplotlib", "seaborn"):
        if package_version(name):
            out[name] = package_version(name)
    return out


def citation():
    v = versions()
    libs = ", ".join(f"{k} {val}" for k, val in v.items() if k not in ("Python", "ExPlot"))
    return (f"Graphs and statistics were made with ExPlot {v['ExPlot']} (https://github.com/beyerh/ExPlot), "
            f"written in "
            f"Python {v.get('Python', '')} with {libs}.")


def _n_text(result):
    st = getattr(result, "stats", None)
    if st is None or not st.descriptives:
        return ""
    ns = sorted({int(d.n) for d in st.descriptives if getattr(d, "n", 0)})
    if not ns:
        return ""
    return f" (n = {ns[0]})" if len(ns) == 1 else f" (n = {ns[0]}–{ns[-1]} per group)"


def methods(spec, result):
    from .core.stats import ci_label
    """A paragraph describing how this graph and its statistics were made."""
    if result is None:
        return citation()
    s = []
    err = {"SD": "standard deviation (SD)", "SEM": "standard error of the mean (SEM)",
           "95% CI": "95% confidence interval of the mean", "Range": "range (minimum to maximum)",
           "IQR": "interquartile range"}.get(spec.error)
    centre = "median" if spec.center == "Median" else "mean"
    kind = spec.kind
    if kind in ("Bar", "Scatter dot") and err:
        s.append(f"Data are shown as {centre} ± {err}{_n_text(result)}"
                 + (", with individual values as points." if spec.show_points or kind == "Scatter dot" else "."))
    elif kind == "Box":
        s.append("Box plots show the median and interquartile range; whiskers extend to 1.5 × the interquartile "
                 "range" + (", with individual values as points." if spec.show_points else "."))
    elif kind == "Violin":
        s.append("Violin plots show the distribution of the values (kernel density)"
                 + (" with individual values as points." if spec.show_points else "."))
    elif kind in ("XY", "XY two Y axes") and err and spec.xy_display != "All points":
        s.append(f"Points show the {centre} ± {err}.")
    if spec.replicate and kind in ("Bar", "Box", "Violin", "Scatter dot"):
        s.append(f"Biological replicates ('{spec.replicate}') are shown separately and statistics were "
                 "calculated on replicate means (SuperPlot; Lord et al. 2020).")
    stres = getattr(result, "stats", None)
    if stres is not None and not stres.error:
        tests = list(dict.fromkeys(o.test for o in stres.omnibus if o.test))
        comps = list(dict.fromkeys(c.test for c in stres.comparisons if c.test))
        adj = [a for a in dict.fromkeys(c.adjustment for c in stres.comparisons if c.adjustment not in ("", "none"))
               if not any(str(a).split()[0] in str(t) for t in comps)]     # not already in the test's name
        if stres.log_scale:
            s.append("Values were log-transformed before testing; effects are reported as ratios of geometric "
                     f"means with {ci_label(stres.alpha)}s.")
        if tests:
            s.append(f"Groups were compared with {_join(tests)}"
                     + (f", followed by {_join(comps)}" if comps else "") + ".")
        elif comps:
            s.append(f"Groups were compared with {_join(comps)}.")
        if adj:
            s.append(f"P values were adjusted for multiple comparisons ({_join(adj)}).")
        s.append(f"P < {stres.alpha:g} was considered significant"
                 + (f" ({stres.settings.get('alternative', 'two-sided')})" if stres.settings.get(
                     "alternative", "two-sided") != "two-sided" else "") + ".")
    fit = getattr(result, "fit_report", None)
    if fit is not None and not fit.error:
        s.append(f"Curves were fitted by non-linear least squares (model: {fit.model_name}); "
                 "confidence bands use the delta method with a t multiplier.")
        if fit.shared:
            s.append(f"Shared parameters ({', '.join(fit.shared)}) were compared with an extra sum-of-squares "
                     "F test.")
    a = (getattr(result, "analysis", "") or "").splitlines()
    first = a[0] if a else ""
    if kind == "Contingency":
        s.append("Proportions were compared with " + (
            "Fisher's exact test" if "Fisher" in "\n".join(a) else "the chi-square test") + ".")
    elif kind == "Survival":
        s.append("Survival was estimated with the Kaplan–Meier method and curves were compared with the "
                 + ("Gehan-Breslow-Wilcoxon test" if "Gehan" in spec.surv_test else "log-rank (Mantel-Cox) test")
                 + "; hazard ratios from a Cox proportional-hazards model (Efron ties).")
    elif kind == "Estimation":
        if spec.est_effect == "Mean difference":
            s.append(f"Mean differences vs the first group are shown with {spec.est_level:g}% confidence "
                     "intervals from the t distribution (" + ("paired t" if spec.est_paired else "Welch") +
                     ") and P values from the matching t-test (estimation plot, Ho et al. 2019).")
        elif spec.est_effect == "Hedges' g" and not spec.est_paired:
            s.append(f"Hedges' g vs the first group is shown with {spec.est_level:g}% confidence intervals from "
                     "the noncentral t distribution and P values from Student's t-test (estimation plot, Ho et al. "
                     "2019).")
        else:
            s.append(f"Effect sizes ({spec.est_effect.lower()} vs the first group) are shown with "
                     f"{spec.est_level:g}% bias-corrected and accelerated bootstrap confidence intervals "
                     f"({spec.est_resamples} resamples); P values from a permutation test (Ho et al. 2019).")
    elif kind == "Histogram" and first:
        s.append("Normality was assessed with the Shapiro-Wilk test.")
    if stres is not None and not stres.error:
        from .provenance import methods_sentence
        how = methods_sentence(stres)
        if how:
            s.append(how)
    s.append(citation())
    return " ".join(s)


def _join(items):
    items = [str(i) for i in items]
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " and " + items[-1]
