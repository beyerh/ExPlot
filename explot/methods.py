"""Ready-to-paste methods text for the current graph, and the software versions to cite."""
import re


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
    """A paragraph describing how this graph and its statistics were made."""
    if result is None:
        return citation()
    return " ".join(_shown(spec, result) + _statistics(spec, result) + [citation()])


ERRORS = {"SD": "standard deviation (SD)", "SEM": "standard error of the mean (SEM)",
          "95% CI": "95% confidence interval of the mean", "Range": "range (minimum to maximum)",
          "IQR": "interquartile range"}


def _shown(spec, result, n=True):
    """Sentences on what the graph shows (``n``: with the number of values)."""
    s = []
    err = {"SD": "standard deviation (SD)", "SEM": "standard error of the mean (SEM)",
           "95% CI": "95% confidence interval of the mean", "Range": "range (minimum to maximum)",
           "IQR": "interquartile range"}.get(spec.error)
    centre = "median" if spec.center == "Median" else "mean"
    kind = spec.kind
    if kind in ("Bar", "Scatter dot") and err:
        s.append(f"Data are shown as {centre} ± {err}{_n_text(result) if n else ''}"
                 + (", with individual values as points." if spec.show_points or kind == "Scatter dot" else "."))
    elif kind == "Box":
        s.append("Box plots show the median (line) and the interquartile range (box); whiskers extend to the most "
                 "extreme values within 1.5 × the interquartile range of the box"
                 + (", with individual values as points." if spec.show_points else
                    "; values beyond are shown as points."))
    elif kind == "Violin":
        s.append("Violin plots show the distribution of the values (kernel density)"
                 + (" with individual values as points." if spec.show_points else "."))
    elif kind in ("XY", "XY two Y axes") and err and spec.xy_display != "All points":
        s.append(f"Points show the {centre} ± {err}.")
    return s + _replicates(spec, result)


def _replicates(spec, result):
    s = []
    kind = spec.kind
    stres = getattr(result, "stats", None)
    averaged = stres is not None and any(str(n).startswith("Replicates:") for n in stres.notes)
    paired_lines = stres is not None and any(str(n).startswith("Paired / repeated") for n in stres.notes) \
        and not any(str(n).startswith("SuperPlot:") for n in stres.notes)
    if spec.replicate and kind == "Scatter dot" and not spec.group and not any(
            str(n).startswith("SuperPlot:") for n in (stres.notes if stres is not None else [])):
        if paired_lines:
            s.append(f"Lines join the values of each {spec.replicate.lower()} ('{spec.replicate}').")
    elif spec.replicate and kind == "Scatter dot" and not spec.group:
        s.append(f"Values are coloured by biological replicate ('{spec.replicate}') with the replicate means as "
                 "large symbols; the line and error bars summarise the replicate means, and the statistics "
                 "were calculated on them (SuperPlot; Lord et al. 2020).")
    elif spec.replicate and averaged and kind in ("Bar", "Box", "Violin", "Scatter dot"):
        s.append(f"The values of each biological replicate ('{spec.replicate}') were averaged within each "
                 "condition; "
                 + ("the bars, error bars and " if kind == "Bar" else "the centre lines, error bars and "
                    if kind == "Scatter dot" else "")
                 + "the statistics use these replicate means, so n is the number of replicates "
                 "(Lord et al. 2020).")
    return s


def _statistics(spec, result, software=True):
    """Sentences on the tests, corrections and fits that were computed."""
    from .core.stats import ci_label
    s = []
    kind = spec.kind
    stres = getattr(result, "stats", None)
    if stres is not None and not stres.error:
        from .provenance import adjustment_name
        from .core import stats as core_stats
        tests = list(dict.fromkeys(o.test for o in stres.omnibus if o.test))
        comps = list(dict.fromkeys(c.test for c in stres.comparisons if c.test))
        two_way = [t for t in tests if str(t).startswith("Two-way")]
        if two_way:
            rm = any("repeated" in str(t).lower() or "mixed" in str(t).lower() for t in two_way)
            tests = [t for t in tests if t not in two_way]
            tests.insert(0, f"a two-way {'repeated measures ' if rm else ''}ANOVA ('{stres.x_col}' × "
                            f"'{stres.hue_col}', with their interaction)")
        across = stres.settings.get("grouped_analysis") if stres.structure == "grouped" and not two_way else None
        adjs = [a for a in dict.fromkeys(c.adjustment for c in stres.comparisons) if a not in ("", "none")]
        across_adj = [a for a in adjs if re.search(r"Holm-Šídák|Benjamini|FDR|across", str(a))] if across else []
        adj = [adjustment_name(a) for a in adjs if a not in across_adj
               and not any(str(a).split()[0] in str(t) for t in comps)]     # not already in the test's name
        adj = list(dict.fromkeys(adj))
        if stres.log_scale:
            s.append("Values were log-transformed before testing; effects are reported as ratios of geometric "
                     f"means with {ci_label(stres.alpha)}s.")
        tests, comps = [_article(x) for x in tests], [_article(x) for x in comps]
        if tests:
            s.append(f"Groups were compared with {_join(tests)}"
                     + (f", followed by {_join(comps)}" if comps else "") + ".")
        elif comps:
            s.append(f"Groups were compared with {_join(comps)}.")
        if adj:
            s.append(f"P values were adjusted for multiple comparisons ({_join(adj)}).")
        subject = stres.settings.get("subject_col")
        if subject and any("aired" in str(x) or "epeated" in str(x) or "Wilcoxon" in str(x) or "Friedman" in str(x)
                           for x in tests + comps):
            s.append(f"Values were matched by '{subject}'.")
        if across:
            n_cat = len({c.category for c in stres.comparisons})
            within = " after the post-hoc correction within each category" if stres.omnibus else ""
            s.append(f"A separate test was run in each of the {n_cat} categories of '{stres.x_col}'"
                     + (f"; P values were then adjusted across the categories with the Holm-Šídák method{within}"
                        if across == core_stats.GROUPED_SEPARATE_HOLM and not stres.omnibus else
                        f"; P values were then adjusted across the {n_cat} categories (Šídák){within}"
                        if across == core_stats.GROUPED_SEPARATE_HOLM else
                        f"; P values of all comparisons were then adjusted for the false discovery rate "
                        f"(Benjamini-Hochberg q values){within}"
                        if across == core_stats.GROUPED_SEPARATE_FDR else
                        ", without adjustment across the categories") + ".")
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
    if software and stres is not None and not stres.error:
        from .provenance import methods_sentence
        how = methods_sentence(stres)
        if how:
            s.append(how)
    return s


def _n_per_group(stres):
    """'n = 5 per group' or 'n = 4 (WT), 6 (KO)'; None without descriptives."""
    ds = [d for d in stres.descriptives if getattr(d, "n", 0)]
    if not ds:
        return None
    ns = {int(d.n) for d in ds}
    if len(ns) == 1:
        return f"n = {ns.pop()} per group"
    def name(d):
        return " ".join(str(v) for v in (d.category, d.group) if v not in (None, ""))
    if len(ds) <= 8:
        return "n = " + ", ".join(f"{int(d.n)} ({name(d)})" for d in ds)
    return f"n = {min(ns)}–{max(ns)} per group"


def _stars(stres):
    from .core.stats import get_significance_thresholds
    rows = get_significance_thresholds(stres.alpha)
    return ", ".join(f"{sym} P ≤ {thr:g}" for thr, sym in reversed(rows))


def draft(spec, result):
    """A summary of the methods: the statistical analysis, the software and what the graph shows, with
    [placeholders] for what only the author knows. Plain text."""
    if result is None:
        return ""
    stres = getattr(result, "stats", None)
    ok = stres is not None and not stres.error and (stres.comparisons or stres.omnibus)
    out = ["STATISTICAL ANALYSIS", ""]
    stat = _statistics(spec, result)
    stat = _statistics(spec, result, software=False)
    para = []
    if stres is not None and stres.descriptives:
        unit = (f"biological replicates ('{spec.replicate}')" if spec.replicate
                else "[independent experiments / animals / cells: state what one value is]")
        para.append(f"n is the number of {unit} per group.")
    para += stat
    if ok:
        para.append("All tests were two-sided." if stres.settings.get("alternative", "two-sided") == "two-sided"
                    else f"Tests were one-sided ({stres.settings.get('alternative')}).")
    out.append(" ".join(para))
    soft = [citation()]
    if stres is not None and not stres.error:
        from .provenance import methods_sentence
        if methods_sentence(stres):
            soft.append(methods_sentence(stres))
    out += ["", "SOFTWARE", "", " ".join(soft)]
    out += ["", "WHAT THE GRAPH SHOWS", ""]
    leg = _shown(spec, result, n=False)
    if stres is not None and stres.descriptives:
        n = _n_per_group(stres)
        if n:
            leg.append(f"{n} ({'biological replicates' if spec.replicate else '[what n counts]'}).")
    if ok and stres.comparisons and spec.stats:
        tests = list(dict.fromkeys(_article(c.test) for c in stres.comparisons if c.test))
        corrected = [a for a in dict.fromkeys(c.adjustment for c in stres.comparisons) if a not in ("", "none")
                     and not any(str(a).split()[0] in t_ for t_ in tests)]
        from .provenance import adjustment_name
        how = _join(tests) + (f" ({_join(list(dict.fromkeys(adjustment_name(a) for a in corrected)))}-adjusted "
                              "P values)" if corrected else "")
        if spec.stars_above:
            leg.append(f"Symbols above the groups give the result of {how} against the control: {_stars(stres)}"
                       + ("; ns, not significant." if spec.show_ns else "; comparisons without a symbol are not "
                                                                       "significant."))
        else:
            leg.append(f"Brackets: {how}; {_stars(stres)}"
                       + ("; ns, not significant." if spec.show_ns else "; comparisons without a bracket are not "
                                                                       "significant (P > "
                          f"{stres.alpha:g})."))
        if stres.log_scale:
            leg.append("Tests compared the logarithms of the values (fold changes).")
    out.append(" ".join(leg))
    out += ["", "Check this summary against your experiment: ExPlot knows the data and the analysis, "
                "not what a value is or how the samples were obtained."]
    return "\n".join(out)


def _article(name):
    """'a paired t-test' for 'Paired t-test'; names of people stay as they are (Welch's t-test, Mann-Whitney)."""
    name = str(name)
    first = name.split(" ")[0]
    if first in ("Paired", "Ordinary", "One-way", "Repeated", "Unpaired", "Two-way", "One-sample", "Ratio"):
        name = name[0].lower() + name[1:]
        if name.split(",")[0].endswith("tests"):        # 'paired t-tests, Šídák-adjusted': plural, no article
            return name
        return ("an " if name[0] in "aeiou" else "a ") + name
    return name


def _join(items):
    items = [str(i) for i in items]
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " and " + items[-1]
