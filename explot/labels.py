"""Axis-label text: math between $ signs (super/subscript, bold, italic) drawn in the graph's font."""


def safe(text):
    """The text if matplotlib can draw it, else with every $ shown literally (e.g. 'Cost ($)')."""
    if not text or "$" not in text:
        return text
    from matplotlib.mathtext import MathTextParser
    try:
        MathTextParser("path").parse(text)
        if text.count("$") % 2 == 0 and text.replace("\\$", "").count("$") % 2 == 0:
            return text
    except Exception:
        pass
    return text.replace("\\$", "$").replace("$", "\\$")


def math_rc(font):
    """Math text in the graph's font (upright by default, as ExPlot 0.8: mathtext.default = regular)."""
    return {"mathtext.fontset": "custom", "mathtext.rm": font, "mathtext.it": f"{font}:italic",
            "mathtext.bf": f"{font}:bold", "mathtext.sf": font, "mathtext.default": "regular"}


_GREEK = dict(zip("alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi pi rho sigma tau "
                  "upsilon phi chi psi omega Gamma Delta Theta Lambda Xi Pi Sigma Phi Psi Omega".split(),
                  "αβγδεζηθικλμνξπρστυφχψωΓΔΘΛΞΠΣΦΨΩ"))
_GREEK.update(varepsilon="ε", varphi="φ", times="×", cdot="·", rightarrow="→", leftarrow="←", leq="≤",
              geq="≥", approx="≈", Delta="Δ", infty="∞", degree="°", AA="Å")
_SUP = str.maketrans("0123456789+-=()n", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿ")
_SUB = str.maketrans("0123456789+-=()", "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎")


def plain(text, unicode_scripts=True):
    """Readable text without the $...$ markup, for results and file names: IC$_{50}$ → IC₅₀ (or IC50)."""
    import re
    if not text or "$" not in text:
        return text
    t = text.replace("\\$", "\x00")

    def script(m, table):
        body = m.group(1) if m.group(1) is not None else m.group(2)
        return body.translate(table) if unicode_scripts and all(c in "0123456789+-=()n" for c in body) else body

    def math(m):
        s = m.group(1)
        s = re.sub(r"\\math(?:bf|it|rm|sf)\{([^}]*)\}", r"\1", s)
        s = re.sub(r"\^\{([^}]*)\}|\^(.)", lambda k: script(k, _SUP), s)
        s = re.sub(r"_\{([^}]*)\}|_(.)", lambda k: script(k, _SUB), s)
        s = s.replace("\\ ", " ").replace("\\mu", "µ").replace("\\circ", "°").replace("\\pm", "±")
        s = re.sub(r"\\([A-Za-z]+)", lambda k: _GREEK.get(k.group(1), k.group(1)), s)
        return s.replace("{", "").replace("}", "")

    return re.sub(r"\$([^$]*)\$", math, t).replace("\x00", "$")


def html(text):
    """Rich text of a label for Qt widgets: $\\mathit{At}$Phy → <i>At</i>Phy (italic, bold, super- and
    subscripts; other symbols as in ``plain``)."""
    import re
    from html import escape
    if not text or "$" not in text:
        return escape(text or "")
    t = text.replace("\\$", "\x00")

    def math(m):
        s = m.group(1)
        for _ in range(3):              # nested \mathit{\mathbf{..}}
            s = re.sub(r"\\mathit\{([^{}]*)\}", "\x01i\x02\\1\x01/i\x02", s)
            s = re.sub(r"\\mathbf\{([^{}]*)\}", "\x01b\x02\\1\x01/b\x02", s)
            s = re.sub(r"\\math(?:rm|sf)\{([^{}]*)\}", r"\1", s)
            s = re.sub(r"\^\{([^{}]*)\}|\^(.)", lambda k: "\x01sup\x02" + (k.group(1) or k.group(2) or "")
                       + "\x01/sup\x02", s)
            s = re.sub(r"_\{([^{}]*)\}|_(.)", lambda k: "\x01sub\x02" + (k.group(1) or k.group(2) or "")
                       + "\x01/sub\x02", s)
        return plain("$" + s + "$", unicode_scripts=False)

    out = escape(re.sub(r"\$([^$]*)\$", math, t).replace("\x00", "$"), quote=False)
    return out.replace("\x01", "<").replace("\x02", ">")
