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
        s = re.sub(r"\\([A-Za-z]+)", r"\1", s)
        return s.replace("{", "").replace("}", "")

    return re.sub(r"\$([^$]*)\$", math, t).replace("\x00", "$")
