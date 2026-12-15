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
            "mathtext.bf": f"{font}:bold", "mathtext.bfit": f"{font}:italic:bold", "mathtext.sf": font,
            "mathtext.default": "regular"}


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
            s = re.sub(r"\\mathbfit\{([^{}]*)\}", "\x01b\x02\x01i\x02\\1\x01/i\x02\x01/b\x02", s)
            s = re.sub(r"\\mathbf\{([^{}]*)\}", "\x01b\x02\\1\x01/b\x02", s)
            s = re.sub(r"\\math(?:rm|sf)\{([^{}]*)\}", r"\1", s)
            s = re.sub(r"\^\{([^{}]*)\}|\^(.)", lambda k: "\x01sup\x02" + (k.group(1) or k.group(2) or "")
                       + "\x01/sup\x02", s)
            s = re.sub(r"_\{([^{}]*)\}|_(.)", lambda k: "\x01sub\x02" + (k.group(1) or k.group(2) or "")
                       + "\x01/sub\x02", s)
        return plain("$" + s + "$", unicode_scripts=False)

    out = escape(re.sub(r"\$([^$]*)\$", math, t).replace("\x00", "$"), quote=False)
    return out.replace("\x01", "<").replace("\x02", ">")


def _segments(text):
    """(is math, part) of a label, split at its unescaped $ signs."""
    import re
    parts = re.split(r"(?<!\\)\$", text)
    return [(i % 2 == 1, p) for i, p in enumerate(parts)]


def newlines(text):
    """\\n typed in a label starts a new line; never inside $math$ (where \\nu is the Greek letter)."""
    if not text or "\\n" not in text:
        return text
    if "$" not in safe(text).replace("\\$", ""):
        return text.replace("\\n", "\n")
    return "$".join(p if m else p.replace("\\n", "\n") for m, p in _segments(text))


_SHOWN = {"mathit", "mathbf", "mathbfit", "mathrm", "mathsf", "mu", "circ", "pm", " ", "$"} | set(_GREEK)


def rich_ok(text):
    """True if the label's formatting is only italic, bold, super- and subscripts and Greek letters or
    symbols: what the label editor shows formatted (anything else it leaves as code)."""
    import re
    if not text or "$" not in text:
        return True
    if safe(text) != text:          # a plain $, e.g. Cost ($)
        return True
    for math, part in _segments(text):
        if not math:
            continue
        if any(c not in _SHOWN for c in re.findall(r"\\([A-Za-z]+|.)", part)):
            return False
        if re.search(r"[\^_]\{[^}]*[\^_]", part):        # a script inside a script
            return False
    return True


def rich_html(text):
    """The label as rich text for the label editor; \\n as line breaks."""
    from html import escape
    text = text or ""
    if safe(text) != text:          # no formatting, only plain $ signs
        return escape(text.replace("\\n", "\n"), quote=False).replace("\n", "<br>")
    return html(newlines(text)).replace("\n", "<br>")


def _math_escape(s):
    out = ""
    for ch in s:
        out += {"\\": "\\backslash{}", " ": "\\ ", "{": "\\{", "}": "\\}", "_": "\\_", "$": "\\$",
                "%": "\\%", "#": "\\#", "&": "\\&", "^": "\\hat{}"}.get(ch, ch)
    return out


def markup(runs):
    """Label text from runs of (text, italic, bold, script) where script is "", "^" or "_" and a text of
    "\\n" alone is a line break: ``Mp`` italic + ``PIF`` → $\\mathit{Mp}$PIF."""
    merged = []
    for text, *fmt in runs:
        if not text:
            continue
        if merged and merged[-1][1:] == tuple(fmt) and text != "\n" and merged[-1][0] != "\n":
            merged[-1] = (merged[-1][0] + text, *fmt)
        else:
            merged.append((text, *fmt))
    out, math, script_before = "", "", False
    for text, italic, bold, script in merged:
        if text == "\n" or not (italic or bold or script):
            if math:
                out += f"${math}$"
                math, script_before = "", False
            out += "\\n" if text == "\n" else text.replace("$", "\\$")
            continue
        body = _math_escape(text)
        font = "mathbfit" if italic and bold else "mathbf" if bold else "mathit" if italic else ""
        if font:
            body = f"\\{font}{{{body}}}"
        if script:
            body = ("{}" if script_before else "") + f"{script}{{{body}}}"
        math += body
        script_before = bool(script)
    return out + (f"${math}$" if math else "")
