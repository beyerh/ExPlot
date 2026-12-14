"""Small pictures in front of the choices of the Style and Axes tabs: the symbol, line, cap or bar
the choice draws, so the eye finds the setting without reading (as GraphPad Prism does)."""
from PySide6.QtCore import QPointF, QRectF, QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPainterPath, QPen, QPixmap, QPolygonF
from PySide6.QtWidgets import QApplication

W, H = 34, 18
BLUE, ORANGE, GREEN = QColor("#3B6FB6"), QColor("#E08A2E"), QColor("#4C9F70")
GROUPS = (QColor("#440154"), QColor("#21918C"), QColor("#B5DE2B"))      # Viridis, as the default palette


def _ink():
    """Lines in the text colour, so the pictures read in light and dark mode."""
    app = QApplication.instance()
    return app.palette().text().color() if app else QColor("black")


def _canvas(draw):
    ratio = 2.0
    pm = QPixmap(int(W * ratio), int(H * ratio))
    pm.setDevicePixelRatio(ratio)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    draw(p)
    p.end()
    return QIcon(pm)


def _shape(p, kind, cx, cy, r, fill, edge=None):
    p.setPen(QPen(edge or _ink(), 1.0))
    p.setBrush(fill if fill is not None else Qt.NoBrush)
    if kind == "o":
        p.drawEllipse(QPointF(cx, cy), r, r)
        return
    if kind == "s":
        pts = [(-1, -1), (1, -1), (1, 1), (-1, 1)]
    else:                                   # matplotlib's own outline of the symbol
        from matplotlib.markers import MarkerStyle
        m = MarkerStyle(kind)
        path = m.get_path().transformed(m.get_transform())
        verts = path.vertices
        span = max(1e-9, float(abs(verts).max()))
        size = {"*": 1.35, "P": 1.15, "X": 1.15, "h": 1.1, "p": 1.1}.get(kind, 1.2)
        pts = [(x / span * size, -y / span * size) for x, y in verts]
    p.drawPolygon(QPolygonF([QPointF(cx + a * r, cy + b * r) for a, b in pts]))


from ..plotting import POINT_MARKERS as MARKER  # noqa: E402


def marker(name, hollow=False):
    def draw(p):
        if name == "Different shapes":
            for i, k in enumerate("os^"):
                _shape(p, k, 7 + 10 * i, H / 2, 3.4, None if hollow else GROUPS[i])
        elif name in MARKER:
            _shape(p, MARKER[name], W / 2, H / 2, 5, None if hollow else BLUE)
    return _canvas(draw)


DASH = {"Solid": Qt.SolidLine, "Dashed": Qt.DashLine, "Dotted": Qt.DotLine, "Dash-dot": Qt.DashDotLine}


def line(name):
    def draw(p):
        if name == "Different styles":
            for i, s in enumerate((Qt.SolidLine, Qt.DashLine, Qt.DotLine)):
                p.setPen(QPen(GROUPS[i], 1.6, s))
                p.drawLine(QPointF(2, 4 + 5 * i), QPointF(W - 2, 4 + 5 * i))
        else:
            p.setPen(QPen(_ink(), 1.8, DASH.get(name, Qt.SolidLine)))
            p.drawLine(QPointF(2, H / 2), QPointF(W - 2, H / 2))
    return _canvas(draw)


def cap(name, width):
    def draw(p):
        p.setPen(QPen(_ink(), 1.4))
        p.drawLine(QPointF(W / 2, 3), QPointF(W / 2, H - 3))
        half = 12 * width
        if half:
            p.drawLine(QPointF(W / 2 - half, 3), QPointF(W / 2 + half, 3))
            p.drawLine(QPointF(W / 2 - half, H - 3), QPointF(W / 2 + half, H - 3))
    return _canvas(draw)


def bar(fill, edge=None, edge_width=0.0, alpha=255):
    def draw(p):
        c = QColor(fill)
        c.setAlpha(alpha)
        r = QRectF(W / 2 - 7, 3, 14, H - 4)
        p.setBrush(c)
        p.setPen(Qt.NoPen)
        p.drawRect(r)
        if edge is not None and edge_width:
            w = edge_width
            p.setBrush(Qt.NoBrush)
            p.setPen(QPen(QColor(edge), w, Qt.SolidLine, Qt.SquareCap, Qt.MiterJoin))
            p.drawRect(r.adjusted(w / 2, w / 2, -w / 2, -w / 2))       # inside, as the graph draws it
        p.setPen(QPen(_ink(), 1))
        p.drawLine(QPointF(3, H - 1), QPointF(W - 3, H - 1))
    return _canvas(draw)


def outline(name):
    edge = {"Black": QColor("black"), "Grey": QColor("#808080"), "Group colour": BLUE}.get(name)
    return bar(BLUE.lighter(130) if name == "Group colour" else BLUE, edge, 2.0 if edge else 0)


def bar_style(name):
    if name == "Hollow":
        return bar(QColor("white"), BLUE, 2.0)
    if name == "Light":
        return bar(BLUE, BLUE, 1.6, alpha=90)
    return bar(BLUE)


def dots(name, custom="#000000"):
    def draw(p):
        if name == "Group colour":
            for i, c in enumerate(GROUPS):
                _shape(p, "o", 8 + 9 * i, H / 2, 3.4, c, c.darker(140))
            return
        c = {"Black": QColor("black"), "Grey": QColor("#808080"), "White": QColor("white")}.get(name, QColor(custom))
        if name == "Custom":
            c = QColor("#C44E52")
        _shape(p, "o", W / 2, H / 2, 4.5, c, QColor("black") if name == "White" else c.darker(120))
    return _canvas(draw)


def error_colour(name):
    def draw(p):
        for i, c in enumerate(GROUPS[:2]):
            x = 11 + 12 * i
            p.setPen(QPen(QColor("black") if name == "Black" else c, 1.5))
            p.drawLine(QPointF(x, 3), QPointF(x, H - 3))
            p.drawLine(QPointF(x - 3, 3), QPointF(x + 3, 3))
    return _canvas(draw)


def ticks(name):
    def draw(p):
        p.setPen(QPen(_ink(), 1.4))
        p.drawLine(QPointF(W / 2, 2), QPointF(W / 2, H - 2))
        a, b = {"Out": (-6, 0), "In": (0, 6), "Across": (-4, 4)}.get(name, (0, 6))
        for y in (5, H - 5):
            p.drawLine(QPointF(W / 2 + a, y), QPointF(W / 2 + b, y))
    return _canvas(draw)


def violin(name):
    def draw(p):
        path = QPainterPath()
        cx = W / 2
        path.moveTo(cx, 1)
        path.cubicTo(cx + 10, 6, cx + 6, 13, cx, H - 1)
        path.cubicTo(cx - 6, 13, cx - 10, 6, cx, 1)
        p.setPen(QPen(_ink(), 1))
        p.setBrush(BLUE.lighter(150))
        p.drawPath(path)
        p.setPen(QPen(QColor("black"), 1.2))
        if name == "Quartile lines":
            for y, d in ((6, 3), (9, 5), (12, 3)):
                p.drawLine(QPointF(cx - d, y), QPointF(cx + d, y))
        elif name == "Box":
            p.setBrush(QColor("black"))
            p.drawRect(QRectF(cx - 1.5, 6, 3, 6))
    return _canvas(draw)


def decorate(combo, make):
    """Put make(text) in front of every item of ``combo``."""
    combo.setIconSize(QSize(W, H))
    for i in range(combo.count()):
        try:
            icon = make(combo.itemText(i))
        except Exception:          # a new item without a picture is shown with text only
            continue
        if icon is not None:
            combo.setItemIcon(i, icon)
