"""Copy a figure to the clipboard in a format the user picks, as each platform supports it.

macOS: Qt puts only its own private types on the pasteboard, which other apps ignore, so the data is
written with the system's NSPasteboard through JavaScript for Automation (osascript, part of macOS),
under the standard types com.adobe.pdf, public.svg-image and public.png, and also under the MIME names
application/pdf and image/svg+xml: GTK apps such as Inkscape ask the pasteboard for those literally.
Windows and Linux: Qt's clipboard; SVG goes under "image/svg+xml" (the name Office 365, Inkscape and
LibreOffice read) and, on Linux, PDF under "application/pdf", with a PNG next to it for apps that only
take images.  Windows Office's own vector
format (EMF) cannot be written by matplotlib.
"""

import io
import os
import subprocess
import sys
import tempfile

from PySide6.QtCore import QMimeData
from PySide6.QtGui import QImage
from PySide6.QtWidgets import QApplication

DPI = 300        # default; the Preferences value is passed to copy()

# key -> (menu text, where it pastes well)
if sys.platform == "darwin":
    FORMATS = {
        "pdf": ("PDF (vector)", "Keynote, PowerPoint, Word, Pages, Illustrator, Affinity"),
        "svg": ("SVG (vector)", "Illustrator, Figma, Inkscape, Affinity"),
        "png": ("PNG image", "any app, also mail and chat"),
    }
elif sys.platform.startswith("win"):
    FORMATS = {
        "svg": ("SVG (vector)", "Word and PowerPoint (Microsoft 365), Inkscape"),
        "png": ("PNG image", "any app, also older Office"),
    }
else:
    FORMATS = {
        "svg": ("SVG (vector)", "Inkscape, LibreOffice"),
        "pdf": ("PDF (vector)", "Inkscape"),
        "png": ("PNG image", "any app"),
    }
DEFAULT = next(iter(FORMATS))

_UTI = {"pdf": ("com.adobe.pdf", "application/pdf"), "svg": ("public.svg-image", "image/svg+xml"),
        "png": ("public.png",)}

_JXA = r"""
ObjC.import('AppKit');
function run(argv) {
  var pb = $.NSPasteboard.generalPasteboard;
  pb.clearContents;
  for (var i = 0; i + 1 < argv.length; i += 2) {
    var data = $.NSData.dataWithContentsOfFile(argv[i + 1]);
    if (data.isNil() || !pb.setDataForType(data, argv[i])) return 'failed ' + argv[i];
  }
  return 'ok';
}
"""


def render(fig, key, dpi=DPI):
    buf = io.BytesIO()
    fig.savefig(buf, format=key, dpi=dpi, facecolor="white")
    return buf.getvalue()


def px_units(svg):
    """The same SVG with its coordinate grid in CSS pixels (96 per inch) instead of points.  matplotlib
    writes width="144pt" with viewBox "0 0 144 144"; apps that paste the viewBox as pixels (Inkscape)
    then make it 3/4 of its size.  The stated width and height are kept, so other apps are unchanged."""
    import re
    text = svg.decode("utf-8")
    m = re.search(r'<svg\b[^>]*>', text)
    if not m:
        return svg
    tag = m.group(0)
    vb = re.search(r'viewBox="0 0 ([\d.]+) ([\d.]+)"', tag)
    if not vb or not re.search(r'width="[\d.]+pt"', tag):
        return svg
    k = 96 / 72
    w, h = (float(v) * k for v in vb.groups())
    tag = tag.replace(vb.group(0), f'viewBox="0 0 {w:g} {h:g}"')
    end = text.rfind("</svg>")
    body = text[m.end():end]
    return (text[:m.start()] + tag + f'\n<g transform="scale({k:.10g})">' + body + "</g>\n" + text[end:]).encode("utf-8")


def _mac_copy(items):
    """items: [(uti, bytes)] on the general pasteboard, replacing what was there."""
    with tempfile.TemporaryDirectory() as d:
        args = []
        for i, (uti, data) in enumerate(items):
            path = os.path.join(d, f"{i}.bin")
            with open(path, "wb") as f:
                f.write(data)
            args += [uti, path]
        out = subprocess.run(["osascript", "-l", "JavaScript", "-e", _JXA, *args],
                             capture_output=True, text=True, timeout=15)
    if out.returncode != 0 or out.stdout.strip() != "ok":
        raise RuntimeError(out.stderr.strip() or out.stdout.strip() or "the clipboard refused the data")


def copy(fig, key, dpi=DPI):
    """Put ``fig`` on the clipboard as ``key`` (pdf, svg or png; ``dpi`` for the PNG)."""
    data = render(fig, key, dpi)
    if key == "svg":
        data = px_units(data)
    if sys.platform == "darwin":
        _mac_copy([(uti, data) for uti in _UTI[key]])
        return
    mime = QMimeData()
    if key == "png":
        mime.setImageData(QImage.fromData(data, "PNG"))
    elif sys.platform.startswith("win"):
        mime.setData("image/svg+xml", data)
        mime.setImageData(QImage.fromData(render(fig, "png", dpi), "PNG"))   # for apps that only take images
    else:
        # Linux: no image data next to the vector data.  Qt's Wayland clipboard answers every "image/..."
        # request from the image when there is one, so "image/svg+xml" would come out as a BMP.
        mime.setData("application/pdf" if key == "pdf" else "image/svg+xml", data)
        mime.setData("image/png", render(fig, "png", dpi))
    QApplication.clipboard().setMimeData(mime)
