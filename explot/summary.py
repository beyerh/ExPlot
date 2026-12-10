"""Results of graph types that have their own analysis (contingency, survival, estimation, histogram,
heatmap, two Y axes) in a form the Results panel shows as cards and tables. GUI-free.

The analysis functions return a ``Report``: the plain-text report (Full report, copying, scripts)
that also carries its ``Summary``.
"""

from dataclasses import dataclass, field


@dataclass
class Table:
    title: str
    columns: list                  # [(title, kind)], kind: text | num | p | badge
    rows: list                     # [[cell, …]]: a value, or (shown text, raw value)
    note: str = ""                 # one line under the table


@dataclass
class Summary:
    kicker: str = ""               # small line above the headline: test · n
    title: str = ""                # the headline: "The groups differ", "Counts", …
    badge: str = ""                # significance symbol shown next to the headline ("**", "ns")
    p: float = None                # p of the headline (shown after the badge)
    stat: str = ""                 # statistic line under the headline: "χ²(2) = 7.1"
    chips: list = field(default_factory=list)     # [(text, tooltip)]
    notes: list = field(default_factory=list)     # [(text, "info" | "warning")]
    tables: list = field(default_factory=list)    # [Table]


class Report(str):
    """A text report that carries its Summary (``report.summary``)."""

    def __new__(cls, text, summary=None):
        obj = super().__new__(cls, text)
        obj.summary = summary
        return obj


def verdict(p, alpha, differ="The groups differ"):
    """Headline for a test result."""
    if p is None or p != p:
        return "No test result"
    return differ if p <= alpha else "No significant difference"
