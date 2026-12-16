"""Help › qPCR guide: what a qPCR run needs, what to assign on the qPCR tab, how the relative expression is
calculated and what the checks mean. Written for people new to qPCR too."""

from PySide6.QtWidgets import QDialog, QDialogButtonBox, QTabWidget, QTextBrowser, QVBoxLayout

GUIDE = {
    "Step by step": """
<h3>From a qPCR run to a graph</h3>
<ol>
<li><b>Export the results from the instrument.</b> ExPlot reads the results table (one row per well with its
Ct) saved as Excel (.xls, .xlsx) or CSV. For the qTOWER, export the results from qPCRsoft. You can also export
the melt temperatures (Tm): they join the same run. The project files (.rtpx, .rtsx) cannot be read: they
are a closed format.</li>
<li><b>Import.</b> On the <b>qPCR</b> tab, use <b>Import…</b> or drop the files on the tab. Each results file
becomes a run. To practise, open the example run (<b>More › Example run</b>).</li>
<li><b>Describe the wells</b> (the <b>Layout</b> side tab). Select wells on the plate and fill in what they hold
(see <i>What to assign</i>), then <b>Apply</b>. Names already in the export (sample, gene, type) are
kept. Fill in what is missing, usually the <b>Condition</b> and the <b>Replicate</b>.</li>
<li><b>Check the names.</b> <b>Check names…</b> finds names written two ways (GAPDH and GADPH, Fluc and fluc).
Otherwise they would count as two genes or two samples.</li>
<li><b>Look at the checks</b> below the plate. Click a line to select its wells. Exclude a well only for a
reason you could defend (a pipetting error, a bubble, a well clearly off its replicates). Write the reason
in the dialog. Nothing is excluded by itself.</li>
<li><b>Set up the analysis</b> (the <b>Analysis</b> side tab): tick the reference genes, choose the control
group, and enter efficiencies if you have measured them.</li>
<li><b>Create data sheet ›</b>: one row per sample and gene with Ct, ΔCt, ΔΔCt, log2 fold change and fold
change. The graph and the statistics come from this sheet. It stays linked to the run: change the layout or
the analysis, and the sheet and its graphs follow.</li>
<li><b>Copy the methods text</b> (Analysis tab) for your methods section.</li>
</ol>
<p><b>Ct values already in a table</b> (pasted from Excel, from another instrument or from a colleague): use
<b>Analyze › qPCR relative expression from Ct values…</b> instead. It does the same calculation, but there is
no plate, so you cannot look at wells or exclude them there.</p>""",

    "What to assign": """
<h3>What each well needs</h3>
<table cellpadding="5" border="0">
<tr><th align="left">Field</th><th align="left">What it is</th><th align="left">Example</th></tr>
<tr><td><b>Type</b></td><td><b>Sample</b>: quantified.<br><b>NTC</b> (no template control: water instead of
cDNA): should stay empty; a signal means contamination or primer dimers.<br><b>Negative control</b> (e.g. no
RT: RNA that was not reverse transcribed): should stay empty; a signal means genomic DNA.<br><b>Standard,
Calibrator, Positive control</b>: kept, not quantified.<br><b>Empty</b>: an unused well.</td><td>Sample</td></tr>
<tr><td><b>Sample</b></td><td>The biological sample, i.e. one cDNA. All wells pipetted from the same cDNA get
the same name, whatever gene they measure.</td><td>Ctrl 1, Ctrl 2, KO 1</td></tr>
<tr><td><b>Gene</b></td><td>What the well measures (its primer pair or probe). Write each gene the same way
everywhere.</td><td>GAPDH, IL6</td></tr>
<tr><td><b>Condition</b></td><td>The group the sample belongs to: what you compare. Leave it empty and each
sample is its own group.</td><td>Control, Treated</td></tr>
<tr><td><b>Replicate</b></td><td>The independent experiment (biological replicate) the sample comes from:
1, 2, 3 … Optional, but it lets the statistics pair the samples of one experiment.</td><td>1, 2, 3</td></tr>
</table>
<h3>Technical and biological replicates</h3>
<ul>
<li><b>Technical replicates</b> are several wells of the <i>same</i> cDNA and gene, usually 2–3. They show how
precise the pipetting was. ExPlot averages them: same Sample + Gene (+ Condition and Replicate) = one
value.</li>
<li><b>Biological replicates</b> are <i>independent</i> samples: other animals, other cultures, other days.
They are the n of the statistics. Three wells of one cDNA are n = 1, not n = 3.</li>
</ul>
<p>Tips for naming: select a row or column by clicking its letter or number. <b>Number ▾</b> numbers the samples
or replicates across the selection. A block of names copied from Excel pastes onto the plate (Ctrl+V / ⌘V).</p>""",

    "How it is calculated": """
<h3>The idea</h3>
<p>The <b>Ct</b> (or Cq) is the cycle at which a well's fluorescence crosses the threshold. The more template a
well had, the earlier it crosses, so <b>a lower Ct means more RNA</b>. With 100 % efficiency the product
doubles every cycle, so <b>one cycle less means twice as much</b>, and 3.3 cycles less means 10 times as much.</p>
<p>A raw Ct also depends on how much RNA went into the reaction. To correct for that, each sample is compared
with <b>reference genes</b> (housekeeping genes) measured in the same cDNA. Their expression should not change
with your treatment.</p>
<h3>The steps</h3>
<ol>
<li>Technical replicates are averaged: the mean Ct of each sample and gene.</li>
<li><b>ΔCt</b> = Ct(gene) − Ct(reference). With several reference genes, the reference Ct is the mean of their Ct
values. This equals the geometric mean of their quantities, as geNorm recommends.</li>
<li><b>ΔΔCt</b> = ΔCt − the mean ΔCt of the control group (per gene).</li>
<li><b>Fold change</b> = 2<sup>−ΔΔCt</sup>, and <b>log2 fold change</b> = −ΔΔCt. The control group averages to a
fold change of 1 (log2 0; on the log scale, i.e. its geometric mean is 1). Its individual samples scatter around it, which shows their variation.</li>
</ol>
<p>This is the <b>ΔΔCt method</b> (Livak &amp; Schmittgen 2001). It assumes that every gene amplifies with 100 %
efficiency.</p>
<h3>Efficiency</h3>
<p>Real assays amplify by a factor E per cycle, typically 1.9–2.1 (90–110 %). If you have measured the efficiency
of a gene, enter it in Analysis › Efficiency per gene. ExPlot then uses E<sub>gene</sub><sup>−Ct</sup> instead of
2<sup>−Ct</sup> for that gene (Pfaffl 2001; Hellemans et al. 2007, as in qbase+). In log2 units:</p>
<p>&nbsp;&nbsp;log2 NRQ = −Ct<sub>gene</sub>·log2 E<sub>gene</sub> + mean over the references of
(Ct<sub>ref</sub>·log2 E<sub>ref</sub>)<br>
&nbsp;&nbsp;log2 fold change = log2 NRQ − the control group's mean log2 NRQ</p>
<p>How to measure it: run a dilution series (e.g. 5 steps of 1:4 or 1:10) of pooled cDNA and plot Ct against
log10(amount). The slope gives E = 10<sup>−1/slope</sup>: a slope of −3.32 is 100 %. LinRegPCR estimates it from
the amplification curves of the run itself. ExPlot cannot do either yet: enter the values you have. If you have
none, the 100 % assumption is the common ΔΔCt practice, and the methods text says so.</p>
<h3>Statistics</h3>
<ul>
<li>Fold changes are ratios. Compare them on the log scale (log2 fold change, or ΔCt), never as plain fold
changes. A new sheet from the qPCR tab sets <b>Compare on a log scale</b> for you.</li>
<li>n is the number of <b>biological</b> replicates. With a Replicate column, samples of one experiment can be
compared paired (Results offers it).</li>
<li>Test each gene on its own (the default for a graph with genes on the X axis).</li>
</ul>""",

    "Checks and good practice": """
<h3>What the checks mean</h3>
<table cellpadding="5" border="0">
<tr><th align="left">Check</th><th align="left">What to do</th></tr>
<tr><td>Technical replicates differ (SD above 0.5 cycles)</td><td>Look at the wells. If one is clearly off
the others (a pipetting error, a bubble), exclude it with the reason. If all of them scatter, the
measurement is imprecise: repeat it rather than pick wells.</td></tr>
<tr><td>Ct above 35</td><td>Very little template: values this late are imprecise and partly random. Treat them
with care, or report the gene as not detected.</td></tr>
<tr><td>Wells without a Ct (No Ct)</td><td>No amplification. If all wells of a sample have none, no fold change
can be given for it. ExPlot does not invent a value such as Ct 40.</td></tr>
<tr><td>A control amplifies close to the samples</td><td>Contamination of the reagents or the primers (NTC), or
genomic DNA (no RT). The affected gene's results are questionable.</td></tr>
<tr><td>A control has a late signal</td><td>Usually primer dimers. Check the melt curve: dimers melt lower than
the product.</td></tr>
<tr><td>Wells melt at another temperature</td><td>(SYBR Green) A second product, or primer dimers, in those
wells.</td></tr>
<tr><td>A reference gene differs between conditions</td><td>Your treatment may change the reference gene itself,
and then every result is shifted. Use another reference gene, or several.</td></tr>
</table>
<h3>Planning a run (MIQE recommendations, Bustin et al. 2009)</h3>
<ul>
<li><b>Biological replicates</b>: at least 3 per condition, from independent experiments.</li>
<li><b>Technical replicates</b>: 2–3 wells per sample and gene.</li>
<li><b>Reference genes</b>: preferably 2 or more, shown to be stable in your conditions (e.g. with geNorm or
NormFinder). A single reference gene must be validated.</li>
<li><b>Controls</b>: an NTC for every primer pair, and a no-RT control per sample (or a pool) for every
primer pair.</li>
<li><b>Melt curve</b> (SYBR Green): one sharp peak per gene.</li>
<li><b>Efficiency</b>: 90–110 % from a standard curve, measured once per primer pair.</li>
<li>Put the samples you compare on the <b>same plate</b> when you can. ExPlot analyses one run at a time.</li>
</ul>
<h3>Not possible yet</h3>
<p>Reading amplification curves and estimating efficiencies from them, standard curves and absolute
quantification, and combining several plates into one analysis.</p>""",
}


class QpcrGuideDialog(QDialog):
    def __init__(self, parent=None, tab=None):
        super().__init__(parent)
        self.setWindowTitle("qPCR guide")
        lay = QVBoxLayout(self)
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        for name, text in GUIDE.items():
            b = QTextBrowser()
            b.setOpenExternalLinks(True)
            b.setHtml(text)
            self.tabs.addTab(b, name)
        if tab in GUIDE:
            self.tabs.setCurrentIndex(list(GUIDE).index(tab))
        lay.addWidget(self.tabs)
        bb = QDialogButtonBox(QDialogButtonBox.Close)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.resize(820, 640)
