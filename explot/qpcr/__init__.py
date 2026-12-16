"""qPCR: runs read from instrument exports, their plate layout, quality checks and relative quantification.

model.py     Run: wells (sample, gene, condition, replicate, type) and their Ct / Tm, instrument-neutral
readers.py   instrument exports -> Run (Analytik Jena qPCRsoft / qTOWER, any table with Well and Ct)
qc.py        flags: technical replicates, late or missing Ct, amplifying controls, melt temperatures
analysis.py  relative expression (ΔΔCt with an efficiency per gene, several reference genes)
"""
