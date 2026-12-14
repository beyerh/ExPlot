"""Plate reader data: plates with their reads (endpoint or kinetic), the plate layout (which well holds
which sample, treatment and replicate) and the analysis that turns them into an ordinary data sheet.

Nothing here needs Qt: the Plates tab (``explot.ui.plates_page``) only shows and edits it.
"""
from .model import Plate, Read, WELL_TYPES, plate_wells, well_name, well_rc  # noqa: F401
