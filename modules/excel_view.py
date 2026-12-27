"""Ensure exported sheets open at the first cell without changing their data."""
from openpyxl.worksheet.views import Selection


def reset_sheet_view(sheet):
    """Save A1 as the visible upper-left cell and active selection.

    Retain existing sheet formatting, zoom and frozen/split panes. If a
    template has split panes, the top-left pane is the active one on open.
    """
    view = sheet.sheet_view
    view.topLeftCell = "A1"
    if view.pane is None:
        view.selection = [Selection(activeCell="A1", sqref="A1")]
    else:
        view.pane.activePane = "topLeft"
        other = [selection for selection in view.selection if selection.pane not in (None, "topLeft")]
        view.selection = [Selection(pane="topLeft", activeCell="A1", sqref="A1"), *other]
