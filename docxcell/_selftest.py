"""Compare the three functions with python-docx's own methods on a few small tables built here.

`install()` runs this before it patches anything: on a python-docx version whose behaviour differs from what this
package reproduces, the comparison finds the difference and nothing is patched.
"""
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.table import Table

from . import _core


def outcome(fn, *args):
    """What a call gives: ('ok', value) or ('raise', exception type, message). The value is kept alive, so that
    element objects can be compared by identity while both outcomes exist."""
    try:
        v = fn(*args)
    except Exception as e:                                          # noqa: BLE001 - every exception is compared
        return ("raise", type(e), str(e))
    return ("ok", v)


def _same_cell(a, b):
    return type(a) is type(b) and a._tc is b._tc and a._parent is b._parent


def same(x, y):
    """True when two outcomes are the same: equal exception type and message, or the same element(s) with the same
    parent, as lists of equal length in which the same entries share one _Cell object."""
    if x[0] != y[0]:
        return False
    if x[0] == "raise":
        return x[1] is y[1] and x[2] == y[2]
    a, b = x[1], y[1]
    if type(a) is not type(b):
        return False
    if isinstance(a, list):
        if len(a) != len(b) or not all(_same_cell(p, q) for p, q in zip(a, b)):
            return False
        return [next(j for j, z in enumerate(a) if z is p) for p in a] == \
               [next(j for j, z in enumerate(b) if z is q) for q in b]
    return _same_cell(a, b)


def _xml_table(doc, rows_xml, cols):
    grid = "".join('<w:gridCol w:w="1000"/>' for _ in range(cols))
    tbl = parse_xml(f"<w:tbl {nsdecls('w')}><w:tblPr/><w:tblGrid>{grid}</w:tblGrid>{rows_xml}</w:tbl>")
    doc.element.body.append(tbl)
    return Table(tbl, doc._body)


def _tc(span=1, vmerge=None):
    pr = ""
    if span != 1:
        pr += f'<w:gridSpan w:val="{span}"/>'
    if vmerge is not None:
        pr += "<w:vMerge/>" if vmerge == "" else f'<w:vMerge w:val="{vmerge}"/>'
    return f"<w:tc><w:tcPr>{pr}</w:tcPr><w:p/></w:tc>" if pr else "<w:tc><w:p/></w:tc>"


def sample_tables():
    """Small tables covering the shapes the package handles itself and the shapes it hands to python-docx."""
    doc = Document()
    out = []
    t = doc.add_table(rows=3, cols=4)
    out.append(t)
    t = doc.add_table(rows=5, cols=4)
    t.cell(0, 0).merge(t.cell(1, 1))
    t.cell(2, 2).merge(t.cell(2, 3))
    t.cell(3, 1).merge(t.cell(4, 3))
    out.append(t)
    t = doc.add_table(rows=2, cols=3)
    t.add_row()
    t.cell(1, 0).merge(t.cell(2, 0))
    out.append(t)
    row = "<w:tr>{}</w:tr>"
    # a short first row: entries of later rows shift in python-docx's list
    out.append(_xml_table(doc, row.format(_tc() * 2) + row.format(_tc() * 3) * 2, 3))
    # gridBefore / gridAfter with short rows
    out.append(_xml_table(doc, row.format(_tc() * 3)
                          + '<w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>' + _tc() * 2 + "</w:tr>"
                          + '<w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr>' + _tc() * 2 + "</w:tr>", 3))
    # a merge continued in the first row (python-docx raises for every index)
    out.append(_xml_table(doc, row.format(_tc(vmerge="") + _tc()) + row.format(_tc() * 2), 2))
    # vertical merge across a horizontal span, written by hand
    out.append(_xml_table(doc, row.format(_tc(2, "restart") + _tc()) + row.format(_tc(2, "continue") + _tc())
                          + row.format(_tc() * 3), 3))
    # a span value python-docx cannot read as a whole number; and no rows at all
    out.append(_xml_table(doc, row.format('<w:tc><w:tcPr><w:gridSpan w:val="2.0"/></w:tcPr><w:p/></w:tc>' + _tc())
                          + row.format(_tc() * 3), 3))
    out.append(_xml_table(doc, "", 2))
    return out


def differences(tables=None):
    """List of differences between the module functions and python-docx's methods (empty list: identical)."""
    found = []
    tables = sample_tables() if tables is None else tables
    for k, t in enumerate(tables):
        nr, nc = len(t._tbl.tr_lst), len(t._tbl.tblGrid.gridCol_lst)
        for r in range(-nr - 1, nr + 2):
            for c in range(-nc - 1, nc + 2):
                if not same(outcome(_core.LIBRARY_CELL, t, r, c), outcome(_core.cell, t, r, c)):
                    found.append(f"table {k}: cell({r}, {c})")
        for r in range(-nr - 1, nr + 2):
            if not same(outcome(_core.LIBRARY_ROW_CELLS, t, r), outcome(_core.row_cells, t, r)):
                found.append(f"table {k}: row_cells({r})")
        for c in range(-nc - 1, nc + 2):
            if not same(outcome(_core.LIBRARY_COLUMN_CELLS, t, c), outcome(_core.column_cells, t, c)):
                found.append(f"table {k}: column_cells({c})")
    return found
