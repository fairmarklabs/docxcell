"""Shared helpers for the tests: python-docx's own methods are the truth; tables of many shapes are made here.

The comparison below is written separately from the one inside the package, so a mistake in one does not hide a
mistake in the other.
"""
import io
import os
import random
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from docx import Document  # noqa: E402
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches
from docx.table import Table

from docxcell import _core

LIB = {"cell": _core.LIBRARY_CELL, "row_cells": _core.LIBRARY_ROW_CELLS, "column_cells": _core.LIBRARY_COLUMN_CELLS}


def call(fn, *args):
    try:
        return True, fn(*args)
    except Exception as e:                                          # noqa: BLE001 - compared below
        return False, (type(e), str(e))


def _cell_eq(a, b):
    return type(a).__name__ == "_Cell" and type(b).__name__ == "_Cell" and a._tc is b._tc and a._parent is b._parent


def check(testcase, name, table, *args):
    """Assert that docxcell.<name>(table, *args) gives what python-docx's own Table.<name> gives."""
    import docxcell
    ok_a, a = call(LIB[name], table, *args)
    ok_b, b = call(getattr(docxcell, name), table, *args)
    where = f"{name}{args}"
    testcase.assertEqual(ok_a, ok_b, f"{where}: python-docx {'returned' if ok_a else 'raised'} {a!r}, docxcell {b!r}")
    if not ok_a:
        testcase.assertIs(a[0], b[0], where)
        testcase.assertEqual(a[1], b[1], where)
        return
    if name == "cell":
        testcase.assertTrue(_cell_eq(a, b), where)
        return
    testcase.assertIsInstance(b, list, where)
    testcase.assertEqual(len(a), len(b), where)
    for x, y in zip(a, b):
        testcase.assertTrue(_cell_eq(x, y), where)
    # entries that share one _Cell object in python-docx's list share one in docxcell's, and no others
    testcase.assertEqual([[i for i, z in enumerate(a) if z is x] for x in a],
                         [[i for i, z in enumerate(b) if z is y] for y in b], where)


def check_all(testcase, table, band=2):
    """Every valid index and a band of invalid ones around the table, for all three functions."""
    nr, nc = len(table._tbl.tr_lst), len(table._tbl.tblGrid.gridCol_lst)
    for r in range(-band, nr + band):
        for c in range(-band, nc + band):
            check(testcase, "cell", table, r, c)
        check(testcase, "row_cells", table, r)
    for c in range(-band, nc + band):
        check(testcase, "column_cells", table, c)
    return (nr + 2 * band) * (nc + 2 * band)


def random_docx_table(doc, rng, max_rows=7, max_cols=6):
    """A table made with python-docx's own API: random size, merges via cell.merge, rows and columns added."""
    t = doc.add_table(rows=rng.randint(1, max_rows), cols=rng.randint(1, max_cols))
    for _ in range(rng.randint(0, 6)):
        k = rng.random()
        if k < 0.12:
            t.add_row()
        elif k < 0.22:
            t.add_column(Inches(0.5))
        else:
            n_r, n_c = len(t.rows), len(t.columns)
            try:
                t.cell(rng.randrange(n_r), rng.randrange(n_c)).merge(t.cell(rng.randrange(n_r), rng.randrange(n_c)))
            except Exception:                                       # noqa: BLE001 - not every rectangle merges
                pass
    return t


ODD_SPANS = ["0", "-1", "2.0", " 2", "x", None, "+2", "02", "1"]


def _tc_xml(rng, cols, odd, first_row):
    """One w:tc. `odd` is the chance of each unusual feature; a merge is continued in the first row only rarely,
    because python-docx then raises for every index of the table."""
    pr = []
    u = rng.random()
    if u < 0.25:
        pr.append(f'<w:gridSpan w:val="{rng.randint(2, 3)}"/>')
    elif u < 0.25 + odd:
        v = rng.choice(ODD_SPANS + [str(cols + 1), str(cols + 3)])
        pr.append("<w:gridSpan/>" if v is None else f'<w:gridSpan w:val="{v}"/>')
    if rng.random() < odd:
        pr.append('<w:gridSpan w:val="2"/>')                        # a second gridSpan element
    u = rng.random()
    if first_row and u < 0.25 and rng.random() > odd:
        u = 1.0
    if u < 0.12:
        pr.append("<w:vMerge/>")
    elif u < 0.22:
        pr.append('<w:vMerge w:val="continue"/>')
    elif u < 0.30:
        pr.append('<w:vMerge w:val="restart"/>')
    elif u < 0.30 + odd:
        pr.append('<w:vMerge w:val="sideways"/>')
    body = "<w:p/>"
    if rng.random() < 0.03:
        body = nested_table_xml(rng) + "<w:p/>"
    second = '<w:tcPr><w:gridSpan w:val="3"/></w:tcPr>' if rng.random() < odd else ""
    tc = f"<w:tc><w:tcPr>{''.join(pr)}</w:tcPr>{second}{body}</w:tc>"
    if rng.random() < odd:
        tc = f"<w:sdt><w:sdtContent>{tc}</w:sdtContent></w:sdt>"   # a cell python-docx does not see
    return tc, _span_value(pr)


def _span_value(pr):
    for p in pr:
        if p.startswith("<w:gridSpan"):
            try:
                return max(1, int(p.split('"')[1]))
            except (IndexError, ValueError):
                return 1
    return 1


def nested_table_xml(rng):
    rows = "".join("<w:tr>" + "<w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr><w:p/></w:tc>" * rng.randint(1, 2)
                   + "</w:tr>" for _ in range(rng.randint(1, 2)))
    return f'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="500"/><w:gridCol w:w="500"/></w:tblGrid>{rows}</w:tbl>'


def table_from_rows(doc, rows_xml, cols):
    grid = "".join('<w:gridCol w:w="1000"/>' for _ in range(cols))
    tbl = parse_xml(f"<w:tbl {nsdecls('w')}><w:tblPr/><w:tblGrid>{grid}</w:tblGrid>{''.join(rows_xml)}</w:tbl>")
    doc.element.body.append(tbl)
    return Table(tbl, doc._body)


def random_odd_table(doc, rng):
    """A table written as XML: short and long rows, gridBefore/gridAfter, spans (also values python-docx cannot
    read), vertical merges (also in the first row), nested tables, cells inside w:sdt, no rows, no grid columns."""
    cols = rng.choice([0, 1, 2, 3, 3, 4, 4, 5])
    n_rows = rng.choice([0, 1, 2, 3, 4, 5, 6])
    regular = rng.random() < 0.5                                  # half of them: every row exactly full
    odd = rng.choice([0.0, 0.0, 0.01, 0.03, 0.1])
    rows = []
    for i in range(n_rows):
        trpr = []
        if rng.random() < 0.15:
            trpr.append(f'<w:gridBefore w:val="{rng.randint(1, 2)}"/>')
        if rng.random() < 0.15:
            trpr.append(f'<w:gridAfter w:val="{rng.randint(1, 2)}"/>')
        target = max(0, cols + (0 if regular else rng.choice([0, 0, 0, -1, 1, -2])))
        tcs, n = [], 0
        while n < target:
            xml, span = _tc_xml(rng, cols, odd, i == 0)
            if regular and n + span > target:
                xml, span = "<w:tc><w:p/></w:tc>", 1
            tcs.append(xml)
            n += span
        pr = f"<w:trPr>{''.join(trpr)}</w:trPr>" if trpr else ""
        rows.append(f"<w:tr>{pr}{''.join(tcs)}</w:tr>")
    return table_from_rows(doc, rows, cols)


def round_trip(doc):
    """Save a document to memory and load it again with python-docx."""
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return Document(buf)


def rng_for(seed):
    return random.Random(seed)
