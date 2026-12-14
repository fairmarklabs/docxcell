"""Cell lookups that return what python-docx's own `Table.cell`, `Table.row_cells` and `Table.column_cells` return.

How python-docx answers `table.cell(r, c)`: it lays every `w:tc` element of the table, row after row, into one flat
list, one entry per grid column the cell spans (a cell that continues a vertical merge takes the entry one table
width earlier), and returns entry `c + r * columns`. Building that list touches every cell of the table, on every
call.

What this module does instead: it reads only the row that holds the wanted entry (and the rows above it when a
vertical merge has to be followed). Two facts make that equal to the flat list, and both are checked on every call,
inside libxml2, before the row is used:

1. the rows above the wanted row fill exactly `r * columns` entries of the flat list, so entry `c + r * columns`
   really lies in row `r`;
2. nothing in the table would make python-docx raise while it builds the list: every span value it reads (first
   `w:tcPr`, first `w:gridSpan`, attribute `w:val`) is written as a plain whole number from 1 to the column count,
   and no cell among the first `columns` entries continues a vertical merge.

If either fact does not hold, or an index is not a plain `int`, or anything else is unusual, the call is handed to
python-docx's own method, so its exact result or exception comes back. Nothing is cached between calls.
"""
from lxml import etree

from docx.table import Table, _Cell

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS = {"w": W}
_CONTINUE = "continue"

# python-docx's own methods, taken from the class when this module is first imported. They are the truth the
# fast functions are tested against, and what every call falls back to.
LIBRARY_CELL = Table.__dict__["cell"]
LIBRARY_ROW_CELLS = Table.__dict__["row_cells"]
LIBRARY_COLUMN_CELLS = Table.__dict__["column_cells"]

# Any w:gridSpan in any w:tcPr two levels below the table: every span python-docx reads, and possibly more (then
# the span-aware check runs, which reads exactly the spans python-docx reads).
_HAS_SPAN = etree.XPath("boolean(*/*/w:tcPr/w:gridSpan)", namespaces=_NS)

# Row number $n (1-based), returned only if the rows above it hold exactly $t cells (tables without any span).
_ROW_IF_PLAIN = etree.XPath("w:tr[$n][count(preceding-sibling::w:tr/w:tc) = $t]", namespaces=_NS)

# Tables with spans. python-docx reads a cell's span from its first w:tcPr child, first w:gridSpan child, attribute
# w:val, with int(). The row is returned only if (a) every such value in the table is written as a plain whole
# number from 1 to $cols (int() reads it, and nothing makes the list huge), and (b) the rows above it fill exactly
# $t entries: every cell counts 1, plus its span minus 1.
_FIRST_SPAN = "w:tc/w:tcPr[1]/w:gridSpan[1]"
_ROW_IF_SPANNED = etree.XPath(
    "w:tr[$n]"
    "[not(../w:tr/" + _FIRST_SPAN + "[not(@w:val) or string(number(@w:val)) != @w:val"
    " or @w:val < 1 or @w:val > $cols])]"
    "[count(preceding-sibling::w:tr/w:tc)"
    " + sum(preceding-sibling::w:tr/" + _FIRST_SPAN + "/@w:val)"
    " - count(preceding-sibling::w:tr/" + _FIRST_SPAN + ") = $t]",
    namespaces=_NS)
_FIRST_ROW = etree.XPath("w:tr[1]", namespaces=_NS)


class _Plan:
    """What one call found out about the table; `None` from `_plan` means: hand the call to python-docx."""
    __slots__ = ("tbl", "cols", "spans")

    def __init__(self, tbl, cols, spans):
        self.tbl, self.cols, self.spans = tbl, cols, spans


def _plan(table):
    if type(table) is not Table:
        return None
    tbl = table._tbl
    cols = len(tbl.tblGrid.gridCol_lst)
    if cols < 1:
        return None
    spans = _HAS_SPAN(tbl)
    # The first `cols` entries: python-docx raises while building the list if one of them continues a merge.
    first = _FIRST_ROW(tbl)
    if not first:
        return None
    pos = 0
    for tc in first[0].tc_lst:
        if pos >= cols:
            break
        if tc.vMerge == _CONTINUE:
            return None
        pos += tc.grid_span if spans else 1
    if pos < cols:
        return None
    return _Plan(tbl, cols, spans)


def _row(plan, r):
    """Row element `r` (0-based) if the rows above it fill exactly r * cols entries, else None."""
    if plan.spans:
        found = _ROW_IF_SPANNED(plan.tbl, n=r + 1, t=r * plan.cols, cols=plan.cols)
    else:
        found = _ROW_IF_PLAIN(plan.tbl, n=r + 1, t=r * plan.cols)
    return found[0] if found else None


def _entry(plan, r, c):
    """The w:tc element at flat entry r * cols + c (0 <= c < cols), as python-docx's list holds it, or None."""
    spans = plan.spans
    while True:
        tr = _row(plan, r)
        if tr is None:
            return None
        pos = 0
        for tc in tr.tc_lst:
            pos += tc.grid_span if spans else 1
            if c < pos:
                break
        else:
            return None                      # the entry lies beyond this row: a short row; not handled here
        if tc.vMerge != _CONTINUE:
            return tc
        if r == 0:
            return None
        r -= 1                               # python-docx takes the entry one table width earlier


def _row_entries(plan, r):
    """The w:tc elements of flat entries r * cols ... r * cols + cols - 1, or None."""
    tr = _row(plan, r)
    if tr is None:
        return None
    out = []
    spans = plan.spans
    cols = plan.cols
    for tc in tr.tc_lst:
        n = tc.grid_span if spans else 1
        for _ in range(n):
            if len(out) == cols:
                break
            if tc.vMerge == _CONTINUE:
                if r == 0:
                    return None
                above = _entry(plan, r - 1, len(out))
                if above is None:
                    return None
                out.append(above)
            else:
                out.append(tc)
    if len(out) < cols:
        return None
    return out


def _cells(tcs, table):
    """One _Cell per distinct element, shared where the element repeats, as python-docx does within one call."""
    made = {}
    out = []
    for tc in tcs:
        cell = made.get(tc)
        if cell is None:
            cell = made[tc] = _Cell(tc, table)
        out.append(cell)
    return out


def _is_int(x):
    return type(x) is int


def cell(table, row_idx, col_idx):
    """Same result as python-docx's ``table.cell(row_idx, col_idx)``, without building the whole cell list.

    Returns a ``_Cell`` around the same ``w:tc`` element python-docx returns, with the table as parent. Any index or
    table this module does not handle itself (negative or out-of-range indexes, non-int indexes, unusual table
    structure) goes to python-docx's own method, so its result or exception is returned unchanged.
    """
    if _is_int(row_idx) and _is_int(col_idx) and row_idx >= 0 and 0 <= col_idx:
        try:
            plan = _plan(table)
            if plan is not None:
                r, c = divmod(col_idx + row_idx * plan.cols, plan.cols)
                tc = _entry(plan, r, c)
                if tc is not None:
                    return _Cell(tc, table)
        except Exception:
            pass
    return LIBRARY_CELL(table, row_idx, col_idx)


def row_cells(table, row_idx):
    """Same result as python-docx's ``table.row_cells(row_idx)``: one ``_Cell`` per grid column of that row."""
    if _is_int(row_idx) and row_idx >= 0:
        try:
            plan = _plan(table)
            if plan is not None:
                tcs = _row_entries(plan, row_idx)
                if tcs is not None:
                    return _cells(tcs, table)
        except Exception:
            pass
    return LIBRARY_ROW_CELLS(table, row_idx)


def _flat_elements(table):
    """python-docx's flat list, but holding the w:tc elements instead of new _Cell objects; None if python-docx
    would raise while building it, or a span is larger than the table is wide."""
    tbl = table._tbl
    cols = len(tbl.tblGrid.gridCol_lst)
    if cols < 1:
        return None
    flat = []
    for tr in tbl.tr_lst:
        for tc in tr.tc_lst:
            span = tc.grid_span
            if span > cols:
                return None
            if tc.vMerge == _CONTINUE:
                for _ in range(span):
                    if len(flat) < cols:
                        return None
                    flat.append(flat[-cols])
            else:
                flat.extend([tc] * span)
    return flat, cols


def column_cells(table, column_idx):
    """Same result as python-docx's ``table.column_cells(column_idx)``: one ``_Cell`` per row.

    python-docx builds its cell list once per call here, so its own method is already linear in the table size;
    this one builds the same list of elements in one pass without making a ``_Cell`` for every entry.
    """
    if _is_int(column_idx) and column_idx >= 0 and type(table) is Table:
        try:
            got = _flat_elements(table)
            if got is not None:
                flat, cols = got
                return _cells([flat[i] for i in range(column_idx, len(flat), cols)], table)
        except Exception:
            pass
    return LIBRARY_COLUMN_CELLS(table, column_idx)
