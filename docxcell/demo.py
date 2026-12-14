"""python -m docxcell.demo: same cells as python-docx, and the time it takes, on this machine.

Part 1  identity: random tables with fixed seeds (horizontal and vertical merges, added rows and columns); every
        cell through python-docx and through docxcell; prints how many were compared and how many differed.
Part 2  read loop: `table.cell(r, c).text` over every cell of 4-column tables with 50, 100, 200 and 400 rows, with
        python-docx and with docxcell.cell; one timed run each.
Part 3  fill loop: two new documents with a 200-row, 4-column table, every cell filled with
        `table.cell(r, c).text = ...`, one with python-docx as installed and one after docxcell.install(); the two
        saved word/document.xml files are compared byte for byte.
Optional: --merged runs part 2 on tables with a merged 3 x 2 block every 20 rows; --access-patterns times other
ways of reaching cells at 100, 200 and 400 rows.
Exit code 1 if any cell differs or the two documents are not identical, else 0.
"""
import argparse
import io
import platform
import random
import sys
import time
import zipfile
from importlib.metadata import version

from docx import Document
from docx.shared import Inches

import docxcell
from docxcell import _core
from docxcell._selftest import outcome, same

DEFAULT_ROWS = (50, 100, 200, 400)
DEFAULT_COLS = 4
DEFAULT_FILL_ROWS = 200
DEFAULT_SEED = 0
IDENTITY_TABLES = 300
IDENTITY_MAX_ROWS = 12
IDENTITY_MAX_COLS = 8
ACCESS_ROWS = (100, 200, 400)


def versions_line():
    return (f"docxcell {docxcell.__version__} | python-docx {version('python-docx')} | lxml {version('lxml')} | "
            f"Python {platform.python_version()} | {platform.system()} {platform.machine()}")


def random_table(doc, rng):
    """A random table: 1-12 rows x 1-8 columns, up to 6 merge attempts, sometimes a row or column added."""
    rows, cols = rng.randint(1, IDENTITY_MAX_ROWS), rng.randint(1, IDENTITY_MAX_COLS)
    t = doc.add_table(rows=rows, cols=cols)
    for _ in range(rng.randint(0, 6)):
        kind = rng.random()
        if kind < 0.1:
            t.add_row()
        elif kind < 0.2:
            t.add_column(Inches(1))
        else:
            n_r, n_c = len(t.rows), len(t.columns)
            r0, c0 = rng.randrange(n_r), rng.randrange(n_c)
            r1, c1 = rng.randrange(n_r), rng.randrange(n_c)
            try:
                t.cell(r0, c0).merge(t.cell(r1, c1))
            except Exception:                                   # noqa: BLE001 - python-docx refuses some shapes
                pass
    return t


def part1(n_tables, seed):
    """Returns (cells compared, cell mismatches, row/column lists compared, list mismatches)."""
    rng = random.Random(seed)
    doc = Document()
    cells = bad = lists = bad_lists = 0
    for _ in range(n_tables):
        t = random_table(doc, rng)
        n_r, n_c = len(t.rows), len(t.columns)
        for r in range(n_r):
            for c in range(n_c):
                cells += 1
                bad += not same(outcome(_core.LIBRARY_CELL, t, r, c), outcome(docxcell.cell, t, r, c))
        for r in range(n_r):
            lists += 1
            bad_lists += not same(outcome(_core.LIBRARY_ROW_CELLS, t, r), outcome(docxcell.row_cells, t, r))
        for c in range(n_c):
            lists += 1
            bad_lists += not same(outcome(_core.LIBRARY_COLUMN_CELLS, t, c), outcome(docxcell.column_cells, t, c))
    return cells, bad, lists, bad_lists


def filled_table(rows, cols, merged=False):
    """A table with text in every cell; with merged=True, every 20 rows a 3-row x 2-column block is merged."""
    doc = Document()
    t = doc.add_table(rows=rows, cols=cols)
    for i, row in enumerate(t.rows):
        for j, c in enumerate(row.cells):
            c.text = f"r{i}c{j}"
    if merged and cols >= 2:
        for k in range(0, rows - 2, 20):
            t.cell(k, 0).merge(t.cell(k + 2, 1))
    return t


def part2_one(rows, cols, merged=False):
    """Returns (python-docx seconds, docxcell seconds, all cells identical)."""
    t = filled_table(rows, cols, merged)
    t0 = time.perf_counter()
    a = [t.cell(r, c) for r in range(rows) for c in range(cols)]
    a_text = [x.text for x in a]
    t_lib = time.perf_counter() - t0
    t0 = time.perf_counter()
    b = [docxcell.cell(t, r, c) for r in range(rows) for c in range(cols)]
    b_text = [x.text for x in b]
    t_ours = time.perf_counter() - t0
    ok = a_text == b_text and all(x._tc is y._tc and x._parent is y._parent for x, y in zip(a, b))
    return t_lib, t_ours, ok


def fill(rows, cols):
    doc = Document()
    t = doc.add_table(rows=rows, cols=cols)
    t0 = time.perf_counter()
    for r in range(rows):
        for c in range(cols):
            t.cell(r, c).text = f"row {r}, column {c}"
    took = time.perf_counter() - t0
    buf = io.BytesIO()
    doc.save(buf)
    with zipfile.ZipFile(buf) as z:
        return took, z.read("word/document.xml")


def part3(rows, cols):
    """Returns (python-docx seconds, docxcell seconds, document.xml byte-identical)."""
    was = docxcell.is_installed()
    docxcell.uninstall()
    try:
        t_lib, xml_lib = fill(rows, cols)
        with docxcell.patched():
            t_ours, xml_ours = fill(rows, cols)
    finally:
        if was:
            docxcell.install()
    return t_lib, t_ours, xml_lib == xml_ours


# -- other access patterns ------------------------------------------------------------------------------------------
def _p_cell(t, rows, cols):
    return [t.cell(r, c).text for r in range(rows) for c in range(cols)]


def _p_rows_iter(t, rows, cols):
    return [c.text for row in t.rows for c in row.cells]


def _p_rows_index(t, rows, cols):
    return [t.rows[r].cells[c].text for r in range(rows) for c in range(cols)]


def _p_row_cells(t, rows, cols):
    out = []
    for r in range(rows):
        out += [c.text for c in t.row_cells(r)]
    return out


def _p_column_cells(t, rows, cols):
    return [c.text for k in range(cols) for c in t.column_cells(k)]


def _p_columns(t, rows, cols):
    return [c.text for k in range(cols) for c in t.columns[k].cells]


def _p_add_row(rows, cols):
    doc = Document()
    t = doc.add_table(rows=1, cols=cols)
    for k, c in enumerate(t.rows[0].cells):
        c.text = f"head {k}"
    t0 = time.perf_counter()
    for r in range(rows - 1):
        row_cells = t.add_row().cells
        for k in range(cols):
            row_cells[k].text = f"r{r}c{k}"
    return time.perf_counter() - t0


PATTERNS = (
    ("table.cell(r, c)", _p_cell),
    ("for row in table.rows: for cell in row.cells", _p_rows_iter),
    ("table.rows[r].cells[c]", _p_rows_index),
    ("table.row_cells(r)", _p_row_cells),
    ("table.column_cells(c)", _p_column_cells),
    ("table.columns[c].cells", _p_columns),
    ("row_cells = table.add_row().cells", None),
)


def access_patterns(sizes, cols):
    was = docxcell.is_installed()
    docxcell.uninstall()
    print(f"Other access patterns, {cols} columns, every cell once, one timed run each; seconds at "
          + " / ".join(str(s) for s in sizes) + " rows")
    try:
        for name, fn in PATTERNS:
            res = {}
            for mode in ("python-docx", "installed"):
                times = []
                for rows in sizes:
                    if mode == "installed":
                        docxcell.install()
                    try:
                        if fn is None:
                            times.append(_p_add_row(rows, cols))
                        else:
                            t = filled_table(rows, cols)
                            t0 = time.perf_counter()
                            fn(t, rows, cols)
                            times.append(time.perf_counter() - t0)
                    finally:
                        docxcell.uninstall()
                res[mode] = times
            a, b = res["python-docx"], res["installed"]
            growth = a[-1] / a[0] if a[0] > 0 else float("inf")
            print(f"  {name:46s} python-docx " + " / ".join(f"{x:.3f}" for x in a)
                  + f" (x{growth:.1f} from {sizes[0]} to {sizes[-1]} rows); with install() "
                  + " / ".join(f"{x:.3f}" for x in b), flush=True)
    finally:
        if was:
            docxcell.install()


def parse_args(argv):
    p = argparse.ArgumentParser(prog="python -m docxcell.demo", description=__doc__.split("\n")[0])
    p.add_argument("--rows", help="comma-separated row counts for part 2 (default 50,100,200,400) and for "
                                  "--access-patterns (default 100,200,400)")
    p.add_argument("--cols", type=int, default=DEFAULT_COLS, help="columns in parts 2 and 3 (default 4)")
    p.add_argument("--fill-rows", type=int, default=DEFAULT_FILL_ROWS, help="rows in part 3 (default 200)")
    p.add_argument("--seed", type=int, default=DEFAULT_SEED, help="seed of the random tables in part 1 (default 0)")
    p.add_argument("--tables", type=int, default=IDENTITY_TABLES, help="random tables in part 1 (default 300)")
    p.add_argument("--merged", action="store_true", help="part 2 on tables with a merged 3 x 2 block every 20 rows")
    p.add_argument("--skip-identity", action="store_true", help="skip part 1")
    p.add_argument("--skip-read", action="store_true", help="skip part 2")
    p.add_argument("--skip-fill", action="store_true", help="skip part 3")
    p.add_argument("--access-patterns", action="store_true", help="also time other ways of reaching cells")
    a = p.parse_args(argv)
    if a.rows is not None:
        try:
            a.rows = tuple(int(x) for x in a.rows.split(","))
        except ValueError:
            p.error("--rows takes comma-separated whole numbers, e.g. 50,100,200")
        if not a.rows or min(a.rows) < 1:
            p.error("--rows: every row count must be at least 1")
    if a.cols < 1 or a.fill_rows < 1 or a.tables < 0:
        p.error("--cols and --fill-rows must be at least 1, --tables at least 0")
    return a


def main(argv=None):
    a = parse_args(sys.argv[1:] if argv is None else argv)
    start = time.perf_counter()
    print(versions_line())
    failed = False
    if not a.skip_identity:
        cells, bad, lists, bad_lists = part1(a.tables, a.seed)
        print(f"Part 1  identity: {a.tables} random tables (seed {a.seed}; 1-{IDENTITY_MAX_ROWS} rows x "
              f"1-{IDENTITY_MAX_COLS} columns; merges, added rows and columns)")
        print(f"  {cells} cells through table.cell and docxcell.cell: {bad} mismatches")
        print(f"  {lists} rows and columns through row_cells / column_cells: {bad_lists} mismatches")
        failed |= bool(bad or bad_lists)
    if not a.skip_read:
        print(f"Part 2  read loop: table.cell(r, c).text over every cell, {a.cols} columns, one timed run each"
              + ("; a merged 3 x 2 block every 20 rows" if a.merged else ""))
        for rows in (a.rows or DEFAULT_ROWS):
            t_lib, t_ours, ok = part2_one(rows, a.cols, a.merged)
            print(f"  {rows:5d} rows: python-docx {t_lib:8.3f} s, docxcell {t_ours:7.4f} s, "
                  f"{t_lib / t_ours:6.1f}x; {rows * a.cols} cells identical: {'yes' if ok else 'NO'}", flush=True)
            failed |= not ok
    if not a.skip_fill:
        t_lib, t_ours, same_xml = part3(a.fill_rows, a.cols)
        print(f"Part 3  fill loop: table.cell(r, c).text = ... over {a.fill_rows} rows x {a.cols} columns")
        print(f"  python-docx {t_lib:.3f} s, after docxcell.install() {t_ours:.4f} s, {t_lib / t_ours:.1f}x; "
              f"saved word/document.xml byte-identical: {'yes' if same_xml else 'NO'}")
        failed |= not same_xml
    if a.access_patterns:
        access_patterns(a.rows or ACCESS_ROWS, a.cols)
    print(f"Result: {'DIFFERENCES FOUND' if failed else 'all identical'}; "
          f"total wall time {time.perf_counter() - start:.1f} s")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
