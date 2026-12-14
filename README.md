# docxcell

Reading every cell of a 400-row x 4-column table through `table.cell(r, c)` took 17.907 s with python-docx 1.2.0
and 0.4113 s with docxcell; 5 runs of the command gave 43.5x to 55.3x. Filling a 200-row x 4-column table with
`table.cell(r, c).text = ...` took 6.105 s with python-docx and 0.1148 s after `docxcell.install()`, 38.0x to 53.2x
in the same 5 runs, and the two saved documents had byte-identical `word/document.xml`. Every cell came back as the
same element python-docx returns.

Measured with Python 3.13.15, lxml 6.1.3 and python-docx 1.2.0 on one Windows PC whose other load was not
controlled; one timed run of each loop per command. Figures are statements about these runs, not promises.

```
pip install git+https://github.com/fairmarklabs/docxcell
python -m docxcell.demo        # 36.0 to 38.8 s in the 5 runs below
```

The command compares docxcell with python-docx on 300 random tables with merged cells, times the read loop at 50,
100, 200 and 400 rows and the fill loop at 200 rows, and exits with code 1 if any cell or the two documents differ.
Run 1 printed:

```
docxcell 0.1.0 | python-docx 1.2.0 | lxml 6.1.3 | Python 3.13.15 | Windows AMD64
Part 1  identity: 300 random tables (seed 0; 1-12 rows x 1-8 columns; merges, added rows and columns)
  10175 cells through table.cell and docxcell.cell: 0 mismatches
  3564 rows and columns through row_cells / column_cells: 0 mismatches
Part 2  read loop: table.cell(r, c).text over every cell, 4 columns, one timed run each
     50 rows: python-docx    0.239 s, docxcell  0.0152 s,   15.7x; 200 cells identical: yes
    100 rows: python-docx    1.045 s, docxcell  0.0370 s,   28.3x; 400 cells identical: yes
    200 rows: python-docx    4.529 s, docxcell  0.1381 s,   32.8x; 800 cells identical: yes
    400 rows: python-docx   17.907 s, docxcell  0.4113 s,   43.5x; 1600 cells identical: yes
Part 3  fill loop: table.cell(r, c).text = ... over 200 rows x 4 columns
  python-docx 6.105 s, after docxcell.install() 0.1148 s, 53.2x; saved word/document.xml byte-identical: yes
Result: all identical; total wall time 38.8 s
```

All 5 runs (same command, same PC):

| run | ratio 50 rows | ratio 100 rows | ratio 200 rows | 400 rows: python-docx s | docxcell s | ratio | fill: python-docx s | docxcell s | ratio | wall s |
|---|---|---|---|---|---|---|---|---|---|---|
| 1 | 15.7x | 28.3x | 32.8x | 17.907 | 0.4113 | 43.5x | 6.105 | 0.1148 | 53.2x | 38.8 |
| 2 | 16.8x | 27.0x | 41.1x | 17.295 | 0.3409 | 50.7x | 4.999 | 0.1225 | 40.8x | 36.7 |
| 3 | 17.9x | 28.5x | 47.6x | 17.525 | 0.3369 | 52.0x | 4.351 | 0.1144 | 38.0x | 37.1 |
| 4 | 17.2x | 32.0x | 41.0x | 17.485 | 0.3161 | 55.3x | 4.663 | 0.1176 | 39.7x | 36.3 |
| 5 | 16.9x | 26.9x | 42.4x | 17.063 | 0.3341 | 51.1x | 4.801 | 0.1160 | 41.4x | 36.0 |

## Why

`Table.cell(r, c)` in python-docx 1.2.0 builds the list of every cell of the whole table, then returns one entry. The
answer is right; the cost is the list. A loop over all cells with `table.cell(r, c)`, the usual way to fill a table,
therefore does work proportional to the number of cells squared: 4 times the rows took 16.1 times as long (table
under "Other ways of reaching cells"). `Table.row_cells(r)` works the same way.

## Usage

```python
from docx import Document
import docxcell

doc = Document()
table = doc.add_table(rows=3, cols=3)
table.cell(0, 0).merge(table.cell(1, 1))
table.cell(0, 0).text = "merged"

print(docxcell.cell(table, 1, 1).text)                          # merged
print(docxcell.cell(table, 1, 1)._tc is table.cell(0, 0)._tc)   # True
print(len(docxcell.row_cells(table, 2)))                        # 3
print([c.text for c in docxcell.column_cells(table, 1)])        # ['merged', 'merged', '']
```

`docxcell.cell(table, r, c)`, `docxcell.row_cells(table, r)` and `docxcell.column_cells(table, c)` return what
`table.cell(r, c)`, `table.row_cells(r)` and `table.column_cells(c)` return: a `_Cell` around the same `w:tc`
element, with the table as its parent; lists of the same length in which the same entries share one `_Cell` object;
and for an index python-docx rejects, the same exception type and message.

To make python-docx itself use them, in the running process only:

```python
from docx import Document
import docxcell

docxcell.install()            # compares itself with python-docx first; patches Table only if all is the same
doc = Document()
table = doc.add_table(rows=200, cols=4)
for r in range(200):
    for c in range(4):
        table.cell(r, c).text = f"{r},{c}"
print(table.cell(199, 3).text)       # 199,3
docxcell.uninstall()                 # python-docx's own three methods are back
print(docxcell.is_installed())       # False

with docxcell.patched():             # installed inside the block only
    print(docxcell.is_installed())   # True
print(docxcell.is_installed())       # False
```

`install()` replaces `Table.cell`, `Table.row_cells` and `Table.column_cells`; nothing is written to disk. Calling it
twice does nothing; `uninstall()` puts back the exact function objects python-docx defined.

## What it does, and why the answers are the same

python-docx lays every `w:tc` element of the table, row after row, into one list, one entry per grid column the
cell spans; a cell that continues a vertical merge takes the entry one table width earlier. `table.cell(r, c)` is
entry `c + r * columns` of that list.

docxcell reads only row `r` (and the rows above it when a vertical merge has to be followed). That gives the same
entry when two facts hold, and both are checked on every call, inside libxml2, before the row is used:

1. the rows above row `r` fill exactly `r * columns` entries of python-docx's list, so the entry lies in row `r`;
2. nothing in the table would make python-docx raise while building the list: every span value it reads is written
   as a plain whole number from 1 to the column count, and no cell among the first `columns` entries continues a
   vertical merge.

If a fact does not hold, the index is not a plain non-negative `int`, the table is a subclass of `Table`, or anything
unexpected happens, the call goes to python-docx's own method, so its result or exception comes back unchanged.
`row_cells(r)` works like `cell` on one row. `column_cells(c)` builds the same list python-docx builds, but of
elements, in one pass, and makes a `_Cell` only for the entries it returns.

- **No cache.** Every call reads the table as it is at that moment, so rows added, cells merged or row elements
  removed between two calls are seen by the second call.
- **Self-test.** `install()` first runs all three functions against python-docx's own methods on 9 small tables
  (merged cells, short rows, `gridBefore`/`gridAfter`, a merge continued in the first row, a span value python-docx
  cannot read, no rows), at every index in and around each table. On any difference it raises
  `docxcell.SelfTestError` and patches nothing. It also refuses to patch over another library's replacement of these
  methods. This is what makes `install()` safe on a python-docx version nobody has tested.
- **Falling back.** See the list under Limits.

## Other ways of reaching cells

Every cell of a 4-column table read once (`.text`), python-docx 1.2.0 as installed, one timed run of each pattern
and size, from `python -m docxcell.demo --skip-identity --skip-read --skip-fill --access-patterns`. Growth is the
400-row time divided by the 100-row time: about 4 means the time follows the table size, about 16 means it follows
the size squared. The command was run twice; the table shows run 1, and run 2 gave the same verdict for every
pattern.

| pattern | python-docx s at 100 / 200 / 400 rows | growth | verdict | `install()` |
|---|---|---|---|---|
| `table.cell(r, c)` | 1.070 / 4.234 / 17.270 | x16.1 | slow: grows with the size squared | replaced: 0.038 / 0.107 / 0.351 s |
| `for row in table.rows: for cell in row.cells` | 0.013 / 0.026 / 0.054 | x4.2 | fine: no gain possible; this pattern is fine | not touched |
| `table.rows[r].cells[c]` | 0.046 / 0.095 / 0.348 | x7.6 | grows faster than the table (each `rows[r]` lists every row), but 50 times cheaper than `cell` here | not touched |
| `table.row_cells(r)` | 0.259 / 1.082 / 4.526 | x17.5 | slow: grows with the size squared | replaced: 0.018 / 0.046 / 0.161 s |
| `table.column_cells(c)` | 0.024 / 0.041 / 0.084 | x3.5 | fine: linear already; no gain | replaced: 0.019 / 0.054 / 0.083 s, no gain |
| `table.columns[c].cells` | 0.020 / 0.042 / 0.082 | x4.0 | fine: linear already; no gain | replaced (through `column_cells`): 0.020 / 0.043 / 0.082 s, no gain |
| `row_cells = table.add_row().cells` | 0.033 / 0.061 / 0.118 | x3.6 | fine: no gain possible; this pattern is fine | not touched |

So `install()` speeds up loops over `table.cell(r, c)` and `table.row_cells(r)`; it does not change the patterns that
were already fine. To read a whole table without docxcell, iterate `table.rows` and `row.cells`.

Run 1 of that command printed:

```
docxcell 0.1.0 | python-docx 1.2.0 | lxml 6.1.3 | Python 3.13.15 | Windows AMD64
Other access patterns, 4 columns, every cell once, one timed run each; seconds at 100 / 200 / 400 rows
  table.cell(r, c)                               python-docx 1.070 / 4.234 / 17.270 (x16.1 from 100 to 400 rows); with install() 0.038 / 0.107 / 0.351
  for row in table.rows: for cell in row.cells   python-docx 0.013 / 0.026 / 0.054 (x4.2 from 100 to 400 rows); with install() 0.014 / 0.035 / 0.087
  table.rows[r].cells[c]                         python-docx 0.046 / 0.095 / 0.348 (x7.6 from 100 to 400 rows); with install() 0.036 / 0.099 / 0.300
  table.row_cells(r)                             python-docx 0.259 / 1.082 / 4.526 (x17.5 from 100 to 400 rows); with install() 0.018 / 0.046 / 0.161
  table.column_cells(c)                          python-docx 0.024 / 0.041 / 0.084 (x3.5 from 100 to 400 rows); with install() 0.019 / 0.054 / 0.083
  table.columns[c].cells                         python-docx 0.020 / 0.042 / 0.082 (x4.0 from 100 to 400 rows); with install() 0.020 / 0.043 / 0.082
  row_cells = table.add_row().cells              python-docx 0.033 / 0.061 / 0.118 (x3.6 from 100 to 400 rows); with install() 0.032 / 0.060 / 0.130
Result: all identical; total wall time 36.0 s
```

## Limits

- **One python-docx version.** Tested with python-docx 1.2.0, lxml 6.1.3 and Python 3.13.15 on Windows AMD64. The
  three functions do not check the version; `install()` runs its self-test before it patches anything. The tests
  and `python -m docxcell.demo` were also run in one Linux container (the same python-docx and lxml versions,
  Python 3.12.15): all tests passed and the command reported every result identical. Nothing was run on macOS.
- **What goes to python-docx** (and then costs what python-docx costs): indexes that are not plain `int` (a `bool`
  too), negative indexes and indexes past the end; tables with no grid columns or no rows; a first row with fewer
  entries than the table has columns; a row whose rows above do not fill exactly `r * columns` entries (rows after a
  short or a long row, until the rows even out again); an entry that lies past the end of its own row; a merge
  continued in the first row; a span value, anywhere in the table, that python-docx cannot read as the same whole
  number or that is larger than the column count; subclasses of `Table`. `gridBefore` and `gridAfter` alone are no
  reason to hand over: python-docx's list does not use them.
- **Small tables gain little.** `python -m docxcell.demo --skip-identity --skip-fill --rows 2,5,10,20` gave, in 3
  runs: 1.6x to 1.7x at 2 rows, 2.8x to 3.0x at 5 rows, 3.6x to 5.7x at 10 rows, 5.8x to 10.0x at 20 rows (times
  of a few milliseconds, each timed once, so these ratios are rough).
- **docxcell's own time grows faster than the table too.** Each call checks the structure of the whole table, in
  libxml2 rather than in Python, so the gain is a large factor that grows with the table, not a change to linear
  time. In run 1 above, the docxcell loop took 0.0152 s at 50 rows and 0.4113 s at 400 rows: 8 times the cells, 27
  times the time.
- **Merged cells cost more.** With a span anywhere in the table, each call also adds up span values.
  `python -m docxcell.demo --skip-identity --skip-fill --merged --rows 100,200,400` (a merged 3 x 2 block every 20
  rows) gave, in 3 runs: 12.0x to 12.6x at 100 rows, 12.4x to 17.0x at 200 rows, 16.6x to 18.0x at 400 rows, with
  docxcell at 1.0029 to 1.1278 s for 400 rows.
- **column_cells was already fine.** python-docx builds its list once per `column_cells` call, so that method is
  linear; docxcell's version gave no gain (table above).
- **Not touched:** saving and loading documents, `table.rows`, `row.cells`, `table.columns`, `add_row`. Nothing here
  makes them faster.
- **One process, all threads.** `install()` patches the `Table` class for the whole process. `install()` and
  `uninstall()` take a lock; a call running in another thread at that moment may use either version, and both give
  the same result.
- **The CI workflow** in `.github/workflows/ci.yml` (Linux, macOS, Windows x Python 3.10 to 3.13) has been written and
  its syntax parsed; it has never run.

## How identity is tested

python-docx's own methods are the truth. `python -m unittest discover tests` runs 58 tests. Among them:

- 1,500 random tables made with python-docx (1 to 7 rows x 1 to 6 columns, merges with `cell.merge`, rows and
  columns added), 1,500 random tables written as XML (short and long rows, `gridBefore`/`gridAfter`, spans, span
  values python-docx cannot read or that are too large, vertical merges including in the first row, a second
  `w:tcPr` or `w:gridSpan`, nested tables, cells inside `w:sdt`, no rows, no grid columns), and 40 documents of 5
  random tables each that are saved and loaded again. All with fixed seeds. On every table, `cell` at every index
  from -2 to 2 past the last row and column, and `row_cells` and `column_cells` at every index in that band: the same
  element and parent, lists of the same length sharing `_Cell` objects in the same places, or the same exception type
  and message.
- Index types (`bool`, `float`, `str`, `None`, very large `int`), nested tables, tables with no rows or no columns.
- Changes between calls: `add_row`, `cell.merge`, `add_column`, removing `w:tr` and `w:tc` elements, editing a span
  value by hand; each followed by the full comparison.
- `install()`, `uninstall()` and `patched()`: the exact function objects are restored, calling twice changes
  nothing, `patched()` restores the earlier state also after an exception, and the self-test refuses to patch when
  a deliberately altered function is put in its place (another cell, a raise where python-docx returns, another
  exception message, unshared `_Cell` objects) or when other code has replaced a method.
- Which path answers: python-docx's method is wrapped with a counter, to show that regular and merged tables are
  answered by docxcell and that each case in the list under Limits goes to python-docx.
- The demo at small sizes, including both exit codes; every code block of this README; and the figures in this
  README against each other and against what the demo prints.

## Related work

- python-docx issue #174, "Large Table Creation Slow" (opened 2015-04-15), and issue #1516, "Slow table parsing for
  huge tables" (opened 2025-09-08), were both open when checked on 2026-12-13. The reply on #1516 gives the reason:
  a table can be changed between two calls, so python-docx reads it again every time. It suggests a read-only
  snapshot object and says that is "not likely to happen anytime soon".
- Pull requests #565 (opened 2018) and #1051 (opened 2022) add a cache of the cell list. Both were open and
  unmerged on 2026-12-13. A cache has to know when the table changed; docxcell keeps no cache.
- The fork `python-docx-ng` (2.1.0 on PyPI) has its own `Table.cell`. It was not run or compared here.
- Two ways that need no package: iterate `table.rows` and `row.cells` (fine, see the table above), or read the
  private `table._cells` once and index that list yourself.
- What this package adds: the three calls made faster for code that stays as it is, on the python-docx 1.2.0
  release, with every result compared against python-docx's own methods, tables with broken structure included.

## License

Apache-2.0. See `LICENSE`.
