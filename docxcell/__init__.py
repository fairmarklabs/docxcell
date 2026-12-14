"""docxcell: python-docx's `Table.cell`, `Table.row_cells` and `Table.column_cells`, with the same results, without
building a Python object for every cell of the table on every call. Each call still checks the structure of the
whole table, inside libxml2, so the gain is a large factor, not a change to linear time (see README, Limits).

    import docxcell
    c = docxcell.cell(table, r, c)          # same as table.cell(r, c)
    docxcell.install()                      # or: make table.cell(...) itself use it, in this process only
"""
import contextlib
import threading

from docx.table import Table

from . import _core, _selftest
from ._core import cell, column_cells, row_cells

__version__ = "0.1.0"
__all__ = ["cell", "row_cells", "column_cells", "install", "uninstall", "patched", "is_installed", "SelfTestError"]

_NAMES = ("cell", "row_cells", "column_cells")
_LIBRARY = {"cell": _core.LIBRARY_CELL, "row_cells": _core.LIBRARY_ROW_CELLS,
            "column_cells": _core.LIBRARY_COLUMN_CELLS}
_lock = threading.RLock()


class SelfTestError(RuntimeError):
    """install() compared docxcell with the installed python-docx and found a difference; nothing was patched."""


def _cell_method(self, row_idx, col_idx):
    return _core.cell(self, row_idx, col_idx)


def _row_cells_method(self, row_idx):
    return _core.row_cells(self, row_idx)


def _column_cells_method(self, column_idx):
    return _core.column_cells(self, column_idx)


_OURS = {"cell": _cell_method, "row_cells": _row_cells_method, "column_cells": _column_cells_method}
for _n, _f in _OURS.items():
    _f.__name__ = _n
    _f.__qualname__ = "Table." + _n
    _f.__doc__ = _LIBRARY[_n].__doc__
    _f.__module__ = __name__


def is_installed():
    """True when all three Table methods are docxcell's."""
    return all(Table.__dict__.get(n) is _OURS[n] for n in _NAMES)


def install():
    """Make `Table.cell`, `Table.row_cells` and `Table.column_cells` use docxcell, in this process only.

    First compares docxcell with python-docx's own methods on a few small tables (merged cells, short rows,
    unusual structure included); on any difference it raises SelfTestError and patches nothing. Calling it again
    when installed does nothing. Raises RuntimeError, and patches nothing, if other code has already replaced one of
    the three methods.
    """
    with _lock:
        if is_installed():
            return
        for n in _NAMES:
            cur = Table.__dict__.get(n)
            if cur is not _LIBRARY[n] and cur is not _OURS[n]:
                raise RuntimeError(f"Table.{n} has been replaced by other code; docxcell does not patch over it")
        diffs = _selftest.differences()
        if diffs:
            raise SelfTestError(f"docxcell differs from the installed python-docx in {len(diffs)} calls "
                                f"(first: {diffs[0]}); Table was not patched")
        for n in _NAMES:
            setattr(Table, n, _OURS[n])


def uninstall():
    """Put python-docx's own three methods back. Does nothing if docxcell is not installed."""
    with _lock:
        for n in _NAMES:
            if Table.__dict__.get(n) is _OURS[n]:
                setattr(Table, n, _LIBRARY[n])


@contextlib.contextmanager
def patched():
    """``with docxcell.patched(): ...`` installs docxcell for the block and restores the previous state after it."""
    with _lock:
        was = is_installed()
        install()
    try:
        yield
    finally:
        if not was:
            uninstall()
