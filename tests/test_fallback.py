"""Which calls docxcell answers itself and which it hands to python-docx: both paths are exercised here.

python-docx's own method is wrapped with a counter, so a test can see whether a call went to it."""
import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx import Document  # noqa: E402
from docx.table import Table  # noqa: E402

import docxcell  # noqa: E402
from docxcell import _core  # noqa: E402
import reference  # noqa: E402


class Counted:
    def __init__(self, fn):
        self.fn, self.calls = fn, 0

    def __call__(self, *a):
        self.calls += 1
        return self.fn(*a)


def handed_over(name, table, *args):
    """(result or exception text, True if python-docx's own method was called)."""
    attr = "LIBRARY_" + name.upper()
    counter = Counted(getattr(_core, attr))
    with mock.patch.object(_core, attr, counter):
        ok, v = reference.call(getattr(docxcell, name), table, *args)
    return v, counter.calls > 0


def row(cells, trpr=""):
    return f"<w:tr>{trpr}{cells}</w:tr>"


TC = "<w:tc><w:p/></w:tc>"


class Paths(unittest.TestCase):
    def test_regular_and_merged_tables_are_answered_without_python_docx(self):
        doc = Document()
        t = doc.add_table(rows=6, cols=4)
        t.cell(0, 0).merge(t.cell(2, 1))           # spans and vertical merges
        t.cell(4, 2).merge(t.cell(4, 3))
        for r in range(6):
            for c in range(4):
                self.assertFalse(handed_over("cell", t, r, c)[1], (r, c))
            self.assertFalse(handed_over("row_cells", t, r)[1], r)
        for c in range(4):
            self.assertFalse(handed_over("column_cells", t, c)[1], c)
        self.assertFalse(handed_over("cell", t, 0, 9)[1])          # col_idx past the width: next row, as in python-docx
        reference.check(self, "cell", t, 0, 9)

    def test_regular_table_with_grid_before_and_after_is_answered(self):
        # python-docx ignores gridBefore/gridAfter; a row that is still full is no reason to hand over
        doc = Document()
        t = reference.table_from_rows(doc, [row(TC * 3, '<w:trPr><w:gridBefore w:val="1"/></w:trPr>'),
                                            row(TC * 3, '<w:trPr><w:gridAfter w:val="2"/></w:trPr>')], 3)
        self.assertFalse(handed_over("cell", t, 1, 2)[1])
        reference.check_all(self, t)

    def test_out_of_range_negative_and_non_int_indexes_go_to_python_docx(self):
        t = Document().add_table(rows=2, cols=2)
        for args in [(2, 0), (-1, 0), (0, -1), (1.0, 0), (True, 0)]:
            self.assertTrue(handed_over("cell", t, *args)[1], args)
            reference.check(self, "cell", t, *args)
        for v in (-1, 2, 5):
            self.assertTrue(handed_over("row_cells", t, v)[1], v)
        self.assertTrue(handed_over("column_cells", t, -1)[1])

    def test_short_rows_go_to_python_docx(self):
        doc = Document()
        t = reference.table_from_rows(doc, [row(TC * 3), row(TC * 2), row(TC * 3), row(TC * 3)], 3)
        self.assertFalse(handed_over("cell", t, 1, 1)[1])          # the short row itself is not shifted
        self.assertTrue(handed_over("cell", t, 1, 2)[1])           # entry 5 of python-docx's list is in row 2
        self.assertTrue(handed_over("cell", t, 2, 0)[1])           # every later row is shifted by one
        self.assertTrue(handed_over("row_cells", t, 2)[1])
        reference.check_all(self, t)

    def test_short_first_row_goes_to_python_docx(self):
        doc = Document()
        t = reference.table_from_rows(doc, [row(TC * 2), row(TC * 3), row(TC * 3)], 3)
        self.assertTrue(handed_over("cell", t, 0, 0)[1])
        self.assertTrue(handed_over("cell", t, 2, 2)[1])
        reference.check_all(self, t)

    def test_rows_that_even_out_are_answered(self):
        # a short row followed by a long one: the rows after them line up again in python-docx's list
        doc = Document()
        t = reference.table_from_rows(doc, [row(TC * 3), row(TC * 2), row(TC * 4), row(TC * 3)], 3)
        self.assertFalse(handed_over("cell", t, 3, 1)[1])
        reference.check_all(self, t)

    def test_merge_continued_in_first_row_goes_to_python_docx(self):
        doc = Document()
        cont = '<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>'
        t = reference.table_from_rows(doc, [row(TC + cont), row(TC * 2)], 2)
        v, handed = handed_over("cell", t, 1, 1)
        self.assertTrue(handed)
        self.assertEqual(v, (IndexError, "list index out of range"))
        reference.check_all(self, t)

    def test_unreadable_span_value_anywhere_goes_to_python_docx(self):
        doc = Document()
        bad = '<w:tc><w:tcPr><w:gridSpan w:val="2.0"/></w:tcPr><w:p/></w:tc>'
        t = reference.table_from_rows(doc, [row(TC * 3), row(TC * 3), row(bad + TC)], 3)
        v, handed = handed_over("cell", t, 0, 0)
        self.assertTrue(handed)
        self.assertIs(v[0], ValueError)                            # python-docx raises for every index here
        reference.check_all(self, t)

    def test_subclass_goes_to_python_docx(self):
        class MyTable(Table):
            pass
        t0 = Document().add_table(rows=2, cols=2)
        t = MyTable(t0._tbl, t0._parent)
        self.assertTrue(handed_over("cell", t, 1, 1)[1])
        self.assertTrue(handed_over("row_cells", t, 1)[1])
        self.assertTrue(handed_over("column_cells", t, 1)[1])
        reference.check_all(self, t)

    def test_an_unexpected_error_inside_the_fast_path_goes_to_python_docx(self):
        t = Document().add_table(rows=2, cols=2)

        def boom(*a, **k):
            raise RuntimeError("unexpected")
        with mock.patch.object(_core, "_plan", boom), mock.patch.object(_core, "_flat_elements", boom):
            for name, args in (("cell", (1, 1)), ("row_cells", (1,)), ("column_cells", (1,))):
                v, handed = handed_over(name, t, *args)
                self.assertTrue(handed, name)
                reference.check(self, name, t, *args)


if __name__ == "__main__":
    unittest.main()
