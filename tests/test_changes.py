"""After a table changes, the next call answers for the changed table (nothing is remembered between calls)."""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx import Document  # noqa: E402
from docx.shared import Inches  # noqa: E402

import docxcell  # noqa: E402
import reference  # noqa: E402


class AfterChanges(unittest.TestCase):
    def test_add_row_then_merge_then_add_column(self):
        doc = Document()
        t = doc.add_table(rows=3, cols=3)
        before = docxcell.cell(t, 2, 2)._tc
        reference.check_all(self, t)
        t.add_row()
        reference.check_all(self, t)
        self.assertIsNot(docxcell.cell(t, 3, 2)._tc, before)
        t.cell(1, 0).merge(t.cell(3, 1))
        reference.check_all(self, t)
        self.assertIs(docxcell.cell(t, 3, 1)._tc, docxcell.cell(t, 1, 0)._tc)
        t.add_column(Inches(1))
        reference.check_all(self, t)

    def test_removing_a_row_element(self):
        doc = Document()
        t = doc.add_table(rows=5, cols=3)
        t.cell(1, 1).merge(t.cell(2, 2))
        reference.check_all(self, t)
        last = docxcell.cell(t, 4, 0)._tc
        tr = t._tbl.tr_lst[3]
        tr.getparent().remove(tr)
        reference.check_all(self, t)
        self.assertIs(docxcell.cell(t, 3, 0)._tc, last)
        # removing the first row of a vertical merge leaves a "continue" cell in the first row
        first = t._tbl.tr_lst[1]
        first.getparent().remove(first)
        reference.check_all(self, t)

    def test_removing_and_adding_cell_elements(self):
        doc = Document()
        t = doc.add_table(rows=4, cols=3)
        reference.check_all(self, t)
        tc = t._tbl.tr_lst[0].tc_lst[2]
        tc.getparent().remove(tc)                         # the first row is now short
        reference.check_all(self, t)
        t._tbl.tr_lst[1].append(tc)                       # and the second one long
        reference.check_all(self, t)
        t._tbl.tr_lst[1].remove(tc)
        t._tbl.tr_lst[0].append(tc)                       # back to regular
        reference.check_all(self, t)

    def test_changing_a_span_value_by_hand(self):
        doc = Document()
        t = doc.add_table(rows=3, cols=4)
        t.cell(1, 0).merge(t.cell(1, 1))
        reference.check_all(self, t)
        span = t._tbl.tr_lst[1].tc_lst[0].tcPr.gridSpan
        for v in ("3", "2.0", "0", "9", "2"):
            span.set(span.attrib.keys()[0], v)
            reference.check_all(self, t)

    def test_same_answers_while_installed(self):
        doc = Document()
        t = doc.add_table(rows=4, cols=3)
        with docxcell.patched():
            t.add_row()
            t.cell(0, 0).merge(t.cell(2, 1))
            got = [t.cell(r, c)._tc for r in range(5) for c in range(3)]
            rows = [[x._tc for x in t.row_cells(r)] for r in range(5)]
        lib = [reference.LIB["cell"](t, r, c)._tc for r in range(5) for c in range(3)]
        self.assertTrue(all(a is b for a, b in zip(got, lib)))
        self.assertEqual(len(got), len(lib))
        for r in range(5):
            self.assertTrue(all(a is b._tc for a, b in zip(rows[r], reference.LIB["row_cells"](t, r))))


if __name__ == "__main__":
    unittest.main()
