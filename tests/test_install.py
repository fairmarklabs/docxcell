"""install(), uninstall() and patched(): exact restore, idempotence, the self-test refusing to patch."""
import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx import Document  # noqa: E402
from docx.table import Table, _Cell  # noqa: E402

import docxcell  # noqa: E402
from docxcell import _core  # noqa: E402

NAMES = ("cell", "row_cells", "column_cells")
ORIGINAL = {n: Table.__dict__[n] for n in NAMES}


def table():
    t = Document().add_table(rows=3, cols=3)
    t.cell(0, 0).merge(t.cell(1, 1))
    return t


class InstallUninstall(unittest.TestCase):
    def setUp(self):
        docxcell.uninstall()

    tearDown = setUp

    def assert_original(self):
        for n in NAMES:
            self.assertIs(Table.__dict__[n], ORIGINAL[n], n)
        self.assertFalse(docxcell.is_installed())

    def test_originals_are_python_docx_methods(self):
        for n in NAMES:
            self.assertEqual(ORIGINAL[n].__module__, "docx.table")
            self.assertIs(ORIGINAL[n], getattr(_core, "LIBRARY_" + n.upper()))

    def test_install_and_uninstall_restore_exactly_and_are_idempotent(self):
        self.assert_original()
        docxcell.install()
        docxcell.install()
        self.assertTrue(docxcell.is_installed())
        for n in NAMES:
            self.assertIsNot(Table.__dict__[n], ORIGINAL[n])
            self.assertEqual(Table.__dict__[n].__name__, n)
            self.assertEqual(Table.__dict__[n].__doc__, ORIGINAL[n].__doc__)
        docxcell.uninstall()
        self.assert_original()
        docxcell.uninstall()
        self.assert_original()

    def test_installed_methods_give_python_docx_results(self):
        t = table()
        with docxcell.patched():
            got = [t.cell(r, c)._tc for r in range(3) for c in range(3)]
            rows = [[x._tc for x in t.row_cells(r)] for r in range(3)]
            cols = [[x._tc for x in t.columns[c].cells] for c in range(3)]
            with self.assertRaises(IndexError) as e1:
                t.cell(3, 0)
            self.assertIsInstance(t.cell(0, 0), _Cell)
        with self.assertRaises(IndexError) as e2:
            t.cell(3, 0)
        self.assertEqual(str(e1.exception), str(e2.exception))
        self.assertTrue(all(a is ORIGINAL["cell"](t, r, c)._tc
                            for a, (r, c) in zip(got, [(r, c) for r in range(3) for c in range(3)])))
        for r in range(3):
            self.assertTrue(all(a is b._tc for a, b in zip(rows[r], ORIGINAL["row_cells"](t, r))))
        for c in range(3):
            self.assertTrue(all(a is b._tc for a, b in zip(cols[c], ORIGINAL["column_cells"](t, c))))

    def test_patched_restores_previous_state(self):
        with docxcell.patched():
            self.assertTrue(docxcell.is_installed())
            with docxcell.patched():
                self.assertTrue(docxcell.is_installed())
            self.assertTrue(docxcell.is_installed())          # the inner block does not remove the outer one
        self.assert_original()
        docxcell.install()
        with docxcell.patched():
            pass
        self.assertTrue(docxcell.is_installed())              # it was installed before the block: stays
        docxcell.uninstall()
        with self.assertRaises(ZeroDivisionError):
            with docxcell.patched():
                1 / 0
        self.assert_original()

    def test_self_test_refuses_a_broken_cell_function(self):
        def altered(table, row_idx, col_idx):
            return _core.LIBRARY_CELL(table, row_idx, (col_idx + 1) % 2 if row_idx == 1 else col_idx)
        with mock.patch.object(_core, "cell", altered):
            with self.assertRaises(docxcell.SelfTestError) as e:
                docxcell.install()
        self.assertIn("not patched", str(e.exception))
        self.assert_original()

    def test_self_test_refuses_a_raise_where_python_docx_returns(self):
        orig = _core.row_cells

        def altered(table, row_idx):
            # python-docx returns an empty list for a row index past the end; raising there is a difference
            if row_idx >= len(table._tbl.tr_lst):
                raise IndexError("row index out of range")
            return orig(table, row_idx)
        with mock.patch.object(_core, "row_cells", altered):
            with self.assertRaises(docxcell.SelfTestError):
                docxcell.install()
        self.assert_original()

    def test_self_test_refuses_a_different_exception_message(self):
        orig = _core.cell

        def altered(table, row_idx, col_idx):
            try:
                return orig(table, row_idx, col_idx)
            except IndexError:
                raise IndexError("cell index out of range") from None
        with mock.patch.object(_core, "cell", altered):
            with self.assertRaises(docxcell.SelfTestError):
                docxcell.install()
        self.assert_original()

    def test_self_test_refuses_a_column_function_without_shared_cells(self):
        def unshared(table, column_idx):
            return [_Cell(c._tc, c._parent) for c in _core.LIBRARY_COLUMN_CELLS(table, column_idx)]
        with mock.patch.object(_core, "column_cells", unshared):
            with self.assertRaises(docxcell.SelfTestError):
                docxcell.install()
        self.assert_original()

    def test_refuses_to_patch_over_other_code(self):
        def other(self, row_idx, col_idx):
            return ORIGINAL["cell"](self, row_idx, col_idx)
        Table.cell = other
        try:
            with self.assertRaises(RuntimeError) as e:
                docxcell.install()
            self.assertIn("other code", str(e.exception))
            self.assertIs(Table.__dict__["cell"], other)
            self.assertIs(Table.__dict__["row_cells"], ORIGINAL["row_cells"])
            docxcell.uninstall()                              # leaves the other code's method alone
            self.assertIs(Table.__dict__["cell"], other)
        finally:
            Table.cell = ORIGINAL["cell"]
        self.assert_original()

    def test_self_test_passes_on_this_python_docx(self):
        from docxcell import _selftest
        self.assertEqual(_selftest.differences(), [])
        self.assertGreaterEqual(len(_selftest.sample_tables()), 8)


if __name__ == "__main__":
    unittest.main()
