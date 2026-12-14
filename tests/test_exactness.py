"""Thousands of random tables with fixed seeds: docxcell returns what python-docx returns, for every valid index and
a band of invalid ones (same element and parent, or the same exception type and message)."""
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx import Document  # noqa: E402

import reference  # noqa: E402

DOCX_TABLES = 1500        # made with python-docx: cell.merge, add_row, add_column
ODD_TABLES = 1500         # written as XML: short/long rows, gridBefore/gridAfter, odd spans, merges, nesting
ROUND_TRIP_DOCS = 40      # documents of 5 merged tables each, saved and loaded again
ROUND_TRIP_TABLES = 5


class Exactness(unittest.TestCase):
    def test_tables_made_with_python_docx(self):
        rng = reference.rng_for(1)
        doc = Document()
        calls = 0
        for _ in range(DOCX_TABLES):
            calls += reference.check_all(self, reference.random_docx_table(doc, rng))
        self.assertGreater(calls, 50_000)

    def test_tables_written_as_xml(self):
        rng = reference.rng_for(2)
        doc = Document()
        for _ in range(ODD_TABLES):
            reference.check_all(self, reference.random_odd_table(doc, rng))

    def test_saved_and_loaded_again(self):
        rng = reference.rng_for(3)
        for _ in range(ROUND_TRIP_DOCS):
            doc = Document()
            for _ in range(ROUND_TRIP_TABLES):
                reference.random_docx_table(doc, rng)
            if rng.random() < 0.5:
                reference.random_odd_table(doc, rng)
            loaded = reference.round_trip(doc)
            self.assertGreaterEqual(len(loaded.tables), ROUND_TRIP_TABLES)
            for t in loaded.tables:
                reference.check_all(self, t)

    def test_nested_table_inside_a_cell(self):
        doc = Document()
        outer = doc.add_table(rows=3, cols=3)
        inner = outer.cell(1, 1).add_table(rows=2, cols=4)
        inner.cell(0, 0).merge(inner.cell(1, 1))
        outer.cell(0, 0).merge(outer.cell(0, 1))
        for t in (outer, inner, outer.cell(1, 1).tables[0]):
            reference.check_all(self, t)
        loaded = reference.round_trip(doc)
        reference.check_all(self, loaded.tables[0])
        reference.check_all(self, loaded.tables[0].cell(1, 1).tables[0])

    def test_index_types(self):
        doc = Document()
        t = doc.add_table(rows=3, cols=3)
        t.cell(0, 0).merge(t.cell(1, 1))
        for r, c in [(True, False), (1.0, 0), (0, 1.5), (None, 0), ("1", 0), (0, "x"), (2 ** 70, 0), (0, -2 ** 70),
                     (-1, -1), (0, 3), (0, 8), (3, 0), (-3, 0), (-4, 0)]:
            reference.check(self, "cell", t, r, c)
        for v in [True, 1.0, None, "1", 2 ** 70, -1, -3, 3, 7]:
            reference.check(self, "row_cells", t, v)
            reference.check(self, "column_cells", t, v)

    def test_zero_rows_and_zero_columns(self):
        doc = Document()
        for t in (doc.add_table(rows=0, cols=3), doc.add_table(rows=2, cols=0), doc.add_table(rows=0, cols=0),
                  reference.table_from_rows(doc, [], 2)):
            reference.check_all(self, t, band=3)

    def test_large_regular_and_merged_tables(self):
        doc = Document()
        t = doc.add_table(rows=60, cols=5)
        reference.check_all(self, t, band=1)
        for k in range(0, 55, 7):
            t.cell(k, 0).merge(t.cell(k + 2, 1))
            t.cell(k + 3, 2).merge(t.cell(k + 3, 4))
        reference.check_all(self, t, band=1)


if __name__ == "__main__":
    unittest.main()
