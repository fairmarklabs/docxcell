"""The demo at small sizes: what it prints, its exit codes, its arguments."""
import contextlib
import io
import os
import subprocess
import sys
import unittest
from unittest import mock

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import docxcell  # noqa: E402
from docxcell import demo  # noqa: E402

SMALL = ["--rows", "3,6", "--fill-rows", "5", "--tables", "20", "--cols", "3"]


def run(argv):
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        code = demo.main(argv)
    return code, buf.getvalue()


class Demo(unittest.TestCase):
    def tearDown(self):
        docxcell.uninstall()

    def test_small_run_passes_and_prints_every_part(self):
        code, out = run(SMALL)
        self.assertEqual(code, 0, out)
        self.assertIn("Part 1  identity: 20 random tables (seed 0;", out)
        self.assertRegex(out, r"\n  \d+ cells through table.cell and docxcell.cell: 0 mismatches\n")
        self.assertRegex(out, r"\n      3 rows: python-docx +[\d.]+ s, docxcell +[\d.]+ s, +[\d.]+x; 9 cells identical: yes")
        self.assertIn("saved word/document.xml byte-identical: yes", out)
        self.assertRegex(out, r"Result: all identical; total wall time [\d.]+ s\n$")
        self.assertFalse(docxcell.is_installed())           # part 3 leaves python-docx as it found it

    def test_part_1_is_deterministic_and_counts_cells(self):
        a = demo.part1(15, 4)
        self.assertEqual(a, demo.part1(15, 4))
        self.assertEqual((a[1], a[3]), (0, 0))
        self.assertGreater(a[0], 15)

    def test_exit_code_1_on_a_difference(self):
        def altered(table, r, c):
            return demo._core.LIBRARY_CELL(table, r, 0)
        with mock.patch.object(docxcell, "cell", altered):
            code, out = run(["--skip-fill", "--rows", "3", "--tables", "5", "--cols", "3"])
        self.assertEqual(code, 1)
        self.assertIn("DIFFERENCES FOUND", out)
        self.assertRegex(out, r"cells identical: NO")

    def test_exit_code_1_when_documents_differ(self):
        with mock.patch.object(demo, "fill", side_effect=[(0.01, b"<a/>"), (0.01, b"<b/>")]):
            code, out = run(["--skip-identity", "--skip-read", "--fill-rows", "2"])
        self.assertEqual(code, 1)
        self.assertIn("byte-identical: NO", out)

    def test_part_3_keeps_an_existing_install(self):
        docxcell.install()
        demo.part3(3, 2)
        self.assertTrue(docxcell.is_installed())

    def test_skips_and_access_patterns(self):
        code, out = run(["--skip-identity", "--skip-read", "--skip-fill", "--access-patterns", "--rows", "2,4",
                         "--cols", "2"])
        self.assertEqual(code, 0)
        self.assertNotIn("Part 1", out)
        self.assertNotIn("Part 2", out)
        self.assertNotIn("Part 3", out)
        for name, _ in demo.PATTERNS:
            self.assertIn("  " + name, out)
        self.assertFalse(docxcell.is_installed())

    def test_merged_tables_in_part_2(self):
        code, out = run(["--skip-identity", "--skip-fill", "--merged", "--rows", "25,45"])
        self.assertEqual(code, 0, out)
        self.assertIn("a merged 3 x 2 block every 20 rows", out)
        self.assertRegex(out, r"45 rows: .* 180 cells identical: yes")
        t = demo.filled_table(45, 4, merged=True)
        self.assertIs(t.cell(2, 1)._tc, t.cell(0, 0)._tc)
        self.assertIs(t.cell(42, 1)._tc, t.cell(40, 0)._tc)

    def test_defaults_and_bad_arguments(self):
        a = demo.parse_args([])
        self.assertEqual((a.rows, a.cols, a.fill_rows, a.seed, a.tables), (None, 4, 200, 0, 300))
        self.assertEqual(demo.DEFAULT_ROWS, (50, 100, 200, 400))
        self.assertEqual(demo.ACCESS_ROWS, (100, 200, 400))
        for bad in (["--rows", "a,b"], ["--rows", "0"], ["--cols", "0"], ["--fill-rows", "0"], ["--nope"]):
            with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
                demo.parse_args(bad)

    def test_runs_as_a_module(self):
        env = dict(os.environ, PYTHONPATH=ROOT + os.pathsep + os.environ.get("PYTHONPATH", ""))
        p = subprocess.run([sys.executable, "-m", "docxcell.demo", "--skip-identity", "--rows", "2",
                            "--fill-rows", "2"], capture_output=True, text=True, env=env, cwd=ROOT, timeout=120)
        self.assertEqual(p.returncode, 0, p.stdout + p.stderr)
        self.assertIn("Result: all identical", p.stdout)


if __name__ == "__main__":
    unittest.main()
