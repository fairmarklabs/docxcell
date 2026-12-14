"""The counts and figures README.md states are recomputed here where that is quick, and the measured ones are
checked against each other and against the format the demo prints, so a number that went stale fails a test.
Counts that depend on python-docx's behaviour are compared only when the installed version is the one the README
names."""
import contextlib
import io
import os
import re
import sys
import unittest
from importlib.metadata import version

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "tests"))
import docxcell  # noqa: E402
from docxcell import _selftest, demo  # noqa: E402
import test_exactness  # noqa: E402

with open(os.path.join(ROOT, "README.md"), encoding="utf-8") as _f:
    RAW = _f.read()
TEXT = re.sub(r"\s+", " ", RAW)                       # one line: sentences may wrap anywhere


def find(pattern, text=TEXT):
    m = re.search(pattern, text)
    assert m is not None, f"README no longer contains {pattern!r}"
    return m.groups()


def readme_docx_version():
    v, = find(r"`table\.cell\(r, c\)` took [\d.]+ s with python-docx (\S+) and")
    return v


SAME_DOCX = version("python-docx") == readme_docx_version()


def run_table():
    pat = (r"^\| (\d) \| ([\d.]+)x \| ([\d.]+)x \| ([\d.]+)x \| ([\d.]+) \| ([\d.]+) \| ([\d.]+)x \| ([\d.]+) \| "
           r"([\d.]+) \| ([\d.]+)x \| ([\d.]+) \|$")
    return [[int(r[0])] + [float(x) for x in r[1:]] for r in re.findall(pat, RAW, re.M)]


def quoted(after):
    blocks = re.findall(re.escape(after) + r"\n\n```\n(.*?)```", RAW, re.S)
    assert len(blocks) == 1, after
    return blocks[0].rstrip("\n").split("\n")


def shape(line):
    if line.startswith("docxcell ") and "| python-docx" in line:
        return "VERSIONS"
    return re.sub(r"\s+", " ", re.sub(r"\d+(\.\d+)?", "#", line)).strip()


def lo_hi(values):
    return min(values), max(values)


class Headline(unittest.TestCase):
    def test_versions(self):
        line = quoted("Run 1 printed:")[0]
        v = readme_docx_version()
        py, lx = find(r"Measured with Python (\S+), lxml (\S+) and python-docx (?:\S+) on one Windows PC")
        self.assertEqual(line, f"docxcell {docxcell.__version__} | python-docx {v} | lxml {lx} | Python {py} | "
                               f"Windows AMD64")
        self.assertIn(f"Tested with python-docx {v}, lxml {lx} and Python {py} on Windows AMD64", TEXT)

    def test_read_and_fill_figures_match_run_1_and_the_ranges_match_the_table(self):
        rows = run_table()
        n, = find(r"(\d+) runs of the command gave")
        self.assertEqual(len(rows), int(n))
        self.assertEqual([r[0] for r in rows], list(range(1, len(rows) + 1)))
        lib, ours, lo, hi = find(r"took ([\d.]+) s with python-docx \S+ and ([\d.]+) s with docxcell; \d+ runs of "
                                 r"the command gave ([\d.]+)x to ([\d.]+)x\.")
        f_lib, f_ours, f_lo, f_hi = find(r"took ([\d.]+) s with python-docx and ([\d.]+) s after "
                                         r"`docxcell\.install\(\)`, ([\d.]+)x to ([\d.]+)x in the same \d+ runs")
        r1 = rows[0]
        self.assertEqual((float(lib), float(ours)), (r1[4], r1[5]))
        self.assertEqual((float(f_lib), float(f_ours)), (r1[7], r1[8]))
        self.assertEqual((float(lo), float(hi)), lo_hi([r[6] for r in rows]))
        self.assertEqual((float(f_lo), float(f_hi)), lo_hi([r[9] for r in rows]))
        for r in rows:
            with self.subTest(run=r[0]):
                self.assertAlmostEqual(r[4] / r[5], r[6], delta=0.01 * r[6])    # printed times are rounded
                self.assertAlmostEqual(r[7] / r[8], r[9], delta=0.01 * r[9])
        w_lo, w_hi, k = find(r"python -m docxcell\.demo # ([\d.]+) to ([\d.]+) s in the (\d+) runs below")
        self.assertEqual(int(k), len(rows))
        self.assertEqual((float(w_lo), float(w_hi)), lo_hi([r[10] for r in rows]))
        # the demo's defaults are the conditions the README states
        self.assertEqual(demo.DEFAULT_ROWS[-1], 400)
        self.assertEqual(demo.DEFAULT_FILL_ROWS, 200)
        self.assertEqual(demo.DEFAULT_COLS, 4)
        self.assertIn("times the read loop at 50, 100, 200 and 400 rows and the fill loop at 200 rows", TEXT)
        self.assertEqual(demo.DEFAULT_ROWS, (50, 100, 200, 400))

    def test_quoted_run_is_row_1(self):
        block = "\n".join(quoted("Run 1 printed:"))
        r1 = run_table()[0]
        ratios = [float(x) for x in re.findall(r" ([\d.]+)x; \d+ cells identical", block)]
        self.assertEqual(ratios, r1[1:4] + [r1[6]])
        self.assertIn(f"python-docx {r1[4]:8.3f} s, docxcell {r1[5]:7.4f} s", block)
        self.assertIn(f"python-docx {r1[7]:.3f} s, after docxcell.install() {r1[8]:.4f} s, {r1[9]}x", block)
        self.assertIn(f"total wall time {r1[10]} s", block)

    def test_part_1_counts(self):
        block = "\n".join(quoted("Run 1 printed:"))
        cells, lists = re.search(r"(\d+) cells through table.cell and docxcell.cell: 0 mismatches\n"
                                 r" +(\d+) rows and columns through row_cells / column_cells: 0 mismatches",
                                 block).groups()
        tables, = find(r"compares docxcell with python-docx on (\d+) random tables")
        self.assertEqual(int(tables), demo.IDENTITY_TABLES)
        self.assertIn(f"Part 1  identity: {tables} random tables (seed {demo.DEFAULT_SEED};", block)
        with contextlib.redirect_stdout(io.StringIO()):
            got = demo.part1(demo.IDENTITY_TABLES, demo.DEFAULT_SEED)
        self.assertEqual((got[1], got[3]), (0, 0))
        if SAME_DOCX:
            self.assertEqual((got[0], got[2]), (int(cells), int(lists)))


class QuotedDemoOutput(unittest.TestCase):
    def test_every_quoted_line_has_the_demo_format(self):
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = demo.main(["--rows", "2,3,4", "--fill-rows", "2", "--tables", "2", "--access-patterns"])
        self.assertEqual(code, 0)
        printed = {shape(x) for x in buf.getvalue().splitlines()}
        for title in ("Run 1 printed:", "Run 1 of that command printed:"):
            for line in quoted(title):
                with self.subTest(line=line):
                    self.assertIn(shape(line), printed)


class Limits(unittest.TestCase):
    def ranges(self, sentence_pattern):
        text, = find(sentence_pattern)
        out = [(int(n), float(a), float(b)) for a, b, n in re.findall(r"([\d.]+)x to ([\d.]+)x at (\d+) rows", text)]
        self.assertGreaterEqual(len(out), 3)
        for n, a, b in out:
            self.assertLessEqual(a, b, n)
        return out

    def test_small_tables_sentence(self):
        cmd, runs, = find(r"`python -m docxcell\.demo ([^`]*)` gave, in (\d) runs: (?=1\.)")
        a = demo.parse_args(cmd.split())
        got = self.ranges(r"--rows 2,5,10,20` gave, in \d runs: (.*?) \(times of a few milliseconds")
        self.assertEqual([n for n, _, _ in got], list(a.rows))
        self.assertTrue(a.skip_identity and a.skip_fill and not a.merged)
        self.assertLess(got[0][2], 2.0)                    # "gain little": under 2x at the smallest size

    def test_merged_sentence(self):
        cmd, = find(r"`python -m docxcell\.demo ([^`]*--merged[^`]*)`")
        a = demo.parse_args(cmd.split())
        self.assertTrue(a.merged)
        got = self.ranges(r"--merged --rows 100,200,400` .*? gave, in \d runs: (.*?), with docxcell")
        self.assertEqual([n for n, _, _ in got], list(a.rows))
        lo, hi = find(r"with docxcell at ([\d.]+) to ([\d.]+) s for 400 rows")
        self.assertLessEqual(float(lo), float(hi))
        self.assertIn("a merged 3 x 2 block every 20 rows", TEXT)
        t = demo.filled_table(41, 4, merged=True)
        self.assertIs(t.cell(42 - 20, 1)._tc, t.cell(20, 0)._tc)

    def test_own_growth_sentence(self):
        a, b, k, m = find(r"the docxcell loop took ([\d.]+) s at 50 rows and ([\d.]+) s at 400 rows: (\d+) times "
                          r"the cells, (\d+) times the time")
        block = "\n".join(quoted("Run 1 printed:"))
        self.assertIn(f"50 rows: python-docx    0.239 s, docxcell  {a} s", block)
        self.assertIn(f"docxcell  {b} s", block)
        self.assertEqual(int(k), 400 // 50)
        self.assertEqual(int(m), int(float(b) / float(a) + 0.5))

    def test_self_test_table_count(self):
        n, = find(r"methods on (\d+) small tables")
        self.assertEqual(int(n), len(_selftest.sample_tables()))


class AccessPatterns(unittest.TestCase):
    def table(self):
        rows = re.findall(r"^\| `(.+?)` \| ([\d.]+) / ([\d.]+) / ([\d.]+) \| x([\d.]+) \| (.+?) \| (.+?) \|$",
                          RAW, re.M)
        self.assertEqual(len(rows), len(demo.PATTERNS))
        return rows

    def test_table_matches_the_quoted_run_and_the_verdicts_match_the_growth(self):
        block = "\n".join(quoted("Run 1 of that command printed:"))
        for (name, a, b, c, g, verdict, inst), (pname, _) in zip(self.table(), demo.PATTERNS):
            with self.subTest(pattern=name):
                self.assertEqual(name, pname)
                self.assertIn(f"{name}".ljust(46) + f" python-docx {a} / {b} / {c} (x{g} from 100 to 400 rows)",
                              block)
                g = float(g)
                if verdict.startswith("slow"):
                    self.assertGreaterEqual(g, 12)
                elif verdict.startswith("fine"):
                    self.assertLessEqual(g, 6)
                else:
                    self.assertTrue(6 < g < 12, verdict)
                replaced = name in ("table.cell(r, c)", "table.row_cells(r)", "table.column_cells(c)",
                                    "table.columns[c].cells")
                self.assertEqual(inst.startswith("not touched"), not replaced, inst)
                if replaced:
                    m = re.search(r"with install\(\) ([\d.]+) / ([\d.]+) / ([\d.]+)", block.split(name, 1)[1])
                    self.assertIn(f"{m.group(1)} / {m.group(2)} / {m.group(3)} s", inst)
                    if "no gain" in inst:
                        self.assertLess(float(c) / float(m.group(3)), 1.5)
                    else:
                        self.assertGreater(float(c) / float(m.group(3)), 10)

    def test_rows_index_compared_with_cell(self):
        rows = {r[0]: r for r in self.table()}
        g, = find(r"4 times the rows took ([\d.]+) times as long")
        self.assertEqual(g, rows["table.cell(r, c)"][4])
        k, = find(r"but (\d+) times cheaper than `cell` here")
        self.assertEqual(int(k), int(float(rows["table.cell(r, c)"][3]) / float(rows["table.rows[r].cells[c]"][3]) + 0.5))

    def test_command_parses(self):
        cmd, = find(r"`python -m docxcell\.demo ([^`]*--access-patterns[^`]*)`")
        a = demo.parse_args(cmd.split())
        self.assertTrue(a.access_patterns and a.skip_identity and a.skip_read and a.skip_fill)
        self.assertIn(f"seconds at {' / '.join(str(s) for s in demo.ACCESS_ROWS)} rows",
                      "\n".join(quoted("Run 1 of that command printed:")))


class TestCounts(unittest.TestCase):
    def test_ci_matrix_as_stated(self):
        with open(os.path.join(ROOT, ".github", "workflows", "ci.yml"), encoding="utf-8") as f:
            ci = f.read()
        self.assertIn("(Linux, macOS, Windows x Python 3.10 to 3.13)", TEXT)
        self.assertIn('os: [ubuntu-latest, macos-latest, windows-latest]', ci)
        self.assertIn('python: ["3.10", "3.11", "3.12", "3.13"]', ci)

    def test_number_of_tests(self):
        n, = find(r"runs (\d+) tests\. ")
        here = os.path.join(ROOT, "tests")
        suite = unittest.TestLoader().discover(here, top_level_dir=here)
        self.assertEqual(int(n), suite.countTestCases())

    def test_table_counts(self):
        a, b, c, d = find(r"- ([\d,]+) random tables made with python-docx .*?, ([\d,]+) random tables written as "
                          r"XML .*?, and (\d+) documents of (\d+) random tables each")
        self.assertEqual(int(a.replace(",", "")), test_exactness.DOCX_TABLES)
        self.assertEqual(int(b.replace(",", "")), test_exactness.ODD_TABLES)
        self.assertEqual((int(c), int(d)), (test_exactness.ROUND_TRIP_DOCS, test_exactness.ROUND_TRIP_TABLES))
        self.assertIn("(1 to 7 rows x 1 to 6 columns,", TEXT)
        import inspect
        import reference
        sig = inspect.signature(reference.random_docx_table)
        self.assertEqual((sig.parameters["max_rows"].default, sig.parameters["max_cols"].default), (7, 6))
        self.assertEqual(inspect.signature(reference.check_all).parameters["band"].default, 2)


if __name__ == "__main__":
    unittest.main()
