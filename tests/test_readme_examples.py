"""Every ```python block of README.md runs, and every print line whose comment states a value prints that value."""
import contextlib
import io
import os
import re
import sys
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import docxcell  # noqa: E402

README = os.path.join(ROOT, "README.md")
PRINT = re.compile(r"^print\((?P<expr>.*)\)\s*#\s*(?P<value>.+?)\s*$")


def blocks():
    with open(README, encoding="utf-8") as f:
        text = f.read()
    return re.findall(r"```python\n(.*?)```", text, re.S)


class ReadmeExamples(unittest.TestCase):
    def tearDown(self):
        docxcell.uninstall()

    def test_there_are_python_blocks(self):
        self.assertGreaterEqual(len(blocks()), 2)

    def test_blocks_run_and_print_the_stated_values(self):
        checked = 0
        for bi, code in enumerate(blocks()):
            lines = code.splitlines()
            expected = {}
            for i, ln in enumerate(lines):
                mt = PRINT.match(ln.strip())
                if mt:
                    indent = ln[:len(ln) - len(ln.lstrip())]
                    expected[i] = mt.group("value")
                    lines[i] = f"{indent}_out({i}, {mt.group('expr')})"
            got = {}

            def _out(i, *values):
                got[i] = " ".join(str(v) for v in values)
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                exec(compile("\n".join(lines), f"README block {bi}", "exec"), {"_out": _out})
            docxcell.uninstall()
            for i, value in expected.items():
                with self.subTest(block=bi, line=lines[i]):
                    self.assertEqual(got[i], value, f"printed {got[i]!r}, README says {value!r}")
                    checked += 1
        self.assertGreaterEqual(checked, 6)


if __name__ == "__main__":
    unittest.main()
