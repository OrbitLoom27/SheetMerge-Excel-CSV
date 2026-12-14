import tempfile
import unittest
from pathlib import Path

import app


class Tests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.folder = Path(self.tmp.name)

    def opts(self, *args):
        return app.parser().parse_args([str(self.folder), *args])

    def test_empty(self):
        with self.assertRaises(ValueError):
            app.execute(self.opts())

    def test_preview_change(self):
        self.sample()
        view, signature = app.execute(self.opts())
        self.assertIn("Preview only", view[0])
        self.assertFalse(any(p.is_dir() for p in self.folder.iterdir()))
        p = next(self.folder.iterdir())
        p.write_bytes(p.read_bytes() + b"extra")
        with self.assertRaisesRegex(ValueError, "changed"):
            app.execute(self.opts(), True, signature)


    def sample(self):
        (self.folder / "a.csv").write_text("ID,Name\n01,One\n02,=1+1\n,空\n", encoding="utf-8")
        wb = app.Workbook()
        ws = wb.active
        ws.append(["Name", "ID"])
        ws.append(["Other", "01"])
        ws.append(["Three", "03"])
        ws.append(["空", None])
        wb.save(self.folder / "b.xlsx")

    def test_key(self):
        self.sample()
        app.execute(self.opts("--key", "ID"), True)
        wb = app.load_workbook(next(self.folder.glob("*/merged.xlsx")))
        ws = wb.active
        self.assertEqual(ws.max_row, 6)
        self.assertEqual(ws["B3"].data_type, "s")
        self.assertEqual(ws["A5"].value, "03")
        wb.close()

    def test_headers_and_exact(self):
        self.sample()
        self.assertIn("5 rows", app.execute(self.opts())[0][2])
        (self.folder / "c.csv").write_text("X,Y\n1,2\n")
        with self.assertRaisesRegex(ValueError, "column names"):
            app.execute(self.opts())


if __name__ == "__main__":
    unittest.main()
