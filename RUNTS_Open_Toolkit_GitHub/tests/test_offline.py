import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))
from archivio import accesso, esporta, analizza, importa_campione
from categorie import rete_si, sezione
from portale import Errore
from pypdf import PdfWriter
from openpyxl import load_workbook


class OfflineTests(unittest.TestCase):
    def test_sections(self):
        self.assertEqual(sezione("Società di mutuo soccorso", False), "SMS")
        self.assertTrue(rete_si("Sì"))
        self.assertEqual(sezione("", True), "RETE")

    def test_empty_archive_export(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            with accesso(root) as db:
                self.assertEqual(db.execute("SELECT count(*) FROM storico").fetchone()[0], 0)
                with self.assertRaises(Errore):
                    importa_campione(db, root, root / "absent.zip")
                esporta(db, root)
            self.assertEqual(json.loads((root / "registro_fonti.json").read_text()), [])
            wb = load_workbook(root / "Registro_statuti.xlsx", read_only=True)
            try:
                self.assertIn("Documenti", wb.sheetnames)
            finally:
                wb.close()

    def test_pdf(self):
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "synthetic.pdf"
            w = PdfWriter()
            w.add_blank_page(width=100, height=100)
            with path.open("wb") as f:
                w.write(f)
            fmt, pages, size, digest = analizza(path)
            self.assertEqual((fmt, pages, size), ("PDF", 1, path.stat().st_size))
            self.assertEqual(len(digest), 64)


if __name__ == "__main__":
    unittest.main()
