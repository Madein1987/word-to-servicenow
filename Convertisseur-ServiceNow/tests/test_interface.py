"""Parcours Tkinter avec dialogues simulés et presse-papiers de test."""

from pathlib import Path
import gc
from tempfile import TemporaryDirectory
from time import monotonic, sleep
import tkinter as tk
import unittest
from unittest.mock import patch

from app import Application
from test_conversion import ROOM, code_from_docx


class Interface(unittest.TestCase):
    def setUp(self):
        # Libérer les interpréteurs des tests précédents sur le fil principal.
        gc.collect()
        self.root = tk.Tk()
        self.root.withdraw()
        self.app = Application(self.root)
        self.addCleanup(self.app.close)

    def attendre(self):
        deadline = monotonic() + 10
        while self.app.busy and monotonic() < deadline:
            self.root.update()
            sleep(.005)
        self.assertFalse(self.app.busy, "La conversion ne s’est pas terminée.")

    def choisir_et_convertir(self):
        with patch("app.filedialog.askopenfilename", return_value=str(ROOM)):
            self.app.choose_btn.invoke()
        self.app.convert_btn.invoke()
        self.attendre()
        self.assertIsNotNone(self.app.result)

    def test_choix_conversion_copie_et_exports(self):
        self.assertTrue(self.app.copy_btn.instate(["disabled"]))
        self.choisir_et_convertir()
        code = self.app.result.html
        self.assertEqual(self.app.code.get("1.0", "end-1c"), code)
        with patch.object(self.root, "clipboard_clear") as clear, patch.object(self.root, "clipboard_append") as copy:
            self.app.copy_btn.invoke()
            clear.assert_called_once()
            copy.assert_called_once_with(code)
        with TemporaryDirectory() as tmp:
            for i, ext in enumerate((".html", ".txt", ".docx")):
                path = Path(tmp) / ("sortie" + ext)
                with patch("app.filedialog.asksaveasfilename", return_value=str(path)):
                    self.app.menu.invoke(i)
                self.assertEqual(code_from_docx(path) if ext == ".docx" else path.read_text("utf-8"), code)

    def test_apercu_local_et_annulation(self):
        self.choisir_et_convertir()
        before = self.app.result
        with patch("app.webbrowser.open", return_value=True) as open_tab:
            self.app.preview_btn.invoke()
            self.assertTrue(open_tab.call_args.args[0].startswith("file:"))
        document = (Path(self.app.previews.name) / "apercu.html").read_text("utf-8")
        self.assertIn("default-src 'none'", document)
        self.assertIn("Avant la réservation", document)
        with patch("app.filedialog.askopenfilename", return_value=""):
            self.app.choose_btn.invoke()
        self.assertIs(self.app.result, before)

    def test_nouveau_fichier_et_erreur(self):
        self.choisir_et_convertir()
        with TemporaryDirectory() as tmp:
            bad = Path(tmp) / "mauvais.docx"
            bad.write_bytes(b"docx invalide")
            self.app.set_source(bad)
            self.assertIsNone(self.app.result)
            self.assertEqual(self.app.code.get("1.0", "end-1c"), "")
            with patch("app.messagebox.showerror") as error:
                self.app.convert_btn.invoke()
                self.attendre()
                error.assert_called_once()
        self.assertTrue(self.app.copy_btn.instate(["disabled"]))
        self.assertTrue(self.app.choose_btn.instate(["!disabled"]))
