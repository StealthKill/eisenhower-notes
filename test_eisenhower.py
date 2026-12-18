import importlib.machinery, importlib.util, os, tempfile, unittest
from datetime import date, timedelta

loader = importlib.machinery.SourceFileLoader("eisenhower", os.path.join(os.path.dirname(os.path.abspath(__file__)), "Eisenhower.pyw"))
e = importlib.util.module_from_spec(importlib.util.spec_from_loader("eisenhower", loader))
loader.exec_module(e)


class Config(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        e.CONFIG = os.path.join(tmp.name, "config.json")

    def write(self, text):
        with open(e.CONFIG, "w", encoding="utf-8") as f:
            f.write(text)

    def test_fehlt(self):
        self.assertEqual(e.load_config(), {})

    def test_gueltig_auch_mit_bom(self):
        self.write('\ufeff{"autostart": false, "todo_client_id": "x"}')
        self.assertEqual(e.load_config(), {"autostart": False, "todo_client_id": "x"})

    def test_kaputt(self):
        for text in ('{"autostart": tru', "[]", ""):
            self.write(text)
            self.assertIsNone(e.load_config())


class Dateien(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.addCleanup(e.DEFEKT.clear)
        e.APPDIR = tmp.name
        self.path = os.path.join(tmp.name, "tasks.json")

    def test_fehlt(self):
        self.assertEqual(e.load(self.path), [])
        self.assertEqual(e.DEFEKT, [])

    def test_defekt_wird_gesichert(self):
        for inhalt in (b'[{"text": "Anr', b"", b"\xff\xfe", b"{}"):
            e.DEFEKT.clear()
            with open(self.path, "wb") as f:
                f.write(inhalt)
            self.assertEqual(e.load(self.path), [])
            e.save(self.path, [{"text": "neu"}])
            with open(e.DEFEKT[0], "rb") as f:
                self.assertEqual(f.read(), inhalt)
            self.assertEqual(e.load(self.path), [{"text": "neu"}])

    def test_abbruch_beim_speichern_laesst_alte_datei_heil(self):
        e.save(self.path, [{"text": "alt"}])
        with self.assertRaises(TypeError):
            e.save(self.path, [{"text": "neu"}, object()])
        self.assertEqual(e.load(self.path), [{"text": "alt"}])


class Aufgaben(unittest.TestCase):
    def test_quadrant(self):
        t = {"wichtig": True, "dringend": False}
        bald = (date.today() + timedelta(days=2)).strftime("%d.%m.%Y")
        self.assertEqual(e.quadrant(t), 1)
        self.assertEqual(e.quadrant({**t, "frist": bald}), 0)
        self.assertEqual(e.quadrant({"wichtig": False, "dringend": False}), 3)

    def test_abgleich(self):
        lokal = {"text": "nur PC", "wichtig": False, "dringend": False}
        fern = {"id": "1", "title": "Anruf", "due": "2026-12-03"}
        tasks, removed, pending, changed = e.merge_todo([lokal], [fern], [])
        self.assertTrue(changed)
        self.assertEqual((tasks[1]["text"], tasks[1]["frist"]), ("Anruf", "03.12.2026"))
        self.assertFalse(e.merge_todo(tasks, [fern], [])[3])
        rest, removed, _, _ = e.merge_todo(tasks, [], [])
        self.assertEqual((rest, removed[0]["text"]), ([lokal], "Anruf"))
        self.assertEqual(e.merge_todo([lokal], [fern], ["1"])[0], [lokal])


if __name__ == "__main__":
    unittest.main()
