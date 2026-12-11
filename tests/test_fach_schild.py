import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import lager_label as L  # noqa: E402


class ParseFachLinesTest(unittest.TestCase):
    def test_full_line(self):
        self.assertEqual(L.parse_fach_lines("C 05 | 11-15 | OETIKER"),
                         [{"box": "C 05", "vb": "11 bis 15", "brand": "OETIKER"}])

    def test_variants(self):
        items = L.parse_fach_lines("C 06 | 1 bis 10\n\nK 14\nA 01 | 3–4 | Marke")
        self.assertEqual([i["vb"] for i in items], ["1 bis 10", "", "3 bis 4"])
        self.assertEqual(items[1], {"box": "K 14", "vb": "", "brand": ""})

    def test_file_stem(self):
        item = {"box": "C 05", "vb": "11 bis 15", "brand": "X"}
        self.assertEqual(L.fach_file_stem(item), "C05_11-15")


@unittest.skipIf(L.win32gui is None or L.m3d is None, "pywin32/manifold3d fehlt")
class FachMeshTest(unittest.TestCase):
    def test_mesh_builds(self):
        o = dict(kind="fach", width=300.0, height=200.0, thick=4.0, depth=0.6, radius=20.0,
                 border=True, holes=True, f_box=40.0, f_vb=30.0, f_brand=22.0)
        item = L.parse_fach_lines("C 05 | 11-15 | OETIKER")[0]
        self.assertGreater(len(L.build_sign_mesh(item, o)), 1000)

    def test_color_3mf(self):
        import tempfile, zipfile
        o = dict(kind="fach", width=300.0, height=200.0, thick=4.0, depth=0.6, radius=20.0,
                 border=True, holes=True, f_box=40.0, f_vb=30.0, f_brand=22.0,
                 format="3mf", fil_plate=1, fil_text=2)
        item = L.parse_fach_lines("C 05 | 11-15 | OETIKER")[0]
        plate, inlay = L.build_sign_parts(item, o)
        # Einlage füllt die Vertiefung exakt, keine Überlappung
        self.assertAlmostEqual((plate ^ inlay).volume(), 0.0, places=3)
        with tempfile.TemporaryDirectory() as d:
            path = d + "/t.3mf"
            L.App.write_sign_file(path, item, o)
            with zipfile.ZipFile(path) as z:
                cfg = z.read("Metadata/model_settings.config").decode()
                self.assertIn("3D/Objects/object_1.model", z.namelist())
        self.assertIn('value="Schrift"', cfg)
        self.assertEqual(cfg.count('key="extruder" value="2"'), 1)


if __name__ == "__main__":
    unittest.main()
