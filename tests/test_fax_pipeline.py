import os
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

try:
    from PIL import Image, ImageDraw
except Exception:
    Image = None
    ImageDraw = None

ROOT = Path(__file__).resolve().parents[1]
CC = shutil.which(os.environ.get("CC", "gcc"))


@unittest.skipUnless(CC and Image is not None, "requires GCC/Clang and Pillow")
class FaxPipelineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        cls.work = Path(cls.temp.name)
        cls.generated = cls.work / "generated"
        subprocess.run([
            os.environ.get("PYTHON", "python3"), str(ROOT / "generator.py"),
            "--profile", str(ROOT / "profiles" / "gcc_c89.json"),
            "--outdir", str(cls.generated),
        ], check=True, capture_output=True, text=True)
        sources = [
            "fax_core.c", "fax_engine.c", "fax_g3.c", "fax_image.c",
            "fax_tables.c", "fax_thread.c", "fax_default_params.c",
            "fax_engine_test.c",
        ]
        cls.exe = cls.work / "fax_engine_test"
        cmd = [CC, "-std=c89", "-pedantic", "-Wall", "-Wextra", "-Werror",
               "-O2", "-pthread"]
        cmd += [str(cls.generated / s) for s in sources]
        cmd += ["-lm", "-o", str(cls.exe)]
        subprocess.run(cmd, check=True, capture_output=True, text=True)

    @classmethod
    def tearDownClass(cls):
        cls.temp.cleanup()

    def _make_sample_bmp(self, path, size=(600, 850), dpi=(75, 75), bg=(253, 253, 253)):
        img = Image.new("RGB", size, bg)
        draw = ImageDraw.Draw(img)
        draw.rectangle((40, 40, size[0] - 40, size[1] - 40), outline=(10, 10, 10), width=4)
        draw.rectangle((100, 150, 260, 300), fill=(220, 30, 30))
        draw.rectangle((300, 150, 460, 300), fill=(30, 30, 220))
        img.save(path, dpi=dpi)

    def test_physical_fit_g3_and_g4_tiff_roundtrip(self):
        bmp = self.work / "a4_75dpi.bmp"
        self._make_sample_bmp(bmp, size=(600, 850), dpi=(75, 75))

        subprocess.run([
            str(self.exe), str(bmp), str(self.work / "g3_fine"), "apply",
            "--codec", "g3", "--fax-res", "fine", "--fit", "physical",
        ], check=True, capture_output=True, text=True)
        g3_tif = Image.open(self.work / "g3_fine_best_g3.tif")
        g3_pgm = Image.open(self.work / "g3_fine_best.pgm").convert("1")
        self.assertEqual(g3_tif.size[0], 1728)
        self.assertEqual(g3_tif.info.get("compression"), "group3")
        self.assertEqual(tuple(round(x) for x in g3_tif.info["dpi"]), (204, 196))
        self.assertEqual(g3_tif.convert("1").tobytes(), g3_pgm.tobytes())
        # Left/right white margin from physical A4 fit (600 * 204 / 75 = 1632 < 1728)
        self.assertEqual(g3_tif.getpixel((0, 10)), 255)
        self.assertEqual(g3_tif.getpixel((1727, 10)), 255)

        subprocess.run([
            str(self.exe), str(bmp), str(self.work / "g4_norm"), "apply",
            "--codec", "g4", "--fax-res", "normal", "--fit", "physical",
        ], check=True, capture_output=True, text=True)
        g4_tif = Image.open(self.work / "g4_norm_best_g4.tif")
        g4_pgm = Image.open(self.work / "g4_norm_best.pgm").convert("1")
        self.assertEqual(g4_tif.size[0], 1728)
        self.assertLess(g4_tif.size[1], g3_tif.size[1])
        self.assertEqual(g4_tif.info.get("compression"), "group4")
        self.assertEqual(tuple(round(x) for x in g4_tif.info["dpi"]), (204, 98))
        self.assertEqual(g4_tif.convert("1").tobytes(), g4_pgm.tobytes())

    def test_raw_streams_sfine_and_job_file_with_special_filename(self):
        bmp = self.work / "--weird name (1).bmp"
        self._make_sample_bmp(bmp, size=(600, 850), dpi=(75, 75))

        job = self.work / "job_sfine.txt"
        raw_g3 = self.work / "out_sfine.g3"
        raw_g4 = self.work / "out_sfine.g4"

        for codec, out_file in (("g3", raw_g3), ("g4", raw_g4)):
            job.write_text(
                f"input={bmp}\n"
                f"output_prefix={self.work / ('pref_' + codec)}\n"
                f"output_file={out_file}\n"
                f"mode=apply\n"
                f"codec={codec}\n"
                f"container=raw\n"
                f"fax_res=sfine\n"
                f"color=min_rgb\n"
                f"white_floor=252\n",
                encoding="utf-8",
            )
            subprocess.run([str(self.exe), "--job", str(job)],
                           check=True, capture_output=True, text=True)
            self.assertTrue(out_file.exists())
            self.assertGreater(out_file.stat().st_size, 100)

        # Page count query works even on BMP (returns 1)
        pg = subprocess.run([str(self.exe), "--page-count", str(bmp)],
                            check=True, capture_output=True, text=True)
        self.assertEqual(pg.stdout.strip(), "1")

    def test_color_profiles_and_white_floor(self):
        bmp = self.work / "color_test.bmp"
        # Pure red left, pure blue right, near-white (253) top, paper shade (210) bottom
        img = Image.new("RGB", (400, 200), (253, 253, 253))
        draw = ImageDraw.Draw(img)
        draw.rectangle((0, 0, 199, 199), fill=(220, 20, 20))
        draw.rectangle((200, 0, 399, 199), fill=(20, 20, 220))
        img.save(bmp, dpi=(96, 96))

        subprocess.run([
            str(self.exe), str(bmp), str(self.work / "col_red"), "apply",
            "--color", "red", "--fit", "width", "--gamma", "1.0",
        ], check=True, capture_output=True, text=True)
        subprocess.run([
            str(self.exe), str(bmp), str(self.work / "col_blue"), "apply",
            "--color", "blue", "--fit", "width", "--gamma", "1.0",
        ], check=True, capture_output=True, text=True)

        red_pgm = Image.open(self.work / "col_red_best.pgm")
        blue_pgm = Image.open(self.work / "col_blue_best.pgm")
        # In --color red, left half (red=220) is much brighter than right half (red=20)
        # In --color blue, left half (blue=20) is much darker than right half (blue=220)
        red_left = sum(red_pgm.crop((10, 10, 800, 800)).getdata())
        red_right = sum(red_pgm.crop((900, 10, 1700, 800)).getdata())
        blue_left = sum(blue_pgm.crop((10, 10, 800, 800)).getdata())
        blue_right = sum(blue_pgm.crop((900, 10, 1700, 800)).getdata())
        self.assertGreater(red_left, red_right)
        self.assertLess(blue_left, blue_right)


if __name__ == "__main__":
    unittest.main()
