import csv
import json
import tempfile
import unittest
from pathlib import Path

from backend.converters import convert_file
from PIL import Image


class ConverterTests(unittest.TestCase):
    def test_image_resize_fits_requested_dimensions_or_uses_exact_dimensions(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            source = root / "input.png"
            output_dir = root / "output"
            output_dir.mkdir()
            Image.new("RGB", (120, 60), "teal").save(source)

            fitted = convert_file(source, "png", output_dir, 200, 200)
            with Image.open(fitted) as image:
                self.assertEqual(image.size, (200, 100))

            stretched = convert_file(source, "png", output_dir, 200, 200, False)
            with Image.open(stretched) as image:
                self.assertEqual(image.size, (200, 200))

    def test_nested_json_values_remain_json_when_converted_to_csv(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            source = root / "input.json"
            output_dir = root / "output"
            output_dir.mkdir()
            source.write_text(
                json.dumps([{"profile": {"name": "Ada"}, "scores": [95, 98]}]),
                encoding="utf-8",
            )

            output = convert_file(source, "csv", output_dir)

            with output.open("r", encoding="utf-8-sig", newline="") as stream:
                rows = list(csv.reader(stream))
            self.assertEqual(rows[0], ["profile", "scores"])
            self.assertEqual(rows[1], ['{"name": "Ada"}', "[95, 98]"])


if __name__ == "__main__":
    unittest.main()
