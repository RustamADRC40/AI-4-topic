import csv
import json
import tempfile
import unittest
from pathlib import Path

from scripts.prepare_ember import prepare_ember


class PrepareEmberTests(unittest.TestCase):
    def test_converts_numeric_features_and_skips_unlabeled_records(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            source = root / "input.jsonl"
            destination = root / "processed" / "features.csv"
            records = [
                {
                    "sha256": "safe-fixture-id",
                    "label": 0,
                    "features": {
                        "general": {"size": 120, "is_dll": False},
                        "histogram": [1, 2],
                        "sections": [{"size": 10}, {"size": 30}],
                    },
                },
                {
                    "label": 1,
                    "features": {"general": {"size": 300}, "histogram": [4, 5]},
                },
                {"label": -1, "features": {"general": {"size": 900}}},
            ]
            source.write_text(
                "".join(json.dumps(record) + "\n" for record in records),
                encoding="utf-8",
            )

            summary = prepare_ember([source], destination)

            with destination.open(newline="", encoding="utf-8") as converted_file:
                rows = list(csv.DictReader(converted_file))

            self.assertEqual(summary["rows_written"], 2)
            self.assertEqual(summary["unlabeled_or_invalid_rows_skipped"], 1)
            self.assertEqual([row["is_malware"] for row in rows], ["0", "1"])
            self.assertNotIn("sha256", rows[0])
            self.assertNotIn("label", rows[0])
            self.assertEqual(rows[0]["general.is_dll"], "0")
            self.assertEqual(rows[0]["sections.size.__mean"], "20.0")
            self.assertEqual(rows[1]["sections.size.__mean"], "")

    def test_row_limit_applies_to_labeled_records(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            source = root / "input.jsonl"
            destination = root / "features.csv"
            records = [
                {"label": -1, "value": 0},
                {"label": 0, "value": 1},
                {"label": 1, "value": 2},
            ]
            source.write_text(
                "".join(json.dumps(record) + "\n" for record in records),
                encoding="utf-8",
            )

            summary = prepare_ember([source], destination, limit=1)

            self.assertEqual(summary["rows_written"], 1)
            with destination.open(newline="", encoding="utf-8") as converted_file:
                self.assertEqual(len(list(csv.DictReader(converted_file))), 1)

    def test_refuses_to_overwrite_an_input_file(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            source = Path(temporary_directory) / "input.jsonl"
            source.write_text('{"label": 0, "value": 1}\n', encoding="utf-8")

            with self.assertRaisesRegex(ValueError, "must not overwrite"):
                prepare_ember([source], source)

            self.assertEqual(source.read_text(encoding="utf-8"), '{"label": 0, "value": 1}\n')


if __name__ == "__main__":
    unittest.main()