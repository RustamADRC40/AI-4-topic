import tempfile
import unittest
from pathlib import Path

import numpy as np

from scripts.load_bodmas import load_bodmas


class LoadBodmasTests(unittest.TestCase):
    def test_loads_reproducible_stratified_sample(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "bodmas.npz"
            features = np.arange(80, dtype=np.float32).reshape(20, 4)
            labels = np.array([0] * 12 + [1] * 8, dtype=np.int32)
            np.savez_compressed(path, X=features, y=labels)

            first, metadata = load_bodmas(path, max_rows=10, random_state=7)
            second, _ = load_bodmas(path, max_rows=10, random_state=7)

            self.assertEqual(first.shape, (10, 5))
            self.assertEqual(first["is_malware"].value_counts().to_dict(), {0: 6, 1: 4})
            self.assertTrue(first.equals(second))
            self.assertEqual(metadata["source_rows"], 20)
            self.assertTrue(metadata["sampled"])

    def test_rejects_non_binary_labels(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            path = Path(temporary_directory) / "bad_labels.npz"
            np.savez_compressed(
                path,
                X=np.ones((4, 2), dtype=np.float32),
                y=np.array([0, 1, -1, 1]),
            )

            with self.assertRaisesRegex(ValueError, "only 0 .* and 1"):
                load_bodmas(path, max_rows=None)


if __name__ == "__main__":
    unittest.main()