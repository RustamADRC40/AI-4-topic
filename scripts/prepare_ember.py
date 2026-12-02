"""Convert pre-extracted EMBER JSONL features into the project's CSV schema.

This script only reads feature metadata. It never opens or executes PE samples.
"""

from __future__ import annotations

import argparse
import csv
import json
import math
from collections import defaultdict
from pathlib import Path
from typing import Any, Iterator


TARGET = "is_malware"
IDENTIFIER_FIELDS = {
    "label",
    "sha256",
    "md5",
    "filename",
    "file_name",
    "path",
    "filepath",
    "file_path",
    "sample_id",
    "id",
    "appeared",
    "timestamp",
}


def _numeric(value: Any) -> int | float | None:
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)) and math.isfinite(value):
        return value
    return None


def _flatten(value: Any, prefix: str = "") -> dict[str, int | float]:
    """Flatten numeric fields; summarize variable-length lists of objects."""
    flattened: dict[str, int | float] = {}

    if isinstance(value, dict):
        for key, child in value.items():
            name = f"{prefix}.{key}" if prefix else str(key)
            key_name = str(key).lower()
            if key_name in IDENTIFIER_FIELDS or key_name.endswith("_hash"):
                continue
            flattened.update(_flatten(child, name))
        return flattened

    scalar = _numeric(value)
    if scalar is not None:
        if prefix:
            flattened[prefix] = scalar
        return flattened

    if not isinstance(value, list) or not value:
        return flattened

    if all(_numeric(item) is not None for item in value):
        for index, item in enumerate(value):
            flattened[f"{prefix}[{index}]"] = _numeric(item)  # type: ignore[assignment]
        return flattened

    if all(isinstance(item, dict) for item in value):
        values_by_name: dict[str, list[float]] = defaultdict(list)
        for item in value:
            for name, item_value in _flatten(item).items():
                values_by_name[name].append(float(item_value))
        for name, values in values_by_name.items():
            base = f"{prefix}.{name}"
            flattened[f"{base}.__mean"] = sum(values) / len(values)
            flattened[f"{base}.__min"] = min(values)
            flattened[f"{base}.__max"] = max(values)
        flattened[f"{prefix}.__count"] = len(value)

    return flattened


def _iter_records(paths: list[Path]) -> Iterator[tuple[Path, int, dict[str, Any]]]:
    for path in paths:
        with path.open("r", encoding="utf-8") as source:
            for line_number, line in enumerate(source, start=1):
                if not line.strip():
                    continue
                try:
                    record = json.loads(line)
                except json.JSONDecodeError as error:
                    raise ValueError(f"Invalid JSON in {path}:{line_number}: {error}") from error
                if not isinstance(record, dict):
                    raise ValueError(f"Expected a JSON object in {path}:{line_number}.")
                yield path, line_number, record


def _labeled_features(record: dict[str, Any]) -> tuple[int, dict[str, int | float]] | None:
    label = record.get("label")
    if label not in (0, 1):
        return None
    feature_data = record.get("features")
    if not isinstance(feature_data, dict):
        feature_data = record
    features = _flatten(feature_data)
    if not features:
        raise ValueError("A labeled record contains no numeric features.")
    return int(label), features


def prepare_ember(input_paths: list[Path], output_path: Path, limit: int | None = None) -> dict[str, int]:
    """Write labeled EMBER feature records and return conversion counts."""
    if not input_paths:
        raise ValueError("At least one input JSONL file is required.")
    if limit is not None and limit < 1:
        raise ValueError("The row limit must be greater than zero.")
    output_resolved = output_path.resolve()
    if any(path.resolve() == output_resolved for path in input_paths):
        raise ValueError("The output path must not overwrite an input JSONL file.")

    feature_names: set[str] = set()
    labeled_count = 0
    skipped_count = 0

    for _, _, record in _iter_records(input_paths):
        converted = _labeled_features(record)
        if converted is None:
            skipped_count += 1
            continue
        _, features = converted
        feature_names.update(features)
        labeled_count += 1
        if limit is not None and labeled_count >= limit:
            break

    if labeled_count == 0:
        raise ValueError("No records with label 0 or 1 were found.")

    columns = sorted(feature_names)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    written_count = 0
    remaining_skipped = 0
    with output_path.open("w", encoding="utf-8", newline="") as destination:
        writer = csv.DictWriter(destination, fieldnames=[TARGET, *columns], extrasaction="raise")
        writer.writeheader()
        for _, _, record in _iter_records(input_paths):
            converted = _labeled_features(record)
            if converted is None:
                remaining_skipped += 1
                continue
            label, features = converted
            unexpected = features.keys() - feature_names
            if unexpected:
                raise ValueError(f"Feature schema changed between passes: {sorted(unexpected)[:5]}")
            writer.writerow({TARGET: label, **features})
            written_count += 1
            if limit is not None and written_count >= limit:
                break

    return {
        "rows_written": written_count,
        "features_written": len(columns),
        "unlabeled_or_invalid_rows_skipped": max(skipped_count, remaining_skipped),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("inputs", nargs="+", type=Path, help="EMBER pre-extracted JSONL feature files")
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("data/processed/ember_features.csv"),
        help="Destination CSV (default: data/processed/ember_features.csv)",
    )
    parser.add_argument("--limit", type=int, help="Optional labeled-row limit for a small smoke-test export")
    args = parser.parse_args()

    summary = prepare_ember(args.inputs, args.output, args.limit)
    print(f"CSV: {args.output}")
    for name, value in summary.items():
        print(f"{name}: {value}")
    print("Only pre-extracted numeric features were processed; no PE samples were executed.")


if __name__ == "__main__":
    main()