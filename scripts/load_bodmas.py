"""Load BODMAS feature vectors without reading or executing PE samples."""

from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd


def load_bodmas(
    path: str | Path,
    max_rows: int | None = 30_000,
    random_state: int = 42,
) -> tuple[pd.DataFrame, dict[str, int | bool]]:
    """Return a validated, optionally stratified BODMAS feature sample."""
    with np.load(path, allow_pickle=False) as archive:
        if not {"X", "y"}.issubset(archive.files):
            raise ValueError("BODMAS NPZ must contain arrays named 'X' and 'y'.")
        features = archive["X"]
        labels = archive["y"]

    if features.ndim != 2 or labels.ndim != 1 or features.shape[0] != labels.shape[0]:
        raise ValueError("BODMAS arrays must have shapes (n_samples, n_features) and (n_samples,).")
    if not np.isfinite(features).all():
        raise ValueError("BODMAS features contain NaN or infinite values.")
    if not np.isin(labels, [0, 1]).all():
        raise ValueError("BODMAS labels must contain only 0 (benign) and 1 (malicious).")
    if max_rows is not None and max_rows < 2:
        raise ValueError("max_rows must be at least 2 or None.")

    source_rows = int(labels.shape[0])
    sampled = max_rows is not None and source_rows > max_rows
    if sampled:
        classes, class_counts = np.unique(labels, return_counts=True)
        if len(classes) != 2 or max_rows < len(classes):
            raise ValueError("A stratified sample requires both classes and max_rows >= 2.")
        exact_quotas = class_counts / class_counts.sum() * max_rows
        quotas = np.floor(exact_quotas).astype(int)
        for index in np.argsort(-(exact_quotas - quotas))[: max_rows - int(quotas.sum())]:
            quotas[index] += 1

        rng = np.random.default_rng(random_state)
        selected = np.concatenate([
            rng.choice(np.flatnonzero(labels == label), size=int(quota), replace=False)
            for label, quota in zip(classes, quotas)
        ])
        rng.shuffle(selected)
        features = features[selected]
        labels = labels[selected]

    dataframe = pd.DataFrame(features, columns=[f"feature_{index:04d}" for index in range(features.shape[1])])
    dataframe["is_malware"] = labels.astype(np.int8, copy=False)
    metadata = {
        "source_rows": source_rows,
        "loaded_rows": int(len(dataframe)),
        "feature_count": int(features.shape[1]),
        "sampled": bool(sampled),
    }
    return dataframe, metadata