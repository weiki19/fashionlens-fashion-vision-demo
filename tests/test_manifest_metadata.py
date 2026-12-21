from __future__ import annotations

from argparse import Namespace
from datetime import datetime, timezone
from pathlib import Path

from fashionlens.cli import _runtime_metadata


def test_runtime_metadata_records_full_cli_and_timing_scope() -> None:
    args = Namespace(
        input=Path("examples"),
        output=Path("results"),
        device="cpu",
        det_threshold=0.55,
        mask_alpha=0.48,
        max_side=960,
        dpi=170,
    )
    metadata = _runtime_metadata(args, datetime(2026, 12, 21, tzinfo=timezone.utc))
    assert metadata["schema_version"] == 2
    assert metadata["arguments"] == {
        "input": "examples",
        "output": "results",
        "device": "cpu",
        "det_threshold": 0.55,
        "mask_alpha": 0.48,
        "max_side": 960,
        "dpi": 170,
    }
    assert "Excludes the official input transform" in metadata["timing_scope"]["detection_ms"]
    assert "argmax" in metadata["timing_scope"]["segmentation_ms"]
    assert "render_panel" in metadata["timing_scope"]["render_ms"]
