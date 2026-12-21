from __future__ import annotations

import numpy as np

from fashionlens.pipeline import InferenceResult
from fashionlens.visualize import render_panel


def test_render_panel_creates_nonempty_png(tmp_path) -> None:
    image = np.full((96, 128, 3), 220, dtype=np.uint8)
    mask = np.zeros((96, 128), dtype=np.uint8)
    mask[20:88, 30:90] = 15
    roi = np.zeros((96, 128), dtype=bool)
    roi[15:91, 25:95] = True
    result = InferenceResult(
        image_size=[128, 96],
        detections=[{"label": "person", "score": 0.9, "box": [25, 15, 95, 91]}],
        detection_ms=1.0,
        segmentation_ms=2.0,
        roi_coverage=float(roi.mean()),
        segmented_pixels_in_roi=4200,
        detected_semantic_classes=["person"],
        semantic_mask=mask,
        constrained_mask=np.where(roi, mask, 0),
        roi=roi,
    )
    output = render_panel(image, result, tmp_path / "panel.png", dpi=80)
    assert output.exists()
    assert output.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
