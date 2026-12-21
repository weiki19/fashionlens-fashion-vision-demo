from __future__ import annotations

import numpy as np
import pytest
from PIL import Image

from fashionlens.core import (
    blend_mask,
    colorize_mask,
    constrain_mask,
    detection_name_to_id,
    detection_roi,
    filter_detections,
    resize_to_max_side,
)


def test_filter_detections_keeps_supported_high_scores() -> None:
    names = ("person", "chair", "handbag")
    rows = filter_detections(
        boxes=np.array([[1, 2, 5, 8], [0, 0, 3, 3], [2, 2, 8, 8]], dtype=float),
        scores=np.array([0.91, 0.99, 0.54]),
        label_ids=np.array([0, 1, 2]),
        category_names=names,
        score_threshold=0.55,
    )
    assert rows == [{"label": "person", "score": 0.91, "box": [1.0, 2.0, 5.0, 8.0]}]


def test_detection_roi_is_clipped_and_counts_union() -> None:
    detections = [
        {"label": "person", "score": 0.9, "box": [-3, -2, 3.2, 3.1]},
        {"label": "handbag", "score": 0.8, "box": [2, 2, 20, 20]},
    ]
    roi = detection_roi(detections, (6, 5))
    assert roi.shape == (5, 6)
    assert roi[0, 0]
    assert roi[-1, -1]
    assert roi.sum() == 24


def test_roi_constraint_only_changes_pixels_outside_region() -> None:
    mask = np.array([[0, 1, 1], [2, 2, 0]], dtype=np.uint8)
    roi = np.array([[False, True, True], [False, False, True]], dtype=bool)
    constrained = constrain_mask(mask, roi)
    np.testing.assert_array_equal(constrained, np.array([[0, 1, 1], [0, 0, 0]]))
    np.testing.assert_array_equal(mask, np.array([[0, 1, 1], [2, 2, 0]]))


def test_colorize_and_blend_mask() -> None:
    mask = np.array([[0, 1], [2, 0]], dtype=np.uint8)
    colors = colorize_mask(mask)
    assert colors.shape == (2, 2, 3)
    image = np.full((2, 2, 3), 255, dtype=np.uint8)
    roi = np.array([[False, True], [True, True]])
    blended = blend_mask(image, mask, alpha=0.5, roi=roi)
    np.testing.assert_array_equal(blended[0, 0], image[0, 0])
    assert blended[0, 1, 0] < 255


def test_resize_preserves_aspect_ratio_and_small_images() -> None:
    image = Image.new("RGB", (400, 200), "white")
    resized = resize_to_max_side(image, 100)
    assert resized.size == (100, 50)
    assert resize_to_max_side(resized, 100).size == (100, 50)


def test_detection_metadata_requires_every_supported_label() -> None:
    with pytest.raises(ValueError, match="missing labels"):
        detection_name_to_id(("person", "__background__", "handbag"))
