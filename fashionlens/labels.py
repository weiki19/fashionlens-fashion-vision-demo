"""Shared labels, presentation colors, and model/application boundaries."""

from __future__ import annotations

# The course example lists seven COCO categories. FashionLens keeps the six
# categories that can reasonably appear as wearable or carried accessories.
DETECTION_LABELS: tuple[str, ...] = (
    "person",
    "backpack",
    "umbrella",
    "handbag",
    "tie",
    "suitcase",
)

CHINESE_LABELS: dict[str, str] = {
    "person": "人物",
    "backpack": "背包",
    "umbrella": "雨伞",
    "handbag": "手提包",
    "tie": "领带",
    "suitcase": "行李箱",
}

# Fixed, color-blind-friendly hues with sufficient separation for small masks.
MASK_PALETTE: tuple[tuple[int, int, int], ...] = (
    (20, 20, 24),
    (0, 114, 178),
    (230, 159, 0),
    (0, 158, 115),
    (240, 228, 66),
    (213, 94, 0),
    (86, 180, 233),
    (204, 121, 167),
    (166, 216, 84),
    (222, 143, 5),
    (128, 177, 211),
    (251, 128, 114),
    (141, 211, 199),
    (190, 186, 218),
    (255, 237, 111),
    (188, 128, 189),
    (128, 255, 193),
    (255, 255, 179),
    (141, 211, 229),
    (253, 180, 98),
    (179, 222, 105),
)

DETECTION_COLORS: dict[str, tuple[int, int, int]] = {
    "person": (230, 57, 70),
    "backpack": (29, 53, 87),
    "umbrella": (69, 123, 157),
    "handbag": (241, 91, 181),
    "tie": (255, 183, 3),
    "suitcase": (42, 157, 143),
}
