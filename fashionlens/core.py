"""Pure image-processing helpers shared by inference, tests, and rendering."""

from __future__ import annotations

from collections.abc import Sequence

import numpy as np
from PIL import Image, ImageDraw, ImageFont

from .labels import DETECTION_COLORS, DETECTION_LABELS, MASK_PALETTE


def detection_name_to_id(categories: Sequence[str]) -> dict[str, int]:
    """Map supported display names to their model label indices."""

    index = {name: i for i, name in enumerate(categories)}
    missing = [name for name in DETECTION_LABELS if name not in index]
    if missing:
        raise ValueError(f"Detection metadata is missing labels: {missing}")
    return {name: index[name] for name in DETECTION_LABELS}


def filter_detections(
    boxes: np.ndarray,
    scores: np.ndarray,
    label_ids: np.ndarray,
    category_names: Sequence[str],
    score_threshold: float,
) -> list[dict[str, object]]:
    """Keep supported, sufficiently confident detections in stable order."""

    supported = set(DETECTION_LABELS)
    kept: list[dict[str, object]] = []
    for box, score, label_id in zip(boxes, scores, label_ids, strict=True):
        if not 0 <= int(label_id) < len(category_names):
            continue
        name = category_names[int(label_id)]
        if name not in supported or float(score) < score_threshold:
            continue
        x1, y1, x2, y2 = (float(value) for value in box)
        if x2 <= x1 or y2 <= y1:
            continue
        kept.append(
            {
                "label": name,
                "score": float(score),
                "box": [x1, y1, x2, y2],
            }
        )
    return kept


def suppress_contained_duplicates(
    detections: Sequence[dict[str, object]],
    containment_threshold: float = 0.85,
) -> list[dict[str, object]]:
    """Remove lower-score boxes of the same class nested in a kept box.

    This complements the detector's IoU-based non-maximum suppression. A small
    upper-body box and a full-body box can have low IoU even when the former is
    almost entirely contained in the latter. Boxes for different classes are
    never compared, so a tie inside a person remains a separate detection.
    """

    if not 0.0 < containment_threshold <= 1.0:
        raise ValueError("containment_threshold must be in (0, 1]")
    kept: list[dict[str, object]] = []
    for candidate in sorted(detections, key=lambda row: float(row["score"]), reverse=True):
        cx1, cy1, cx2, cy2 = (float(value) for value in candidate["box"])
        candidate_area = max(0.0, cx2 - cx1) * max(0.0, cy2 - cy1)
        duplicate = False
        for accepted in kept:
            if accepted["label"] != candidate["label"]:
                continue
            ax1, ay1, ax2, ay2 = (float(value) for value in accepted["box"])
            intersection = max(0.0, min(cx2, ax2) - max(cx1, ax1)) * max(
                0.0, min(cy2, ay2) - max(cy1, ay1)
            )
            if candidate_area and intersection / candidate_area >= containment_threshold:
                duplicate = True
                break
        if not duplicate:
            kept.append(candidate)
    return kept


def detection_roi(
    detections: Sequence[dict[str, object]], image_size: tuple[int, int]
) -> np.ndarray:
    """Return a boolean union of all detected boxes.

    ``image_size`` follows PIL's ``(width, height)`` convention.
    """

    width, height = image_size
    roi = np.zeros((height, width), dtype=bool)
    for detection in detections:
        box = detection["box"]
        if not isinstance(box, (list, tuple)) or len(box) != 4:
            raise ValueError("Each detection box must contain four coordinates")
        x1, y1, x2, y2 = np.asarray(box, dtype=float)
        left = max(0, min(width, int(np.floor(x1))))
        top = max(0, min(height, int(np.floor(y1))))
        right = max(0, min(width, int(np.ceil(x2))))
        bottom = max(0, min(height, int(np.ceil(y2))))
        if right > left and bottom > top:
            roi[top:bottom, left:right] = True
    return roi


def constrain_mask(mask: np.ndarray, roi: np.ndarray) -> np.ndarray:
    """Zero semantic predictions outside detection regions."""

    if mask.shape != roi.shape:
        raise ValueError(f"Mask shape {mask.shape} does not match ROI {roi.shape}")
    return np.where(roi, mask, 0).astype(mask.dtype, copy=False)


def colorize_mask(mask: np.ndarray) -> np.ndarray:
    """Map an integer class mask to an RGB image."""

    if mask.ndim != 2:
        raise ValueError("A semantic mask must be a two-dimensional array")
    palette = np.asarray(MASK_PALETTE, dtype=np.uint8)
    if mask.size and (mask.min() < 0 or mask.max() >= len(palette)):
        raise ValueError(f"Mask values must be in [0, {len(palette) - 1}]")
    return palette[mask]


def resize_to_max_side(image: Image.Image, max_side: int) -> Image.Image:
    """Downscale an oversized input while preserving aspect ratio."""

    if max_side <= 0:
        raise ValueError("max_side must be positive")
    width, height = image.size
    longest = max(width, height)
    if longest <= max_side:
        return image.copy()
    scale = max_side / longest
    new_size = (max(1, round(width * scale)), max(1, round(height * scale)))
    return image.resize(new_size, Image.Resampling.LANCZOS)


def blend_mask(
    image: np.ndarray,
    mask: np.ndarray,
    alpha: float,
    roi: np.ndarray | None = None,
) -> np.ndarray:
    """Alpha-blend non-background mask colors over an RGB array."""

    if not 0.0 <= alpha <= 1.0:
        raise ValueError("alpha must be between zero and one")
    if image.ndim != 3 or image.shape[:2] != mask.shape or image.shape[2] != 3:
        raise ValueError("Image and mask dimensions are incompatible")
    colors = colorize_mask(mask).astype(np.float32)
    base = image.astype(np.float32)
    visible = mask != 0
    if roi is not None:
        if roi.shape != mask.shape:
            raise ValueError("ROI and mask dimensions are incompatible")
        visible &= roi
    blended = base.copy()
    blended[visible] = (1.0 - alpha) * base[visible] + alpha * colors[visible]
    return np.clip(blended, 0, 255).astype(np.uint8)


def _load_font(size: int) -> ImageFont.ImageFont:
    candidates = (
        "DejaVuSans-Bold.ttf",
        "Arial Bold.ttf",
        "arialbd.ttf",
        "C:/Windows/Fonts/arialbd.ttf",
    )
    for candidate in candidates:
        try:
            return ImageFont.truetype(candidate, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


def draw_detections(
    image: Image.Image,
    detections: Sequence[dict[str, object]],
    line_width: int | None = None,
) -> Image.Image:
    """Draw boxes and labels on a copy of ``image``."""

    canvas = image.convert("RGB").copy()
    draw = ImageDraw.Draw(canvas)
    shortest = min(canvas.size)
    width = line_width or max(2, round(shortest / 220))
    font = _load_font(max(13, round(shortest / 34)))
    for detection in detections:
        name = str(detection["label"])
        score = float(detection["score"])
        box = tuple(float(value) for value in detection["box"])
        color = DETECTION_COLORS.get(name, (255, 255, 255))
        draw.rectangle(box, outline=color, width=width)
        text = f"{name} {score:.2f}"
        text_box = draw.textbbox((0, 0), text, font=font)
        text_width = text_box[2] - text_box[0]
        text_height = text_box[3] - text_box[1]
        x = max(0, min(round(box[0]), canvas.width - text_width - 8))
        y = max(0, round(box[1]) - text_height - 8)
        draw.rectangle(
            (x, y, x + text_width + 8, y + text_height + 8),
            fill=color,
        )
        draw.text((x + 4, y + 2), text, fill=(15, 15, 15), font=font)
    return canvas
