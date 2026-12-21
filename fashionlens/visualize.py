"""Render a four-panel visual report for each FashionLens inference."""

from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from PIL import Image

from .core import blend_mask, draw_detections
from .pipeline import InferenceResult

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False


class _HiddenAxes:
    """Tiny adapter so draw_detections accepts a plotting axis."""

    def __init__(self) -> None:
        raise TypeError("Use PIL images through render_panel; adapter is not instantiated")


def _clean_axis(axis: plt.Axes, title: str) -> None:
    axis.set_title(title, fontsize=11, fontweight="bold", pad=8, color="#000000")
    axis.set_xticks([])
    axis.set_yticks([])
    for spine in axis.spines.values():
        spine.set_visible(False)


def render_panel(
    image_array: np.ndarray,
    result: InferenceResult,
    output_path: str | Path,
    mask_alpha: float = 0.48,
    dpi: int = 170,
) -> Path:
    """Save a reproducible input/detection/segmentation/constrained-view panel."""

    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)
    image = Image.fromarray(image_array)

    detection_panel = draw_detections(image, result.detections)
    raw_segmentation = blend_mask(image_array, result.semantic_mask, alpha=0.52)
    constraining_panel = blend_mask(
        image_array, result.semantic_mask, alpha=mask_alpha, roi=result.roi
    )
    constrained_image = Image.fromarray(constraining_panel)
    constrained_panel = draw_detections(constrained_image, result.detections)

    fig, axes = plt.subplots(2, 2, figsize=(12, 9.2), constrained_layout=True)
    fig.patch.set_facecolor("#f7f4ef")
    panels = (
        (image, "01  输入图像"),
        (detection_panel, "02  Faster R-CNN 检测"),
        (Image.fromarray(raw_segmentation), "03  DeepLabV3 语义预测"),
        (constrained_panel, "04  ROI 约束可视化"),
    )
    for axis, (panel, title) in zip(axes.flat, panels, strict=True):
        axis.imshow(panel)
        _clean_axis(axis, title)

    summary = f"目标数：{len(result.detections)}"
    if result.detected_semantic_classes:
        summary += "  |  掩码类别：" + "、".join(result.detected_semantic_classes)
    fig.suptitle(
        f"FashionLens 结果  ·  {summary}",
        fontsize=13.5,
        fontweight="bold",
        color="#000000",
    )
    fig.savefig(output, dpi=dpi, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    return output
