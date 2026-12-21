"""Run both pretrained models and convert their predictions to plain data."""

from __future__ import annotations

import time
from dataclasses import asdict, dataclass
from typing import Any

import numpy as np
import torch
from PIL import Image
import torchvision.transforms.functional as tv_functional
from torchvision.transforms import InterpolationMode

from .core import (
    constrain_mask,
    detection_name_to_id,
    detection_roi,
    filter_detections,
    suppress_contained_duplicates,
)
from .labels import DETECTION_LABELS
from .models import ModelBundle


@dataclass
class InferenceResult:
    """JSON-serializable outputs for one image."""

    image_size: list[int]
    detections: list[dict[str, object]]
    detection_ms: float
    segmentation_ms: float
    roi_coverage: float
    segmented_pixels_in_roi: int
    detected_semantic_classes: list[str]
    semantic_mask: np.ndarray
    constrained_mask: np.ndarray
    roi: np.ndarray

    def summary(self) -> dict[str, Any]:
        data = asdict(self)
        data.pop("semantic_mask")
        data.pop("constrained_mask")
        data.pop("roi")
        data["detection_ms"] = round(self.detection_ms, 2)
        data["segmentation_ms"] = round(self.segmentation_ms, 2)
        data["roi_coverage"] = round(self.roi_coverage, 6)
        return data


def _to_rgb_array(image: Image.Image) -> np.ndarray:
    return np.asarray(image.convert("RGB"), dtype=np.uint8)


def infer_image(
    image: Image.Image,
    models: ModelBundle,
    detection_threshold: float = 0.55,
    supported_labels: tuple[str, ...] = DETECTION_LABELS,
) -> tuple[InferenceResult, np.ndarray]:
    """Infer on an RGB PIL image without modifying model weights."""

    image = image.convert("RGB")
    # Applying the transforms attached to each official weight enum is
    # essential: detection expects scaled [0, 1] tensors, while DeepLabV3
    # additionally expects ImageNet normalization and its documented resize.
    detection_input = (
        models.detection_transform(image).unsqueeze(0).to(models.device)
    )
    segmentation_input = (
        models.segmentation_transform(image).unsqueeze(0).to(models.device)
    )
    label_map = detection_name_to_id(models.detection_categories)
    allowed_indices = {label_map[name] for name in supported_labels}

    with torch.inference_mode():
        start = time.perf_counter()
        raw_detection = models.detector(detection_input)[0]
        if models.device.type == "cuda":
            torch.cuda.synchronize(models.device)
        detection_ms = (time.perf_counter() - start) * 1000.0

        boxes = raw_detection["boxes"].detach().cpu().numpy()
        scores = raw_detection["scores"].detach().cpu().numpy()
        label_ids = raw_detection["labels"].detach().cpu().numpy()
        allowed = np.isin(label_ids, list(allowed_indices))
        boxes, scores, label_ids = boxes[allowed], scores[allowed], label_ids[allowed]

        start = time.perf_counter()
        logits = models.segmenter(segmentation_input)["out"][0]
        logits = tv_functional.resize(
            logits.unsqueeze(0),
            size=[image.height, image.width],
            interpolation=InterpolationMode.BILINEAR,
            antialias=True,
        )[0]
        semantic_mask = logits.argmax(dim=0).to(torch.uint8).cpu().numpy()
        if models.device.type == "cuda":
            torch.cuda.synchronize(models.device)
        segmentation_ms = (time.perf_counter() - start) * 1000.0

    detections = filter_detections(
        boxes,
        scores,
        label_ids,
        models.detection_categories,
        detection_threshold,
    )
    detections = suppress_contained_duplicates(detections)
    roi = detection_roi(detections, image.size)
    constrained_mask = constrain_mask(semantic_mask, roi)
    visible_classes = np.unique(semantic_mask[roi & (semantic_mask != 0)])
    semantic_names = [
        models.segmentation_categories[int(class_id)]
        for class_id in visible_classes
        if int(class_id) < len(models.segmentation_categories)
    ]
    result = InferenceResult(
        image_size=[image.width, image.height],
        detections=detections,
        detection_ms=detection_ms,
        segmentation_ms=segmentation_ms,
        roi_coverage=float(roi.mean()) if roi.size else 0.0,
        segmented_pixels_in_roi=int(constrain_mask(semantic_mask, roi).astype(bool).sum()),
        detected_semantic_classes=semantic_names,
        semantic_mask=semantic_mask,
        constrained_mask=constrained_mask,
        roi=roi,
    )
    return result, _to_rgb_array(image)
