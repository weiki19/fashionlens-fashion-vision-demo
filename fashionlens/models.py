"""Load torchvision's pretrained Faster R-CNN and DeepLabV3 models."""

from __future__ import annotations

from dataclasses import dataclass

import torch
from torchvision.models.detection import (
    FasterRCNN_ResNet50_FPN_Weights,
    fasterrcnn_resnet50_fpn,
)
from torchvision.models.segmentation import (
    DeepLabV3_ResNet50_Weights,
    deeplabv3_resnet50,
)


@dataclass(frozen=True)
class ModelBundle:
    """Loaded models and the category metadata attached to their weights."""

    detector: torch.nn.Module
    segmenter: torch.nn.Module
    detection_transform: torch.nn.Module
    segmentation_transform: torch.nn.Module
    device: torch.device
    detection_categories: tuple[str, ...]
    segmentation_categories: tuple[str, ...]

    def describe(self) -> dict[str, object]:
        return {
            "device": str(self.device),
            "detector": "fasterrcnn_resnet50_fpn",
            "detector_weights": FasterRCNN_ResNet50_FPN_Weights.DEFAULT.url,
            "segmenter": "deeplabv3_resnet50",
            "segmenter_weights": DeepLabV3_ResNet50_Weights.DEFAULT.url,
            "detection_category_count": len(self.detection_categories),
            "segmentation_category_count": len(self.segmentation_categories),
        }


def resolve_device(requested: str = "auto") -> torch.device:
    """Resolve ``auto`` to CUDA when usable, otherwise return CPU."""

    value = requested.strip().lower()
    if value == "auto":
        return torch.device("cuda" if torch.cuda.is_available() else "cpu")
    if value.startswith("cuda") and not torch.cuda.is_available():
        raise RuntimeError("CUDA was requested, but torch.cuda.is_available() is false")
    return torch.device(value)


def load_models(device: str | torch.device = "auto") -> ModelBundle:
    """Download (on first use) and load both official torchvision models."""

    resolved = resolve_device(str(device)) if isinstance(device, str) else device
    detection_weights = FasterRCNN_ResNet50_FPN_Weights.DEFAULT
    segmentation_weights = DeepLabV3_ResNet50_Weights.DEFAULT

    detector = fasterrcnn_resnet50_fpn(weights=detection_weights)
    segmenter = deeplabv3_resnet50(weights=segmentation_weights)
    detector.to(resolved).eval()
    segmenter.to(resolved).eval()

    return ModelBundle(
        detector=detector,
        segmenter=segmenter,
        detection_transform=detection_weights.transforms(),
        segmentation_transform=segmentation_weights.transforms(),
        device=resolved,
        detection_categories=tuple(detection_weights.meta["categories"]),
        segmentation_categories=tuple(segmentation_weights.meta["categories"]),
    )
