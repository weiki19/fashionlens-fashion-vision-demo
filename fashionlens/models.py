"""Load torchvision's pretrained Faster R-CNN and DeepLabV3 models."""

from __future__ import annotations

import hashlib
from dataclasses import dataclass
from pathlib import Path

import torch
from torchvision.models.detection import (
    FasterRCNN_ResNet50_FPN_Weights,
    fasterrcnn_resnet50_fpn,
)
from torchvision.models.segmentation import (
    DeepLabV3_ResNet50_Weights,
    deeplabv3_resnet50,
)


def _cached_weight_sha256(weights: object) -> str | None:
    """Hash the torchvision weight file when it exists in torch's cache."""

    url = str(getattr(weights, "url", ""))
    if not url:
        return None
    cached = Path(torch.hub.get_dir()) / "checkpoints" / Path(url).name
    if not cached.is_file():
        return None
    digest = hashlib.sha256()
    with cached.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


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
    detector_weights_sha256: str | None
    segmenter_weights_sha256: str | None

    def describe(self) -> dict[str, object]:
        return {
            "device": str(self.device),
            "detector": "fasterrcnn_resnet50_fpn",
            "detector_weights": FasterRCNN_ResNet50_FPN_Weights.DEFAULT.url,
            "detector_weights_sha256": self.detector_weights_sha256,
            "segmenter": "deeplabv3_resnet50",
            "segmenter_weights": DeepLabV3_ResNet50_Weights.DEFAULT.url,
            "segmenter_weights_sha256": self.segmenter_weights_sha256,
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
        detector_weights_sha256=_cached_weight_sha256(detection_weights),
        segmenter_weights_sha256=_cached_weight_sha256(segmentation_weights),
    )
