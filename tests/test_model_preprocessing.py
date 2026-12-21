from __future__ import annotations

import torch
from PIL import Image
from torchvision.models.detection import FasterRCNN_ResNet50_FPN_Weights
from torchvision.models.segmentation import DeepLabV3_ResNet50_Weights


def test_official_detection_transform_scales_pixels_to_unit_interval() -> None:
    image = Image.new("RGB", (48, 32), color=(255, 255, 255))
    tensor = FasterRCNN_ResNet50_FPN_Weights.DEFAULT.transforms()(image)
    assert tensor.shape == (3, 32, 48)
    assert tensor.dtype == torch.float32
    torch.testing.assert_close(tensor, torch.ones_like(tensor))


def test_official_segmentation_transform_resizes_and_normalizes() -> None:
    image = Image.new("RGB", (48, 32), color=(127, 127, 127))
    tensor = DeepLabV3_ResNet50_Weights.DEFAULT.transforms()(image)
    assert tensor.shape == (3, 520, 780)
    assert tensor.dtype == torch.float32
    # ImageNet normalization makes the small gray deviation alternate by channel.
    assert torch.unique(tensor[0]).numel() == 1
    assert not torch.allclose(tensor[0], tensor[1])
