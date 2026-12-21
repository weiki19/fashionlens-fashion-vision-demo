"""Optional end-to-end smoke check that loads both real pretrained models."""

from __future__ import annotations

import json
import sys
from pathlib import Path

from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from fashionlens.core import resize_to_max_side  # noqa: E402
from fashionlens.models import load_models  # noqa: E402
from fashionlens.pipeline import infer_image  # noqa: E402
from fashionlens.visualize import render_panel  # noqa: E402


def main() -> int:
    source = ROOT / "examples" / "04_street_outfit_bag.jpg"
    output = ROOT / "work" / "integration-smoke.png"
    output.parent.mkdir(parents=True, exist_ok=True)

    with Image.open(source) as opened:
        image = resize_to_max_side(opened.convert("RGB"), 960)
    models = load_models("cpu")
    result, image_array = infer_image(image, models, detection_threshold=0.55)
    render_panel(image_array, result, output, mask_alpha=0.48, dpi=170)

    checks = {
        "person_detected": any(
            entry["label"] == "person" and entry["score"] >= 0.55
            for entry in result.detections
        ),
        "mask_shape_matches_image": tuple(result.semantic_mask.shape)
        == (image.height, image.width),
        "constrained_mask_zero_outside_roi": bool(
            (result.constrained_mask[~result.roi] == 0).all()
        ),
        "png_written": output.is_file() and output.stat().st_size > 100_000,
    }
    report = {
        "status": "passed" if all(checks.values()) else "failed",
        "input": str(source.relative_to(ROOT)).replace("\\", "/"),
        "output": str(output.relative_to(ROOT)).replace("\\", "/"),
        "device": "cpu",
        "checks": checks,
        "detections": [
            {"label": entry["label"], "score": round(entry["score"], 4)}
            for entry in result.detections
        ],
    }
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report["status"] == "passed" else 1


if __name__ == "__main__":
    raise SystemExit(main())
