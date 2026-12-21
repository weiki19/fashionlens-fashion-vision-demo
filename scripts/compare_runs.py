"""Compare two FashionLens output directories and document deterministic fields."""

from __future__ import annotations

import argparse
import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DETERMINISTIC_FIELDS = (
    "detections",
    "image_size",
    "roi_coverage",
    "segmented_pixels_in_roi",
    "detected_semantic_classes",
)


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("baseline", type=Path)
    parser.add_argument("rerun", type=Path)
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()

    baseline = json.loads((args.baseline / "manifest.json").read_text(encoding="utf-8"))
    rerun = json.loads((args.rerun / "manifest.json").read_text(encoding="utf-8"))
    rows: list[dict[str, object]] = []
    for left, right in zip(baseline["items"], rerun["items"], strict=True):
        semantic_equal = all(left[field] == right[field] for field in DETERMINISTIC_FIELDS)
        baseline_sha = sha256(args.baseline / left["output"])
        rerun_sha = sha256(args.rerun / right["output"])
        rows.append(
            {
                "image": left["input"],
                "semantic_outputs_equal": semantic_equal,
                "baseline_png_sha256": baseline_sha,
                "rerun_png_sha256": rerun_sha,
                "png_sha256_equal": baseline_sha == rerun_sha,
                "timings_changed": left["detection_ms"] != right["detection_ms"]
                or left["segmentation_ms"] != right["segmentation_ms"],
            }
        )
    passed = all(row["semantic_outputs_equal"] and row["png_sha256_equal"] for row in rows)
    report = {
        "schema_version": 1,
        "compared_at_utc": datetime.now(timezone.utc).isoformat(),
        "baseline": str(args.baseline).replace("\\", "/"),
        "rerun": str(args.rerun).replace("\\", "/"),
        "passed": passed,
        "expected_invariant": "Detection data, ROI coverage, semantic classes, pixel counts, and rendered PNG bytes",
        "expected_to_vary": "Detection/segmentation/render timings and run timestamps",
        "items": rows,
    }
    text = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
    if args.output:
        args.output.write_text(text, encoding="utf-8")
    print(text, end="")
    return 0 if passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
