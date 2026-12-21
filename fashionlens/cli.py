"""Command-line entry point for batch FashionLens inference."""

from __future__ import annotations

import argparse
import importlib.metadata
import json
import platform
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Sequence

from PIL import Image, UnidentifiedImageError

from .core import resize_to_max_side
from .models import load_models
from .pipeline import infer_image
from .visualize import render_panel

IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".bmp"}


def _git_state() -> dict[str, object]:
    repository = Path(__file__).resolve().parents[1]
    try:
        commit = subprocess.run(
            ["git", "rev-parse", "HEAD"],
            cwd=repository,
            check=True,
            capture_output=True,
            text=True,
        ).stdout.strip()
        status = subprocess.run(
            ["git", "status", "--porcelain"],
            cwd=repository,
            check=True,
            capture_output=True,
            text=True,
        ).stdout
        return {"commit": commit, "dirty": bool(status.strip())}
    except (OSError, subprocess.CalledProcessError):
        return {"commit": "unknown", "dirty": None}


def _package_versions() -> dict[str, str | None]:
    versions: dict[str, str | None] = {}
    for name in ("torch", "torchvision", "Pillow", "numpy", "matplotlib", "pytest"):
        try:
            versions[name] = importlib.metadata.version(name)
        except importlib.metadata.PackageNotFoundError:
            versions[name] = None
    return versions


def _runtime_metadata(args: argparse.Namespace, started_at: datetime) -> dict[str, object]:
    return {
        "schema_version": 2,
        "started_at_utc": started_at.isoformat(),
        "arguments": {
            "input": str(args.input),
            "output": str(args.output),
            "device": args.device,
            "det_threshold": args.det_threshold,
            "mask_alpha": args.mask_alpha,
            "max_side": args.max_side,
            "dpi": args.dpi,
        },
        "platform": platform.platform(),
        "python": sys.version.split()[0],
        "packages": _package_versions(),
        "git": _git_state(),
        "timing_scope": {
            "detection_ms": (
                "Faster R-CNN forward pass from the detector call through CUDA "
                "synchronization and CPU transfer of raw outputs. Excludes the "
                "official input transform, target filtering, nested-box "
                "suppression, ROI construction, and rendering."
            ),
            "segmentation_ms": (
                "DeepLabV3 forward pass plus bilinear logit resize to the input "
                "image, argmax, float-to-uint8 conversion, CPU transfer, and CUDA "
                "synchronization. Excludes the official input transform, ROI "
                "constraint, and rendering."
            ),
            "render_ms": "Matplotlib rendering and PNG write through render_panel.",
            "total_run_ms": "Wall time from CLI start through manifest generation.",
        },
    }


def _images_in(path: Path) -> list[Path]:
    files = [path] if path.is_file() else sorted(path.iterdir())
    return [item for item in files if item.is_file() and item.suffix.lower() in IMAGE_SUFFIXES]


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="fashionlens",
        description="Detect fashion-related objects and segment them with pretrained models.",
    )
    parser.add_argument("--input", type=Path, required=True, help="Image file or directory")
    parser.add_argument("--output", type=Path, default=Path("results"), help="Output directory")
    parser.add_argument("--device", default="auto", help="auto, cpu, cuda, or cuda:N")
    parser.add_argument("--det-threshold", type=float, default=0.55)
    parser.add_argument("--mask-alpha", type=float, default=0.48)
    parser.add_argument("--max-side", type=int, default=1280)
    parser.add_argument("--dpi", type=int, default=170)
    return parser


def run(args: argparse.Namespace) -> int:
    run_started_monotonic = time.perf_counter()
    started_at = datetime.now(timezone.utc)
    inputs = _images_in(args.input)
    if not inputs:
        raise FileNotFoundError(f"No supported images found at {args.input}")
    if not 0 < args.det_threshold <= 1:
        raise ValueError("--det-threshold must be in (0, 1]")

    args.output.mkdir(parents=True, exist_ok=True)
    models = load_models(args.device)
    manifest: dict[str, object] = {
        "run": _runtime_metadata(args, started_at),
        "models": models.describe(),
        "items": [],
    }
    for input_path in inputs:
        try:
            with Image.open(input_path) as source:
                image = resize_to_max_side(source.convert("RGB"), args.max_side)
        except (UnidentifiedImageError, OSError) as error:
            print(f"[skip] {input_path.name}: {error}")
            continue

        result, image_array = infer_image(
            image, models, detection_threshold=args.det_threshold
        )
        output_path = args.output / f"{input_path.stem}_fashionlens.png"
        render_started = time.perf_counter()
        render_panel(
            image_array,
            result,
            output_path,
            mask_alpha=args.mask_alpha,
            dpi=args.dpi,
        )
        render_ms = (time.perf_counter() - render_started) * 1000.0
        row = {
            "input": input_path.name,
            "output": output_path.name,
            **result.summary(),
            "render_ms": round(render_ms, 2),
        }
        manifest["items"].append(row)
        labels = ", ".join(
            f"{item['label']}={item['score']:.2f}" for item in result.detections
        )
        print(
            f"[ok] {input_path.name} -> {output_path.name} | "
            f"targets: {labels or 'none'} | "
            f"segmentation: {result.segmentation_ms:.1f} ms"
        )

    manifest["run"]["finished_at_utc"] = datetime.now(timezone.utc).isoformat()
    manifest["run"]["total_run_ms"] = round(
        (time.perf_counter() - run_started_monotonic) * 1000.0, 2
    )
    manifest_path = args.output / "manifest.json"
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(f"Wrote {manifest_path}")
    return 0


def main(argv: Sequence[str] | None = None) -> int:
    return run(build_parser().parse_args(argv))


if __name__ == "__main__":
    raise SystemExit(main())
