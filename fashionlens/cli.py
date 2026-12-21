"""Command-line entry point for batch FashionLens inference."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Sequence

from PIL import Image, UnidentifiedImageError

from .core import resize_to_max_side
from .models import load_models
from .pipeline import infer_image
from .visualize import render_panel

IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".bmp"}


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
    inputs = _images_in(args.input)
    if not inputs:
        raise FileNotFoundError(f"No supported images found at {args.input}")
    if not 0 < args.det_threshold <= 1:
        raise ValueError("--det-threshold must be in (0, 1]")

    args.output.mkdir(parents=True, exist_ok=True)
    models = load_models(args.device)
    manifest: dict[str, object] = {"models": models.describe(), "items": []}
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
        render_panel(
            image_array,
            result,
            output_path,
            mask_alpha=args.mask_alpha,
            dpi=args.dpi,
        )
        row = {
            "input": input_path.name,
            "output": output_path.name,
            **result.summary(),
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
