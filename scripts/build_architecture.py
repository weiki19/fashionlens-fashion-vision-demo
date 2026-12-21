"""Build the editable-source system diagram used in the README and paper."""

from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch


COLORS = {
    "ink": "#000000",
    "teal": "#008F8C",
    "amber": "#F2A541",
    "paper": "#F7F4EF",
    "white": "#FFFFFF",
    "muted": "#5C6773",
}


def box(ax, x, y, w, h, title, detail, color):
    patch = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle="round,pad=0.012,rounding_size=0.025",
        linewidth=1.4,
        edgecolor=color,
        facecolor=COLORS["white"],
        zorder=2,
    )
    ax.add_patch(patch)
    ax.text(
        x + 0.022,
        y + h * 0.64,
        title,
        ha="left",
        va="center",
        fontsize=11.5,
        fontweight="bold",
        color=COLORS["ink"],
        zorder=4,
    )
    ax.text(
        x + 0.022,
        y + h * 0.31,
        detail,
        ha="left",
        va="center",
        fontsize=8.8,
        color=COLORS["muted"],
        zorder=4,
        wrap=True,
    )


def arrow(ax, start, end, color=COLORS["muted"], rad=0.0):
    ax.add_patch(
        FancyArrowPatch(
            start,
            end,
            arrowstyle="-|>",
            mutation_scale=14,
            linewidth=1.5,
            color=color,
            connectionstyle=f"arc3,rad={rad}",
            zorder=1,
        )
    )


def main() -> None:
    output = Path("docs/assets/architecture.png")
    output.parent.mkdir(parents=True, exist_ok=True)
    fig, ax = plt.subplots(figsize=(12.6, 6.6))
    fig.patch.set_facecolor(COLORS["paper"])
    ax.set_facecolor(COLORS["paper"])
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    box(ax, 0.02, 0.42, 0.15, 0.18, "Fashion image", "RGB photograph\nor local folder", COLORS["ink"])
    box(ax, 0.21, 0.42, 0.17, 0.18, "Preparation", "convert to RGB\nlimit long side", COLORS["ink"])
    box(
        ax,
        0.45,
        0.67,
        0.23,
        0.18,
        "Faster R-CNN",
        "ResNet-50 + FPN\nboxes, labels, scores",
        COLORS["teal"],
    )
    box(
        ax,
        0.45,
        0.08,
        0.23,
        0.18,
        "DeepLabV3",
        "ResNet-50 + ASPP\npixel class logits",
        COLORS["amber"],
    )
    box(
        ax,
        0.73,
        0.67,
        0.23,
        0.18,
        "Target filter",
        "score threshold 0.55\nsix fashion labels",
        COLORS["teal"],
    )
    box(
        ax,
        0.73,
        0.08,
        0.23,
        0.18,
        "Mask decode",
        "argmax over classes\noriginal resolution",
        COLORS["amber"],
    )
    box(
        ax,
        0.45,
        0.39,
        0.23,
        0.18,
        "ROI constraint",
        "union of kept boxes\nmask outside ROI = background",
        COLORS["ink"],
    )
    box(
        ax,
        0.73,
        0.39,
        0.23,
        0.18,
        "Visual report",
        "four panels + JSON manifest\ninference time and class counts",
        COLORS["ink"],
    )

    arrow(ax, (0.17, 0.51), (0.21, 0.51))
    arrow(ax, (0.38, 0.54), (0.45, 0.745))
    arrow(ax, (0.38, 0.48), (0.45, 0.185))
    arrow(ax, (0.68, 0.76), (0.73, 0.76), COLORS["teal"])
    arrow(ax, (0.68, 0.17), (0.73, 0.17), COLORS["amber"])
    arrow(ax, (0.85, 0.67), (0.65, 0.57), COLORS["teal"], rad=-0.06)
    arrow(ax, (0.85, 0.26), (0.65, 0.39), COLORS["amber"], rad=0.06)
    arrow(ax, (0.68, 0.48), (0.73, 0.48))

    ax.text(
        0.02,
        0.94,
        "FashionLens inference flow",
        fontsize=20,
        fontweight="bold",
        color=COLORS["ink"],
        ha="left",
    )
    ax.text(
        0.02,
        0.89,
        "Two independently pretrained models, one constrained and inspectable output",
        fontsize=11,
        color=COLORS["muted"],
        ha="left",
    )
    ax.text(
        0.98,
        0.035,
        "Solid lines: data flow  ·  Colored branches: model roles",
        fontsize=9,
        color=COLORS["muted"],
        ha="right",
    )
    fig.savefig(output, dpi=190, bbox_inches="tight", facecolor=fig.get_facecolor())
    plt.close(fig)
    print(f"Wrote {output}")


if __name__ == "__main__":
    main()
