"""Build a short real-output demonstration video for the defense deck."""

from __future__ import annotations

import json
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont, ImageOps

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "work" / "video-libs"))
import imageio_ffmpeg  # noqa: E402

WIDTH, HEIGHT, FPS = 1280, 720, 20
OUTPUT = ROOT / "docs" / "assets" / "FashionLens_demo.mp4"
BG = (247, 244, 239)
PAPER = (255, 255, 255)
BLACK = (0, 0, 0)
INK = (34, 34, 34)
MUTED = (85, 85, 85)
WARM = (182, 107, 0)
CODE_BG = (32, 32, 32)
CODE_TEXT = (243, 244, 246)


def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    name = "msyhbd.ttc" if bold else "msyh.ttc"
    return ImageFont.truetype(str(Path("C:/Windows/Fonts") / name), size=size)


def mono(size: int) -> ImageFont.FreeTypeFont:
    return ImageFont.truetype("C:/Windows/Fonts/consola.ttf", size=size)


def text(draw: ImageDraw.ImageDraw, xy, value, fnt, fill=INK):
    draw.text(xy, value, fill=fill, font=fnt)


def wrap_by_width(draw, value, fnt, width):
    lines: list[str] = []
    current = ""
    for char in value:
        trial = current + char
        if current and draw.textlength(trial, font=fnt) > width:
            lines.append(current)
            current = char
        else:
            current = trial
    if current:
        lines.append(current)
    return lines


def base_frame() -> tuple[Image.Image, ImageDraw.ImageDraw]:
    image = Image.new("RGB", (WIDTH, HEIGHT), BG)
    return image, ImageDraw.Draw(image)


def intro_frame() -> Image.Image:
    image, draw = base_frame()
    draw.rounded_rectangle((74, 90, 120, 250), radius=10, fill=WARM)
    text(draw, (155, 102), "FashionLens", font(66, True), BLACK)
    text(draw, (158, 196), "时尚图像目标检测与语义分割演示系统", font(34, True), BLACK)
    text(draw, (158, 270), "实机演示视频", font(28, True), WARM)
    text(draw, (158, 345), "一条命令完成：预处理 → 双模型推理 → 输出后处理 → 结果保存", font(24), INK)
    text(draw, (158, 420), "视频画面由本次真实运行的清单与输出图制作", font(20), MUTED)
    return image


COMMAND = (
    "python -m fashionlens.cli --input examples --output results --device cpu "
    "--det-threshold 0.55 --mask-alpha 0.48 --max-side 960 --dpi 170"
)


def terminal_frame(manifest: dict, local_t: float) -> Image.Image:
    image, draw = base_frame()
    draw.rounded_rectangle((48, 48, WIDTH - 48, HEIGHT - 48), radius=18, fill=CODE_BG)
    draw.rounded_rectangle((48, 48, WIDTH - 48, 106), radius=18, fill=(51, 51, 51))
    for i, color in enumerate(((210, 75, 75), (220, 160, 50), (90, 170, 90))):
        draw.ellipse((76 + i * 31, 67, 92 + i * 31, 83), fill=color)
    text(draw, (190, 61), "PowerShell · FashionLens 实际命令行演示", font(21, True), PAPER)

    body_font = mono(19)
    prompt_font = font(19)
    prompt = r"PS D:\人工智能论文\FashionLens> "
    text(draw, (84, 137), prompt, prompt_font, (140, 215, 150))
    chars = min(len(COMMAND), int(max(0.0, local_t - 0.2) * 58))
    typed = COMMAND[:chars]
    prefix_width = 84 + draw.textlength(prompt, font=prompt_font)
    lines = wrap_by_width(draw, typed, body_font, WIDTH - prefix_width - 105)
    for line_no, line in enumerate(lines[:2]):
        text(draw, (prefix_width if line_no == 0 else 84, 137 + line_no * 32), line, body_font, CODE_TEXT)
    if chars < len(COMMAND) and int(local_t * 5) % 2 == 0:
        last_line = lines[-1] if lines else ""
        cursor_x = prefix_width + draw.textlength(last_line, font=body_font)
        cursor_y = 137 + max(0, len(lines) - 1) * 32
        draw.rectangle((cursor_x + 2, cursor_y + 4, cursor_x + 11, cursor_y + 24), fill=CODE_TEXT)

    if local_t >= 2.6:
        text(draw, (84, 230), "正在加载官方预训练权重并执行推理 …", font(20), (240, 180, 80))
    items = manifest["items"]
    for index, item in enumerate(items):
        appear = 3.1 + index * 0.48
        if local_t < appear:
            continue
        targets = ", ".join(
            f"{entry['label']}={entry['score']:.2f}" for entry in item["detections"]
        )
        line = (
            f"[ok] {item['input']}  |  targets: {targets}  |  "
            f"segmentation: {item['segmentation_ms']:.1f} ms"
        )
        text(draw, (84, 276 + index * 47), line, font(17), (210, 220, 225))
    if local_t >= 5.75:
        total = manifest["run"]["total_run_ms"] / 1000
        text(draw, (84, 620), f"完成：5 张四联图 + manifest.json  ·  本次总运行 {total:.2f} s", font(21, True), (255, 190, 90))
    return image


NAMES = ["秀场造型", "秀场造型", "室内造型", "户外裙装与包袋", "男装西装与领带"]


def output_frame(manifest: dict, item_index: int, reveal: float) -> Image.Image:
    item = manifest["items"][item_index]
    image, draw = base_frame()
    text(draw, (58, 40), "真实输出：四联图与结构化清单", font(36, True), BLACK)
    text(draw, (60, 98), "同一套代码 · 五张图片自动批处理", font(22), MUTED)
    panel = Image.open(ROOT / "results" / item["output"]).convert("RGB")
    panel = ImageOps.contain(panel, (760, 545), method=Image.Resampling.LANCZOS)
    px = 48 + round((1.0 - reveal) * 40)
    image.paste(panel, (px, 148 + (545 - panel.height) // 2))
    x = 850
    text(draw, (x, 170), NAMES[item_index], font(32, True), BLACK)
    text(draw, (x, 235), item["input"], font(18), MUTED)
    y = 300
    for detection in item["detections"]:
        text(
            draw,
            (x, y),
            f"{detection['label']}  {detection['score']:.2f}",
            font(30, True),
            WARM if detection["label"] != "person" else BLACK,
        )
        y += 54
    text(draw, (x, y + 18), "ROI 内语义类别", font(20, True), BLACK)
    text(draw, (x, y + 55), "、".join(item["detected_semantic_classes"]), font(22), INK)
    text(draw, (x, y + 126), f"检测 {item['detection_ms']:.1f} ms", font(19), MUTED)
    text(draw, (x, y + 160), f"分割 {item['segmentation_ms']:.1f} ms", font(19), MUTED)
    return image


def summary_frame(manifest: dict) -> Image.Image:
    image, draw = base_frame()
    avg_det = sum(item["detection_ms"] for item in manifest["items"]) / len(manifest["items"])
    avg_seg = sum(item["segmentation_ms"] for item in manifest["items"]) / len(manifest["items"])
    text(draw, (70, 72), "演示完成", font(58, True), BLACK)
    text(draw, (74, 160), "输入图片 → 检测框 + 语义掩码 → 四联图 + JSON 清单", font(27), INK)
    draw.rounded_rectangle((70, 240, WIDTH - 70, 515), radius=20, fill=PAPER, outline=WARM, width=3)
    metrics = [
        ("5 / 5", "图片完成输出"),
        (f"{avg_det:.1f} ms", "平均检测耗时"),
        (f"{avg_seg:.1f} ms", "平均分割耗时"),
        ("1", "非人物配件检测：tie"),
    ]
    for index, (value, label) in enumerate(metrics):
        x = 110 + index * 287
        text(draw, (x, 280), value, font(39, True), WARM if index == 3 else BLACK)
        text(draw, (x, 342), label, font(19), MUTED)
    text(draw, (74, 574), "系统输出可复核；ROI 只约束显示范围，不代表新增服装解析类别。", font(24, True), BLACK)
    return image


def frames(manifest: dict):
    cache = {
        "intro": intro_frame(),
        "summary": summary_frame(manifest),
    }
    total_frames = 22 * FPS
    for n in range(total_frames):
        t = n / FPS
        if t < 2.6:
            yield cache["intro"]
        elif t < 8.2:
            yield terminal_frame(manifest, t - 2.6)
        elif t < 18.7:
            pos = (t - 8.2) / 1.92
            idx = min(4, int(pos))
            local = pos - idx
            reveal = min(1.0, max(0.0, local / 0.22))
            if idx not in cache:
                cache[idx] = output_frame(manifest, idx, 1.0)
            yield output_frame(manifest, idx, reveal) if reveal < 1.0 else cache[idx]
        else:
            yield cache["summary"]


def main() -> None:
    manifest = json.loads((ROOT / "results" / "manifest.json").read_text(encoding="utf-8"))
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    writer = imageio_ffmpeg.write_frames(
        str(OUTPUT),
        (WIDTH, HEIGHT),
        fps=FPS,
        codec="libx264",
        pix_fmt_in="rgb24",
        pix_fmt_out="yuv420p",
        quality=6,
        macro_block_size=1,
        output_params=["-movflags", "+faststart"],
    )
    writer.send(None)
    count = 0
    for frame in frames(manifest):
        writer.send(frame.tobytes())
        count += 1
    writer.close()
    print(f"Wrote {OUTPUT} ({count} frames, {count / FPS:.1f} s)")


if __name__ == "__main__":
    main()
