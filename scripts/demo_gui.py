"""Interactive desktop demo that runs FashionLens and displays the real result.

Run with the system Python that has Tkinter installed. The GUI launches the
bundled CPython environment that owns torch/torchvision and streams its stdout.
Set FASHIONLENS_AUTODEMO=1 to start inference automatically for screen recording.
"""

from __future__ import annotations

import json
import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import ttk

from PIL import Image, ImageTk

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "demo_results"
BG = "#F7F4EF"
WHITE = "#FFFFFF"
BLACK = "#111111"
MUTED = "#666666"
WARM = "#B66B00"
CODE = "#202020"

BUG_PYTHON = Path(
    os.environ.get(
        "FASHIONLENS_PYTHON",
        r"C:\Program Files\WindowsApps\OpenAI.CodexPrimaryRuntime.v26-1218-836-0_26.1218.836.0_x64__3k8sg7r9htsxt\dependencies\python\python.exe",
    )
)
LEGACY_SITE = ROOT / ".venv" / "Lib" / "site-packages"

SAMPLES = [
    ("秀场造型 1", "examples/01_runway_chromat_janine.jpg"),
    ("秀场造型 2", "examples/02_runway_chromat_leyna.jpg"),
    ("室内街头造型", "examples/03_street_style_2023.jpg"),
    ("户外裙装与包袋", "examples/04_street_outfit_bag.jpg"),
    ("男装西装与领带", "examples/05_menswear_suit_tie.jpg"),
]


class DemoApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("FashionLens 实机演示系统")
        self.root.geometry("1200x780+120+110")
        self.root.configure(bg=BG)
        self.root.protocol("WM_DELETE_WINDOW", self.root.destroy)
        self.queue: queue.Queue[tuple[str, str]] = queue.Queue()
        self.selected = tk.IntVar(value=4)
        self.running = False
        self.preview_ref: ImageTk.PhotoImage | None = None
        self.result_ref: ImageTk.PhotoImage | None = None
        self._style()
        self._build()
        self._show_sample()
        self.root.after(100, self._poll_queue)
        if os.environ.get("FASHIONLENS_AUTODEMO") == "1":
            self.root.after(1800, self.run_inference)
        try:
            self.root.attributes("-topmost", True)
            self.root.after(1200, lambda: self.root.attributes("-topmost", False))
        except tk.TclError:
            pass

    def _style(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "Run.TButton",
            font=("Microsoft YaHei UI", 16, "bold"),
            foreground="white",
            background=WARM,
            padding=(22, 12),
            borderwidth=0,
        )
        style.map("Run.TButton", background=[("active", "#8F5400")])

    def _build(self):
        banner = tk.Frame(self.root, bg=BLACK, height=92)
        banner.pack(fill="x")
        banner.pack_propagate(False)
        tk.Label(
            banner,
            text="FashionLens 实机演示",
            bg=BLACK,
            fg="white",
            font=("Microsoft YaHei UI", 28, "bold"),
        ).pack(side="left", padx=32)
        tk.Label(
            banner,
            text="真实加载权重 · 真实前向推理 · 真实生成结果",
            bg=BLACK,
            fg="#D6D6D6",
            font=("Microsoft YaHei UI", 14),
        ).pack(side="right", padx=32)

        body = tk.Frame(self.root, bg=BG)
        body.pack(fill="both", expand=True, padx=22, pady=18)

        sidebar = tk.Frame(body, bg=WHITE, highlightbackground="#C8C8C8", highlightthickness=1)
        sidebar.pack(side="left", fill="y", padx=(0, 18))
        tk.Label(
            sidebar,
            text="选择演示图片",
            bg=WHITE,
            fg=BLACK,
            font=("Microsoft YaHei UI", 17, "bold"),
        ).pack(anchor="w", padx=18, pady=(18, 12))
        for index, (label, _) in enumerate(SAMPLES):
            tk.Radiobutton(
                sidebar,
                text=label,
                variable=self.selected,
                value=index,
                command=self._show_sample,
                bg=WHITE,
                activebackground=WHITE,
                selectcolor=WHITE,
                fg=BLACK,
                font=("Microsoft YaHei UI", 13),
                anchor="w",
                padx=16,
                pady=11,
            ).pack(fill="x", padx=8, pady=2)
        tk.Frame(sidebar, bg=WHITE).pack(fill="both", expand=True)
        self.run_button = ttk.Button(
            sidebar,
            text="开始真实推理",
            style="Run.TButton",
            command=self.run_inference,
        )
        self.run_button.pack(fill="x", padx=18, pady=(10, 18))

        main = tk.Frame(body, bg=BG)
        main.pack(side="left", fill="both", expand=True)
        info = tk.Frame(main, bg=BG)
        info.pack(fill="x", pady=(0, 12))
        tk.Label(
            info,
            text="运行状态",
            bg=BG,
            fg=MUTED,
            font=("Microsoft YaHei UI", 12, "bold"),
        ).pack(side="left")
        self.status_var = tk.StringVar(value="就绪：请选择图片并点击“开始真实推理”")
        tk.Label(
            info,
            textvariable=self.status_var,
            bg=BG,
            fg=WARM,
            font=("Microsoft YaHei UI", 15, "bold"),
        ).pack(side="left", padx=16)

        stage = tk.Frame(main, bg=WHITE, highlightbackground="#C8C8C8", highlightthickness=1)
        stage.pack(fill="both", expand=True)
        self.image_label = tk.Label(stage, bg=WHITE)
        self.image_label.pack(fill="both", expand=True, padx=12, pady=12)

        bottom = tk.Frame(main, bg=CODE, height=148)
        bottom.pack(fill="x", pady=(14, 0))
        bottom.pack_propagate(False)
        self.metrics_var = tk.StringVar(value="等待推理")
        tk.Label(
            bottom,
            textvariable=self.metrics_var,
            bg=CODE,
            fg="#FFD28A",
            font=("Microsoft YaHei UI", 12, "bold"),
            justify="left",
            anchor="nw",
        ).pack(fill="x", padx=16, pady=(11, 2))
        self.log_text = tk.Text(
            bottom,
            height=5,
            bg=CODE,
            fg="#E8E8E8",
            insertbackground="white",
            relief="flat",
            borderwidth=0,
            font=("Consolas", 11),
            wrap="word",
        )
        self.log_text.pack(fill="both", expand=True, padx=16, pady=(0, 10))

    def _show_image(self, relative: str, max_size: tuple[int, int]):
        image = Image.open(ROOT / relative).convert("RGB")
        image.thumbnail(max_size, Image.Resampling.LANCZOS)
        photo = ImageTk.PhotoImage(image)
        self.image_label.configure(image=photo)
        return photo

    def _show_sample(self):
        if self.running:
            return
        self.preview_ref = self._show_image(SAMPLES[self.selected.get()][1], (700, 460))
        self.status_var.set("就绪：输入图片已载入")
        self.metrics_var.set("等待推理 · 尚未加载模型")
        self._set_log("FashionLens Demo 已启动\n请点击“开始真实推理”。")

    def _set_log(self, text: str):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.insert("end", text)
        self.log_text.configure(state="disabled")

    def _append_log(self, text: str):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", ("\n" if self.log_text.get("1.0", "end").strip() else "") + text)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def run_inference(self):
        if self.running:
            return
        self.running = True
        self.run_button.configure(state="disabled")
        self.status_var.set("正在加载 Faster R-CNN 与 DeepLabV3 …")
        self.metrics_var.set("开始真实推理 · 模型权重将从本地缓存加载")
        self._set_log("")
        self.image_label.configure(image="")
        self.preview_ref = None
        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        selected_path = SAMPLES[self.selected.get()][1]
        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONPATH"] = os.pathsep.join((str(ROOT), str(LEGACY_SITE)))
        command = [
            str(BUG_PYTHON),
            "-m",
            "fashionlens.cli",
            "--input",
            str(ROOT / selected_path),
            "--output",
            str(OUTPUT),
            "--device",
            "cpu",
            "--det-threshold",
            "0.55",
            "--mask-alpha",
            "0.48",
            "--max-side",
            "960",
            "--dpi",
            "170",
        ]
        started = time.perf_counter()
        process = subprocess.Popen(
            command,
            cwd=ROOT,
            env=env,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        assert process.stdout is not None
        for raw_line in process.stdout:
            line = raw_line.strip()
            if line:
                self.queue.put(("log", line))
        code = process.wait()
        elapsed = time.perf_counter() - started
        self.queue.put(("done" if code == 0 else "error", f"{code}:{elapsed}:{selected_path}"))

    def _poll_queue(self):
        try:
            while True:
                kind, value = self.queue.get_nowait()
                if kind == "log":
                    self._append_log(value)
                    self.status_var.set(value[:56])
                elif kind == "done":
                    self._finish(value)
                else:
                    self.status_var.set("推理失败，请查看下方日志")
                    self.running = False
                    self.run_button.configure(state="normal")
        except queue.Empty:
            pass
        self.root.after(80, self._poll_queue)

    def _finish(self, payload: str):
        _, elapsed, selected_path = payload.split(":", 2)
        manifest = json.loads((OUTPUT / "manifest.json").read_text(encoding="utf-8"))
        item = manifest["items"][0]
        self.result_ref = self._show_image(f"demo_results/{item['output']}", (700, 460))
        targets = "；".join(
            f"{entry['label']} {entry['score']:.2f}" for entry in item["detections"]
        )
        self.status_var.set("推理完成：已生成真实四联图")
        self.metrics_var.set(
            f"真实结果  |  目标：{targets}\n"
            f"ROI 内类别：{'、'.join(item['detected_semantic_classes'])}  |  "
            f"ROI 覆盖：{item['roi_coverage'] * 100:.1f}%\n"
            f"检测：{item['detection_ms']:.1f} ms  |  分割：{item['segmentation_ms']:.1f} ms  |  本次界面总等待：{float(elapsed):.1f} s"
        )
        self._append_log(f"\n模型已生成：{OUTPUT / item['output']}\n运行清单已写入：{OUTPUT / 'manifest.json'}")
        self.running = False
        self.run_button.configure(state="normal")


def main():
    root = tk.Tk()
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    DemoApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
