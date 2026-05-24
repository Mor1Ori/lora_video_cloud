#!/usr/bin/env python3
"""Create thesis-friendly visual reports from baseline vs LoRA comparison outputs."""

from __future__ import annotations

import argparse
import json
import textwrap
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
from PIL import Image, ImageDraw, ImageFont


FONT_REGULAR_PATH = Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf")
FONT_BOLD_PATH = Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Render comparison grids, diff heatmaps, and metric charts."
    )
    parser.add_argument("--manifest", type=Path, required=True)
    parser.add_argument("--output-dir", type=Path, default=None)
    parser.add_argument(
        "--display-width",
        type=int,
        default=320,
        help="Width of each image pane in the grid figure.",
    )
    return parser.parse_args()


def load_manifest(path: Path) -> list[dict]:
    with open(path, "r", encoding="utf-8") as f:
        rows = json.load(f)
    if not isinstance(rows, list) or not rows:
        raise SystemExit(f"Invalid or empty manifest: {path}")
    return rows


def load_rgb(path: Path) -> np.ndarray:
    return np.asarray(Image.open(path).convert("RGB"), dtype=np.float32) / 255.0


def compute_metrics(base: np.ndarray, lora: np.ndarray) -> dict[str, float]:
    def stats(arr: np.ndarray) -> dict[str, float]:
        gray = arr.mean(axis=2)
        maxc = arr.max(axis=2)
        minc = arr.min(axis=2)
        sat = np.where(maxc > 0, (maxc - minc) / np.maximum(maxc, 1e-6), 0.0)
        gy, gx = np.gradient(gray)
        return {
            "brightness": float(arr.mean()),
            "contrast": float(gray.std()),
            "saturation": float(sat.mean()),
            "edge_strength": float(np.mean(np.sqrt(gx * gx + gy * gy))),
        }

    base_stats = stats(base)
    lora_stats = stats(lora)
    delta = {k: lora_stats[k] - base_stats[k] for k in base_stats}
    delta["mean_abs_pixel_diff"] = float(np.mean(np.abs(lora - base)))
    return {"baseline": base_stats, "lora": lora_stats, "delta": delta}


def diff_heatmap(base: np.ndarray, lora: np.ndarray) -> np.ndarray:
    diff = np.abs(lora - base).mean(axis=2)
    maxv = float(diff.max())
    if maxv > 0:
        diff = diff / maxv
    cmap = plt.get_cmap("magma")
    return cmap(diff)[..., :3]


def wrap_prompt(prompt: str, width: int = 38) -> str:
    return "\n".join(textwrap.wrap(prompt, width=width))


def resize_for_display(arr: np.ndarray, width: int) -> np.ndarray:
    image = Image.fromarray((np.clip(arr, 0, 1) * 255).astype(np.uint8))
    w, h = image.size
    height = int(h * width / w)
    return np.asarray(image.resize((width, height), Image.Resampling.BICUBIC))


def load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    font_path = FONT_BOLD_PATH if bold else FONT_REGULAR_PATH
    if font_path.exists():
        return ImageFont.truetype(str(font_path), size=size)
    return ImageFont.load_default()


def save_triptych(
    output_path: Path,
    idx: int,
    prompt: str,
    base: np.ndarray,
    lora: np.ndarray,
    diff: np.ndarray,
    metrics: dict[str, float],
) -> None:
    title_font = load_font(22, bold=True)
    prompt_font = load_font(16)
    label_font = load_font(17, bold=True)
    footer_font = load_font(15)
    pane_width = 384
    pane_height = 384
    margin = 24
    gap = 18
    header_h = 126
    footer_h = 82
    total_w = margin * 2 + pane_width * 3 + gap * 2
    total_h = margin * 2 + header_h + pane_height + footer_h

    canvas = Image.new("RGB", (total_w, total_h), (248, 246, 242))
    draw = ImageDraw.Draw(canvas)
    title = f"Prompt {idx:02d}"
    prompt_text = wrap_prompt(prompt, width=78)
    draw.text((margin, margin), title, fill=(20, 20, 20), font=title_font)
    draw.multiline_text(
        (margin, margin + 34),
        prompt_text,
        fill=(50, 50, 50),
        font=prompt_font,
        spacing=5,
    )

    labels = ["Baseline", "LoRA", "Abs Diff"]
    panes = [base, lora, diff]
    y0 = margin + header_h
    for col, (label, pane) in enumerate(zip(labels, panes)):
        x0 = margin + col * (pane_width + gap)
        pane_img = Image.fromarray((np.clip(pane, 0, 1) * 255).astype(np.uint8))
        pane_img = pane_img.resize((pane_width, pane_height), Image.Resampling.BICUBIC)
        canvas.paste(pane_img, (x0, y0))
        draw.text((x0, y0 - 26), label, fill=(20, 20, 20), font=label_font)

    footer = (
        f"Mean abs diff: {metrics['mean_abs_pixel_diff']:.4f} | "
        f"Brightness Δ: {metrics['brightness']:+.4f} | "
        f"Contrast Δ: {metrics['contrast']:+.4f} | "
        f"Saturation Δ: {metrics['saturation']:+.4f}"
    )
    draw.text((margin, total_h - margin - 24), footer, fill=(30, 30, 30), font=footer_font)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(output_path)


def render_grid(rows: list[dict], output_path: Path, display_width: int) -> None:
    fig_h = max(3.6 * len(rows), 8)
    fig, axes = plt.subplots(len(rows), 3, figsize=(12, fig_h))
    if len(rows) == 1:
        axes = np.array([axes])

    for i, row in enumerate(rows):
        ax_base, ax_lora, ax_diff = axes[i]
        base = resize_for_display(row["baseline_img"], display_width)
        lora = resize_for_display(row["lora_img"], display_width)
        diff = resize_for_display(row["diff_img"], display_width)

        ax_base.imshow(base)
        ax_lora.imshow(lora)
        ax_diff.imshow(diff)

        if i == 0:
            ax_base.set_title("Baseline", fontsize=12)
            ax_lora.set_title("LoRA", fontsize=12)
            ax_diff.set_title("Absolute Difference", fontsize=12)

        ylabel = (
            f"Prompt {row['idx']:02d}\n"
            f"{wrap_prompt(row['prompt'], width=28)}\n"
            f"Mean abs diff: {row['metrics']['delta']['mean_abs_pixel_diff']:.4f}"
        )
        ax_base.set_ylabel(ylabel, rotation=0, fontsize=8, labelpad=92, va="center")

        for ax in (ax_base, ax_lora, ax_diff):
            ax.set_xticks([])
            ax.set_yticks([])

    fig.suptitle("Baseline vs LoRA Image Comparison", fontsize=16, y=0.995)
    plt.tight_layout(rect=(0.11, 0.02, 1.0, 0.985))
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(output_path, dpi=220, bbox_inches="tight")
    plt.close(fig)


def render_metric_bars(rows: list[dict], output_path: Path) -> None:
    labels = [f"{row['idx']:02d}" for row in rows]
    delta = [row["metrics"]["delta"] for row in rows]

    charts = [
        ("Mean Abs Pixel Diff", [d["mean_abs_pixel_diff"] for d in delta], "#1f77b4"),
        ("Brightness Delta", [d["brightness"] for d in delta], "#ff7f0e"),
        ("Contrast Delta", [d["contrast"] for d in delta], "#2ca02c"),
        ("Saturation Delta", [d["saturation"] for d in delta], "#d62728"),
    ]

    fig, axes = plt.subplots(2, 2, figsize=(12, 8))
    axes = axes.flatten()
    for ax, (title, values, color) in zip(axes, charts):
        ax.bar(labels, values, color=color, alpha=0.85)
        ax.axhline(0.0, color="black", linewidth=0.8)
        ax.set_title(title)
        ax.set_xlabel("Prompt Index")
        ax.grid(axis="y", linestyle="--", alpha=0.35)
    plt.tight_layout()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(output_path, dpi=220, bbox_inches="tight")
    plt.close(fig)


def render_summary_json(rows: list[dict], output_path: Path) -> None:
    keys = rows[0]["metrics"]["delta"].keys()
    summary = {key: float(np.mean([row["metrics"]["delta"][key] for row in rows])) for key in keys}
    payload = {
        "summary_delta": summary,
        "per_prompt": [
            {
                "idx": row["idx"],
                "prompt": row["prompt"],
                "delta": row["metrics"]["delta"],
            }
            for row in rows
        ],
    }
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def main() -> None:
    args = parse_args()
    manifest = load_manifest(args.manifest)

    if args.output_dir is None:
        output_dir = args.manifest.parent / "plots"
    else:
        output_dir = args.output_dir
    output_dir.mkdir(parents=True, exist_ok=True)
    triptych_dir = output_dir / "triptychs"
    triptych_dir.mkdir(parents=True, exist_ok=True)

    rows: list[dict] = []
    for row in manifest:
        base_path = Path(row["baseline_image"])
        lora_path = Path(row["lora_image"])
        base = load_rgb(base_path)
        lora = load_rgb(lora_path)
        diff = diff_heatmap(base, lora)
        metrics = compute_metrics(base, lora)
        rows.append(
            {
                "idx": row["idx"],
                "prompt": row["prompt"],
                "baseline_img": base,
                "lora_img": lora,
                "diff_img": diff,
                "metrics": metrics,
            }
        )
        save_triptych(
            output_path=triptych_dir / f"prompt_{row['idx']:02d}_triptych.png",
            idx=row["idx"],
            prompt=row["prompt"],
            base=base,
            lora=lora,
            diff=diff,
            metrics=metrics["delta"],
        )

    render_grid(rows, output_dir / "comparison_grid.png", display_width=args.display_width)
    render_metric_bars(rows, output_dir / "metric_deltas.png")
    render_summary_json(rows, output_dir / "comparison_summary.json")

    print(f"Saved grid: {output_dir / 'comparison_grid.png'}")
    print(f"Saved metric chart: {output_dir / 'metric_deltas.png'}")
    print(f"Saved summary: {output_dir / 'comparison_summary.json'}")
    print(f"Saved triptychs: {triptych_dir}")


if __name__ == "__main__":
    main()
