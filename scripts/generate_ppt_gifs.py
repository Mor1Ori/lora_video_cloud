#!/usr/bin/env python3
"""Generate presentation-ready GIFs from one high-quality keyframe per prompt."""

from __future__ import annotations

import argparse
import json
import math
import os
from pathlib import Path

# Set cache paths before importing diffusers/transformers.
_PROJECT_ROOT = Path(__file__).resolve().parents[1]
_CACHE_ROOT = _PROJECT_ROOT / "artifacts" / "hf_cache"
os.environ.setdefault("HF_HOME", str(_CACHE_ROOT.resolve()))
os.environ.setdefault("HUGGINGFACE_HUB_CACHE", str((_CACHE_ROOT / "hub").resolve()))

import torch
from PIL import Image, ImageEnhance
from diffusers import StableDiffusionPipeline


DEFAULT_PROMPTS = [
    "a peaceful harbor town at sunset, whimsical hand-drawn animation style, gentle drifting camera",
    "a countryside railway crossing in spring, richly painted animation background, soft breeze, slow camera motion",
    "a small bakery street after rain, warm window light, detailed storybook anime style, cinematic movement",
    "an old stone bridge over clear water, lush greenery, nostalgic animation film look, subtle camera pan",
]

MOTIONS = ("zoom_in", "zoom_out", "pan_left", "pan_right", "pan_up", "pan_down")
ALIVE_EFFECTS = ("none", "subtle", "wind", "water")
PRESENTATION_SUFFIX = (
    "high quality, clean composition, detailed painted background, "
    "stable subject, presentation slide still, no text"
)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Generate stable GIFs for PPT: one high-quality generated keyframe plus "
            "deterministic camera motion frames."
        )
    )
    parser.add_argument(
        "--pretrained-model-name-or-path",
        type=str,
        default="runwayml/stable-diffusion-v1-5",
    )
    parser.add_argument("--cache-dir", type=Path, default=Path("artifacts/hf_cache"))
    parser.add_argument("--output-dir", type=Path, default=Path("artifacts/ppt_gifs"))
    parser.add_argument("--prompt-file", type=Path, default=Path("data/prompts/video_prompts_ghibli_hq.txt"))
    parser.add_argument("--max-prompts", type=int, default=4)
    parser.add_argument(
        "--negative-prompt",
        type=str,
        default=(
            "low quality, blurry, distorted, bad anatomy, deformed, duplicate, "
            "watermark, logo, text, subtitles, cropped subject, harsh flicker"
        ),
    )
    parser.add_argument(
        "--lora-path",
        type=Path,
        default=Path("artifacts/runs/ghibli_hq_captionboost_longrun/lora"),
    )
    parser.add_argument("--weight-name", type=str, default="pytorch_lora_weights.safetensors")
    parser.add_argument("--num-frames", type=int, default=12)
    parser.add_argument("--steps", type=int, default=32)
    parser.add_argument("--guidance-scale", type=float, default=7.5)
    parser.add_argument("--height", type=int, default=768)
    parser.add_argument("--width", type=int, default=768)
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--fps", type=int, default=8)
    parser.add_argument("--motion", choices=(*MOTIONS, "cycle"), default="cycle")
    parser.add_argument(
        "--motion-amount",
        type=float,
        default=0.10,
        help="Fractional crop movement or zoom change across the GIF.",
    )
    parser.add_argument(
        "--source-scale",
        type=float,
        default=1.10,
        help="Generate a larger keyframe before cropping to the final GIF size.",
    )
    parser.add_argument("--brightness", type=float, default=1.02)
    parser.add_argument("--contrast", type=float, default=1.04)
    parser.add_argument(
        "--alive-effect",
        choices=ALIVE_EFFECTS,
        default="subtle",
        help="Add slight frame-to-frame content motion after camera movement.",
    )
    parser.add_argument(
        "--alive-strength",
        type=float,
        default=1.0,
        help="Strength multiplier for subtle living-still motion.",
    )
    parser.add_argument("--no-lora", action="store_true")
    return parser.parse_args()


def round_to_multiple(value: int, multiple: int = 64) -> int:
    return max(multiple, int(math.ceil(value / multiple) * multiple))


def load_prompts(prompt_file: Path | None, max_prompts: int) -> list[str]:
    if max_prompts < 1:
        raise SystemExit("--max-prompts must be >= 1")
    if prompt_file is None or not prompt_file.exists():
        return DEFAULT_PROMPTS[:max_prompts]

    prompts = [line.strip() for line in prompt_file.read_text(encoding="utf-8").splitlines()]
    prompts = [line for line in prompts if line]
    if not prompts:
        return DEFAULT_PROMPTS[:max_prompts]
    return prompts[:max_prompts]


def save_gif(frames: list[Image.Image], path: Path, fps: int) -> None:
    if not frames:
        return
    duration_ms = max(1, int(1000 / max(1, fps)))
    frames[0].save(
        path,
        save_all=True,
        append_images=frames[1:],
        duration=duration_ms,
        loop=0,
        disposal=2,
    )


def ease_in_out(t: float) -> float:
    return t


def paste_shifted_band(dst: Image.Image, band: Image.Image, y: int, dx: int) -> None:
    width, band_height = band.size
    if dx == 0:
        dst.paste(band, (0, y))
        return

    shifted = Image.new("RGB", band.size)
    if dx > 0:
        shifted.paste(band.crop((0, 0, width - dx, band_height)), (dx, 0))
        edge = band.crop((0, 0, 1, band_height)).resize((dx, band_height))
        shifted.paste(edge, (0, 0))
    else:
        shift = abs(dx)
        shifted.paste(band.crop((shift, 0, width, band_height)), (0, 0))
        edge = band.crop((width - 1, 0, width, band_height)).resize((shift, band_height))
        shifted.paste(edge, (width - shift, 0))
    dst.paste(shifted, (0, y))


def wave_warp(
    frame: Image.Image,
    phase: float,
    amplitude: float,
    band_height: int,
    frequency: float,
    region_start: float = 0.0,
) -> Image.Image:
    if amplitude <= 0:
        return frame

    width, height = frame.size
    start_y = int(height * region_start)
    out = frame.copy()
    max_shift = max(1, int(round(amplitude)))
    for y in range(start_y, height, band_height):
        lower = min(height, y + band_height)
        center_y = (y + lower) * 0.5
        local_amp = max_shift
        if region_start > 0:
            local_t = (center_y - start_y) / max(1, height - start_y)
            local_amp = max(1, int(round(max_shift * (0.35 + 0.65 * local_t))))
        dx = int(round(math.sin(phase + center_y * frequency) * local_amp))
        band = frame.crop((0, y, width, lower))
        paste_shifted_band(out, band, y, dx)
    return out


def light_breath(frame: Image.Image, phase: float, strength: float) -> Image.Image:
    if strength <= 0:
        return frame
    factor = 1.0 + math.sin(phase) * 0.012 * strength
    color_factor = 1.0 + math.cos(phase * 0.7) * 0.006 * strength
    frame = ImageEnhance.Brightness(frame).enhance(factor)
    return ImageEnhance.Color(frame).enhance(color_factor)


def apply_alive_effect(
    frame: Image.Image,
    idx: int,
    total: int,
    effect: str,
    strength: float,
    seed: int,
) -> Image.Image:
    if effect == "none" or strength <= 0:
        return frame

    phase = 2.0 * math.pi * ((idx + (seed % 17) * 0.071) / max(1, total))
    if effect == "wind":
        frame = wave_warp(
            frame,
            phase=phase,
            amplitude=1.8 * strength,
            band_height=10,
            frequency=0.045,
            region_start=0.0,
        )
    elif effect == "water":
        frame = wave_warp(
            frame,
            phase=phase * 1.2,
            amplitude=2.2 * strength,
            band_height=8,
            frequency=0.060,
            region_start=0.50,
        )
    else:
        frame = wave_warp(
            frame,
            phase=phase,
            amplitude=1.2 * strength,
            band_height=14,
            frequency=0.035,
            region_start=0.0,
        )
        frame = wave_warp(
            frame,
            phase=phase * 1.35 + 1.7,
            amplitude=0.9 * strength,
            band_height=9,
            frequency=0.055,
            region_start=0.58,
        )
    return light_breath(frame, phase, strength)


def crop_frame(
    image: Image.Image,
    width: int,
    height: int,
    idx: int,
    total: int,
    motion: str,
    amount: float,
) -> Image.Image:
    t = ease_in_out(idx / max(1, total - 1))

    # Keep at least one source pixel wider/taller than the crop window for motion.
    min_scale = max(width / image.width, height / image.height)
    start_scale = min_scale
    end_scale = min_scale * (1.0 + amount)
    if motion == "zoom_out":
        start_scale, end_scale = end_scale, start_scale

    scale = start_scale + (end_scale - start_scale) * t
    crop_w = min(image.width, max(width, int(round(width / scale))))
    crop_h = min(image.height, max(height, int(round(height / scale))))

    max_x = max(0, image.width - crop_w)
    max_y = max(0, image.height - crop_h)
    center_x = max_x / 2.0
    center_y = max_y / 2.0

    if motion == "pan_left":
        x = max_x * (1.0 - t)
        y = center_y
    elif motion == "pan_right":
        x = max_x * t
        y = center_y
    elif motion == "pan_up":
        x = center_x
        y = max_y * (1.0 - t)
    elif motion == "pan_down":
        x = center_x
        y = max_y * t
    else:
        x = center_x
        y = center_y

    box = (
        int(round(x)),
        int(round(y)),
        int(round(x + crop_w)),
        int(round(y + crop_h)),
    )
    return image.crop(box).resize((width, height), Image.Resampling.LANCZOS)


def make_motion_frames(
    keyframe: Image.Image,
    width: int,
    height: int,
    num_frames: int,
    motion: str,
    amount: float,
    brightness: float,
    contrast: float,
    alive_effect: str,
    alive_strength: float,
    seed: int,
) -> list[Image.Image]:
    frames: list[Image.Image] = []
    for idx in range(num_frames):
        frame = crop_frame(keyframe, width, height, idx, num_frames, motion, amount)
        frame = apply_alive_effect(
            frame=frame,
            idx=idx,
            total=num_frames,
            effect=alive_effect,
            strength=alive_strength,
            seed=seed,
        )
        if brightness != 1.0:
            frame = ImageEnhance.Brightness(frame).enhance(brightness)
        if contrast != 1.0:
            frame = ImageEnhance.Contrast(frame).enhance(contrast)
        frames.append(frame.convert("RGB"))
    return frames


def choose_motion(requested: str, index: int) -> str:
    if requested != "cycle":
        return requested
    return MOTIONS[index % len(MOTIONS)]


def main() -> None:
    args = parse_args()
    if args.num_frames < 2:
        raise SystemExit("--num-frames must be >= 2")
    if args.width < 64 or args.height < 64:
        raise SystemExit("--width and --height must be >= 64")
    if args.source_scale < 1.0:
        raise SystemExit("--source-scale must be >= 1.0")
    if args.motion_amount < 0:
        raise SystemExit("--motion-amount must be >= 0")
    if args.alive_strength < 0:
        raise SystemExit("--alive-strength must be >= 0")

    args.cache_dir.mkdir(parents=True, exist_ok=True)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    os.environ.setdefault("HF_HOME", str(args.cache_dir.resolve()))
    os.environ.setdefault("HUGGINGFACE_HUB_CACHE", str((args.cache_dir / "hub").resolve()))

    prompts = load_prompts(args.prompt_file, args.max_prompts)
    source_width = round_to_multiple(int(round(args.width * args.source_scale)))
    source_height = round_to_multiple(int(round(args.height * args.source_scale)))

    device = torch.device("cuda" if torch.cuda.is_available() else "cpu")
    dtype = torch.float16 if device.type == "cuda" else torch.float32
    pipe = StableDiffusionPipeline.from_pretrained(
        args.pretrained_model_name_or_path,
        torch_dtype=dtype,
        safety_checker=None,
        requires_safety_checker=False,
        cache_dir=args.cache_dir,
    ).to(device)
    pipe.set_progress_bar_config(disable=False)

    lora_path = None if args.no_lora else args.lora_path
    if lora_path is not None:
        if not lora_path.exists():
            raise SystemExit(f"lora path not found: {lora_path}")
        pipe.load_lora_weights(lora_path, weight_name=args.weight_name)

    records = []
    for prompt_index, prompt in enumerate(prompts):
        clip_id = f"ppt_{prompt_index + 1:04d}"
        clip_dir = args.output_dir / clip_id
        clip_dir.mkdir(parents=True, exist_ok=True)

        full_prompt = f"{prompt}, {PRESENTATION_SUFFIX}"
        clip_seed = args.seed + prompt_index * 1000
        generator = torch.Generator(device=device.type).manual_seed(clip_seed)
        print(f"[generate] {clip_id}: {prompt}")
        keyframe = pipe(
            prompt=full_prompt,
            negative_prompt=args.negative_prompt,
            num_inference_steps=args.steps,
            guidance_scale=args.guidance_scale,
            height=source_height,
            width=source_width,
            generator=generator,
        ).images[0].convert("RGB")

        keyframe_path = clip_dir / "keyframe.png"
        keyframe.save(keyframe_path)

        motion = choose_motion(args.motion, prompt_index)
        frames = make_motion_frames(
            keyframe=keyframe,
            width=args.width,
            height=args.height,
            num_frames=args.num_frames,
            motion=motion,
            amount=args.motion_amount,
            brightness=args.brightness,
            contrast=args.contrast,
            alive_effect=args.alive_effect,
            alive_strength=args.alive_strength,
            seed=clip_seed,
        )

        frame_paths = []
        for frame_index, frame in enumerate(frames):
            frame_path = clip_dir / f"{frame_index:06d}.png"
            frame.save(frame_path)
            frame_paths.append(str(frame_path).replace("\\", "/"))

        gif_path = args.output_dir / f"{clip_id}.gif"
        save_gif(frames, gif_path, fps=args.fps)

        records.append(
            {
                "clip_id": clip_id,
                "prompt": prompt,
                "full_prompt": full_prompt,
                "negative_prompt": args.negative_prompt,
                "seed": clip_seed,
                "motion": motion,
                "motion_amount": args.motion_amount,
                "alive_effect": args.alive_effect,
                "alive_strength": args.alive_strength,
                "num_frames": args.num_frames,
                "fps": args.fps,
                "duration_ms": max(1, int(1000 / max(1, args.fps))),
                "height": args.height,
                "width": args.width,
                "source_height": source_height,
                "source_width": source_width,
                "steps": args.steps,
                "guidance_scale": args.guidance_scale,
                "lora_path": None if lora_path is None else str(lora_path).replace("\\", "/"),
                "keyframe": str(keyframe_path).replace("\\", "/"),
                "frames": frame_paths,
                "gif": str(gif_path).replace("\\", "/"),
            }
        )
        print(f"saved gif: {gif_path}")

    manifest = {
        "mode": "presentation_keyframe_motion",
        "prompt_file": None if args.prompt_file is None else str(args.prompt_file).replace("\\", "/"),
        "clip_count": len(records),
        "records": records,
    }
    manifest_path = args.output_dir / "ppt_gif_manifest.json"
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
    print(f"saved manifest: {manifest_path}")


if __name__ == "__main__":
    main()
