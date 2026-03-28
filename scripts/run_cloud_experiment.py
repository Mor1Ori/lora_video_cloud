#!/usr/bin/env python3
"""Run a config-driven image LoRA experiment for cloud training and video validation."""

from __future__ import annotations

import argparse
import json
import shlex
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run preprocess/train/infer/compare/video-eval stages from one JSON config."
    )
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--run-name", type=str, default=None)
    parser.add_argument("--skip-preprocess", action="store_true")
    parser.add_argument("--skip-train", action="store_true")
    parser.add_argument("--skip-infer", action="store_true")
    parser.add_argument("--skip-compare", action="store_true")
    parser.add_argument("--skip-video", action="store_true")
    parser.add_argument("--dry-run", action="store_true")
    return parser.parse_args()


def load_json(path: Path) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def to_str(value: Path | str | int | float) -> str:
    return str(value)


def run_command(cmd: list[str], dry_run: bool) -> None:
    print(f"[run] {shlex.join(cmd)}")
    if dry_run:
        return
    subprocess.run(cmd, check=True, cwd=PROJECT_ROOT)


def add_optional_args(cmd: list[str], mapping: dict[str, object]) -> None:
    for flag, value in mapping.items():
        if value is None:
            continue
        if isinstance(value, bool):
            if value:
                cmd.append(flag)
            continue
        cmd.extend([flag, to_str(value)])


def build_run_name(config: dict, override: str | None) -> str:
    if override:
        return override
    experiment = config.get("experiment", {})
    base = experiment.get("name", "cloud_lora")
    timestamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    return f"{base}_{timestamp}"


def write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def get_model_name(section: dict, fallback: dict) -> str:
    return section.get(
        "pretrained_model_name_or_path",
        fallback.get("pretrained_model_name_or_path", "runwayml/stable-diffusion-v1-5"),
    )


def main() -> None:
    args = parse_args()
    config = load_json(args.config)
    run_name = build_run_name(config, args.run_name)

    experiment_cfg = config.get("experiment", {})
    artifacts_root = PROJECT_ROOT / experiment_cfg.get("artifacts_root", "artifacts/runs")
    run_root = artifacts_root / run_name
    run_root.mkdir(parents=True, exist_ok=True)

    resolved_config = json.loads(json.dumps(config))
    resolved_config["resolved"] = {
        "run_name": run_name,
        "run_root": str(run_root.relative_to(PROJECT_ROOT)).replace("\\", "/"),
        "config_path": str(args.config).replace("\\", "/"),
    }
    write_json(run_root / "resolved_config.json", resolved_config)

    image_data = config.get("image_data", {})
    processed_dir = Path(image_data.get("output_dir", "data/processed"))

    train_cfg = config.get("train", {})
    train_output_dir = run_root / "lora"
    default_resolution = train_cfg.get("resolution", image_data.get("size", 512))
    default_seed = train_cfg.get("seed", 42)
    default_cache_dir = train_cfg.get("cache_dir", "artifacts/hf_cache")

    if not args.skip_preprocess and image_data.get("enabled", True):
        preprocess_cmd = [sys.executable, "scripts/preprocess.py"]
        add_optional_args(
            preprocess_cmd,
            {
                "--input-dir": image_data.get("input_dir", "data/raw"),
                "--output-dir": processed_dir,
                "--size": image_data.get("size", default_resolution),
                "--val-ratio": image_data.get("val_ratio", 0.2),
                "--seed": image_data.get("seed", default_seed),
                "--caption-ext": image_data.get("caption_ext", ".txt"),
                "--copy-only": image_data.get("copy_only", False),
            },
        )
        run_command(preprocess_cmd, args.dry_run)

    if not args.skip_train:
        metadata_file = Path(
            train_cfg.get("metadata_file", processed_dir / "metadata_train.jsonl")
        )
        train_cmd = [sys.executable, "scripts/train_lora_image.py"]
        add_optional_args(
            train_cmd,
            {
                "--pretrained-model-name-or-path": get_model_name(train_cfg, {}),
                "--train-data-dir": train_cfg.get("train_data_dir", processed_dir),
                "--metadata-file": metadata_file,
                "--output-dir": train_output_dir,
                "--cache-dir": default_cache_dir,
                "--resolution": default_resolution,
                "--train-batch-size": train_cfg.get("train_batch_size", 1),
                "--num-train-epochs": train_cfg.get("num_train_epochs", 1),
                "--max-train-steps": train_cfg.get("max_train_steps", 200),
                "--save-steps": train_cfg.get("save_steps", 100),
                "--learning-rate": train_cfg.get("learning_rate", 1e-4),
                "--adam-beta1": train_cfg.get("adam_beta1", 0.9),
                "--adam-beta2": train_cfg.get("adam_beta2", 0.999),
                "--adam-weight-decay": train_cfg.get("adam_weight_decay", 1e-2),
                "--adam-epsilon": train_cfg.get("adam_epsilon", 1e-8),
                "--max-grad-norm": train_cfg.get("max_grad_norm", 1.0),
                "--gradient-accumulation-steps": train_cfg.get(
                    "gradient_accumulation_steps", 1
                ),
                "--dataloader-num-workers": train_cfg.get("dataloader_num_workers", 0),
                "--seed": default_seed,
                "--rank": train_cfg.get("rank", 8),
                "--mixed-precision": train_cfg.get("mixed_precision", "fp16"),
                "--caption-dropout": train_cfg.get("caption_dropout", 0.0),
                "--allow-tf32": train_cfg.get("allow_tf32", False),
            },
        )
        run_command(train_cmd, args.dry_run)

    infer_cfg = config.get("infer", {})
    if not args.skip_infer and infer_cfg.get("enabled", True):
        infer_cmd = [sys.executable, "scripts/infer_lora_image.py"]
        add_optional_args(
            infer_cmd,
            {
                "--pretrained-model-name-or-path": get_model_name(infer_cfg, train_cfg),
                "--lora-path": train_output_dir,
                "--weight-name": infer_cfg.get("weight_name", "pytorch_lora_weights.safetensors"),
                "--output-dir": run_root / "infer",
                "--cache-dir": infer_cfg.get("cache_dir", default_cache_dir),
                "--prompt": infer_cfg.get(
                    "prompt",
                    "a peaceful countryside town at sunset, detailed hand-drawn animation style",
                ),
                "--negative-prompt": infer_cfg.get(
                    "negative_prompt", "low quality, blurry, distorted, watermark, text"
                ),
                "--num-images": infer_cfg.get("num_images", 4),
                "--steps": infer_cfg.get("steps", 30),
                "--guidance-scale": infer_cfg.get("guidance_scale", 7.5),
                "--height": infer_cfg.get("height", default_resolution),
                "--width": infer_cfg.get("width", default_resolution),
                "--seed": infer_cfg.get("seed", default_seed),
            },
        )
        run_command(infer_cmd, args.dry_run)

    compare_cfg = config.get("compare", {})
    if not args.skip_compare and compare_cfg.get("enabled", True):
        compare_cmd = [sys.executable, "scripts/generate_prompt_comparison.py"]
        add_optional_args(
            compare_cmd,
            {
                "--pretrained-model-name-or-path": get_model_name(compare_cfg, train_cfg),
                "--lora-path": train_output_dir,
                "--weight-name": compare_cfg.get("weight_name", "pytorch_lora_weights.safetensors"),
                "--output-dir": run_root / "compare",
                "--cache-dir": compare_cfg.get("cache_dir", default_cache_dir),
                "--prompt-file": compare_cfg.get("prompt_file"),
                "--steps": compare_cfg.get("steps", 30),
                "--guidance-scale": compare_cfg.get("guidance_scale", 7.5),
                "--height": compare_cfg.get("height", default_resolution),
                "--width": compare_cfg.get("width", default_resolution),
                "--seed": compare_cfg.get("seed", default_seed),
                "--negative-prompt": compare_cfg.get(
                    "negative_prompt", "low quality, blurry, distorted, watermark, text"
                ),
            },
        )
        run_command(compare_cmd, args.dry_run)

    video_cfg = config.get("video_batch", {})
    if not args.skip_video and video_cfg.get("enabled", False):
        baseline_dir = run_root / "video_gen_baseline"
        lora_dir = run_root / "video_gen_lora"
        video_eval_dir = run_root / "video_eval"

        video_gen_cmd = [sys.executable, "scripts/generate_video_style_batch.py"]
        add_optional_args(
            video_gen_cmd,
            {
                "--pretrained-model-name-or-path": get_model_name(video_cfg, train_cfg),
                "--cache-dir": video_cfg.get("cache_dir", default_cache_dir),
                "--baseline-output-dir": baseline_dir,
                "--lora-output-dir": lora_dir,
                "--lora-path": train_output_dir,
                "--weight-name": video_cfg.get("weight_name", "pytorch_lora_weights.safetensors"),
                "--prompt-file": video_cfg.get("prompt_file"),
                "--negative-prompt": video_cfg.get(
                    "negative_prompt", "low quality, blurry, distorted, watermark, text"
                ),
                "--num-frames": video_cfg.get("num_frames", 12),
                "--steps": video_cfg.get("steps", 20),
                "--guidance-scale": video_cfg.get("guidance_scale", 7.5),
                "--strength": video_cfg.get("strength", 0.30),
                "--height": video_cfg.get("height", default_resolution),
                "--width": video_cfg.get("width", default_resolution),
                "--seed": video_cfg.get("seed", default_seed),
                "--fps": video_cfg.get("fps", 8),
            },
        )
        run_command(video_gen_cmd, args.dry_run)

        baseline_eval_cmd = [sys.executable, "scripts/eval_video_consistency.py"]
        add_optional_args(
            baseline_eval_cmd,
            {
                "--clips-dir": baseline_dir,
                "--output": video_eval_dir / "consistency_baseline.json",
                "--min-frames": video_cfg.get("min_eval_frames", 8),
            },
        )
        run_command(baseline_eval_cmd, args.dry_run)

        lora_eval_cmd = [sys.executable, "scripts/eval_video_consistency.py"]
        add_optional_args(
            lora_eval_cmd,
            {
                "--clips-dir": lora_dir,
                "--output": video_eval_dir / "consistency_lora.json",
                "--min-frames": video_cfg.get("min_eval_frames", 8),
            },
        )
        run_command(lora_eval_cmd, args.dry_run)

    manifest = {
        "run_name": run_name,
        "run_root": str(run_root.relative_to(PROJECT_ROOT)).replace("\\", "/"),
        "processed_dir": str(processed_dir).replace("\\", "/"),
        "train_output_dir": str(train_output_dir.relative_to(PROJECT_ROOT)).replace("\\", "/"),
        "stages": {
            "preprocess_ran": not args.skip_preprocess and image_data.get("enabled", True),
            "train_ran": not args.skip_train,
            "infer_ran": not args.skip_infer and infer_cfg.get("enabled", True),
            "compare_ran": not args.skip_compare and compare_cfg.get("enabled", True),
            "video_ran": not args.skip_video and video_cfg.get("enabled", False),
        },
    }
    write_json(run_root / "run_manifest.json", manifest)
    print(f"[done] manifest saved to {run_root / 'run_manifest.json'}")


if __name__ == "__main__":
    main()
