# Session Handoff

## 基本背景

- 项目类型：本科毕业设计，主题围绕 LoRA 风格学习与图像/视频生成验证。
- 原始项目阶段：本地低性能显卡上完成了小样本、低分辨率验证。
- 当前目标：迁移到 AutoDL 云平台，在 4090 上使用更合适的数据集重新训练 LoRA，并继续图像与视频阶段实验。

## 本次对话中完成的主要工作

### 1. 梳理项目当前进度

已确认项目不再停留在“只有本地小样本验证”阶段，而是已经具备：

- 图像数据预处理闭环
- 图像 LoRA 训练闭环
- baseline vs LoRA 图像对比
- 视频生成 smoke test
- 视频一致性评测脚本
- 实验记录与协议文档

项目已有的重要目录和文件：

- `data/processed/`
- `data/video_processed/`
- `artifacts/`
- `reports/`
- `docs/`

### 2. 完成云端工作流重构

新增或更新了以下内容：

- 新增统一实验入口：
  - `scripts/run_cloud_experiment.py`
- 新增 4090 配置模板：
  - `configs/cloud_4090_ghibli_hq.json`
- 新增云端运行说明：
  - `docs/cloud_4090_runbook.md`
- 新增高质量 prompt 文件：
  - `data/prompts/video_prompts_ghibli_hq.txt`
- 更新推理脚本，支持 `weight_name` 与推理 manifest：
  - `scripts/infer_lora_image.py`
- 更新项目说明：
  - `README.md`
- 更新忽略规则：
  - `.gitignore`

### 3. 数据集选择与下载

最初尝试过两种路线：

1. 官方图廊下载
- 编写过：
  - `scripts/download_ghibli_gallery_dataset.py`
- 后来放弃作为主训练集使用，因为用户认为 caption 不够理想、重复度较高。

2. Hugging Face 数据集
- 最终采用：
  - `Nechintosh/ghibli`
- 使用 AutoDL 学术加速访问 Hugging Face。
- 新增下载导出脚本：
  - `scripts/download_hf_ghibli_dataset.py`

最终导出结果：

- 数据目录：
  - `data/raw/ghibli_hq_v1`
- 文件数量：
  - `810` 张图片
  - `810` 个同名 caption
- 下载清单：
  - `data/raw/ghibli_hq_v1/_hf_manifest.json`

旧的官方图廊备份目录：

- `data/raw/ghibli_gallery_backup_20260327_1800`

### 4. 新数据预处理

执行过：

```bash
python scripts/preprocess.py --input-dir data/raw/ghibli_hq_v1 --output-dir data/processed/ghibli_hq_v1_768 --size 768 --val-ratio 0.1
```

结果：

- `scanned: 810`
- `valid: 810`
- `invalid: 0`
- `train: 729`
- `val: 81`
- `captions_found: 810`
- `captions_missing: 0`

对应目录：

- `data/processed/ghibli_hq_v1_768`

### 5. 第一轮新数据短训

执行命令：

```bash
python scripts/train_lora_image.py \
  --train-data-dir data/processed/ghibli_hq_v1_768 \
  --metadata-file data/processed/ghibli_hq_v1_768/metadata_train.jsonl \
  --output-dir artifacts/runs/ghibli_hq_firstcheck/lora \
  --cache-dir artifacts/hf_cache \
  --resolution 768 \
  --train-batch-size 1 \
  --num-train-epochs 3 \
  --max-train-steps 300 \
  --save-steps 100 \
  --learning-rate 1e-4 \
  --rank 16 \
  --gradient-accumulation-steps 2 \
  --dataloader-num-workers 4 \
  --mixed-precision fp16 \
  --allow-tf32
```

结果：

- 成功训练到 `300 step`
- 最优训练损失：
  - `0.001997761894017458`
- 权重目录：
  - `artifacts/runs/ghibli_hq_firstcheck/lora`

### 6. 第一轮图像推理与图像对比

已完成：

- 推理目录：
  - `artifacts/runs/ghibli_hq_firstcheck/infer`
- 对比目录：
  - `artifacts/runs/ghibli_hq_firstcheck/compare`
- 对比清单：
  - `artifacts/runs/ghibli_hq_firstcheck/compare/comparison_manifest.json`

### 7. 新增对比结果绘图脚本

为方便论文展示，新增：

- `scripts/plot_comparison_report.py`

该脚本会输出：

- 总览对比图：
  - `comparison_grid.png`
- 指标柱状图：
  - `metric_deltas.png`
- 每组三联图：
  - `triptychs/prompt_xx_triptych.png`
- 汇总指标：
  - `comparison_summary.json`

已在以下目录生成成功：

- `artifacts/runs/ghibli_hq_firstcheck/compare/plots`

### 8. 对第一轮新数据结果的判断

对 `ghibli_hq_firstcheck` 的判断是：

- LoRA 已经生效
- 与 baseline 存在明显差异
- 但整体更偏“柔化/压平”，风格强化还不够强
- 当前 `300 step` 仍然偏早期

结论：

- 可以继续长训
- 也可以尝试调整 caption

### 9. 尝试过一轮 caption 轻量统一风格增强

新增脚本：

- `scripts/enhance_captions_style.py`

执行过：

- 对 `data/raw/ghibli_hq_v1` 下全部 `810` 个 caption 增加统一风格前后缀
- 同步重新预处理数据

但用户主观判断：

- 增强后的效果不如修改前

因此最终决定：

- 放弃该版本 caption 增强
- 恢复原始 caption

恢复方式：

- 根据
  - `data/raw/ghibli_hq_v1/_caption_enhancement_manifest.jsonl`
  逐条恢复原始文本
- 然后重新执行预处理

当前状态已经确认恢复：

- `data/raw/ghibli_hq_v1/ghibli_0001.txt`
- `data/raw/ghibli_hq_v1/ghibli_0262.txt`

都已回到增强前原始文本。

并且预处理已重新完成：

```bash
python scripts/preprocess.py --input-dir data/raw/ghibli_hq_v1 --output-dir data/processed/ghibli_hq_v1_768 --size 768 --val-ratio 0.1
```

## 当前推荐继续执行的流程

如果要继续用“恢复后的原始 caption 版本”训练，建议按以下顺序：

### A. 重新做短训验证

```bash
python scripts/train_lora_image.py \
  --train-data-dir data/processed/ghibli_hq_v1_768 \
  --metadata-file data/processed/ghibli_hq_v1_768/metadata_train.jsonl \
  --output-dir artifacts/runs/ghibli_hq_firstcheck_restored/lora \
  --cache-dir artifacts/hf_cache \
  --resolution 768 \
  --train-batch-size 1 \
  --num-train-epochs 3 \
  --max-train-steps 300 \
  --save-steps 100 \
  --learning-rate 1e-4 \
  --rank 16 \
  --gradient-accumulation-steps 2 \
  --dataloader-num-workers 4 \
  --mixed-precision fp16 \
  --allow-tf32
```

### B. 推理检查

```bash
python scripts/infer_lora_image.py \
  --lora-path artifacts/runs/ghibli_hq_firstcheck_restored/lora \
  --weight-name pytorch_lora_weights.safetensors \
  --output-dir artifacts/runs/ghibli_hq_firstcheck_restored/infer \
  --prompt "a peaceful European-style seaside town at golden hour, whimsical hand-drawn animation style, richly painted background, cinematic composition" \
  --num-images 4 \
  --steps 35 \
  --guidance-scale 7.5 \
  --height 768 \
  --width 768 \
  --seed 42
```

### C. baseline vs LoRA 对比

```bash
python scripts/generate_prompt_comparison.py \
  --lora-path artifacts/runs/ghibli_hq_firstcheck_restored/lora \
  --weight-name pytorch_lora_weights.safetensors \
  --output-dir artifacts/runs/ghibli_hq_firstcheck_restored/compare \
  --prompt-file data/prompts/video_prompts_ghibli_hq.txt \
  --steps 30 \
  --guidance-scale 7.5 \
  --height 768 \
  --width 768 \
  --seed 42
```

### D. 对比可视化

```bash
python scripts/plot_comparison_report.py \
  --manifest artifacts/runs/ghibli_hq_firstcheck_restored/compare/comparison_manifest.json
```

### E. 如果结果满意，再进行长训

```bash
python scripts/train_lora_image.py \
  --train-data-dir data/processed/ghibli_hq_v1_768 \
  --metadata-file data/processed/ghibli_hq_v1_768/metadata_train.jsonl \
  --output-dir artifacts/runs/ghibli_hq_longrun_restored/lora \
  --cache-dir artifacts/hf_cache \
  --resolution 768 \
  --train-batch-size 1 \
  --num-train-epochs 6 \
  --max-train-steps 2000 \
  --save-steps 250 \
  --learning-rate 1e-4 \
  --rank 16 \
  --gradient-accumulation-steps 2 \
  --dataloader-num-workers 4 \
  --mixed-precision fp16 \
  --allow-tf32
```

## 重要结论

- 最终主数据集是 `Nechintosh/ghibli` 导出的 `810` 张数据。
- 当前推荐继续使用“原始 caption 版本”，不要使用统一风格增强版本。
- 云端工作流、可视化脚本、数据下载脚本、论文展示脚本都已经加入仓库。
- 如果更换机器或实例，优先保留本文件，便于快速恢复上下文。
