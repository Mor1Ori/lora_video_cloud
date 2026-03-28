# Cloud 4090 Runbook

本项目原本更偏向本地小样本、低分辨率验证。现在推荐把云端完整实验统一收敛到一个 JSON 配置文件和一个总入口脚本上。

## 1. 推荐的数据目录

高质量新数据集建议按下面方式组织：

```text
data/raw/
`- ghibli_hq_v1/
   |- img_0001.jpg
   |- img_0001.txt
   |- img_0002.png
   `- ...
```

说明：

- 图片与同名 caption 文本成对放置。
- caption 尽量写清主体、场景、光照、镜头感、画风关键词。
- 如果后续还会切换别的数据集，继续保留 `ghibli_hq_v2`、`ghibli_mix_v1` 这样的版本命名。

## 2. 云端实验统一入口

新增入口脚本：

```bash
python scripts/run_cloud_experiment.py --config configs/cloud_4090_ghibli_hq.json
```

这个入口会按顺序执行：

1. 图像数据预处理
2. LoRA 训练
3. 图像推理样例生成
4. baseline vs LoRA 图像对比
5. baseline vs LoRA 批量视频生成
6. 视频时序一致性评测

所有本次实验的结果都会自动落到：

```text
artifacts/runs/<run_name>/
```

其中包含：

- `resolved_config.json`
- `run_manifest.json`
- `lora/`
- `infer/`
- `compare/`
- `video_gen_baseline/`
- `video_gen_lora/`
- `video_eval/`

## 3. 4090 推荐初始参数

当前示例配置 `configs/cloud_4090_ghibli_hq.json` 采用：

- 分辨率：`768`
- LoRA rank：`16`
- batch size：`1`
- gradient accumulation：`2`
- 最大步数：`2000`
- epochs：`10`

这是一个偏稳妥的起点，不是唯一最优解。

如果显存仍然宽裕，可以优先尝试：

- 把 `gradient_accumulation_steps` 从 `2` 调到 `1`
- 或把 `rank` 从 `16` 调到 `32`

如果你想先快速验证新数据集可用性，可以先把：

- `max_train_steps` 改成 `300`
- `save_steps` 改成 `100`

## 4. 建议实验节奏

第一轮：

- 用新高质量数据集跑 `768 / rank16 / steps300`
- 看训练是否稳定、推理画风是否靠近目标

第二轮：

- 如果第一轮方向正确，再跑 `steps1000-2000`
- 固定 prompt 集进行图像和视频对比

第三轮：

- 只改一个变量做消融
- 例如只比较 `rank16 vs rank32`
- 或只比较 `768 vs 512`

## 5. 常用命令

只跑预处理 + 训练：

```bash
python scripts/run_cloud_experiment.py \
  --config configs/cloud_4090_ghibli_hq.json \
  --skip-infer \
  --skip-compare \
  --skip-video
```

先看脚本计划但不真正执行：

```bash
python scripts/run_cloud_experiment.py \
  --config configs/cloud_4090_ghibli_hq.json \
  --dry-run
```

## 6. 进入云端完整实验阶段的标志

满足下面几点，就可以认为项目已经从“本地验证”升级成“云端完整实验”：

- 使用了新版本高质量数据集
- 拿到了新的 LoRA 权重
- 输出目录按 run 自动归档
- 图像和视频结果来自同一轮可追踪实验
- 有评测 JSON 和可视化结果可直接写入论文
