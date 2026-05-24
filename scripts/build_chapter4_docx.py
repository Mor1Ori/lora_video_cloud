from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt


ROOT = Path(__file__).resolve().parents[1]
THESIS_DIR = ROOT / "Thesis"
OUTPUT_PATH = THESIS_DIR / "chapter4_experiments_results.docx"


def load_json(relative_path: str) -> dict:
    return json.loads((ROOT / relative_path).read_text())


def ensure_rfonts(run, ascii_font: str = "Times New Roman", east_asia_font: str = "宋体") -> None:
    r = run._element
    r_pr = r.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:ascii"), ascii_font)
    r_fonts.set(qn("w:hAnsi"), ascii_font)
    r_fonts.set(qn("w:eastAsia"), east_asia_font)


def set_run_style(run, font: str, size_pt: float, bold: bool = False) -> None:
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    run.bold = bold
    ensure_rfonts(run, "Times New Roman", font)


def configure_document(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(25.4)
    section.bottom_margin = Mm(25.4)
    section.left_margin = Mm(25.4)
    section.right_margin = Mm(25.4)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")


def add_heading(doc: Document, text: str, level: int) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    if level == 1:
        set_run_style(run, "黑体", 18, bold=True)
    elif level == 2:
        set_run_style(run, "黑体", 14, bold=True)
    else:
        set_run_style(run, "黑体", 12, bold=True)


def add_body(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0.74)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    run = p.add_run(text)
    set_run_style(run, "宋体", 12, bold=False)


def add_caption(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_style(run, "宋体", 10.5, bold=True)


def style_table(table) -> None:
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row_idx, row in enumerate(table.rows):
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in paragraph.runs:
                    set_run_style(run, "宋体", 10.5, bold=(row_idx == 0))
                if not paragraph.runs:
                    run = paragraph.add_run("")
                    set_run_style(run, "宋体", 10.5, bold=(row_idx == 0))


def add_table(doc: Document, rows: list[list[str]]) -> None:
    table = doc.add_table(rows=len(rows), cols=len(rows[0]))
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            table.cell(i, j).text = value
    style_table(table)


def add_image(doc: Document, relative_path: str, caption: str, width_cm: float = 15.0) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(ROOT / relative_path), width=Cm(width_cm))
    add_caption(doc, caption)


def collect_data() -> dict:
    image_stats = load_json("data/processed/ghibli_hq_v1_768/stats.json")
    video_stats = load_json("data/video_processed/stats.json")

    sd15_first = load_json("artifacts/runs/ghibli_hq_firstcheck/lora/train_state.json")
    cap_s300 = load_json("artifacts/runs/ghibli_hq_captionboost_s300/lora/train_state.json")
    cap_long = load_json("artifacts/runs/ghibli_hq_captionboost_longrun/lora/train_state.json")
    story_s300 = load_json("artifacts/runs/storybook_redmond_s300/lora/train_state.json")
    story_long = load_json("artifacts/runs/storybook_redmond_longrun/lora/train_state.json")
    counter_s300 = load_json("artifacts/runs/counterfeit_v3_firstcheck/lora/train_state.json")
    counter_long = load_json("artifacts/runs/counterfeit_v3_longrun/lora/train_state.json")

    comp_sd15 = load_json("artifacts/runs/ghibli_hq_firstcheck/compare/plots/comparison_summary.json")
    comp_cap_s300 = load_json("artifacts/runs/ghibli_hq_captionboost_s300/compare/plots/comparison_summary.json")
    comp_cap_long = load_json("artifacts/runs/ghibli_hq_captionboost_longrun/compare/plots/comparison_summary.json")
    comp_story = load_json("artifacts/runs/storybook_redmond_longrun/compare/plots/comparison_summary.json")
    comp_counter = load_json("artifacts/runs/counterfeit_v3_longrun/compare/plots/comparison_summary.json")

    video_batch_base = load_json("artifacts/video_eval/consistency_baseline_batch.json")
    video_batch_lora = load_json("artifacts/video_eval/consistency_lora_batch.json")
    video_cloud_base = load_json("artifacts/video_eval/consistency_baseline_cloud2.json")
    video_cloud_lora = load_json("artifacts/video_eval/consistency_lora_cloud2.json")
    video_split = load_json("artifacts/video_eval/split_check.json")

    cfg_sd15 = load_json("configs/cloud_4090_ghibli_hq.json")
    cfg_story = load_json("configs/cloud_4090_storybook_redmond.json")
    cfg_counter = load_json("configs/cloud_4090_counterfeit_v3.json")

    return {
        "image_stats": image_stats,
        "video_stats": video_stats,
        "sd15_first": sd15_first,
        "cap_s300": cap_s300,
        "cap_long": cap_long,
        "story_s300": story_s300,
        "story_long": story_long,
        "counter_s300": counter_s300,
        "counter_long": counter_long,
        "comp_sd15": comp_sd15,
        "comp_cap_s300": comp_cap_s300,
        "comp_cap_long": comp_cap_long,
        "comp_story": comp_story,
        "comp_counter": comp_counter,
        "video_batch_base": video_batch_base,
        "video_batch_lora": video_batch_lora,
        "video_cloud_base": video_cloud_base,
        "video_cloud_lora": video_cloud_lora,
        "video_split": video_split,
        "cfg_sd15": cfg_sd15,
        "cfg_story": cfg_story,
        "cfg_counter": cfg_counter,
    }


def f4(value: float) -> str:
    return f"{value:.4f}"


def build_document() -> tuple[Document, int]:
    data = collect_data()
    doc = Document()
    configure_document(doc)

    image_stats = data["image_stats"]
    video_stats = data["video_stats"]
    sd15_first = data["sd15_first"]
    cap_s300 = data["cap_s300"]
    cap_long = data["cap_long"]
    story_long = data["story_long"]
    counter_long = data["counter_long"]
    comp_sd15 = data["comp_sd15"]["summary_delta"]
    comp_cap_s300 = data["comp_cap_s300"]["summary_delta"]
    comp_cap_long = data["comp_cap_long"]["summary_delta"]
    comp_story = data["comp_story"]["summary_delta"]
    comp_counter = data["comp_counter"]["summary_delta"]
    video_batch_base = data["video_batch_base"]["summary"]
    video_batch_lora = data["video_batch_lora"]["summary"]
    video_cloud_base = data["video_cloud_base"]["summary"]
    video_cloud_lora = data["video_cloud_lora"]["summary"]
    video_split = data["video_split"]
    cfg_sd15 = data["cfg_sd15"]
    cfg_story = data["cfg_story"]
    cfg_counter = data["cfg_counter"]

    mapd_sd15 = comp_sd15["mean_abs_pixel_diff"]
    mapd_cap_s300 = comp_cap_s300["mean_abs_pixel_diff"]
    mapd_cap_long = comp_cap_long["mean_abs_pixel_diff"]
    mapd_story = comp_story["mean_abs_pixel_diff"]
    mapd_counter = comp_counter["mean_abs_pixel_diff"]

    cap_long_gain = (mapd_cap_long - mapd_sd15) / mapd_sd15 * 100
    story_gain = (mapd_story - mapd_sd15) / mapd_sd15 * 100
    counter_gain = (mapd_counter - mapd_sd15) / mapd_sd15 * 100

    mad_batch_drop = (video_batch_base["mean_abs_diff_mean"] - video_batch_lora["mean_abs_diff_mean"]) / video_batch_base["mean_abs_diff_mean"] * 100
    med_batch_drop = (video_batch_base["mean_edge_diff_mean"] - video_batch_lora["mean_edge_diff_mean"]) / video_batch_base["mean_edge_diff_mean"] * 100
    ls_batch_rise = (video_batch_lora["luminance_std_mean"] - video_batch_base["luminance_std_mean"]) / video_batch_base["luminance_std_mean"] * 100

    mad_cloud_drop = (video_cloud_base["mean_abs_diff_mean"] - video_cloud_lora["mean_abs_diff_mean"]) / video_cloud_base["mean_abs_diff_mean"] * 100
    med_cloud_drop = (video_cloud_base["mean_edge_diff_mean"] - video_cloud_lora["mean_edge_diff_mean"]) / video_cloud_base["mean_edge_diff_mean"] * 100
    ls_cloud_rise = (video_cloud_lora["luminance_std_mean"] - video_cloud_base["luminance_std_mean"]) / video_cloud_base["luminance_std_mean"] * 100

    text_counter = 0

    def body(text: str) -> None:
        nonlocal text_counter
        text_counter += len(text.replace(" ", "").replace("\n", ""))
        add_body(doc, text)

    add_heading(doc, "4 实验与结果分析", 1)

    add_heading(doc, "4.1 实验设置", 2)

    add_heading(doc, "4.1.1 实验目标与验证思路", 3)
    body(
        "本章围绕特定动画风格视频生成任务，重点回答四个问题：其一，经过云端迁移后的数据整理与训练流程是否稳定可靠；其二，基于 LoRA 的参数高效微调能否在有限样本条件下学习到较为明确的风格特征；其三，不同底模先验是否会显著影响风格迁移的方向与强度；其四，图像阶段获得的风格能力能否在短视频原型中延续，并在一定程度上改善跨帧一致性。围绕上述目标，实验设计采用“短训验证—长训加强—底模替换—视频原型扩展”的渐进路线，既保证每一阶段都有明确结论，又能使后续实验建立在前一阶段可复现的结果之上。"
    )
    body(
        "图像阶段首先以 Stable Diffusion 1.5 为基础模型完成 300 步短训实验，用于验证 768 分辨率训练、LoRA 注入和批量推理链路是否能够在 RTX 4090 云端环境中稳定运行。随后，在保持主体流程不变的条件下，对 caption 的组织方式和训练步数进行扩展，观察风格强化策略是否能够带来更加明显的手绘动画表现。考虑到风格生成任务不仅受训练数据影响，还明显受到底模视觉先验的制约，本文进一步引入更偏故事书插画风格的 StorybookRedmond 以及具有较强二次元先验的 Counterfeit-V3.0 作为替代底模，以此考察不同底模对目标风格适配效果、结构保真度和生成可控性的影响。"
    )
    body(
        "在实验方法上，所有图像对比均尽量控制提示词、随机种子、采样步数和输出分辨率一致，并通过统一脚本完成 baseline 与 LoRA 结果的并行生成。这样做的目的，是尽量将观察到的差异归因于 LoRA 权重与底模组合本身，而不是推理噪声或人工挑选样例带来的偶然偏差。视频阶段则延续“先图像、后视频”的思路，不直接训练大规模视频扩散模型，而是在图像风格 LoRA 的基础上构建递推式短视频生成原型，通过无参考时序一致性指标评估相邻帧变化是否更平滑、边缘结构是否更稳定，以及亮度闪烁是否得到抑制。"
    )

    add_heading(doc, "4.1.2 数据集与预处理结果", 3)
    body(
        f"图像风格学习阶段采用整理后的动画风格图像数据集作为训练基础。经过扫描与预处理后，共得到 {image_stats['scanned']} 张样本，其中有效样本 {image_stats['valid']} 张，无损坏或无法读取样本；按照 9:1 的比例划分后，训练集为 {image_stats['train']} 张，验证集为 {image_stats['val']} 张。所有样本均配有同名文本描述文件，因此 caption 覆盖率达到 100%，这为后续的文本条件训练提供了较为一致的输入基础。由于本课题并不追求大规模通用模型训练，而是强调特定风格的定向学习，因此数据集规模被控制在中等水平，使单轮实验能够在本科毕业设计时限内完整闭环。"
    )
    body(
        "在预处理过程中，全部图像统一转换为 RGB 格式，并执行中心裁剪、比例规整和尺寸缩放，以消除原始采集源中普遍存在的宽高差异和边缘留白问题。实验分辨率统一设置为 768×768，这一设置兼顾了画面细节、显存占用与训练效率：相较于早期在本地低性能显卡上进行的小样本低分辨率验证，当前分辨率更有利于学习手绘背景中的轮廓层次、建筑细节、色块过渡和天空地平线等视觉元素，也更能体现云端算力升级后的实验价值。"
    )
    body(
        f"视频阶段的数据主要服务于流程验证与一致性分析，而非大规模视频底模训练。当前共整理出 {video_stats['scanned_clips']} 个片段样本，全部可用，其中训练片段 {video_stats['train_clips']} 个、验证片段 {video_stats['val_clips']} 个，累计导出帧数 {video_stats['frames_exported']} 帧。进一步的交叉检查表明，训练集与验证集片段之间不存在编号重叠，数据泄漏计数为 {video_split['overlap_count']}，可认为划分过程满足基本的独立性要求。另一方面，图像推理阶段还预先定义了 10 条场景提示词，覆盖港口、街道、铁路、桥梁、卧室、山村、森林小径和河边集市等典型动画场景，为统一的横向比较提供了稳定测试集合。"
    )
    add_caption(doc, "表4-1 数据集预处理与划分结果")
    add_table(
        doc,
        [
            ["数据类型", "扫描数量", "有效数量", "训练集", "验证集", "caption 数量", "缺失 caption", "说明"],
            ["图像风格数据集", str(image_stats["scanned"]), str(image_stats["valid"]), str(image_stats["train"]), str(image_stats["val"]), str(image_stats["captions_found"]), str(image_stats["captions_missing"]), "统一处理为 768×768"],
            ["视频片段数据集", str(video_stats["scanned_clips"]), str(video_stats["valid_clips"]), str(video_stats["train_clips"]), str(video_stats["val_clips"]), str(video_stats["captions_found"]), str(video_stats["captions_missing"]), "累计导出 100 帧，无数据泄漏"],
        ],
    )
    body(
        "从数据组织效果看，当前实验数据已经能够支撑图像风格学习、底模对比和短视频原型验证三类任务。尤其是图像数据集在风格一致性方面优于此前本地小样本试验所使用的临时素材，使得本章中的多组训练结果具备更高的参考价值。与此同时，视频数据规模仍然偏小，因此其结果更适合被定位为原型验证，而不是对完整视频生成系统性能的最终定论。"
    )

    add_heading(doc, "4.1.3 实验环境与参数配置", 3)
    body(
        "实验在 AutoDL 云算力平台上完成，训练环境采用基于 Conda 管理的独立虚拟环境，以避免不同模型依赖冲突对实验结果造成干扰。相较于前期在本地消费级低性能显卡上开展的小样本验证，当前云端环境的主要优势在于显存更充足、训练吞吐更稳定，能够在保持 768 分辨率的同时执行更长步数训练、多轮底模替换和批量推理对比。整个实验过程均在 Linux 系统下运行，训练框架以 PyTorch、Diffusers、Transformers、Accelerate 和 PEFT 为核心，形成相对稳定的扩散模型微调工作流。"
    )
    add_caption(doc, "表4-2 实验硬件与软件环境")
    add_table(
        doc,
        [
            ["项目", "配置", "说明"],
            ["云平台", "AutoDL 云算力平台", "用于图像训练、推理与视频原型实验"],
            ["GPU", "NVIDIA RTX 4090", "承担 768 分辨率 LoRA 训练与批量推理"],
            ["操作系统", "Linux 5.15.0-78-generic", "实验脚本运行环境"],
            ["Python", "3.10.8", "核心运行时"],
            ["PyTorch", "2.11.0+cu130", "深度学习训练框架"],
            ["Diffusers", "0.27.2", "扩散模型加载与推理框架"],
            ["Transformers", "4.39.3", "文本编码与模型组件支持"],
            ["Accelerate", "0.28.0", "训练加速与混合精度支持"],
            ["PEFT", "0.10.0", "LoRA 参数高效微调支持"],
        ],
    )
    body(
        f"训练参数的主体设置在多轮实验中保持大致一致：图像分辨率固定为 {cfg_sd15['train']['resolution']}，训练批量大小为 {cfg_sd15['train']['train_batch_size']}，梯度累积步数为 {cfg_sd15['train']['gradient_accumulation_steps']}，学习率统一为 {cfg_sd15['train']['learning_rate']:.0e}，LoRA 秩设为 {cfg_sd15['train']['rank']}，并启用 fp16 混合精度与 TF32 加速。由于目标在于对比不同底模和训练策略对风格学习的影响，而非追求某一模型的极限拟合，因此参数设计强调公平与可重复：Stable Diffusion 1.5 主线实验允许更长训练步数，StorybookRedmond 和 Counterfeit-V3.0 则采用相同的 1200 步设置，以便观察不同底模先验在相近训练强度下的表现差异。"
    )
    add_caption(doc, "表4-3 主要训练方案配置")
    add_table(
        doc,
        [
            ["实验名称", "底模", "最大训练步数", "分辨率", "LoRA 秩", "学习率", "caption dropout"],
            ["SD1.5 短训", "runwayml/stable-diffusion-v1-5", "300", "768", "16", "1e-4", "0.05"],
            ["caption 强化短训", "runwayml/stable-diffusion-v1-5", "300", "768", "16", "1e-4", "0.05"],
            ["caption 强化长训", "runwayml/stable-diffusion-v1-5", "2000", "768", "16", "1e-4", "0.05"],
            ["StorybookRedmond 长训", "Yntec/StorybookRedmond", "1200", "768", "16", "1e-4", "0.00"],
            ["Counterfeit-V3.0 长训", "danbrown/Counterfeit-v3-0", "1200", "768", "16", "1e-4", "0.00"],
        ],
    )
    body(
        "推理阶段同样遵循控制变量原则。单图与批量对比均固定随机种子和场景提示词，仅在是否加载 LoRA、使用何种底模以及采样参数细节上进行调整。总体上，Stable Diffusion 1.5 主线实验的推理步数略高于替代底模，以保证其在较中性的底模先验下仍能获得充分去噪时间；StorybookRedmond 和 Counterfeit-V3.0 则适当降低采样步数与 guidance scale，以减少过强引导造成的图像硬化与局部失真。视频原型实验在此基础上进一步引入固定帧数、强度参数和帧率设置，使不同组视频的一致性指标具备可横向比较的意义。"
    )

    add_heading(doc, "4.1.4 评价指标与结果呈现方式", 3)
    body(
        "为了避免仅凭主观印象判断风格学习效果，本文将训练过程指标、图像对比指标和视频一致性指标结合起来进行综合分析。训练阶段记录 global step 与 best loss，用于反映 LoRA 适配器在去噪目标上的收敛情况；但需要指出，扩散模型训练损失只反映噪声预测误差，并不能直接等价于“更接近吉卜力风格”或“视觉效果更好”。因此，本章在解释 loss 变化时始终将其与后续的图像结果、差异图和定量对比表结合，避免以单一训练曲线替代最终质量判断。"
    )
    body(
        "图像阶段的核心定量指标包括像素平均绝对差、亮度变化、对比度变化、饱和度变化和边缘强度变化。像素平均绝对差用于衡量加载 LoRA 后图像整体发生了多大程度的变化，其数值越大，通常说明 LoRA 对底模输出的干预越强；但这一指标只能说明“变化幅度”，并不能自动说明这种变化一定朝着目标风格优化。亮度、对比度和饱和度等指标则有助于进一步分析风格偏移的方向，例如更柔和的手绘动画风格往往伴随色彩压缩和局部边缘处理的变化，而边缘强度变化可以辅助判断画面轮廓是否趋向平滑。"
    )
    body(
        "视频阶段使用无参考的一致性指标来衡量跨帧稳定性。MAD 描述相邻帧像素差异的平均水平，数值越低通常表示帧间过渡更平滑；MED 描述相邻帧边缘结构差异，数值越低通常表示结构变化更稳定；LS 描述全局亮度均值的标准差，数值越低通常表示亮度闪烁更弱。由于本课题的视频部分仍处于原型验证阶段，尚未引入 FVD 等更复杂的时空评测指标，因此 MAD、MED 与 LS 的作用更多是提供趋势性证据，用以判断图像阶段训练得到的风格 LoRA 是否对短视频连续性具有正向帮助。"
    )

    add_heading(doc, "4.2 图像风格学习实验结果分析", 2)

    add_heading(doc, "4.2.1 基于 Stable Diffusion 1.5 的短训验证结果", 3)
    body(
        f"首先考察基于 Stable Diffusion 1.5 的 300 步短训结果。该实验的 best loss 为 {sd15_first['best_loss']:.6f}，像素平均绝对差为 {mapd_sd15:.6f}。从数值上看，LoRA 已经能够对底模输出产生可观察的风格干预，但干预程度仍保持在相对温和的范围内。这种结果符合短训实验的预期定位：其核心目标不是追求最强烈的风格迁移，而是确认在新的云端算力平台上，数据预处理、LoRA 注入、训练、推理和对比可视化是否构成稳定闭环。"
    )
    body(
        f"从汇总指标看，该轮实验的亮度变化为 {comp_sd15['brightness']:.4f}，对比度变化为 {comp_sd15['contrast']:.4f}，饱和度变化为 {comp_sd15['saturation']:.4f}，边缘强度变化为 {comp_sd15['edge_strength']:.4f}。这些指标共同表明，LoRA 并未简单地把图像推向极端高饱和或极端高对比方向，而是在颜色分布、线条强度和局部结构上进行较为克制的重塑。从工程角度看，这种“变化有限但方向明确”的状态说明训练链路是有效的，同时也提示仅靠 300 步训练尚不足以充分放大目标风格特征。"
    )
    add_image(
        doc,
        "artifacts/runs/ghibli_hq_firstcheck/compare/plots/triptychs/prompt_00_triptych.png",
        "图4-1 基于 Stable Diffusion 1.5 短训结果的基线与 LoRA 对比样例",
    )
    body(
        "从典型样例可以看到，加载 LoRA 后的图像在构图、建筑分布和前景元素上与 baseline 存在明显差异，说明模型已经不再只是微调局部色彩，而是开始对场景组织方式产生影响。与此同时，图像整体仍保持了较高的可读性和场景完整性，没有出现大范围语义崩坏。这意味着短训 LoRA 在本任务中具备较好的“冒烟验证”价值：它能够迅速证明风格学习是可行的，并为后续更长训练和更换底模提供可靠起点。"
    )
    add_image(
        doc,
        "artifacts/runs/ghibli_hq_firstcheck/compare/plots/metric_deltas.png",
        "图4-2 Stable Diffusion 1.5 短训实验在 10 条提示词上的差异指标分布",
    )
    body(
        "进一步观察 10 条提示词的差异分布，可以发现不同场景对风格 LoRA 的敏感度并不一致。例如，包含复杂建筑群、前景栏杆或交通元素的提示词往往产生更大的像素差异，这说明风格学习并不是均匀作用于整张图像，而会优先改变更能承载手绘笔触与空间层次的区域。对于论文写作而言，这一结果具有两个意义：一方面，它证明 LoRA 已经具备一定的场景适应能力；另一方面，它也提示后续实验不能只看单一样例，而应结合多场景统计结果来判断风格学习是否稳定。"
    )

    add_heading(doc, "4.2.2 caption 组织增强实验分析", 3)
    body(
        "在完成基础短训验证后，本文尝试通过轻量化的 caption 风格增强策略进一步放大目标风格信号。其出发点是，若文本描述能够在内容信息之外加入更统一的风格表述，模型可能会更快学习到手绘动画的色调、背景表现和镜头氛围。然而实验结果表明，这一策略并未稳定带来正向收益。300 步 caption 强化短训的像素平均绝对差为 "
        f"{mapd_cap_s300:.6f}，略低于基础短训的 {mapd_sd15:.6f}，说明在短步数条件下，额外的 caption 风格表述并没有显著增强风格注入强度，反而可能在一定程度上削弱了底模对场景语义的自由组织。"
    )
    body(
        f"当训练步数增加到 2000 步后，caption 强化长训的 best loss 下降到 {cap_long['best_loss']:.6f}，像素平均绝对差上升到 {mapd_cap_long:.6f}，相较于基础短训提高了 {cap_long_gain:.2f}%。如果只看训练损失和整体变化幅度，这一结果似乎意味着模型学到了更强的风格偏移能力；但结合实际样例与单提示词统计可以发现，变化增强并不等价于质量提升。部分场景在长训后出现了更明显的构图重排、主体位置漂移和局部细节失衡，尤其是包含轨道、车体、远景透视线或复杂建筑排列的提示词，更容易出现与原始语义布局不完全一致的情况。"
    )
    body(
        f"这一现象说明，过度依赖统一化 caption 风格描述可能使模型在训练中更倾向于追逐“风格标签”的表面特征，而弱化对具体场景语义的细致响应。对于扩散模型而言，caption 本质上是条件约束的一部分，若文本中过多重复统一风格短语，而样本规模又有限，模型容易将这些高频词与某些固定色块、构图模板或光照模式绑定，最终在推理阶段表现为风格更强但可控性下降。换言之，caption 强化实验提供了一条重要的负面经验：在样本规模不大的前提下，训练目标应优先保证内容-风格之间的平衡，而不是单纯追求风格词堆叠。"
    )
    body(
        "因此，caption 组织增强实验虽然在数值上带来了更大的风格差异，但从论文所关注的“接近目标风格且保持场景可读性”的综合目标出发，它并未成为最优方案。该实验的意义主要在于验证了一点：针对特定风格的 LoRA 训练，文本描述质量固然重要，但统一强化并非越强越好，过度一致的文本模板有可能压缩样本本身的内容多样性，进而导致生成结果趋向模板化。"
    )

    add_heading(doc, "4.2.3 不同底模长训结果比较", 3)
    body(
        "在确认主线流程可用之后，本文进一步将同一数据集接入不同底模，考察底模先验对目标风格学习的影响。比较对象包括 Stable Diffusion 1.5 主线结果、StorybookRedmond 长训结果和 Counterfeit-V3.0 长训结果。三者的 best loss 分别为 "
        f"{sd15_first['best_loss']:.6f}（短训基线）、{story_long['best_loss']:.6f} 和 {counter_long['best_loss']:.6f}。如果从 loss 角度看，Counterfeit-V3.0 的收敛值最低，似乎更容易被数据集驱动；但结合图像对比指标可以看到，底模之间的差异远不止“是否更容易收敛”这么简单。"
    )
    add_caption(doc, "表4-4 各组图像训练结果统计")
    add_table(
        doc,
        [
            ["实验名称", "global step", "best loss", "像素平均绝对差", "亮度变化", "对比度变化", "饱和度变化", "边缘强度变化"],
            ["SD1.5 短训", str(sd15_first["global_step"]), f"{sd15_first['best_loss']:.6f}", f"{mapd_sd15:.6f}", f"{comp_sd15['brightness']:.4f}", f"{comp_sd15['contrast']:.4f}", f"{comp_sd15['saturation']:.4f}", f"{comp_sd15['edge_strength']:.4f}"],
            ["caption 强化长训", str(cap_long["global_step"]), f"{cap_long['best_loss']:.6f}", f"{mapd_cap_long:.6f}", f"{comp_cap_long['brightness']:.4f}", f"{comp_cap_long['contrast']:.4f}", f"{comp_cap_long['saturation']:.4f}", f"{comp_cap_long['edge_strength']:.4f}"],
            ["StorybookRedmond 长训", str(story_long["global_step"]), f"{story_long['best_loss']:.6f}", f"{mapd_story:.6f}", f"{comp_story['brightness']:.4f}", f"{comp_story['contrast']:.4f}", f"{comp_story['saturation']:.4f}", f"{comp_story['edge_strength']:.4f}"],
            ["Counterfeit-V3.0 长训", str(counter_long["global_step"]), f"{counter_long['best_loss']:.6f}", f"{mapd_counter:.6f}", f"{comp_counter['brightness']:.4f}", f"{comp_counter['contrast']:.4f}", f"{comp_counter['saturation']:.4f}", f"{comp_counter['edge_strength']:.4f}"],
        ],
    )
    body(
        f"从整体变化幅度看，StorybookRedmond 长训的像素平均绝对差达到 {mapd_story:.6f}，相较于 Stable Diffusion 1.5 短训提高了 {story_gain:.2f}%；Counterfeit-V3.0 长训则达到 {mapd_counter:.6f}，提升幅度达到 {counter_gain:.2f}%。这说明具有更强动画插画或二次元先验的底模，的确更容易在少量 LoRA 微调之后形成明显的风格偏移。对于追求“风格变化强度”的实验目标而言，这样的底模更有优势，因为它们本身就处于更接近目标分布的视觉空间中，LoRA 只需在原有先验上进行定向修正即可。"
    )
    add_image(
        doc,
        "artifacts/runs/storybook_redmond_longrun/compare/plots/triptychs/prompt_00_triptych.png",
        "图4-3 StorybookRedmond 长训结果的基线与 LoRA 对比样例",
    )
    body(
        "但从具体样例可以进一步看到，底模先验的增强也会带来新的问题。StorybookRedmond 在若干场景中能够更快形成柔和、插画感较强的色面组织，使画面更接近童话绘本或动画海报的视觉风格；然而它也更容易重写原始构图关系，例如在海港、街巷等需要明显透视关系的场景中，局部建筑朝向、远景层次和水面空间感有时会被简化为更平面化的组织方式。也就是说，StorybookRedmond 的风格表达更积极，但在“维持提示词内容的几何可解释性”方面并不一定优于更中性的 Stable Diffusion 1.5。"
    )
    add_image(
        doc,
        "artifacts/runs/counterfeit_v3_longrun/compare/plots/triptychs/prompt_00_triptych.png",
        "图4-4 Counterfeit-V3.0 长训结果的基线与 LoRA 对比样例",
    )
    body(
        "Counterfeit-V3.0 的表现则更加鲜明。该底模在轮廓线、色块边界和二次元角色化视觉语言上具有更强先验，因此加载 LoRA 后的变化最为剧烈，部分样例呈现出明显的动漫化重绘倾向。其优点在于风格冲击力强、轮廓表达清晰，适合快速生成具有“动画感”的画面；缺点则在于目标风格会被更广义的二次元审美所稀释，导致结果更接近泛动漫插画，而不一定稳定落在“温润、背景绘画感较强”的吉卜力式区域。尤其在港口、河道和街区等场景中，Counterfeit-V3.0 更容易出现大尺度构图重排和结构关系改写，这在一定程度上削弱了提示词与图像之间的对应精度。"
    )
    body(
        "综合来看，不同底模之间不存在绝对单一的“最优解”，而是体现出明显的目标差异。若实验关注的是风格偏移强度，StorybookRedmond 与 Counterfeit-V3.0 的长训结果显然比 Stable Diffusion 1.5 更激进；若实验关注的是风格注入与场景保真之间的平衡，则 Stable Diffusion 1.5 虽然变化幅度较小，却保留了更高的可控性和更稳定的场景语义响应。对于本课题而言，这种比较结果是有价值的，因为论文所要论证的并不是“某一底模一定最好”，而是说明底模先验会直接改变 LoRA 风格学习的上限、方向和可控边界。"
    )

    add_heading(doc, "4.2.4 图像阶段结果归纳", 3)
    body(
        "将以上实验放在同一框架下可以得到较为清晰的结论。首先，基于 810 张风格图像、768 分辨率和 LoRA 参数高效微调的训练路线是可行的，云端迁移后图像实验已经从“能否跑通”进入“如何平衡风格强度与内容保真”的阶段。其次，训练损失的下降和像素差异的增大虽然能够说明模型对数据集的适配程度在上升，但这并不自动代表结果更接近目标风格，仍需要结合场景可读性和主观观感综合判断。再次，caption 统一强化和更换强先验底模都可以放大风格迁移强度，但前者容易造成模板化，后者容易引入底模固有审美偏差，因此都需要在可控性和目标风格纯度之间做权衡。"
    )
    body(
        "从当前实验结论看，若以论文展示的完整性与可解释性为优先，Stable Diffusion 1.5 主线实验最适合作为图像阶段的基准方案；若需要展示“更强风格偏移”的可行性，则 StorybookRedmond 和 Counterfeit-V3.0 可以作为扩展对比方案，用以说明底模选择对实验结果的决定性作用。这样安排不仅能够使第四章的结果分析更加完整，也能使结论部分对后续优化方向给出更具针对性的讨论。"
    )

    add_heading(doc, "4.3 视频原型实验与时序一致性分析", 2)

    add_heading(doc, "4.3.1 视频原型实验方案", 3)
    body(
        "考虑到专门视频扩散模型训练的成本远高于图像 LoRA 微调，本文在视频阶段采用递推式短视频生成原型进行验证。具体做法是先依据文本提示词生成首帧，再将上一帧作为下一帧的输入，通过固定 strength、采样步数和随机种子递推得到一段短视频片段。该方案不需要额外训练庞大的视频主干网络，能够在已有图像风格 LoRA 的基础上，直接观察手绘动画风格是否能够延续到连续帧中，因此非常适合作为本科阶段的原型验证路线。"
    )
    body(
        "实验中首先选取 10 条具有代表性的场景提示词用于统一的图像对比，其中 5 条提示词被进一步用于 12 帧短视频的批量生成评估；在此基础上，又额外抽取 2 条提示词进行云端复核，以验证结果趋势是否具有稳定性。视频生成的主要参数包括固定帧数、固定种子基数、固定 guidance scale 和固定强度系数，保证 baseline 视频与加载 LoRA 后的视频具有一一对应关系。这样，指标的变化就可以更明确地反映 LoRA 对跨帧连续性的影响，而不是采样配置变化造成的噪声。"
    )
    body(
        f"从数据组织角度看，视频预处理阶段共整理出 {video_stats['valid_clips']} 个可用片段并导出 {video_stats['frames_exported']} 帧样本，这为后续设计训练-验证片段划分、检查数据泄漏以及实现基本一致性度量提供了基础。尽管现阶段的视频样本规模较小，不足以支撑完整的时空生成模型训练，但它已经足以作为“图像风格能力向连续帧迁移”的证据来源。换言之，本节实验更强调证明思路可行，而不是宣称已经完成高质量视频生成系统的全面优化。"
    )

    add_heading(doc, "4.3.2 时序一致性定量结果", 3)
    add_caption(doc, "表4-5 短视频原型时序一致性指标对比")
    add_table(
        doc,
        [
            ["评估集合", "Baseline MAD", "LoRA MAD", "MAD 变化", "Baseline MED", "LoRA MED", "MED 变化", "Baseline LS", "LoRA LS", "LS 变化"],
            ["5 组批量实验", f"{video_batch_base['mean_abs_diff_mean']:.6f}", f"{video_batch_lora['mean_abs_diff_mean']:.6f}", f"-{mad_batch_drop:.2f}%", f"{video_batch_base['mean_edge_diff_mean']:.6f}", f"{video_batch_lora['mean_edge_diff_mean']:.6f}", f"-{med_batch_drop:.2f}%", f"{video_batch_base['luminance_std_mean']:.6f}", f"{video_batch_lora['luminance_std_mean']:.6f}", f"+{ls_batch_rise:.2f}%"],
            ["2 组云端复核", f"{video_cloud_base['mean_abs_diff_mean']:.6f}", f"{video_cloud_lora['mean_abs_diff_mean']:.6f}", f"-{mad_cloud_drop:.2f}%", f"{video_cloud_base['mean_edge_diff_mean']:.6f}", f"{video_cloud_lora['mean_edge_diff_mean']:.6f}", f"-{med_cloud_drop:.2f}%", f"{video_cloud_base['luminance_std_mean']:.6f}", f"{video_cloud_lora['luminance_std_mean']:.6f}", f"+{ls_cloud_rise:.2f}%"],
        ],
    )
    body(
        f"从 5 组批量实验结果看，加载 LoRA 后的视频在 MAD 指标上由 {video_batch_base['mean_abs_diff_mean']:.6f} 下降到 {video_batch_lora['mean_abs_diff_mean']:.6f}，降幅约为 {mad_batch_drop:.2f}%；MED 指标由 {video_batch_base['mean_edge_diff_mean']:.6f} 下降到 {video_batch_lora['mean_edge_diff_mean']:.6f}，降幅约为 {med_batch_drop:.2f}%。这说明在当前递推式视频生成方案下，图像阶段训练得到的风格 LoRA 确实能够在一定程度上降低相邻帧之间的整体变化与边缘结构突变，使画面过渡更平滑，结构抖动有所缓解。对原型验证而言，这是一个积极信号，因为它表明 LoRA 并不仅仅改变单帧视觉风格，还会影响跨帧扰动的分布方式。"
    )
    body(
        f"但在亮度稳定性方面，LS 指标从 {video_batch_base['luminance_std_mean']:.6f} 上升到 {video_batch_lora['luminance_std_mean']:.6f}，增幅约为 {ls_batch_rise:.2f}%。也就是说，LoRA 版本虽然在画面连续性和结构稳定性上略有改善，却没有同步抑制全局亮度闪烁，反而使亮度均值波动有所增加。结合生成机制可以推测，这是因为递推式 img2img 方案在每一帧都会重新执行带噪去噪过程，LoRA 对色彩与光照风格的强化会在帧间逐步积累，从而把原本较弱的亮度变化放大为可测量的全局波动。"
    )
    body(
        f"2 组云端复核实验进一步验证了这一趋势。复核结果中，LoRA 版本的 MAD 由 {video_cloud_base['mean_abs_diff_mean']:.6f} 降至 {video_cloud_lora['mean_abs_diff_mean']:.6f}，MED 由 {video_cloud_base['mean_edge_diff_mean']:.6f} 降至 {video_cloud_lora['mean_edge_diff_mean']:.6f}，对应降幅分别为 {mad_cloud_drop:.2f}% 和 {med_cloud_drop:.2f}%；与此同时，LS 仍从 {video_cloud_base['luminance_std_mean']:.6f} 上升到 {video_cloud_lora['luminance_std_mean']:.6f}。尽管复核样本数量较少，但与批量实验呈现出相同方向的变化，这说明“结构连续性改善而亮度稳定性不足”的结论具有一定稳定性，而不是个别样例造成的偶然现象。"
    )
    body(
        "从指标解释的角度看，这组结果也符合当前原型方案的技术特征。递推式生成的优势在于，它天然以上一帧为条件，因此能够较好保留颜色分区、主体轮廓和背景布局的局部延续性；但其不足在于，它缺乏真正的视频时序建模模块，无法显式学习全局运动轨迹、镜头规律和长期亮度约束。因此，只要连续帧中的局部扰动不断累积，就可能在颜色层面产生轻微漂移或整体曝光起伏。对于本科毕业设计的阶段性成果而言，这样的结果是合理的：图像风格能力已经开始向连续帧迁移，但距离成熟的视频扩散系统仍有明显差距。"
    )

    add_heading(doc, "4.3.3 视频结果的定性观察与局限", 3)
    body(
        "结合实际生成的短视频片段可以进一步观察到，LoRA 对连续帧的作用主要体现在前几帧较为明显，表现为画面整体色调、天空与建筑色块的组织方式更趋统一，局部笔触和边缘线条也更符合目标风格。但随着递推步数增加，误差会逐帧积累，某些片段会出现局部区域变形、纹理重复、结构轻微漂移甚至主体边界模糊等现象。尤其是在场景中存在水面反光、栏杆、轨道、电线杆或密集屋顶时，这类高频结构对递推生成更为敏感，容易被不断重绘而产生形态抖动。"
    )
    body(
        "这说明图像阶段训练得到的 LoRA 权重虽然能够提供风格方向上的约束，但并不能替代显式的时序建模。换句话说，LoRA 解决的是“每一帧更像目标风格”的问题，而视频生成还需要额外解决“每一帧之间如何保持运动与结构连续”的问题。当前实验已经证明，单帧风格能力向视频序列迁移是可行的，但要想进一步提升亮度稳定性、主体一致性和长序列可控性，仍需要引入专门面向视频的运动先验、光流约束或跨帧特征交互机制。"
    )
    body(
        "尽管如此，视频原型实验仍然具有明确研究价值。首先，它使论文中的技术路线形成了完整闭环，即从图像数据构建、LoRA 风格学习、图像推理对比，一直延伸到连续帧的原型验证；其次，它给出了定量证据，说明图像 LoRA 对短视频的结构平滑性存在一定正向影响；最后，它准确暴露出当前方案的瓶颈所在，为后续改进提供了清晰方向。因此，在论文表述中，将这部分结果定位为“短视频风格验证原型”是较为严谨且合适的。"
    )

    add_heading(doc, "4.4 实验讨论", 2)

    add_heading(doc, "4.4.1 风格学习有效性讨论", 3)
    body(
        "综合图像与视频实验，可以确认本课题所采用的“中等规模风格图像数据集 + Stable Diffusion 系列底模 + LoRA 参数高效微调 + 批量对比评估”的总体方案是有效的。数据预处理阶段保证了图像与文本描述的一一对应关系，降低了训练条件噪声；LoRA 训练阶段以较小参数量完成了风格迁移，证明该方法适合在有限时间和单卡云端环境中开展本科毕业设计；批量推理与可视化模块则为结果分析提供了系统化支撑，使实验不再停留于少量“挑图式展示”，而是具备了多场景、多指标的综合比较依据。"
    )
    body(
        "实验还表明，目标风格学习的关键并不只在于训练步数是否足够长，更在于数据、文本和底模先验三者之间是否匹配。当底模与目标风格距离较远时，即使训练过程稳定，LoRA 也可能只能形成有限的风格修正；当底模本身带有较强的动画先验时，模型又可能在风格方向上走得过远，把结果拉向更宽泛的二次元视觉分布。这一结论说明，在特定风格生成任务中，底模选择本身就是实验设计的重要变量，而不应被视为可忽略的背景条件。"
    )

    add_heading(doc, "4.4.2 指标与主观观感差异的原因分析", 3)
    body(
        "本章实验中一个较为典型的现象，是部分实验在训练损失下降或像素差异增大的同时，主观观感并未同步提升。造成这一现象的原因主要有三点。第一，扩散模型训练的优化目标是噪声预测误差，而不是直接优化“风格相似度”；因此 loss 的下降只能说明模型更适配当前训练数据的统计分布，无法直接断言生成结果一定更美观或更贴近目标风格。第二，像素平均绝对差等指标衡量的是变化幅度，而非变化质量，过大的变化既可能代表成功的风格注入，也可能意味着语义偏移、构图重写或局部失真。第三，风格任务本身具有较强审美属性，仍然需要结合图像样例进行人工判断。"
    )
    body(
        "以 caption 强化长训为例，其 loss 与差异幅度都优于基础短训，但实际效果并没有形成更稳健的目标风格，反而在部分提示词上出现了过度强化和模板化倾向。再以 Counterfeit-V3.0 为例，虽然它在数值上呈现出最强烈的风格偏移，但这种偏移并不完全等价于吉卜力式风格增强，因为模型同时引入了更强的泛动漫先验。由此可以得到一个更具普遍性的认识：在风格生成实验中，定量指标适合用于筛查趋势、定位问题和支撑比较，但最终判断仍应建立在“定量分析 + 可视化样例 + 任务目标一致性”三者结合的基础上。"
    )

    add_heading(doc, "4.4.3 当前方案的局限与后续优化方向", 3)
    body(
        "当前实验仍然存在几方面局限。其一，图像数据集规模虽然已经能够支撑 LoRA 风格学习，但样本覆盖面仍然有限，特别是在人物、复杂镜头和强运动场景上分布不足，这会限制模型对更丰富场景的泛化能力。其二，视频阶段尚未采用真正意义上的时空扩散模型或运动模块，因此跨帧一致性的提升幅度有限，亮度闪烁问题也未得到根本解决。其三，评价体系仍以无参考指标和人工观察为主，缺少更系统的图文一致性、感知质量和时序质量评价指标。"
    )
    body(
        "基于以上局限，后续优化可以从三个方向展开。首先，在数据层面继续扩充风格样本，并对 caption 做更细粒度的语义约束，而不是简单叠加统一风格词汇，以提高“内容保持 + 风格强化”的平衡性。其次，在模型层面引入更适合视频任务的结构，如 AnimateDiff 类运动模块、跨帧注意力机制或 ControlNet 条件约束，以降低长序列递推中出现的结构漂移和亮度抖动。再次，在评测层面增加 CLIP 相似度、感知距离以及更成熟的视频一致性指标，使结果分析更加全面，也更有利于后续论文答辩中的量化说明。"
    )
    body(
        "总体而言，当前课题已经完成了从图像风格学习到短视频原型验证的关键链路搭建，并在多轮实验中积累了可直接写入论文的数据与现象。虽然距离完整、高质量的视频生成系统仍有差距，但本章实验已经足以说明所提出的技术路线具备可行性，并为后续继续完善模型、数据和评测体系奠定了明确基础。"
    )

    add_heading(doc, "4.5 本章小结", 2)
    body(
        "本章围绕实验设置、图像风格学习结果、短视频原型实验和综合讨论，对系统进行了较为完整的实验性验证。结果表明：在 810 张风格图像和 768 分辨率设置下，基于 LoRA 的参数高效微调能够有效学习目标风格特征，并在多场景提示词上产生稳定可观测的风格偏移；不同底模对结果影响显著，其中 StorybookRedmond 与 Counterfeit-V3.0 可带来更强的风格迁移，但也更容易引入构图重写和底模先验偏差；递推式视频原型实验显示，加载 LoRA 后的短视频在帧间平滑性和结构稳定性上有一定改善，但亮度闪烁仍需进一步优化。上述结论既验证了本文技术路线的可行性，也为下一章的总结与展望提供了实验依据。"
    )

    return doc, text_counter


def main() -> None:
    doc, char_count = build_document()
    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUTPUT_PATH)
    print(f"saved: {OUTPUT_PATH}")
    print(f"body_char_count: {char_count}")


if __name__ == "__main__":
    main()
