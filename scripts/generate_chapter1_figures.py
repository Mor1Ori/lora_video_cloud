from __future__ import annotations

from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib import patches
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from docx.shared import Cm, Pt


ROOT = Path("/root/autodl-tmp/lora")
THESIS_DIR = ROOT / "Thesis"
FIG_DIR = THESIS_DIR / "figures"
DOCX_PATH = THESIS_DIR / "chapter1_intro.docx"


plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.unicode_minus"] = False


def ensure_dir() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)


def add_round_box(ax, xy, width, height, text, fc, ec="#355070", text_color="#1f2937", fs=11):
    box = patches.FancyBboxPatch(
        xy,
        width,
        height,
        boxstyle="round,pad=0.02,rounding_size=0.03",
        linewidth=1.8,
        edgecolor=ec,
        facecolor=fc,
    )
    ax.add_patch(box)
    ax.text(
        xy[0] + width / 2,
        xy[1] + height / 2,
        text,
        ha="center",
        va="center",
        fontsize=fs,
        color=text_color,
        wrap=True,
    )


def add_arrow(ax, start, end, color="#577590", lw=2.0, style="-|>"):
    ax.annotate(
        "",
        xy=end,
        xytext=start,
        arrowprops=dict(arrowstyle=style, color=color, lw=lw, shrinkA=4, shrinkB=4),
    )


def save_fig(fig, path: Path) -> None:
    fig.savefig(path, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def make_background_figure() -> Path:
    path = FIG_DIR / "fig1_1_background_significance.png"
    fig, ax = plt.subplots(figsize=(12.5, 5.2))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(0.05, 0.93, "AIGC-driven Motivation for Style-specific Video Generation", fontsize=17, weight="bold", color="#243b53")
    ax.text(0.05, 0.88, "Research background, pain points, and the role of LoRA", fontsize=11.5, color="#486581")

    add_round_box(ax, (0.05, 0.60), 0.18, 0.18, "AIGC\nrapid development", "#dceefb")
    add_round_box(ax, (0.29, 0.60), 0.18, 0.18, "Image generation\nbecomes mature", "#d9f0e6")
    add_round_box(ax, (0.53, 0.60), 0.18, 0.18, "Demand for stylized\nvideo generation", "#fdecc8")
    add_round_box(ax, (0.77, 0.60), 0.18, 0.18, "Applications:\nanimation, short video,\ngame assets", "#f7d6e0", fs=10.5)

    add_arrow(ax, (0.23, 0.69), (0.29, 0.69))
    add_arrow(ax, (0.47, 0.69), (0.53, 0.69))
    add_arrow(ax, (0.71, 0.69), (0.77, 0.69))

    add_round_box(ax, (0.18, 0.24), 0.24, 0.18, "Problem 1\nFull fine-tuning is costly\nfor memory and time", "#fde2e4", ec="#b56576")
    add_round_box(ax, (0.58, 0.24), 0.24, 0.18, "Problem 2\nTemporal consistency is hard\nto preserve in stylization", "#fde2e4", ec="#b56576")
    add_arrow(ax, (0.62, 0.60), (0.30, 0.42), color="#bc4749")
    add_arrow(ax, (0.62, 0.60), (0.70, 0.42), color="#bc4749")

    add_round_box(ax, (0.38, 0.04), 0.24, 0.14, "LoRA-based parameter-efficient adaptation", "#d8f3dc", ec="#40916c", fs=12)
    add_arrow(ax, (0.30, 0.24), (0.50, 0.18), color="#40916c")
    add_arrow(ax, (0.70, 0.24), (0.50, 0.18), color="#40916c")

    return path if save_fig(fig, path) is None else path


def make_status_timeline() -> Path:
    path = FIG_DIR / "fig1_2_research_timeline.png"
    fig, ax = plt.subplots(figsize=(12.8, 4.8))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(0.05, 0.91, "Development Path of Diffusion, LoRA, and Video Generation", fontsize=17, weight="bold", color="#243b53")
    ax.text(0.05, 0.85, "Representative milestones that shape the current research direction", fontsize=11.5, color="#486581")

    ax.plot([0.08, 0.92], [0.48, 0.48], color="#577590", lw=2.2)

    items = [
        (0.11, "2020", "DDPM", "#dceefb"),
        (0.24, "2021", "Latent Diffusion", "#d9f0e6"),
        (0.37, "2022", "Stable Diffusion\n+ LoRA", "#fdecc8"),
        (0.52, "2023", "AnimateDiff /\nVideoCrafter", "#f7d6e0"),
        (0.67, "2024", "Stable Video Diffusion\nand controllable video", "#e4d9ff"),
        (0.82, "2025-", "Style-specific video\nadaptation", "#d8f3dc"),
    ]

    for idx, (x, year, title, color) in enumerate(items):
        ax.add_patch(patches.Circle((x, 0.48), 0.014, facecolor="#355070", edgecolor="white", linewidth=1.2))
        box_y = 0.60 if idx % 2 == 0 else 0.16
        add_round_box(ax, (x - 0.07, box_y), 0.14, 0.15, f"{year}\n{title}", color, fs=10.2)
        add_arrow(ax, (x, 0.49), (x, box_y + (0.01 if box_y < 0.3 else 0.15)), color="#7a8799", lw=1.5, style="-")

    add_round_box(ax, (0.74, 0.74), 0.18, 0.10, "This thesis:\nLoRA-based stylized\nvideo generation", "#fff3bf", ec="#c77d00", fs=10.5)
    add_arrow(ax, (0.82, 0.74), (0.82, 0.63), color="#c77d00", lw=1.8)

    return path if save_fig(fig, path) is None else path


def make_route_figure() -> Path:
    path = FIG_DIR / "fig1_3_technical_route.png"
    fig, ax = plt.subplots(figsize=(12.8, 5.6))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, 1)
    ax.axis("off")

    ax.text(0.05, 0.93, "Research Content and Technical Route", fontsize=17, weight="bold", color="#243b53")
    ax.text(0.05, 0.87, "A compact view of the overall workflow described in Chapter 1", fontsize=11.5, color="#486581")

    add_round_box(ax, (0.05, 0.56), 0.16, 0.18, "Style data\ncollection", "#dceefb")
    add_round_box(ax, (0.25, 0.56), 0.16, 0.18, "Cleaning,\nresize, captioning", "#d9f0e6")
    add_round_box(ax, (0.45, 0.56), 0.16, 0.18, "LoRA fine-tuning\non diffusion model", "#fdecc8")
    add_round_box(ax, (0.65, 0.56), 0.16, 0.18, "Image inference\nand comparison", "#f7d6e0")
    add_round_box(ax, (0.84, 0.56), 0.11, 0.18, "Video\nprototype", "#e4d9ff")

    add_arrow(ax, (0.21, 0.65), (0.25, 0.65))
    add_arrow(ax, (0.41, 0.65), (0.45, 0.65))
    add_arrow(ax, (0.61, 0.65), (0.65, 0.65))
    add_arrow(ax, (0.81, 0.65), (0.84, 0.65))

    add_round_box(ax, (0.18, 0.18), 0.18, 0.16, "Key factors\nrank, steps,\nlearning rate", "#fff3bf", ec="#c77d00")
    add_round_box(ax, (0.42, 0.18), 0.18, 0.16, "Style fidelity\nsemantic match", "#fff3bf", ec="#c77d00")
    add_round_box(ax, (0.66, 0.18), 0.18, 0.16, "Temporal consistency\nand visual stability", "#fff3bf", ec="#c77d00")

    add_arrow(ax, (0.53, 0.56), (0.27, 0.34), color="#c77d00")
    add_arrow(ax, (0.73, 0.56), (0.51, 0.34), color="#c77d00")
    add_arrow(ax, (0.89, 0.56), (0.75, 0.34), color="#c77d00")

    add_round_box(ax, (0.38, 0.02), 0.24, 0.10, "Goal: efficient and controllable style-specific video generation", "#d8f3dc", ec="#40916c", fs=11.5)
    add_arrow(ax, (0.27, 0.18), (0.50, 0.12), color="#40916c")
    add_arrow(ax, (0.51, 0.18), (0.50, 0.12), color="#40916c")
    add_arrow(ax, (0.75, 0.18), (0.50, 0.12), color="#40916c")

    return path if save_fig(fig, path) is None else path


def insert_paragraph_after(paragraph: Paragraph) -> Paragraph:
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    return Paragraph(new_p, paragraph._parent)


def style_caption(paragraph: Paragraph, text: str) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run(text)
    font = run.font
    font.size = Pt(10.5)
    font.name = "宋体"


def style_image_paragraph(paragraph: Paragraph, image_path: Path, width_cm: float = 14.8) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    run.add_picture(str(image_path), width=Cm(width_cm))


def insert_figure_block(anchor: Paragraph, image_path: Path, caption: str) -> Paragraph:
    image_p = insert_paragraph_after(anchor)
    style_image_paragraph(image_p, image_path)
    caption_p = insert_paragraph_after(image_p)
    style_caption(caption_p, caption)
    gap_p = insert_paragraph_after(caption_p)
    gap_p.add_run("")
    return gap_p


def remove_existing_captions(doc: Document) -> None:
    targets = {
        "图1.1 特定风格视频生成研究背景与问题示意图",
        "图1.2 特定风格视频生成相关研究发展脉络",
        "图1.3 本文研究内容与技术路线示意图",
    }
    for para in list(doc.paragraphs):
        if para.text.strip() in targets:
            prev = para._p.getprevious()
            next_ = para._p.getnext()
            parent = para._p.getparent()
            if prev is not None and prev.tag.endswith("}p"):
                parent.remove(prev)
            parent.remove(para._p)
            if next_ is not None and next_.tag.endswith("}p"):
                txt = "".join(t.text or "" for t in next_.iter() if t.text)
                if not txt.strip():
                    parent.remove(next_)


def update_docx(fig1: Path, fig2: Path, fig3: Path) -> None:
    doc = Document(DOCX_PATH)
    remove_existing_captions(doc)
    paragraphs = list(doc.paragraphs)
    anchors = {}
    for para in paragraphs:
        text = para.text.strip()
        if text == "从理论层面看，本课题有助于分析 LoRA 在视频扩散模型中的作用机制，特别是其对空间注意力层和时间注意力层的不同影响，从而为参数高效微调方法在高维时空生成任务中的应用提供参考。从实践层面看，本课题致力于在较低算力条件下实现特定风格的视频生成流程，有望为独立动画创作、个性化内容生产和中小团队的智能视频制作提供可复用的技术方案，具有较强的现实意义。":
            anchors["fig1"] = para
        elif text == "综合已有研究可以看出，当前国内外视频生成技术的发展趋势主要体现在三个方面：一是由粗粒度统一微调转向对空间层和时间层进行差异化建模；二是由单一风格适配转向多 LoRA 融合与组合式生成，以兼顾画面质量、风格表达和主体特征；三是由单纯依赖提示词生成转向引入结构控制和多模态条件约束，从而提高生成结果的可控性与稳定性。总体而言，基于 LoRA 的特定风格视频生成仍处于快速发展阶段，相关研究仍有进一步深化空间。":
            anchors["fig2"] = para
        elif text == "最后，本文从定性与定量两个层面对实验结果进行评估与分析。定性分析重点考察生成结果的风格还原度、主体稳定性和视觉观感，定量分析则结合一致性指标、文本匹配能力以及对比实验结果，评价 LoRA 微调方案在生成效果和计算开销上的表现。在此基础上，进一步总结模型存在的不足，并提出后续可行的优化方向。":
            anchors["fig3"] = para

    if len(anchors) != 3:
        missing = {"fig1", "fig2", "fig3"} - set(anchors)
        raise RuntimeError(f"Failed to locate insertion anchors: {sorted(missing)}")

    insert_figure_block(anchors["fig1"], fig1, "图1.1 特定风格视频生成研究背景与问题示意图")
    insert_figure_block(anchors["fig2"], fig2, "图1.2 特定风格视频生成相关研究发展脉络")
    insert_figure_block(anchors["fig3"], fig3, "图1.3 本文研究内容与技术路线示意图")
    doc.save(DOCX_PATH)


def main() -> None:
    ensure_dir()
    fig1 = make_background_figure()
    fig2 = make_status_timeline()
    fig3 = make_route_figure()
    update_docx(fig1, fig2, fig3)
    print("Generated figures:")
    for path in (fig1, fig2, fig3):
        print(path)
    print(f"Updated document: {DOCX_PATH}")


if __name__ == "__main__":
    main()
