#!/usr/bin/env python3
from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt


THESIS_DIR = Path(__file__).resolve().parents[1] / "Thesis"
OUTPUT_PATH = THESIS_DIR / "chapter1_intro.docx"


INTRO_CONTENT = {
    "1.1 研究背景与意义": [
        "随着人工智能生成内容技术的快速发展，基于扩散模型的图像生成方法已经趋于成熟，研究重心也逐步从静态图像扩展到视频生成。相较于图像生成，视频生成不仅要求模型具有较强的画面细节表达能力，还要求生成结果在时间维度上保持连续、稳定和自然，这使得视频生成成为当前生成式人工智能领域的重要研究方向。尤其是在动画制作、短视频创作、游戏资产生成和数字内容传播等场景中，具备特定艺术风格的视频自动生成能力，具有明显的应用价值和产业需求。",
        "目前主流视频生成模型虽然在通用场景下已取得较好效果，但在面对特定风格定制化任务时仍存在两个突出问题。其一，全参数微调对显存、训练时间和数据规模要求较高，普通研究环境和消费级硬件难以长期支撑；其二，风格迁移往往容易破坏视频原有的时序一致性，使生成结果出现闪烁、动作变形或主体不稳定等现象。因此，如何在有限算力条件下实现高质量、可控且时序连贯的特定风格视频生成，成为一个值得深入研究的问题。",
        "LoRA 作为一种典型的参数高效微调方法，通过冻结预训练底模的大部分参数，仅在关键模块中引入少量可训练的低秩矩阵，从而显著降低训练成本与部署门槛。将 LoRA 引入视频生成任务，一方面可以减少模型适配过程中的资源消耗，另一方面也为探索空间风格建模与时间动态建模之间的平衡提供了新的技术路径。围绕这一思路开展研究，有助于形成一种低成本、高效率的特定风格视频生成方案。",
        "从理论层面看，本课题有助于分析 LoRA 在视频扩散模型中的作用机制，特别是其对空间注意力层和时间注意力层的不同影响，从而为参数高效微调方法在高维时空生成任务中的应用提供参考。从实践层面看，本课题致力于在较低算力条件下实现特定风格的视频生成流程，有望为独立动画创作、个性化内容生产和中小团队的智能视频制作提供可复用的技术方案，具有较强的现实意义。"
    ],
    "1.2 国内外研究现状": [
        "国外在视频生成领域起步较早，研究重点主要集中在基础架构创新与扩散模型性能提升上。早期视频生成方法多依赖生成对抗网络，但随着扩散模型在图像生成中的成功应用，研究热点逐渐转向视频扩散模型。近年来，Stable Video Diffusion、Lumiere 等代表性工作不断推动视频生成的清晰度、稳定性和长时序建模能力提升，其中基于时空联合建模的网络结构为解决视频帧间一致性问题提供了新的思路，也为后续的风格迁移与高效微调研究奠定了基础。",
        "在参数高效微调方面，LoRA 最初广泛应用于大语言模型领域，随后被快速迁移到视觉生成任务中。国外研究者围绕 Few-Shot 和 One-Shot 场景展开了大量探索，尝试在较少样本条件下完成风格迁移、主体保持和个性化生成等任务。相关研究表明，LoRA 在静态图像风格微调中具有显著优势，但在视频任务中，如何处理时间注意力层、如何在保持动作连贯性的同时注入特定风格，仍然是尚未完全解决的问题。",
        "国内研究更强调视频生成技术的工程落地与可控生成能力的提升。以 AnimateDiff、VideoCrafter 等为代表的工作，分别从运动建模、视频高分辨率生成与风格控制等角度进行了系统探索。一些研究通过将风格模块与运动模块解耦，增强了视频生成的灵活性；另一些研究则引入 ControlNet、ReferenceNet 等控制机制，用于提升角色一致性、结构可控性和动作稳定性。这些成果表明，国内在视频生成系统化实现、开源复现与应用适配方面已经积累了较为扎实的经验。",
        "综合已有研究可以看出，当前国内外视频生成技术的发展趋势主要体现在三个方面：一是由粗粒度统一微调转向对空间层和时间层进行差异化建模；二是由单一风格适配转向多 LoRA 融合与组合式生成，以兼顾画面质量、风格表达和主体特征；三是由单纯依赖提示词生成转向引入结构控制和多模态条件约束，从而提高生成结果的可控性与稳定性。总体而言，基于 LoRA 的特定风格视频生成仍处于快速发展阶段，相关研究仍有进一步深化空间。"
    ],
    "1.3 论文研究内容": [
        "围绕基于 LoRA 技术的特定风格视频生成模型这一主题，本文首先对扩散模型、潜空间生成机制以及参数高效微调方法进行系统梳理，在此基础上分析 LoRA 适用于视频生成任务的原因，并明确其在训练成本、风格迁移能力和可部署性方面的优势。通过理论分析与相关技术比较，为后续实验方案设计提供支撑。",
        "其次，本文面向特定风格生成任务构建数据处理流程。针对所选风格样本，完成图像或视频素材的采集、筛选、尺寸归一化、去噪和文本标注等预处理工作，并构建可直接用于模型训练的图文或视频文本配对数据。通过自动标注与人工修正相结合的方式，提高训练数据在风格描述和语义表达上的一致性，为后续模型学习提供可靠基础。",
        "再次，本文在主流扩散模型基础上构建基于 LoRA 的微调方案，研究 LoRA 模块在 U-Net 注意力层中的注入策略，并围绕秩大小、训练步数、学习率等关键参数开展实验。针对视频生成任务对时序一致性的要求，重点讨论如何兼顾画面风格表达与动作连贯性，探索适用于特定风格视频生成的轻量化训练路径。",
        "最后，本文从定性与定量两个层面对实验结果进行评估与分析。定性分析重点考察生成结果的风格还原度、主体稳定性和视觉观感，定量分析则结合一致性指标、文本匹配能力以及对比实验结果，评价 LoRA 微调方案在生成效果和计算开销上的表现。在此基础上，进一步总结模型存在的不足，并提出后续可行的优化方向。"
    ],
    "1.4 论文章节安排": [
        "本文共分为五章，各章内容安排如下：第一章为绪论，主要介绍课题的研究背景与意义、国内外研究现状、论文研究内容以及整体结构安排；第二章为相关理论与关键技术基础，重点阐述扩散模型、潜空间表示、LoRA 微调机制以及视频生成相关技术；第三章为特定风格数据处理与模型构建，主要介绍数据集构建、预处理流程、训练环境配置及 LoRA 注入方案设计；第四章为实验设计与结果分析，围绕模型训练、图像与视频生成效果、对比实验和可视化分析展开，验证所提方案的有效性；第五章为总结与展望，对全文工作进行归纳，并分析当前研究的不足与后续改进方向。"
    ],
    "1.5 本章小结": [
        "本章围绕论文研究工作的总体背景进行了展开，分析了特定风格视频生成任务在当前生成式人工智能发展背景下的研究价值，梳理了国内外相关研究的主要进展与发展趋势，并明确了本文的研究内容与章节安排。通过本章的论述，可以看出，基于 LoRA 的参数高效微调方法为解决特定风格视频生成中的高成本训练与时序一致性问题提供了可行思路，也为后续模型设计与实验分析奠定了基础。"
    ],
}


def set_run_font(run, ascii_font: str, east_asia_font: str, size: Pt, bold: bool = False) -> None:
    run.font.name = ascii_font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia_font)
    run.font.size = size
    run.bold = bold


def set_paragraph_line_spacing(paragraph) -> None:
    fmt = paragraph.paragraph_format
    fmt.line_spacing = 1.5
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)


def add_page_number(paragraph) -> None:
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_separate = OxmlElement("w:fldChar")
    fld_separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_separate, text, fld_end])


def configure_section(section) -> None:
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(25)
    section.bottom_margin = Mm(20)
    section.left_margin = Mm(25)
    section.right_margin = Mm(20)
    section.header_distance = Mm(15)
    section.footer_distance = Mm(15)

    header = section.header
    for p in header.paragraphs:
        p.clear()
    header_p = header.paragraphs[0]
    header_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    header_run = header_p.add_run("武汉大学本科毕业论文（设计）")
    set_run_font(header_run, "Times New Roman", "宋体", Pt(10.5))

    footer = section.footer
    for p in footer.paragraphs:
        p.clear()
    footer_p = footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_number(footer_p)
    for run in footer_p.runs:
        set_run_font(run, "Times New Roman", "宋体", Pt(10.5))


def add_title(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", "黑体", Pt(18), bold=False)


def add_heading(doc: Document, text: str, level: int) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fmt = p.paragraph_format
    fmt.first_line_indent = Pt(0)
    fmt.space_before = Pt(6)
    fmt.space_after = Pt(6)
    fmt.line_spacing = 1.5
    run = p.add_run(text)
    if level == 2:
        set_run_font(run, "Times New Roman", "黑体", Pt(14), bold=False)
    else:
        set_run_font(run, "Times New Roman", "黑体", Pt(12), bold=False)


def add_body_paragraph(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt = p.paragraph_format
    fmt.first_line_indent = Pt(24)
    set_paragraph_line_spacing(p)
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", "宋体", Pt(12), bold=False)


def main() -> None:
    THESIS_DIR.mkdir(parents=True, exist_ok=True)
    doc = Document()

    section = doc.sections[0]
    configure_section(section)
    section.start_type = WD_SECTION_START.NEW_PAGE

    add_title(doc, "1 绪论")

    for heading, paragraphs in INTRO_CONTENT.items():
        add_heading(doc, heading, level=2)
        for text in paragraphs:
            add_body_paragraph(doc, text)

    doc.save(OUTPUT_PATH)
    print(f"saved: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
