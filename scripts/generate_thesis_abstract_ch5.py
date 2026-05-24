#!/usr/bin/env python3
from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
THESIS_DIR = ROOT / "Thesis"
FIG_DIR = THESIS_DIR / "figures"

ABSTRACT_PATH = THESIS_DIR / "abstract.docx"
CH5_PATH = THESIS_DIR / "chapter5_conclusion_outlook.docx"
FIG5_PNG = FIG_DIR / "fig5_1_future_work_map.png"
FIG5_EXCALIDRAW = FIG_DIR / "fig5_1_future_work_map.excalidraw"


ZH_ABSTRACT = (
    "针对大规模视频扩散模型训练成本高、特定风格迁移难以兼顾画面表现与时序稳定性的问题，"
    "本文围绕基于 LoRA 的特定风格视频生成展开研究，提出“先图像风格学习、后视频原型验证”的"
    "渐进式技术路线。研究中构建了风格图像与视频片段数据处理流程，完成样本筛选、裁剪缩放、训练"
    "验证划分与元数据导出；以 Stable Diffusion 系列模型为底座，在 U-Net 注意力投影层注入"
    "LoRA 适配器，实现特定风格的参数高效微调；并设计单图推理、批量对照、差异可视化和递推式"
    "短视频一致性评估流程。实验在 RTX 4090 云端平台上完成，图像阶段使用 810 张样本，在"
    "768×768 分辨率下比较 Stable Diffusion 1.5、StorybookRedmond 和 Counterfeit-V3.0 等"
    "底模。结果表明，LoRA 能在有限样本和单卡环境下有效学习目标风格，其中 Stable Diffusion 1.5 "
    "在风格强度与场景保真之间保持较好平衡；视频原型中，加载 LoRA 后的序列在相邻帧像素差异和边缘"
    "差异上有所下降，但亮度波动仍未得到根本抑制。研究表明，LoRA 是特定风格视频生成的可行低成本"
    "适配手段，但进一步提升连续视频质量仍需结合更系统的数据组织、显式时序建模与更完善的评价体系。"
)

ZH_KEYWORDS = "参数高效微调；扩散模型；风格视频生成；Stable Diffusion；时序一致性"

EN_ABSTRACT = (
    "To address the high training cost of large-scale video diffusion models and the difficulty of "
    "maintaining both style fidelity and temporal stability in stylized video generation, this thesis "
    "studies a LoRA-based approach for specific-style video generation under the practical constraints "
    "of undergraduate research. A progressive technical route is adopted: image-domain style learning "
    "is completed first, and then the learned capability is extended to a short-video prototype for "
    "feasibility verification. The work constructs a complete preprocessing pipeline for style images "
    "and video clips, including sample filtering, center cropping, resolution normalization, training-"
    "validation splitting, and metadata export. On the modeling side, Stable Diffusion series models "
    "are used as the backbone, and LoRA adapters are injected into the attention projection layers of "
    "the U-Net to achieve parameter-efficient style adaptation. On the evaluation side, the thesis "
    "implements single-image inference, batch prompt-based baseline-versus-LoRA comparison, difference "
    "visualization, recursive short-video generation, and lightweight temporal consistency assessment. "
    "Experiments are conducted on an RTX 4090 cloud platform. In the image stage, 810 style samples "
    "are used at a resolution of 768 x 768, and multiple base models, including Stable Diffusion 1.5, "
    "StorybookRedmond, and Counterfeit-V3.0, are compared. Results show that LoRA can effectively "
    "learn target style characteristics under limited data and a single-GPU setting. Stable Diffusion "
    "1.5 provides the best balance between style enhancement and scene fidelity, while StorybookRedmond "
    "and Counterfeit-V3.0 produce stronger style shifts but are more likely to introduce base-model bias "
    "and composition rewriting. The short-video prototype further indicates that LoRA can reduce adjacent-"
    "frame pixel and edge differences to some extent, but global brightness fluctuation remains unsolved. "
    "The study demonstrates that LoRA is a practical low-cost solution for specific-style video adaptation, "
    "while higher-quality video generation still requires more systematic data construction, explicit temporal "
    "modeling, and a more complete evaluation framework."
)

EN_KEYWORDS = "parameter-efficient fine-tuning; diffusion model; stylized video generation; Stable Diffusion; temporal consistency"


CH5_CONTENT = [
    (
        "5 结论与展望",
        1,
        [],
    ),
    (
        "5.1 研究工作总结",
        2,
        [
            "本文围绕“在有限算力和有限数据条件下，能否构建一条面向特定动画风格的视频生成实验路线”这一问题展开研究，整体采用“先图像、后视频”的渐进式思路。与直接训练大规模视频扩散模型相比，这一路线更符合本科毕业设计的现实条件，也更有利于把研究任务拆解为可验证、可复现的若干阶段。围绕这一目标，本文系统完成了相关理论梳理、数据流程搭建、LoRA 风格学习模型设计、多底模实验比较以及短视频原型验证等工作，形成了较完整的研究闭环。",
            "在理论与方法层面，本文首先围绕扩散模型、潜空间扩散框架、LoRA 参数高效微调、视觉—语言预训练、视频生成与时序一致性评价方法进行了系统梳理，明确了课题的技术边界和实现依据。相关分析表明，LoRA 兼具训练成本低、适配效率高和权重文件体积小等优点，适合用于特定风格生成任务；而视频生成的关键难点不只在于单帧画面质量，更在于连续帧之间的结构稳定和光照平滑，这为本文后续实验方案的设计提供了明确方向。",
            "在数据与系统实现层面，本文构建了较为规范的实验组织方式。图像阶段围绕目标风格整理了 810 张样本，并完成了样本筛选、中心裁剪、统一缩放、训练验证划分和元数据导出；视频阶段整理得到 5 个可用片段、100 帧样本，用于短视频原型验证与一致性计算。与仅仅保存训练图片不同，本文同时保留了统计摘要、源样本映射以及结构化配置文件，使数据处理、训练、推理和可视化能够围绕同一实验上下文展开，从而增强了实验过程的可追溯性和论文结果的可复核性。",
            "在模型设计层面，本文以 Stable Diffusion 系列模型为基础，在 U-Net 注意力投影层中注入 LoRA 适配器，采用参数高效微调方式完成目标风格学习。为了提高实验的可比性，系统统一控制分辨率、LoRA 秩、学习率、随机种子和推理参数，并通过配置驱动方式组织多轮训练与推理。除以 Stable Diffusion 1.5 为主线完成基础短训和后续扩展外，本文还进一步引入 StorybookRedmond 和 Counterfeit-V3.0 两类具有较强视觉先验的底模，比较不同底模与 LoRA 学习之间的耦合关系。",
            "图像阶段实验结果表明，基于 LoRA 的轻量微调路线是可行的。Stable Diffusion 1.5 的 300 步短训已经能够形成稳定可观测的风格偏移，说明云端训练链路、推理链路和可视化分析链路均已跑通。在此基础上，caption 组织增强实验和多底模长训实验进一步说明，风格学习效果不仅取决于训练步数和损失下降情况，还明显受到数据质量、文本组织方式以及底模先验的共同影响。总体来看，Stable Diffusion 1.5 在风格强度与场景保真之间保持了较好平衡；StorybookRedmond 与 Counterfeit-V3.0 能带来更强风格偏移，但也更容易引入构图重写和泛动漫先验偏差。",
            "视频阶段实验则验证了图像风格能力向连续帧迁移的初步可行性。本文采用递推式短视频生成原型，不直接训练完整视频扩散模型，而是通过首帧生成与逐帧 img2img 递推构造短序列，并利用 MAD、MED 和 LS 三类无参考指标进行评估。实验结果显示，加载 LoRA 后的视频序列在相邻帧像素差异和边缘差异上有所下降，说明风格 LoRA 在一定程度上有助于降低帧间结构突变；但亮度波动仍然存在上升现象，表明当前方案尚未具备成熟的视频时序建模能力。这一结果既验证了研究路线的现实意义，也客观揭示了现阶段方法的边界。",
            "综合全文工作可以认为，本文已经完成了从相关理论分析、数据处理、LoRA 风格学习、图像对照验证到短视频原型分析的关键链路搭建，并获得了一组能够支撑论文论证的数据、图像和实验结论。虽然距离高质量、长时序、强可控的特定风格视频生成系统仍有一定差距，但本文工作已经证明：在单卡云端环境与中等规模风格数据条件下，基于 LoRA 的特定风格适配路线具备较强可操作性，适合作为后续进一步扩展到更复杂视频模型的基础方案。"
        ],
    ),
    (
        "5.2 存在的不足",
        2,
        [
            "尽管本文已经完成了较完整的实验闭环，但从研究深度和系统完成度来看，仍然存在若干不足。首先，数据层面的覆盖度仍有提升空间。当前图像数据集虽然已经能够支撑 LoRA 风格学习，并在风格一致性上优于早期小样本试验数据，但其场景分布仍以背景类样本为主，在人物、复杂镜头、强运动场景和跨时间光照变化等方面的覆盖仍然有限。这意味着模型更容易学习到静态场景中的色调和背景绘制特征，而对更复杂叙事场景的泛化能力还缺乏充分验证。",
            "其次，文本描述的质量和粒度仍然不够理想。当前数据集中的 caption 已实现全覆盖，但整体仍以简洁场景描述为主，对主体关系、镜头语言、环境层次和风格细节的刻画有限。第四章中的 caption 强化实验也表明，简单堆叠统一风格词汇并不能稳定提升生成质量，反而可能压缩场景多样性并诱发模板化倾向。这说明后续工作若想进一步提升“内容保持 + 风格强化”的平衡性，必须对 caption 策略进行更细粒度设计，而不仅仅依赖统一化风格标签。",
            "再次，模型层面仍然受到底模能力和实验方案边界的限制。本文所采用的 Stable Diffusion 1.5 及其衍生底模具有实现成熟、社区资料丰富等优点，适合本科阶段开展多轮验证，但它们本质上仍是图像生成底模。在面对需要更强叙事性、更复杂角色一致性和更稳定镜头延续的视频任务时，仅依靠图像底模加 LoRA 的方式很难完全突破其能力上限。特别是 Counterfeit-V3.0 等强先验底模虽然能够带来明显风格偏移，但同时也更容易把结果拉向更宽泛的二次元分布，使目标风格纯度和场景可控性之间出现新的矛盾。",
            "最后，视频部分的完成度仍以原型验证为主，而非完整的视频生成系统。当前递推式短视频生成方案没有引入显式时序建模、跨帧注意力交互或运动先验模块，因此视频结果更多体现为对图像风格能力的延伸，而不是对视频生成难题的系统解决。与之相应，本文使用的评价指标也以无参考统计和人工观察为主，尚未引入更成熟的图文一致性评价、感知质量评价和视频分布距离评价方法。因此，本文结论更适合被理解为“验证路线可行、明确问题所在”，而不宜被夸大为已经完成高质量特定风格视频生成的最终方案。"
        ],
    ),
    (
        "5.3 后续展望",
        2,
        [
            "围绕上述不足，本文后续研究可以从数据、模型、评测和应用四个层面继续推进。首先，在数据层面，应进一步扩大风格样本规模，并增强样本在人物、镜头切换、动态场景和复杂空间结构上的覆盖范围，同时结合人工校正与自动标注方法提升 caption 的结构化程度，使文本信息不仅描述“画面中有什么”，还能够更细致地约束“画面应以怎样的方式呈现”。这样做有助于缓解当前训练样本偏向静态背景场景的问题，并为后续角色一致性和叙事性实验打下基础。",
            "其次，在模型层面，可以在现有 LoRA 风格学习结果基础上引入更适合视频任务的模块化结构。例如，可尝试接入 AnimateDiff 类运动模块、跨帧注意力机制、光流约束或基于 ControlNet 的结构控制分支，将外观风格建模与时间动态建模解耦处理。对于图像阶段已经取得较好效果的风格 LoRA，也可以进一步探索与角色 LoRA、场景 LoRA 或结构约束模块的组合方式，以提升视频生成中的主体稳定性、镜头延续性和构图一致性。",
            "再次，在评测层面，需要建立更全面的多维评价体系。除继续保留 MAD、MED 和 LS 这类轻量指标外，后续还可以引入 CLIP 相似度、感知距离、无参考图像质量指标和更成熟的视频一致性评价方法，用于从语义匹配、感知质量、风格相似度和时序稳定性等多个维度衡量模型性能。与此同时，也可以通过人工主观打分或小规模用户调查方式补充量化结果，从而减少风格任务中“指标变化与主观观感不一致”的解释压力。",
            "最后，在工程应用层面，当前系统已经形成了较为完整的云端实验工作流，后续可进一步向自动化和应用化方向扩展。例如，可以在统一配置框架下实现更高程度的批量训练与报告生成，建立面向多轮风格实验的管理工具；也可以在后续阶段尝试将训练得到的风格适配器与更成熟的视频生成框架结合，逐步探索其在动画分镜预演、手绘风格短视频创作、游戏概念镜头生成等场景中的实际应用价值。总体而言，本文现阶段的工作更像是一条可靠的研究起点，而后续深化的关键在于，如何把图像风格学习的优势与视频时序建模能力真正结合起来。"
        ],
    ),
]


def set_run_font(run, ascii_font: str, east_asia_font: str, size: Pt, bold: bool = False, italic: bool = False) -> None:
    run.font.name = ascii_font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia_font)
    run.font.size = size
    run.bold = bold
    run.italic = italic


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
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = hp.add_run("武汉大学本科毕业论文（设计）")
    set_run_font(run, "Times New Roman", "宋体", Pt(10.5))

    footer = section.footer
    for p in footer.paragraphs:
        p.clear()
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_number(fp)
    for run in fp.runs:
        set_run_font(run, "Times New Roman", "宋体", Pt(10.5))


def add_title(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", "黑体", Pt(18))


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
        set_run_font(run, "Times New Roman", "黑体", Pt(14))
    else:
        set_run_font(run, "Times New Roman", "黑体", Pt(12))


def add_body(doc: Document, text: str, english: bool = False) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt = p.paragraph_format
    fmt.first_line_indent = Pt(24 if not english else 0)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = 1.5
    run = p.add_run(text)
    if english:
        set_run_font(run, "Times New Roman", "Times New Roman", Pt(12))
    else:
        set_run_font(run, "Times New Roman", "宋体", Pt(12))


def add_keywords(doc: Document, label: str, text: str, english: bool = False) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.5
    r1 = p.add_run(label)
    r2 = p.add_run(text)
    if english:
        set_run_font(r1, "Times New Roman", "Times New Roman", Pt(12), bold=True)
        set_run_font(r2, "Times New Roman", "Times New Roman", Pt(12))
    else:
        set_run_font(r1, "Times New Roman", "黑体", Pt(12))
        set_run_font(r2, "Times New Roman", "宋体", Pt(12))


def add_image(doc: Document, image_path: Path, caption: str, width_cm: float = 15.0) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(image_path), width=Cm(width_cm))
    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = cp.add_run(caption)
    set_run_font(run, "Times New Roman", "宋体", Pt(10.5))


def pick_font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        "/usr/share/fonts/truetype/arphic/uming.ttc",
    ]
    for candidate in candidates:
        path = Path(candidate)
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


def draw_box(draw: ImageDraw.ImageDraw, box: tuple[int, int, int, int], title: str, fill: str) -> None:
    x1, y1, x2, y2 = box
    draw.rounded_rectangle(box, radius=20, fill=fill, outline="#4f5d75", width=3)
    font = pick_font(26)
    bbox = draw.multiline_textbbox((0, 0), title, font=font, spacing=6)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]
    draw.multiline_text(
        ((x1 + x2 - text_w) / 2, (y1 + y2 - text_h) / 2),
        title,
        font=font,
        fill="#1f2933",
        align="center",
        spacing=6,
    )


def draw_arrow(draw: ImageDraw.ImageDraw, start: tuple[int, int], end: tuple[int, int]) -> None:
    draw.line([start, end], fill="#4f5d75", width=5)
    ex, ey = end
    sx, sy = start
    if abs(ex - sx) >= abs(ey - sy):
        sign = 1 if ex > sx else -1
        points = [(ex, ey), (ex - 22 * sign, ey - 11), (ex - 22 * sign, ey + 11)]
    else:
        sign = 1 if ey > sy else -1
        points = [(ex, ey), (ex - 11, ey - 22 * sign), (ex + 11, ey - 22 * sign)]
    draw.polygon(points, fill="#4f5d75")


def generate_future_work_png() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    canvas = Image.new("RGB", (1800, 920), "#f7f8fb")
    draw = ImageDraw.Draw(canvas)
    title_font = pick_font(34)
    note_font = pick_font(22)
    draw.text((560, 36), "第五章后续研究方向结构图", font=title_font, fill="#1f2933")

    center = (725, 330, 1075, 470)
    left_top = (120, 160, 470, 300)
    right_top = (1330, 160, 1680, 300)
    left_bottom = (120, 520, 470, 660)
    right_bottom = (1330, 520, 1680, 660)

    draw_box(draw, center, "特定风格视频生成\n后续深化方向", "#fff1c7")
    draw_box(draw, left_top, "数据优化\n样本扩充\ncaption 精细化", "#d8efff")
    draw_box(draw, right_top, "模型增强\n多底模组合\n结构约束引入", "#dff5e1")
    draw_box(draw, left_bottom, "视频建模\n运动模块接入\n跨帧一致性提升", "#e5ddff")
    draw_box(draw, right_bottom, "评测与应用\n多维指标体系\n创作场景落地", "#ffe0d8")

    draw_arrow(draw, (725, 370), (470, 230))
    draw_arrow(draw, (1075, 370), (1330, 230))
    draw_arrow(draw, (725, 430), (470, 590))
    draw_arrow(draw, (1075, 430), (1330, 590))

    draw.text(
        (115, 770),
        "说明：后续工作可围绕数据、模型、视频时序建模和评测应用四个方向同步推进，\n逐步从图像风格迁移能力验证走向更稳定、更可控的特定风格视频生成系统。",
        font=note_font,
        fill="#3b4856",
        spacing=8,
    )
    canvas.save(FIG5_PNG)


def text_element(element_id: str, x: int, y: int, width: int, height: int, text: str, font_size: int = 24) -> dict:
    return {
        "id": element_id,
        "type": "text",
        "x": x,
        "y": y,
        "width": width,
        "height": height,
        "angle": 0,
        "strokeColor": "#1f2933",
        "backgroundColor": "transparent",
        "fillStyle": "solid",
        "strokeWidth": 1,
        "strokeStyle": "solid",
        "roughness": 0,
        "opacity": 100,
        "groupIds": [],
        "frameId": None,
        "roundness": None,
        "seed": abs(hash(element_id)) % 1000000,
        "version": 1,
        "versionNonce": abs(hash(element_id + '_v')) % 1000000,
        "isDeleted": False,
        "boundElements": None,
        "updated": 0,
        "link": None,
        "locked": False,
        "text": text,
        "fontSize": font_size,
        "fontFamily": 5,
        "textAlign": "center",
        "verticalAlign": "middle",
        "baseline": int(font_size * 0.8),
        "containerId": None,
        "originalText": text,
        "lineHeight": 1.25,
    }


def rect_element(element_id: str, x: int, y: int, w: int, h: int, fill: str) -> dict:
    return {
        "id": element_id,
        "type": "rectangle",
        "x": x,
        "y": y,
        "width": w,
        "height": h,
        "angle": 0,
        "strokeColor": "#4f5d75",
        "backgroundColor": fill,
        "fillStyle": "solid",
        "strokeWidth": 2,
        "strokeStyle": "solid",
        "roughness": 0,
        "opacity": 100,
        "groupIds": [],
        "frameId": None,
        "roundness": {"type": 3},
        "seed": abs(hash(element_id)) % 1000000,
        "version": 1,
        "versionNonce": abs(hash(element_id + '_v')) % 1000000,
        "isDeleted": False,
        "boundElements": None,
        "updated": 0,
        "link": None,
        "locked": False,
    }


def arrow_element(element_id: str, x: int, y: int, points: list[list[int]]) -> dict:
    return {
        "id": element_id,
        "type": "arrow",
        "x": x,
        "y": y,
        "width": points[-1][0],
        "height": points[-1][1],
        "angle": 0,
        "strokeColor": "#4f5d75",
        "backgroundColor": "transparent",
        "fillStyle": "solid",
        "strokeWidth": 3,
        "strokeStyle": "solid",
        "roughness": 0,
        "opacity": 100,
        "groupIds": [],
        "frameId": None,
        "roundness": {"type": 2},
        "seed": abs(hash(element_id)) % 1000000,
        "version": 1,
        "versionNonce": abs(hash(element_id + '_v')) % 1000000,
        "isDeleted": False,
        "boundElements": None,
        "updated": 0,
        "link": None,
        "locked": False,
        "points": points,
        "lastCommittedPoint": points[-1],
        "startBinding": None,
        "endBinding": None,
        "startArrowhead": None,
        "endArrowhead": "triangle",
    }


def generate_future_work_excalidraw() -> None:
    elements = []
    rects = [
        ("c", 720, 310, 310, 120, "#fff1c7", "特定风格视频生成\n后续深化方向"),
        ("lt", 110, 150, 300, 110, "#d8efff", "数据优化\n样本扩充\ncaption 精细化"),
        ("rt", 1370, 150, 300, 110, "#dff5e1", "模型增强\n多底模组合\n结构约束引入"),
        ("lb", 110, 520, 300, 110, "#e5ddff", "视频建模\n运动模块接入\n跨帧一致性提升"),
        ("rb", 1370, 520, 300, 110, "#ffe0d8", "评测与应用\n多维指标体系\n创作场景落地"),
    ]
    for rid, x, y, w, h, fill, text in rects:
        elements.append(rect_element(rid, x, y, w, h, fill))
        elements.append(text_element(f"{rid}_t", x + 18, y + 22, w - 36, h - 44, text))

    arrows = [
        ("a1", 720, 365, [[0, 0], [-310, -150]]),
        ("a2", 1030, 365, [[0, 0], [340, -150]]),
        ("a3", 720, 375, [[0, 0], [-310, 200]]),
        ("a4", 1030, 375, [[0, 0], [340, 200]]),
    ]
    for item in arrows:
        elements.append(arrow_element(*item))

    payload = {
        "type": "excalidraw",
        "version": 2,
        "source": "https://excalidraw.com",
        "elements": elements,
        "appState": {"viewBackgroundColor": "#ffffff", "gridSize": 20},
        "files": {},
    }
    FIG5_EXCALIDRAW.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def build_abstract() -> None:
    doc = Document()
    section = doc.sections[0]
    configure_section(section)
    section.start_type = WD_SECTION_START.NEW_PAGE

    add_title(doc, "摘  要")
    add_body(doc, ZH_ABSTRACT)
    add_keywords(doc, "关键词：", ZH_KEYWORDS)
    add_title(doc, "ABSTRACT")
    add_body(doc, EN_ABSTRACT, english=True)
    add_keywords(doc, "Key words: ", EN_KEYWORDS, english=True)
    doc.save(ABSTRACT_PATH)


def build_chapter5() -> None:
    doc = Document()
    section = doc.sections[0]
    configure_section(section)
    section.start_type = WD_SECTION_START.NEW_PAGE

    first = True
    for heading, level, paragraphs in CH5_CONTENT:
        if first:
            add_title(doc, heading)
            first = False
            continue
        add_heading(doc, heading, level)
        for idx, text in enumerate(paragraphs):
            add_body(doc, text)
            if heading == "5.3 后续展望" and idx == 0 and FIG5_PNG.exists():
                add_image(doc, FIG5_PNG, "图5-1 后续研究方向结构图")

    doc.save(CH5_PATH)


def main() -> None:
    THESIS_DIR.mkdir(parents=True, exist_ok=True)
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    generate_future_work_png()
    generate_future_work_excalidraw()
    build_abstract()
    build_chapter5()
    print(f"saved: {ABSTRACT_PATH}")
    print(f"saved: {CH5_PATH}")
    print(f"saved: {FIG5_PNG}")
    print(f"saved: {FIG5_EXCALIDRAW}")


if __name__ == "__main__":
    main()
