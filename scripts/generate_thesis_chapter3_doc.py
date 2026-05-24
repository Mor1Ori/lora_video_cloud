#!/usr/bin/env python3
from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(__file__).resolve().parents[1]
THESIS_DIR = ROOT / "Thesis"
FIG_DIR = THESIS_DIR / "figures"
CH3_PATH = THESIS_DIR / "chapter3_design_implementation.docx"
FLOW_PNG = FIG_DIR / "fig3_1_system_flow.png"
FLOW_EXCALIDRAW = FIG_DIR / "fig3_1_system_flow.excalidraw"


def set_run_font(run, ascii_font: str, east_asia_font: str, size: Pt, bold: bool = False) -> None:
    run.font.name = ascii_font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia_font)
    run.font.size = size
    run.bold = bold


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


def add_body(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt = p.paragraph_format
    fmt.first_line_indent = Pt(24)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = 1.5
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", "宋体", Pt(12))


def add_center_text(doc: Document, text: str, size: float = 11, bold: bool = False) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.2
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", "宋体", Pt(size), bold=bold)


def add_image(doc: Document, image_path: Path, caption: str, width_cm: float = 15.0) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(image_path), width=Cm(width_cm))
    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = cp.add_run(caption)
    set_run_font(run, "Times New Roman", "宋体", Pt(10.5))


def set_cell_text(cell, text: str, bold: bool = False) -> None:
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.25
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", "宋体", Pt(10.5), bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_table_caption(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, "Times New Roman", "宋体", Pt(10.5))


def add_module_table(doc: Document) -> None:
    add_table_caption(doc, "表3-1 系统功能模块划分")
    table = doc.add_table(rows=6, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    headers = ["功能模块", "主要任务", "核心输出"]
    rows = [
        ("数据构建与预处理模块", "完成图像样本筛选、裁剪缩放、训练验证划分以及视频片段帧导出与整理", "标准化训练样本、元数据文件、样本统计信息"),
        ("LoRA 风格学习模块", "加载预训练扩散模型，在注意力投影层注入低秩适配器并执行参数高效微调", "LoRA 权重、训练参数记录、阶段性检查点"),
        ("图像生成与对照模块", "在固定提示词和随机种子下生成基线图像与 LoRA 图像", "单图样例、批量对照图、比较清单"),
        ("视频原型生成模块", "采用首帧生成与逐帧递推方式构造短视频序列", "帧序列、动图或视频片段、批量生成记录"),
        ("评估与可视化模块", "统计图像差异指标与视频一致性指标，并生成论文展示图表", "对比图、三联图、柱状图、时序一致性报告"),
    ]
    for col, header in enumerate(headers):
        set_cell_text(table.cell(0, col), header, bold=True)
    for row_idx, row in enumerate(rows, start=1):
        for col_idx, text in enumerate(row):
            set_cell_text(table.cell(row_idx, col_idx), text)


def add_algorithm(doc: Document, title: str, steps: list[str]) -> None:
    add_center_text(doc, title, size=11, bold=True)
    for idx, step in enumerate(steps, start=1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fmt = p.paragraph_format
        fmt.left_indent = Pt(18)
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.line_spacing = 1.35
        run = p.add_run(f"步骤{idx}：{step}")
        set_run_font(run, "Times New Roman", "宋体", Pt(11))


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
    draw.rounded_rectangle(box, radius=18, fill=fill, outline="#4f5d75", width=3)
    font = pick_font(26)
    bbox = draw.multiline_textbbox((0, 0), title, font=font, spacing=6)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]
    draw.multiline_text(
        ((x1 + x2 - text_w) / 2, (y1 + y2 - text_h) / 2),
        title,
        font=font,
        fill="#1f2933",
        spacing=6,
        align="center",
    )


def draw_arrow(draw: ImageDraw.ImageDraw, start: tuple[int, int], end: tuple[int, int]) -> None:
    draw.line([start, end], fill="#4f5d75", width=5)
    ex, ey = end
    sx, sy = start
    if abs(ex - sx) >= abs(ey - sy):
        sign = 1 if ex > sx else -1
        points = [(ex, ey), (ex - 20 * sign, ey - 10), (ex - 20 * sign, ey + 10)]
    else:
        sign = 1 if ey > sy else -1
        points = [(ex, ey), (ex - 10, ey - 20 * sign), (ex + 10, ey - 20 * sign)]
    draw.polygon(points, fill="#4f5d75")


def generate_flow_figure() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    canvas = Image.new("RGB", (1800, 980), "#f7f8fb")
    draw = ImageDraw.Draw(canvas)

    title_font = pick_font(34)
    draw.text((520, 36), "第三章系统总体流程与模块关系图", font=title_font, fill="#1f2933")

    boxes = {
        "data": (80, 170, 420, 300),
        "prep": (500, 170, 840, 300),
        "train": (920, 170, 1260, 300),
        "compare": (1340, 170, 1680, 300),
        "video": (500, 470, 840, 600),
        "eval": (920, 470, 1260, 600),
        "report": (1340, 470, 1680, 600),
    }

    draw_box(draw, boxes["data"], "风格图像样本\n视频片段样本", "#d8efff")
    draw_box(draw, boxes["prep"], "预处理与标注整理\n训练/验证划分", "#dff5e1")
    draw_box(draw, boxes["train"], "LoRA 风格学习\n多底模替换实验", "#fff1c7")
    draw_box(draw, boxes["compare"], "单图推理\n批量基线对照", "#ffe0d8")
    draw_box(draw, boxes["video"], "首帧生成与递推\n短视频原型构造", "#e5ddff")
    draw_box(draw, boxes["eval"], "图像差异统计\n时序一致性分析", "#d6f0f7")
    draw_box(draw, boxes["report"], "可视化绘图\n实验报告输出", "#f9e0ef")

    draw_arrow(draw, (420, 235), (500, 235))
    draw_arrow(draw, (840, 235), (920, 235))
    draw_arrow(draw, (1260, 235), (1340, 235))
    draw_arrow(draw, (1090, 300), (1090, 470))
    draw_arrow(draw, (840, 535), (920, 535))
    draw_arrow(draw, (1260, 535), (1340, 535))
    draw_arrow(draw, (1510, 300), (1510, 470))

    note_font = pick_font(22)
    draw.text((78, 760), "说明：系统采用“图像风格学习先行、视频原型验证跟进”的渐进式技术路线。", font=note_font, fill="#3b4856")
    draw.text((78, 805), "在同一实验框架中统一管理数据处理、训练、推理、对照分析与结果汇总，以保证实验复现性与后续论文写作的一致性。", font=note_font, fill="#3b4856")
    canvas.save(FLOW_PNG)


def excalidraw_text_element(
    element_id: str,
    x: int,
    y: int,
    width: int,
    height: int,
    text: str,
    font_size: int = 24,
) -> dict:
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
        "versionNonce": abs(hash(element_id + "_v")) % 1000000,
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


def excalidraw_rect(element_id: str, x: int, y: int, w: int, h: int, fill: str) -> dict:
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
        "versionNonce": abs(hash(element_id + "_v")) % 1000000,
        "isDeleted": False,
        "boundElements": None,
        "updated": 0,
        "link": None,
        "locked": False,
    }


def excalidraw_arrow(element_id: str, x: int, y: int, points: list[list[int]]) -> dict:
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
        "versionNonce": abs(hash(element_id + "_v")) % 1000000,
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


def generate_excalidraw_flow() -> None:
    elements = []
    rects = [
        ("r1", 80, 170, 280, 110, "#d8efff", "风格图像样本\n视频片段样本"),
        ("r2", 430, 170, 280, 110, "#dff5e1", "预处理与标注整理\n训练/验证划分"),
        ("r3", 780, 170, 280, 110, "#fff1c7", "LoRA 风格学习\n多底模替换实验"),
        ("r4", 1130, 170, 280, 110, "#ffe0d8", "单图推理\n批量基线对照"),
        ("r5", 430, 430, 280, 110, "#e5ddff", "首帧生成与递推\n短视频原型构造"),
        ("r6", 780, 430, 280, 110, "#d6f0f7", "图像差异统计\n时序一致性分析"),
        ("r7", 1130, 430, 280, 110, "#f9e0ef", "可视化绘图\n实验报告输出"),
    ]
    for rid, x, y, w, h, fill, text in rects:
        elements.append(excalidraw_rect(rid, x, y, w, h, fill))
        elements.append(excalidraw_text_element(f"{rid}_t", x + 20, y + 28, w - 40, h - 56, text))

    arrows = [
        ("a1", 360, 225, [[0, 0], [70, 0]]),
        ("a2", 710, 225, [[0, 0], [70, 0]]),
        ("a3", 1060, 225, [[0, 0], [70, 0]]),
        ("a4", 920, 280, [[0, 0], [0, 150]]),
        ("a5", 710, 485, [[0, 0], [70, 0]]),
        ("a6", 1060, 485, [[0, 0], [70, 0]]),
        ("a7", 1270, 280, [[0, 0], [0, 150]]),
    ]
    for arrow in arrows:
        elements.append(excalidraw_arrow(*arrow))

    payload = {
        "type": "excalidraw",
        "version": 2,
        "source": "https://excalidraw.com",
        "elements": elements,
        "appState": {
            "viewBackgroundColor": "#ffffff",
            "gridSize": 20,
        },
        "files": {},
    }
    FLOW_EXCALIDRAW.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def build_chapter3() -> None:
    doc = Document()
    section = doc.sections[0]
    configure_section(section)
    section.start_type = WD_SECTION_START.NEW_PAGE

    add_title(doc, "3 系统设计与实现")
    add_body(
        doc,
        "本章围绕特定动画风格视频生成任务的实现过程，系统说明本文所采用的整体方案、数据组织方式、LoRA 风格学习模型设计以及生成与评估模块的实现逻辑。与前两章偏重理论基础和研究背景不同，本章更加关注“如何将方法落地”为可复现的实验系统，即在有限算力、有限周期和单卡云端环境下，如何把数据构建、参数高效微调、图像对照验证和短视频原型实验组织成一条完整链路。为了保证后续实验结果具备可比性与可解释性，系统设计过程中始终坚持模块化、渐进式和可追溯三个原则：模块化强调不同任务环节之间的职责边界清晰；渐进式强调先完成图像风格学习再扩展到视频阶段；可追溯强调每一轮实验的输入、配置和输出均可被复核。"
    )

    add_heading(doc, "3.1 需求分析与总体方案", 2)
    add_body(
        doc,
        "面向特定风格视频生成这一目标，系统设计不仅需要关注模型本身，还需要兼顾数据规模、训练成本、实验周期和论文写作所需的证据组织方式。若直接以完整视频扩散模型训练为主线，虽然理论上更接近最终目标，但其对数据量、显存和训练时长的要求远超本科阶段实验条件。因此，本文采用“图像风格学习先行、视频原型验证跟进”的技术路线：首先利用风格图像数据训练 LoRA 适配器，在单图推理和批量提示词对照中确认风格学习是否有效；随后再将已获得的风格能力迁移到递推式短视频原型中，观察其对连续帧稳定性的影响。这样的总体方案既避免了研究任务过度发散，也使实验能够在云端环境中持续推进。"
    )

    add_heading(doc, "3.1.1 研究目标与设计约束", 3)
    for paragraph in [
        "系统的直接目标是训练一组能够表达目标动画风格特征的 LoRA 权重，并在统一实验框架下完成图像生成、基线对照、视频原型扩展与时序一致性分析。进一步地，系统还需要支持多底模替换和多轮训练比较，以便分析底模先验对风格迁移方向与强度的影响。换言之，本章所设计的并不是单次训练脚本，而是一套能够支持连续实验迭代的研究型实现方案。",
        "在设计约束方面，本文主要面临三类现实限制。第一，训练资源虽然已经由本地低性能显卡迁移到云端 RTX 4090 平台，但研究周期仍然有限，因此系统必须避免重复的人工作业，尽量将数据处理、训练与评估过程脚本化。第二，目标数据集规模中等，更适合参数高效微调而不适合大规模全量重训练，因此模型设计需要充分发挥 LoRA 的轻量化优势。第三，论文最终不仅要展示生成结果，还要说明各阶段是如何组织和验证的，因此系统必须保留充分的中间记录和统计信息，保证实验结果可以被清晰复述。",
        "基于上述目标与约束，系统最终确定了三个核心设计原则：一是优先保障实验闭环，即从样本输入到结果输出形成完整链路；二是优先保障控制变量，即在多轮实验中尽量固定提示词、随机种子和采样参数；三是优先保障可扩展性，即在保持主体流程稳定的前提下，允许替换底模、调整超参数并扩展视频验证环节。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.1.2 整体技术路线与阶段划分", 3)
    for paragraph in [
        "从技术流程上看，系统可以划分为五个连续阶段。第一阶段为数据准备，主要完成风格图像样本的收集、筛选、裁剪、尺寸统一与 caption 对齐，同时对视频片段样本执行帧导出、帧数约束和样本划分。第二阶段为图像域风格学习，以预训练扩散模型为底座，在 U-Net 注意力投影层中注入 LoRA 适配器，并使用成对图文样本进行参数高效微调。第三阶段为图像生成与对照分析，即在保持提示词与随机种子一致的条件下生成 baseline 与 LoRA 结果，用于判断风格注入效果。第四阶段为短视频原型扩展，通过首帧生成与递推式 img2img 组合构造短视频片段。第五阶段为结果评估与可视化，对图像差异与视频一致性指标进行统计，并生成适于论文展示的图表。",
        "与传统只围绕模型训练展开的实现方式相比，本文更加重视训练前后的配套环节。原因在于，特定风格生成任务的结论并不只取决于损失函数下降情况，还高度依赖于数据组织质量、提示词设计方式以及结果展示是否具有比较基础。如果缺少统一的预处理与评估流程，实验结论很容易被样本偶然性掩盖。因此，整体技术路线实际上是以“训练”为中心，但同时把数据、推理、对照和评估组织为同等重要的组成部分。",
        "为了让系统整体结构更加清晰，图3-1 给出了本章实现的总体流程与模块关系图。可以看到，数据预处理模块位于整个系统的入口位置，LoRA 风格学习位于核心训练环节，而图像对照、视频原型和评估绘图共同构成训练结果向论文证据转化的后处理路径。"
    ]:
        add_body(doc, paragraph)
    if FLOW_PNG.exists():
        add_image(doc, FLOW_PNG, "图3-1 系统总体流程与模块关系图")

    add_heading(doc, "3.1.3 功能模块划分", 3)
    for paragraph in [
        "依据上述技术路线，系统被划分为数据构建与预处理、LoRA 风格学习、图像生成与对照、视频原型生成、评估与可视化五个功能模块。其中，前两个模块直接决定模型能否学到稳定风格特征，后三个模块则负责将训练结果转换为可解释、可比较的实验结论。这样的划分方式既有利于后续单独替换某一模块，也有利于在实验失败时快速定位问题属于数据、训练还是推理阶段。",
        "需要强调的是，模块划分并不意味着各部分彼此独立运行。相反，系统在实现时采用统一配置驱动机制，将训练分辨率、LoRA 秩、训练步数、采样步数、随机种子、视频帧数等关键参数集中管理，从而使不同模块能够围绕同一轮实验共享配置上下文。这种设计减少了参数手工复制带来的错误风险，也使多底模比较实验能够在近似一致的控制条件下进行。",
        "表3-1 对系统各功能模块的主要职责与输出形式进行了归纳。该表反映出本系统不仅是一个生成模型训练脚本集合，更是一套面向研究验证与论文表达的实验组织框架。"
    ]:
        add_body(doc, paragraph)
    add_module_table(doc)

    add_heading(doc, "3.2 数据集构建与预处理设计", 2)
    add_body(
        doc,
        "数据层的设计直接决定 LoRA 风格学习的上限。对于特定风格任务而言，若样本风格分布过于分散、caption 质量不稳定或训练验证划分不规范，即使训练过程本身没有报错，也很难得到稳定且可解释的结果。因此，本文在数据处理阶段没有简单地把样本堆叠到一起，而是围绕风格一致性、语义可读性和实验可复核性三个目标，对图像样本与视频样本分别进行了组织。"
    )

    add_heading(doc, "3.2.1 图像风格数据集构建策略", 3)
    for paragraph in [
        "图像域风格学习所使用的数据集以动画风格图像为主体，样本总量控制在中等规模，既能够提供一定的场景多样性，又不会把训练成本推高到难以接受的水平。与前期在本地环境中用于冒烟验证的小样本临时数据相比，当前数据集更强调风格一致性和样本规范性，即优先保留能够稳定表达目标画风的场景图像，并使其在构图、色彩和背景表现上具有较高共性。这样做的目的，不是追求数据量本身，而是增强 LoRA 对目标风格统计特征的聚焦能力。",
        "在图文配对方面，每张图像均配有同名文本描述文件，从而构成稳定的图文训练单元。文本描述的作用不仅是告知模型画面中有哪些对象，还承担着将视觉内容与语言条件对齐的任务。虽然当前 caption 仍然偏向简洁场景描述，但其覆盖率达到 100%，这使得训练阶段不会因为大规模缺失文本而退化为弱条件学习。对于特定风格生成任务而言，保持 caption 全覆盖往往比过度追求华丽描述更加重要，因为前者直接关系到训练过程的稳定性。",
        "经过整理后，图像数据集共包含 810 张有效样本，训练集与验证集分别为 729 张和 81 张。这样的规模对于 LoRA 风格适配而言是较为合适的：一方面，它足以支持多轮短训和长训实验；另一方面，又能在单卡 4090 环境下以 768 分辨率完成多组对照试验，符合本文“有限成本下完成完整研究链路”的总体要求。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.2.2 图像预处理与元数据组织", 3)
    for paragraph in [
        "图像预处理模块的核心任务是把来源不一、尺寸各异的原始样本转换为适合扩散模型训练的统一输入。具体而言，系统首先扫描全部样本并校验可读性，剔除损坏文件；随后将有效图像统一转换为 RGB 格式，并采用中心裁剪结合缩放的方式生成固定分辨率训练图像。由于本文重点关注场景与背景风格学习，中心裁剪策略能够较好地保留主景区域，同时避免因输入尺寸不一致导致的批处理困难。",
        "在样本划分阶段，系统通过固定随机种子打乱样本顺序，再按照预设比例切分训练集与验证集。这种做法既保证了每轮预处理结果的可重复性，也避免了数据按原始命名顺序聚集可能带来的偏差。与许多仅输出处理后图像的简单脚本不同，本文的预处理模块还同步导出元数据文件，记录处理后图像标识及其对应文本描述，供训练阶段的数据加载器直接使用。",
        "除训练元数据外，系统还额外保存原始样本到处理样本的映射关系以及总体统计信息，如扫描数量、有效数量、训练验证划分结果和 caption 完整性等。这样的设计有两个明显价值：其一，当某一张生成效果异常时，可以快速回溯到对应原始样本；其二，当需要在论文中说明数据组织过程时，可以直接引用统计结果而不依赖人工估算。由此可见，元数据组织本身就是实验可解释性的一部分。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.2.3 视频片段预处理与划分策略", 3)
    for paragraph in [
        "考虑到本文的视频部分主要用于原型验证而非完整视频底模训练，视频数据的组织目标与图像数据并不完全相同。图像数据更关注风格统计分布的稳定性，而视频数据则更关注片段内部帧序与基本可用性。因此，视频预处理模块首先以片段为单位读取连续帧，并根据帧编号排序，保证时序关系不被打乱；随后再依据最小帧数、最大帧数和采样步长等规则筛除不合格片段，保留能够支撑一致性计算的样本。",
        "在帧级处理上，系统与图像阶段保持一致，同样执行 RGB 转换、中心裁剪和尺寸统一。这样做能够保证图像阶段和视频阶段在空间尺度上的一致性，减少后续递推式 img2img 生成时因输入分辨率变化带来的不稳定因素。与此同时，视频元数据以片段为单位记录帧序列、帧数和对应文本描述，使系统既可以将其视为连续序列，也可以在需要时回溯到单帧层面。",
        "当前视频数据共整理出 5 个可用片段，其中训练片段 4 个、验证片段 1 个，累计导出帧数 100 帧。虽然这一规模尚不足以支持原生视频扩散模型训练，但已能够满足短视频原型验证、数据泄漏检查和无参考时序一致性计算的需要。从研究路线角度看，这样的设计恰好对应本文的定位，即不夸大视频阶段完成度，而是把其作为图像风格能力向连续帧场景迁移的验证步骤。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.2.4 数据可追溯性与质量控制", 3)
    for paragraph in [
        "与一般图像生成项目相比，毕业设计中的实验数据更需要具备可追溯性。原因在于，论文写作不仅要给出结果，还要说明结果是如何得到的。因此，本文在数据组织阶段专门增加了源样本映射、统计摘要和训练验证独立性检查等内容，用于保证后续实验分析可以被准确复核。尤其在视频数据处理中，系统通过片段编号比对验证训练集与验证集之间不存在重叠，从而避免因样本泄漏导致的一致性指标失真。",
        "质量控制还体现在 caption 与样本的一致性检查上。由于当前数据集中图文对齐依赖已有 caption 文件，若存在图像缺少文本或文本命名错误的情况，将直接影响训练条件输入的稳定性。系统因此在预处理阶段统计 captions_found 与 captions_missing，并把这一结果纳入数据摘要。通过这种方式，训练前即可判断数据是否具备开展图文条件学习的基本条件，而不必等到模型训练后再被动排查问题。",
        "总体来看，本节设计的重点并不在于构造复杂的数据清洗策略，而在于建立一套适合研究验证的小规模高质量数据工作流。它既能够支持当前的 LoRA 图像训练和视频原型实验，也为后续进一步扩充样本、细化 caption 或接入更大规模视频模型训练奠定了组织基础。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.3 基于 LoRA 的风格学习模型设计", 2)
    add_body(
        doc,
        "在模型层面，本文没有采用全参数微调方案，而是以 Stable Diffusion 系列模型为生成底座，通过 LoRA 实现风格适配。该设计一方面继承了预训练扩散模型在场景组织、纹理生成和文本条件对齐上的基础能力，另一方面又通过低秩适配器显著降低了训练参数量，使研究工作能够在单卡云端环境中稳定推进。"
    )

    add_heading(doc, "3.3.1 底模选择与条件输入", 3)
    for paragraph in [
        "本文将底模选择视为风格学习方案的一部分，而不是固定不变的背景条件。主线实验首先采用 Stable Diffusion 1.5 作为基础模型，其优势在于先验中性、社区验证充分，便于观察 LoRA 本身对输出风格的真实改写幅度。在此基础上，本文进一步引入 StorybookRedmond 和 Counterfeit-V3.0 两类具有更强视觉先验的底模，以比较不同底模在面对同一组风格数据时所表现出的迁移方向差异。",
        "从条件输入角度看，模型训练以“图像潜变量 + 文本条件 + 时间步编码”为基本输入结构。图像首先通过 VAE 编码到潜空间，再由文本编码器将 caption 转换为语义向量，U-Net 则在指定扩散时间步上预测噪声残差。该结构继承了潜空间扩散模型的效率优势，使系统能够在 768 分辨率下进行训练，同时保持相对可控的显存开销。",
        "当前 caption 采用简洁场景描述形式，并在训练脚本中保留了 caption dropout 开关。虽然从已完成实验看，caption 并不是影响结果的唯一关键因素，但条件输入设计仍然非常重要，因为它决定了模型是以更偏视觉统计的方式记忆风格，还是以“场景语义 + 风格特征”共同约束的方式学习分布。这也是本文保留 caption 组织与对照实验的重要原因。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.3.2 LoRA 注入策略与关键超参数", 3)
    for paragraph in [
        "LoRA 的基本思想是在冻结原始权重的前提下，用两个低秩矩阵近似原始参数更新量。若某线性层原始权重记为 W，则引入 LoRA 后的权重可表示为 W' = W + BA，其中 A 和 B 为待学习的低秩矩阵。本文在实现中将 LoRA 主要注入到 U-Net 注意力模块的关键投影层，使风格相关的特征重组过程能够通过少量附加参数被重新塑形。由于注意力层既参与局部纹理组织，也参与文本条件对齐，因此这一注入位置在风格学习任务中具有较高效率。",
        "关键超参数包括 LoRA 秩、学习率、训练步数、梯度累积步数、分辨率、混合精度模式和检查点保存间隔等。其中，LoRA 秩决定适配器容量，秩越高，理论上能够表达更复杂的风格偏移，但训练开销也会增加；学习率和训练步数共同决定参数更新强度，若设置过小则风格不明显，若设置过大又容易引起底模固有结构被过度改写。本文在多轮实验中采用统一的基础配置，并围绕训练步数和底模先验展开重点比较，这种策略有助于将实验差异收敛到少数关键变量上。",
        "此外，考虑到云端平台仍然需要兼顾显存和训练时间，系统采用小批量训练配合梯度累积的方式实现较高分辨率训练，并启用 fp16 混合精度与 TF32 加速。在工程上，这些设置并不直接改变风格学习原理，却显著提升了实验可执行性，使多组底模比较与长训实验成为可能。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.3.3 训练优化流程", 3)
    for paragraph in [
        "训练流程延续标准扩散模型的噪声预测框架。设输入图像经 VAE 编码后得到潜变量 z0，在随机时间步 t 上加入高斯噪声后形成 zt，模型则在文本条件 c 的约束下预测噪声项 epsilon。其优化目标可以写为",
    ]:
        add_body(doc, paragraph)
    add_center_text(doc, "L_diff = E_{z0, ε, t}[ || ε - ε_θ(z_t, t, c) ||_2^2 ]    (3-1)")
    for paragraph in [
        "与全参数训练不同，本文在反向传播阶段仅更新 LoRA 适配器参数，而冻结 VAE、文本编码器和 U-Net 主体权重。这样做使优化过程集中于风格适配而非底模重建，既降低了训练成本，也减少了样本规模有限时发生过拟合崩坏的风险。为了保证训练过程稳定，系统同时引入梯度裁剪、阶段性保存和最佳损失记录等机制，使实验既可中断恢复，也便于比较不同训练阶段对应的生成结果。",
        "需要指出的是，扩散损失的下降仅说明模型在噪声预测意义上更贴近训练样本分布，并不必然意味着主观风格更优。因此，训练优化流程从一开始就与图像对照和可视化报告模块配套设计，即每轮训练结束后都要通过统一推理与对照流程验证效果，而不是仅凭损失值判断训练是否成功。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.3.4 多底模与配置驱动实验设计", 3)
    for paragraph in [
        "为了使多轮实验具备更高复现性，系统采用配置驱动方式组织训练、推理、对照和视频扩展流程。换言之，每轮实验并不是通过手工修改脚本主体来完成，而是通过统一配置对象声明数据位置、底模名称、LoRA 超参数、推理参数和视频参数，再由实验调度脚本依次调用各模块。这种设计对论文研究尤为重要，因为它把“实验方案”从分散命令提升为可保存、可复核的结构化记录。",
        "在配置驱动框架下，Stable Diffusion 1.5、StorybookRedmond 和 Counterfeit-V3.0 可以在近似一致的实验流程中完成训练与推理，仅在底模先验和少数采样参数上做必要调整。这样一来，实验对比更能反映模型先验和 LoRA 学习之间的真实关系，而不是由不同脚本实现细节造成的额外差异。对于毕业设计而言，这种统一实验框架也显著降低了重复劳动，使研究重点能够集中在结果分析而非流程维护上。",
        "多底模实验设计还带来一个额外优势，即它使本课题能够从“LoRA 是否有效”进一步走向“在何种底模上更有效”。这一层比较对于理解当前生成效果为何存在差异、为何某些底模更接近目标动画气质具有直接价值，也为第四章的实验结果分析提供了方法前提。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.4 生成、对比与评估模块实现", 2)
    add_body(
        doc,
        "若没有稳定的生成、对照与评估模块，LoRA 训练即使完成也难以形成具有说服力的论文证据。因此，本文在模型训练之外专门实现了图像推理、批量对比、差异可视化、短视频原型生成和时序一致性评估等模块，使实验结果能够被系统观察、量化记录并直接转化为论文图表。"
    )

    add_heading(doc, "3.4.1 单图推理与批量对照生成", 3)
    for paragraph in [
        "单图推理模块的作用是对训练后权重进行快速验证。系统在加载预训练扩散模型后叠加 LoRA 权重，并在固定提示词、负向提示词、随机种子和采样参数的条件下输出样例图像。该过程既可用于训练后即时检查，也可用于挑选代表性场景观察风格迁移是否已经出现明显方向。为了避免不同轮次推理结果不可重复，系统会同时保存推理参数摘要，使同一组样例能够被后续精确复现。",
        "更重要的是，本文并未停留在单张样例展示上，而是额外实现了批量提示词对照模块。该模块针对统一的场景提示词集合，先用未加载 LoRA 的底模生成 baseline 图像，再在完全相同的种子与参数下加载 LoRA 生成对应结果。由于随机性已被最大限度控制，baseline 与 LoRA 之间的差异就更可以归因于 LoRA 学到的风格偏移本身。这种批量对照方式显著提升了实验结论的可靠性，也避免了只凭少量“挑图”得出片面判断。",
        "在系统实现上，批量对照结果会被统一整理为比较清单，记录提示词、图像路径和对应实验参数，为后续可视化脚本提供稳定输入接口。由此，图像生成模块不再只是输出图片，而是成为整个结果分析链路的前置环节。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.4.2 差异可视化与报告生成", 3)
    for paragraph in [
        "针对批量生成得到的 baseline 与 LoRA 图像，系统进一步实现了差异统计与可视化报告模块。该模块首先计算两组图像在平均像素差异、亮度、对比度、饱和度和边缘强度等方面的变化情况，再自动生成三联图、热力图和指标汇总图。其意义在于把“看起来变了”进一步转化为“在哪些视觉维度上发生了变化”，从而为后续结果分析提供更有层次的证据。",
        "与单纯给出一个总体分数相比，可视化报告的优势在于既能展示总体趋势，也能保留逐提示词差异。对于特定风格任务来说，这一点尤其重要，因为不同场景对风格 LoRA 的敏感程度并不一致。例如，包含复杂建筑、远景层次或高频纹理的场景往往更容易体现风格偏移，而空旷场景或语义较弱的提示词则可能变化较小。通过逐提示词绘图，系统能够帮助研究者定位哪些场景最能体现目标风格，哪些场景则暴露了模型仍需改进的部分。",
        "从论文写作角度看，差异可视化模块的价值还在于它直接提供了可用于第四章排版的图像资产，减少了人工整理图片和手工绘图的工作量。也就是说，系统在设计时已将“实验结果如何展示”纳入方法环节本身，而不是把它留到论文撰写阶段再单独处理。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.4.3 短视频原型生成", 3)
    for paragraph in [
        "在视频部分，本文没有直接训练完整视频扩散模型，而是采用递推式短视频原型实现方案。具体而言，系统首先通过文本到图像管线生成首帧，然后把上一帧作为图像到图像管线的输入，在保持提示词主体不变的前提下逐帧生成后续画面，从而构成一段短视频序列。该方案的优点是实现成本低、与已有图像 LoRA 兼容性强，能够在不额外引入庞大视频主干网络的前提下，初步观察风格能力能否向连续帧迁移。",
        "递推式方案本质上是一种原型验证手段，而不是严格意义上的视频生成底模训练。它更适合回答“图像阶段学到的风格是否会对连续帧产生影响”这一问题，而不适合被解读为已经解决了复杂运动建模和长序列稳定性问题。因此，本章在系统设计上将其明确定位为短视频原型模块：既承认其研究价值，也客观保留其技术边界。",
        "为了提高递推生成的连续性，系统在视频生成时固定基础随机种子、guidance scale、strength 和帧数等关键参数，并分别生成 baseline 视频和 LoRA 视频，保证两者可以进行一一对应比较。这样得到的视频序列既能用于定性观察，也能直接送入后续一致性指标计算模块。"
    ]:
        add_body(doc, paragraph)
    add_center_text(doc, "I_0 = G_txt2img(p, n, s),    I_t = G_img2img(I_{t-1}, p, n, s+t, α)    (3-2)")

    add_heading(doc, "3.4.4 时序一致性评估实现", 3)
    for paragraph in [
        "为评价递推式短视频原型的稳定性，系统设计了轻量级无参考时序一致性评估模块。该模块不依赖大型视频评价网络，而是直接基于相邻帧之间的像素变化、边缘变化和亮度波动构建三类指标。这一选择符合本科阶段实验条件：一方面，指标计算成本低、实现简单；另一方面，它们足以反映连续帧中是否存在明显闪烁、结构抖动或全局亮度漂移。",
        "设第 t 帧图像为 I_t，边缘图为 E_t，帧亮度均值为 Y_t，则本文采用的三个主要指标可表示为"
    ]:
        add_body(doc, paragraph)
    add_center_text(doc, "MAD = 1/(T-1) Σ mean(|I_t - I_{t-1}|)    (3-3)")
    add_center_text(doc, "MED = 1/(T-1) Σ mean(|E_t - E_{t-1}|)    (3-4)")
    add_center_text(doc, "LS = std({mean(Y_t)})    (3-5)")
    for paragraph in [
        "其中，MAD 用于描述相邻帧整体变化幅度，MED 用于描述边缘结构稳定性，LS 用于描述亮度闪烁程度。数值越低，通常意味着帧间过渡越平滑或波动越弱。虽然这组指标不能完全替代更复杂的视频质量评价体系，但对于当前短视频原型验证已足够实用，因为它们能够以统一标准比较 baseline 与 LoRA 视频在连续性上的相对变化。",
        "从实现链路看，视频一致性评估模块与批量视频生成模块相互衔接，输出结果可直接写入结构化报告。这不仅有助于后续章节展开定量分析，也使视频部分不再停留于“播放观感”的主观描述，而是具备了基础的数值支撑。"
    ]:
        add_body(doc, paragraph)

    add_heading(doc, "3.5 关键算法描述", 2)
    add_body(
        doc,
        "为进一步概括系统实现逻辑，本节从数据预处理、LoRA 风格学习和递推式视频生成三个方面给出关键算法描述。与具体代码实现相比，算法描述更加关注各阶段的输入、输出与核心步骤，有利于从方法层面对本章设计进行抽象。"
    )

    add_heading(doc, "3.5.1 图像预处理算法", 3)
    add_body(
        doc,
        "图像预处理算法的目标是在保持样本主体区域尽量完整的前提下，将原始风格样本变换为统一尺寸的训练输入，并同步导出训练所需的文本元数据与源样本映射。该算法以递归扫描、有效性校验、中心裁剪、固定比例划分和元数据导出为主线，强调输入规范化与结果可回溯。"
    )
    add_algorithm(
        doc,
        "算法3-1 图像预处理流程",
        [
            "递归扫描原始图像集合，校验文件是否可正常读取，剔除损坏样本。",
            "将每张有效图像统一转换为 RGB 格式，并依据短边长度裁剪中心正方形区域。",
            "把裁剪后的图像缩放到指定分辨率，形成统一尺寸的训练输入。",
            "读取与图像同名的文本描述，构建图文对应关系，并记录 caption 完整性。",
            "使用固定随机种子打乱样本顺序，按预设比例划分训练集与验证集。",
            "导出处理后图像、训练元数据、源样本映射和总体统计摘要。",
        ],
    )

    add_heading(doc, "3.5.2 LoRA 风格学习算法", 3)
    add_body(
        doc,
        "LoRA 风格学习算法以预训练扩散模型为基础，通过冻结主体参数并仅优化低秩适配器，完成特定风格统计分布的高效迁移。该算法的关键在于：一方面保留底模已有的场景构建能力，另一方面利用目标风格数据对注意力投影层进行局部重塑，从而在较低训练成本下获得可观测的风格偏移。"
    )
    add_algorithm(
        doc,
        "算法3-2 LoRA 风格学习流程",
        [
            "加载预训练扩散模型，并冻结 VAE、文本编码器与 U-Net 主体参数。",
            "在 U-Net 注意力投影层注入 LoRA 适配器，设定秩、学习率和训练步数等关键超参数。",
            "将图像编码为潜变量，将 caption 编码为文本条件表示，并采样随机时间步与高斯噪声。",
            "构造加噪潜变量并由 U-Net 预测噪声残差，按扩散损失计算误差。",
            "仅对 LoRA 参数执行反向传播与优化更新，同时进行梯度裁剪与阶段性保存。",
            "训练结束后输出 LoRA 权重、训练参数记录和最佳损失摘要，用于后续推理与对照分析。",
        ],
    )

    add_heading(doc, "3.5.3 递推式短视频生成算法", 3)
    add_body(
        doc,
        "递推式短视频生成算法的出发点是在不额外训练视频主干网络的条件下，复用图像风格 LoRA 构造连续帧。其基本策略是先生成首帧，再以前一帧为条件递推生成后一帧，借助图像到图像转换保持场景连续性，并通过统一参数控制使 baseline 与 LoRA 序列具备可比性。"
    )
    add_algorithm(
        doc,
        "算法3-3 递推式短视频生成流程",
        [
            "加载文本到图像与图像到图像两条生成管线，并按需要装载同一组 LoRA 权重。",
            "输入场景提示词、负向提示词和基础随机种子，生成首帧图像作为序列起点。",
            "将上一帧作为当前帧的条件输入，在固定 strength、steps 与 guidance scale 下递推生成后续帧。",
            "重复上述过程直到达到设定帧数，并保存帧序列与视频摘要信息。",
            "分别生成 baseline 序列与 LoRA 序列，为后续一致性指标统计提供成对输入。",
            "对生成序列执行 MAD、MED 和 LS 计算，输出时序一致性报告。",
        ],
    )

    add_heading(doc, "3.6 本章小结", 2)
    add_body(
        doc,
        "本章从系统实现角度对本文所采用的技术路线进行了完整说明。首先，围绕研究目标和现实约束，给出了以图像风格学习为核心、以短视频原型验证为扩展的总体方案，并对系统模块进行了清晰划分；其次，介绍了图像样本与视频片段的构建策略、预处理流程和可追溯性设计，说明数据层如何为后续训练与分析提供稳定基础；再次，阐述了基于 Stable Diffusion 系列模型的 LoRA 风格学习方法，包括底模选择、条件输入、注入策略、训练优化和配置驱动实验组织方式；最后，对图像推理、批量对照、可视化绘图、短视频生成原型以及时序一致性评估模块进行了实现层面的梳理，并通过关键算法描述概括了系统运行逻辑。上述设计共同构成了第四章实验与结果分析的实现前提，也说明本文的研究工作已经从方法设想落实为可复现的实验系统。"
    )

    doc.save(CH3_PATH)


def main() -> None:
    THESIS_DIR.mkdir(parents=True, exist_ok=True)
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    generate_flow_figure()
    generate_excalidraw_flow()
    build_chapter3()
    print(f"saved: {CH3_PATH}")
    print(f"saved: {FLOW_PNG}")
    print(f"saved: {FLOW_EXCALIDRAW}")


if __name__ == "__main__":
    main()
