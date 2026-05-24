#!/usr/bin/env python3
from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt


THESIS_DIR = Path(__file__).resolve().parents[1] / "Thesis"
OUTPUT_DOCX = THESIS_DIR / "chapter2_theory.docx"
OUTPUT_REF = THESIS_DIR / "chapter2_reference_notes.md"


CHAPTER_TITLE = "2 相关理论与关键技术基础"


CHAPTER_CONTENT: list[tuple[str, int, list[str]]] = [
    (
        "2.1 扩散模型基本原理",
        2,
        [],
    ),
    (
        "2.1.1 前向扩散过程",
        3,
        [
            "扩散模型是一类通过“逐步加噪”和“逐步去噪”完成数据建模的生成模型。Ho 等人在 Denoising Diffusion Probabilistic Models 中将生成过程描述为两个方向相反的马尔可夫链：在前向扩散过程中，模型按照预先设定的噪声调度策略，向真实样本逐步注入高斯噪声，使原始数据从清晰图像逐渐演化为近似各向同性高斯分布；在反向过程中，再由神经网络学习从噪声中逐步恢复目标样本[1]。与传统 GAN 依赖对抗训练不同，扩散模型训练更稳定、模式覆盖能力更强，因此逐渐成为当前图像与视频生成任务的主流框架。",
            "在数学形式上，设原始样本为 x0，扩散模型通过一系列时间步 t=1,2,…,T 将样本逐步变换为 xt。每一步前向扩散都可以写成对上一时刻样本加入少量高斯噪声，因此随着时间步增加，样本中的语义结构与细节信息会被不断削弱，最终得到近似纯噪声的 xT[1]。这一过程本身不需要学习参数，它的主要作用在于把复杂的数据分布转化为更容易处理的噪声分布，从而为反向生成建立统一的概率路径。对于图像生成任务而言，前向扩散可以看作是一个从“有意义图像”到“无结构噪声”的连续退化过程。"
        ],
    ),
    (
        "2.1.2 反向去噪过程与训练目标",
        3,
        [
            "扩散模型真正需要学习的是反向去噪过程，即在给定当前噪声样本 xt 的条件下，预测其在上一时刻 xt-1 的分布，逐步将噪声恢复为符合目标数据分布的样本。由于直接建模完整的反向分布较为困难，DDPM 将其近似为高斯分布，并利用神经网络预测噪声项或等价变量，从而实现逐步去噪[1]。在实际训练中，常将目标简化为最小化模型预测噪声与真实噪声之间的均方误差，这种训练方式既能保持理论上的变分推断基础，又能显著提高实现效率。因此，在 Stable Diffusion 等后续模型中，扩散模型通常表现为一个“在不同时间步估计噪声”的条件生成器。",
            "在文本条件生成任务中，扩散模型还需要引入条件信息来控制生成方向。Classifier-Free Guidance 进一步提出，无需额外训练分类器，就可以通过同时学习有条件与无条件两个分支，在采样阶段对二者的预测结果进行线性组合，以在“样本多样性”和“语义一致性”之间取得平衡[2]。该方法已经成为现代文生图模型中的标准采样策略。对于本课题而言，提示词、负向提示词以及 guidance scale 等参数本质上都与这一引导机制密切相关，它决定了生成结果是更强调文本约束，还是保留更多底模的自由生成能力。"
        ],
    ),
    (
        "2.2 潜空间扩散模型与 Stable Diffusion",
        2,
        [],
    ),
    (
        "2.2.1 潜空间表示与 VAE 压缩机制",
        3,
        [
            "早期扩散模型大多直接在像素空间中进行加噪与去噪，这种方式虽然生成质量较高，但在高分辨率图像场景下会带来极高的显存和计算开销。Rombach 等人在 Latent Diffusion Models 中提出，将扩散过程从像素空间迁移到低维潜空间中进行，即先使用自编码器将图像压缩为更紧凑的潜变量表示，再在潜变量上完成扩散建模，最后通过解码器重建高分辨率图像[3]。这一思路使扩散模型首次在“细节保真”和“训练成本”之间取得了较好的平衡，也是 Stable Diffusion 系列模型能够在有限算力条件下广泛落地的关键原因。",
            "在潜空间扩散框架中，变分自编码器承担“感知压缩”和“图像重建”的任务。编码器负责把原始图像映射到低维潜变量 z，解码器则把生成得到的潜变量重新还原为可视图像[3]。由于潜空间在维度上远小于原始像素空间，模型在训练时不必直接处理冗余像素细节，而是集中学习更高层次的语义结构与纹理模式。对本课题而言，使用 Stable Diffusion v1.5 作为底模，本质上就是在继承 LDM 架构优势的基础上进行后续风格学习，因此理解潜空间建模机制，对于分析分辨率设置、显存占用和训练速度之间的关系具有重要意义。"
        ],
    ),
    (
        "2.2.2 U-Net 去噪网络与交叉注意力条件注入",
        3,
        [
            "在 Stable Diffusion 中，负责执行去噪任务的核心网络通常是 U-Net。U-Net 采用编码器—解码器对称结构，通过下采样逐步提取全局语义信息，再通过上采样逐步恢复空间分辨率，并借助跳跃连接将浅层细节与深层语义进行融合。扩散模型在每一个时间步都会把当前的潜变量、时间步嵌入以及文本条件共同输入 U-Net，使网络能够在不同噪声强度下学习如何恢复图像结构[3]。这种多尺度特征融合能力，使 U-Net 非常适合承担扩散去噪器的角色，也成为后续 LoRA 插入的主要位置。",
            "为了让文本提示词真正影响生成结果，LDM 在 U-Net 中引入了交叉注意力机制。文本编码器首先将提示词转换为一组语义嵌入向量，随后这些向量通过交叉注意力与图像潜变量特征发生交互，从而把语言信息注入到图像生成过程中[3]。这种设计的意义在于，模型不再只是无条件地从噪声恢复图像，而是可以在每个去噪阶段持续参考文本语义，逐步生成更符合提示词要求的结果。本课题中进行的吉卜力风格 LoRA 训练，本质上正是围绕这一条件生成框架展开：一方面保持底模原有的文本到图像映射能力，另一方面通过少量可训练参数改变注意力层对特定风格特征的响应。"
        ],
    ),
    (
        "2.3 LoRA 参数高效微调技术",
        2,
        [],
    ),
    (
        "2.3.1 LoRA 的基本原理",
        3,
        [
            "LoRA 是一种典型的参数高效微调方法，其核心思想是：在不直接更新原始大模型权重的前提下，用两个低秩矩阵来近似表示权重更新量。Hu 等人指出，许多大模型在下游任务适配时，真正有效的权重变化往往具有较低的“内在秩”，因此没有必要对全部参数进行全量更新[4]。基于这一认识，LoRA 将某一层的权重更新写为 ΔW=BA，其中 A 和 B 的秩远小于原始权重矩阵的维度，训练时只优化这两个小矩阵，而冻结底模原有参数。这样既能显著减少训练参数量，又不会改变原始模型的主体结构。",
            "LoRA 的优势主要体现在三个方面。首先，它大幅降低了显存需求与训练成本，使大模型在消费级显卡上的定制训练成为可能；其次，LoRA 训练得到的适配器文件体积较小，便于存储、切换和复用；最后，由于原始底模权重保持不变，多个不同风格或任务的 LoRA 可以在同一底模上独立训练并灵活加载[4]。对于毕业设计这类需要在有限周期内完成多轮实验验证的任务而言，LoRA 具有非常高的实用性。它使研究者能够把更多精力放在数据集选择、提示词设计、训练步数控制和风格效果分析上，而不必被全参数微调带来的高昂资源成本所限制。"
        ],
    ),
    (
        "2.3.2 LoRA 在扩散模型中的应用方式",
        3,
        [
            "虽然 LoRA 最初提出于大语言模型场景，但其思想同样适用于扩散模型中的线性映射层，尤其是自注意力层和交叉注意力层中的投影矩阵。对于 Stable Diffusion 一类模型而言，风格、主体特征以及文本响应能力在很大程度上都通过注意力机制进行组织，因此将 LoRA 注入到 query、key、value 或输出投影层，能够以较小代价改变模型对视觉风格特征和语义条件的表达方式[3][4]。目前社区中广泛采用的 SD-LoRA 方案，正是基于这一技术路线形成的。",
            "在本课题的实现中，LoRA 主要承担的是“特定风格适配器”的角色。训练时冻结底模的 VAE、文本编码器和大部分 U-Net 参数，仅对注入的低秩矩阵进行更新，使模型逐步学习目标风格数据中的颜色分布、画面纹理、场景构图与笔触特征。由于训练参数较少，研究者可以通过调节 rank、学习率、训练步数等超参数快速比较不同实验配置对生成结果的影响。进一步地，当 LoRA 与视频生成或结构控制模块结合时，它还可以作为一种可插拔的风格组件，与运动模块、ControlNet 等机制形成协同，这也是本课题后续视频阶段实验的重要理论基础。"
        ],
    ),
    (
        "2.4 视觉—语言预训练与数据标注技术",
        2,
        [],
    ),
    (
        "2.4.1 CLIP 模型",
        3,
        [
            "CLIP 是当前视觉—语言预训练领域的代表性工作之一。Radford 等人通过对大规模图文对数据进行对比学习，使图像编码器和文本编码器在同一嵌入空间中完成对齐，从而让模型能够学习“图像内容”与“自然语言描述”之间的对应关系[5]。与传统图像分类模型只面向固定类别不同，CLIP 利用自然语言作为监督信号，使视觉模型具备更强的开放词汇理解能力和跨任务迁移能力。这种能力对于生成模型尤其重要，因为文生图任务本身就依赖文本条件与视觉语义之间的有效对应。",
            "在扩散模型生态中，CLIP 的作用主要体现在两个方面。其一，它可以作为文本—图像一致性评估工具，用于衡量生成图像是否与给定提示词相匹配；其二，它也可以参与数据筛选、图文检索和风格样本组织，帮助提升训练数据的语义质量[5]。对于本课题而言，CLIP 相关思想有助于理解为什么高质量 caption 对 LoRA 风格训练如此重要：如果文本描述无法准确概括样本中的场景、主体和艺术风格特征，那么模型在学习时就难以建立稳定的“文本—图像”映射关系，最终会影响生成阶段的可控性与复现性。"
        ],
    ),
    (
        "2.4.2 BLIP 与 BLIP-2 自动标注机制",
        3,
        [
            "仅依靠原始互联网图文对进行训练，往往会受到数据噪声较多、标注不精确等问题影响。BLIP 提出通过“生成伪标题 + 过滤噪声样本”的方式，对大规模图文数据进行自举式改进，使模型兼具视觉理解与文本生成能力[6]。这一机制的价值在于，它不仅能完成图文检索、视觉问答等理解任务，还能进行图像描述生成，因此非常适合作为数据预处理阶段的自动 caption 工具。对于风格学习任务来说，BLIP 能够帮助研究者为样本补充更完整的场景、主体和风格描述，提高训练样本的文本质量。",
            "BLIP-2 进一步提出，在冻结视觉编码器与大语言模型的前提下，通过轻量级 Querying Transformer 桥接视觉特征与语言生成过程，从而用更低的训练代价获得较强的图文理解与生成能力[7]。相比端到端训练大规模视觉语言模型，BLIP-2 的实现方式更高效，也更适合在实际工程中作为自动标注模块使用。本课题前期的数据构建思路正与此类模型高度契合：通过自动生成 caption，再结合人工筛查和风格词修正，使训练数据不仅保留客观内容信息，还能突出诸如“手绘感”“动画电影风格”“暖色光影”等风格特征，为 LoRA 学习提供更明确的监督信号。"
        ],
    ),
    (
        "2.5 视频生成与时序建模技术",
        2,
        [],
    ),
    (
        "2.5.1 基于扩散模型的视频生成",
        3,
        [
            "视频生成可以看作是图像生成向时间维度的自然扩展，但其难点并不仅仅在于处理更多帧，而在于同时保证单帧质量和跨帧一致性。Video Diffusion Models 指出，视频扩散模型可以视为标准图像扩散架构在时空维度上的推广，通过在训练中联合利用图像与视频数据，不仅能够提升生成视频的清晰度与稳定性，还能降低小批量训练时梯度估计的方差，加快优化过程[8]。这说明视频生成并不是完全脱离图像生成而独立存在的任务，而是与图像扩散模型共享大量基础结构与学习机制。",
            "在具体实现层面，视频扩散模型通常需要在网络中显式建模时间维度信息，例如通过三维卷积、时空注意力或帧间特征交互模块，使模型能够感知相邻帧之间的运动变化与语义连续性[8]。如果仅仅把每一帧独立当作图像生成，虽然可以获得较好的单帧质量，但往往会在视频播放时出现闪烁、主体漂移和动作不连贯等问题。因此，时序一致性建模是视频生成区别于图像生成的关键所在。本课题之所以在图像风格 LoRA 之外继续关注视频阶段，就是希望在已有风格学习结果基础上，进一步分析风格表达与时间稳定性之间的协调关系。"
        ],
    ),
    (
        "2.5.2 AnimateDiff 运动模块",
        3,
        [
            "AnimateDiff 是近年来图像扩散模型向视频生成扩展的代表性方法之一。该方法的核心贡献在于提出了一种可插拔的运动模块，可以在不对每一个个性化图像模型分别进行视频微调的前提下，直接把已有的文本到图像模型“激活”为动画生成器[9]。其基本思想是：把外观和风格能力交给原有的图像扩散模型处理，把时间动态和运动先验交给单独训练的 motion module 负责。这样一来，研究者就可以在保留 LoRA、DreamBooth 等个性化外观能力的同时，引入统一的时间运动建模能力。",
            "AnimateDiff 还提出了 MotionLoRA，用于在较小成本下适配新的镜头类型或运动模式[9]。这一思路对本课题具有直接启发意义。因为本研究的重点并不是从零开始训练一个大规模视频基础模型，而是在 Stable Diffusion + LoRA 的图像风格学习框架上，进一步扩展到短视频生成验证。在这种情况下，采用“底模负责外观、附加模块负责运动”的解耦思路，比全量训练视频模型更符合本科毕业设计在时间和算力上的现实条件，也更容易形成可复现实验闭环。"
        ],
    ),
    (
        "2.6 可控生成与结构约束技术",
        2,
        [],
    ),
    (
        "2.6.1 ControlNet 条件控制机制",
        3,
        [
            "当生成任务不仅要求“像某种风格”，还要求“保持特定结构、姿态或布局”时，单纯依靠文本提示词和风格 LoRA 往往是不够的。ControlNet 针对这一问题提出，在冻结原有扩散模型主干的基础上，增加一组用于接收结构条件的控制分支，并通过零初始化卷积逐步学习如何把边缘、深度、分割图、人体姿态等条件稳定注入到生成过程中[10]。其优点在于既保留了大模型原有的强大生成能力，又能以较小成本增加外部结构约束，显著提升可控生成能力。",
            "对于视频风格生成任务而言，ControlNet 的意义主要体现在两个方面。第一，它能够在角色姿态、场景布局、镜头结构等方面提供更明确的条件约束，降低生成过程中的构图漂移；第二，它与 LoRA 之间具有天然互补关系，LoRA 更偏向纹理风格与视觉属性的学习，而 ControlNet 更偏向几何结构和空间布局的保持[10]。因此，在需要同时保证“画风接近目标风格”和“主体结构尽量稳定”的场景中，二者联合使用往往比单独依赖其中任意一种方法更有效。"
        ],
    ),
    (
        "2.6.2 风格保持与主体一致性问题",
        3,
        [
            "在特定风格视频生成任务中，风格保持与主体一致性是两个相互关联又彼此制约的目标。若过度强调风格迁移，模型可能会牺牲主体结构、动作合理性和跨帧稳定性；若过度强调结构一致性，则可能导致风格表达不足、画面趋于保守。AnimateDiff 和 ControlNet 等工作分别从时间运动建模与空间结构控制角度对这一问题提供了解法[9][10]。结合 LoRA 的参数高效微调能力，可以形成一种更加符合工程实践的组合式思路：以 LoRA 学习外观风格，以运动模块保证时序连贯，以结构控制模块维持主体姿态和场景布局。",
            "本课题的技术路线正是在这一理论认识基础上逐步展开的。前期先使用 Stable Diffusion 底模与 LoRA 进行图像风格学习，验证特定风格是否能够稳定注入；中期再通过批量推理、图像对比和可视化分析，评估 LoRA 对色彩、构图和风格强度的影响；后期则进一步扩展到视频阶段，考察在加入时序建模与结构控制后，能否在保持画风相似性的同时获得更平滑的动作表现和更稳定的主体特征。由此可见，风格保持与一致性控制并不是彼此孤立的模块，而是构成特定风格视频生成系统的两条主线。"
        ],
    ),
    (
        "2.7 本章小结",
        2,
        [
            "本章围绕本课题所涉及的核心理论与关键技术进行了系统梳理。首先介绍了扩散模型的基本原理以及条件引导机制，明确了当前文生图生成任务的概率建模基础；其次分析了潜空间扩散模型和 Stable Diffusion 的网络结构，说明了其在高分辨率生成与可控条件注入方面的优势；随后重点阐述了 LoRA 参数高效微调技术及其在扩散模型中的应用方式，解释了本课题为何能够在有限算力条件下完成风格学习实验；最后，从 CLIP/BLIP 数据标注、视频扩散、AnimateDiff 以及 ControlNet 等角度，说明了本研究在数据构建、视频扩展与结构控制方面所依赖的关键技术。上述理论为后续模型设计、实验实施和结果分析提供了必要支撑。"
        ],
    ),
]


REFERENCE_NOTES = """# 第二章参考文献建议

以下编号与 `chapter2_theory.docx` 中的引文标号对应，可在全文“参考文献”部分继续按学校格式整理。

[1] Ho, J., Jain, A., & Abbeel, P. Denoising Diffusion Probabilistic Models. arXiv:2006.11239, 2020.
Link: https://arxiv.org/abs/2006.11239

[2] Ho, J., & Salimans, T. Classifier-Free Diffusion Guidance. arXiv:2207.12598, 2022.
Link: https://arxiv.org/abs/2207.12598

[3] Rombach, R., Blattmann, A., Lorenz, D., Esser, P., & Ommer, B. High-Resolution Image Synthesis with Latent Diffusion Models. arXiv:2112.10752, 2021.
Link: https://arxiv.org/abs/2112.10752

[4] Hu, E. J., Shen, Y., Wallis, P., et al. LoRA: Low-Rank Adaptation of Large Language Models. arXiv:2106.09685, 2021.
Link: https://arxiv.org/abs/2106.09685

[5] Radford, A., Kim, J. W., Hallacy, C., et al. Learning Transferable Visual Models From Natural Language Supervision. arXiv:2103.00020, 2021.
Link: https://arxiv.org/abs/2103.00020

[6] Li, J., Li, D., Xiong, C., & Hoi, S. BLIP: Bootstrapping Language-Image Pre-training for Unified Vision-Language Understanding and Generation. arXiv:2201.12086, 2022.
Link: https://arxiv.org/abs/2201.12086

[7] Li, J., Li, D., Savarese, S., & Hoi, S. BLIP-2: Bootstrapping Language-Image Pre-training with Frozen Image Encoders and Large Language Models. arXiv:2301.12597, 2023.
Link: https://arxiv.org/abs/2301.12597

[8] Ho, J., Salimans, T., Gritsenko, A., et al. Video Diffusion Models. arXiv:2204.03458, 2022.
Link: https://arxiv.org/abs/2204.03458

[9] Guo, Y., Yang, C., Rao, A., et al. AnimateDiff: Animate Your Personalized Text-to-Image Diffusion Models without Specific Tuning. arXiv:2307.04725, 2023.
Link: https://arxiv.org/abs/2307.04725

[10] Zhang, L., Rao, A., & Agrawala, M. Adding Conditional Control to Text-to-Image Diffusion Models. arXiv:2302.05543, 2023.
Link: https://arxiv.org/abs/2302.05543
"""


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
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("武汉大学本科毕业论文（设计）")
    set_run_font(run, "Times New Roman", "宋体", Pt(10.5))

    footer = section.footer
    for p in footer.paragraphs:
        p.clear()
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_number(p)
    for run in p.runs:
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


def main() -> None:
    THESIS_DIR.mkdir(parents=True, exist_ok=True)

    doc = Document()
    configure_section(doc.sections[0])
    add_title(doc, CHAPTER_TITLE)

    for heading, level, paragraphs in CHAPTER_CONTENT:
        add_heading(doc, heading, level)
        for text in paragraphs:
            add_body(doc, text)

    doc.save(OUTPUT_DOCX)
    OUTPUT_REF.write_text(REFERENCE_NOTES, encoding="utf-8")
    print(f"saved docx: {OUTPUT_DOCX}")
    print(f"saved refs: {OUTPUT_REF}")


if __name__ == "__main__":
    main()
