from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path

ROOT = Path(r"D:\目标无人机轨迹追踪_文献整理")
OUT = ROOT / "10_文献表格与写作材料" / "无人机检测与多模态3D跟踪_综述总结稿.docx"


def set_font(run, west="Arial", east="宋体", size=11, bold=False):
    run.font.name = west
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east)
    run.font.size = Pt(size)
    run.font.bold = bold


def shade_cell(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def style_doc(doc):
    sec = doc.sections[0]
    sec.top_margin = Inches(1.0)
    sec.bottom_margin = Inches(1.0)
    sec.left_margin = Inches(1.0)
    sec.right_margin = Inches(1.0)

    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(11)

    for name, size, color in [
        ("Heading 1", 15, RGBColor(0x1F, 0x4E, 0x79)),
        ("Heading 2", 13, RGBColor(0x1F, 0x4E, 0x79)),
        ("Heading 3", 11, RGBColor(0x44, 0x44, 0x44)),
    ]:
        st = doc.styles[name]
        st.font.name = "Arial"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = color


def add_par(doc, text, bold=False):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.35
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    set_font(r, bold=bold)
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.line_spacing = 1.25
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(item)
        set_font(r)


def add_title(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("无人机检测与多模态三维跟踪方向综述总结稿")
    set_font(r, east="黑体", size=18, bold=True)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run("围绕检测综述、方法分类、复杂场景问题与后续研究 idea 的课程写作材料")
    set_font(r2, size=11)


def add_meta(doc):
    table = doc.add_table(rows=4, cols=2)
    table.style = "Table Grid"
    rows = [
        ("核心主题", "从无人机检测综述出发，过渡到多模态、状态补偿、遮挡和可解释性研究"),
        ("重点问题", "无人机为什么难检测；已有方法如何分类；问题为什么仍存在；什么时候需要什么模态"),
        ("重点 idea", "噪音泛化、Transformer + KF 状态补给、遮挡场景检测、单模态失效、可解释性"),
        ("主要参考", "Yasmeen 2025；Yan 2023；Wu 2024 Missing Modality Survey；Ye 2024；Zhang 2025；ORTrack 2025；Joshi 2021"),
    ]
    for i, (k, v) in enumerate(rows):
        table.cell(i, 0).text = k
        table.cell(i, 1).text = v
        shade_cell(table.cell(i, 0), "D9EAF7")


doc = Document()
style_doc(doc)
add_title(doc)
add_meta(doc)

doc.add_heading("1. 从一到两篇无人机检测综述出发：研究问题到底是什么", level=1)
add_par(doc, "如果从现有两篇最贴近主题的综述出发，最核心的入口文献是 Yasmeen and Daescu 2025，以及 Yan et al. 2023。前者更偏地面对空视觉检测与跟踪，后者更偏被动传感器与系统级监测。两篇文章共同说明：无人机相关研究并不只是纯粹的目标检测，而是逐步扩展到检测、跟踪、定位、状态估计和多模态协同的完整任务链。（来源：Yasmeen and Daescu, 2025；Yan et al., 2023）")
add_par(doc, "从研究问题看，Yasmeen and Daescu 2025 主要关心的是：在地面对空视觉场景中，如何发现并持续跟踪无人机。这里的“检测”不仅是回答某一帧里有没有目标，还涉及小目标、远距离、复杂背景、实时性以及遮挡后能否恢复的问题。也就是说，这篇综述虽然以检测为起点，但实际上已经把跟踪视为现实系统不可缺少的补充环节。（来源：Yasmeen and Daescu, 2025）")
add_par(doc, "Yan et al. 2023 则进一步把问题放大到城市环境和被动传感器系统中。该文指出，仅靠单一视觉模态往往难以稳定完成长期监测，因此实际系统会引入 RF、声学、视觉等多种传感器来完成检测、定位和跟踪。这说明“无人机检测”在应用上很难被理解为一个孤立的纯视觉分类或框选任务，而更像是完整监测系统中的一个起点。（来源：Yan et al., 2023）")
add_par(doc, "如果从结果出发总结现有无人机检测到底存在哪些问题，两篇综述给出的结论高度一致：第一，无人机通常是小目标，像素少、外观信息弱；第二，远距离和复杂背景会显著增加误检与漏检；第三，天气、夜间、逆光和噪声条件会使纯视觉方法退化；第四，实时性要求使得高精度和高速度很难同时兼顾；第五，单纯逐帧检测无法保证长期连续稳定，因此跟踪和状态补偿会不断被引入。（来源：Yasmeen and Daescu, 2025；Yan et al., 2023）")

doc.add_heading("2. 现有方法如何分类，以及为什么问题仍然存在", level=1)
add_par(doc, "现有方法可以至少从两个角度分类：技术角度和问题角度。技术角度通常包括 one-stage 和 two-stage 检测器、anchor-based 和 anchor-free 路线、轻量化模型、Transformer 和注意力机制、检测与跟踪协同、多模态融合以及状态估计方法。问题角度则更贴近你的作业要求，包括小目标、遮挡、噪声、恶劣天气、复杂背景、单模态失效和可解释性不足等。（来源：Yasmeen and Daescu, 2025；Wu et al., 2024）")
add_par(doc, "如果仅按技术分类，问题在于容易把论文写成“方法罗列”，看起来很全，但不容易解释为什么这些方法会被提出，也不容易说明为什么到今天问题仍然没有彻底解决。比如，注意力机制和 Transformer 往往强调全局关系和特征增强，能一定程度提升复杂场景下的检测或跟踪效果，但它们并没有天然解决观测缺失时的显式状态补给问题。因此，在严重遮挡、噪声很大或观测中断的情况下，仅靠更强的表征并不足以稳定恢复目标状态。（来源：ORTrack 2025；Lee et al., 2020；Ye et al., 2024）")
add_par(doc, "如果按问题角度分类，则更容易写出“为什么方法仍不够”。例如，遮挡问题之所以持续存在，不是因为没有人研究，而是因为无人机目标本身很小，一旦被部分遮挡，可用外观信息会迅速下降。ORTrack 2025 说明了专门做遮挡鲁棒建模确实能提升跟踪稳定性，但它仍然主要停留在视觉 2D 跟踪层面，对于多模态缺失和三维状态补偿并没有展开。（来源：Wu et al., 2025 ORTrack）")
add_par(doc, "类似地，噪声问题之所以持续存在，也不是因为没有去做数据增强或更强网络，而是因为噪声会同时作用于观测质量和状态估计过程。Ye 2024 和 Zhang 2025 这两篇状态估计工作都表明，一旦观测本身不稳定，误差就会在状态更新中进一步传播，因此仅提升特征提取能力并不足够，还需要显式滤波和状态补偿机制。（来源：Ye et al., 2024；Zhang et al., 2025）")
add_par(doc, "为什么检测到今天仍然必要，这一点也需要专门说明。跟踪虽然能提升跨帧连续性、缓解框抖动、帮助遮挡恢复，但它不能替代目标发现。新目标出现时仍然需要检测初始化；长时丢失后仍然需要再检测恢复；多目标场景下也需要检测为后续关联提供稳定观测。因此，检测不是已经被跟踪取代，而是成为后续跟踪、状态估计和多模态融合的基础观测入口。（来源：Yasmeen and Daescu, 2025）")

doc.add_heading("3. 检测、跟踪、状态补偿之间的关系", level=1)
add_par(doc, "从文献脉络看，检测、跟踪和状态估计不是相互替代的关系，而是逐层补充的关系。检测负责回答“目标有没有出现、出现在哪里”；跟踪负责回答“目标下一帧大概率在哪里、是否还是同一个目标”；状态估计进一步回答“目标在三维空间中的位置、速度和运动状态如何变化”。因此，如果课题进一步走向三维跟踪，就不能只停留在检测器或普通视觉跟踪器层面，而必须正视状态补给机制。（来源：Yasmeen and Daescu, 2025；Ye et al., 2024；Zhang et al., 2025）")
add_par(doc, "这一点也正好对应你提出的 idea：Transformer 缺乏状态补给机制，引入 KF。Lee et al. 2020 给出了很好的过渡思路，即多模态传感器融合不应该只是简单拼接特征，而应与动态状态建模一起设计。Ye 2024 与 Zhang 2025 进一步说明，在观测噪声大或被动测量不稳定时，显式滤波对于维持轨迹连续性非常关键。因此，如果你后续想提出“Transformer + KF/ESKF”类思路，在文献逻辑上是站得住的。（来源：Lee et al., 2020；Ye et al., 2024；Zhang et al., 2025）")

doc.add_heading("4. 天气、雷达、遮挡、摄像头、多模态信息：什么时候需要什么模态", level=1)
add_par(doc, "什么时候需要什么模态，是这份作业里非常重要的一部分。根据 Yan 2023 和 Yasmeen 2025，可以先建立一个基本判断：在白天、能见度较高、背景相对简单时，RGB 视觉往往仍然是首选，因为部署方便、成本低、信息直观；但在夜间、逆光、雾天、雨天、目标非常远或者目标像素极少时，纯视觉会明显退化，这时就更需要红外、雷达或其他辅助模态来提供补偿观测。（来源：Yan et al., 2023；Yasmeen and Daescu, 2025）")
add_par(doc, "如果任务更强调目标的运动状态和空间位置，例如三维轨迹估计、速度估计或长期稳定跟踪，那么雷达和状态估计方法的重要性会进一步提升。Ye 2024 和 Zhang 2025 都说明了：在噪声和不完整观测条件下，单纯依赖外观特征并不可靠，而距离、速度和动态模型可以作为更稳定的补偿信息来源。（来源：Ye et al., 2024；Zhang et al., 2025）")
add_par(doc, "如果重点问题是遮挡，那么多模态的意义又会变得更加突出。视觉遮挡会直接导致外观缺失，但其他模态可能仍然保留一部分观测能力。因此，多模态并不是“平时也许更强一点”的锦上添花，而是在遮挡、夜间、噪声增强和单模态失效场景下，为系统提供降级运行能力的必要机制。（来源：Wu et al., 2024 Missing Modality Survey；Yan et al., 2023；ORTrack 2025）")

doc.add_heading("5. 围绕你的 idea，可以怎么落成研究问题", level=1)
doc.add_heading("5.1 噪音场景与噪音泛化能力", level=2)
add_par(doc, "这个 idea 是成立的。噪音问题不能只理解为图像变差，而应理解为观测可靠性下降。视觉模态中的低照度、压缩、运动模糊会影响检测；雷达或被动测量中的观测噪声则会影响状态估计。Ye 2024 和 Zhang 2025 都可以用来支撑“噪声会沿状态更新继续传播”这个观点，因此你可以把噪音泛化能力写成“模型不仅要在干净数据上工作，还要在观测质量退化时维持稳定表现”。（来源：Ye et al., 2024；Zhang et al., 2025）")

doc.add_heading("5.2 Transformer 缺乏状态补给机制，引入 KF", level=2)
add_par(doc, "这个 idea 也很强，因为它不是简单换一个更大的网络，而是指出现有表征型方法的结构性缺口。Transformer 和注意力机制擅长增强特征关联和上下文建模，但它们通常不具备显式、可控的状态更新与误差传播机制。Lee 2020、Ye 2024 和 Zhang 2025 可以共同支撑这样一个论点：如果目标跟踪任务进入三维状态恢复层面，就需要考虑外观建模之外的状态补给机制，因此引入 KF/ESKF 一类方法具有明确文献动机。（来源：Lee et al., 2020；Ye et al., 2024；Zhang et al., 2025）")

doc.add_heading("5.3 做遮挡场景下的无人机检测", level=2)
add_par(doc, "这个 idea 非常适合写，因为它既贴合无人机目标本身的小目标特性，也容易和复杂场景问题对应。Yasmeen 2025 和 ORTrack 2025 可以一起说明：遮挡不是偶然问题，而是无人机视觉跟踪和检测中的核心挑战之一。你如果从“遮挡下纯视觉检测为什么容易失败”“跟踪为什么能缓解但不能彻底解决”“多模态和状态补偿能否进一步提升”这条线来写，会很清楚。（来源：Yasmeen and Daescu, 2025；Wu et al., 2025 ORTrack）")

doc.add_heading("5.4 单模态失效", level=2)
add_par(doc, "这是当前整条主线里最有研究价值的方向之一。Wu 2024 Missing Modality Survey 已经把这个问题从通用多模态学习角度讲清楚了：真实系统不能默认每个模态始终可用，必须考虑模态缺失、模态失效和置信度退化。因此，在无人机三维跟踪中引入“模态置信度建模”或“缺失模态下的自适应融合”具有很强的理论依据。（来源：Wu et al., 2024）")

doc.add_heading("5.5 可解释性", level=2)
add_par(doc, "可解释性不是附加项，而是能明显提升这篇作业深度的部分。Joshi 2021 说明，多模态系统不仅需要性能提升，还需要知道模型到底依赖了哪一模态、哪类特征，以及在失败时为什么失败。把可解释性放进你的总结里，能够帮助你把论文从“性能对比”提升到“机制分析”。（来源：Joshi et al., 2021）")

doc.add_heading("6. 可以直接写进文章的结论性表述", level=1)
add_bullets(doc, [
    "现有无人机检测研究已经从纯视觉检测扩展到跟踪辅助、多模态融合和状态估计，但小目标、远距离、复杂背景、恶劣天气和遮挡等问题仍未被彻底解决。（来源：Yasmeen and Daescu, 2025；Yan et al., 2023）",
    "按技术分类虽然可以梳理方法路线，但不足以解释问题为何持续存在；按问题分类更能揭示为什么噪声、遮挡、单模态失效和可解释性仍然是开放问题。（来源：Wu et al., 2024；ORTrack 2025）",
    "跟踪能够辅助检测提升连续性，但不能替代检测，因为目标发现、长时丢失后的恢复和多目标初始化仍依赖检测输入。（来源：Yasmeen and Daescu, 2025）",
    "如果任务进一步走向三维跟踪，单纯依赖更强的特征提取并不足够，还需要显式的状态补给和滤波机制。（来源：Lee et al., 2020；Ye et al., 2024；Zhang et al., 2025）",
    "多模态的根本价值不是追求更复杂的系统，而是在单模态退化、失效或缺失时，仍然维持鲁棒感知与跟踪能力。（来源：Yan et al., 2023；Wu et al., 2024）"
])

doc.add_heading("7. 参考文献（本文中已标注主要来源）", level=1)
refs = [
    "Yan, X., Fu, T., Lin, H., Xuan, F., Huang, Y., Cao, Y., Hu, H., and Liu, P. UAV Detection and Tracking in Urban Environments Using Passive Sensors: A Survey, 2023.",
    "Yasmeen, A., and Daescu, O. Recent Research Progress on Ground-to-Air Vision-Based Anti-UAV Detection and Tracking Methodologies: A Review, 2025.",
    "Wu et al. Deep Multimodal Learning with Missing Modality: A Survey, 2024.",
    "Wu et al. A Real-Time Robust Approach for Tracking UAVs in Infrared Videos, 2020.",
    "Wu et al. ORTrack: Occlusion-Robust Vision Transformers for Real-Time UAV Tracking, 2025.",
    "Lee et al. Multimodal Sensor Fusion with Differentiable Filters, 2020.",
    "Ye et al. Cauchy Kernel AEKF UAV Target Tracking Radar, 2024.",
    "Zhang et al. ESKF UAV Target Tracking Passive Measurements, 2025.",
    "Joshi et al. A Review on Explainability in Multimodal Deep Neural Nets, 2021."
]
for ref in refs:
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.2
    r = p.add_run(ref)
    set_font(r)

OUT.parent.mkdir(parents=True, exist_ok=True)
doc.save(str(OUT))
print(OUT)
