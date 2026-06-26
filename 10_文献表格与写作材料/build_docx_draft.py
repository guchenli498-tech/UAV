from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path

ROOT = Path(r"D:\目标无人机轨迹追踪_文献整理")
OUT = ROOT / "10_文献表格与写作材料" / "多模态无人机3D跟踪_课程论文初稿.docx"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def style_doc(doc):
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11)
    sec.top_margin = Inches(1.0)
    sec.bottom_margin = Inches(1.0)
    sec.left_margin = Inches(1.0)
    sec.right_margin = Inches(1.0)

    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    normal.font.size = Pt(11)

    for name, size, bold, color in [
        ("Title", 20, True, RGBColor(0x1F, 0x1F, 0x1F)),
        ("Heading 1", 15, True, RGBColor(0x1F, 0x4E, 0x79)),
        ("Heading 2", 13, True, RGBColor(0x1F, 0x4E, 0x79)),
        ("Heading 3", 11, True, RGBColor(0x44, 0x44, 0x44)),
    ]:
        st = doc.styles[name]
        st.font.name = "Arial"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体" if "Heading" in name else "宋体")
        st.font.size = Pt(size)
        st.font.bold = bold
        st.font.color.rgb = color


def add_title(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("面向模态缺失场景的多模态无人机三维跟踪鲁棒性研究\n课程论文初稿")
    r.font.name = "Arial"
    r._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    r.font.size = Pt(18)
    r.font.bold = True

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = p2.add_run("基于现有综述、状态估计、多模态鲁棒融合与可解释性文献的阶段性整理")
    r2.font.name = "Arial"
    r2._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    r2.font.size = Pt(11)


def add_meta_table(doc):
    table = doc.add_table(rows=4, cols=2)
    table.style = "Table Grid"
    rows = [
        ("研究主题", "面向模态缺失场景的多模态无人机三维跟踪鲁棒性研究"),
        ("核心关键词", "多模态、三维跟踪、模态缺失、噪声、遮挡、可解释性、状态补偿"),
        ("当前文献基础", "已收集10篇核心论文，涵盖综述、复杂场景跟踪、状态估计、多模态融合和可解释性"),
        ("当前目标", "形成一版可继续扩展的课程论文初稿，为后续精读和补文献提供统一框架"),
    ]
    for i, (k, v) in enumerate(rows):
        table.cell(i, 0).text = k
        table.cell(i, 1).text = v
        set_cell_shading(table.cell(i, 0), "D9EAF7")


def add_par(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.35
    p.add_run(text)
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.25
        p.add_run(item)


doc = Document()
style_doc(doc)
add_title(doc)
add_meta_table(doc)

doc.add_heading("1. 研究背景与问题提出", level=1)
add_par(doc, "随着无人机在巡检、安防、搜救和环境监测等场景中的广泛应用，低空空域中的动态目标数量不断增加，如何对无人机进行稳定感知、连续跟踪和风险预警，已经成为低空监测领域的重要问题。仅依赖单帧检测或单一模态感知，往往难以满足真实系统对稳定性、实时性和鲁棒性的要求，因此研究视角逐渐从单模态检测扩展到检测与跟踪联合建模、多模态融合以及三维状态估计。")
add_par(doc, "本课题聚焦于“面向模态缺失场景的多模态无人机三维跟踪鲁棒性研究”。其中，“多模态”强调利用视觉、红外、雷达、RF或其他传感器的互补信息提升观测完整性；“三维跟踪”强调不仅要知道目标在图像中的位置，还要估计其在空间中的位置、速度和运动状态；“模态缺失场景”则强调系统在现实运行中必须能够面对某一模态失效、缺失或置信度下降的情况。")

doc.add_heading("2. 为什么要使用多模态", level=1)
add_par(doc, "使用多模态的根本原因，不是为了增加系统复杂度，而是因为单模态感知在真实场景中经常会失效。以可见光视觉为例，它在光照良好、背景简单的条件下往往表现较好，但在夜间、逆光、雾天、雨天、远距离和遮挡条件下容易出现漏检和误检。红外模态能够缓解部分光照问题，但在热背景复杂或目标热特征不明显时同样会退化。雷达或RF等模态可以补充距离或运动信息，但又会受到杂波、电磁环境和设备条件的影响。")
add_par(doc, "因此，多模态感知的价值在于：当某一模态不可靠时，其他模态可以提供补偿观测，使系统仍然能够维持稳定感知与跟踪。从课程论文角度看，这一部分的重点不在于简单罗列模态，而在于说明多模态的研究动机来自单模态失效的现实问题。Yan等人的被动传感器综述以及Wu等人的缺失模态综述都表明，多模态系统必须面对观测不完整这一现实条件，这也是本课题的切入点。")

doc.add_heading("3. 为什么这个任务具有研究必要性", level=1)
add_par(doc, "面向模态缺失场景的多模态无人机三维跟踪之所以必要，是因为真实部署条件从来不是理想状态。传感器会受到遮挡、噪声、雨雾、低照度、设备抖动、同步误差、短时掉线或信息质量退化等因素影响，导致某个模态输出变差，甚至完全不可用。如果研究只建立在“所有模态始终完整且高质量”的假设上，那么所得结论很难直接迁移到真实系统。")
add_par(doc, "对于无人机目标而言，这个问题更突出。无人机本身通常尺度小、运动快、出现位置不稳定，一旦某一模态短时失效，系统就很容易出现检测中断、状态漂移或轨迹断裂。因此，真正具有价值的研究问题不是“多模态能否提升平均性能”，而是“在模态不完整时，系统能否自适应降级运行，并继续保持鲁棒的三维跟踪能力”。")

doc.add_heading("4. 为什么三维跟踪比普通二维任务更难", level=1)
add_par(doc, "三维跟踪比普通二维检测或二维跟踪更难，首先在于目标状态维度显著增加。二维任务通常只需要在图像平面中给出目标位置，而三维跟踪还需要估计目标在空间中的位置、距离、速度以及轨迹变化。也就是说，系统不仅要“看见目标”，还要“理解目标在空间中的运动状态”。")
add_par(doc, "其次，三维跟踪往往依赖多源观测，而多模态之间存在时间同步、空间配准、坐标变换和量纲差异等问题。只要其中一个环节出现误差，就会直接影响三维状态估计结果。最后，在噪声增强、观测中断或遮挡场景下，二维任务的误差通常只影响单帧或局部片段，而在三维跟踪中，误差会继续传播到预测与更新环节，造成轨迹发散。因此，三维跟踪需要更强的状态补偿与滤波机制，这也是Ye和Zhang两篇状态估计论文对于本课题非常重要的原因。")

doc.add_heading("5. 无人机作为目标本身的难点", level=1)
add_par(doc, "无人机目标的特殊性，是本课题必须单独讨论的一部分。首先，无人机在地面对空视觉或红外场景中往往表现为小目标，远距离条件下目标像素极少，外观纹理不完整，难以提取稳定判别特征。其次，无人机机动性强，速度和方向变化快，使得时序预测和目标关联更困难。再次，无人机所处背景常常十分复杂，例如天空亮斑、云层、树梢、建筑边缘、飞鸟或噪声点，都可能与目标混淆。")
add_par(doc, "这些难点意味着，无人机任务天然比普通地面目标检测和跟踪更容易受到噪声、遮挡和观测缺失的影响。Yasmeen等人的综述和ORTrack等工作都表明，遮挡和复杂背景并不是附加问题，而是无人机跟踪中的核心困难。")

doc.add_heading("6. 关键研究问题分析", level=1)
doc.add_heading("6.1 噪声场景", level=2)
add_par(doc, "噪声场景下，问题不只是图像变差，而是观测可靠性本身下降。对于视觉模态，噪声可能来自低照度、压缩、运动模糊和成像质量下降；对于雷达或被动测量模态，噪声会直接影响距离和速度估计。一旦噪声进入三维状态估计环节，误差会进一步传递到轨迹更新，因此噪声问题需要结合状态估计来分析，而不仅仅停留在检测层面。")

doc.add_heading("6.2 遮挡场景", level=2)
add_par(doc, "遮挡场景会导致目标部分或整体不可见。对于本来就很小的无人机目标，这种信息损失更加严重。单帧检测在遮挡下容易失败，而连续跟踪即使在短时内保持了目标，也可能因为外观信息严重缺失而出现漂移。对三维跟踪而言，遮挡还会引发状态更新不稳定的问题。因此，遮挡问题不仅是“看不见”，更是“看不见之后系统如何继续保持合理预测”。")

doc.add_heading("6.3 单个模态失效、缺失或置信度下降", level=2)
add_par(doc, "这是本课题最核心的问题之一。所谓模态缺失，既可能是某个传感器完全没有输出，也可能是虽然有输出，但其质量很差、置信度很低、不再适合被等权使用。此时，多模态系统不能继续假设所有模态都同等可靠，而需要根据当前观测质量动态调整融合权重，或者依靠剩余模态与历史状态维持跟踪。Wu等人的缺失模态综述表明，这一问题在多模态学习领域已被广泛认识，但在无人机三维跟踪场景中仍然具有明显研究空间。")

doc.add_heading("6.4 可解释性", level=2)
add_par(doc, "可解释性问题能够帮助我们回答：模型到底依赖了哪个模态、某个模态失效时为什么性能下降、融合模块学到的究竟是目标本体信息还是背景伪特征。对于鲁棒性研究而言，可解释性尤为重要，因为如果无法分析模型在失效场景中的决策依据，就很难证明性能提升是否真正源于合理融合而非偶然拟合。因此，在课程论文中加入可解释性部分，能够显著提升论证深度。")

doc.add_heading("7. 现有研究仍然存在的问题", level=1)
add_bullets(doc, [
    "许多方法默认所有模态始终可用，对缺失模态或低置信度模态缺乏显式处理机制。",
    "复杂场景方法往往只在遮挡或噪声某一个问题上优化，缺少把复杂场景与三维状态估计联合考虑的统一框架。",
    "视觉跟踪和状态估计研究常常分开推进，导致外观信息与动态信息的协同不足。",
    "多模态系统虽然提升了性能，但常常忽略同步、配准和部署成本带来的现实约束。",
    "可解释性研究在无人机方向仍然薄弱，很多方法只能给出性能提升，难以解释在模态失效场景下为何有效。"
])

doc.add_heading("8. 本课题可能的研究思路", level=1)
add_par(doc, "综合现有文献，可以将本课题的研究思路概括为：在多模态无人机三维跟踪框架中，引入面向模态缺失的自适应融合机制，并结合状态估计方法对短时失观测和噪声传播进行补偿。进一步地，可以考虑引入模态置信度建模，使系统能够根据当前观测质量动态选择更可靠的模态组合；同时结合可解释性分析，验证模型在复杂场景中究竟依赖了哪些信息。这样的研究路径既能够回应老师提出的噪声、遮挡、模态失效和可解释性四个问题，也能自然连接多模态融合与三维跟踪两条主线。")

doc.add_heading("9. 参考文献基础（第一轮）", level=1)
refs = [
    "Yan et al., UAV Detection and Tracking in Urban Environments Using Passive Sensors: A Survey, 2023.",
    "Yasmeen and Daescu, Recent Research Progress on Ground-to-Air Vision-Based Anti-UAV Detection and Tracking Methodologies: A Review, 2025.",
    "Wu et al., A Real-Time Robust Approach for Tracking UAVs in Infrared Videos, 2020.",
    "Ye et al., Cauchy Kernel AEKF UAV Target Tracking Radar, 2024.",
    "Zhang et al., ESKF UAV Target Tracking Passive Measurements, 2025.",
    "Wu et al., Deep Multimodal Learning with Missing Modality: A Survey, 2024.",
    "Bultmann et al., Real-Time Multi-Modal Semantic Fusion on UAVs, 2021.",
    "Lee et al., Multimodal Sensor Fusion with Differentiable Filters, 2020.",
    "Wu et al., ORTrack: Occlusion-Robust Vision Transformers for Real-Time UAV Tracking, 2025.",
    "Joshi et al., A Review on Explainability in Multimodal Deep Neural Nets, 2021."
]
for ref in refs:
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(2)
    p.add_run(ref)

doc.add_heading("10. 当前阶段性结论", level=1)
add_par(doc, "当前阶段的文献整理表明，面向模态缺失场景的多模态无人机三维跟踪研究具有明确的理论与应用价值。无人机目标天然具有小目标、远距离、快速机动、易遮挡和复杂背景等难点，导致单模态感知难以长期稳定工作；而三维跟踪不仅需要目标连续定位，还需要估计空间状态和运动轨迹，因此对状态补偿和跨模态融合提出了更高要求。即使引入多模态系统，真实场景中仍会出现噪声增强、遮挡加重、模态缺失以及置信度下降等问题，因此，研究能够在不完整观测条件下保持稳定性能的鲁棒多模态三维跟踪方法，仍然是一个尚未充分解决且值得深入探索的方向。")

OUT.parent.mkdir(parents=True, exist_ok=True)
doc.save(str(OUT))
print(OUT)
