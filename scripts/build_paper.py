"""Build the course paper as a styled DOCX from the saved inference manifest."""

from __future__ import annotations

import json
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "results" / "manifest.json"
OUTPUT = ROOT / "deliverables" / "FashionLens_课程论文.docx"

TITLE = "FashionLens：基于预训练模型的时尚图像目标检测与\n语义分割演示系统"

REFERENCES = [
    "叶少萍. 基于双重上下文和类间关联的服装解析[D]. 上海: 东华大学, 2022.",
    "田萱, 王亮, 丁琪. 基于深度学习的图像语义分割方法综述[J]. 软件学报, 2019, 30(2): 440-468. DOI: 10.13328/j.cnki.jos.005659.",
    "黄健, 张钢. 深度卷积神经网络的目标检测算法综述[J]. 计算机工程与应用, 2020, 56(17): 12-23.",
    "陈友三, 潘少芹, 马燕红. 基于Faster R-CNN模型的女西装领型识别[J]. 上海纺织科技, 2025, 53(8): 44-47. DOI: 10.16549/j.cnki.issn.1001-2044.2025.08.008.",
    "姜枫, 顾庆, 郝慧珍, 李娜, 郭延文, 陈道蓄. 基于内容的图像分割方法综述[J]. 软件学报, 2017, 28(1): 160-183. DOI: 10.13328/j.cnki.jos.005136.",
    "严毅, 邓超, 李琳, 朱凌坤, 叶彪. 深度学习背景下的图像语义分割方法综述[J]. 中国图象图形学报, 2023, 28(11): 3342-3362.",
]


def set_run_font(run, name="宋体", size=10.5, bold=False, color=None):
    run.font.name = "Times New Roman"
    r_fonts = run._element.get_or_add_rPr().rFonts
    r_fonts.set(qn("w:ascii"), "Times New Roman")
    r_fonts.set(qn("w:hAnsi"), "Times New Roman")
    r_fonts.set(qn("w:eastAsia"), name)
    for attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        r_fonts.attrib.pop(qn(f"w:{attribute}"), None)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
        color_element = run._element.get_or_add_rPr().find(qn("w:color"))
        for attribute in ("themeColor", "themeTint", "themeShade"):
            color_element.attrib.pop(qn(f"w:{attribute}"), None)


def clear_theme_fonts(style):
    r_fonts = style._element.rPr.rFonts
    for attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        r_fonts.attrib.pop(qn(f"w:{attribute}"), None)


def shade(cell, fill):
    properties = cell._tc.get_or_add_tcPr()
    shading = properties.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        properties.append(shading)
    shading.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=90, start=100, bottom=90, end=100):
    properties = cell._tc.get_or_add_tcPr()
    margins = properties.first_child_found_in("w:tcMar")
    if margins is None:
        margins = OxmlElement("w:tcMar")
        properties.append(margins)
    for tag, value in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = margins.find(qn(f"w:{tag}"))
        if node is None:
            node = OxmlElement(f"w:{tag}")
            margins.append(node)
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def add_page_number(paragraph):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    value = OxmlElement("w:t")
    value.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for node in (begin, instruction, separate, value, end):
        run._r.append(node)
    set_run_font(run, "Times New Roman", 9, color="666666")


def configure_document(document):
    section = document.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.3)
    section.left_margin = Cm(2.8)
    section.right_margin = Cm(2.6)
    section.header_distance = Cm(1.2)
    section.footer_distance = Cm(1.2)

    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    clear_theme_fonts(normal)
    normal.font.size = Pt(10.5)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.first_line_indent = Pt(21)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    heading = document.styles["Heading 1"]
    heading.font.name = "Times New Roman"
    heading._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    heading.font.size = Pt(14)
    heading.font.bold = True
    heading.font.color.rgb = RGBColor(0, 0, 0)
    clear_theme_fonts(heading)
    heading.paragraph_format.space_before = Pt(13)
    heading.paragraph_format.space_after = Pt(6)
    heading.paragraph_format.keep_with_next = True
    heading.paragraph_format.first_line_indent = Pt(0)

    subheading = document.styles["Heading 2"]
    subheading.font.name = "Times New Roman"
    subheading._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    subheading.font.size = Pt(13)
    subheading.font.bold = True
    subheading.font.color.rgb = RGBColor(0, 0, 0)
    clear_theme_fonts(subheading)
    subheading.paragraph_format.space_before = Pt(8)
    subheading.paragraph_format.space_after = Pt(4)
    subheading.paragraph_format.keep_with_next = True
    subheading.paragraph_format.first_line_indent = Pt(0)

    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = header.add_run("武汉纺织大学《时尚智能》课程论文  ·  FashionLens")
    set_run_font(run, "宋体", 9, color="6B7280")
    add_page_number(section.footer.paragraphs[0])


def para(document, text, *, indent=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, bold_lead=None):
    paragraph = document.add_paragraph()
    paragraph.alignment = align
    if not indent:
        paragraph.paragraph_format.first_line_indent = Pt(0)
    if bold_lead and text.startswith(bold_lead):
        lead = paragraph.add_run(bold_lead)
        set_run_font(lead, bold=True)
        rest = paragraph.add_run(text[len(bold_lead) :])
        set_run_font(rest)
    else:
        set_run_font(paragraph.add_run(text))
    return paragraph


def heading(document, text):
    level = 2 if re.match(r"^\d+\.\d+\s", text) else 1
    paragraph = document.add_heading(text, level=level)
    for run in paragraph.runs:
        set_run_font(
            run,
            "黑体",
            14 if level == 1 else 13,
            True,
            "000000",
        )
    return paragraph


def caption(document, text, keep_with_next=False):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.space_before = Pt(3)
    paragraph.paragraph_format.space_after = Pt(8)
    paragraph.paragraph_format.keep_with_next = keep_with_next
    run = paragraph.add_run(text)
    set_run_font(run, "宋体", 10.5, color="4B5563")


def picture(document, relative_path, caption_text, width_cm=15.2):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.keep_with_next = True
    paragraph.add_run().add_picture(str(ROOT / relative_path), width=Cm(width_cm))
    caption(document, caption_text)


def results_table(document, items):
    caption(document, "表1  五张示例图的真实推理结果（CPU，置信度阈值0.55）", keep_with_next=True)
    table = document.add_table(rows=1, cols=6)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = [Cm(3.0), Cm(4.2), Cm(2.0), Cm(2.0), Cm(2.1), Cm(2.1)]
    headers = ["图像", "保留的目标（置信度）", "ROI内类别", "ROI覆盖", "检测/ms", "分割/ms"]
    for index, (cell, label) in enumerate(zip(table.rows[0].cells, headers, strict=True)):
        shade(cell, "000000")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        cell.width = widths[index]
        set_cell_margins(cell)
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Pt(0)
        set_run_font(paragraph.add_run(label), "宋体", 9, True, "FFFFFF")
    for row_index, item in enumerate(items):
        cells = table.add_row().cells
        targets = "；".join(
            f"{entry['label']} {entry['score']:.2f}" for entry in item["detections"]
        ) or "无"
        classes = "、".join(item["detected_semantic_classes"]) or "无"
        readable_names = [
            "图1 秀场造型",
            "图2 秀场造型",
            "图3 室内造型",
            "图4 户外裙装",
            "图5 男装西装",
        ]
        values = [
            readable_names[row_index],
            targets,
            classes,
            f"{item['roi_coverage'] * 100:.1f}%",
            f"{item['detection_ms']:.0f}",
            f"{item['segmentation_ms']:.0f}",
        ]
        if row_index % 2:
            for cell in cells:
                shade(cell, "F3F6F8")
        for index, (cell, value) in enumerate(zip(cells, values, strict=True)):
            cell.width = widths[index]
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell)
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.first_line_indent = Pt(0)
            paragraph.alignment = (
                WD_ALIGN_PARAGRAPH.LEFT if index == 1 else WD_ALIGN_PARAGRAPH.CENTER
            )
            set_run_font(paragraph.add_run(value), "宋体", 8.5)
    for row in table.rows:
        row_properties = row._tr.get_or_add_trPr()
        row_properties.append(OxmlElement("w:cantSplit"))


def target_text(item):
    if not item["detections"]:
        return "没有检出达到阈值的目标"
    return "、".join(
        f"{entry['label']}（{entry['score']:.2f}）" for entry in item["detections"]
    )


def build():
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    items = manifest["items"]
    if len(items) != 5:
        raise ValueError(f"Expected five evaluated images, found {len(items)}")
    verification = json.loads(
        (ROOT / "results" / "verification.json").read_text(encoding="utf-8")
    )
    tests_passed = int(verification["unit_tests"]["passed"])
    document = Document()
    configure_document(document)
    core = document.core_properties
    core.title = TITLE.replace("\n", "")
    core.subject = "《时尚智能》课程论文"
    core.author = "栾志伟"
    core.keywords = "时尚智能; 目标检测; 语义分割; Faster R-CNN; DeepLabV3"

    # Cover
    for _ in range(3):
        document.add_paragraph()
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    set_run_font(p.add_run("武汉纺织大学"), "黑体", 18, True, "000000")
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    set_run_font(p.add_run("《时尚智能》课程论文"), "宋体", 16, True)
    document.add_paragraph()
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.line_spacing = 1.35
    set_run_font(p.add_run(TITLE), "黑体", 18, True, "000000")
    for _ in range(5):
        document.add_paragraph()
    for line in ("学生姓名：栾志伟", "课程名称：时尚智能", "完成日期：2026年12月21日", "项目仓库：github.com/weiki19/fashionlens-fashion-vision-demo"):
        p = document.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Pt(0)
        set_run_font(p.add_run(line), "宋体", 12)
    document.add_page_break()

    # Title and abstract
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_after = Pt(14)
    set_run_font(p.add_run(TITLE), "黑体", 18, True, "000000")
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    set_run_font(p.add_run("栾志伟"), "宋体", 12)
    heading(document, "摘要")
    avg_det = sum(item["detection_ms"] for item in items) / len(items)
    avg_seg = sum(item["segmentation_ms"] for item in items) / len(items)
    first_main_score = items[0]["detections"][0]["score"]
    first_edge_score = items[0]["detections"][1]["score"]
    second_person_score = items[1]["detections"][0]["score"]
    outdoor_person_score = items[3]["detections"][0]["score"]
    menswear_scores = {
        entry["label"]: entry["score"] for entry in items[4]["detections"]
    }
    first_roi_coverage = items[0]["roi_coverage"] * 100
    abstract = (
        "针对时尚图像课程演示中“看得见目标、说得清依据、能够重复运行”的需要，本文设计并实现了"
        " FashionLens 预训练视觉演示系统。系统分别调用 torchvision 提供的 Faster R-CNN（ResNet-50+FPN）"
        " 与 DeepLabV3（ResNet-50），前者定位人物、背包、雨伞、手提包、领带和行李箱，后者给出逐像素的通用"
        "语义类别；随后以检测框并集构成感兴趣区域，将区域外的语义掩码置为背景，并输出包含原图、检测、"
        "语义预测和 ROI 约束可视化结果的四联图。本文说明了教材示例中的通用预训练模型与专用服装解析之间的差别，"
        f"记录了五张公开授权时尚图像在 CPU 上的真实推理：平均检测耗时 {avg_det:.1f} ms，平均分割耗时"
        f" {avg_seg:.1f} ms。结果表明，该流程能够形成直观、可解释且可复现的课程演示，但通用权重不能替代"
        "细粒度服装类别标注和专用模型训练。全部代码、依赖、示例输入、实际输出和开发记录均保存在公开仓库。"
    )
    para(document, abstract)
    para(document, "关键词：时尚智能；目标检测；语义分割；Faster R-CNN；DeepLabV3", indent=False, bold_lead="关键词：")

    heading(document, "1 引言")
    para(
        document,
        "时尚智能把计算机视觉从“识别一张图属于什么类别”推进到“理解人穿着什么、物件位于何处以及各部分如何组成造型”。"
        "课程第3章把相关任务划分为服装检测、服装解析、服装属性预测和时尚检索等方向，并给出目标检测与服装解析的"
        "PyTorch 示例。叶少萍指出，服装解析的关键是把服装图像分割成多个部分，并为像素分配服装类别或背景；上下文"
        "信息与类别之间的关联会直接影响细粒度解析质量[1]。这说明“框出人物”与“逐像素理解衣物”并不是同一个任务，"
        "工程演示首先应准确说明每个模型实际承担了什么。"
    )
    para(
        document,
        "课程要求以预训练 Faster R-CNN 和 DeepLabV3 组成可运行系统。若只展示模型名称或静态截图，容易出现两个问题："
        "一是把通用 COCO 类别误写成衬衫、裤子等专用服装类；二是把两个独立预测简单叠在一起，却无法说明检测结果如何"
        "影响分割展示。本文选题“FashionLens：基于预训练模型的时尚图像目标检测与语义分割演示系统”正是围绕这两个"
        "问题展开：保留课程推荐的模型与低门槛演示方式，同时明确模型边界，并增加“检测框并集限制掩码显示范围”的"
        f"输出后处理环节。本文的主要工作包括：实现一套命令行可复现流程；建立 {tests_passed} 项不依赖权重下载的单元测试；使用五张有明确"
        "开放许可的时尚图片生成真实结果；从检测、分割、速度、遮挡与类别边界等方面分析系统表现。"
    )

    heading(document, "2 相关技术介绍")
    heading(document, "2.1 时尚检测与服装解析的任务边界")
    para(
        document,
        "服装检测回答“目标在哪里、属于什么粗粒度类别”，典型输出是矩形边界框、类别标签与置信度；服装解析回答"
        "“每个像素属于哪一类服饰”，输出应为与输入对齐的语义标签图。前者便于定位与计数，后者便于形成轮廓、部件"
        "和搭配描述。专用服装解析通常需要上衣、外套、裤子、裙子、鞋、包等人工标注掩码，类别不平衡、姿态变化和"
        "遮挡都会增加难度[1]。本系统使用通用 Detection 与 Segmentation 权重，能够验证流程和课程原理，却没有用"
        " Fashionpedia、DeepFashion2 或自建服装掩码数据训练。因此本文严格使用“语义分割”描述 DeepLabV3 输出，"
        "并将细粒度服装解析列为局限和后续工作。"
    )
    heading(document, "2.2 Faster R-CNN 的两阶段检测原理")
    para(
        document,
        "黄健、张钢把深度卷积检测器概括为基于候选区域与基于回归的两类，两阶段方法先生成可能包含目标的候选区域，"
        "再进行类别判定和边界框修正[3]。Faster R-CNN 的典型结构包括 ResNet 等卷积主干、特征金字塔网络、区域建议"
        "网络、RoI 特征提取以及分类和回归分支：主干把图像变为多尺度特征图；区域建议网络在特征位置上预测前景概率"
        "与框偏移，并通过非极大值抑制减少重叠建议；RoI 分支把候选区域映射到固定尺寸特征，同时输出类别分布和更精细"
        "的位置修正。torchvision 的 fasterrcnn_resnet50_fpn 使用 ResNet-50 与 FPN，并提供在 COCO 上训练的通用"
        "权重。FashionLens 直接使用该预训练推理器，筛选六类与穿搭主体有关的输出，而不在本课程中重新训练。"
    )
    para(
        document,
        "通用检测器对时尚任务仍有应用价值。陈友三等以 Faster R-CNN 识别平驳领、戗驳领、青果领和无领四类女西装"
        "领型，在自建 Blazer6480 数据上报告召回率 73.8%、平均精度 73.5% 和精确度 62.1%[4]。该实验说明两点："
        "一方面，Faster R-CNN 的定位结构可以迁移到服装细节；另一方面，服装细分效果依赖专门数据与训练。COCO 权重"
        "可以检出 person、handbag、tie 等通用类别，却不能直接给出领型或“红色衬衫”等属性，这正是本文需要披露"
        "的能力边界。"
    )
    heading(document, "2.3 DeepLabV3 的语义分割原理")
    para(
        document,
        "语义分割与一般分类的区别在于预测单位从整图变成一个像素。姜枫等把基于内容的图像分割归纳为图论、像素聚类"
        "与语义分割等方法，并强调公共数据集和评价标准对比较不同算法的重要性[5]。田萱等进一步把深度语义分割分为"
        "区域分类与像素分类，并把像素分类细分为全监督、弱监督等路线，总结了 FCN、卷积结构优化、编码器—解码器、"
        "特征融合与条件概率模型等代表性方法[2]。这些综述说明语义分割既有统一的像素预测形式，也有不同的上下文"
        "建模方式。"
    )
    para(
        document,
        "DeepLab 系列以空洞卷积和空间金字塔池化扩大感受野。FashionLens 调用的 DeepLabV3 使用 ResNet-50 主干，"
        "在深层特征上通过空洞率不同的并行卷积和全局平均池化汇集多尺度上下文，生成每个位置的类别得分，再把低分辨率"
        "输出恢复到输入尺寸并逐像素取最大类别。严毅等的综述讨论了不同分割网络在精度、速度与硬件条件下的取舍，"
        "并把 DeepLab 系列视为兼顾性能的代表性路线之一[6]。需要注意，本文使用的是 torchvision 的通用 DeepLabV3"
        "  weights，而非在服装掩码上微调的解析器；其预测图中的 person 代表人物区域，不会自动拆成 T 恤、外套、裤子"
        "和鞋。"
    )
    heading(document, "2.4 两个模型的互补关系")
    para(
        document,
        "检测框提供离散的实例位置和可读类别，语义掩码提供较连续的像素区域，两者粒度不同。FashionLens 不把两个"
        "结果拼接成新的训练模型，而是在输出层建立约束：检测器先提出与时尚主体有关的高置信度区域，分割器只在框并集"
        "内显示非背景类别。该设计有清楚的因果解释，能够减少远处背景的彩色伪影，也保留了原始语义预测作为对照。"
        "它的局限同样明确：如果检测器漏掉某个人或手提包，对应区域会被约束为背景；如果框过大，框内原本属于背景"
        "的误分割仍可能出现。因此该输出后处理改善的是任务聚焦与解释清晰度，并不新增训练类别、提高模型精度或改变"
        "原始 logits。"
    )

    heading(document, "3 系统实现")
    heading(document, "3.1 需求与总体架构")
    para(
        document,
        "课程要求输入一张时尚图片后输出带检测框和服装分割结果的图片，并至少提供 README、可运行 Python 代码、"
        " requirements、若干测试图片及结果图片。FashionLens 将这些要求落实为一个可安装的 Python 包、一个命令行"
        "入口和一套可重复运行的脚本。流程如图1所示：读取图像后进入 Faster R-CNN 与 DeepLabV3 两条分支；检测分支"
        "完成阈值与类别过滤，分割分支完成逐像素类别解码；检测框并集形成 ROI，区域外掩码归零；最后渲染四联图并"
        "写入 JSON 清单。"
    )
    picture(document, "docs/assets/architecture.png", "图1  FashionLens 系统推理流程与模块关系", 15.2)
    heading(document, "3.2 预训练模型、设备与预处理")
    para(
        document,
        "程序通过 torchvision.models.detection.fasterrcnn_resnet50_fpn 与"
        " torchvision.models.segmentation.deeplabv3_resnet50 加载官方权重枚举 DEFAULT，首次运行时自动下载，"
        "以后复用本地缓存。模型切换到 eval 模式并在 torch.inference_mode 下执行，避免保存梯度。输入统一转换为"
        " RGB；为控制 CPU 内存与延时，最长边超过上限时按等比缩放，本次把最长边限制为 960 像素。脚本自动选择 CUDA"
        " 或 CPU，也可显式指定设备。本文最终实验使用仓库虚拟环境中的 CPU 版 PyTorch 2.16.0 与 torchvision"
        " 0.29.2；机器虽配有 GPU，但论文只报告这次 CPU 构建的可复现实验，不把其他硬件结果混入计时。"
        "计时范围方面，检测耗时从调用 Faster R-CNN 开始，到原始检测输出复制回 CPU 并完成设备同步为止；"
        "分割耗时从调用 DeepLabV3 开始，包含 logits 双线性恢复到原图尺寸、逐像素 argmax、uint8 转换和回传 CPU，"
        "并同样完成设备同步。两项都不包含官方输入 transforms、目标过滤、嵌套框抑制、ROI 构造和 PNG 渲染，"
        "因此本文只把它们分别称为检测阶段与分割阶段耗时，不称为端到端总延时。",
        align=WD_ALIGN_PARAGRAPH.LEFT,
    )
    heading(document, "3.3 检测过滤、ROI 构造与掩码约束")
    para(
        document,
        "Faster R-CNN 的 COCO 类别表包含大量与时尚无关的物体。系统只保留 person、backpack、umbrella、handbag、"
        " tie 和 suitcase 六类，并要求置信度不低于 0.55。过滤函数同时检查标签索引、受支持类别、阈值与框的合法性，"
        "输出顺序稳定。为处理 Faster R-CNN 非极大值抑制后仍可能残留的嵌套框，程序再对同类别候选按置信度排序："
        "若低分框至少 85% 的面积落在已保留的高分框内，则视为重复；不同类别不互相抑制，因此人物框内的领带仍会"
        "保留。随后把全部保留框裁剪到图像范围并取并集，得到与原图同尺寸的布尔 ROI。语义掩码中的非背景"
        "像素仅在 ROI 内可见；区域外统一替换为 0。程序另外统计 ROI 面积占比、ROI 内非零像素数量及这些像素对应的"
        "类别名称，使图像结果带有可以复查的结构化记录。"
    )
    heading(document, "3.4 可视化、命令行与测试")
    para(
        document,
        "可视化模块使用固定色板生成输入图、检测图、原始语义预测图和 ROI 约束可视化图四个面板。检测框标签同时显示"
        "英文类别与两位小数置信度；掩码只给非背景像素着色，避免把整幅图覆盖成单一底色。命令行支持单图或目录，"
        "参数包括输出目录、设备、检测阈值、掩码透明度和最长边；每张输出图对应的记录写入 manifest.json，便于论文、"
        " PPT 和 README 使用同一份事实源。仓库把纯数组处理与模型加载分离，测试覆盖类别过滤、ROI 裁剪与并集、区域"
        "外归零、嵌套框抑制、权重自带变换、颜色映射、等比缩放、元数据缺项报错和 PNG 渲染。首轮测试暴露过滤函数"
        "曾把完整类别表当成允许标签表；首次真实推理又暴露输入缩放与归一化缺失；目视结果后还修正了嵌套重复框。"
        f"最终 {tests_passed} 项默认单元测试全部通过。"
    )

    heading(document, "4 演示结果与分析")
    heading(document, "4.1 实验设置")
    para(
        document,
        "示例集包含五张不同风格的公开授权图片：两张时装秀全身造型、一张室内街头造型、一张户外裙装与包袋造型、"
        "一张正面男装西装与领带造型。各图的作者、原始页面与许可证列在 examples/ATTRIBUTION.md；软件采用 MIT"
        " 许可证，第三方图片继续遵循各自许可。所有结果由同一次命令行批处理产生，配置为 CPU、最长边 960、"
        "检测阈值 0.55、掩码透明度 0.48。本文没有人工修图、替换检测框或补画掩码。"
    )
    heading(document, "4.2 定量结果与界面表现")
    para(
        document,
        f"表1给出五张图的实测记录。检测阶段平均耗时 {avg_det:.1f} ms，分割阶段平均耗时 {avg_seg:.1f} ms。"
        "这些数值只描述当前设备、输入尺寸和当次运行，不能作为模型在时尚数据集上的精度指标，也不能与 GPU 论文结果"
        "直接比较。ROI 覆盖表示保留检测框面积占全图的比例，数值越高并不代表分割越准确；它只用来说明约束作用区域"
        "大小。"
    )
    results_table(document, items)
    profile_notes = [
        "图2至图4分别选取秀场、包袋街头造型与男装领带造型作为代表。选择依据是造型风格、人物占幅与可能出现的"
        "配件类别不同，而不是只保留效果最好的样本。每个面板中，第三列展示未约束的完整语义预测，第四列展示经检测框"
        "并集限制后的约束可视化结果，因此可以直接看出 ROI 约束对背景伪彩的抑制。该步骤只改变显示范围，"
        "不改变原始 logits，也不代表模型精度发生变化。"
    ]
    para(document, profile_notes[0])
    picture(document, "results/01_runway_chromat_janine_fashionlens.png", "图2  秀场全身造型：检测框与人物掩码的 ROI 约束可视化", 14.8)
    picture(document, "results/04_street_outfit_bag_fashionlens.png", "图3  户外裙装与包袋造型：相近颜色和随身物件下的演示结果", 14.8)
    picture(document, "results/05_menswear_suit_tie_fashionlens.png", "图4  男装西装与领带造型：人物及服装配件的类别边界", 14.8)
    para(
        document,
        f"图2对应第一张秀场图。检测结果为 {target_text(items[0])}：主人物获得 {first_main_score:.2f} 的高分，"
        f"右侧边缘另一位只露出局部的人物获得 {first_edge_score:.2f}，两者不是包含关系，因此都被保留。"
        f"ROI 覆盖 {first_roi_coverage:.1f}%，说明主框已经占据大部分画面；"
        "框内语义除 person 外还出现 tvmonitor，反映现场显示屏被误分到人物框内。该例说明 ROI 能排除框外伪彩，"
        f"却不能修正大框内部的分割错误。第二张秀场图原先同时保留全身框与上身嵌套框，应用包含率规则后只保留 {second_person_score:.2f}"
        "的全身框；ROI 内仍出现 tvmonitor，提示舞台屏幕是此类秀场图的稳定干扰源。两张合计表明，高置信度定位与"
        "正确像素类别需要分别检查。",
    )
    para(
        document,
        f"图3的户外造型检出了 person（{items[3]['detections'][0]['score']:.2f}），但没有把斜挎包或手中购物袋保留为"
        " handbag。DeepLabV3 的掩码面板把人体以及部分随身包袋一并着为 person 色，ROI 内记录到的类别只有"
        " person。此例直接展示“人物级前景掩码”和“服装/配饰级解析”的差别：即使包袋轮廓在人眼看来清楚，模型也"
        "可能把它们并入人物或直接漏检，不能从当前结果给出独立包袋像素。"
    )
    para(
        document,
        f"图4的男装图检出了 person（{items[4]['detections'][0]['score']:.2f}）与 tie"
        f"（{items[4]['detections'][1]['score']:.2f}），说明 Faster R-CNN 在清晰正面场景下能给出有价值的配饰框。"
        "与此同时，ROI 内语义类别只有 person，领带区域与西装、人体一起呈同一种人物掩码色。也就是说，黄色领带框"
        "来自检测分支，并非分割分支识别出了“领带”类别；这正是双分支互补但不等价的直观证据。室内图 ROI 内"
        "出现 sofa，也与背景家具的边界混淆相吻合。"
    )
    heading(document, "4.3 结果解释：哪些结论可以成立")
    para(
        document,
        "第一，系统形成了完整的复核链路。原始图片、类别与置信度、ROI 面积、像素类别和约束掩码均可从图像和 JSON"
        "相互核对，答辩时能区分模型真实输出与界面装饰。第二，通用检测器对不同摄影条件下的人物主体给出可读粗定位，"
        f"并在男装示例中以 {menswear_scores['tie']:.2f} 的置信度保留 tie，形成除 person 之外的配饰线索；"
        "不过某个配件未被保留只能说明该权重、"
        "阈值与视角下没有足够强的输出，不能据此断言图片中不存在该物件。第三，ROI 约束使颜色只出现在检测框内，"
        "能够把观众注意力集中到人物或配件，并保留原始分割面板作为对照，这比单独叠加两个静态度假截图更能说明模型"
        "之间的关系。"
    )
    heading(document, "4.4 优点与适用场景")
    para(
        document,
        "从课程演示角度看，本系统的优点是依赖少、路径短且结果透明：两组权重来自同一计算机视觉库，不要求先申请"
        "数据集或训练数小时；命令行、清单、单元测试与固定色板使重复运行和截图核验较容易；公开仓库完整记录了环境、"
        "输入许可、代码、结果与开发提交。从应用原型角度看，检测框可以用于后续裁剪与检索，ROI 约束可以作为专用"
        "服装解析模型的前处理或结果高亮工具。系统适合算法入门教学、课程答辩、模型输入输出演示以及后续微调项目的"
        "基线，不适合直接用于服装库存盘点、尺码判断或消费决策。"
    )
    heading(document, "4.5 局限、误差来源与改进方向")
    para(
        document,
        "最主要的局限是类别粒度。当前检测与分割均使用通用预训练权重，DeepLabV3 的输出不能把一件上衣拆成领子、"
        "袖子和衣身，也不能区分衬衫、针织衫与外套。其次是检测依赖：ROI 由检测框决定，漏检会使真实服装区域被归为"
        "背景；深色衣物与阴影、宽松廓形、小目标、互相遮挡、多人重叠以及只出现身体局部都可能降低定位或掩码质量。"
        "再次，独立运行两个模型会重复计算主干特征，CPU 延时高于共享主干或轻量模型；本文只取五张图片，没有标注"
        "真值，无法计算 mAP、IoU 或像素精度，也没有进行统计显著性检验。"
    )
    para(
        document,
        "后续改进可分为三个层次。数据层应建立带像素掩码的服装数据集，统一类别、授权与训练/验证划分，并保留"
        "遮挡、低分辨率和罕见服饰子集。模型层可以在带服装类别标注的数据上微调检测头，或以 DeepLabV3+、实例分割"
        "模型输出真正的上衣、裙装、裤装和配饰掩码；若继续采用 ROI 思路，应让模型学习区域与服饰类别的联合关系，"
        "而不是把通用 person 掩码改名。系统层应加入人工标注的测试集、mAP、IoU、每类精确率与召回率，记录多次运行"
        "的均值与波动，并可在同一主干上共享特征以降低延时。只有完成这些验证，才能把演示系统提升为可评价的时尚"
        "分析原型。"
    )

    heading(document, "5 总结")
    para(
        document,
        "本文围绕课程第3章的目标检测与服装解析，完成了 FashionLens 的设计、实现与公开交付。系统以 Faster R-CNN"
        " 给出人物与配件定位，以 DeepLabV3 给出通用像素类别，再通过检测框并集约束掩码显示区域，形成可复核的四联"
        f"图与结构化清单。五张公开授权图片的真实 CPU 推理验证了流程能够运行，{tests_passed} 项单元测试验证了关键数据处理与渲染"
        "行为，Git 历史则保存了从工作区边界、代码修正、输入许可以到实测结果的开发顺序。本文同时强调，通用预训练"
        "权重只能支撑粗粒度演示，不能冒充专用服装解析；未来需要在真实服装标注数据、细粒度模型和量化评价上继续"
        "工作。"
    )

    document.add_page_break()
    heading(document, "参考文献")
    for index, reference in enumerate(REFERENCES, 1):
        p = document.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(-21)
        p.paragraph_format.left_indent = Pt(21)
        p.paragraph_format.line_spacing = 1.25
        p.paragraph_format.space_after = Pt(3)
        set_run_font(p.add_run(f"[{index}] {reference}"), "宋体", 10.5)

    heading(document, "附录  独立完成分工")
    para(
        document,
        "本课程论文按单人完成。栾志伟承担：选题与范围界定、知网文献核验、模型与流程设计、Python 代码编写与"
        "调试、版权素材整理、真实推理与结果检查、图表制作、Word 论文和答辩 PPT 制作。原始课程要求和课程 PPT"
        " 仅作为本地依据，不上传到公开仓库。"
    )

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    document.save(OUTPUT)
    cjk_count = len(re.findall(r"[\u4e00-\u9fff]", "".join(p.text for p in document.paragraphs)))
    print(f"Wrote {OUTPUT}")
    print(f"Chinese characters in main document XML paragraphs: {cjk_count}")
    if cjk_count < 3500:
        raise RuntimeError("Paper body is below the required 3,500 Chinese characters")


if __name__ == "__main__":
    build()
