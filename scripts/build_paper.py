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
    "TorchVision maintainers. Faster R-CNN ResNet-50 FPN[EB/OL]. PyTorch Vision Documentation, 2026. https://pytorch.org/vision/stable/models/generated/torchvision.models.detection.fasterrcnn_resnet50_fpn.html.",
    "TorchVision maintainers. DeepLabV3 ResNet-50[EB/OL]. PyTorch Vision Documentation, 2026. https://pytorch.org/vision/stable/models/generated/torchvision.models.segmentation.deeplabv3_resnet50.html.",
    "COCO Consortium. COCO: Common Objects in Context[EB/OL]. https://cocodataset.org/.",
    "TorchVision maintainers. Object detection reference training scripts[EB/OL]. GitHub, 2026. https://github.com/pytorch/vision/tree/main/references/detection.",
    "TorchVision maintainers. Semantic segmentation reference training scripts[EB/OL]. GitHub, 2026. https://github.com/pytorch/vision/tree/main/references/segmentation.",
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
    caption(document, "表2  五张示例图的真实推理结果（CPU，置信度阈值0.55）", keep_with_next=True)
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


def training_table(document):
    caption(
        document,
        "表1  官方预训练数据、参考训练配方与本项目使用方式",
        keep_with_next=True,
    )
    table = document.add_table(rows=1, cols=5)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = [Cm(2.1), Cm(3.0), Cm(2.2), Cm(4.0), Cm(2.9)]
    headers = ["模型/权重", "训练数据", "任务与类别", "官方参考训练规模", "本项目"]
    for index, (cell, label) in enumerate(zip(table.rows[0].cells, headers, strict=True)):
        shade(cell, "000000")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        cell.width = widths[index]
        set_cell_margins(cell)
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.first_line_indent = Pt(0)
        set_run_font(paragraph.add_run(label), "宋体", 9, True, "FFFFFF")
    rows = [
        [
            "Faster R-CNN\nResNet-50+FPN\nCOCO_V1",
            "COCO 2017 train\n约11.8万张图\n约86万实例标注",
            "80类通用目标检测\n含person、handbag、tie等",
            "8×V100；26 epoch\nImageNet ResNet-50初始化\n第16、22轮调整学习率",
            "仅加载官方权重\n不训练、不微调\n5张演示图只做推理",
        ],
        [
            "DeepLabV3\nResNet-50\nCOCO_WITH_VOC_LABELS_V1",
            "COCO train2017分割标注\n映射为VOC兼容标签",
            "21类语义分割\n含背景与person",
            "8×V100；4图/卡\n脚本默认30 epoch\n初始学习率0.02",
            "仅加载官方权重\n不训练、不微调\n无自建服装掩码训练集",
        ],
    ]
    for row_index, values in enumerate(rows):
        cells = table.add_row().cells
        if row_index:
            for cell in cells:
                shade(cell, "F6F6F6")
        for index, (cell, value) in enumerate(zip(cells, values, strict=True)):
            cell.width = widths[index]
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell)
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.first_line_indent = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.15
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            set_run_font(paragraph.add_run(value), "宋体", 8.3)
    for row in table.rows:
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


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
    for line in ("学生姓名：栾志伟", "课程名称：时尚智能", "完成日期：2026年12月21日"):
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
        "细粒度服装类别标注和专用模型训练。本文同时交代官方模型的 COCO 预训练来源与参考训练规模，并明确本项目"
        "没有使用五张演示图进行反向传播或微调。除静态结果外，还实现并运行了可操作的桌面 Demo，保存了模型加载和推理完成的真实界面截图。"
        "全部代码、锁定依赖、示例输入、实际输出和开发记录均保存在公开仓库。"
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
    para(
        document,
        "需要首先区分“训练模型”和“使用预训练模型构建系统”这两类工作。前者需要采集并标注数据、划分训练集与验证集、"
        "定义损失函数，并通过反向传播反复更新网络参数；后者直接加载已经训练好的权重，在本地完成输入预处理、前向推理、"
        "结果过滤、可视化与文件保存。本课程项目属于第二类。仓库中的代码没有调用 backward，也没有定义优化器或保存微调"
        "后的权重；五张示例图片只作为推理输入和误差分析对象，而不是模型训练样本。把这一点写清楚，可以避免把官方模型的"
        "预训练规模误认为本项目的实验规模，也可以防止把推理系统包装成已经完成专用服装模型训练的研究。"
    )
    para(
        document,
        "从工程角度看，一个负责的预训练模型演示至少应回答四个问题：模型来自哪里，训练数据是什么，项目自己完成了哪些"
        "处理，以及输出在什么条件下可信。FashionLens 因而不仅保存模型调用语句，还保存官方权重 URL、权重 SHA-256、"
        "检测与分割类别数、五张图片的检测框与置信度、ROI 覆盖率、掩码类别、像素统计以及分阶段耗时。论文进一步说明官方"
        "参考训练配方和本项目零训练的事实，使读者能够区分“模型继承的能力”“工程代码新增的功能”和“尚未验证的精度”。"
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
    para(
        document,
        "在时尚场景中，两类任务的评价单位也不同。目标检测通常依据预测框与真实框的交并比判断是否命中，并用平均精度"
        "和平均精度均值汇总不同置信度下的表现；服装解析则要在像素层面比较预测标签与真实掩码，常用交并比、平均交并比"
        "以及各类别的精确率和召回率。本文没有为五张演示图绘制真实边界框或服装掩码，因此只能报告模型原始输出和工程"
        "运行情况，不能计算 mAP、IoU 或像素准确率。论文保留这些指标的名称，是为了说明它们应当如何定义，而不是把"
        "模型自带置信度冒充数据集精度。"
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
    para(
        document,
        "检测置信度表示模型对该候选框属于某类目标的相对把握，不等于正确率。人体重合、遮挡、小目标、背景纹理和训练"
        "类别分布都会影响分数。Faster R-CNN 在输出前已进行内部筛选和非极大值抑制，但同一个人仍可能产生全身框和上半身"
        "框两个低交并比候选；两者互相包含的比例很高，却不一定达到常规非极大值抑制的交并比阈值。本项目因此在模型输出"
        "后只对同类别候选计算交集面积占低分候选框面积的比例，达到 0.85 时删除嵌套低分框。该规则属于工程后处理，"
        "不应被理解为重新训练检测器。"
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
    para(
        document,
        "从计算过程看，DeepLabV3 的最后一层为每个像素位置输出 C 个类别得分，本文所用权重对应 21 个类别。代码先在网络"
        "输出分辨率上保留完整 logits，再通过双线性插值恢复到输入图像高宽，随后沿类别维执行 argmax，把浮点得分变成"
        "uint8 类别索引。若直接在网络输出的低分辨率索引图上插值，虽然计算更快，却会把类别编号当作连续数值处理，容易"
        "产生边界伪影。FashionLens 选择先恢复 logits 再取最大值，并在 manifest 中记录恢复后的原图尺寸、ROI 内类别和"
        "像素数量，便于检查掩码是否与图像对齐。"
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
    para(
        document,
        "代码按职责拆分为五个模块。models.py 只负责解析设备、加载官方权重和取得权重附带的 transforms 与类别表；"
        "pipeline.py 在 torch.inference_mode 中完成双模型前向推理、输出过滤、嵌套框抑制和掩码尺寸恢复；core.py "
        "提供不依赖权重的纯数组函数，包括 ROI 并集、框外归零、颜色映射和检测框绘制；visualize.py 负责四联图配色、"
        "中英文标题和 PNG 写出；cli.py 负责命令行参数、批量遍历、计时和 manifest 记录。这种分层使测试可以在不下载"
        "模型权重的情况下检查几何与渲染逻辑，也便于把模型推理替换为其他权重。"
    )
    picture(document, "docs/assets/architecture.png", "图1  FashionLens 系统推理流程与模块关系", 11.6)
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
    para(
        document,
        "为让运行结果能够复查，manifest 不只记录总耗时，而是保存完整输入、输出路径、设备、阈值、透明度、最长边、"
        "DPI、开始与结束 UTC 时间、Windows 平台、Python 版本，以及 torch、torchvision、Pillow、NumPy、Matplotlib"
        " 和 pytest 版本。程序还会读取当前 Git 提交号和文件是否处于未提交状态，并计算两个缓存权重文件的 SHA-256。"
        "官方权重文件较大，不进入 Git 仓库；通过 URL 与哈希可以确认演示对应的是官方默认权重。精确安装环境另保存为"
        "锁定文件，以减少不同机器解析依赖时出现的版本漂移。"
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
    para(
        document,
        "除静态图片输出外，项目还提供可操作的桌面 Demo。用户可以在界面中选择五张示例图片，点击“开始真实推理”后，"
        "程序通过子进程加载 torch 与 torchvision、执行 Faster R-CNN 和 DeepLabV3 前向推理，并把状态栏从加载模型更新为"
        "推理完成，随后在窗口中显示本次真实生成的四联图、目标置信度、ROI 类别、覆盖率和分阶段耗时。答辩 PPT 第 8 页"
        "使用该 Demo 在模型加载阶段和推理完成阶段的真实屏幕截图，截图中的输出与运行清单一致，没有以静态海报冒充"
        "桌面功能。"
    )
    para(
        document,
        "端到端 smoke test 使用第 4 张户外裙装图片重新加载两个真实模型，检查人物检测、掩码形状、ROI 外是否全部为零"
        "以及 PNG 是否成功写出。除此之外，同一环境和参数被独立运行两次：两次得到的检测框、类别、置信度、ROI 覆盖率、"
        "语义类别和像素统计逐项一致，五张 PNG 的 SHA-256 完全相同；允许变化的是检测、分割、渲染耗时和运行时间。"
        "这说明输出图像在固定环境下具有确定性，而计时受系统负载影响，不能把单次耗时理解为硬件常数。"
    )

    heading(document, "3.5 预训练数据来源、训练规模与项目边界")
    para(
        document,
        "本节回答“数据从哪里来、模型怎样训练、本项目训练了多少”这一关键问题。结论是：Faster R-CNN 与 DeepLabV3"
        " 的训练都由 torchvision 官方权重的原始训练流程完成，不是本项目训练；本项目只使用这两种公开预训练权重进行"
        "推理。仓库中的五张图片有 Wikimedia Commons 页面和开放许可证，用途仅为课程功能演示、结果展示与误差分析，"
        "没有参与参数优化，也不构成训练集、验证集或带标注测试集。"
    )
    para(
        document,
        "Faster R-CNN 默认权重属于 torchvision 的 COCO_V1 权重族[7]。COCO 是微软主导的大规模通用视觉数据集，"
        "检测部分覆盖 80 个“thing”类别；2017 训练集通常概括为约 11.8 万张图片和 86 万个实例标注[9]。其中 person、"
        "handbag、tie、backpack、suitcase 等类别与人物穿搭或随身配件相关，所以预训练模型可以直接检出部分时尚对象。"
        "但 COCO 并没有把外套、衬衫、裙子分别作为一个实例类别，也没有为上衣、袖子、衣领提供像素级服装部件标签。"
        "因此本项目从 COCO 继承的是通用目标定位和粗粒度类别能力，而不是细粒度服装语义词表。"
    )
    para(
        document,
        "torchvision 公开的目标检测参考训练脚本给出的 Faster R-CNN ResNet-50 FPN 配方为：在 8 张 V100 GPU 上训练"
        " COCO，共 26 个 epoch，学习率计划在第 16 和 22 个 epoch 调整，采用第 3 组宽高比分组，主干由 ImageNet 上"
        "预训练的 ResNet-50 初始化[10]。这一规模意味着模型多次遍历约十万量级的图片，以优化分类、边界框回归、区域"
        "建议与 RoI 分支。需要说明，torchvision 权重文件本身不内嵌每一次训练的日志；论文引用官方参考脚本是为了交代"
        "公开训练配方和数量级，而不是声称本项目复现了这 26 个 epoch。"
    )
    para(
        document,
        "DeepLabV3 默认权重属于 COCO_WITH_VOC_LABELS_V1[8]。它使用 COCO train2017 的分割监督，并把标签映射为与"
        " PASCAL VOC 兼容的 21 类，其中 0 类为背景，其余 20 类包括 person 等常见物体；权重元数据与 manifest 均显示"
        "分割类别数为 21[8]。官方语义分割参考脚本使用 8 张 V100，每卡批大小 4，训练脚本默认 30 个 epoch 并配合"
        "多项式学习率衰减，ResNet-50 主干同样由 ImageNet 预训练权重初始化；推荐命令给出的初始学习率为 0.02[11]。"
        "官方权重没有公开每张图片的人工检查过程，本论文也不臆造这些数据。能够确认的是：该模型接受 COCO 来源的"
        "通用分割监督，学到的不是 Fashionpedia 或 DeepFashion2 式的细粒度服装标签。"
    )
    training_table(document)
    para(
        document,
        "对本项目而言，反向传播次数为零，优化器参数更新次数为零，自建训练样本数为零，微调轮数为零。运行日志中的"
        "“检测耗时”和“分割耗时”是单次前向推理耗时，不是训练耗时；manifest 中的 Git、包版本、输入尺寸和权重哈希"
        "描述的是推理环境。若要把课程演示升级为可评价的服装解析研究，合理路线是固定一个带许可的服装像素标注数据子集，"
        "明确类别映射与训练/验证/测试划分，先用预训练权重初始化再微调，最后报告 mAP、mIoU、每类交并比、精确率和"
        "召回率。只有在拿到这些真值与重复实验后，才能讨论模型是否改进。"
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
    para(
        document,
        "五张图片的来源和许可逐一登记在 attribution 文件中：两张秀场图来自 CHROMAT 的公开时装秀摄影，采用"
        " CC BY-SA 3.0；室内造型图采用 CC0；户外裙装图采用 CC BY 2.0；男装图采用 CC BY-SA 4.0。许可信息只说明"
        "图片可以按对应条款用于演示，并不表示这些图片带有目标检测框或服装分割真值。因此，它们的作用相当于功能验收"
        "样本：覆盖全身秀场、室内空间、户外包袋、正面男装等不同构图，帮助观察人物边界、配件、背景干扰和类别缺失，"
        "但不能用于计算总体精度，也不能据此估计模型在真实电商数据上的泛化性能。"
    )
    heading(document, "4.2 定量结果与界面表现")
    para(
        document,
        f"表2给出五张图的实测记录。检测阶段平均耗时 {avg_det:.1f} ms，分割阶段平均耗时 {avg_seg:.1f} ms。"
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
    picture(document, "results/01_runway_chromat_janine_fashionlens.png", "图2  秀场全身造型：检测框与人物掩码的 ROI 约束可视化", 10.6)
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
    picture(document, "results/04_street_outfit_bag_fashionlens.png", "图3  户外裙装与包袋造型：相近颜色和随身物件下的演示结果", 10.6)
    picture(document, "results/05_menswear_suit_tie_fashionlens.png", "图4  男装西装与领带造型：人物及服装配件的类别边界", 10.6)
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
    para(
        document,
        "围绕数据与训练，本文给出的结论是：Faster R-CNN 和 DeepLabV3 的能力来自 torchvision 官方 COCO 预训练权重，"
        "其数据规模和参考训练配方属于官方模型背景；本项目只负责推理系统、输出后处理和可复现实验。项目没有自建训练集，"
        "没有参数更新，也没有对服装专用数据微调，因此不报告虚构的精度提升。下一阶段若采用 Fashionpedia、DeepFashion2"
        " 或其他有许可的像素标注数据，应固定数据划分和随机种子，并同时报告原始分割与 ROI 约束可视化的 mIoU、每类"
        " Precision、Recall、漏检率和误差图；在获得真值前，继续使用“改变显示范围”而不是“提高精度”的表述。"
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
