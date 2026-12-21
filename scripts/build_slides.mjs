import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

import { Presentation, PresentationFile } from "@oai/artifact-tool";

const __filename = fileURLToPath(import.meta.url);
const ROOT = path.resolve(path.dirname(__filename), "..");
const BUILD = path.join(ROOT, "work", "ppt-build");
const FINAL_DIR = path.join(ROOT, "deliverables");
const DRAFT = path.join(BUILD, "FashionLens_答辩_draft.pptx");
const FINAL = path.join(FINAL_DIR, "FashionLens_答辩.pptx");
const FONT = "Microsoft YaHei";
const CODE_FONT = FONT;

const C = {
  paper: "#F7F4EF",
  white: "#FFFFFF",
  black: "#000000",
  ink: "#222222",
  muted: "#555555",
  teal: "#000000",
  amber: "#F2A541",
  amberDark: "#A65300",
  amberSoft: "#FFF0D6",
  line: "#CFCFCF",
  pale: "#F2F2F2",
  code: "#202020",
  codeText: "#F3F4F6",
};

function addText(slide, {
  name,
  text,
  x,
  y,
  w,
  h,
  size = "18pt",
  color = C.ink,
  bold = false,
  align = "left",
  valign = "top",
}) {
  const shape = slide.shapes.add({
    name,
    geometry: "textbox",
    position: { left: x, top: y, width: w, height: h },
    fill: "none",
    line: { style: "solid", fill: "none", width: 0 },
  });
  shape.text = text;
  shape.text.insets = 0;
  shape.text.style = { typeface: FONT, fontSize: size, color, bold };
  shape.text.alignment = align;
  shape.text.verticalAlignment = valign;
  return shape;
}

function addRect(slide, {
  name,
  x,
  y,
  w,
  h,
  fill,
  line = "none",
  radius = 0,
}) {
  return slide.shapes.add({
    name,
    geometry: "rect",
    position: { left: x, top: y, width: w, height: h },
    fill,
    line: line === "none"
      ? { style: "solid", fill: "none", width: 0 }
      : { style: "solid", fill: line, width: 1.4 },
    borderRadius: radius,
  });
}

function addRule(slide, name, x, y, w, color = C.teal, width = 3) {
  slide.shapes.add({
    name,
    geometry: "line",
    position: { left: x, top: y, width: w, height: 0 },
    fill: "none",
    line: { style: "solid", fill: color, width },
  });
}

function addArrow(slide, name, x, y, w, color = C.muted) {
  slide.shapes.add({
    name,
    geometry: "rightArrow",
    position: { left: x, top: y, width: w, height: 24 },
    fill: color,
    line: { style: "solid", fill: "none", width: 0 },
  });
}

function addCode(slide, { name, text, x, y, w, h, size = "15pt" }) {
  const shape = slide.shapes.add({
    name,
    geometry: "roundRect",
    position: { left: x, top: y, width: w, height: h },
    fill: C.code,
    line: { style: "solid", fill: "none", width: 0 },
    borderRadius: 16,
  });
  shape.text = text;
  shape.text.insets = { left: 24, top: 20, right: 22, bottom: 18 };
  shape.text.style = {
    typeface: CODE_FONT,
    fontSize: size,
    color: C.codeText,
    bold: false,
    lineSpacing: 1.05,
  };
  return shape;
}

function baseSlide(presentation, { index, title, subtitle = "" }) {
  const slide = presentation.slides.add();
  slide.background.fill = C.paper;
  addText(slide, {
    name: "Title",
    text: title,
    x: 64,
    y: 42,
    w: 1152,
    h: 58,
    size: "30pt",
    color: C.black,
    bold: true,
  });
  if (subtitle) {
    addText(slide, {
      name: "Subtitle",
      text: subtitle,
      x: 64,
      y: 105,
      w: 1152,
      h: 48,
      size: "17pt",
      color: C.muted,
    });
  }
  addRule(slide, "Title accent", 64, 160, 148, C.teal, 2);
  addText(slide, {
    name: "Page number",
    text: String(index).padStart(2, "0"),
    x: 1180,
    y: 678,
    w: 44,
    h: 24,
    size: "11pt",
    color: C.muted,
    align: "right",
  });
  return slide;
}

function source(slide, text) {
  addText(slide, {
    name: "Source",
    text,
    x: 64,
    y: 682,
    w: 1090,
    h: 22,
    size: "10.5pt",
    color: C.muted,
  });
}

async function image(slide, name, relativePath, position, fit = "contain", alt = name) {
  const bytes = await fs.readFile(path.join(ROOT, relativePath));
  slide.images.add({
    blob: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
    contentType: relativePath.toLowerCase().endsWith(".png") ? "image/png" : "image/jpeg",
    alt,
    fit,
    position,
  });
}

function processBox(slide, { name, x, y, w, title, detail, line = C.black }) {
  addRect(slide, { name, x, y, w, h: 92, fill: C.white, line, radius: 14 });
  addText(slide, { name: `${name} heading`, text: title, x: x + 14, y: y + 13, w: w - 28, h: 28, size: "17pt", color: C.black, bold: true, align: "center" });
  addText(slide, { name: `${name} detail`, text: detail, x: x + 12, y: y + 45, w: w - 24, h: 34, size: "13pt", color: C.muted, align: "center" });
}

async function main() {
  await fs.mkdir(BUILD, { recursive: true });
  await fs.mkdir(FINAL_DIR, { recursive: true });
  const manifest = JSON.parse(
    await fs.readFile(path.join(ROOT, "results", "manifest.json"), "utf8"),
  );
  const verification = JSON.parse(
    await fs.readFile(path.join(ROOT, "results", "verification.json"), "utf8"),
  );
  const items = manifest.items;
  if (!Array.isArray(items) || items.length !== 5) {
    throw new Error(`Expected five manifest items, found ${items?.length ?? 0}`);
  }
  const averageDetectionMs =
    items.reduce((sum, item) => sum + item.detection_ms, 0) / items.length;
  const averageSegmentationMs =
    items.reduce((sum, item) => sum + item.segmentation_ms, 0) / items.length;
  const byPrefix = (prefix) => {
    const item = items.find((candidate) => candidate.input.startsWith(prefix));
    if (!item) throw new Error(`Manifest item not found: ${prefix}`);
    return item;
  };
  const scoreOf = (item, label) => {
    const detection = item.detections.find((candidate) => candidate.label === label);
    if (!detection) throw new Error(`Label ${label} not found in ${item.input}`);
    return detection.score;
  };
  const targetText = (item) =>
    item.detections.map((entry) => `${entry.label} ${entry.score.toFixed(2)}`).join("；");
  const classText = (item) => item.detected_semantic_classes.join("；");
  const menswear = byPrefix("05_");
  const outdoor = byPrefix("04_");
  const accessoryCount = items.reduce(
    (count, item) =>
      count + item.detections.filter((entry) => entry.label !== "person").length,
    0,
  );
  const displayNames = ["秀场造型 1", "秀场造型 2", "室内造型", "户外裙装", "男装西装"];
  const unitPassed = Number(verification.unit_tests.passed);
  const integrationPassed = verification.integration?.status === "passed";
  if (!Number.isFinite(unitPassed)) throw new Error("Verification report lacks passed count");
  const skipped = Number(verification.unit_tests.skipped ?? 0);
  const unitSummary = `pytest：${unitPassed} passed${skipped ? `，${skipped} skipped` : ""}`;
  const integrationSummary = integrationPassed ? "\n\n端到端 smoke test：passed" : "";

  const presentation = Presentation.create({
    slideSize: { width: 1280, height: 720 },
  });

  // 1. Cover: light, black title, safe full-body image.
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.paper;
    await image(slide, "Cover photograph", "examples/05_menswear_suit_tie.jpg",
      { left: 720, top: 0, width: 560, height: 720 }, "contain",
      "男装西装与领带示例照片");
    addText(slide, {
      name: "Cover kicker",
      text: "《时尚智能》课程项目答辩  ·  2026.12.21",
      x: 68, y: 74, w: 610, h: 36,
      size: "16pt", color: C.black, bold: true,
    });
    addRule(slide, "Cover accent", 68, 128, 84, C.amber, 4);
    addText(slide, {
      name: "Title",
      text: "FashionLens\n基于预训练模型的时尚图像\n目标检测与语义分割演示系统",
      x: 68, y: 166, w: 610, h: 242,
      size: "31pt", color: C.black, bold: true,
    });
    addText(slide, {
      name: "Subtitle",
      text: "目标检测 × 逐像素分类 × ROI 约束可视化",
      x: 68, y: 420, w: 610, h: 42,
      size: "20pt", color: C.black,
    });
    addText(slide, {
      name: "Presenter",
      text: "栾志伟\n武汉纺织大学",
      x: 68, y: 560, w: 480, h: 76,
      size: "17pt", color: C.ink,
    });
    addText(slide, {
      name: "Cover image credit",
      text: "封面照片：Alon Ben David，Channel10israel，CC BY-SA 4.0",
      x: 68, y: 681, w: 610, h: 22,
      size: "10.5pt", color: C.muted,
    });
  }

  // 2. Functional goal
  {
    const slide = baseSlide(presentation, {
      index: 2,
      title: "课题目标：把两个预训练模型整合成可运行的功能系统",
      subtitle: "用户只需要给出图片，系统完成检测、分割、ROI 约束可视化和结果保存",
    });
    await image(slide, "Input example", "examples/04_street_outfit_bag.jpg",
      { left: 66, top: 202, width: 250, height: 360 }, "contain",
      "户外裙装示例输入图");
    addText(slide, { name: "Input label", text: "输入：RGB 时尚图片", x: 72, y: 568, w: 250, h: 32, size: "16pt", color: C.black, bold: true, align: "center" });
    addArrow(slide, "Input to features", 330, 354, 54, C.teal);
    addText(slide, { name: "Stage heading", text: "系统执行的功能", x: 402, y: 188, w: 360, h: 34, size: "20pt", color: C.black, bold: true });
    const functions = [
      ["01", "目标定位", "检测人物、包袋、领带等目标"],
      ["02", "像素分类", "DeepLabV3 对整张图逐像素预测"],
      ["03", "ROI 后处理", "只在检测框并集内显示前景掩码"],
      ["04", "结果输出", "四联图 PNG + manifest.json"],
    ];
    functions.forEach((f, i) => {
      const y = 238 + i * 82;
      addText(slide, { name: `Function ${i + 1} number`, text: f[0], x: 402, y, w: 52, h: 32, size: "17pt", color: [C.teal, C.amberDark, C.teal, C.amberDark][i], bold: true });
      addText(slide, { name: `Function ${i + 1} title`, text: f[1], x: 462, y, w: 130, h: 32, size: "17pt", color: C.black, bold: true });
      addText(slide, { name: `Function ${i + 1} detail`, text: f[2], x: 596, y, w: 300, h: 48, size: "15.5pt", color: C.ink });
    });
    addArrow(slide, "Features to output", 920, 354, 48, C.amber);
    addRect(slide, { name: "Output frame", x: 986, y: 224, w: 220, h: 292, fill: C.white, line: C.black, radius: 18 });
    addText(slide, { name: "Output heading", text: "输出", x: 1008, y: 246, w: 176, h: 34, size: "22pt", color: C.black, bold: true, align: "center" });
    addText(slide, { name: "Output body", text: "原图\n检测框与置信度\n语义掩码\nROI 约束图\n\n运行清单", x: 1008, y: 296, w: 176, h: 190, size: "16pt", color: C.ink, align: "center" });
    addText(slide, { name: "Boundary note", text: "课题边界：通用权重可完成人物与部分配件定位；细粒度服装解析仍需专用数据和微调。", x: 72, y: 618, w: 1080, h: 36, size: "17pt", color: C.black, bold: true });
    source(slide, "来源：课程 PPT 第141–146、160–163张；FashionLens 论文第2、3章");
  }

  // 3. Architecture
  {
    const slide = baseSlide(presentation, {
      index: 3,
      title: "总体架构：两条模型分支，一个 ROI 显示后处理",
      subtitle: "Faster R-CNN 与 DeepLabV3 始终独立推理；ROI 规则只限制输出掩码的显示范围",
    });
    await image(slide, "Architecture diagram", "docs/assets/architecture.png",
      { left: 136, top: 174, width: 1008, height: 494 }, "contain",
      "FashionLens 系统架构图");
    source(slide, "实现文件：fashionlens/models.py、pipeline.py、core.py、visualize.py、cli.py");
  }

  // 4. Faster R-CNN technical principle
  {
    const slide = baseSlide(presentation, {
      index: 4,
      title: "Faster R-CNN：两阶段检测给出边界框、类别与置信度",
      subtitle: "torchvision 预训练 fasterrcnn_resnet50_fpn，主干为 ResNet-50 + FPN",
    });
    processBox(slide, { name: "Input", x: 66, y: 218, w: 170, title: "输入", detail: "RGB 图像", line: C.black });
    addArrow(slide, "Arrow 1", 240, 252, 38);
    processBox(slide, { name: "Backbone", x: 282, y: 218, w: 210, title: "ResNet-50", detail: "FPN 多尺度特征图", line: C.teal });
    addArrow(slide, "Arrow 2", 496, 252, 38);
    processBox(slide, { name: "RPN", x: 538, y: 218, w: 190, title: "区域建议网络", detail: "候选框 + 前景分数", line: C.teal });
    addArrow(slide, "Arrow 3", 732, 252, 38);
    processBox(slide, { name: "RoI Head", x: 774, y: 218, w: 190, title: "RoI 特征", detail: "类别 + 框偏移", line: C.amberDark });
    addArrow(slide, "Arrow 4", 968, 252, 38);
    processBox(slide, { name: "Detection output", x: 1010, y: 218, w: 196, title: "检测结果", detail: "box / label / score", line: C.amberDark });

    addText(slide, { name: "Filter heading", text: "本项目在检测结果后增加过滤与去重规则", x: 78, y: 362, w: 620, h: 34, size: "20pt", color: C.black, bold: true });
    addText(slide, { name: "Filter body", text: "1  只保留六类：person / backpack / umbrella\n                    handbag / tie / suitcase\n\n2  删除 score < 0.55 的检测结果\n\n3  NMS 后抑制同类别嵌套框：\n    低分框至少 85% 面积落入高分框则删除\n    不同类别不互相抑制", x: 78, y: 408, w: 620, h: 214, size: "16pt", color: C.ink });
    addRect(slide, { name: "Output example", x: 742, y: 374, w: 458, h: 240, fill: C.white, line: C.black, radius: 18 });
    addText(slide, { name: "Output example heading", text: "实际输出示例：男装图", x: 766, y: 392, w: 410, h: 32, size: "19pt", color: C.black, bold: true });
    addText(slide, { name: "Output example value 1", text: `person  ${scoreOf(menswear, "person").toFixed(2)}`, x: 766, y: 446, w: 390, h: 36, size: "24pt", color: C.teal, bold: true });
    addText(slide, { name: "Output example desc 1", text: "人物整体边界框", x: 766, y: 486, w: 390, h: 28, size: "15.5pt", color: C.muted });
    addText(slide, { name: "Output example value 2", text: `tie  ${scoreOf(menswear, "tie").toFixed(2)}`, x: 766, y: 526, w: 390, h: 36, size: "24pt", color: C.amberDark, bold: true });
    addText(slide, { name: "Output example desc 2", text: "领带局部边界框", x: 766, y: 566, w: 390, h: 28, size: "15.5pt", color: C.muted });
    addText(slide, { name: "Technical note", text: "技术作用：提供离散目标的准确位置与类别，为后续 ROI 约束提供区域。", x: 78, y: 628, w: 1080, h: 32, size: "17pt", color: C.black, bold: true });
    source(slide, "来源：黄健、张钢[3]；陈友三等[4]；results/manifest.json");
  }

  // 5. DeepLabV3 and ROI formula
  {
    const slide = baseSlide(presentation, {
      index: 5,
      title: "DeepLabV3：逐像素分类，再用检测区域约束掩码",
      subtitle: "官方权重预处理包含 ImageNet 归一化与尺度变换；输出 logits 恢复原图尺寸",
    });
    processBox(slide, { name: "Seg input", x: 70, y: 206, w: 170, title: "RGB 图像", detail: "预处理后的输入", line: C.black });
    addArrow(slide, "Seg arrow 1", 244, 240, 38);
    processBox(slide, { name: "Seg backbone", x: 286, y: 206, w: 210, title: "ResNet-50", detail: "深层语义特征", line: C.teal });
    addArrow(slide, "Seg arrow 2", 500, 240, 38);
    processBox(slide, { name: "ASPP", x: 542, y: 206, w: 230, title: "ASPP", detail: "多尺度空洞卷积 + 全局池化", line: C.teal });
    addArrow(slide, "Seg arrow 3", 776, 240, 38);
    processBox(slide, { name: "Logits", x: 818, y: 206, w: 180, title: "逐像素 logits", detail: "21 个通用类别", line: C.amberDark });
    addArrow(slide, "Seg arrow 4", 1002, 240, 38);
    processBox(slide, { name: "Mask", x: 1044, y: 206, w: 164, title: "argmax", detail: "语义掩码 M", line: C.amberDark });

    addRect(slide, { name: "Formula box", x: 74, y: 348, w: 548, h: 244, fill: C.white, line: C.black, radius: 18 });
    addText(slide, { name: "Formula heading", text: "ROI 约束规则", x: 100, y: 366, w: 480, h: 34, size: "20pt", color: C.black, bold: true });
    addText(slide, { name: "Formula R", text: "R = B1 ∪ B2 ∪ … ∪ Bk", x: 100, y: 418, w: 480, h: 42, size: "24pt", color: C.ink, bold: true });
    addText(slide, { name: "Formula mask", text: "Mroi(p) = M(p)，当 p ∈ R\n             0，当 p ∉ R", x: 100, y: 474, w: 480, h: 74, size: "22pt", color: C.ink });
    addText(slide, { name: "Formula explanation", text: "R 为所有保留检测框的并集；区域外全部归为背景。", x: 100, y: 552, w: 480, h: 28, size: "15.5pt", color: C.muted });

    addText(slide, { name: "Mask boundary heading", text: "代码实现后的真实结果", x: 668, y: 354, w: 520, h: 34, size: "20pt", color: C.black, bold: true });
    addText(slide, { name: "Mask boundary body", text: `${items.length} 张图的 ROI 内都出现 person\n\n男装图检测到 tie（${scoreOf(menswear, "tie").toFixed(2)}），分割仍只输出 person\n\n秀场/室内图框内仍有 tvmonitor、sofa 误分类\n\nROI 只约束显示范围\n通用权重不提供衬衫、裤装等细粒度类别`, x: 668, y: 406, w: 540, h: 232, size: "15.5pt", color: C.ink });
    source(slide, "来源：田萱等[2]；姜枫等[5]；严毅等[6]；results/manifest.json");
  }

  // 6. Real code: preprocessing and dual-model inference
  {
    const slide = baseSlide(presentation, {
      index: 6,
      title: "核心代码一：按官方预处理分别运行两个模型",
      subtitle: "代码位于 fashionlens/pipeline.py；输入缩放、归一化与掩码尺寸恢复均由代码完成",
    });
    addText(slide, { name: "Code 1 heading", text: "① 读取官方权重自带的 transforms", x: 70, y: 188, w: 540, h: 32, size: "19pt", color: C.black, bold: true });
    addCode(slide, {
      name: "Code block preprocessing",
      x: 70, y: 232, w: 548, h: 326,
      text: `detection_input = (\n    models.detection_transform(image)\n    .unsqueeze(0).to(models.device)\n)\nsegmentation_input = (\n    models.segmentation_transform(image)\n    .unsqueeze(0).to(models.device)\n)`,
      size: "15.5pt",
    });
    addText(slide, { name: "Code 2 heading", text: "② 双模型推理并恢复逐像素预测", x: 656, y: 188, w: 550, h: 32, size: "19pt", color: C.black, bold: true });
    addCode(slide, {
      name: "Code block inference",
      x: 656, y: 232, w: 554, h: 326,
      text: `with torch.inference_mode():\n    raw = models.detector(detection_input)[0]\n    logits = models.segmenter(segmentation_input)["out"][0]\n    logits = tv_functional.resize(\n        logits.unsqueeze(0),\n        size=[image.height, image.width],\n        interpolation=InterpolationMode.BILINEAR,\n        antialias=True,\n    )[0]\n    semantic_mask = (\n        logits.argmax(0).to(torch.uint8).cpu().numpy()\n    )`,
      size: "13pt",
    });
    addText(slide, { name: "Code takeaway", text: "代码保证：检测器使用 [0,1] 浮点输入；分割器使用带归一化的官方 transform；掩码在 argmax 前恢复到原图大小。", x: 72, y: 592, w: 1120, h: 58, size: "17pt", color: C.black, bold: true });
    source(slide, "实际实现：fashionlens/models.py、fashionlens/pipeline.py；对应测试：tests/test_model_preprocessing.py");
  }

  // 7. Real code: filtering, deduplication, ROI constraint
  {
    const slide = baseSlide(presentation, {
      index: 7,
      title: "核心代码二：过滤、去重和 ROI 约束都有实现与测试",
      subtitle: "不是只调用模型：关键规则写入 core.py，并由 pytest 自动检查",
    });
    addText(slide, { name: "Code 3 heading", text: "检测过滤与嵌套框去重", x: 70, y: 188, w: 620, h: 32, size: "19pt", color: C.black, bold: true });
    addCode(slide, {
      name: "Code block filtering",
      x: 70, y: 232, w: 630, h: 326,
      text: `supported = {"person", "backpack", "umbrella",\n             "handbag", "tie", "suitcase"}\nfor box, score, label_id in zip(...):\n    name = category_names[int(label_id)]\n    if name not in supported or score < threshold:\n        continue\n\n# 同类别嵌套框：低分框至少 85% 被高分框包含\nif intersection / candidate_area >= 0.85:\n    duplicate = True`,
      size: "14.5pt",
    });
    addText(slide, { name: "Code 4 heading", text: "ROI 内保留，框外归零", x: 740, y: 188, w: 460, h: 32, size: "19pt", color: C.black, bold: true });
    addCode(slide, {
      name: "Code block ROI",
      x: 740, y: 232, w: 470, h: 190,
      text: `roi = detection_roi(\n    detections, image.size\n)\nconstrained_mask = constrain_mask(\n    semantic_mask, roi\n)`,
      size: "16pt",
    });
    addText(slide, { name: "Test heading", text: "自动化验证", x: 740, y: 448, w: 450, h: 32, size: "19pt", color: C.black, bold: true });
    addText(slide, { name: "Test body", text: `${unitSummary}${integrationSummary}\n\n覆盖类别过滤、嵌套框抑制、ROI 并集与裁剪、框外归零、颜色映射、缩放、官方 transforms 和 PNG 渲染`, x: 740, y: 490, w: 470, h: 150, size: "16pt", color: C.ink });
    source(slide, "实际实现：fashionlens/core.py、pipeline.py；测试：tests/test_core.py、test_visualization.py、test_model_preprocessing.py");
  }

  // 8. Functional results table
  {
    const slide = baseSlide(presentation, {
      index: 8,
      title: "功能运行结果：五张图片均生成四联图和结构化清单",
      subtitle: `${String(manifest.models.device).toUpperCase()} · 最长边 ${manifest.run.arguments.max_side} px · 检测阈值 ${manifest.run.arguments.det_threshold} · 平均检测 ${averageDetectionMs.toFixed(1)} ms / 平均分割 ${averageSegmentationMs.toFixed(1)} ms`,
    });
    const table = slide.tables.add({
      rows: 6,
      columns: 5,
      left: 64,
      top: 185,
      width: 790,
      height: 408,
      columnWidths: [165, 190, 210, 110, 115],
      values: [
        ["图像", "保留的目标", "ROI 内类别", "检测/ms", "分割/ms"],
        ...items.map((item, index) => [
          displayNames[index],
          targetText(item),
          classText(item),
          String(Math.round(item.detection_ms)),
          String(Math.round(item.segmentation_ms)),
        ]),
      ],
    });
    table.styleOptions = { headerRow: true, bandedRows: true };
    table.borders.assign({ style: "solid", fill: C.line, width: 1 });
    for (let r = 0; r < 6; r += 1) {
      for (let c = 0; c < 5; c += 1) {
        const cell = table.getCell(r, c);
        cell.text.style = {
          typeface: FONT,
          fontSize: r === 0 ? "15pt" : "14.5pt",
          bold: r === 0,
          color: r === 0 ? C.white : C.ink,
        };
        cell.fill = r === 0 ? C.black : (r % 2 ? C.white : C.pale);
      }
    }
    const kpis = [
      [`${items.length} / ${items.length}`, "图片完成四联图与清单输出", C.teal],
      [String(accessoryCount), "达到阈值的非人物配件检测", C.amberDark],
      [`${averageDetectionMs.toFixed(1)} ms`, "检测阶段平均耗时", C.teal],
      [`${averageSegmentationMs.toFixed(1)} ms`, "分割阶段平均耗时", C.amberDark],
    ];
    kpis.forEach((k, i) => {
      const y = 194 + i * 104;
      addRect(slide, { name: `KPI ${i + 1} band`, x: 890, y, w: 326, h: 82, fill: C.white, line: k[2], radius: 14 });
      addText(slide, { name: `KPI ${i + 1} value`, text: k[0], x: 912, y: y + 10, w: 286, h: 34, size: "23pt", color: k[2], bold: true });
      addText(slide, { name: `KPI ${i + 1} label`, text: k[1], x: 912, y: y + 48, w: 286, h: 24, size: "13.5pt", color: C.muted });
    });
    source(slide, "计时：检测=前向+同步/回传；分割另含logits恢复、argmax/回传；均不含transforms、过滤、ROI与渲染");
  }

  // 9. Case one: enlarged outdoor outfit and bag result.
  {
    const slide = baseSlide(presentation, {
      index: 9,
      title: "案例一：包袋造型揭示人物掩码的类别边界",
      subtitle: `检测 person ${scoreOf(outdoor, "person").toFixed(2)}；ROI 掩码类别只有 person`,
    });
    await image(slide, "Outdoor outfit case", `results/${outdoor.output}`,
      { left: 42, top: 178, width: 720, height: 478 }, "contain",
      "户外裙装与包袋四联结果图");
    addText(slide, { name: "Case one detection heading", text: "检测分支", x: 808, y: 198, w: 390, h: 32, size: "20pt", color: C.black, bold: true });
    addText(slide, { name: "Case one detection body", text: `person = ${scoreOf(outdoor, "person").toFixed(2)}\nhandbag 未达到阈值，未保留检测框`, x: 808, y: 238, w: 390, h: 72, size: "17pt", color: C.ink });
    addText(slide, { name: "Case one mask heading", text: "分割与 ROI 约束", x: 808, y: 328, w: 390, h: 32, size: "20pt", color: C.black, bold: true });
    addText(slide, { name: "Case one mask body", text: "ROI 内非背景类别只有 person\n斜挎包与购物袋没有独立类别掩码\n部分包袋区域与人物同为 person 色", x: 808, y: 368, w: 390, h: 108, size: "16.5pt", color: C.ink });
    addText(slide, { name: "Case one implication heading", text: "功能解释", x: 808, y: 490, w: 390, h: 32, size: "20pt", color: C.black, bold: true });
    addText(slide, { name: "Case one implication body", text: "ROI 规则只限制显示范围\n不能恢复检测器漏掉的包袋，也不能把人物掩码拆成包袋类别。", x: 808, y: 530, w: 390, h: 88, size: "16.5pt", color: C.ink });
    source(slide, `数据来源：results/manifest.json · ${outdoor.input} · 检测 ${outdoor.detection_ms.toFixed(1)} ms / 分割 ${outdoor.segmentation_ms.toFixed(1)} ms`);
  }

  // 10. Case two: enlarged menswear and tie result.
  {
    const slide = baseSlide(presentation, {
      index: 10,
      title: "案例二：男装同时检出人物与领带，掩码仍只有人物级",
      subtitle: `检测 person ${scoreOf(menswear, "person").toFixed(2)} + tie ${scoreOf(menswear, "tie").toFixed(2)}；ROI 掩码类别只有 person`,
    });
    await image(slide, "Menswear tie case", `results/${menswear.output}`,
      { left: 42, top: 178, width: 720, height: 478 }, "contain",
      "男装西装与领带四联结果图");
    addText(slide, { name: "Case two detection heading", text: "检测分支", x: 808, y: 198, w: 390, h: 32, size: "20pt", color: C.black, bold: true });
    addText(slide, { name: "Case two detection body", text: `person = ${scoreOf(menswear, "person").toFixed(2)}：整体人物框\ntie = ${scoreOf(menswear, "tie").toFixed(2)}：领带局部框`, x: 808, y: 238, w: 390, h: 72, size: "17pt", color: C.ink });
    addText(slide, { name: "Case two mask heading", text: "像素分类结果", x: 808, y: 328, w: 390, h: 32, size: "20pt", color: C.black, bold: true });
    addText(slide, { name: "Case two mask body", text: "DeepLabV3 只输出 person 掩码\n领带、西装与人体没有被拆成不同服装类别", x: 808, y: 368, w: 390, h: 76, size: "16.5pt", color: C.ink });
    addText(slide, { name: "Case two implication heading", text: "功能解释", x: 808, y: 468, w: 390, h: 32, size: "20pt", color: C.black, bold: true });
    addText(slide, { name: "Case two implication body", text: "黄色 tie 框来自 Faster R-CNN\n而非 DeepLabV3 像素类别。\n系统能检测部分配件，但尚未完成衬衫、西装裤或领带的专用解析。", x: 808, y: 508, w: 390, h: 112, size: "16pt", color: C.ink });
    source(slide, `数据来源：results/manifest.json · ${menswear.input} · 检测 ${menswear.detection_ms.toFixed(1)} ms / 分割 ${menswear.segmentation_ms.toFixed(1)} ms`);
  }

  // 11. Technical conclusion and next steps.
  {
    const slide = baseSlide(presentation, {
      index: 11,
      title: "结论：系统功能已实现，细粒度服装解析是下一阶段",
      subtitle: "课题由可运行代码、真实输出、测试结果和明确的能力边界共同支撑",
    });
    addText(slide, { name: "Completed heading", text: "已经完成的工作", x: 74, y: 194, w: 500, h: 34, size: "21pt", color: C.black, bold: true });
    addRule(slide, "Completed rule", 74, 238, 480, C.teal, 2);
    addText(slide, { name: "Completed body", text: `两个预训练模型的加载与官方预处理\n\n检测过滤、嵌套框去重、ROI 掩码约束\n\n四联图、JSON 清单、单图与目录批处理\n\n${unitPassed} 项默认测试通过${integrationPassed ? "，端到端检查通过" : ""}`, x: 74, y: 266, w: 500, h: 250, size: "18pt", color: C.ink });
    addText(slide, { name: "Next heading", text: "需要继续完成", x: 650, y: 194, w: 500, h: 34, size: "21pt", color: C.black, bold: true });
    addRule(slide, "Next rule", 650, 238, 520, C.amber, 2);
    addText(slide, { name: "Next body", text: "建立带像素掩码的细粒度服装数据集\n\n微调检测与分割模型，增加 mAP、IoU 指标\n\n区分衬衫、外套、裙装、裤装和配饰掩码\n\n优化推理速度后进行多轮稳定性和部署测试", x: 650, y: 266, w: 520, h: 250, size: "18pt", color: C.ink });
    addRect(slide, { name: "Takeaway background", x: 74, y: 570, w: 1130, h: 76, fill: C.amberSoft, radius: 16 });
    addText(slide, { name: "Takeaway", text: "代码负责把模型变成系统，测试与真实结果负责证明系统确实完成了这些功能。", x: 102, y: 588, w: 1074, h: 38, size: "19pt", color: C.black, bold: true, align: "center" });
    source(slide, "项目：github.com/weiki19/fashionlens-fashion-vision-demo；技术实现见 fashionlens/、tests/、results/");
  }

  for (const [index, renderedSlide] of presentation.slides.items.entries()) {
    const stem = `slide-${String(index + 1).padStart(2, "0")}`;
    const png = await presentation.export({ slide: renderedSlide, format: "png", scale: 1 });
    await fs.writeFile(path.join(BUILD, `${stem}.png`), new Uint8Array(await png.arrayBuffer()));
  }
  const draft = await PresentationFile.exportPptx(presentation);
  await draft.save(DRAFT);

  const SKILL_DIR = "C:/Users/栾志伟/.codex/plugins/cache/openai-primary-runtime/presentations/26.1218.11356/skills/presentations";
  const { finalizePresentation } = await import(
    pathToFileURL(path.join(SKILL_DIR, "container_tools/artifact_tool_utils.mjs")).href
  );
  const receipt = path.join(BUILD, "FashionLens_答辩.validation.json");
  const result = await finalizePresentation({
    explicitTotalSlideCount: 11,
    requiredNativeTableOwnerSlides: [8],
    workspaceDir: ROOT,
    candidatePath: DRAFT,
    finalPath: FINAL,
    pythonExecutable: "C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1209-1414-0_26.1209.1414.0_x64__3k8sg7r9htsxt/dependencies/python/python.exe",
    integrityValidatorPath: path.join(SKILL_DIR, "container_tools/inspect_presentation_package_integrity.py"),
    layoutValidatorPath: path.join(SKILL_DIR, "container_tools/inspect_presentation_layout_geometry.py"),
    layoutArgs: [
      "--expected-slide-size-emu", "12192000,6858000",
      "--validate-bullet-geometry",
      "--require-native-table-slide", "8",
    ],
    fontPolicy: { basis: "design", families: [FONT] },
    verifyArtifactToolImport: true,
    receiptPath: receipt,
  });
  console.log(JSON.stringify({ final: FINAL, receipt, summary: result?.summary ?? "validated" }, null, 2));
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
