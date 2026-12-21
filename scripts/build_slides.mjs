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

const C = {
  paper: "#F7F4EF",
  white: "#FFFFFF",
  navy: "#17324D",
  teal: "#008F8C",
  tealSoft: "#DCEFED",
  amber: "#F2A541",
  amberSoft: "#FFF0D6",
  ink: "#1F2937",
  muted: "#5C6773",
  line: "#CBD5DF",
  pale: "#EEF2F5",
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
  fill = "none",
}) {
  const shape = slide.shapes.add({
    name,
    geometry: "textbox",
    position: { left: x, top: y, width: w, height: h },
    fill,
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
      : { style: "solid", fill: line, width: 1.2 },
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
    position: { left: x, top: y, width: w, height: 22 },
    fill: color,
    line: { style: "solid", fill: "none", width: 0 },
  });
}

function baseSlide(presentation, { index, title, subtitle = "", dark = false }) {
  const slide = presentation.slides.add();
  slide.background.fill = dark ? C.navy : C.paper;
  if (title) {
    addText(slide, {
      name: "Title",
      text: title,
      x: 64,
      y: 44,
      w: 1152,
      h: 58,
      size: "30pt",
      color: dark ? C.white : C.navy,
      bold: true,
    });
    if (subtitle) {
      addText(slide, {
        name: "Subtitle",
        text: subtitle,
        x: 64,
        y: 108,
        w: 1120,
        h: 52,
        size: "17pt",
        color: dark ? "#D6E0E8" : C.muted,
      });
    }
    if (!dark) addRule(slide, "Title accent", 64, 162, 148, C.teal, 2);
  }
  if (index > 1) {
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
  }
  return slide;
}

function source(slide, text) {
  addText(slide, {
    name: "Source",
    text,
    x: 64,
    y: 682,
    w: 1080,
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

async function main() {
  await fs.mkdir(BUILD, { recursive: true });
  await fs.mkdir(FINAL_DIR, { recursive: true });

  const presentation = Presentation.create({
    slideSize: { width: 1280, height: 720 },
  });

  // 1. Cover
  {
    const slide = presentation.slides.add();
    slide.background.fill = C.navy;
    addRect(slide, { name: "Cover field", x: 0, y: 0, w: 720, h: 720, fill: C.navy });
    await image(slide, "Cover photograph", "examples/05_menswear_suit_tie.jpg",
      { left: 720, top: 0, width: 560, height: 720 }, "contain",
      "男装西装与领带示例照片");
    addText(slide, {
      name: "Cover kicker",
      text: "《时尚智能》课程答辩  ·  2026.12.21",
      x: 68,
      y: 74,
      w: 600,
      h: 36,
      size: "16pt",
      color: "#8ED6D1",
      bold: true,
    });
    addRule(slide, "Cover accent", 68, 128, 84, C.amber, 4);
    addText(slide, {
      name: "Title",
      text: "FashionLens\n基于预训练模型的时尚图像\n目标检测与语义分割演示系统",
      x: 68,
      y: 166,
      w: 610,
      h: 242,
      size: "31pt",
      color: C.white,
      bold: true,
    });
    addText(slide, {
      name: "Subtitle",
      text: "从检测框到人物语义掩码",
      x: 68,
      y: 420,
      w: 600,
      h: 42,
      size: "21pt",
      color: C.amber,
    });
    addText(slide, {
      name: "Presenter",
      text: "栾志伟\n武汉纺织大学",
      x: 68,
      y: 560,
      w: 480,
      h: 76,
      size: "17pt",
      color: "#D6E0E8",
    });
    addText(slide, {
      name: "Cover image credit",
      text: "封面照片：Alon Ben David，Channel10israel，CC BY-SA 4.0",
      x: 68,
      y: 681,
      w: 610,
      h: 22,
      size: "10.5pt",
      color: "#AEBBC7",
    });
  }

  // 2. Course connection and scope
  {
    const slide = baseSlide(presentation, {
      index: 2,
      title: "课程任务指向一个明确问题：让两种视觉输出协同工作",
      subtitle: "保留教材中的预训练模型与低门槛流程，同时补充可验证的融合规则",
    });
    addText(slide, {
      name: "Left heading",
      text: "课程给出的技术起点",
      x: 72, y: 196, w: 510, h: 36,
      size: "20pt", color: C.teal, bold: true,
    });
    addRule(slide, "Left heading rule", 72, 240, 500, C.teal, 2);
    addText(slide, {
      name: "Left body",
      text: "Faster R-CNN：定位目标并给出类别置信度\n\nDeepLabV3：为像素分配通用语义类别\n\n课程目标：输入时尚图片，输出检测框与掩码",
      x: 72, y: 268, w: 510, h: 320,
      size: "18pt", color: C.ink,
    });
    addText(slide, {
      name: "Right heading",
      text: "FashionLens 的设计选择",
      x: 654, y: 196, w: 548, h: 36,
      size: "20pt", color: C.amber, bold: true,
    });
    addRule(slide, "Right heading rule", 654, 240, 548, C.amber, 2);
    addText(slide, {
      name: "Right body",
      text: "用六类检测框的并集限定掩码显示区域\n\n明确区分通用语义分割与专用服装解析\n\n把真实运行、失败案例和开发提交纳入交付",
      x: 654, y: 268, w: 548, h: 320,
      size: "18pt", color: C.ink,
    });
    source(slide, "来源：课程 PPT 第141–163张；FashionLens 论文第1、2章");
  }

  // 3. Principle contrast
  {
    const slide = baseSlide(presentation, {
      index: 3,
      title: "检测回答“在哪里”，分割回答“哪些像素属于哪一类”",
      subtitle: "两条分支相互补充，但不共享类别定义",
    });
    addRect(slide, { name: "Detector panel", x: 64, y: 190, w: 550, h: 378, fill: C.white, line: C.teal, radius: 18 });
    addRect(slide, { name: "Segmenter panel", x: 666, y: 190, w: 550, h: 378, fill: C.white, line: C.amber, radius: 18 });
    addText(slide, { name: "Detector heading", text: "Faster R-CNN · 两阶段检测", x: 94, y: 214, w: 480, h: 38, size: "22pt", color: C.teal, bold: true });
    addText(slide, { name: "Detector body", text: "ResNet-50 + FPN\n区域建议网络生成候选框\nRoI 特征同时预测类别与框偏移\n\n输出：person、tie 等离散目标", x: 94, y: 270, w: 485, h: 250, size: "18pt", color: C.ink });
    addText(slide, { name: "Segmenter heading", text: "DeepLabV3 · 逐像素分类", x: 696, y: 214, w: 480, h: 38, size: "22pt", color: "#C5750A", bold: true });
    addText(slide, { name: "Segmenter body", text: "ResNet-50 深层特征\nASPP 并行空洞卷积与全局池化\nargmax 生成逐像素类别\n\n输出：人物区域等通用语义掩码", x: 696, y: 270, w: 485, h: 250, size: "18pt", color: C.ink });
    addText(slide, { name: "Boundary statement", text: "关键边界：本项目的 tie 框来自检测分支；DeepLabV3 的 person 掩码不会自动拆成衬衫、西装裤或领带。", x: 84, y: 595, w: 1110, h: 56, size: "17pt", color: C.navy, bold: true });
    source(slide, "来源：黄健、张钢[3]；田萱等[2]；严毅等[6]；torchvision 官方预训练权重");
  }

  // 4. Architecture
  {
    const slide = baseSlide(presentation, {
      index: 4,
      title: "系统流程：先独立预测，再在输出层建立约束",
      subtitle: "检测框并集形成 ROI；ROI 外的语义类别统一视为背景",
    });
    await image(slide, "Architecture diagram", "docs/assets/architecture.png",
      { left: 138, top: 180, width: 1004, height: 493 }, "contain",
      "FashionLens 系统架构图");
    source(slide, "来源：docs/architecture.md；scripts/build_architecture.py");
  }

  // 5. Development evidence
  {
    const slide = baseSlide(presentation, {
      index: 5,
      title: "三次修正让演示从“能跑”变成“可核验”",
      subtitle: "测试、真实推理和目视检查分别发现了不同层次的问题",
    });
    const rows = [
      ["01", "类别过滤", "完整 COCO 类别表被误当成允许标签表", "固定为六类，并测试无关类别不会进入结果"],
      ["02", "权重预处理", "0–255 输入与缺少 ImageNet 归一化导致整图误判", "调用两组官方 transforms；掩码恢复到原图尺寸"],
      ["03", "嵌套框去重", "同一人物出现全身框与上身高分框", "同类别、包含率 ≥85% 时抑制低分框；不同类别保留"],
    ];
    rows.forEach((r, i) => {
      const y = 192 + i * 132;
      addText(slide, { name: `Step ${i + 1} number`, text: r[0], x: 74, y, w: 68, h: 44, size: "24pt", color: i === 0 ? C.teal : i === 1 ? C.amber : "#C5750A", bold: true });
      addText(slide, { name: `Step ${i + 1} title`, text: r[1], x: 150, y, w: 190, h: 40, size: "20pt", color: C.navy, bold: true });
      addText(slide, { name: `Step ${i + 1} issue`, text: r[2], x: 348, y: y - 1, w: 370, h: 80, size: "16.5pt", color: C.muted });
      addArrow(slide, `Step ${i + 1} arrow`, 730, y + 10, 56, C.line);
      addText(slide, { name: `Step ${i + 1} fix`, text: r[3], x: 805, y: y - 1, w: 390, h: 86, size: "16.5pt", color: C.ink, bold: i === 1 });
      if (i < 2) addRule(slide, `Step ${i + 1} divider`, 74, y + 104, 1120, C.line, 1);
    });
    addText(slide, { name: "Evidence count", text: "10 项单元测试通过  ·  5 张真实输出  ·  1 份运行清单", x: 150, y: 616, w: 1000, h: 40, size: "20pt", color: C.navy, bold: true });
    source(slide, "来源：tests/；提交 d134710（官方 transforms）、b2de053（嵌套框抑制）；docs/development-log.md");
  }

  // 6. Inputs and settings
  {
    const slide = baseSlide(presentation, {
      index: 6,
      title: "五张开放授权图片，使用同一套配置完成批处理",
      subtitle: "CPU · 最长边 960 px · 检测阈值 0.55 · 掩码透明度 0.48",
    });
    const pics = [
      ["examples/01_runway_chromat_janine.jpg", "秀场全身"],
      ["examples/02_runway_chromat_leyna.jpg", "秀场近全身"],
      ["examples/03_street_style_2023.jpg", "室内街头造型"],
      ["examples/04_street_outfit_bag.jpg", "户外裙装与包袋"],
      ["examples/05_menswear_suit_tie.jpg", "男装西装与领带"],
    ];
    for (const [i, p] of pics.entries()) {
      const x = 54 + i * 236;
      await image(slide, `Input ${i + 1}`, p[0], { left: x, top: 190, width: 208, height: 322 }, "contain", p[1]);
      addText(slide, { name: `Input ${i + 1} label`, text: p[1], x, y: 528, w: 208, h: 36, size: "16pt", color: C.navy, bold: true, align: "center" });
    }
    addText(slide, { name: "Licensing note", text: "来源与许可证逐张列于 examples/ATTRIBUTION.md；结果不进行人工修图、替换检测框或补画掩码。", x: 72, y: 606, w: 1110, h: 40, size: "17pt", color: C.ink });
    source(slide, "来源：examples/；results/manifest.json；核验日期 2026-12-21");
  }

  // 7. Quantitative results table
  {
    const slide = baseSlide(presentation, {
      index: 7,
      title: "检测提供了主体与配件线索，分割仍停留在人物级",
      subtitle: "五张图全部得到 person 掩码；只有男装图额外保留 tie 检测框",
    });
    const table = slide.tables.add({
      rows: 6,
      columns: 5,
      left: 64,
      top: 190,
      width: 790,
      height: 408,
      columnWidths: [165, 190, 210, 110, 115],
      values: [
        ["图像", "保留的目标", "ROI 内类别", "检测/ms", "分割/ms"],
        ["秀场造型 1", "person 1.00；person 0.93", "person；tvmonitor", "1185", "1956"],
        ["秀场造型 2", "person 0.99", "person；tvmonitor", "1270", "1170"],
        ["室内造型", "person 1.00", "person；sofa", "1196", "1124"],
        ["户外裙装", "person 0.99", "person", "1385", "1583"],
        ["男装西装", "person 1.00；tie 1.00", "person", "1254", "1298"],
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
        cell.fill = r === 0 ? C.navy : (r % 2 ? C.white : C.pale);
      }
    }
    const kpis = [
      ["1257.9 ms", "平均检测耗时", C.teal],
      ["1426.3 ms", "平均分割耗时", C.amber],
      ["5 / 5", "结果包含 person 掩码", C.navy],
      ["1", "达到阈值的非人物配件：tie", "#C5750A"],
    ];
    kpis.forEach((k, i) => {
      const y = 194 + i * 104;
      addRect(slide, { name: `KPI ${i + 1} band`, x: 890, y, w: 326, h: 82, fill: C.white, line: k[2], radius: 14 });
      addText(slide, { name: `KPI ${i + 1} value`, text: k[0], x: 912, y: y + 10, w: 286, h: 34, size: "23pt", color: k[2], bold: true });
      addText(slide, { name: `KPI ${i + 1} label`, text: k[1], x: 912, y: y + 48, w: 286, h: 24, size: "13.5pt", color: C.muted });
    });
    source(slide, "来源：results/manifest.json；耗时仅描述本次 CPU 运行，不是数据集精度或跨硬件基准");
  }

  // 8. Runway evidence
  {
    const slide = baseSlide(presentation, {
      index: 8,
      title: "秀场案例：ROI 抑制框外伪彩，框内错误仍然存在",
      subtitle: "检测框并集覆盖 89.4% 图像，但语义预测在框内仍出现 tvmonitor",
    });
    await image(slide, "Runway result panel", "results/01_runway_chromat_janine_fashionlens.png",
      { left: 40, top: 184, width: 670, height: 474 }, "contain",
      "秀场造型的四联图：原图、检测、语义预测与 ROI 融合");
    const bullets = [
      ["保留两个框", "主人物 1.00；右缘局部人物 0.93。二者不是包含关系，因此都保留。"],
      ["约束只改变显示范围", "区域外的非背景像素被置零；区域内的类别错误不会被修正。"],
      ["失败也有信息", "现场显示屏被预测为 tvmonitor，说明舞台背景是稳定干扰源。"],
    ];
    bullets.forEach((b, i) => {
      const y = 198 + i * 136;
      addText(slide, { name: `Observation ${i + 1} heading`, text: b[0], x: 748, y, w: 450, h: 34, size: "19pt", color: [C.teal, C.amber, "#C5750A"][i], bold: true });
      addText(slide, { name: `Observation ${i + 1} body`, text: b[1], x: 748, y: y + 38, w: 450, h: 76, size: "16.5pt", color: C.ink });
    });
    source(slide, "来源：results/01_runway_chromat_janine_fashionlens.png；results/manifest.json");
  }

  // 9. Accessory boundary
  {
    const slide = baseSlide(presentation, {
      index: 9,
      title: "配饰证据揭示边界：检测框与像素类别并不等价",
      subtitle: "同一个系统，一侧漏掉包袋，另一侧成功定位领带但掩码仍只有 person",
    });
    await image(slide, "Street outfit result", "results/04_street_outfit_bag_fashionlens.png",
      { left: 38, top: 184, width: 578, height: 445 }, "contain", "户外裙装与包袋的四联图");
    await image(slide, "Menswear result", "results/05_menswear_suit_tie_fashionlens.png",
      { left: 664, top: 184, width: 578, height: 445 }, "contain", "男装西装与领带的四联图");
    addText(slide, { name: "Street finding", text: "检测只保留 person 0.99。斜挎包与购物袋没有成为 handbag；掩码把部分包袋并入人物色。", x: 62, y: 630, w: 530, h: 54, size: "15.5pt", color: C.ink, bold: true });
    addText(slide, { name: "Menswear finding", text: "检测为 person 1.00 + tie 1.00。分割仍只输出 person，领带框来自检测分支。", x: 688, y: 630, w: 530, h: 54, size: "15.5pt", color: C.ink, bold: true });
    source(slide, "来源：results/04_street_outfit_bag_fashionlens.png；results/05_menswear_suit_tie_fashionlens.png；manifest.json");
  }

  // 10. Conclusion
  {
    const slide = baseSlide(presentation, {
      index: 10,
      title: "结论：这是一套可复核的课程基线，不是专用服装解析器",
      subtitle: "更有价值的交付包含真实结果、失败证据和能复现它们的工程过程",
    });
    addText(slide, { name: "Achieved heading", text: "已经完成", x: 74, y: 194, w: 420, h: 36, size: "22pt", color: C.teal, bold: true });
    addRule(slide, "Achieved rule", 74, 238, 470, C.teal, 2);
    addText(slide, { name: "Achieved body", text: "五个真实结果与一份结构化清单\n\n十项单元测试与三次可见修正\n\n公开仓库保存代码、许可、论文和提交历史", x: 74, y: 266, w: 480, h: 285, size: "18pt", color: C.ink });
    addText(slide, { name: "Next heading", text: "下一步", x: 650, y: 194, w: 480, h: 36, size: "22pt", color: "#C5750A", bold: true });
    addRule(slide, "Next rule", 650, 238, 530, C.amber, 2);
    addText(slide, { name: "Next body", text: "使用带像素掩码的服装数据并统一类别\n\n微调检测头或服装解析模型，增加 mAP、IoU 评价\n\n用多次运行记录均值与波动，再讨论延时和部署", x: 650, y: 266, w: 530, h: 285, size: "18pt", color: C.ink });
    addRect(slide, { name: "Takeaway background", x: 74, y: 572, w: 1130, h: 76, fill: C.amberSoft, radius: 16 });
    addText(slide, { name: "Takeaway", text: "可演示，不等于可替代专用服装解析；把能力边界说清楚，结果才有研究价值。", x: 102, y: 590, w: 1074, h: 38, size: "19pt", color: C.navy, bold: true, align: "center" });
    source(slide, "项目：github.com/weiki19/fashionlens-fashion-vision-demo；论文与答辩材料见仓库 deliverables/");
  }

  // Save draft and render previews for inspection.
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
    explicitTotalSlideCount: 10,
    requiredNativeTableOwnerSlides: [7],
    workspaceDir: ROOT,
    candidatePath: DRAFT,
    finalPath: FINAL,
    pythonExecutable: "C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1209-1414-0_26.1209.1414.0_x64__3k8sg7r9htsxt/dependencies/python/python.exe",
    integrityValidatorPath: path.join(SKILL_DIR, "container_tools/inspect_presentation_package_integrity.py"),
    layoutValidatorPath: path.join(SKILL_DIR, "container_tools/inspect_presentation_layout_geometry.py"),
    layoutArgs: [
      "--expected-slide-size-emu", "12192000,6858000",
      "--validate-bullet-geometry",
      "--require-native-table-slide", "7",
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

