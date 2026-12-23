# FashionLens

**基于预训练模型的时尚图像目标检测与语义分割演示系统**

FashionLens 是《时尚智能》课程项目。它使用 torchvision 提供的预训练
Faster R-CNN 定位人物与配件，使用 DeepLabV3 生成逐像素语义预测，再用
检测框并集约束掩码显示范围，输出可复核的四联图与结构化运行清单。

![FashionLens 在男装西装与领带图片上的真实输出](results/05_menswear_suit_tie_fashionlens.png)

## 能力与边界

- Faster R-CNN 使用 ResNet-50 + FPN 的 COCO 权重，保留 `person`、
  `backpack`、`umbrella`、`handbag`、`tie`、`suitcase` 六类。
- DeepLabV3 使用 ResNet-50 的通用权重，给出 21 类逐像素预测。
- 两个模型分别执行；程序以保留检测框的并集构成 ROI，将 ROI 外掩码置零。
- **这不是专用服装解析器。** 通用 DeepLabV3 权重没有衬衫、外套、裤子、
  裙子等细粒度服装类别；本仓库不把 `person` 掩码改名为服装解析结果。
- 男装示例检出了 `person` 与 `tie`，但分割掩码仍只有 `person`。论文将
  这一现象作为“检测框与像素类别不等价”的直接证据。

## 数据来源与训练方式

- Faster R-CNN 与 DeepLabV3 均直接使用 torchvision 官方 COCO 预训练权重。
  COCO 2017 train 的通用检测数据约为 11.8 万张图、86 万个实例标注；
  DeepLabV3 使用映射为 21 个 VOC 兼容类别的 COCO 分割监督。
- torchvision 公开参考配方给出的数量级为：Faster R-CNN 使用 8 张 V100、
  26 个 epoch；DeepLabV3 使用 8 张 V100、每卡批大小 4、脚本默认 30 个
  epoch。它们用于说明官方模型训练规模。
- 本项目没有重新训练或微调：反向传播、优化器更新、自建训练集和微调轮数
  均为 0。`examples/` 中的 5 张公开授权图只做推理演示。

## 仓库内容

| 路径 | 内容 |
| --- | --- |
| `fashionlens/` | 模型加载、预处理、过滤、ROI 约束、渲染与命令行实现 |
| `tests/` | 11 项快速测试：数据处理、官方 transforms、清单元数据、可视化 |
| `examples/` | 5 张开放授权输入图及逐图许可说明 |
| `results/` | 5 张真实输出四联图与 `manifest.json` |
| `docs/architecture.md` | 系统流程、设计决策与能力边界 |
| `docs/development-log.md` | 按提交顺序记录开发与修正过程 |
| `docs/assets/FashionLens_demo.mp4` | 由真实运行清单与输出图制作的 22 秒演示视频 |
| `scripts/` | 架构图、演示视频、Word 论文、PPT 与视频嵌入脚本 |
| `deliverables/` | 已逐页渲染检查的 Word 论文与 PPT 答辩稿 |

## 环境

本项目在 Windows、Python 3.12、CPU 版 PyTorch 2.16.0 与 torchvision
0.29.2 上完成实际运行。支持 CUDA 的安装可直接使用 `--device cuda`。

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

本次验证过的精确环境保存在 `requirements.lock.txt`：

```powershell
python -m pip install --extra-index-url https://download.pytorch.org/whl/cpu -r requirements.lock.txt
```

首次推理会从 PyTorch 官方地址下载两组权重。权重不会进入 Git，仓库也不
包含课程要求原文、课程 PPT、本地选题底稿或任何图书馆访问链接。

## 使用

处理目录：

```powershell
python -m fashionlens.cli --input examples --output results --device auto
```

处理单张图片：

```powershell
python -m fashionlens.cli --input examples\05_menswear_suit_tie.jpg `
  --output my-results --device auto --det-threshold 0.55 --mask-alpha 0.48
```

每张 PNG 包含四个面板：

1. 输入原图；
2. Faster R-CNN 检测框与置信度；
3. DeepLabV3 未加约束的通用语义预测；
4. ROI 约束可视化：检测框并集外显示背景，并集内保留原语义掩码。

`results/manifest.json` 记录模型权重 URL、设备、检测框、ROI 覆盖率、
ROI 内类别和两阶段耗时。

## 已验证结果

最终运行配置为 CPU、最长边 960 px、检测阈值 0.55、掩码透明度 0.48。

| 图像 | 保留的检测 | ROI 内语义类别 | 检测 / ms | 分割 / ms |
| --- | --- | --- | ---: | ---: |
| 秀场造型 1 | person 1.00；person 0.93 | person、tvmonitor | 1355 | 1975 |
| 秀场造型 2 | person 0.99 | person、tvmonitor | 1265 | 1162 |
| 室内造型 | person 1.00 | person、sofa | 1288 | 1169 |
| 户外裙装 | person 0.99 | person | 1416 | 1597 |
| 男装西装 | person 1.00；tie 1.00 | person | 1289 | 1328 |

五张图的平均检测耗时为 1322.4 ms，平均分割耗时为 1446.2 ms。检测计时
从模型前向开始，到原始输出同步并复制回 CPU 为止；分割另含 logits 恢复
原图尺寸、argmax 和回传 CPU。两者都不含官方输入 transforms、目标过滤、
ROI 构造和 PNG 渲染，因此不是端到端总延时，也不是数据集精度。

`results/manifest.json` 还记录完整 CLI 参数、Git SHA、平台、Python 与关键
包版本、UTC 时间、计时范围、两个官方权重 URL 和 SHA-256。`results/verification.json`
保存快速测试及真实模型 smoke test；`results/reproducibility.json` 保存两次
独立运行的比较：检测数据、ROI、语义类别、像素统计及五张 PNG 的 SHA-256
完全一致，允许变化的只有计时与运行时间。

## 测试

```powershell
python -m pytest
```

默认结果为 `11 passed`。可选端到端检查命令为：

```powershell
python scripts\verify_inference.py
```

开发中实际发现并修正了类别过滤、权重预处理与
同类别嵌套重复框三个问题，过程见 `docs/development-log.md` 和 Git 历史。

## 课程交付

- `deliverables/FashionLens_课程论文.docx`：14 页；正文段落中统计到
  8460 个汉字；中文正文为宋体五号、西文与数字为 Times New Roman，标题
  统一黑色；包含 11 条参考文献、训练数据与规模专节、真实结果表、缩小后的
  架构图与 3 组代表性四联图；论文不包含项目仓库地址。
- `deliverables/FashionLens_答辩.pptx`：12 页、16:9；含训练说明页、
  已嵌入并自动播放的 22 秒演示视频、GitHub 仓库与 README 实机截图、
  仓库地址、可编辑代码页和原生数据表。
- 公开仓库：<https://github.com/weiki19/fashionlens-fashion-vision-demo>

重新生成材料：

```powershell
# 架构图与 Word（需要本地 python-docx、matplotlib；PPT 需要仓库所用
# OpenAI primary runtime 的 Artifact Tool Node 环境）
python scripts\build_architecture.py
python scripts\build_paper.py
python -m pip install -r requirements-video.txt
python scripts\build_demo_video.py
node scripts\build_slides.mjs
.\scripts\embed_demo_video.ps1
```

## 示例图许可

软件采用 MIT License。`examples/` 中的第三方照片继续遵循各自许可证，
作者、原始 Wikimedia Commons 页面与许可链接见
[`examples/ATTRIBUTION.md`](examples/ATTRIBUTION.md)。由此生成的结果图
属于相应照片的改编，不因软件 MIT License 而改变其许可。
