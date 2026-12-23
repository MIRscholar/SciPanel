# 图片素材目录说明

本目录存放 README 与 GitHub Releases 使用到的演示图片、界面截图和工作流示意图。

## 目录结构

```text
docs/images/
├─ README.md                    # 本说明（不参与 README 展示）
├─ banner/
│  └─ overview.png              # 首页功能总览图（1600×900）
├─ features/
│  └─ inset-dialog.png          # 实际界面截图：制作放大图对话框
├─ demos/
│  ├─ demo-grid.png             # 实际效果：一键组图 + 面板标签（1600×900）
│  ├─ demo-inset.png            # 实际效果：制作放大图（1600×900）
│  ├─ demo-channels.png         # 实际效果：多通道荧光合并（1600×900）
│  ├─ demo-imageproc.png        # 实际效果：灰度 → Fire 伪彩（1600×900）
│  └─ demo-signif.png           # 实际效果：显著性标注（1600×900）
└─ workflows/
   └─ quick-start.png           # 四步快速开始流程图（1600×560）
```

## 命名与规格约定

- 文件名使用小写英文和短横线：`功能-场景.png`，例如 `template-dialog.png`、`demo-annotations.png`。
- 首页总览与演示效果图统一用 16:9（推荐 1600×900）；界面截图推荐宽度 1000–1400 px。
- 优先使用 PNG；单张尽量控制在 500 KB 以内，过大时用图片工具压缩或缩小尺寸。
- 截图前关闭无关窗口，尽量只截取对话框或功能区域；不要包含个人文件名、桌面路径、邮箱等隐私信息。
- 演示图优先使用有明确出处的真实实验图像（如 ImageJ 官方样本、CC0/CC BY 开放获取图像），并在下方“示例素材来源与许可”中登记来源；避免未经说明的 AI 生成图，以免削弱科研用户的信任。

## 在 README 中插入图片

在仓库根目录 `README.md` 中使用相对路径：

```markdown
![图片说明](docs/images/demos/demo-grid.png)
```

带说明文字的图片小节模板：

```markdown
### 功能名称

![功能名称说明](docs/images/features/功能截图.png)

一句话说明操作路径与可设置项。

![功能效果](docs/images/demos/对应效果.png)

一句话说明效果图中的关键点（例如自动标签、倍数标注、对比前后）。
```

## 已有图片

| 文件 | 用途 |
|---|---|
| `banner/overview.png` | 首页展示 SciPanel 六大功能模块总览 |
| `workflows/quick-start.png` | 介绍安装与使用的四步流程 |
| `features/inset-dialog.png` | 展示“制作放大图”对话框：预览框选、宽高输入、正方形、自动/手动倍数 |
| `demos/demo-grid.png` | 展示 4 张显微图一键组图 2×2、总宽设置和 A/B/C/D 自动标签 |
| `demos/demo-inset.png` | 展示真实三通道荧光图的选区框、连接线、自动等高放大和 ×2.94 倍数标注 |
| `demos/demo-channels.png` | 展示牛肺动脉内皮细胞 DAPI / Bodipy FL / Texas Red 三通道真实免疫荧光合并为彩色图 |
| `demos/demo-imageproc.png` | 展示微管荧光原始灰度与 ImageJ Fire LUT 伪彩处理前后对比 |
| `demos/demo-signif.png` | 展示比较括号 `***` 与文字符号 `ns` 两种显著性标注方式（示意数据） |

## 示例素材来源与许可

演示图中的显微图像全部来自 **ImageJ 官方示例数据**（`https://imagej.net/ij/images/`），仅用于展示插件功能，不声称任何对应生物学实验结论；除通道合并与伪彩的显示映射外，未对原始实验图像内容作合成或改写。`demo-signif.png` 为明确标注的示意统计数据。

| 原始素材 | 内容与通道说明 | 下载链接 |
|---|---|---|
| `FluorescentCells.tif` | 牛肺动脉内皮细胞三通道免疫荧光（Molecular Probes 演示切片）：蓝 = DAPI（细胞核）；绿 = Bodipy FL goat anti-mouse IgG（微管蛋白）；红 = Texas Red X-Phalloidin（F-肌动蛋白）。演示时裁去原图右下角 ImageJ 提示文字区域 | [FluorescentCells.zip](https://imagej.net/ij/images/FluorescentCells.zip) · [通道说明](https://imagej.net/ij/images/FluorescentCells.txt) |
| `3_channel_inverted_luts.tif` | 16-bit 三通道去卷积荧光显微图（`C2_mt-vim-ph_dec`） | [3_channel_inverted_luts.tif](https://imagej.net/ij/images/3_channel_inverted_luts.tif) |
| `SmartSEMSample.tif` | 扫描电镜灰度图，含 100 nm 标尺与 EHT/WD/Mag 等成像参数 | [SmartSEMSample.tif](https://imagej.net/ij/images/SmartSEMSample.tif) |
| `Diatoms.jpg` | 硅藻明场显微图 | [Diatoms.jpg](https://imagej.net/ij/images/Diatoms.jpg) |
| `fire.lut` | ImageJ 官方 Fire 伪彩查找表（显示时将前 16 项特殊标记色映射为黑色，避免零强度区域出现青色噪点） | [fire.lut](https://imagej.net/ij/images/fire.lut) |

**许可提示**：ImageJ 1.x 由美国国立卫生研究院（NIH）开发，软件本身为公共领域（[ImageJ Disclaimer](https://imagej.net/ij/disclaimer.html)），示例数据随 ImageJ 分发用于教学与软件演示；其中 `FluorescentCells.tif` 源自 Molecular Probes 演示切片，原始版权归原提供方。本仓库在演示图中注明出处，若需将示例图用于商业宣传或再分发，请按原提供方条款确认授权，或替换为 [Cell Image Library](https://ccdb.ucsd.edu/) 等明确标注 Public Domain / CC BY 的开放获取显微图像。

## 后续可补充的截图清单（建议）

| 建议文件名 | 展示内容 | 建议放置目录 |
|---|---|---|
| `features/ribbon.png` | PowerPoint 功能区 `SciPanel` 选项卡与功能分组 | `features/` |
| `features/template-dialog.png` | 拼图模板的 5 种布局设置 | `features/` |
| `features/export-dialog.png` | 高清导出设置（格式、DPI、期刊尺寸预设） | `features/` |
| `features/preset-dialog.png` | 样式方案保存与一键套用 | `features/` |
| `demos/demo-scalebar-callout.png` | 图片标尺、圆角标注框与图例效果 | `demos/` |
| `demos/demo-colors.png` | 科研配色与色盲模拟对比效果 | `demos/` |
| `demos/demo-template.png` | 拼图模板生成的完整图版 | `demos/` |

补充截图后，在根目录 `README.md` 的“功能演示”小节追加对应图片与说明即可。
