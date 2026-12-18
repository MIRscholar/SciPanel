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
- 演示数据建议使用无版权问题的合成图或自己的示例数据。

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
| `demos/demo-grid.png` | 展示一键组图 2×2、总宽设置和 A/B/C/D 自动标签 |
| `demos/demo-inset.png` | 展示放大图选区框、连接线、自动等高放大和倍数标注 |
| `demos/demo-channels.png` | 展示 DAPI / GFP / Cy5 三通道合并为彩色图并保留源图 |
| `demos/demo-imageproc.png` | 展示原始灰度与 Fire LUT 伪彩处理效果 |
| `demos/demo-signif.png` | 展示比较括号 `***` 与文字符号 `ns` 两种显著性标注方式 |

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
