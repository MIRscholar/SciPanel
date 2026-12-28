# SciPanel

SciPanel 是一个面向科研绘图的 **Microsoft PowerPoint VBA 加载项**，把常用的组图、标注、图像处理与高清导出功能集中到 PowerPoint 功能区的 `SciPanel` 选项卡中，适合制作论文图版、汇报插图和期刊投稿图片。

> **从原始实验图到投稿图版：免费开源、Windows 零依赖、真实公开样本实测**
>
> 成对使用：[IQA_Tools](https://github.com/MIRscholar/IQA_Tools)（ImageJ 定量与 QC 核查）→ SciPanel（PowerPoint 组图、伪彩、标注与期刊尺寸导出）。先定量、后成图，一站式完成论文图版。

当前版本：**v3.6.0**

![SciPanel 功能总览](docs/images/banner/overview.png)

## 功能演示

### 快速开始

![四步开始使用 SciPanel](docs/images/workflows/quick-start.png)

### 一键组图与面板标签

![一键组图与面板标签效果](docs/images/demos/demo-grid.png)

按住 Ctrl 多选至少 2 张图片后点击“一键组图”，可设置列数、横纵间距、外边距、组图总宽、是否自动缩放以及是否自动添加 A/B/C 面板标签；示例为 2×2 网格、总宽 17.5 cm。

### 制作放大图

![制作放大图对话框](docs/images/features/inset-dialog.png)

![制作放大图效果](docs/images/demos/demo-inset.png)

在预览图上拖动框选要放大的区域，也可直接输入选区宽/高（pt）或勾选“正方形”精确框选。自动模式在左右放置时放大到与主图等高、上下放置时与主图等宽，并自动计算与标注放大倍数（图中为 ×2.94）；连接线和放大图会自动组合，也支持手动指定倍数。

### 多通道荧光合并

![多通道荧光合并效果](docs/images/demos/demo-channels.png)

按住 Ctrl 选择 2–3 张同像素尺寸的单通道图片（按阅读顺序对应通道 1/2/3），选择 DAPI、GFP、RFP、mCherry、Cy5 等预设或自定义颜色与强度，一键生成合并彩色图并保留源图。

### 伪彩处理

![灰度转 Fire 伪彩前后对比](docs/images/demos/demo-imageproc.png)

选中图片后选择 Fire、Viridis、Plasma、Jet 等 13 种 LUT 之一，可设置亮度截断与反相；处理结果保留原位置、大小、裁剪和边框。

### 显著性标注

![显著性标注效果](docs/images/demos/demo-signif.png)

选中要比较的对象后可添加 `*`、`**`、`***`、`ns`、p 值等显著性文字，或绘制比较括号/箭头；可设置位置、偏移、字号与颜色。示例展示了比较括号 `***` 与文字符号 `ns`。

> 演示图使用 ImageJ 官方随附的真实显微样本（三通道免疫荧光、去卷积荧光、扫描电镜与明场显微）制作，不含 AI 生成图片；具体素材出处与许可说明见 [docs/images/README.md](docs/images/README.md)。
>
> 更多功能截图与补充规范见 [docs/images/README.md](docs/images/README.md)。

## 功能特性

- **组图与排版**：一键组图、拼图模板、对齐与分布、横向/纵向排列、同宽/同高/同尺寸、位置与尺寸复制粘贴、格式刷、图文同缩。
- **标签与图注**：A/B/C 面板标签（多种样式与位置）、自动编号图注/图片标题、更新标签与图号。
- **制作放大图**：在预览图上拖动框选放大区域，也可直接输入选区宽高（pt）或勾选“正方形”精确框选；支持自动匹配（左右同高 / 上下同宽并自动标注倍数）与手动指定倍数，可生成连接线并自动组合。
- **科研标注**：图片标尺、圆角标注框与指向箭头、图例生成、显著性标注（`*`、`**`、`***`、`ns`、p 值等）、图版质检。
- **裁剪与调色**：统一裁剪比例、复制/粘贴裁剪、裁剪与格式刷、批量亮度/对比度、重置调色。
- **图像处理**：批量旋转/翻转/灰度/反相/自动对比度/白平衡、伪彩 LUT（13 种）、多通道荧光合并（2/3 通道）。
- **科研配色**：Nature/NPG、Science/AAAS、Cell Press、Lancet、Okabe-Ito、Tol Bright 等配色方案，以及色盲模拟。
- **导出与素材**：高清导出 PNG/JPEG/TIFF/PDF、期刊尺寸预设（mm/DPI）、选区拼图（白底/透明 PNG）、导出原图、复制大图、批量插入图片与打开原图、本地素材库。
- **富文本与公式**：Markdown 文本框/转富文本、LaTeX 公式转图片、黑底白字转换。
- **清理与帮助**：按类型清除本插件生成的标注、使用说明与快捷键提示。
- **Prism 对象兼容**：支持 GraphPad Prism 直接粘贴到 PowerPoint 的嵌入对象（Prism OLE），可参与组图、标签、图注、放大图、标尺、裁剪、调色与显著性标注等。
- **组合与形状支持**：已组合的图片/对象以及插入的形状、文本框、图表等都可作为单个图项参与一键组图、拼图模板、面板标签、图注、同尺寸、快捷排列、标尺与样式方案；插入的形状也可勾选“组合为整体”一键组合。

> LaTeX 公式转图片需要本机安装 Python 与 `matplotlib`，其余主要功能不依赖 Python。

## 系统要求

- Windows 系统
- Microsoft PowerPoint 桌面版（Office 2010 及以上，建议 Microsoft 365 / Office 2016+）
- 安装包不需要管理员权限；构建源码需要本机 PowerPoint 与 PowerShell

## 安装

### 方式一：一键安装包（推荐）

1. 打开本仓库的 **Releases** 页面，下载对应版本的 `SciPanel_v<版本>_Setup.exe`。
2. 保存并关闭正在运行的 PowerPoint。
3. 双击安装包，等待提示安装成功。
4. 重新打开 PowerPoint，在功能区顶部点击 `SciPanel` 选项卡即可使用。

安装脚本会把 `SciPanel.ppam` 复制到 `%APPDATA%\Microsoft\AddIns`，并在当前用户的 PowerPoint 注册表项中注册加载项。如果 Windows SmartScreen 提示未知发布者，可选择“更多信息 → 仍要运行”。

### 方式二：压缩包安装

下载 `SciPanel_v<版本>_Setup.zip` 并解压，双击 `Install_SciPanel.bat`；也可以把压缩包里的文件复制到 `%APPDATA%\Microsoft\AddIns` 后手动在 PowerPoint 加载项中启用。卸载可运行 `Uninstall_SciPanel.bat`。

## 从源码构建

构建需要 Windows、Microsoft PowerPoint 桌面版以及 Windows PowerShell。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\build\build.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\build\make_package.ps1
```

- `build\build.ps1` 将 `src\modules\*.bas`、`src\forms\*.vba` 与 `src\forms\specs.json` 注入临时演示文稿，生成 `dist\SciPanel.ppam`。
- `build\make_package.ps1` 调用 Windows 自带的 IExpress，生成 `dist\SciPanel_v<版本>_Setup.exe` 与 `.zip`。
- 版本号由根目录 `VERSION` 与 `src\modules\modSF_Util.bas` 中的 `SF_VERSION` 共同约束，构建与打包脚本会校验两者一致。

## 目录结构

```text
SciPanel/
├─ VERSION                  # 当前版本号
├─ src/
│  ├─ modules/              # VBA 标准模块（核心功能）
│  ├─ forms/                # 用户窗体源码与控件布局 specs.json
│  └─ ribbon/               # 自定义功能区 XML
├─ build/
│  ├─ build.ps1             # 生成 .ppam
│  └─ make_package.ps1      # 生成一键安装包
├─ dist/
│  ├─ install.ps1           # 安装脚本
│  ├─ uninstall.ps1         # 卸载脚本
│  ├─ Install_SciPanel.bat
│  └─ Uninstall_SciPanel.bat
├─ docs/
│  └─ images/               # README 演示图片、界面截图与图片规范
└─ release/                 # 本地存放安装包，用于上传到 GitHub Releases（不提交到 Git）
```

## 说明

- SciPanel 采用纯 VBA 实现，没有外部运行时依赖；所有处理都发生在 PowerPoint 内部。
- 为了兼容已经使用旧版本创建的幻灯片，内部对象标签与数据目录保留 `SciFig_` 前缀，不影响界面显示名称 `SciPanel`。
- 插件文件未做商业代码签名，部分系统可能给出未知发布者提示。
- 建议在批量操作前先保存演示文稿。

## 支持项目

如果 SciPanel 对你的科研绘图有帮助，欢迎到 [GitHub 仓库](https://github.com/MIRscholar/SciPanel) 点一个 **Star**，也可以把它分享给有需要的同学和同事；使用中遇到问题或有改进建议，欢迎提交 Issue。你的支持会帮助这个项目持续更新。也欢迎关注配套的 [IQA_Tools](https://github.com/MIRscholar/IQA_Tools)（ImageJ 影像定量分析工具箱），两个项目可串成「先定量、后成图」的完整工作流。

## 许可证

本项目采用 [MIT License](LICENSE) 开源。

SciPanel 为独立开发的开源项目，未包含或复制任何第三方项目的源代码、图标、截图或说明文字。项目与其他同类工具无隶属、合作或授权关系；功能设计仅针对科研绘图中的通用需求。
