# SciPanel

SciPanel 是一个面向科研绘图的 **Microsoft PowerPoint VBA 加载项**，把常用的组图、标注、图像处理与高清导出功能集中到 PowerPoint 功能区的 `SciPanel` 选项卡中，适合制作论文图版、汇报插图和期刊投稿图片。

当前版本：**v3.4.0**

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
└─ release/                 # 本地存放安装包，用于上传到 GitHub Releases（不提交到 Git）
```

## 说明

- SciPanel 采用纯 VBA 实现，没有外部运行时依赖；所有处理都发生在 PowerPoint 内部。
- 为了兼容已经使用旧版本创建的幻灯片，内部对象标签与数据目录保留 `SciFig_` 前缀，不影响界面显示名称 `SciPanel`。
- 插件文件未做商业代码签名，部分系统可能给出未知发布者提示。
- 建议在批量操作前先保存演示文稿。

## 许可证

本项目采用 [MIT License](LICENSE) 开源。
