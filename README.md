# SlideSCI for Mac

在 Mac 版 Microsoft PowerPoint 顶部使用 SlideSCI 科研组图工具。安装后，普通演示文稿会自动显示「SlideSCI」和「SlideSCI(2)」两个选项卡。

[下载 Mac 安装包](https://github.com/try2love/slideSCI_for_mac/releases) · [功能清单](docs/功能清单.md) · [测试范围](docs/测试范围.md)

当前以公开测试版发布。系统要求为 macOS 15 或更新、桌面版 PowerPoint 16.82 或更新。安装包包含 Apple Silicon / Intel 通用程序；已在 Apple Silicon、PowerPoint 16.105 上实测，Intel 真机尚未验证。

保留 Windows 版的两个选项卡、功能分组、命令名称和原图标。标题和标签使用紧凑表单，素材库使用工具栏及缩略图卡片，间距和图文同缩提供数值框与滑块。

## 安装

1. 在 [Releases](https://github.com/try2love/slideSCI_for_mac/releases) 下载 `SlideSCI-for-Mac.zip`。解压后双击「安装 SlideSCI」，点击「安装」。
2. macOS 询问是否允许安装器控制 Microsoft PowerPoint 时，允许本次注册。PowerPoint 如询问是否启用宏，请先核对插件名称 `SlideSCI.ppam`。
3. 打开普通演示文稿。顶部「SlideSCI」提供组图、标注和导出，「SlideSCI(2)」提供格式复制、Markdown 和 LaTeX。两个选项卡随 PowerPoint 启动。

安装器目前使用临时签名，尚未经过 Apple 公证。首次打开可能被 macOS 拦截；确认下载来源及 SHA-256 校验值后，可参照 [Apple 的应用打开说明](https://support.apple.com/102445) 处理“隐私与安全性”中的提示。受组织策略管理的 Mac 可能要求管理员批准。

转换组件已随安装包提供，Markdown 与公式转换在本机完成。若要停用，在 PowerPoint 的「工具 → PowerPoint 加载项」中选择 SlideSCI 并移除。素材保存在用户资源库的 `Application Support/SlideSCI/素材库`。

## 科研组图

- **排列图片**　在画布上多选图片，在「SlideSCI → 图片一键排列」选择排序、排列方式和列数，点击「图片排列」。列间距和行间距使用磅，图宽和图高使用厘米。
- **图题和编号**　选中一组图片，点击「图片下标题」「图片上标题」或「添加标签」。两个分组各有自己的「设置」。更新已有编号时选择标签文本框，点击「更新标签」。
- **跨页复用位置**　在「SlideSCI(2) → 复制格式」展开「复制位置」的小箭头选择基准点。切换到目标页，选择目标对象，点击「粘贴位置」。复制相对位置时，按「顺序」确定参考图，再选标注。
- **伪彩与合并**　选中图片，点击「伪彩」选择通道颜色。合并时选择 2 至 7 张宽高比、旋转角度一致的图片。合并按可见区域叠加，输入图像需已配准。
- **比例尺**　选中图片并打开「比例尺」。核对原图实际视野宽高、标尺长度和单位，选择位置、颜色和编组方式。带有可识别物理标定的 TIFF 会预填视野。
- **放大图**　选中原图，点击「制作放大图」，在预览中拖出区域。再次选择原图可添加另一区域。选中已有区域框或放大图后重新打开命令，可修改该区域。
- **图片来源**　使用「图片来源 → 插入图片」可批量插入图片或视频，原路径保存在替代文字里。「打开原图」会在 Finder 定位文件。需要保留来源和标定时，请使用此入口。
- **文字与公式**　在第二个选项卡选择「插入MD」「插入LaTeX文字」「插入LaTeX SVG」或「插入代码块」。Markdown 表格和可转换的数学式以 PowerPoint 原生对象插入。复杂公式可选矢量 SVG。公式与 Markdown 转换在本机完成。
- **AI 助手**　填写兼容 Chat Completions 的 API 地址和模型。点击「发送」会将本页对象名、文字、位置尺寸及指令发到该地址。可新增或替换文字、移动或缩放对象、调整填充、字色与字号。核对逐项修改后点击「应用修改」。密钥保存在此 Mac 的钥匙串。

## Mac 版操作差异

排列输入框在 Mac 功能区中采用紧凑两行，确保行间距等控件完整显示。窗口使用 macOS 系统控件。素材库、AI 助手、间距和图文同缩在 Mac 对话框中操作；间距和缩放的数值调整在点击「确定」后应用。放大区域移动后，通过「制作放大图」重新确认取图。Finder 拖入画布的文件请通过「插入图片」重新插入以记录来源。比例尺和放大区域编辑目前适用于未旋转的原图。

## 从源码构建

构建需要 macOS、Python 3、Xcode 命令行工具和 Mac 桌面版 PowerPoint。

```sh
python3 -B tools/fetch_pandoc.py
python3 -B tools/build.py
python3 -B tests/check_package.py
```

构建产物位于 `dist/`。首次获取 Pandoc 需要联网，脚本会验证下载文件的 SHA-256。项目使用 AGPL-3.0，依赖来源和许可见 [NOTICE](NOTICE.md)。
