# ChemRevive 化图复生

适用于 Windows x64。[下载 1.2.3 源码](https://github.com/chaobada10086/ChemRevive/archive/refs/tags/v1.2.3.zip)，解压后按下方[源码与构建](#源码与构建)步骤生成单文件程序 ChemRevive-1.2.3.exe。扫描、修复、导出 CDX 和离线转换 CDXML 都无需安装 Python、Office 或 ChemDraw。在 Office 中双击编辑仍需要注册了相应 OLE 类的 ChemDraw。

## 关于

点击主窗口右上角的「关于」可以查看作者 [chaobada](https://github.com/chaobada10086) 和项目链接。

**[MoleculeStudio](https://github.com/chaobada10086/MoleculeStudio) · 为 AI 时代而生的有机化学绘图工具**

接入你的 AI 服务，一句话就能让助手画出分子、标上名称。文献里的结构图也能变成可编辑的原子和化学键，复杂分子不必从头画。

**下载 MoleculeStudio**　[点击前往微软商店下载安装](https://apps.microsoft.com/detail/9nc68npqh23x) · [GitHub 下载](https://github.com/chaobada10086/MoleculeStudio/releases/latest)

## Word 双击助手

如果已修复的图片双击只能选中，请打开 ChemRevive 1.2.3 并保持运行，可以最小化。打开可信的可编辑 .docx，确认“Word 双击助手”勾选并显示已连接，再双击 ChemDraw 图。已经修好的文件可以直接使用，无需重新导出。请只运行一个助手实例。

word_edit.py 通过 Word 的 WindowBeforeDoubleClick 事件接收双击，匹配普通和 x64 版 ChemDraw.Document.6.0 行内嵌入对象，交由 Word 的 OLEFormat.DoVerb(0) 打开嵌入编辑器。仅在开启期间作用于同一会话中已连接的 Word 文档，包括没有拖进本工具的文档。取消勾选或退出即断开。不写入宏，不修改注册表。检测到 ChemDraw 时默认开启。

这个功能需要 Word 和 ChemDraw，无法为只读文档、受保护视图、纯图片、浮动形状、外部链接或 PowerPoint 接管双击。它解决 Word 中某些对象双击不响应的问题，不能保证关闭助手后 Word 原生双击可用。扫描显示“正常”只表示 CDX 数据结构有效。文档包修复与离线提取不依赖助手。

## 使用

1. 拖入一个或多个 .docx、.pptx，也可以点击添加文件。Word 显示正文或页眉等区域与图片序号，PPT 显示幻灯片顺序和图序。普通图片也会列出，无法据此判断它原来是否属于 ChemDraw。
2. 点击“一键修复并导出”。默认生成同目录的 xxx_repaired.docx 或 xxx_repaired.pptx。已有文件自动加序号。左下角可指定目录，单文档还可改名。没有可修复对象时不生成文档。蓝色表示副本通过了结构和 CDX 回读检查。后续操作继续读取原件。
3. 可勾选同时导出源文件，或点“仅提取源文件”。默认仅导出原文档中可恢复的受损图，包含 OLE 损坏与退化为纯图两类。已修复副本若全部正常，默认不会提取，请使用原文档。可手动切换为全部源文件。每个文档的文件存放在独立的 xxx_sources_ 随机后缀目录中。文件名前缀为文档内扫描顺序，可能跳号。
4. 勾选 CDXML 会同步保留 CDX。默认使用“离线整图”，按 CDX 文档对象树转换。支持多箭头、无原子的流程图、文字及嵌入图片。写出前核对页面、节点、键、箭头、文字、图形等对象数量。特殊字体、属性、标注与排版仍可能发生变化，请保留 CDX 核对。检测到 ChemDraw 时可切换为原生转换，使用本机 COM，可能受授权、弹窗或已运行的实例影响。只处理可信文档。

## 源码与构建

在 Windows x64 安装 Python 3.12，确保 python 在 PATH 中。双击 build.cmd 或在项目目录手工运行以下命令。单文件输出位于 dist。

```powershell
python -m pip install -r requirements.txt
python selftest.py
python app.py
python -m PyInstaller --noconfirm --onefile --windowed --name ChemRevive-1.2.3 --hidden-import win32com.server.policy --hidden-import win32com.server.util --hidden-import win32com.server.dispatcher --icon logo.ico --add-data "pycdxml/cdxml_converter/*.yml:pycdxml/cdxml_converter" --add-data "pycdxml/LICENSE.txt:pycdxml" app.py
```

- app.py 负责 PySide6 界面、QThread 批处理、源文件导出及 ChemDraw COM 调用。
- storage.py 解析 EMF+、CDIF 和 CDX，通过 ole32 的 IStorage、IStream 操作复合文件。
- office.py 扫描关系、修复 Word 和 PPT 标记，并回读临时副本后发布。
- offline.py 使用随源码提供的 PyCDXML 转换模块。可用 ChemRevive-1.2.3.exe --offline-cdxml 文件.cdx 将一个或多个空格分隔的 CDX 文件转换到各自所在目录，目标文件需不存在。
- selftest.py 使用合成记录和最小 ZIP 样本检查边界、CLSID、流和两类修复。无需安装 Office。
- requirements.txt、build.cmd 和 logo.ico 分别为依赖、打包脚本和应用图标。

## 适用范围

支持常规 Transitional OOXML 的 Word drawing/object 和幻灯片 pic/oleObj。缺失 CDIF 且没有有效 CONTENTS 的图片不能恢复。无法修复本机 OLE 注册、受保护视图或 Office 策略问题。加密、数字签名、Strict OOXML、特殊兼容分支、旧式 VML 纯图片和复杂浮动布局未保证兼容。转换为 OLE 后请核对环绕、裁剪、旋转和显示尺寸。保留原件。


## 第三方组件

ChemRevive 使用 Joos Kiener 的 PyCDXML 0.1.6-beta 中与 CDX 转换有关的代码和数据，来源为 https://github.com/kienerj/pycdxml 。随附源码包含 pycdxml 目录及其 GPLv3 许可文本。此版本移除了未使用的 RDKit 导入，增加了中文注释编码回退和无样式文本保留。构建时使用所附目录，无需另装 pycdxml。其余依赖及版本列在 requirements.txt 中。

## 许可证

Copyright © 2026 chaobada. 本项目按 [GNU GPL v3.0](LICENSE) 发布。PyCDXML 的许可文本保留在 [pycdxml/LICENSE.txt](pycdxml/LICENSE.txt)。
