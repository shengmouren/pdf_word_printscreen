# 本地 PDF 转 Word

将 PDF 保存为 Word 的 `.docx` 文件。转换、表格分析和中英文 OCR 均在本机运行。发行包内含 CPU 识别模型，首次转换也可断网使用。

## 打开软件

在 [GitHub Releases 下载 Windows、银河麒麟或通用 Linux 的离线包](https://github.com/shengmouren/pdf_word_printscreen/releases/latest)。

- **Windows x64**　解压 `PDFWord-Windows-x64.zip`，进入 `PDFWord` 文件夹，双击 `PDFWord.exe`。移动软件时请保留旁边的 `_internal` 文件夹。
- **银河麒麟 x86_64，glibc 2.31**　选择 `PDFWord-Kylin-x86_64-glibc2.31.tar.gz`。在压缩包所在目录运行以下命令，软件会解压到独立的 `PDFWord-Kylin` 文件夹。离线包中已包含 Python 和 OCR 模型。

```bash
tar -xzf PDFWord-Kylin-x86_64-glibc2.31.tar.gz
./PDFWord-Kylin/PDFWord
```

- **Ubuntu 24.04 x86_64 或兼容桌面**　`PDFWord-Linux-x86_64.tar.gz` 也使用 glibc 2.31 兼容构建。图形界面使用系统中文字体，无桌面的机器可使用命令行。

```bash
tar -xzf PDFWord-Linux-x86_64.tar.gz
./PDFWord/PDFWord
```

将一个 PDF 拖入窗口，或在文件管理器中复制文件，回到窗口按 **Ctrl+V**。也可以点击 **选择 / 搜索**，按文件名搜索当前目录和子目录。打开或保存文件时，按 **Ctrl+L** 可粘贴文件夹地址并按回车跳转。

点击 **转换为 Word**，完成后可点 **打开结果** 或 **打开输出文件夹**。若同名 Word 文件正在被占用，请先关闭文档或更改保存位置。

## 截图与提取文字

打开软件后按 **Ctrl+Alt+S** 或点 **区域截图**，拖动框选，按 Esc 取消。点 **保存图片** 可直接选择位置保存原分辨率 PNG。需要取字时点 **提取文字**，识别结果可以编辑、复制，或点 **保存文字** 另存为 UTF-8 TXT。已有截图也可通过主窗口的 **图片文件取字** 或 **剪贴板图片取字** 打开。截图和取字均在本机完成。

Windows 和 X11 桌面支持在其他应用中呼出截图。快捷键被占用或使用 Wayland 时，按钮会标明“窗口内”，也可以直接点击截图。Wayland 使用系统截图授权窗口。

## 选择转换方式

| 你的用途 | 选择 | Word 中的内容 |
| --- | --- | --- |
| 修改电子 PDF 的正文、图片或表格 | 连续正文（默认） | 按自然段合并文字，跨原页的段落可继续编辑。图片嵌入正文，表格使用 Word 单元格，随文字增删自动重排。 |
| 保留印章、图纸、票据或复杂排版 | 保留原貌 | 按原比例渲染每一页并嵌入 Word。页内文字和表格随整页图片缩放。 |
| 修改扫描页上的文字和表格 | 连续正文 | 在本机进行 OCR，把识别到的文字合并成段落，把有边框的表格写入单元格。 |

连续正文会把重复页眉页脚放入 Word 对应区域，并使用自动页码。相同纸型的正文可以跨页流动，实际页数由阅读软件、字体和编辑后的内容决定。表格行高可随内容增长，接近列宽的短标签会使用 Word 的单元格文字适配。跨页续表在列宽和阅读顺序吻合时接续。

若知道正文的中文字体，可勾选“指定中文字体”，选择“仅正文”，再从本机字体列表选仿宋、楷体等。命令行例如 `--body-font 仿宋`。程序结合段落位置、字号、字形与编号识别标题，表格、图题和页眉页脚继续按原稿匹配。要统一全篇中文可选“全篇楷体”，对应 `--kai` 或 `--kai-font 方正楷体_GBK`。另选 PDF 后恢复自动识别。跨页续表合并为一张可编辑表格，增删前文后，表格行可在页间自然移动。

可编辑正文按源 PDF 的字形、字号和位置识别。字体只从运行本软件的系统及当前用户已安装的字体中选择。匿名打印字体会与本机字形比对，加粗和斜体使用 Word 原生格式。楷体支持“楷体”“楷体_GB2312”“方正楷体”和“方正楷体_GBK”。自动匹配优先使用原稿标明的具体字体，缺失时优先尝试同系列中能显示该段文字的字体。手动指定的字体缺失或缺字时会提示。原稿只辨出宋体、仿宋或黑体时，优先选择本机同类字体，麒麟上会核对系统首选字体的文件和字库。若字体登记了简体中文家族名，界面和 Word 都使用该名称，同时保留英文别名。程序按字体的嵌入权限将用到的字形保存在 Word 中。自动识别可在同一篇文档内区分正文、标题和表格的字体。表格内的对齐方式由原稿文字相对单元格边界的位置决定。扫描件没有原始字体名称，字号由识别框估算。

若扫描件带有错误的文字层，可选 **强制所有页面使用 OCR**。连续正文模式仅对没有识别到文字的扫描页保留原图并提示页码。选择 **保留原貌** 会将每页作为图片，另在文末附扫描文字。原貌模式通常以 216 dpi 渲染，超大页最长边限制为 3800 像素。密码保护的 PDF 需要先解锁。

## 从源码使用

两个平台均已用 64 位 Python 3.12 验证。源码安装需要取得依赖包，安装完成后即可离线转换。Ubuntu 的源码版图形界面需要 `python3-tk`，虚拟环境需要 `python3-venv`。

Windows PowerShell

```powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
.\.venv\Scripts\python pdfword.py
```

Linux

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python pdfword.py
```

使用虚拟环境的 Python 运行下列命令。Linux 发行包也可用 `./PDFWord/PDFWord` 代替 `python pdfword.py`。

```bash
python pdfword.py "库存.pdf" -o "库存.docx"
python pdfword.py "票据.pdf" --mode visual
python pdfword.py "旧扫描件.pdf" --force-ocr --overwrite
python -m unittest discover -s tests -v
```

## 开源组件

电子 PDF 的版面解析使用 [pdf2docx](https://github.com/ArtifexSoftware/pdf2docx) 与 [PyMuPDF](https://github.com/pymupdf/PyMuPDF)。扫描页使用 [RapidOCR](https://github.com/RapidAI/RapidOCR) 随包提供的 ONNX 模型，配合 OpenCV 分析表格边线，再通过 [python-docx](https://github.com/python-openxml/python-docx) 写入可编辑单元格。依赖版本见 `requirements.txt`。
