import argparse
import sys
from pathlib import Path


def main():
    parser = argparse.ArgumentParser(description="本地 PDF 转 Word，支持中英文扫描件。")
    parser.add_argument("pdf", nargs="?", type=Path, help="PDF 路径，省略时打开桌面界面")
    parser.add_argument("-o", "--output", type=Path, help="输出 .docx 路径")
    parser.add_argument("--mode", choices=("editable", "visual"), default="editable",
                        help="editable 连续正文，visual 保留原貌")
    parser.add_argument("--force-ocr", action="store_true", help="对所有页面运行 OCR")
    scope = parser.add_mutually_exclusive_group()
    scope.add_argument("--kai", action="store_true", help="本篇可编辑中文使用本机楷体，含方正楷体")
    scope.add_argument("--body-font", metavar="字体名称", help="使用本机的指定正文字体，例如 仿宋。标题、图表和页脚按原稿匹配")
    parser.add_argument("--kai-font", metavar="字体名称", help="指定本篇使用的本机楷体，例如 方正楷体_GBK")
    parser.add_argument("--overwrite", action="store_true", help="允许替换已有输出")
    args = parser.parse_args()
    if args.pdf is None:
        from desktop import launch
        launch()
        return 0
    try:
        from converter import convert
        output = args.output or args.pdf.with_suffix(".docx")
        result = convert(args.pdf, output, mode=args.mode, force_ocr=args.force_ocr,
                         overwrite=args.overwrite, kai=args.kai, kai_font=args.kai_font, body_font=args.body_font,
                         progress=lambda n, t, s: print(s, flush=True))
        print(f"已保存 {output}（{result.pages} 页，OCR {result.scans} 页）")
        if result.unmatched_fonts:
            print("部分原稿字形未能匹配，已用本机字体替代。")
        if result.unreadable:
            print("未识别到文字的页码：" + "、".join(map(str, result.unreadable)))
        return 0
    except (OSError, ValueError, RuntimeError, ImportError) as exc:
        print(f"转换失败：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
