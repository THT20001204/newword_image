"""命令行演示：按专利区段规则将图片插入 DOCX（调用 docx_insert_tool.process_docx）。"""
import json
from docx_insert_tool import process_docx


# =========================================================
# 命令行入口（供本地调试，非 Dify 插件运行时）
# =========================================================

def main():
    import argparse

    parser = argparse.ArgumentParser(
        description="按摘要/附图等区段规则将图片插入 DOCX（专利用逻辑）。"
    )
    parser.add_argument(
        "--word-source",
        required=True,
        help="待处理的 DOCX 路径或 URL",
    )
    parser.add_argument(
        "--images-json",
        required=True,
        help="图片列表 JSON 文件路径（每项含 image_name 与 url/file）",
    )
    parser.add_argument(
        "--output",
        required=True,
        help="输出 DOCX 文件名",
    )
    parser.add_argument(
        "--width-cm",
        type=float,
        default=14.0,
        help="插入图片宽度（厘米），默认 14.0",
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="打印区段划分与匹配调试信息",
    )

    args = parser.parse_args()

    with open(args.images_json, "r", encoding="utf-8") as f:
        images = json.load(f)

    output_path, report = process_docx(
        word_source=args.word_source,
        images=images,
        output_filename=args.output,
        width_cm=args.width_cm,
        debug=args.debug
    )

    print("生成完成：", output_path)
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()