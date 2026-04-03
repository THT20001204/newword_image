import json
from docx_insert_tool import process_docx


# =========================================================
# 命令行入口
# =========================================================

def main():
    import argparse

    parser = argparse.ArgumentParser(description="Insert images into DOCX by section-aware matching.")
    parser.add_argument(
        "--word-source",
        required=True,
        help="Source DOCX path or URL"
    )
    parser.add_argument(
        "--images-json",
        required=True,
        help="Path to images JSON file"
    )
    parser.add_argument(
        "--output",
        required=True,
        help="Output DOCX filename"
    )
    parser.add_argument(
        "--width-cm",
        type=float,
        default=14.0,
        help="Image width in cm (default: 14.0)"
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Print section matching details"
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