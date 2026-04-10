"""Dify 工具：通用 DOCX 插图（全文占位符 {{image_name}} 或整段文本匹配）。"""
import json
from collections.abc import Generator
from typing import Any

from dify_plugin import Tool
from dify_plugin.entities.tool import ToolInvokeMessage

from docx_insert_tool import (
    DOCX_MIME_TYPE,
    ensure_docx_name,
    generate_docx_bytes_generic,
)


class InsertImagesToDocxGenericTool(Tool):
    """将占位符替换为图片与标题，并返回文件 Blob 与 JSON 报告。"""

    def _parse_images(self, raw_images: Any) -> list[dict]:
        """解析 images_json：支持已是 list 或 JSON 字符串。"""
        if isinstance(raw_images, list):
            return raw_images

        if isinstance(raw_images, str):
            raw_images = raw_images.strip()
            if not raw_images:
                raise ValueError("images_json 不能为空")
            parsed = json.loads(raw_images)
            if not isinstance(parsed, list):
                raise ValueError("images_json 必须是 JSON 数组")
            return parsed

        raise ValueError("images_json 必须是 JSON 字符串或数组")

    def _invoke(self, tool_parameters: dict[str, Any]) -> Generator[ToolInvokeMessage]:
        """执行通用插图：读入参数 → 生成 docx 字节 → 依次产出文件与摘要 JSON。"""
        word_source = (tool_parameters.get("word_source") or "").strip()
        if not word_source:
            raise ValueError("word_source 不能为空")

        images = self._parse_images(tool_parameters.get("images_json"))
        output_filename = ensure_docx_name(tool_parameters.get("output_filename") or "output.docx")

        blob, final_filename, report = generate_docx_bytes_generic(
            word_source=word_source,
            images=images,
            output_filename=output_filename,
            width_cm=14.0,
        )

        summary = {
            "message": "DOCX 通用插图完成",
            "output_filename": final_filename,
            "inserted_count": len(report["inserted"]),
            "unmatched_count": len(report["unmatched"]),
            "error_count": len(report["errors"]),
            "report": report,
        }

        yield self.create_blob_message(
            blob,
            meta={
                "mime_type": DOCX_MIME_TYPE,
                "filename": final_filename,
            },
        )
        yield self.create_json_message(summary)
