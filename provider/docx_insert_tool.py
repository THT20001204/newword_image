"""工具提供者：注册本插件下的 DOCX 插图工具（当前无需校验凭据）。"""
from typing import Any

from dify_plugin import ToolProvider


class DocxInsertToolProvider(ToolProvider):
    """Dify Tool Provider，挂载 insert_images_to_docx 等工具定义。"""

    def _validate_credentials(self, credentials: dict[str, Any]) -> None:
        """本插件不依赖密钥；占位以满足 ToolProvider 接口。"""
        return None
