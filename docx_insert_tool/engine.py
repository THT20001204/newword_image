"""
DOCX 插图引擎：专利文档区段匹配与通用占位符两种模式。

负责：文本规范化、区段划分（摘要/权利要求/说明书/附图）、锚点查找、
远程或本地文件拉取、python-docx 段落与图片插入、生成字节或落盘。
"""
import os
import re
import shutil
import tempfile
import uuid
from urllib.parse import urljoin
from typing import Dict, List, Optional, Tuple

import requests
from docx import Document
from docx.enum.text import WD_BREAK, WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from docx.text.paragraph import Paragraph

# ---------- MIME 与 Dify 文件基地址环境变量候选 ----------
DOCX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
FILES_BASE_URL_ENV_KEYS = (
    "FILES_BASE_URL",
    "INTERNAL_FILES_URL",
    "FILES_URL",
    "APP_WEB_URL",
    "CONSOLE_WEB_URL",
    "PLUGIN_DIFY_INNER_API_URL",
)

# ---------- 内部区段标识与摘要图标题别名 ----------
SECTION_ABSTRACT = "abstract"
SECTION_CLAIMS = "claims"
SECTION_SPEC = "spec"
SECTION_DRAWINGS = "drawings"
SECTION_OTHER = "other"
ABSTRACT_FIGURE_LABEL_ALIASES = (
    "摘要附图",
    "附图摘要",
    "摘要图",
)


def normalize_text(text: str) -> str:
    """全角空格等归一化后去掉空白，用于段落文本比较。"""
    if text is None:
        return ""
    text = text.replace("\u3000", " ").replace("\xa0", " ")
    text = re.sub(r"\s+", "", text)
    return text.strip()


def is_abstract_figure_label(label: Optional[str]) -> bool:
    """判断图号是否为「摘要图」类别名（与 ABSTRACT_FIGURE_LABEL_ALIASES 一致）。"""
    return normalize_text(label or "") in {
        normalize_text(alias) for alias in ABSTRACT_FIGURE_LABEL_ALIASES
    }


def contains_abstract_figure_marker(text: str) -> bool:
    """段落是否包含摘要附图相关字样（用于兜底匹配）。"""
    text_norm = normalize_text(text or "")
    return any(normalize_text(alias) in text_norm for alias in ABSTRACT_FIGURE_LABEL_ALIASES)


def parse_image_name(image_name: str) -> Tuple[Optional[str], Optional[str]]:
    """从 image_name 解析 (图号/标签, 标题)；支持「摘要图-」「图N-」等格式。"""
    if not image_name:
        return None, None

    image_name = image_name.strip()

    abstract_label_pattern = "|".join(
        sorted((re.escape(alias) for alias in ABSTRACT_FIGURE_LABEL_ALIASES), key=len, reverse=True)
    )
    match = re.match(rf"^({abstract_label_pattern})\s*[-—:：\s]?\s*(.*)$", image_name)
    if match:
        return match.group(1).strip(), (match.group(2) or "").strip()

    match = re.match(r"^(图\d+)\s*[-—:：\s]?\s*(.*)$", image_name)
    if match:
        return match.group(1).strip(), (match.group(2) or "").strip()

    return None, image_name.strip()


def is_http_url(value: str) -> bool:
    """是否为 http(s) URL。"""
    if not value:
        return False
    lowered = value.strip().lower()
    return lowered.startswith("http://") or lowered.startswith("https://")


def get_files_base_url() -> str:
    """从环境变量中取得第一个非空的文件服务基 URL（用于拼接 /files/...）。"""
    for env_key in FILES_BASE_URL_ENV_KEYS:
        value = (os.getenv(env_key) or "").strip().rstrip("/")
        if value:
            return value
    return ""


def normalize_source(source: str) -> str:
    """规范化 word/图片路径：保留 URL；将 /files/ 相对路径拼成可下载地址。"""
    source = (source or "").strip()
    if not source:
        return ""

    if is_http_url(source):
        return source

    # Dify 文件节点常返回 `/files/<id>` 等形式相对路径，需用 FILES_BASE_URL 等拼成可下载 URL。
    if source.startswith("/files/") or source.startswith("files/"):
        base_url = get_files_base_url()
        if not base_url:
            raise ValueError(
                "检测到 Dify 文件路径 `/files/...`，但未配置可访问地址。"
                "请设置 FILES_BASE_URL、INTERNAL_FILES_URL 或 FILES_URL。"
            )
        normalized_path = source if source.startswith("/") else f"/{source}"
        return urljoin(f"{base_url}/", normalized_path.lstrip("/"))

    return source


def ensure_docx_name(filename: str) -> str:
    """保证输出文件名为非空且以 .docx 结尾。"""
    filename = (filename or "").strip()
    if not filename:
        filename = "output.docx"
    if not filename.lower().endswith(".docx"):
        filename += ".docx"
    return filename


def sanitize_output_filename(filename: str) -> str:
    """仅保留 basename，避免路径穿越。"""
    return os.path.basename(ensure_docx_name(filename))


def _guess_suffix(source: str, fallback: str) -> str:
    """从 URL/路径猜测扩展名，用于临时文件后缀。"""
    _, suffix = os.path.splitext(source or "")
    return suffix or fallback


def copy_or_download_to_temp(source: str, temp_dir: str, suffix: str) -> str:
    """将远程或本地文件复制/下载到 temp_dir 下唯一文件名，返回本地路径。"""
    source = normalize_source(source)
    temp_path = os.path.join(temp_dir, f"{uuid.uuid4().hex}{suffix}")

    if is_http_url(source):
        response = requests.get(source, timeout=120)
        response.raise_for_status()
        with open(temp_path, "wb") as file_obj:
            file_obj.write(response.content)
        return temp_path

    if not os.path.exists(source):
        raise FileNotFoundError(f"文件不存在: {source}")

    shutil.copyfile(source, temp_path)
    return temp_path


def insert_paragraph_after(paragraph: Paragraph, text: str = "") -> Paragraph:
    """在指定段落后插入新段落，可选初始文本。"""
    new_paragraph_xml = OxmlElement("w:p")
    paragraph._p.addnext(new_paragraph_xml)
    new_paragraph = Paragraph(new_paragraph_xml, paragraph._parent)
    if text:
        new_paragraph.add_run(text)
    return new_paragraph


def add_image_after_paragraph(
    paragraph: Paragraph,
    image_path: str,
    caption: Optional[str] = None,
    width_cm: float = 14.0,
) -> Paragraph:
    """在段落后插入居中图片，可选再插入居中标题段落。"""
    image_paragraph = insert_paragraph_after(paragraph)
    image_paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    run = image_paragraph.add_run()
    run.add_picture(image_path, width=Cm(width_cm))

    if caption:
        caption_paragraph = insert_paragraph_after(image_paragraph, caption)
        caption_paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        return caption_paragraph

    return image_paragraph


def clear_paragraph_content(paragraph: Paragraph) -> None:
    """清空段落内 run，保留段落属性（如样式）。"""
    for child in list(paragraph._p):
        if child.tag != qn("w:pPr"):
            paragraph._p.remove(child)


def paragraph_contains_drawing(paragraph: Paragraph) -> bool:
    """段落 XML 中是否含绘图/图片（避免重复占位判断）。"""
    xml = paragraph._p.xml
    return "<w:drawing" in xml or "pic:pic" in xml


def replace_paragraph_with_image(
    paragraph: Paragraph,
    image_path: str,
    caption: Optional[str] = None,
    width_cm: float = 14.0,
) -> Paragraph:
    """清空原段落后嵌入图片（通用模式：占位符整段替换）。"""
    clear_paragraph_content(paragraph)
    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    run = paragraph.add_run()
    run.add_picture(image_path, width=Cm(width_cm))

    if caption:
        caption_paragraph = insert_paragraph_after(paragraph, caption)
        caption_paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        return caption_paragraph

    return paragraph


def remove_page_breaks_from_paragraph(paragraph: Paragraph) -> bool:
    """移除段内分页符相关节点；若移除过则返回 True。"""
    removed = False
    for element in list(paragraph._p.iter()):
        tag = element.tag.rsplit("}", 1)[-1]
        if tag == "br" and element.get(qn("w:type")) == "page":
            parent = element.getparent()
            if parent is not None:
                parent.remove(element)
                removed = True
        elif tag == "lastRenderedPageBreak":
            parent = element.getparent()
            if parent is not None:
                parent.remove(element)
                removed = True

    return removed


def insert_page_break_after(paragraph: Paragraph) -> Paragraph:
    """在段落后插入新段并加入分页符。"""
    page_break_paragraph = insert_paragraph_after(paragraph)
    page_break_paragraph.add_run().add_break(WD_BREAK.PAGE)
    return page_break_paragraph


def paragraph_xml_text(paragraph_element) -> str:
    """从段落 XML 元素提取纯文本（用于邻近段落比对）。"""
    try:
        return "".join(paragraph_element.itertext()).strip()
    except Exception:
        return ""


def already_inserted_near_anchor(anchor: Paragraph, expected_caption: str, max_steps: int = 4) -> bool:
    """锚点后若干段内是否已出现与 caption 一致的文本（防重复插入）。"""
    expected_norm = normalize_text(expected_caption)
    current = anchor._p.getnext()
    steps = 0

    while current is not None and steps < max_steps:
        text = normalize_text(paragraph_xml_text(current))
        if text == expected_norm:
            return True
        current = current.getnext()
        steps += 1

    return False


def paragraph_contains_page_break(paragraph: Paragraph) -> bool:
    """段落是否包含显式或渲染分页标记。"""
    xml = paragraph._p.xml
    return ('w:type="page"' in xml) or ("lastRenderedPageBreak" in xml)


def find_first_paragraph_index_by_exact_text(doc: Document, target: str) -> Optional[int]:
    """全文第一个与 target 规范化后完全一致的段落下标。"""
    target_norm = normalize_text(target)
    for index, paragraph in enumerate(doc.paragraphs):
        if normalize_text(paragraph.text) == target_norm:
            return index
    return None


def build_paragraph_section_map(doc: Document) -> List[str]:
    """按「摘要/权利要求书/说明书/说明书附图」标题划分每段所属逻辑区段。"""
    total = len(doc.paragraphs)
    section_map = [SECTION_OTHER] * total

    abstract_idx = find_first_paragraph_index_by_exact_text(doc, "摘要")
    claims_idx = find_first_paragraph_index_by_exact_text(doc, "权利要求书")
    spec_idx = find_first_paragraph_index_by_exact_text(doc, "说明书")
    drawings_idx = find_first_paragraph_index_by_exact_text(doc, "说明书附图")

    if claims_idx is not None:
        claims_end = spec_idx if spec_idx is not None and spec_idx > claims_idx else total
        for index in range(claims_idx, claims_end):
            section_map[index] = SECTION_CLAIMS

    if spec_idx is not None:
        spec_end = drawings_idx if drawings_idx is not None and drawings_idx > spec_idx else total
        for index in range(spec_idx, spec_end):
            section_map[index] = SECTION_SPEC

    if abstract_idx is not None and claims_idx is not None and abstract_idx < claims_idx:
        for index in range(abstract_idx + 1, claims_idx):
            section_map[index] = SECTION_ABSTRACT

    if drawings_idx is not None:
        for index in range(drawings_idx + 1, total):
            section_map[index] = SECTION_DRAWINGS

    return section_map


def debug_print_sections(doc: Document, section_map: List[str]) -> None:
    """调试：打印每段索引、区段标签与文本。"""
    print("\n========== 文档分区调试 ==========")
    for index, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        if text:
            print(f"[{index}] [{section_map[index]}] {text}")
    print("========== 调试结束 ==========\n")


def match_anchor_for_abstract_figure(
    doc: Document,
    section_map: List[str],
    image_name: str,
) -> Optional[Paragraph]:
    """在摘要区内为摘要图匹配锚点段落。"""
    _, title = parse_image_name(image_name)
    title_norm = normalize_text(title or "")

    candidates = []
    for index, paragraph in enumerate(doc.paragraphs):
        if index >= len(section_map) or section_map[index] != SECTION_ABSTRACT:
            continue
        candidates.append((paragraph, normalize_text(paragraph.text)))

    for paragraph, paragraph_norm in candidates:
        if title_norm and paragraph_norm == title_norm:
            return paragraph

    for paragraph, paragraph_norm in candidates:
        if title_norm and (title_norm in paragraph_norm or paragraph_norm in title_norm):
            return paragraph

    for paragraph, paragraph_norm in candidates:
        if contains_abstract_figure_marker(paragraph_norm):
            return paragraph

    return None


def match_anchor_for_numbered_figure(
    doc: Document,
    section_map: List[str],
    image_name: str,
) -> Optional[Paragraph]:
    """在说明书附图区内为「图N」类插图匹配锚点。"""
    label, title = parse_image_name(image_name)
    label_norm = normalize_text(label or "")
    title_norm = normalize_text(title or "")

    drawing_indices = [
        index
        for index in range(len(doc.paragraphs))
        if index < len(section_map) and section_map[index] == SECTION_DRAWINGS
    ]

    for index in drawing_indices:
        paragraph = doc.paragraphs[index]
        paragraph_norm = normalize_text(paragraph.text)

        if label_norm and paragraph_norm == label_norm:
            prev_index = index - 1
            if 0 <= prev_index < len(section_map) and section_map[prev_index] == SECTION_DRAWINGS:
                prev_norm = normalize_text(doc.paragraphs[prev_index].text)
                if title_norm and (
                    title_norm == prev_norm
                    or title_norm in prev_norm
                    or prev_norm in title_norm
                ):
                    return paragraph
            return paragraph

    for index in drawing_indices:
        paragraph = doc.paragraphs[index]
        paragraph_norm = normalize_text(paragraph.text)
        if label_norm and label_norm in paragraph_norm:
            return paragraph

    for index in drawing_indices:
        paragraph = doc.paragraphs[index]
        paragraph_norm = normalize_text(paragraph.text)
        if title_norm and paragraph_norm == title_norm:
            next_index = index + 1
            if next_index < len(doc.paragraphs) and next_index < len(section_map):
                if section_map[next_index] == SECTION_DRAWINGS:
                    next_norm = normalize_text(doc.paragraphs[next_index].text)
                    if next_norm == label_norm:
                        return doc.paragraphs[next_index]
            return paragraph

    for index in drawing_indices:
        paragraph = doc.paragraphs[index]
        paragraph_norm = normalize_text(paragraph.text)
        if title_norm and (title_norm in paragraph_norm or paragraph_norm in title_norm):
            next_index = index + 1
            if next_index < len(doc.paragraphs) and next_index < len(section_map):
                if section_map[next_index] == SECTION_DRAWINGS:
                    next_norm = normalize_text(doc.paragraphs[next_index].text)
                    if next_norm == label_norm:
                        return doc.paragraphs[next_index]
            return paragraph

    return None


def find_best_insert_anchor_for_abstract(
    doc: Document,
    section_map: List[str],
    matched_anchor: Paragraph,
) -> Paragraph:
    """摘要图插入位置：尽量在摘要末、分页符之前。"""
    anchor_index = None
    for index, paragraph in enumerate(doc.paragraphs):
        if paragraph._p is matched_anchor._p:
            anchor_index = index
            break

    if anchor_index is None:
        return matched_anchor

    last_valid_paragraph = matched_anchor
    for index in range(anchor_index + 1, len(doc.paragraphs)):
        if index >= len(section_map) or section_map[index] != SECTION_ABSTRACT:
            break

        paragraph = doc.paragraphs[index]
        if paragraph_contains_page_break(paragraph):
            return last_valid_paragraph
        last_valid_paragraph = paragraph

    return matched_anchor


def find_best_anchor(doc: Document, section_map: List[str], image_name: str) -> Optional[Paragraph]:
    """根据 image_name 类型分派摘要图或编号附图锚点查找。"""
    label, _ = parse_image_name(image_name)

    if is_abstract_figure_label(label):
        return match_anchor_for_abstract_figure(doc, section_map, image_name)

    if label and re.match(r"^图\d+$", label):
        return match_anchor_for_numbered_figure(doc, section_map, image_name)

    return None


def build_generic_placeholder(image_name: str) -> str:
    """通用模式占位符：`{{{image_name}}}`（三重花括号包裹名称）。"""
    return f"{{{{{(image_name or '').strip()}}}}}"


def match_anchor_for_generic_image(doc: Document, image_name: str) -> Optional[Paragraph]:
    """全文匹配占位符或整段等于 image_name 的段落（且上一段非图片）。"""
    image_name = (image_name or "").strip()
    if not image_name:
        return None

    placeholder_norm = normalize_text(build_generic_placeholder(image_name))
    raw_name_norm = normalize_text(image_name)

    for paragraph in doc.paragraphs:
        if normalize_text(paragraph.text) == placeholder_norm:
            return paragraph

    for index, paragraph in enumerate(doc.paragraphs):
        if normalize_text(paragraph.text) != raw_name_norm:
            continue

        prev_paragraph = doc.paragraphs[index - 1] if index > 0 else None
        if prev_paragraph is not None and paragraph_contains_drawing(prev_paragraph):
            continue

        return paragraph

    return None


def find_existing_generic_caption(doc: Document, image_name: str) -> Optional[Paragraph]:
    """是否已存在「上图下文」且下文为 image_name 的插图（用于跳过重复）。"""
    expected_norm = normalize_text(image_name)
    for index, paragraph in enumerate(doc.paragraphs):
        if normalize_text(paragraph.text) != expected_norm:
            continue

        prev_paragraph = doc.paragraphs[index - 1] if index > 0 else None
        if prev_paragraph is not None and paragraph_contains_drawing(prev_paragraph):
            return paragraph

    return None


def _process_docx_document(
    doc: Document,
    images: List[Dict],
    width_cm: float,
    debug: bool,
    temp_dir: str,
) -> Dict:
    """专利模式：遍历图片列表，匹配锚点、插入图片并汇总 report。"""
    report = {
        "total": len(images),
        "inserted": [],
        "unmatched": [],
        "errors": [],
    }

    if debug:
        section_map = build_paragraph_section_map(doc)
        debug_print_sections(doc, section_map)

    for item in images:
        image_source = (item.get("url") or item.get("file") or "").strip()
        image_name = (item.get("image_name") or "").strip()

        if not image_source or not image_name:
            report["errors"].append(
                {
                    "image_name": image_name,
                    "reason": "missing image source or image_name",
                }
            )
            continue

        try:
            section_map = build_paragraph_section_map(doc)

            print(f"\n正在处理: {image_name}")
            anchor = find_best_anchor(doc, section_map, image_name)

            if anchor is None:
                print(f"未匹配到锚点: {image_name}")
                report["unmatched"].append(
                    {
                        "image_name": image_name,
                        "reason": "no valid anchor found in allowed section",
                    }
                )
                continue

            print(f"匹配成功: {image_name} -> 段落: {anchor.text}")

            label, title = parse_image_name(image_name)
            anchor_had_page_break = False
            if is_abstract_figure_label(label):
                anchor = find_best_insert_anchor_for_abstract(doc, section_map, anchor)
                anchor_had_page_break = remove_page_breaks_from_paragraph(anchor)
                print(f"摘要图最终插入锚点: {anchor.text}")

            caption = f"{label} {title}".strip() if label else image_name

            if already_inserted_near_anchor(anchor, caption):
                print(f"检测到已插入，跳过: {image_name}")
                report["inserted"].append(
                    {
                        "image_name": image_name,
                        "matched_paragraph": anchor.text,
                        "status": "already inserted, skipped",
                    }
                )
                continue

            image_path = copy_or_download_to_temp(
                image_source,
                temp_dir=temp_dir,
                suffix=_guess_suffix(image_source, ".img"),
            )
            last_inserted_paragraph = add_image_after_paragraph(
                paragraph=anchor,
                image_path=image_path,
                caption=caption,
                width_cm=width_cm,
            )
            if is_abstract_figure_label(label) and anchor_had_page_break:
                insert_page_break_after(last_inserted_paragraph)

            report["inserted"].append(
                {
                    "image_name": image_name,
                    "matched_paragraph": anchor.text,
                    "status": "inserted",
                }
            )
        except Exception as exc:
            print(f"处理失败: {image_name} -> {exc}")
            report["errors"].append(
                {
                    "image_name": image_name,
                    "reason": str(exc),
                }
            )

    return report


def _process_generic_docx_document(
    doc: Document,
    images: List[Dict],
    width_cm: float,
    temp_dir: str,
) -> Dict:
    """通用模式：占位符替换为图片，并汇总 report。"""
    report = {
        "total": len(images),
        "inserted": [],
        "unmatched": [],
        "errors": [],
    }

    for item in images:
        image_source = (item.get("url") or item.get("file") or "").strip()
        image_name = (item.get("image_name") or "").strip()

        if not image_source or not image_name:
            report["errors"].append(
                {
                    "image_name": image_name,
                    "reason": "missing image source or image_name",
                }
            )
            continue

        try:
            print(f"\n正在处理通用插图: {image_name}")
            anchor = match_anchor_for_generic_image(doc, image_name)
            if anchor is None:
                existing_caption = find_existing_generic_caption(doc, image_name)
                if existing_caption is not None:
                    print(f"检测到已插入，跳过: {image_name}")
                    report["inserted"].append(
                        {
                            "image_name": image_name,
                            "matched_paragraph": existing_caption.text,
                            "status": "already inserted, skipped",
                        }
                    )
                    continue

                print(f"未匹配到占位符: {image_name}")
                report["unmatched"].append(
                    {
                        "image_name": image_name,
                        "reason": "no exact placeholder or field matched in document",
                    }
                )
                continue

            image_path = copy_or_download_to_temp(
                image_source,
                temp_dir=temp_dir,
                suffix=_guess_suffix(image_source, ".img"),
            )
            replace_paragraph_with_image(
                paragraph=anchor,
                image_path=image_path,
                caption=image_name,
                width_cm=width_cm,
            )

            report["inserted"].append(
                {
                    "image_name": image_name,
                    "matched_paragraph": build_generic_placeholder(image_name),
                    "status": "inserted",
                }
            )
        except Exception as exc:
            print(f"处理失败: {image_name} -> {exc}")
            report["errors"].append(
                {
                    "image_name": image_name,
                    "reason": str(exc),
                }
            )

    return report


def generate_docx_bytes(
    word_source: str,
    images: List[Dict],
    output_filename: str,
    width_cm: float = 14.0,
    debug: bool = False,
) -> Tuple[bytes, str, Dict]:
    """专利模式：加载文档、处理插图、保存为内存中的 docx 字节与报告。"""
    final_filename = sanitize_output_filename(output_filename)

    with tempfile.TemporaryDirectory(prefix="docx-insert-") as temp_dir:
        word_path = copy_or_download_to_temp(word_source, temp_dir=temp_dir, suffix=".docx")
        document = Document(word_path)
        report = _process_docx_document(
            doc=document,
            images=images,
            width_cm=width_cm,
            debug=debug,
            temp_dir=temp_dir,
        )

        output_path = os.path.join(temp_dir, final_filename)
        document.save(output_path)
        with open(output_path, "rb") as file_obj:
            content = file_obj.read()

    return content, final_filename, report


def generate_docx_bytes_generic(
    word_source: str,
    images: List[Dict],
    output_filename: str,
    width_cm: float = 14.0,
) -> Tuple[bytes, str, Dict]:
    """通用模式：同上，使用占位符替换逻辑。"""
    final_filename = sanitize_output_filename(output_filename)

    with tempfile.TemporaryDirectory(prefix="docx-insert-generic-") as temp_dir:
        word_path = copy_or_download_to_temp(word_source, temp_dir=temp_dir, suffix=".docx")
        document = Document(word_path)
        report = _process_generic_docx_document(
            doc=document,
            images=images,
            width_cm=width_cm,
            temp_dir=temp_dir,
        )

        output_path = os.path.join(temp_dir, final_filename)
        document.save(output_path)
        with open(output_path, "rb") as file_obj:
            content = file_obj.read()

    return content, final_filename, report


def process_docx(
    word_source: str,
    images: List[Dict],
    output_filename: str,
    width_cm: float = 14.0,
    debug: bool = False,
) -> Tuple[str, Dict]:
    """专利模式：生成 docx 并写入磁盘，返回最终路径与 report（含占用时 _new 回退）。"""
    target_output_path = os.path.abspath(ensure_docx_name(output_filename))
    content, final_filename, report = generate_docx_bytes(
        word_source=word_source,
        images=images,
        output_filename=target_output_path,
        width_cm=width_cm,
        debug=debug,
    )

    try:
        with open(target_output_path, "wb") as file_obj:
            file_obj.write(content)
    except PermissionError:
        base, ext = os.path.splitext(target_output_path)
        fallback_path = f"{base}_new{ext}"
        with open(fallback_path, "wb") as file_obj:
            file_obj.write(content)
        target_output_path = fallback_path

    return target_output_path, report


def process_docx_generic(
    word_source: str,
    images: List[Dict],
    output_filename: str,
    width_cm: float = 14.0,
) -> Tuple[str, Dict]:
    """通用模式：生成 docx 并写入磁盘，返回路径与 report。"""
    target_output_path = os.path.abspath(ensure_docx_name(output_filename))
    content, _, report = generate_docx_bytes_generic(
        word_source=word_source,
        images=images,
        output_filename=target_output_path,
        width_cm=width_cm,
    )

    try:
        with open(target_output_path, "wb") as file_obj:
            file_obj.write(content)
    except PermissionError:
        base, ext = os.path.splitext(target_output_path)
        fallback_path = f"{base}_new{ext}"
        with open(fallback_path, "wb") as file_obj:
            file_obj.write(content)
        target_output_path = fallback_path

    return target_output_path, report
