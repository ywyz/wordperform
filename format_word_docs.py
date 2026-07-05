"""批量规范化 Word 文档格式。

依赖安装：
    pip install pywin32 python-docx

用法：
    python format_word_docs.py "D:\\docs"

说明：
    当前脚本仅处理 .docx 文件。
    默认优先使用 python-docx 快速处理；仅当标题首段疑似自动换行时，
    才退回到 Microsoft Word 做精确的首个视觉行判定。
"""

from __future__ import annotations

import os
import sys
from dataclasses import dataclass
from typing import Iterable, Optional, Tuple

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from docx.shared import Pt
import pythoncom
import win32com.client


TITLE_FONT = "SimHei"
TITLE_SIZE = 16  # 三号
FIXED_LINE_SPACING = 20
FAST_TITLE_CHARACTER_LIMIT = 26


@dataclass
class ProcessResult:
    success: bool
    error: Optional[str] = None


@dataclass
class TitleInfo:
    paragraph_index: int
    text: str


@dataclass
class FastProcessDecision:
    result: ProcessResult
    needs_word_layout: bool
    has_images: bool


def iter_word_files(root_dir: str) -> Iterable[str]:
    """递归遍历目录下的 .docx 文件，跳过临时文件。"""
    for current_dir, _, file_names in os.walk(root_dir):
        for file_name in file_names:
            lower_name = file_name.lower()
            if lower_name.startswith("~$"):
                continue
            if not lower_name.endswith(".docx"):
                continue
            yield os.path.join(current_dir, file_name)


def _get_word_constants() -> Tuple[int, int, int, int, int]:
    """兼容不同 pywin32 环境下的 Word 常量访问。"""
    cached_constants = getattr(_get_word_constants, "_cached", None)
    if cached_constants is not None:
        return cached_constants

    wd_line_space_exactly = getattr(
        win32com.client.constants,
        "wdLineSpaceExactly",
        4,
    )
    wd_alerts_none = getattr(
        win32com.client.constants,
        "wdAlertsNone",
        0,
    )
    wd_first_character_line_number = getattr(
        win32com.client.constants,
        "wdFirstCharacterLineNumber",
        10,
    )
    wd_line = getattr(
        win32com.client.constants,
        "wdLine",
        5,
    )
    wd_wrap_top_bottom = getattr(
        win32com.client.constants,
        "wdWrapTopBottom",
        4,
    )
    constants = (
        wd_line_space_exactly,
        wd_alerts_none,
        wd_first_character_line_number,
        wd_line,
        wd_wrap_top_bottom,
    )
    setattr(_get_word_constants, "_cached", constants)
    return constants


def _normalize_text(text: Optional[str]) -> str:
    """清理文本中的 Word 结束标记和常见空白。"""
    if text is None:
        return ""
    return (
        text.replace("\r", "")
        .replace("\x07", "")
        .replace("\xa0", " ")
        .strip()
    )


def _paragraph_text(paragraph) -> str:
    """读取 COM 段落文本，并去掉 Word 结束标记。"""
    return _normalize_text(paragraph.Range.Text)


def _apply_range_font(text_range, font_name: str, font_size: int) -> None:
    """统一设置范围内的中西文字体和字号。"""
    text_range.Font.NameFarEast = font_name
    text_range.Font.Name = font_name
    text_range.Font.Size = font_size


def _apply_document_line_spacing(doc) -> None:
    """一次性设置整份文档正文与表格中的固定行距。"""
    wd_line_space_exactly, _, _, _, _ = _get_word_constants()
    content_range = doc.Content
    content_range.ParagraphFormat.LineSpacingRule = wd_line_space_exactly
    content_range.ParagraphFormat.LineSpacing = FIXED_LINE_SPACING


def _set_docx_run_font(run, font_name: str, font_size: int) -> None:
    """设置 python-docx run 的字体与字号。"""
    run.font.name = font_name
    run.font.size = Pt(font_size)

    run_properties = run._element.get_or_add_rPr()
    run_fonts = run_properties.get_or_add_rFonts()
    run_fonts.set(qn("w:ascii"), font_name)
    run_fonts.set(qn("w:hAnsi"), font_name)
    run_fonts.set(qn("w:eastAsia"), font_name)


def _apply_docx_line_spacing(doc) -> None:
    """快速设置整份 .docx 的正文与表格固定行距。"""
    for paragraph in _iter_docx_paragraphs(doc):
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        paragraph.paragraph_format.line_spacing = Pt(FIXED_LINE_SPACING)


def _iter_docx_paragraphs(parent) -> Iterable[Paragraph]:
    """按文档顺序遍历 python-docx 中正文和表格内的所有段落。"""
    if isinstance(parent, DocxDocument):
        parent_element = parent.element.body
    elif isinstance(parent, _Cell):
        parent_element = parent._tc
    else:
        raise TypeError(f"不支持的容器类型：{type(parent)!r}")

    for child in parent_element.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
            continue

        if not isinstance(child, CT_Tbl):
            continue

        table = Table(child, parent)
        for row in table.rows:
            for cell in row.cells:
                yield from _iter_docx_paragraphs(cell)


def _get_first_docx_title_info(doc) -> Optional[TitleInfo]:
    """获取 python-docx 视角下首个非空正文段落。"""
    for index, paragraph in enumerate(_iter_docx_paragraphs(doc)):
        text = _normalize_text(paragraph.text)
        if text:
            return TitleInfo(paragraph_index=index, text=text)
    return None


def _docx_has_images(doc) -> bool:
    """判断文档中是否包含图片，包含表格中的图片。"""
    for relation in doc.part.rels.values():
        if relation.reltype.endswith("/image"):
            return True
    return False


def _should_use_fast_path(title_info: Optional[TitleInfo]) -> bool:
    """短标题通常不会自动换行，直接走快速路径。"""
    if title_info is None:
        return True

    if any(marker in title_info.text for marker in ("\n", "\v")):
        return False

    return len(title_info.text) <= FAST_TITLE_CHARACTER_LIMIT


def _apply_docx_title_style(doc, title_info: TitleInfo) -> None:
    """在快速路径下将首个非空段落整体设为标题。"""
    paragraph = list(_iter_docx_paragraphs(doc))[title_info.paragraph_index]
    for run in paragraph.runs:
        _set_docx_run_font(run, TITLE_FONT, TITLE_SIZE)


def _process_file_fast(file_path: str) -> FastProcessDecision:
    """优先使用 python-docx 快速处理不需要视觉排版判断的文档。"""
    try:
        doc = Document(file_path)
        has_images = _docx_has_images(doc)
        title_info = _get_first_docx_title_info(doc)
        if not _should_use_fast_path(title_info):
            return FastProcessDecision(
                result=ProcessResult(success=False, error="NEEDS_WORD_LAYOUT"),
                needs_word_layout=True,
                has_images=has_images,
            )

        if not has_images:
            _apply_docx_line_spacing(doc)
        if title_info is not None:
            _apply_docx_title_style(doc, title_info)
        doc.save(file_path)
        return FastProcessDecision(
            result=ProcessResult(success=True),
            needs_word_layout=False,
            has_images=has_images,
        )
    except Exception as exc:
        return FastProcessDecision(
            result=ProcessResult(success=False, error=str(exc)),
            needs_word_layout=False,
            has_images=False,
        )


def get_first_non_empty_paragraph(doc):
    """获取文档中第一个非空段落，表格中的段落也会包含在内。"""
    for index in range(1, doc.Paragraphs.Count + 1):
        paragraph = doc.Paragraphs(index)
        if _paragraph_text(paragraph):
            return paragraph
    return None


def _get_first_visual_line_range(doc, paragraph):
    """返回首个非空段落的第一条视觉行范围。"""
    _, _, _, wd_line, _ = _get_word_constants()

    paragraph_range = paragraph.Range.Duplicate
    paragraph_range.MoveEnd(-1)

    paragraph_start = paragraph_range.Start
    paragraph_end = paragraph_range.End
    if paragraph_end <= paragraph_start:
        return None

    first_line_range = paragraph_range.Duplicate
    first_line_range.End = min(paragraph_start + 1, paragraph_end)
    first_line_range.Expand(wd_line)

    if first_line_range.Start < paragraph_start:
        first_line_range.Start = paragraph_start
    if first_line_range.End > paragraph_end:
        first_line_range.End = paragraph_end

    if first_line_range.End <= first_line_range.Start:
        return None

    return first_line_range


def format_document(doc, apply_line_spacing: bool) -> None:
    """按规则修改首个视觉行，并按需设置全文行距。"""
    if apply_line_spacing:
        _apply_document_line_spacing(doc)

    title_paragraph = get_first_non_empty_paragraph(doc)

    if title_paragraph is not None:
        try:
            first_line_range = _get_first_visual_line_range(
                doc,
                title_paragraph,
            )
        except Exception:
            first_line_range = None

        if first_line_range is not None:
            _apply_range_font(first_line_range, TITLE_FONT, TITLE_SIZE)
        else:
            _apply_range_font(title_paragraph.Range, TITLE_FONT, TITLE_SIZE)


def _process_file_with_word(
    word_app,
    file_path: str,
    apply_line_spacing: bool,
) -> ProcessResult:
    """使用 Word 排版引擎处理需要精确视觉首行的文档。"""
    doc = None
    try:
        doc = word_app.Documents.Open(
            FileName=file_path,
            ReadOnly=False,
            AddToRecentFiles=False,
            ConfirmConversions=False,
            NoEncodingDialog=True,
        )
        format_document(doc, apply_line_spacing=apply_line_spacing)
        doc.Save()
        return ProcessResult(success=True)
    except Exception as exc:
        return ProcessResult(success=False, error=str(exc))
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass


def process_file(word_app, file_path: str) -> Tuple[ProcessResult, bool, bool]:
    """优先快速处理，必要时再回退到 Word。"""
    print(f"正在处理文件：{file_path}", flush=True)

    fast_decision = _process_file_fast(file_path)
    if fast_decision.result.success:
        return fast_decision.result, False, not fast_decision.has_images

    if not fast_decision.needs_word_layout:
        return fast_decision.result, False, not fast_decision.has_images

    if word_app is None:
        return (
            ProcessResult(success=False, error="NEEDS_WORD_LAYOUT"),
            True,
            not fast_decision.has_images,
        )

    return (
        _process_file_with_word(
            word_app,
            file_path,
            apply_line_spacing=not fast_decision.has_images,
        ),
        True,
        not fast_decision.has_images,
    )


def _ensure_word_app(word_app):
    """按需启动一个可复用的 Word 实例。"""
    if word_app is not None:
        return word_app

    _, wd_alerts_none, _, _, _ = _get_word_constants()
    word_app = win32com.client.DispatchEx("Word.Application")
    word_app.Visible = False
    word_app.DisplayAlerts = wd_alerts_none
    try:
        word_app.ScreenUpdating = False
    except Exception:
        pass
    return word_app


def main() -> int:
    if len(sys.argv) != 2:
        print('用法：python format_word_docs.py "D:\\docs"')
        return 1

    root_dir = os.path.abspath(sys.argv[1])
    if not os.path.isdir(root_dir):
        print(f"目录不存在：{root_dir}")
        return 1

    pythoncom.CoInitialize()
    word_app = None
    success_count = 0
    failure_count = 0
    failures = []

    try:
        word_files = list(iter_word_files(root_dir))
        if not word_files:
            print(f"未找到 .docx 文件：{root_dir}")
            return 0

        for file_path in word_files:
            result, used_word_app, apply_line_spacing = process_file(
                word_app,
                file_path,
            )
            if used_word_app and word_app is None:
                word_app = _ensure_word_app(word_app)
                result = _process_file_with_word(
                    word_app,
                    file_path,
                    apply_line_spacing=apply_line_spacing,
                )
            if result.success:
                success_count += 1
                print(f"处理成功：{file_path}", flush=True)
            else:
                failure_count += 1
                failure_message = result.error or "未知错误"
                failures.append((file_path, failure_message))
                print(f"处理失败：{file_path}", flush=True)
                print(f"失败原因：{failure_message}", flush=True)

        print("\n处理完成")
        print(f"成功处理文件数量：{success_count}")
        print(f"失败文件数量：{failure_count}")

        if failures:
            print("失败明细：")
            for file_path, error_message in failures:
                print(f"- {file_path} -> {error_message}")

        return 0 if failure_count == 0 else 2
    finally:
        if word_app is not None:
            try:
                word_app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    raise SystemExit(main())
