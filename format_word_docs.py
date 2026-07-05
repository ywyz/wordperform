"""批量规范化 Word 文档格式。

依赖安装：
    pip install pywin32

用法：
    python format_word_docs.py "D:\\docs"
"""

from __future__ import annotations

import os
import sys
from dataclasses import dataclass
from typing import Iterable, Optional, Tuple

import pythoncom
import win32com.client


TITLE_FONT = "SimHei"
BODY_FONT = "SimSun"
TITLE_SIZE = 16  # 三号
BODY_SIZE = 12  # 小四
FIXED_LINE_SPACING = 20


@dataclass
class ProcessResult:
    success: bool
    error: Optional[str] = None


def iter_word_files(root_dir: str) -> Iterable[str]:
    """递归遍历目录下的 Word 文件，跳过临时文件。"""
    for current_dir, _, file_names in os.walk(root_dir):
        for file_name in file_names:
            lower_name = file_name.lower()
            if lower_name.startswith("~$"):
                continue
            if not lower_name.endswith((".doc", ".docx")):
                continue
            yield os.path.join(current_dir, file_name)


def _get_word_constants() -> Tuple[int, int, int]:
    """兼容不同 pywin32 生成常量的方式。"""
    wd_main_text_story = getattr(win32com.client.constants, "wdMainTextStory", 1)
    wd_line_space_exactly = getattr(win32com.client.constants, "wdLineSpaceExactly", 4)
    wd_alerts_none = getattr(win32com.client.constants, "wdAlertsNone", 0)
    return wd_main_text_story, wd_line_space_exactly, wd_alerts_none


def _is_text_paragraph(paragraph) -> bool:
    """判断是否为正文里的普通段落，主动跳过表格中的段落。"""
    try:
        return paragraph.Range.Tables.Count == 0
    except Exception:
        return False


def _paragraph_text(paragraph) -> str:
    """读取段落文本，并去掉 Word 的结束标记。"""
    text = paragraph.Range.Text
    if text is None:
        return ""
    return text.replace("\r", "").replace("\x07", "").replace("\xa0", " ").strip()


def _apply_paragraph_style(paragraph, font_name: str, font_size: int, line_spacing: int) -> None:
    """只修改段落文本的字体、字号和行间距。"""
    if not _is_text_paragraph(paragraph):
        return

    # 仅处理正文 story 中的普通段落，避免影响表格、页眉页脚等结构。
    paragraph.Range.Font.NameFarEast = font_name
    paragraph.Range.Font.Name = font_name
    paragraph.Range.Font.Size = font_size
    paragraph.Range.ParagraphFormat.LineSpacingRule = getattr(
        win32com.client.constants, "wdLineSpaceExactly", 4
    )
    paragraph.Range.ParagraphFormat.LineSpacing = line_spacing


def clean_empty_paragraphs(doc) -> None:
    """清理连续空段落，效果类似在 Word 中反复执行 ^p^p 替换为 ^p。"""
    wd_main_text_story, _, _ = _get_word_constants()
    main_range = doc.StoryRanges(wd_main_text_story)

    while True:
        paragraph_count = main_range.Paragraphs.Count
        if paragraph_count <= 1:
            break

        deleted_any = False
        previous_was_empty = False

        # 从后向前删除，避免段落集合在删除时整体前移。
        for index in range(paragraph_count, 0, -1):
            paragraph = main_range.Paragraphs(index)
            if not _is_text_paragraph(paragraph):
                previous_was_empty = False
                continue

            current_text = _paragraph_text(paragraph)
            current_is_empty = current_text == ""

            if current_is_empty and previous_was_empty:
                paragraph.Range.Delete()
                deleted_any = True
            else:
                previous_was_empty = current_is_empty

        if not deleted_any:
            break


def get_first_non_empty_paragraph(doc):
    """获取清理后的第一个非空正文段落，作为标题。"""
    wd_main_text_story, _, _ = _get_word_constants()
    main_range = doc.StoryRanges(wd_main_text_story)

    for index in range(1, main_range.Paragraphs.Count + 1):
        paragraph = main_range.Paragraphs(index)
        if not _is_text_paragraph(paragraph):
            continue
        if _paragraph_text(paragraph):
            return paragraph
    return None


def format_document(doc) -> None:
    """统一格式化文档正文段落。"""
    wd_main_text_story, _, _ = _get_word_constants()
    main_range = doc.StoryRanges(wd_main_text_story)

    title_paragraph = get_first_non_empty_paragraph(doc)

    for index in range(1, main_range.Paragraphs.Count + 1):
        paragraph = main_range.Paragraphs(index)
        if not _is_text_paragraph(paragraph):
            continue

        # 标题仅认定为清理空段落之后的第一个非空正文段落。
        if title_paragraph is not None and paragraph.Range.Start == title_paragraph.Range.Start:
            _apply_paragraph_style(paragraph, TITLE_FONT, TITLE_SIZE, FIXED_LINE_SPACING)
        else:
            _apply_paragraph_style(paragraph, BODY_FONT, BODY_SIZE, FIXED_LINE_SPACING)


def process_file(word_app, file_path: str) -> ProcessResult:
    """处理单个 Word 文件；失败时返回错误信息，不中断后续文件。"""
    doc = None
    try:
        print(f"正在处理文件：{file_path}", flush=True)

        doc = word_app.Documents.Open(
            FileName=file_path,
            ReadOnly=False,
            AddToRecentFiles=False,
            ConfirmConversions=False,
            ReadOnlyRecommended=False,
            NoEncodingDialog=True,
        )

        clean_empty_paragraphs(doc)
        format_document(doc)

        # 直接保存原文件，不另存为。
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
        word_app = win32com.client.DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = getattr(win32com.client.constants, "wdAlertsNone", 0)
        try:
            word_app.ScreenUpdating = False
        except Exception:
            pass

        word_files = list(iter_word_files(root_dir))
        if not word_files:
            print(f"未找到 Word 文件：{root_dir}")
            return 0

        for file_path in word_files:
            result = process_file(word_app, file_path)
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