"""通过 Word 自动化在 LaTeX 文本与 MathType 公式之间批量转换。

- ``convert_latex_to_mathtype``：把文档中的 LaTeX 文本公式转成 MathType 公式；
- ``convert_mathtype``：把 MathType 公式批量转回 TeX 文本。

两者都依赖 Windows + Word + MathType 插件（``MTCommand_TeXToggle``）。
若文档已经在 Word 中打开，会直接附加到该文档进行操作，无需先关闭。
LaTeX → MathType 时会把相邻且中间没有其他对象的公式合并为批量转换，以减少
逐个调用 ``MTCommand_TeXToggle`` 的开销。
"""

from __future__ import annotations

import os
from contextlib import contextmanager
from collections.abc import Callable, Iterator, Sequence
from pathlib import Path

__all__ = ["convert_latex_to_mathtype", "convert_mathtype", "build_latex_ranges"]

_WORD_OLE_TYPE = 1  # wdInlineShapeEmbeddedOLEObject
_TEX_TOGGLE_COMMAND = "MTCommand_TeXToggle"  # 等价于 MathType 的 Alt+\
_WD_FIND_STOP = 0  # wdFindStop

_DISPLAY_START = r"\["
_DISPLAY_END = r"\]"
_INLINE_MARK = "$"
_LINE_BREAKS = "\r\n\x07\x0c"  # 段落标记、手动换行、单元格标记、分页符

# MathType 的 Toggle TeX 对超长选区会静默不处理（实测约 32K 字符处失效），
# 同时批量选区越长速度越慢，因此按较小跨度分批。
_MAX_BATCH_SPAN = 5000
_MAX_BATCH_FORMULAS = 40


def _load_win32():
    try:
        import win32com.client as win32
    except ImportError as exc:
        raise ImportError(
            "MathType 转换需要 pywin32，请执行: pip install pywin32"
        ) from exc
    return win32


def _normalize_path(value) -> str:
    """把路径统一成便于比较的形式（绝对路径 + 小写）。"""
    try:
        return os.path.normcase(os.path.abspath(os.fspath(value)))
    except (OSError, TypeError):
        return os.path.normcase(str(value))


def _same_document(left, right) -> bool:
    try:
        return _normalize_path(left.FullName) == _normalize_path(right.FullName)
    except Exception:
        return False


def _get_open_document(win32, path: str | Path):
    """从 Running Object Table 查找已在 Word 中打开的文档。

    已打开的文档会注册在 ROT 中，直接取回该 Document 对象即可操作，
    不必再从磁盘打开，因此不会受 ``~$`` 锁文件或只读共享的影响。
    """
    try:
        import pythoncom
    except ImportError:
        return None

    target = _normalize_path(path)
    try:
        context = pythoncom.CreateBindCtx(0)
        rot = pythoncom.GetRunningObjectTable()
        enum = rot.EnumRunning()
    except Exception:
        return None

    while True:
        try:
            batch = enum.Next(1)
        except Exception:
            return None
        if not batch:
            return None
        for moniker in batch:
            try:
                display_name = moniker.GetDisplayName(context, None)
            except Exception:
                continue
            if not display_name or _normalize_path(display_name) != target:
                continue
            try:
                unknown = rot.GetObject(moniker)
                dispatch = unknown.QueryInterface(pythoncom.IID_IDispatch)
                return win32.Dispatch(dispatch)
            except Exception:
                continue


def _snapshot_word_state(word, doc) -> dict:
    """记录用户 Word 的界面状态，并在转换期间临时关闭屏幕刷新和提示框。"""
    state = {
        "active_document": None,
        "selection_start": None,
        "selection_end": None,
        "screen_updating": None,
        "display_alerts": None,
    }
    try:
        state["active_document"] = word.ActiveDocument
        state["selection_start"] = word.Selection.Start
        state["selection_end"] = word.Selection.End
    except Exception:
        pass
    try:
        state["screen_updating"] = word.ScreenUpdating
        word.ScreenUpdating = False
    except Exception:
        pass
    try:
        state["display_alerts"] = word.DisplayAlerts
        word.DisplayAlerts = 0
    except Exception:
        pass
    return state


def _restore_word_state(word, doc, state: dict) -> None:
    """恢复用户 Word 的选区、当前文档和界面状态。"""
    active = state.get("active_document")
    try:
        if active is not None and not _same_document(active, doc):
            active.Activate()
        target = active if active is not None else doc
        if state.get("selection_start") is not None:
            target.Range(
                Start=state["selection_start"], End=state["selection_end"]
            ).Select()
    except Exception:
        pass
    try:
        if state.get("screen_updating") is not None:
            word.ScreenUpdating = state["screen_updating"]
    except Exception:
        pass
    try:
        if state.get("display_alerts") is not None:
            word.DisplayAlerts = state["display_alerts"]
    except Exception:
        pass


@contextmanager
def _open_document(docx_path: str | Path) -> Iterator[tuple]:
    """打开文档并返回 ``(word, doc)``。

    若文档已经在 Word 中打开，则直接从 Running Object Table 附加到该文档，
    转换后只保存、不关闭，也不会退出用户正在使用的 Word；否则使用独立的
    隐藏 Word 实例打开，结束后关闭文档并退出该实例。
    """
    win32 = _load_win32()
    path = Path(docx_path).resolve()

    doc = _get_open_document(win32, path)
    if doc is not None:
        if doc.ReadOnly:
            raise PermissionError(
                f"文档以只读方式打开，无法保存修改: {doc.FullName}"
            )
        word = doc.Application
        state = _snapshot_word_state(word, doc)
        try:
            yield word, doc
            doc.Save()
        finally:
            _restore_word_state(word, doc, state)
        return

    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.ScreenUpdating = False
    word.DisplayAlerts = 0
    doc = None
    try:
        doc = word.Documents.Open(str(path))
        if doc.ReadOnly:
            raise PermissionError(
                f"文档以只读方式打开，无法保存修改: {doc.FullName}"
            )
        yield word, doc
        doc.Save()
    finally:
        if doc is not None:
            doc.Close(SaveChanges=0)
        word.Quit()


def build_latex_ranges(
    display_starts: Sequence[tuple[int, int]],
    display_ends: Sequence[tuple[int, int]],
    dollar_spans: Sequence[tuple[int, int]],
    text_between: Callable[[int, int], str],
) -> list[tuple[int, int]]:
    """根据 Word ``Find`` 找到的标记位置构造 LaTeX 公式区间。

    Args:
        display_starts: 每个 ``\\[`` 的 ``(Start, End)``。
        display_ends: 每个 ``\\]`` 的 ``(Start, End)``。
        dollar_spans: 每个 ``$`` 的 ``(Start, End)``。
        text_between: 返回 ``(start, end)`` 之间文本的回调，用于判断行内公式是否跨行。

    Returns:
        按起点升序排列的 ``(start, end)`` 区间列表。
    """
    ranges: list[tuple[int, int]] = []
    used_ends: set[int] = set()

    # 块级公式：\\[ 与之后最近的 \\] 配对
    for open_start, open_end in display_starts:
        for index, (close_start, close_end) in enumerate(display_ends):
            if index in used_ends or close_start < open_end:
                continue
            ranges.append((open_start, close_end))
            used_ends.add(index)
            break

    # 行内公式：连续的 $ 两两配对，且中间不能跨行
    i = 0
    while i + 1 < len(dollar_spans):
        start = dollar_spans[i][0]
        end = dollar_spans[i + 1][1]
        inner = text_between(start, end)
        if any(ch in inner for ch in _LINE_BREAKS):
            i += 1
            continue
        if _overlaps(start, end, ranges):
            i += 1
            continue
        ranges.append((start, end))
        i += 2

    ranges.sort()
    return ranges


def _overlaps(start: int, end: int, ranges: Sequence[tuple[int, int]]) -> bool:
    return any(start < r_end and end > r_start for r_start, r_end in ranges)


def _find_all(doc, needle: str) -> list[tuple[int, int]]:
    """用 Word ``Find`` 返回某一标记的真实 Range 位置。

    不能使用 ``doc.Content.Text`` 的下标作为 Range 偏移：文档中的域代码
    （如 EndNote 引文）会占用字符位置，却不会出现在 ``Content.Text`` 中，
    直接用文本下标会导致选区整体错位。
    """
    end = doc.Content.End
    if end <= 0:
        return []

    rng = doc.Range(Start=0, End=end)
    find = rng.Find
    find.ClearFormatting()
    find.Text = needle
    find.Forward = True
    find.Wrap = _WD_FIND_STOP
    find.MatchWildcards = False
    find.MatchCase = True

    hits: list[tuple[int, int]] = []
    while find.Execute():
        hits.append((rng.Start, rng.End))
        if rng.End >= end:
            break
        rng.SetRange(rng.End, end)
    return hits


def _locate_latex_ranges(doc) -> list[tuple[int, int]]:
    """定位文档中所有可转换的 LaTeX 公式区间（真实 Range 位置）。"""
    return build_latex_ranges(
        _find_all(doc, _DISPLAY_START),
        _find_all(doc, _DISPLAY_END),
        _find_all(doc, _INLINE_MARK),
        lambda start, end: doc.Range(Start=start, End=end).Text,
    )


def _gap_is_clear(doc, start: int, end: int) -> bool:
    """判断两个公式之间的区域能否安全纳入同一次批量转换。

    ``MTCommand_TeXToggle`` 是双向的：若选区中夹着已有 MathType 公式，
    会把它们反向转成 TeX；夹着其他内嵌对象/OMML 公式也可能产生意外结果。
    """
    if start >= end:
        return True

    rng = doc.Range(Start=start, End=end)
    if any(
        mark in rng.Text for mark in (_INLINE_MARK, _DISPLAY_START, _DISPLAY_END)
    ):
        return False
    try:
        if rng.InlineShapes.Count:
            return False
    except Exception:
        return False
    try:
        if rng.OMaths.Count:
            return False
    except Exception:
        pass
    return True


def _group_latex_ranges(
    ranges: Sequence[tuple[int, int]],
    gap_is_clear: Callable[[int, int], bool],
    *,
    max_span: int = _MAX_BATCH_SPAN,
    max_formulas: int = _MAX_BATCH_FORMULAS,
) -> list[list[tuple[int, int]]]:
    """把相邻 LaTeX 公式分组成可安全批量转换的块。

    只有公式之间没有任何内嵌对象、OMML 公式或其他 TeX 标记时才合并；
    同时限制单次选区的字符跨度和公式数量，避免触发 MathType 的超长选区失效。
    """
    chunks: list[list[tuple[int, int]]] = []
    current: list[tuple[int, int]] = []

    for start, end in ranges:
        if current:
            chunk_start = current[0][0]
            merge = (
                end - chunk_start <= max_span
                and len(current) < max_formulas
                and gap_is_clear(current[-1][1], start)
            )
            if not merge:
                chunks.append(current)
                current = []

        current.append((start, end))

    if current:
        chunks.append(current)
    return chunks


def _toggle_range(word, doc, start: int, end: int) -> tuple[bool, str]:
    """转换单个公式，返回 ``(是否成功, 失败信息)``。"""
    rng = doc.Range(Start=start, End=end)
    latex = rng.Text
    rng.Select()
    before = doc.InlineShapes.Count
    try:
        word.Run(_TEX_TOGGLE_COMMAND)
    except Exception as exc:
        return False, f"转换失败: {latex[:60]}... 错误: {exc}"
    if doc.InlineShapes.Count > before:
        return True, ""
    return False, f"转换未生效: {latex[:60]}..."


def _toggle_chunk(
    word, doc, chunk: Sequence[tuple[int, int]]
) -> tuple[int, list[str]]:
    """一次转换一个公式块，返回 ``(新增对象数, 警告信息)``。"""
    start, end = chunk[0][0], chunk[-1][1]
    text = doc.Range(Start=start, End=end).Text
    doc.Range(Start=start, End=end).Select()
    before = doc.InlineShapes.Count
    try:
        word.Run(_TEX_TOGGLE_COMMAND)
    except Exception as exc:
        return 0, [f"批量转换失败（{len(chunk)} 个公式）: {exc}"]

    delta = doc.InlineShapes.Count - before
    if delta <= 0:
        return 0, [f"批量转换未生效（{len(chunk)} 个公式）: {text[:60]}..."]
    return delta, []


def convert_latex_to_mathtype(
    docx_path: str | Path, *, quiet: bool = False
) -> tuple[int, int, int]:
    """把文档中的 LaTeX 文本公式批量转换为 MathType 公式，并就地保存。

    文档已在 Word 中打开时直接附加到该文档（不关闭、不退出 Word）；
    否则使用独立的隐藏 Word 实例打开处理后关闭。

    Args:
        docx_path: 待处理的 Word 文档路径。
        quiet: 为 True 时不显示 tqdm 进度条。

    Returns:
        (匹配数量, 成功数量, 失败数量)。

    Raises:
        ImportError: 未安装 pywin32。
    """
    from tqdm import tqdm

    matched = 0
    ok = 0
    fail = 0

    with _open_document(docx_path) as (word, doc):
        ranges = _locate_latex_ranges(doc)
        matched = len(ranges)
        chunks = _group_latex_ranges(
            ranges, lambda start, end: _gap_is_clear(doc, start, end)
        )

        converted = 0
        pbar = (
            None
            if quiet
            else tqdm(total=matched, desc="LaTeX → MathType", unit="公式")
        )
        try:
            # 倒序批量处理，避免替换后位置偏移
            for chunk in reversed(chunks):
                if len(chunk) == 1:
                    success, message = _toggle_range(word, doc, *chunk[0])
                    if success:
                        converted += 1
                    elif pbar is not None:
                        pbar.write(message)
                else:
                    delta, messages = _toggle_chunk(word, doc, chunk)
                    converted += delta
                    for message in messages:
                        if pbar is not None:
                            pbar.write(message)
                if pbar is not None:
                    pbar.update(len(chunk))

            # 只有批量转换可能漏掉公式时才重新扫描并逐个兜底
            if converted < matched:
                for start, end in reversed(_locate_latex_ranges(doc)):
                    success, message = _toggle_range(word, doc, start, end)
                    if not success:
                        fail += 1
                        if pbar is not None:
                            pbar.write(message)

            ok = matched - fail
            if pbar is not None:
                pbar.set_postfix(成功=ok, 失败=fail)
        finally:
            if pbar is not None:
                pbar.close()

    return matched, ok, fail


def convert_mathtype(docx_path: str | Path, *, quiet: bool = False) -> tuple[int, int]:
    """将文档中的 MathType OLE 公式批量转换为 TeX 文本，并就地保存。

    Args:
        docx_path: 待处理的 Word 文档路径。
        quiet: 为 True 时不显示 tqdm 进度条。

    Returns:
        (成功数量, 失败数量)。

    Raises:
        ImportError: 未安装 pywin32。
    """
    from tqdm import tqdm

    ok = 0
    fail = 0

    with _open_document(docx_path) as (word, doc):
        # 先统计 MathType OLE 对象数量，作为进度条总数
        total = sum(
            1
            for i in range(1, doc.InlineShapes.Count + 1)
            if doc.InlineShapes(i).Type == _WORD_OLE_TYPE
        )

        pbar = (
            None if quiet else tqdm(total=total, desc="转换 MathType", unit="公式")
        )
        try:
            # 倒序遍历，避免转换过程中集合变化导致索引错乱
            for i in range(doc.InlineShapes.Count, 0, -1):
                shape = doc.InlineShapes(i)
                if shape.Type != _WORD_OLE_TYPE:
                    continue

                try:
                    shape.Select()
                    word.Run(_TEX_TOGGLE_COMMAND)
                    ok += 1
                except Exception as exc:  # 单个公式失败时继续处理其余公式
                    fail += 1
                    if pbar is not None:
                        pbar.write(f"第 {i} 个对象转换失败: {exc}")
                finally:
                    if pbar is not None:
                        pbar.update(1)
                        pbar.set_postfix(成功=ok, 失败=fail)
        finally:
            if pbar is not None:
                pbar.close()

    return ok, fail
