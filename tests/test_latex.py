"""LaTeX 公式区间配对的单元测试。"""

from word2md.mathtype import build_latex_ranges


def _no_breaks(start: int, end: int) -> str:
    return "x"


def test_display_formula():
    ranges = build_latex_ranges([(2, 4)], [(10, 12)], [], _no_breaks)
    assert ranges == [(2, 12)]


def test_display_formula_spans_paragraphs():
    # 块级公式允许跨段落（Word 文档中 \[、内容、\] 可能各占一段）
    ranges = build_latex_ranges([(0, 2)], [(9, 11)], [], lambda s, e: "\\[\rF=ma\r\\]")
    assert ranges == [(0, 11)]


def test_inline_formula():
    ranges = build_latex_ranges([], [], [(0, 1), (4, 5)], lambda s, e: "$a$")
    assert ranges == [(0, 5)]


def test_inline_formula_not_across_lines():
    ranges = build_latex_ranges([], [], [(0, 1), (4, 5)], lambda s, e: "$a\rb$")
    assert ranges == []


def test_inline_formula_not_across_table_cells():
    ranges = build_latex_ranges([], [], [(0, 1), (4, 5)], lambda s, e: "$a\x07b$")
    assert ranges == []


def test_multiple_formulas_without_overlap():
    ranges = build_latex_ranges(
        [(5, 7)],
        [(12, 14)],
        [(0, 1), (2, 3), (18, 19), (20, 21)],
        _no_breaks,
    )
    assert ranges == [(0, 3), (5, 14), (18, 21)]


def test_inline_range_inside_display_is_ignored():
    ranges = build_latex_ranges([(0, 2)], [(10, 12)], [(3, 4), (5, 6)], _no_breaks)
    assert ranges == [(0, 12)]


def test_plain_text_has_no_match():
    assert build_latex_ranges([], [], [], _no_breaks) == []


from word2md.mathtype import _group_latex_ranges


def _clear(_start: int, _end: int) -> bool:
    return True


def _blocked(_start: int, _end: int) -> bool:
    return False


def test_group_merges_close_formulas():
    ranges = [(0, 5), (10, 15), (20, 25)]
    assert _group_latex_ranges(ranges, _clear) == [ranges]


def test_group_splits_when_gap_is_not_clear():
    ranges = [(0, 5), (10, 15)]
    assert _group_latex_ranges(ranges, _blocked) == [[(0, 5)], [(10, 15)]]


def test_group_respects_max_span():
    ranges = [(0, 5), (10, 15)]
    assert _group_latex_ranges(ranges, _clear, max_span=10) == [
        [(0, 5)],
        [(10, 15)],
    ]


def test_group_respects_max_formulas():
    ranges = [(0, 5), (6, 10)]
    assert _group_latex_ranges(ranges, _clear, max_formulas=1) == [
        [(0, 5)],
        [(6, 10)],
    ]
