"""
锚点缩减：模型给出的"替换锚点"跨越多行/多个段落（如图表的 标题\n数据标签\n坐标轴标题），
而 PPT 里这些行是彼此独立的段落，整串锚点在任何单个段落里都找不到。

做法：对 锚点 与 建议值 按行 diff，缩出真正改动的部分，同时把没变的邻居行保留下来，
作为"定位线索"给候选位置打分。仅在原锚点找不到时才使用，不影响已能命中的正常锚点。
"""
import difflib
import re
from dataclasses import dataclass
from typing import List, Optional, Tuple

# 切分边界：空白 / 数字（含千分位、小数点）/ 字母或汉字连续段 / 单个标点。
# 公共前后缀只会在这些边界处裁剪，保证 102 → 10034 不会被裁成 2 → 034。
_TOKEN_RE = re.compile(r"\s+|\d+(?:[.,]\d+)*|[^\W\d_]+|.", re.S)
_NUMERIC_RE = re.compile(r"[\s+\-]?\d[\d.,]*\s*%?")


@dataclass
class ReductionPlan:
    # 每处改动给出若干 (旧, 新) 候选，由粗到细：先整行，再裁掉公共前后缀后的最小片段
    pairs: List[List[Tuple[str, str]]]
    # 未改动的邻居行（锚点中前后没变的行），用于判断候选位置是否在正确的图表/文本框里
    hints: List[str]


def _normalize_lines(text: str) -> List[str]:
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\x0b", "\n").split("\n")


def trim_common_tokens(old: str, new: str) -> Tuple[str, str]:
    """裁掉 old/new 在词元边界上的公共前缀和后缀；裁完任一侧为空则原样返回。"""
    to, tn = _TOKEN_RE.findall(old), _TOKEN_RE.findall(new)
    limit = min(len(to), len(tn))
    i = 0
    while i < limit and to[i] == tn[i]:
        i += 1
    j = 0
    while j < limit - i and to[-1 - j] == tn[-1 - j]:
        j += 1
    core_old = "".join(to[i:len(to) - j]).strip()
    core_new = "".join(tn[i:len(tn) - j]).strip()
    if not core_old or not core_new:
        return old, new
    return core_old, core_new


def reduce_replacement(old: str, new: str) -> Optional[ReductionPlan]:
    """
    把多行的 (锚点, 建议值) 缩成真正要替换的片段 + 邻居行线索。
    无法安全缩减时返回 None（没有邻居行线索、或存在纯新增/纯删除的行）。
    """
    old_lines, new_lines = _normalize_lines(old), _normalize_lines(new)
    matcher = difflib.SequenceMatcher(None, old_lines, new_lines, autojunk=False)

    pairs: List[List[Tuple[str, str]]] = []
    hints: List[str] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            hints.extend(line.strip() for line in old_lines[i1:i2] if line.strip())
        elif tag == "replace":
            # 行数相同：逐行配对（PPT 里每行是独立段落）；行数不同：整块作为一处改动
            if (i2 - i1) == (j2 - j1):
                blocks = [(old_lines[i1 + k], new_lines[j1 + k]) for k in range(i2 - i1)]
            else:
                blocks = [("\n".join(old_lines[i1:i2]), "\n".join(new_lines[j1:j2]))]
            for block_old, block_new in blocks:
                line_old, line_new = block_old.strip(), block_new.strip()
                if line_old == line_new:
                    if line_old:
                        hints.append(line_old)
                    continue
                if not line_old or not line_new:
                    return None
                options = [(line_old, line_new)]
                core = trim_common_tokens(line_old, line_new)
                if core != (line_old, line_new):
                    options.append(core)
                pairs.append(options)
        else:
            # insert / delete：没有可定位的旧文本，无法安全缩减
            return None

    if not pairs or not hints:
        return None
    return ReductionPlan(pairs=pairs, hints=hints)


def is_numeric_like(text: str) -> bool:
    return bool(_NUMERIC_RE.fullmatch((text or "").strip()))


def find_span(full: str, core: str) -> Optional[Tuple[int, int]]:
    """
    在 full 中查找 core，返回首个合法位置 (start, end)。
    core 是数值时要求两侧不与其他数字相连（含千分位/小数点），
    避免 "102" 命中 "1020"、"2102"、"3.102"、"102.5" 内部。
    """
    if not core:
        return None
    if is_numeric_like(core):
        pattern = r"(?<!\d)(?<!\d[.,])" + re.escape(core.strip()) + r"(?!\d)(?![.,]\d)"
        match = re.search(pattern, full)
        return (match.start(), match.end()) if match else None
    idx = full.find(core)
    return (idx, idx + len(core)) if idx >= 0 else None


def normalize_for_hint(text: str) -> str:
    """线索比较用：去掉全部空白（PPT 里常有 "福 利标准" 这类多余空格）。"""
    return re.sub(r"\s+", "", text or "")
