"""
跨段落锚点缩减（DOCX）。

模型看到的是整篇拼接文本，表格里相邻单元格会被空格连在一起，于是给出的"替换锚点"
可能横跨多个单元格/段落，如 "74 1% 1% -"（实际是 74 | 1% 1% | - 三个单元格）。
这样的锚点在任何单个段落里都找不到，只能在"连续的多个段落"里按 token 序列找到。

做法：
  1. 把相邻段落展开成 token 序列，按 token 找到完整锚点所在的位置（这就是定位证据）；
  2. 把 锚点→建议值 做 token 级 diff，只取真正改动的片段（纯删除/纯新增向相邻 token 扩一格，
     保证旧文本非空且能在单个段落里找到）；
  3. 每处改动必须落在同一个段落内，由调用方在该段落内做修订。
"""
import difflib
import re
from dataclasses import dataclass
from typing import Callable, List, Optional, Sequence, Tuple

_TOKEN_RE = re.compile(r"\S+")


@dataclass(frozen=True)
class Token:
    text: str    # 原始 token 文本
    para: int    # 所在段落在段落列表中的下标
    start: int   # 段落文本内的字符起点
    end: int     # 段落文本内的字符终点（不含）


@dataclass(frozen=True)
class Edit:
    i1: int                      # 旧 token 区间 [i1, i2)（相对锚点）
    i2: int
    new_tokens: Tuple[str, ...]  # 替换成的新 token


def flatten_tokens(texts: Sequence[str]) -> List[Token]:
    """把按文档顺序排列的段落文本展开成 token 序列，并记录每个 token 的位置。"""
    flat: List[Token] = []
    for para_idx, text in enumerate(texts):
        for match in _TOKEN_RE.finditer(text or ""):
            flat.append(Token(match.group(0), para_idx, match.start(), match.end()))
    return flat


def find_runs(flat: Sequence[Token], anchor_tokens: Sequence[str],
              key: Callable[[str], str] = lambda s: s) -> List[int]:
    """返回锚点 token 序列在 flat 中所有连续命中的起始下标（比较时用 key 归一化）。"""
    n = len(anchor_tokens)
    if n == 0 or len(flat) < n:
        return []
    wanted = [key(t) for t in anchor_tokens]
    keys = [key(t.text) for t in flat]
    return [k for k in range(len(flat) - n + 1) if keys[k:k + n] == wanted]


def spans_multiple_paragraphs(flat: Sequence[Token], start: int, length: int) -> bool:
    return len({t.para for t in flat[start:start + length]}) > 1


def plan_edits(old_tokens: Sequence[str], new_tokens: Sequence[str],
               paras: Optional[Sequence[int]] = None) -> Optional[List[Edit]]:
    """
    token 级 diff，得到真正要改的片段。
      替换：旧片段 → 新片段
      纯删除：连同相邻 token 一起（"1% 1%" → "1%"）；优先前一个，删的是开头时用后一个
      纯新增：连同前一个 token 一起；新增在开头时连同后一个
    无法安全表达（整段被删光、改动区间相互重叠）时返回 None。

    paras：old_tokens 中各 token 所在的段落下标（可选）。给出时，纯删除只挑与被删 token
    同一段落的相邻 token 作陪同，避免陪同 token 落在相邻段落、导致改动横跨段落。
    例如删掉段首的自动编号 "1."，前一个 token 是上一段末尾的 "1.5"，就不该拿来陪同。
    """
    old, new = list(old_tokens), list(new_tokens)

    def same_para(a: int, b: int) -> bool:
        return paras is None or paras[a] == paras[b]

    matcher = difflib.SequenceMatcher(None, old, new, autojunk=False)
    edits: List[Edit] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            continue
        if tag == "replace":
            edits.append(Edit(i1, i2, tuple(new[j1:j2])))
        elif tag == "delete":
            # 删除段 old[i1:i2] 的所有 token 必须与陪同 token 同段，否则换一侧
            if i1 > 0 and same_para(i1 - 1, i1):
                edits.append(Edit(i1 - 1, i2, (old[i1 - 1],)))
            elif i2 < len(old) and same_para(i2 - 1, i2):
                edits.append(Edit(i1, i2 + 1, (old[i2],)))
            elif i1 > 0:
                edits.append(Edit(i1 - 1, i2, (old[i1 - 1],)))
            elif i2 < len(old):
                edits.append(Edit(i1, i2 + 1, (old[i2],)))
            else:
                return None
        else:  # insert
            if i1 > 0:
                edits.append(Edit(i1 - 1, i1, (old[i1 - 1], *new[j1:j2])))
            elif old:
                edits.append(Edit(i1, i1 + 1, (*new[j1:j2], old[i1])))
            else:
                return None

    if not edits:
        return None
    edits.sort(key=lambda e: e.i1)
    for prev, cur in zip(edits, edits[1:]):
        if cur.i1 < prev.i2:
            return None
    return edits


def edit_location(flat: Sequence[Token], run_start: int, edit: Edit) -> Optional[Tuple[int, int, int]]:
    """改动所在的 (段落下标, 起点, 终点)；改动横跨多个段落时返回 None。"""
    tokens = flat[run_start + edit.i1: run_start + edit.i2]
    if not tokens or len({t.para for t in tokens}) != 1:
        return None
    return tokens[0].para, tokens[0].start, tokens[-1].end
