# 漏译/多译结论的后处理校验（分块检查后、写回前）
#
# 背景：AI 只看到一个分块（局部窗口），块首块尾可能少几行；它会把"块外已存在"的内容
# 当成漏译，写回时又把锚点段落整段替换，造成重复/误删。这里用程序对结论做核验：
#   1. 建议补回的内容在锚点附近的译文里其实已经存在 → 判定为误报，直接丢弃
#   2. 无法确认、或写回风险高 → 标记 _report_only，只进报告，不写回
# 只处理 错误类型 为 漏译 / 多译 的条目，数值错误等其他类型原样放行。

import re
import unicodedata
from typing import Callable, Dict, List, Optional, Sequence, Tuple

OMISSION_TYPES = ("漏译", "多译")
COVER_WINDOW_LINES = 8        # 在锚点前后各看多少行
SHINGLE = 6                   # 字符 n-gram 长度
SHINGLE_COVERED = 0.6         # n-gram 覆盖率达到该值视为"已存在"
TOKEN_COVERED = 0.9           # ASCII 词元覆盖率达到该值视为"已存在"
TOKEN_MIN_COUNT = 3           # 词元覆盖判定至少需要的词元数
TOKEN_MIN_ASCII_RATIO = 0.5   # 补回内容中 ASCII 字符占比达到该值才用词元覆盖判定
AUTO_WRITE_MAX_CHARS = 80     # 超过该长度的补回内容不自动写回
AUTO_WRITE_MAX_LINES = 3      # 超过该行数的补回内容不自动写回

_TOKEN_RE = re.compile(r"[A-Za-z0-9]+")


def _norm(text: str) -> str:
    """NFKC + 去掉所有空白，用于不受格式影响的包含判断。"""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text or ""))


def _shingles(norm_text: str) -> set:
    if len(norm_text) < SHINGLE:
        return {norm_text} if norm_text else set()
    return {norm_text[i:i + SHINGLE] for i in range(len(norm_text) - SHINGLE + 1)}


def _tokens(text: str) -> set:
    toks = _TOKEN_RE.findall(unicodedata.normalize("NFKC", text or ""))
    return {t.lower() for t in toks if len(t) >= 2}


def _added_content(anchor: str, suggestion: str) -> str:
    """建议值相对锚点"新增"的部分；建议值不含锚点时视为整段都是新增。"""
    if anchor and anchor in suggestion:
        return suggestion.replace(anchor, "", 1).strip()
    return suggestion.strip()


def _is_covered(added: str, window_text: str) -> bool:
    """补回内容是否已存在于窗口文本中。"""
    added_norm = _norm(added)
    if not added_norm:
        return True
    win_norm = _norm(window_text)
    if added_norm in win_norm:
        return True

    ascii_chars = sum(1 for c in added_norm if c.isascii())
    if ascii_chars / len(added_norm) >= TOKEN_MIN_ASCII_RATIO:
        toks = _tokens(added)
        if len(toks) >= TOKEN_MIN_COUNT:
            if len(toks & _tokens(window_text)) / len(toks) >= TOKEN_COVERED:
                return True

    sh = _shingles(added_norm)
    return bool(sh) and len(sh & _shingles(win_norm)) / len(sh) >= SHINGLE_COVERED


def _anchor_positions(trans_lines: Sequence[str], anchor: str,
                      trans_range: Tuple[int, int]) -> List[int]:
    """锚点首行在分块范围内出现的行号（全文行号）。"""
    first = next((ln.strip() for ln in anchor.split("\n") if ln.strip()), "")
    if not first:
        return []
    start, end = trans_range
    end = min(end, len(trans_lines))
    return [i for i in range(max(start, 0), end) if first in trans_lines[i]]


def _mark_report_only(item: Dict, why: str) -> None:
    item["_report_only"] = True
    item["_guard_note"] = why
    reason = item.get("修改理由") or ""
    item["修改理由"] = f"[仅报告·{why}] {reason}".strip()


def apply_omission_guard(items: List[Dict], orig_chunk: str, trans_chunk: str,
                         trans_lines: Sequence[str], trans_range: Tuple[int, int],
                         boundary_safe: bool,
                         log: Optional[Callable[[str], None]] = print) -> Tuple[List[Dict], List[Dict]]:
    """
    校验一个分块里的漏译/多译结论。

    trans_lines : 整篇译文按 "\\n" 切开的行（块外内容也能参与核对）
    trans_range : 该块在 trans_lines 中的 (起, 止) 行号，左闭右开
    返回 (kept, dropped)：kept 可能带 _report_only 标记，dropped 是确认误报被丢弃的条目。
    """
    kept: List[Dict] = []
    dropped: List[Dict] = []
    full_text = "\n".join(trans_lines)
    orig_norm = _norm(orig_chunk)

    for item in items:
        if (item.get("错误类型") or "").strip() not in OMISSION_TYPES:
            kept.append(item)
            continue

        anchor = (item.get("替换锚点") or item.get("译文数值") or "").strip()
        suggestion = (item.get("译文修改建议值") or "").strip()
        is_omission = (item.get("错误类型") or "").strip() == "漏译"

        positions = _anchor_positions(trans_lines, anchor, trans_range) if anchor else []

        # 1) 补回内容在锚点附近已存在 → 误报
        if is_omission and positions:
            added = _added_content(anchor, suggestion)
            covered = []
            for pos in positions:
                lo = max(0, pos - COVER_WINDOW_LINES)
                hi = min(len(trans_lines), pos + COVER_WINDOW_LINES + 1)
                covered.append(_is_covered(added, "\n".join(trans_lines[lo:hi])))
            if all(covered):
                dropped.append(item)
                if log:
                    log(f"      🛡️ 丢弃疑似误报（补回内容在译文第 {positions[0] + 1} 行附近已存在）："
                        f"{(item.get('修改理由') or '')[:40]}")
                continue

        # 2) 无法确认或写回风险高 → 仅报告
        why = None
        if not boundary_safe:
            why = "分块边缘未对齐"
        elif is_omission:
            orig_val = _norm(item.get("原文数值") or "")
            added = _added_content(anchor, suggestion)
            if not positions:
                why = "锚点不在本块译文内"
            elif orig_val and not any(
                part and part in orig_norm
                for part in (_norm(p) for p in re.split(r"[…]|\.{3,}", item.get("原文数值") or ""))
            ):
                why = "原文数值不是原文子串"
            elif len(_norm(added)) > AUTO_WRITE_MAX_CHARS or added.count("\n") + 1 > AUTO_WRITE_MAX_LINES:
                why = "补回内容过长"
            elif anchor and full_text.count(anchor) > 1:
                why = "锚点在译文中重复"
        if why:
            _mark_report_only(item, why)
            if log:
                log(f"      🛡️ 仅报告不写回（{why}）：{(item.get('修改理由') or '')[:40]}")
        kept.append(item)

    return kept, dropped
