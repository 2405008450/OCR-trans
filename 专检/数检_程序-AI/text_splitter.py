"""
长文本分块模块

将原文/译文按对齐的块切分，用于逐块调用 LLM 检查。
支持两种模式：
  - 原文+译文分开（split_text_pair）：按段落索引比例对齐
  - 中英双语对照单文件（split_bilingual_text）：按段落对分组

原文+译文分开模式的分块流程（4步）：
  1. auto_num_parts：只看原文字数，除以 DEFAULT_CHUNK_SIZE 向上取整
  2. compute_split_ratios：原文按段落累计字数，二分查找分割点，转为比例
  3. split_text：原文按字数均分切；译文按原文的比例映射段落索引切
  4. split_text_pair：原文第i块和译文第i块 zip 配对
"""
import re
import math
import bisect
from typing import List, Tuple, Optional

from body_extractor import extract_body_text

# ========================= 配置 =========================
# 原文+译文分开模式：每块目标字数
DEFAULT_CHUNK_SIZE = 10000
# 缓冲区扩展字符数（段落级前后扩展）
BUFFER_CHARS = 500
# 双语对照模式：每块最大字符数
BILINGUAL_CHUNK_SIZE = 10000


# ========================= 通用工具 =========================

def _count_chars(text: str) -> int:
    """统计文本的有效字数。

    中文：每个汉字算1字。
    英文：按空格分词，每个单词算1字。
    数字：连续数字串算1字。
    """
    if not text:
        return 0
    count = 0
    i = 0
    while i < len(text):
        ch = text[i]
        if '\u4e00' <= ch <= '\u9fff':
            count += 1
            i += 1
        elif ch.isdigit():
            while i < len(text) and (text[i].isdigit() or text[i] in '.,'):
                i += 1
            count += 1
        elif ch.isalpha():
            while i < len(text) and text[i].isalpha():
                i += 1
            count += 1
        else:
            i += 1
    return count


# =========================================================
# 原文+译文分开模式
# =========================================================

def auto_num_parts(text: str, chunk_size: int = DEFAULT_CHUNK_SIZE) -> int:
    """第1步：根据原文字数自动计算分块数。"""
    total = _count_chars(text)
    if total <= chunk_size:
        return 1
    return math.ceil(total / chunk_size)


def _paragraphs_and_cumulative_chars(text: str) -> Tuple[List[str], List[int]]:
    """将文本按换行拆成段落，计算每段的累计字数。

    Returns:
        (paragraphs, cumulative_chars)
        cumulative_chars[i] = 前 i+1 段的总字数
    """
    paragraphs = text.split('\n')
    cumulative = []
    total = 0
    for p in paragraphs:
        total += _count_chars(p)
        cumulative.append(total)
    return paragraphs, cumulative


def compute_split_ratios(text: str, num_parts: int) -> List[float]:
    """第2步：根据原文段落累计字数，用二分查找算出分割比例。

    比如 num_parts=3 → 需要2个分割点 → 返回 [0.33, 0.66] 之类的比例。

    Returns:
        长度为 num_parts-1 的比例列表，每个值在 0~1 之间
    """
    if num_parts <= 1:
        return []

    paragraphs, cumulative = _paragraphs_and_cumulative_chars(text)
    total_chars = cumulative[-1] if cumulative else 0
    num_paras = len(paragraphs)

    if total_chars == 0 or num_paras == 0:
        return []

    ratios = []
    for k in range(1, num_parts):
        target_chars = total_chars * k / num_parts
        # 二分查找：找到累计字数最接近 target_chars 的段落索引
        idx = bisect.bisect_left(cumulative, target_chars)
        idx = min(idx, num_paras - 1)
        ratio = idx / num_paras
        ratios.append(ratio)

    return ratios


def _buffer_end(paragraphs: List[str], start_idx: int, direction: int,
                buffer_chars: int = BUFFER_CHARS) -> int:
    """从 start_idx 向 direction 方向扩展约 buffer_chars 字的缓冲区。

    Args:
        paragraphs: 段落列表
        start_idx: 起始段落索引
        direction: 1=向后扩展, -1=向前扩展
        buffer_chars: 缓冲区目标字数

    Returns:
        扩展后的段落索引（包含）
    """
    accumulated = 0
    idx = start_idx
    while 0 <= idx < len(paragraphs) and accumulated < buffer_chars:
        accumulated += _count_chars(paragraphs[idx])
        idx += direction
    # 回退一步（idx 已经越过了）
    return idx - direction


def split_text(text: str, num_parts: int,
               split_ratios: Optional[List[float]] = None,
               buffer_chars: int = BUFFER_CHARS) -> Tuple[List[str], List[Tuple[int, int]]]:
    """第3步：将文本切成 num_parts 块，在段落边界切分，带缓冲区重叠。

    Args:
        text: 要切分的文本
        num_parts: 目标块数
        split_ratios: 分割比例列表（长度 num_parts-1）。
                      None 时按自身字数均分（用于原文）；
                      传入时按比例映射段落索引（用于译文）。
        buffer_chars: 缓冲区字数

    Returns:
        (chunks, index_ranges)
        chunks: 切分后的文本块列表
        index_ranges: 每块对应的段落索引范围列表 [(buf_start, buf_end), ...]
                      含缓冲区扩展后的实际范围，左闭右开
    """
    if num_parts <= 1 or not text:
        paragraphs = text.split('\n') if text else []
        return ([text] if text else []), [(0, len(paragraphs))]

    paragraphs = text.split('\n')
    num_paras = len(paragraphs)

    if num_paras <= num_parts:
        # 段落数不够分，直接返回整个文本
        return [text], [(0, num_paras)]

    # 计算分割点（段落索引）
    if split_ratios is None:
        # 原文模式：按自身字数均分
        split_ratios = compute_split_ratios(text, num_parts)

    # 比例 → 段落索引
    split_indices = []
    for ratio in split_ratios:
        idx = int(round(ratio * num_paras))
        idx = max(1, min(idx, num_paras - 1))
        split_indices.append(idx)

    # 去重并排序
    split_indices = sorted(set(split_indices))

    # 构建块边界：[0, split1, split2, ..., num_paras]
    boundaries = [0] + split_indices + [num_paras]

    chunks = []
    index_ranges = []
    for i in range(len(boundaries) - 1):
        chunk_start = boundaries[i]
        chunk_end = boundaries[i + 1]

        # 向前扩展缓冲区（不是第一块时）
        if i > 0:
            buf_start = _buffer_end(paragraphs, chunk_start - 1, -1, buffer_chars)
            buf_start = max(0, buf_start)
        else:
            buf_start = chunk_start

        # 向后扩展缓冲区（不是最后一块时）
        if i < len(boundaries) - 2:
            buf_end = _buffer_end(paragraphs, chunk_end, 1, buffer_chars)
            buf_end = min(num_paras, buf_end + 1)
        else:
            buf_end = chunk_end

        chunk_text = '\n'.join(paragraphs[buf_start:buf_end])
        chunks.append(chunk_text)
        index_ranges.append((buf_start, buf_end))

    return chunks, index_ranges


# ========================= 原文/译文对齐检测 =========================
# 原文与译文段落数相同时，两边共用同一套段落起止范围（含缓冲区）切块。
# 缓冲区若各按各自语言的字数算，中英文每行字数不同，块首块尾会差出几行，
# 模型会把"原文多出的几行"当成漏译。
ALIGN_WINDOW_LINES = 8        # 块首、块尾各取多少行做对齐验证
ALIGN_MAX_SHIFT = 8           # 验证时最多向前后试多少行的错位
ALIGN_MIN_SAMPLES = 3         # 窗口内有效比对行数不足则无法反证，按对齐处理
ALIGN_MIN_SIMILARITY = 0.3    # 错位位置的相似度至少达到该值才认为"错位更合理"
ALIGN_SHIFT_MARGIN = 0.15     # 且比不错位时高出该幅度
_ALIGN_TOKEN_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9\-\.']*")


def _line_tokens(line: str) -> set:
    return set(_ALIGN_TOKEN_RE.findall(line))


def _window_score(orig_paras: List[str], trans_paras: List[str],
                  start: int, length: int, shift: int) -> Tuple[float, int]:
    """原文 [start, start+length) 与译文错开 shift 行后，逐行 token 包含度的均值及有效行数。"""
    scores = []
    for i in range(start, start + length):
        j = i + shift
        if not (0 <= i < len(orig_paras) and 0 <= j < len(trans_paras)):
            continue
        a, b = _line_tokens(orig_paras[i]), _line_tokens(trans_paras[j])
        if len(a) >= 2 and len(b) >= 2:
            scores.append(len(a & b) / min(len(a), len(b)))
    return (sum(scores) / len(scores), len(scores)) if scores else (0.0, 0)


def _window_aligned(orig_paras: List[str], trans_paras: List[str], start: int, length: int) -> bool:
    """窗口内按同一下标对应是否合理。

    同位相似度不低于任何错位位置、或错位位置并没有明显更好，就视为对齐；
    样本不足时无法反证，按对齐处理。
    """
    base, samples = _window_score(orig_paras, trans_paras, start, length, 0)
    if samples < ALIGN_MIN_SAMPLES:
        return True
    best = max(_window_score(orig_paras, trans_paras, start, length, d)[0]
               for d in range(-ALIGN_MAX_SHIFT, ALIGN_MAX_SHIFT + 1) if d != 0)
    return not (best >= ALIGN_MIN_SIMILARITY and best - base >= ALIGN_SHIFT_MARGIN)


def _block_aligned(orig_paras: List[str], trans_paras: List[str], start: int, end: int) -> bool:
    """一个块的块首和块尾两端都对齐才算对齐。"""
    length = min(ALIGN_WINDOW_LINES, end - start)
    if length <= 0:
        return True
    return (_window_aligned(orig_paras, trans_paras, start, length)
            and _window_aligned(orig_paras, trans_paras, end - length, length))


def _split_pair_by_ratio(orig_text: str, trans_text: str, num_parts: int,
                         buffer_chars: int) -> List[Tuple[str, str, Tuple[int, int], Tuple[int, int]]]:
    """原文与译文各自切块：原文按字数均分，译文按原文的段落比例映射。段落数不同时使用。"""
    ratios = compute_split_ratios(orig_text, num_parts)
    orig_chunks, orig_ranges = split_text(orig_text, num_parts, split_ratios=None, buffer_chars=buffer_chars)
    trans_chunks, trans_ranges = split_text(trans_text, num_parts, split_ratios=ratios, buffer_chars=buffer_chars)

    # 对齐块数（理论上应该相等，防御性处理）
    min_len = min(len(orig_chunks), len(trans_chunks))
    pairs = list(zip(orig_chunks[:min_len], trans_chunks[:min_len],
                     orig_ranges[:min_len], trans_ranges[:min_len]))

    # 如果有剩余，追加到最后一块
    if len(orig_chunks) > min_len:
        extra_orig = '\n'.join(orig_chunks[min_len:])
        last_o, last_t, last_or, last_tr = pairs[-1]
        pairs[-1] = (last_o + '\n' + extra_orig, last_t, last_or, last_tr)
    if len(trans_chunks) > min_len:
        extra_trans = '\n'.join(trans_chunks[min_len:])
        last_o, last_t, last_or, last_tr = pairs[-1]
        pairs[-1] = (last_o, last_t + '\n' + extra_trans, last_or, last_tr)
    return pairs


def split_text_pair(orig_text: str, trans_text: str,
                    chunk_size: int = DEFAULT_CHUNK_SIZE,
                    buffer_chars: int = BUFFER_CHARS,
                    with_flags: bool = False):
    """第4步：将原文和译文按段落索引对齐切块，zip 配对。

    流程：
    1. 按原文字数算分块数
    2. 按原文段落累计字数算分割点和缓冲区
    3. 原文、译文段落数相同：译文直接沿用原文的段落范围（两边起止行完全一致）；
       段落数不同（真实的合并 / 拆分）：回退为各自按字数设缓冲区，译文按原文比例映射
    4. zip 配对

    Args:
        with_flags: True 时每项多返回一个布尔值 boundary_safe：
            True  = 该块两边的起止范围一致，块首块尾没有因切块造成的错位；
            False = 两边范围各自计算（段落数不同或块边缘验证发现错位），块首块尾可能多出几行，
                    "漏译 / 多译"类结论在该块不可信。

    Returns:
        [(orig_chunk, trans_chunk, orig_range, trans_range), ...]；with_flags=True 时每项末尾追加 boundary_safe
        orig_range/trans_range: (buf_start, buf_end) 段落索引，左闭右开
    """
    def _out(pairs, flags):
        if not with_flags:
            return pairs
        return [tuple(p) + (f,) for p, f in zip(pairs, flags)]

    if not orig_text or not trans_text:
        orig_paras = len(orig_text.split('\n')) if orig_text else 0
        trans_paras = len(trans_text.split('\n')) if trans_text else 0
        return _out([(orig_text or "", trans_text or "", (0, orig_paras), (0, trans_paras))], [True])

    # 算分块数
    num_parts = auto_num_parts(orig_text, chunk_size)

    orig_paras = orig_text.split('\n')
    trans_paras = trans_text.split('\n')

    # 只有一块：没有切块边界，不存在边界错位
    if num_parts <= 1 or not compute_split_ratios(orig_text, num_parts):
        return _out([(orig_text, trans_text, (0, len(orig_paras)), (0, len(trans_paras)))], [True])

    if len(orig_paras) != len(trans_paras):
        pairs = _split_pair_by_ratio(orig_text, trans_text, num_parts, buffer_chars)
        return _out(pairs, [False] * len(pairs))

    # 段落数相同：以原文的范围为准，译文直接沿用
    orig_chunks, orig_ranges = split_text(orig_text, num_parts, split_ratios=None, buffer_chars=buffer_chars)
    fallback = None   # 个别块验证出错位时，才计算按比例的切法
    pairs, flags = [], []
    for k, (orig_chunk, (start, end)) in enumerate(zip(orig_chunks, orig_ranges)):
        trans_chunk, trans_range, safe = '\n'.join(trans_paras[start:end]), (start, end), True
        if not _block_aligned(orig_paras, trans_paras, start, end):
            if fallback is None:
                fallback = _split_pair_by_ratio(orig_text, trans_text, num_parts, buffer_chars)
            if k < len(fallback):
                trans_chunk, trans_range = fallback[k][1], fallback[k][3]
            safe = False
        pairs.append((orig_chunk, trans_chunk, (start, end), trans_range))
        flags.append(safe)
    return _out(pairs, flags)


# =========================================================
# 中英双语对照单文件模式
# =========================================================

def _is_chinese_start(s: str) -> bool:
    """判断段落是否以中文字符开头（跳过空白）"""
    for c in s:
        if c.isspace():
            continue
        return '\u4e00' <= c <= '\u9fff'
    return False


def _is_table_line(s: str) -> bool:
    """判断是否为表格行（含制表符或多个管道符）"""
    if '\t' in s:
        return True
    if s.count('|') >= 2:
        return True
    return False


def group_bilingual_paragraphs(paragraphs: List[str]) -> List[str]:
    """将段落列表按中英对照关系分组。

    规则：
    - 遇到以中文开头的段落 → 开新组
    - 英文段落、表格行 → 归入当前组
    - 一个组 = 一个完整的中英对照单元 [中文段, 英文段, 可能的表格行...]

    Returns:
        每个元素是一个组的完整文本（组内段落用 \\n 连接）
    """
    groups = []
    current = []

    for para in paragraphs:
        # 表格行无条件归入当前组
        if _is_table_line(para):
            current.append(para)
            continue

        if _is_chinese_start(para):
            # 遇到中文段：如果当前组非空，保存当前组，开新组
            if current:
                groups.append('\n'.join(current))
            current = [para]
        else:
            # 英文段：归入当前组
            current.append(para)

    if current:
        groups.append('\n'.join(current))

    return groups


def split_bilingual_text(text: str, max_chars: int = BILINGUAL_CHUNK_SIZE,
                         overlap_pairs: int = 2) -> List[str]:
    """将中英双语对照文本按段落对分块。

    分块流程：
    1. 按 \\n 拆段落，过滤空行
    2. 用 _is_chinese_start 判断首字符是否中文，识别中文段
    3. 用 _is_table_line 识别表格行（含 \\t 或多个 |）
    4. 分组：遇到中文段就开新组，英文段和表格行归入当前组，一组 = 一对中英文
    5. 按组累积字符数，到 max_chars 时在组边界切，重叠 overlap_pairs 组

    Args:
        text: 双语对照全文
        max_chars: 每块最大字符数
        overlap_pairs: 块之间重叠的段落对数

    Returns:
        [chunk_1, chunk_2, ...]
    """
    if not text or len(text) <= max_chars:
        return [text] if text else []

    # 第1步：按换行拆段落，过滤空行
    paragraphs = [line.strip() for line in text.split('\n') if line.strip()]

    if not paragraphs:
        return [text]

    # 第2-4步：按中英对照关系分组
    groups = group_bilingual_paragraphs(paragraphs)

    if not groups:
        return [text]

    # 第5步：按组累积字符数，在组边界切分
    chunks = []
    current_parts = []
    current_size = 0

    for group_text in groups:
        group_size = len(group_text)

        # 单个组就超限 → 单独成块（不拆开中英对）
        if group_size > max_chars:
            if current_parts:
                chunks.append('\n\n'.join(current_parts))
                current_parts = []
                current_size = 0
            chunks.append(group_text)
            continue

        # 加入后超限 → 先保存当前块
        if current_size + group_size + 2 > max_chars and current_parts:
            chunks.append('\n\n'.join(current_parts))

            # 重叠：回退 overlap_pairs 个组到下一块
            if overlap_pairs > 0 and len(current_parts) > overlap_pairs:
                current_parts = current_parts[-overlap_pairs:]
                current_size = sum(len(p) for p in current_parts) + 2 * (len(current_parts) - 1)
            else:
                current_parts = []
                current_size = 0

        current_parts.append(group_text)
        current_size += group_size + (2 if current_size > 0 else 0)

    if current_parts:
        chunks.append('\n\n'.join(current_parts))

    return chunks


# =========================================================
# Overlap 提取工具
# =========================================================

def get_overlap_text(prev_chunk: Tuple[str, str, Tuple[int, int], Tuple[int, int]],
                     curr_chunk: Tuple[str, str, Tuple[int, int], Tuple[int, int]]
                     ) -> Tuple[str, str]:
    """从相邻两个 chunk 中提取实际重叠的段落文本。

    通过比较段落索引范围的交集来确定重叠区域，
    比逐行字符串匹配更准确（不受 LLM 改写影响）。

    Args:
        prev_chunk: 上一块 (src_text, tgt_text, src_range, tgt_range)
        curr_chunk: 当前块 (src_text, tgt_text, src_range, tgt_range)

    Returns:
        (src_overlap_text, tgt_overlap_text)
        若无重叠则返回 ("", "")
    """
    _, _, prev_src_range, prev_tgt_range = prev_chunk
    _, _, curr_src_range, curr_tgt_range = curr_chunk

    def _extract_overlap(text: str, buf_start: int,
                         prev_range: Tuple[int, int], curr_range: Tuple[int, int]) -> str:
        overlap_start = max(prev_range[0], curr_range[0])
        overlap_end   = min(prev_range[1], curr_range[1])
        if overlap_start >= overlap_end:
            return ""
        paras = text.split('\n')
        # 绝对索引转为相对于当前块 buf_start 的局部索引
        local_start = overlap_start - buf_start
        local_end   = overlap_end   - buf_start
        local_start = max(0, local_start)
        local_end   = min(len(paras), local_end)
        if local_start >= local_end:
            return ""
        return '\n'.join(paras[local_start:local_end])

    prev_src_text, prev_tgt_text, _, _ = prev_chunk
    curr_src_text, curr_tgt_text, _, _ = curr_chunk

    # 用当前块的文本 + 当前块的 buf_start 做偏移修正
    src_overlap = _extract_overlap(curr_src_text, curr_src_range[0], prev_src_range, curr_src_range)
    tgt_overlap = _extract_overlap(curr_tgt_text, curr_tgt_range[0], prev_tgt_range, curr_tgt_range)

    return src_overlap, tgt_overlap


if __name__ == "__main__":
    src_path = r"C:\Users\H\Desktop\数检_程序-AI\测试文件\原文-含不可编辑_01 (2026-007)2025年年度报告.docx"
    tgt_path = r"C:\Users\H\Desktop\数检_程序-AI\测试文件\译文-含不可编辑_01 (2026-007)2025年年度报告(1).docx"
    src_text = extract_body_text(src_path)
    tgt_text = extract_body_text(tgt_path)
    src_paras_total = len(src_text.split('\n'))
    tgt_paras_total = len(tgt_text.split('\n'))
    print(f"📊 统计 -> 原文总字数: {_count_chars(src_text):,} 字 / {src_paras_total:,} 段(含空行) | 译文总词数: {_count_chars(tgt_text):,} 词 / {tgt_paras_total:,} 段(含空行)")
    chunks = split_text_pair(src_text, tgt_text)
    # 遍历 chunks 列表
    for i, chunk in enumerate(chunks, 1):
        src_part, tgt_part, src_range, tgt_range = chunk
        src_len = _count_chars(src_part)
        tgt_len = _count_chars(tgt_part)

        # 1. 打印块标题
        print(f"{'=' * 20} 第 {i:02d} 块 (Chunk {i}) {'=' * 20}")
        print("当前原文块:",src_part)
        print("当前译文块:",tgt_part)

        # 2. 打印重叠区间（从第 2 块开始，用索引范围精确提取重叠段落）
        if i > 1:
            src_overlap, tgt_overlap = get_overlap_text(chunks[i - 2], chunks[i - 1])

            if src_overlap or tgt_overlap:
                print(f"🔗 【承接自上一块的重叠内容】:")
                if src_overlap:
                    clean_src = src_overlap.replace('\n', ' ↵ ')
                    print(f"  原文({_count_chars(src_overlap)}字): {clean_src[:120]}{'...' if len(clean_src) > 120 else ''}")
                if tgt_overlap:
                    clean_tgt = tgt_overlap.replace('\n', ' ↵ ')
                    print(f"  译文({_count_chars(tgt_overlap)}词): {clean_tgt[:120]}{'...' if len(clean_tgt) > 120 else ''}")
                print("-" * 50)
            else:
                print("⚠️ [警告]: 未检测到重叠，可能存在断层！")

        # 3. 打印当前块的统计信息
        src_paras = len([p for p in src_part.split('\n') if p.strip()])
        tgt_paras = len([p for p in tgt_part.split('\n') if p.strip()])
        print(f"📊 统计 -> 原文: {src_len:,} 字 / 段落[{src_range[0]}~{src_range[1]-1}]({src_paras}段) | 译文: {tgt_len:,} 词 / 段落[{tgt_range[0]}~{tgt_range[1]-1}]({tgt_paras}段)")

        # 4. 打印正文内容（可以根据需要限制打印长度）
        # print(f"【原文全文】:\n{src_part}")
        # print(f"【译文全文】:\n{tgt_part}")

        # 5. 异常提醒
        if src_len > 0 and (tgt_len / src_len > 2 or tgt_len / src_len < 0.3):
            print("🚨 注意：该块原译文长度比例异常（差异超过2倍），请检查对齐。")

        # 6. 最后一块：打印末尾最后5段确认是否到底
        if i == len(chunks):
            src_lines = [p for p in src_part.split('\n') if p.strip()]
            tgt_lines = [p for p in tgt_part.split('\n') if p.strip()]
            print("📌 原文最后7段:")
            print('\n'.join(src_lines[-7:]))
            print("📌 译文最后7段:")
            print('\n'.join(tgt_lines[-7:]))

        print("\n" + "—" * 50 + "\n")
