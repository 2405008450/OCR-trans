"""
旧版流程适配（Mode B · DOCX · 无程序对齐）

对应 old_check/old_number/main.py 的旧逻辑：
  1. 整篇提取原文/译文（正文/页眉/页脚三通道，不做逐段配对）
  2. 按字数分块（text_splitter.split_text_pair，带缓冲区重叠）
  3. 每块直接送 AI 对比（无规则预检），AI 独立判断整块内的所有数值问题
  4. 合并去重为扁平错误列表（不含 para_index/行号，仅靠锚点+上下文定位）
  5. 写回时仅用锚点/上下文匹配（降级但更贴合旧流程）

与当前 Mode B（_build_pairs_from_docx 等）的区别：不做原文/译文逐段对齐，
避免"结构不符"类错误在长文档、格式差异较大的原文/译文之间频繁出现。
"""
import os
import time
import json
import re
from pathlib import Path
from typing import Callable, List, Dict, Optional, Tuple

from dotenv import load_dotenv
from openai import OpenAI

from ai_errors import AICheckIncompleteError
from full_content import scan_docx
from header_extractor import extract_headers
from footer_extractor import extract_footers
from text_splitter import split_text_pair, split_bilingual_text, _count_chars
from omission_guard import apply_omission_guard
from excel.clean_json import parse_json_content
from clean_replace_duplicates import clean_suggestion

load_dotenv()
client = OpenAI(api_key=os.getenv("OPENAI_API_KEY"), base_url=os.getenv("BASE_URL"))

_MODEL = "google/gemini-4-carbon"

# 正文相关 source（与 main.py 的 _BODY_SOURCES 保持一致，排除 header/footer 避免重复）
_BODY_SOURCES = {"body", "table", "toc", "footnote", "endnote", "chart", "textbox"}


# =============================================================
# 整篇文本提取（三通道：正文/页眉/页脚）
# =============================================================

def _is_docx(path: str) -> bool:
    return Path(path).suffix.lower() == ".docx"


def _extract_body_only(path: str) -> str:
    """
    提取正文相关内容（不含页眉页脚），按阅读顺序拼接为整篇文本。
    DOCX 走 scan_docx（保留原有来源过滤）；XLSX / PPTX / PDF 走 extract_any.extract。
    """
    if _is_docx(path):
        segs = scan_docx(path)
        lines = [s.text for s in segs if s.source in _BODY_SOURCES and s.text and s.text.strip()]
    else:
        from extract_any import extract
        lines = [s.text for s in extract(path) if s.text and s.text.strip()]
    return "\n".join(lines)


def extract_channels(path: str) -> Tuple[str, str, str]:
    """返回 (正文, 页眉, 页脚) 三个整篇文本。非 DOCX 格式没有页眉页脚通道，返回空串。"""
    body = _extract_body_only(path)
    if not _is_docx(path):
        return body, "", ""
    headers = extract_headers(path)
    footers = extract_footers(path)
    return body, "\n".join(headers), "\n".join(footers)


# =============================================================
# LLM 对比（整块直接送检，无规则预检）
# =============================================================

_PROMPT_TEMPLATE = """# 角色
你是一名资深的文件翻译审校专家，精通中英文或者其他语种文件中的数值、金额、日期、编号层级的一致性核查。

# 任务
1. 严格对比【原文】与【译文】，识别并提取所有数值、单位、编号、日期翻译后译文与原文不一致的错误。
2. 对照原文检查译文出现错译、漏译、多译的情况，以【原文】为唯一准则。
3. 若译文符合规则且无错译，严禁将其放入 JSON 列表中输出。

# 审查规则（执行优先级最高）：
1. 原文主权原则：修改建议必须以【原文】为唯一准则，禁止引入原文中不存在的信息。
2. 提取纯粹性：严禁拼接、计算或修改数字。仅当译文数值与原文在含义、精确度或逻辑上不符时才提取为错误。
3. 检查数值一致性：严禁四舍五入数值；中文数量单位换算需先展开为纯数字再比对（万=10^4，亿=10^8）。
4.漏译检测原则（原文有数值、译文完全缺失）：
   若【原文】某段落/某表格行/某标签后带有数值（金额、百分比、每股收益、日期等），
   而【译文】对应位置的同一行/同一标签后**完全没有**任何数值，
   属于"漏译"，必须逐项提取，字段构造规则：
   - 错误类型：填 "漏译"
   - is_source_consistent：填 false（译文问题）
   - 原文数值：填原文中漏掉的数值原文（如 "9,023,967,933.54"）
   - 译文数值：填译文对应行标签原文（如 "Operating revenue (RMB)"）
   - 替换锚点：填译文中**唯一**标识该行的片段（优先整行标签；标签重复时
     加上下文行或前后标点，如 "Operating revenue (RMB)\nNet profit"）
   - 译文修改建议值：锚点 + 换行 + 漏译数值 + 换行 + 后续漏译数值，
     逐字替换锚点后即为完整内容。
     例：锚点 "Operating revenue (RMB)"
         建议值 "Operating revenue (RMB)\n9,023,967,933.54\n-9.19%\n..."
   - 修改理由：列出原文该行有哪些数值、译文缺失哪些
5. 检查编号连续性：层级编号是否跳号、重号。
6. 排除非数值文本：禁止修改嵌入在单词内部的类似数字字符，除非是明确编号。
7. **日期格式与语序规范原则：** 
   - 严格检查译文中的日期表达是否符合目标语言的语法习惯与标点规范（例如：英文January 2025 – July 2026翻译成中文通常使用“2025年1月至2026年7月”或“2025年1月-2026年7月”，避免出现生硬直译、中英混杂的连接符如“ - ”、多余的句号或颠倒的年月语序，如英文July 2026翻译成7月。 2026这种不规范写法）。
   - 若日期数值本身正确，但因**格式、连接符、标点或语序**不符合目标语言习惯而导致表达翻译错误，亦须作为“日期格式错误”进行拦截并修正。
8. 最小拆分原则：一句话内多个数值错误须拆分为多个 JSON 对象，"译文数值"/"替换锚点"精确到具体错误片段。
9. 分块窗口说明：【原文】和【译文】只是整篇文档中截取的局部片段，首尾几行可能因切分而不完整、两侧不一定恰好对应。
   - 仅因片段开头或结尾的内容在另一侧看不到，不得判为漏译或多译；译文片段内已经出现的内容不算漏译。
   - 判定"漏译"前，先在整个【译文】片段里查找该内容是否已经出现（可能位置不同或措辞略有差异）。
   - 漏译的"原文数值"必须是【原文】中逐字存在的连续片段，严禁编造原文中没有的编号、表名、化合物名。
   - 原文中重复出现的固定段落（如多处相同的定义句），"替换锚点"必须带上能区分位置的前后文；无法唯一定位时不要输出。

# 工作流程（必须严格按顺序执行，严禁跳过对齐直接报错）：
- Step 1（边界隔离与局部对齐）：【原文】和【译文】均带有切块缓冲区，首尾可能存在未对齐或截断片段。先在当前分块内寻找对应段落、表格行、编号或数字/专有名词锚点，建立【原文】与【译文】的局部对应关系；对明显处于分块首尾、在另一侧找不到对应锚点的缓冲区边缘内容，先标记为“待确认边界”，不直接判定为漏译或多译。
- Step 2（提取数值与结构信息）：仅针对已对齐的对应单元（或同一分块内已确认存在的对应内容），提取数值、单位、日期、编号层级。
- Step 3（全文/块内去重核查）：在判定“漏译”前，先在整个【译文】片段中检索该数值或对应语义是否已出现（可能位于相邻行、不同位置或措辞略有差异）；若已存在，不得判为漏译。
- Step 4（逐项比对与最小拆分）：仅当已对齐内容存在数值不一致、单位换算/精度错误、编号跳号/重号、不规范日期格式或确属漏译/多译时，按最小拆分原则输出 JSON；无法唯一定位替换锚点或缺乏依据的疑似问题，宁缺毋滥，不输出。

# 判定标准示例 (Few-shot)：
1. 允许的转换
- 原文：第十四条 | 译文：Article 14 -> [一致，无需修改]
- 原文：RMB108.60 billion | 译文：RMB108.6 billion -> [一致，无需修改]
- 原文：三 | 译文：3 -> [一致，无需修改]            
2. 严禁的幻觉修改 (错误示范)
- 原文：2025 ESG报告 | 译文：2025 ESG Report -> 警告：严禁将其改为 2024 ESG Report。
- 原文：Trustworthy | 译文：Trustworthy -> 警告：严禁识别为数值错误并改为 Trus2rthy。           
3. 必须拦截的错误 (JSON 输出)
- 原文：2025 | 译文：2024 -> [数值错误：年份不符]
- 原文：一、 | 译文： 1. I. -> [数值重复：存在多余数值]
- 原文：1234.16亿 | 译文：123.42 billion -> [数值错误：精度丢失,严禁四舍五入，应为123.416 billion]
- 原文：4亿 | 译文：40 million -> [数值错误：数据转换错误，应为400 million]
- 原文：第一节..., 第二节..., 第三节... | 译文：Article 1..., Article 2..., Article 4... -> [层级错误：跳号](注意：多个错误要拆分,译文Article 4改为Article 3译文上下文根据所在位置单独提取)

# 输出要求
仅输出 JSON 数组，不得包含说明文字。若无错误，输出 []。格式：
[
  {{
    "错误编号": "1",
    "原文上下文": "包含该数值的原文完整句",
    "译文上下文": "包含该数值的译文完整句",
    "原文数值": "原文提取的原文片段",
    "译文数值": "译文中提取的译文错误片段",
    "替换锚点": "译文中需要被替换的精确且唯一字符片段；若错误值出现多次，必须加入足够的前后词或标点使其唯一，例如使用'and 5%, respectively'，禁止只写'5%'",
    "译文修改建议值": "修正后的译文片段，必须能逐字替换'替换锚点'；若锚点包含前后词，建议值必须保留相同前后词，例如'and 5%, respectively'改为'and 53%, respectively'",
    "is_source_consistent": "true或false — 译文是否忠实还原了原文数值，或者日期数值本身正确，但因**格式、连接符、标点或语序**不符合目标语言习惯如7月。 2026这种不规范写法而导致表达翻译错误（true=原文本身可能有问题，不需要改译文；false=翻译错误，需要改译文）",
    "错误类型": "数值错误",
    "修改理由": "简述违反的具体规则",
    "违反的规则": "规则条款"
  }}
]

# 输入数据
- 原文：{orig}
- 译文：{trans}
"""


_MAX_ATTEMPTS = 3


class _InvalidAIReply(Exception):
    """模型有响应，但内容不能作为有效检查结果（空 / 被截断 / 无法解析）。"""


def _extract_response_meta(resp, requested_max_tokens: Optional[int] = None) -> Dict[str, Optional[object]]:
    """提取便于排查截断问题的底层响应元数据。"""
    usage = getattr(resp, "usage", None)
    completion_tokens = getattr(usage, "completion_tokens", None)
    if completion_tokens is None and isinstance(usage, dict):
        completion_tokens = usage.get("completion_tokens")

    finish_reason = None
    if getattr(resp, "choices", None):
        finish_reason = getattr(resp.choices[0], "finish_reason", None)

    return {
        "finish_reason": finish_reason,
        "completion_tokens": completion_tokens,
        "max_tokens": requested_max_tokens,
    }


def _format_response_meta(meta: Optional[Dict[str, Optional[object]]]) -> str:
    meta = meta or {}
    return (
        f"finish_reason={meta.get('finish_reason')!r}, "
        f"completion_tokens={meta.get('completion_tokens')!r}, "
        f"max_tokens={meta.get('max_tokens')!r}"
    )


def _chat(system_prompt: str, prompt: str) -> Tuple[str, str, Dict[str, Optional[object]]]:
    """调用 LLM，返回 (content, finish_reason, response_meta)。无 choices 视为无效响应。"""
    requested_max_tokens = None
    resp = client.chat.completions.create(
        model=_MODEL,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": prompt},
        ],
        temperature=0,
    )
    if not getattr(resp, "choices", None):
        raise _InvalidAIReply("返回为空（无 choices）")
    choice = resp.choices[0]
    response_meta = _extract_response_meta(resp, requested_max_tokens=requested_max_tokens)
    return choice.message.content or "", getattr(choice, "finish_reason", None) or "", response_meta


def _parse_ai_reply(raw: str, finish_reason: str) -> List[Dict]:
    """
    校验并解析模型回复，返回错误列表。

    只有"成功调用 + 非空 + 未截断 + 解析为 JSON 数组"才算有效回复：
      有效且为 []  → 模型明确表示无错误
    其余情况一律抛 _InvalidAIReply，绝不返回 [] 冒充"无错误"。
    """
    if not raw or not raw.strip():
        raise _InvalidAIReply("返回为空")
    if finish_reason == "length":
        raise _InvalidAIReply("返回被截断")

    text = re.sub(r"```(?:json)?", "", raw).strip()
    candidates = [text]
    bracketed = re.search(r"\[.*\]", text, re.S)
    if bracketed:
        candidates.append(bracketed.group())
    data = None
    for candidate in candidates:
        try:
            data = json.loads(candidate)
            break
        except json.JSONDecodeError:
            continue
    if isinstance(data, list):
        return [item for item in data if isinstance(item, dict)]

    # 兜底：逐个 {} 对象提取（格式略有偏差的回复）；一个对象都提不出来则判无效
    try:
        parsed = parse_json_content(raw)
    except Exception:
        parsed = []
    if parsed:
        return parsed
    raise _InvalidAIReply("返回无法解析为 JSON 数组")


def _request_errors(call, where: str) -> List[Dict]:
    """
    带重试地请求一块文本的检查结果。
    call() 返回 (content, finish_reason, response_meta)。重试耗尽仍无有效回复则抛 AICheckIncompleteError。
    """
    reason = "未知原因"
    last_meta: Optional[Dict[str, Optional[object]]] = None
    for attempt in range(_MAX_ATTEMPTS):
        try:
            raw, finish_reason, response_meta = call()
            last_meta = response_meta
            parsed = _parse_ai_reply(raw, finish_reason)
            if not parsed:
                print("      ✓ 模型已正常返回：未发现问题")
            return parsed
        except _InvalidAIReply as e:
            reason = str(e)
            detail = f"{reason}（{_format_response_meta(last_meta)}）"
        except Exception as e:
            reason = "API调用失败"
            detail = f"调用失败: {e}（{_format_response_meta(last_meta)}）"
        if attempt < _MAX_ATTEMPTS - 1:
            wait = (attempt + 1) * 10
            print(f"  ⚠️ {detail}，{wait}秒后重试...")
            time.sleep(wait)
        else:
            print(f"  ❌ {where} {detail}（已尝试 {_MAX_ATTEMPTS} 次）")
    raise AICheckIncompleteError(
        f"AI 检查未完成，结果不可信，请重新检查。{where}：{reason}"
        f"（{_format_response_meta(last_meta)}；已重试 {_MAX_ATTEMPTS - 1} 次）。"
    )


def _filter_errors(parsed: List[Dict]) -> List[Dict]:
    """去掉无需修改的条目，并裁剪建议值与锚点的重复部分。"""
    filtered = []
    for item in parsed:
        tran_val = (item.get("译文数值") or "").strip()
        tran_sug = (item.get("译文修改建议值") or "").strip()
        context_str = (item.get("译文上下文") or "").strip()
        anchor_str = (item.get("替换锚点") or tran_val).strip()
        fixed = _fix_suggestion_overlap(context_str, anchor_str, tran_sug)
        if fixed != tran_sug:
            item["译文修改建议值"] = fixed
            tran_sug = fixed
        if not tran_sug or tran_sug == tran_val:
            continue
        filtered.append(item)
    return filtered


def _compare_texts(original_text: str, translated_text: str) -> Tuple[str, str, Dict[str, Optional[object]]]:
    """调用 LLM 对比一段原文/译文，返回 (原始响应, finish_reason, response_meta)。"""
    prompt = _PROMPT_TEMPLATE.format(orig=original_text, trans=translated_text)
    return _chat("你是中译英译文合规审校员，只输出JSON数组，不做多余解释。", prompt)


def _fix_suggestion_overlap(context: str, anchor: str, suggestion: str) -> str:
    """复用 clean_replace_duplicates.clean_suggestion 做去重裁剪。"""
    return clean_suggestion(context, anchor, suggestion)


def _compare_with_split(orig_txt: str, trans_txt: str, name: str) -> List[Dict]:
    """对一组原文/译文做分块对比，合并去重后返回扁平错误列表。"""
    if not orig_txt or not trans_txt:
        print(f"  ⚠️ {name}原文或译文为空，跳过")
        return []

    pairs = split_text_pair(orig_txt, trans_txt, with_flags=True)
    num_parts = len(pairs)
    trans_lines = trans_txt.split("\n")
    guard_dropped: List[Dict] = []

    def _process_one(orig_chunk: str, trans_chunk: str, where: str,
                     trans_range: Tuple[int, int], boundary_safe: bool) -> List[Dict]:
        parsed = _request_errors(lambda: _compare_texts(orig_chunk, trans_chunk), where)
        kept, dropped = apply_omission_guard(
            _filter_errors(parsed), orig_chunk, trans_chunk,
            trans_lines, trans_range, boundary_safe,
        )
        guard_dropped.extend(dropped)
        return kept

    if num_parts <= 1:
        print(f"  📄 {name}文本较短（{_count_chars(orig_txt)} 字），直接对比")
        return _process_one(orig_txt, trans_txt, f"{name}", (0, len(trans_lines)), True)

    print(f"  📄 {name}文本较长（原文 {_count_chars(orig_txt)} 字），分割为 {num_parts} 块进行对比")

    all_errors: List[Dict] = []
    seen_keys = set()

    for i, (orig_chunk, trans_chunk, _orig_range, trans_range, boundary_safe) in enumerate(pairs, 1):
        print(f"    --- {name} 第 {i}/{num_parts} 块 ---")
        if not boundary_safe:
            print(f"      ⚠️ 本块两侧边缘未对齐，漏译/多译结论只进报告，不自动写回")
        if not orig_chunk.strip() or not trans_chunk.strip():
            print(f"      ⚠️ 块内容为空，跳过")
            continue
        items = _process_one(orig_chunk, trans_chunk, f"{name}第 {i}/{num_parts} 块",
                             trans_range, boundary_safe)
        chunk_count = 0
        for item in items:
            dedup_key = (
                (item.get("译文数值") or "").strip(),
                (item.get("译文上下文") or "").strip()[:50],
            )
            if dedup_key in seen_keys:
                continue
            seen_keys.add(dedup_key)
            all_errors.append(item)
            chunk_count += 1
        print(f"      ✓ 本块发现 {chunk_count} 个问题，累计 {len(all_errors)} 个")

    for idx, item in enumerate(all_errors, 1):
        item["错误编号"] = str(idx)

    if guard_dropped:
        print(f"  🛡️ 校验丢弃 {len(guard_dropped)} 条疑似误报（补回内容在译文中已存在）")
    report_only = sum(1 for e in all_errors if e.get("_report_only"))
    if report_only:
        print(f"  🛡️ 其中 {report_only} 条仅报告不写回")
    print(f"  📊 {name}合并完成: 共 {len(all_errors)} 个不重复问题")
    return all_errors


# =============================================================
# LLM 对比（单文件双语对照：一段文本内中英交替，无独立原文/译文入参）
# =============================================================

_BILINGUAL_PROMPT_TEMPLATE = """# 文件类型：双语对照或者多语种对照文件

# 角色
你是一名资深的文件翻译审校专家，精通输入文档中英文或者其他语种文件中的数值、金额、日期、编号层级的一致性核查。

# 任务
1. 严格对比输入文档中的原文与译文，识别并提取所有数值、单位、编号、日期翻译后译文与原文不一致的错误。
2. 对照原文检查译文出现错译、漏译、多译的情况，以【原文】为唯一准则。
3. 若译文符合规则且无错译，严禁将其放入 JSON 列表中输出。

# 审查规则（执行优先级最高）：
1. 原文主权原则：修改建议必须以【原文】为唯一准则，禁止引入原文中不存在的信息。
2. 提取纯粹性：严禁拼接、计算或修改数字。仅当译文数值与原文在含义、精确度或逻辑上不符时才提取为错误。
3. 检查数值一致性：严禁四舍五入数值；中文数量单位换算需先展开为纯数字再比对（万=10^4，亿=10^8）。
4. 检查编号连续性：层级编号是否跳号、重号或译文连续编号混用不同符号。
5. 排除非数值文本：禁止修改嵌入在单词内部的类似数字字符，除非是明确编号。
6. **日期格式与语序规范原则：** 
   - 严格检查译文中的日期表达是否符合目标语言的语法习惯与标点规范（例如：中文通常使用“2025年1月至2026年7月”或“2025年1月-2026年7月”，避免出现生硬直译、中英混杂的连接符如“ - ”、多余的句号或颠倒的年月语序，如7月。 2026这种不规范写法）。
   - 若日期数值本身正确，但因**格式、连接符、标点或语序**不符合目标语言习惯而导致表达错误，亦须作为“日期格式错误”进行拦截并修正。
7. 最小拆分原则：一句话内多个数值错误须拆分为多个 JSON 对象，"译文数值"/"替换锚点"精确到具体错误片段。

# 工作流程:
- Step 1: 扫描原文句子，提取所有数值/日期/编号/单位。
- Step 2: 扫描对应译文句子，提取对应的数值信息。
- Step 3: 对齐后按照审查规则逐一比对检查。若发现任何翻译后译文与原文中的数值的不一致，按照最小拆分原则标记为错误。

# 判定标准示例 (Few-shot)：
1. 允许的转换
- 原文：第十四条 | 译文：Article 14 -> [一致，无需修改]
- 原文：RMB108.60 billion | 译文：RMB108.6 billion -> [一致，无需修改]
- 原文：三 | 译文：3 -> [一致，无需修改]            
2. 严禁的幻觉修改 (错误示范)
- 原文：2025 ESG报告 | 译文：2025 ESG Report -> 警告：严禁将其改为 2024 ESG Report。
- 原文：Trustworthy | 译文：Trustworthy -> 警告：严禁识别为数值错误并改为 Trus2rthy。           
3. 必须拦截的错误 (JSON 输出)
- 原文：2025 | 译文：2024 -> [数值错误：年份不符]
- 原文：一、 | 译文： 1. I. -> [数值重复：多余数值]
- 原文：1234.16亿 | 译文：123.42 billion -> [数值错误：精度丢失,严禁四舍五入，应为123.416 billion]
- 原文：4亿 | 译文：40 million -> [数值错误：数据转换错误，应为400 million]
- 原文：第一节..., 第二节..., 第三节... | 译文：Article 1..., Article 2..., Article 4... -> [层级错误：跳号](注意：多个错误要拆分,译文Article 4改为Article 3译文上下文根据所在位置单独提取)


# 输出要求
仅输出 JSON 数组，不得包含说明文字。若无错误，输出 []。格式：
[
  {{
    "错误编号": "1",
    "原文上下文": "包含该数值的原文完整句",
    "译文上下文": "包含该数值的译文完整句",
    "原文数值": "原文提取的原文片段",
    "译文数值": "译文中提取的译文错误片段",
    "替换锚点": "译文中需要被替换的精确且唯一字符片段；若错误值出现多次，必须加入足够的前后词或标点使其唯一，例如使用'and 5%, respectively'，禁止只写'5%'",
    "译文修改建议值": "修正后的译文片段，必须能逐字替换'替换锚点'；若锚点包含前后词，建议值必须保留相同前后词，例如'and 5%, respectively'改为'and 53%, respectively'",
    "is_source_consistent": "true或false — 译文是否忠实还原了原文数值（true=原文本身可能有问题，不需要改译文；false=翻译错误，需要改译文）",
    "错误类型": "数值错误",
    "修改理由": "简述违反的具体规则",
    "违反的规则": "规则条款"
  }}
]

# 输入数据
- 输入文档：{doc}
"""


def _compare_bilingual_text(text: str) -> Tuple[str, str, Dict[str, Optional[object]]]:
    """调用 LLM 对比单份双语对照文本，返回 (原始响应, finish_reason, response_meta)。"""
    prompt = _BILINGUAL_PROMPT_TEMPLATE.format(doc=text)
    return _chat("你是中译英以及其他语种译文合规审校员，只输出JSON数组，不做多余解释。", prompt)


def _compare_bilingual_with_split(text: str, name: str) -> List[Dict]:
    """对单文件双语对照文本按段落对分组分块，逐块直送 AI，合并去重。"""
    if not text or not text.strip():
        print(f"  ⚠️ {name}内容为空，跳过")
        return []

    chunks = split_bilingual_text(text)
    if not chunks:
        chunks = [text]
    num_parts = len(chunks)

    def _process_one(chunk: str, where: str) -> List[Dict]:
        parsed = _request_errors(lambda: _compare_bilingual_text(chunk), where)
        return _filter_errors(parsed)

    if num_parts <= 1:
        print(f"  📄 {name}文本较短（{_count_chars(text)} 字），直接对比")
        return _process_one(chunks[0] if chunks else text, f"{name}")

    print(f"  📄 {name}文本较长（{_count_chars(text)} 字），分割为 {num_parts} 块进行对比")

    all_errors: List[Dict] = []
    seen_keys = set()

    for i, chunk in enumerate(chunks, 1):
        print(f"    --- {name} 第 {i}/{num_parts} 块 ---")
        if not chunk.strip():
            print(f"      ⚠️ 块内容为空，跳过")
            continue
        items = _process_one(chunk, f"{name}第 {i}/{num_parts} 块")
        chunk_count = 0
        for item in items:
            dedup_key = (
                (item.get("译文数值") or "").strip(),
                (item.get("译文上下文") or "").strip()[:50],
            )
            if dedup_key in seen_keys:
                continue
            seen_keys.add(dedup_key)
            all_errors.append(item)
            chunk_count += 1
        print(f"      ✓ 本块发现 {chunk_count} 个问题，累计 {len(all_errors)} 个")

    for idx, item in enumerate(all_errors, 1):
        item["错误编号"] = str(idx)

    print(f"  📊 {name}合并完成: 共 {len(all_errors)} 个不重复问题")
    return all_errors


# =============================================================
# 主流程：提取 + AI 对比 → 扁平错误列表（按区域分组）
# =============================================================

def run_legacy_comparison(src_docx_path: str, tgt_docx_path: str = None,
                          bilingual_mode: bool = False) -> Dict[str, List[Dict]]:
    """
    旧版流程：整篇提取 → 分块直送 AI → 合并去重。

    两种模式：
      双文件模式（bilingual_mode=False，默认）：
        src_docx_path/tgt_docx_path 为两个独立文件，
        按 split_text_pair 的比例对齐切块，双段式 prompt（原文/译文分开传入）。
      单文件双语对照模式（bilingual_mode=True）：
        只需 src_docx_path 一个文件（一篇文档内中英段落交替排列），
        按 split_bilingual_text 的中英分组切块，单段式 prompt（整块文本一起传入）。

    返回 {"body": [...], "header": [...], "footer": [...]}，
    每个 error dict 额外带上 "_region" 字段（body/header/footer），供写回定位。
    """
    if bilingual_mode:
        print("📖 提取双语对照文档...")
        body, header, footer = extract_channels(src_docx_path)

        channels = [
            ("body", "正文", body),
            ("header", "页眉", header),
            ("footer", "页脚", footer),
        ]

        result: Dict[str, List[Dict]] = {}
        for region, label, text in channels:
            print(f"\n{'='*60}\n📄 {label}检查（旧版·单文件双语对照模式）\n{'='*60}")
            errors = _compare_bilingual_with_split(text, label)
            for e in errors:
                e["_region"] = region
            result[region] = errors
        return result

    if not tgt_docx_path:
        raise ValueError("双文件模式（bilingual_mode=False）必须提供 tgt_docx_path")

    print("📖 提取原文...")
    src_body, src_header, src_footer = extract_channels(src_docx_path)
    print("📖 提取译文...")
    tgt_body, tgt_header, tgt_footer = extract_channels(tgt_docx_path)

    channels = [
        ("body", "正文", src_body, tgt_body),
        ("header", "页眉", src_header, tgt_header),
        ("footer", "页脚", src_footer, tgt_footer),
    ]

    result: Dict[str, List[Dict]] = {}
    for region, label, orig_txt, tran_txt in channels:
        print(f"\n{'='*60}\n📄 {label}检查（旧版·双文件模式）\n{'='*60}")
        errors = _compare_with_split(orig_txt, tran_txt, label)
        for e in errors:
            e["_region"] = region
        result[region] = errors

    return result


# =============================================================
# 写回：仅用锚点/上下文匹配（降级但贴合旧流程，不依赖 para_index）
# =============================================================

_BARE_NUMERIC_ANCHOR_RE = re.compile(
    r"[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?\s*[%％]?"
)


def _is_bare_numeric_anchor(value: str) -> bool:
    """判断锚点是否只是一个缺少定位信息的数值。"""
    return bool(_BARE_NUMERIC_ANCHOR_RE.fullmatch((value or "").strip()))


def _anchor_occurrences(doc: object, region: str, anchor: str) -> int:
    """统计锚点在写回区域的原始段落文本中出现次数。"""
    from replace_revision import build_para_cache
    return sum(entry.full_text.count(anchor) for entry in build_para_cache(doc, region))


def collect_legacy_tasks(errors_by_region: Dict[str, List[Dict]],
                         occurrence_counter: Optional[Callable[[str, str], int]] = None) -> list:
    """
    将扁平错误列表整理成写回任务（各格式共用），长锚点优先。

    任务格式：(region, err_no, old_val, new_val, context, anchor, reason)
    occurrence_counter(region, anchor) → 锚点在写回目标中出现的次数；
    用于拦截"裸数值锚点出现多次"这类无法唯一定位的修改。不传则不做该检查。
    """
    tasks = []
    skipped = []

    for region, errors in errors_by_region.items():
        for err_no, err in enumerate(errors, 1):
            if err.get("_report_only"):
                skipped.append((region, err_no, err.get("_guard_note") or "仅报告")); continue
            isc = err.get("is_source_consistent")
            if isc is True or (isinstance(isc, str) and isc.lower() == "true"):
                skipped.append((region, err_no, "原译一致，疑似原文问题")); continue
            old_val = (err.get("替换锚点") or err.get("译文数值") or "").strip()
            new_val = (err.get("译文修改建议值") or "").strip()
            context = (err.get("译文上下文") or "").strip()
            anchor = (err.get("替换锚点") or "").strip()
            reason = err.get("修改理由", "") or err.get("错误类型", "")

            if not old_val or not new_val or old_val == new_val:
                skipped.append((region, err_no, "字段缺失或无变化")); continue
            if occurrence_counter is not None and _is_bare_numeric_anchor(old_val):
                occurrences = occurrence_counter(region, old_val)
                if occurrences > 1:
                    skipped.append((
                        region, err_no,
                        f"短数值锚点 '{old_val}' 在{region}出现{occurrences}次，需唯一上下文锚点",
                    )); continue

            tasks.append((region, err_no, old_val, new_val, context, anchor, reason))

    if skipped:
        print(f"  [过滤] {len(skipped)} 条（字段缺失或无变化）")

    # 长文本优先，避免短锚点抢先替换
    tasks.sort(key=lambda t: len(t[2]), reverse=True)
    return tasks


def apply_legacy_errors(errors_by_region: Dict[str, List[Dict]],
                        docx: object,
                        revision_manager: object,
                        doc_path: str = None) -> Tuple[list, int, int]:
    """
    将 run_legacy_comparison() 的扁平错误列表写入 Track Changes（DOCX）。

    与 main.py::apply_revisions_from_ai_map 的区别：
    - 不使用 para_index / prev_tgt / next_tgt 夹逼定位（旧流程没有逐段对齐信息）
    - 仅依赖 替换锚点 / 译文上下文 做定位（replace_and_revise_in_docx 的策略1/2/3-6）
    """
    from replace_revision import replace_and_revise_in_docx

    tasks = collect_legacy_tasks(
        errors_by_region,
        occurrence_counter=lambda region, anchor: _anchor_occurrences(docx, region, anchor),
    )

    success, failed = 0, 0
    for i, (region, err_no, old_val, new_val, context, anchor, reason) in enumerate(tasks, 1):
        ok, strategy = replace_and_revise_in_docx(
            doc=docx, old_value=old_val, new_value=new_val, reason=reason,
            revision_manager=revision_manager, context=context, anchor_text=anchor,
            region=region, doc_path=doc_path,
        )
        if ok:
            success += 1
            print(f"  ✅ [{i:>2}/{len(tasks)}] [{region}] '{old_val}' → '{new_val}'  ({strategy})")
        else:
            failed += 1
            print(f"  ⚠️  [{i:>2}/{len(tasks)}] [{region}] 未找到: '{old_val}'  ({strategy})")

    return tasks, success, failed


def apply_legacy_errors_other(errors_by_region: Dict[str, List[Dict]],
                              replacer: object,
                              fmt: str,
                              target_path: str) -> Tuple[list, int, int]:
    """
    将扁平错误列表写入 XLSX / PPTX / PDF（批注 + 替换）。

    fmt            : 'xlsx' | 'pptx' | 'pdf'
    replacer       : ExcelReplacer / PPTXReplacer / ImprovedPDFReplacer 实例
    target_path    : 写回目标文件，仅用于统计裸数值锚点出现次数
    与 DOCX 一样只依赖 替换锚点 / 译文上下文 定位，不传 prev_tgt/next_tgt。
    """
    if fmt not in {"xlsx", "pptx", "pdf"}:
        raise ValueError(f"不支持的写回格式: {fmt}")

    body_text = _extract_body_only(target_path)
    tasks = collect_legacy_tasks(
        errors_by_region,
        occurrence_counter=lambda _region, anchor: body_text.count(anchor),
    )

    success, failed = 0, 0
    for i, (region, err_no, old_val, new_val, context, anchor, reason) in enumerate(tasks, 1):
        if fmt == "pdf":
            comment = f"[修改] '{old_val}' → '{new_val}'"
            if reason:
                comment += f"\n理由: {reason}"
            rep_count, _, _ = replacer.replace_and_annotate(
                search_text=old_val, new_text=new_val, comment=comment, context=context,
            )
            ok = bool(rep_count)
        else:
            ok = replacer.replace_and_annotate(
                old_text=old_val, new_text=new_val, reason=reason,
                context=context, highlight=True,
            )
        if ok:
            success += 1
            print(f"  ✅ [{i:>2}/{len(tasks)}] '{old_val}' → '{new_val}'")
        else:
            failed += 1
            print(f"  ⚠️  [{i:>2}/{len(tasks)}] 未找到: '{old_val}'")

    return tasks, success, failed


# =============================================================
# 报告：扁平错误列表 → Excel（每区域一个 sheet）
# =============================================================

def generate_legacy_report(errors_by_region: Dict[str, List[Dict]],
                           output_path: str) -> str:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    _cols = ["错误编号", "错误类型", "原文数值", "译文数值", "译文修改建议值",
             "修改理由", "违反的规则", "原文上下文", "译文上下文",
             "替换锚点", "is_source_consistent"]
    _widths = [8, 15, 20, 20, 20, 30, 30, 40, 40, 20, 12]
    _region_label = {"body": "正文", "header": "页眉", "footer": "页脚"}

    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    wb = Workbook()
    wb.remove(wb.active)

    for region, errors in errors_by_region.items():
        if not errors:
            continue
        ws = wb.create_sheet(_region_label.get(region, region))
        ws.append(_cols)
        fill = PatternFill(start_color="4169E1", end_color="4169E1", fill_type="solid")
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, w in enumerate(_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        for err in errors:
            ws.append([err.get(c, "") for c in _cols])

    if not wb.sheetnames:
        ws = wb.create_sheet("无错误")
        ws.append(["共发现 0 个需要修改的对象"])

    wb.save(output_path)
    print(f"✅ 旧版流程报告: {output_path}")
    return output_path
