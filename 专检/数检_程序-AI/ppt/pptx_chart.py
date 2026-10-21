"""
PPTX 图表（Chart）文本的提取与替换。

图表内容不在 slide 的 text_frame 里，而是在独立的 chart part（c:chartSpace XML）中：
  - 标题 / 坐标轴标题 / 自定义数据标签：c:rich 下的 a:p / a:t
  - 系列名 / 分类 / 数值：c:ser 下的 c:v（缓存值）
  - 点开"编辑数据"时的真实数据源：内嵌 xlsx（本模块替换缓存值时同步改写）
"""
import io
import re
from typing import Iterator, List, Dict

C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS = {"c": C_NS, "a": A_NS}

_NUMERIC_RE = re.compile(r"[\s+\-]?[\d.,]+\s*%?")


def _c(tag: str) -> str:
    return f"{{{C_NS}}}{tag}"


def _a(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


# ── 形状遍历 ────────────────────────────────────────────────────────

def iter_charts(shapes) -> Iterator[tuple]:
    """递归遍历形状（含组合形状），产出 (shape, chart)。"""
    for shape in shapes:
        try:
            is_group = shape.shape_type == 6
        except Exception:
            is_group = False
        if is_group:
            try:
                yield from iter_charts(shape.shapes)
            except Exception:
                pass
            continue
        if getattr(shape, "has_chart", False) and shape.has_chart:
            yield shape, shape.chart


# ── 文本单元 ────────────────────────────────────────────────────────

def para_text(p) -> str:
    return "".join(t.text or "" for t in p.iter(_a("t")))


def iter_rich_paragraphs(chart) -> Iterator:
    """标题、坐标轴标题、自定义数据标签等富文本段落。"""
    root = chart._chartSpace
    for rich in root.iter(_c("rich")):
        for p in rich.iter(_a("p")):
            if para_text(p).strip():
                yield p


def _series_parts(ser) -> Dict[str, list]:
    """返回系列的 name / cat / val 对应的 c:v 元素列表（按点序）。"""
    def vs(tag):
        node = ser.find(_c(tag))
        if node is None:
            return []
        return [v for pt in node.iter(_c("pt")) for v in pt.findall(_c("v"))]

    return {
        "name": vs("tx"),
        "cat": vs("cat") or vs("xVal"),
        "val": vs("val") or vs("yVal"),
    }


def iter_series(chart) -> Iterator[Dict[str, list]]:
    for ser in chart._chartSpace.iter(_c("ser")):
        yield _series_parts(ser)


def iter_value_elements(chart) -> Iterator:
    """所有缓存值 c:v 元素（系列名、分类、数值）。"""
    for parts in iter_series(chart):
        for key in ("name", "cat", "val"):
            yield from parts[key]


def chart_text_lines(chart) -> List[str]:
    """
    生成供 AI 对比的文本行：
      1. 标题 / 坐标轴标题 / 自定义标签段落
      2. 每个数据点一行：系列名 | 分类: 数值
    """
    lines: List[str] = []
    for p in iter_rich_paragraphs(chart):
        lines.append(para_text(p).strip())

    for parts in iter_series(chart):
        name = " ".join((v.text or "").strip() for v in parts["name"]).strip()
        cats, vals = parts["cat"], parts["val"]
        for i, v in enumerate(vals):
            val = (v.text or "").strip()
            if not val:
                continue
            cat = (cats[i].text or "").strip() if i < len(cats) else ""
            head = " | ".join(x for x in (name, cat) if x)
            lines.append(f"{head}: {val}" if head else val)
    return lines


def chart_full_text(chart) -> str:
    return "\n".join(chart_text_lines(chart))


# ── 替换 ────────────────────────────────────────────────────────────

RED_HEX = "FF0000"

# a:rPr 子元素的 schema 顺序里，填充(fill)要排在这些元素之前
_RPR_AFTER_FILL = (
    "effectLst", "effectDag", "highlight", "uLnTx", "uLn", "uFillTx", "uFill",
    "latin", "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst",
)
_FILL_TAGS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")


def _set_run_red(r) -> None:
    """把一个 a:r 的文字颜色设为红色（solidFill 插在 schema 要求的位置，避免 PowerPoint 报修复）。"""
    from lxml import etree

    rpr = r.find(_a("rPr"))
    if rpr is None:
        rpr = etree.Element(_a("rPr"))
        r.insert(0, rpr)
    for tag in _FILL_TAGS:
        for old in rpr.findall(_a(tag)):
            rpr.remove(old)

    fill = etree.Element(_a("solidFill"))
    etree.SubElement(fill, _a("srgbClr")).set("val", RED_HEX)

    insert_at = 0
    for i, child in enumerate(rpr):
        name = etree.QName(child).localname
        if name == "ln":
            insert_at = i + 1
        elif name in _RPR_AFTER_FILL:
            break
        else:
            insert_at = i + 1
    rpr.insert(insert_at, fill)


def _write_and_mark(p, start: int, end: int, new_text: str, highlight: bool) -> bool:
    """
    把段落合并文本的 [start:end) 换成 new_text。
    全部文字写回第一个 a:t（其余清空，保留首个 run 的样式）；
    highlight=True 时把第一个 run 拆成 前/新/后 三段，只让新文本变红。
    """
    from copy import deepcopy

    ts = list(p.iter(_a("t")))
    if not ts:
        return False
    full = "".join(t.text or "" for t in ts)
    if not (0 <= start <= end <= len(full)):
        return False

    new_full = full[:start] + new_text + full[end:]
    for i, t in enumerate(ts):
        t.text = new_full if i == 0 else ""

    if not highlight or not new_text:
        return True
    run = ts[0].getparent()
    parent = run.getparent() if run is not None else None
    if run is None or parent is None or run.tag != _a("r"):
        return True  # 首个文本不在普通 run 里（如字段），只替换不染色

    pieces = (
        (new_full[:start], False),
        (new_text, True),
        (new_full[start + len(new_text):], False),
    )
    idx = list(parent).index(run)
    parent.remove(run)
    for piece_text, red in pieces:
        if not piece_text:
            continue
        piece = deepcopy(run)
        piece.find(_a("t")).text = piece_text
        if red:
            _set_run_red(piece)
        parent.insert(idx, piece)
        idx += 1
    return True


def replace_in_paragraph(p, matched: str, new_text: str, highlight: bool = False) -> bool:
    """替换段落内首个 matched；highlight=True 时新文本标红。"""
    full = para_text(p)
    start = full.find(matched)
    if start < 0 or not matched:
        return False
    return _write_and_mark(p, start, start + len(matched), new_text, highlight)


def is_numeric_like(text: str) -> bool:
    return bool(_NUMERIC_RE.fullmatch(text or ""))


def replace_cached_value(chart, v_elem, new_text: str) -> bool:
    """改缓存值，并同步内嵌工作簿对应单元格（失败不影响缓存值的修改）。"""
    old_text = v_elem.text or ""
    v_elem.text = new_text
    try:
        _sync_workbook(chart, v_elem, old_text, new_text)
    except Exception:
        pass
    return True


def _sync_workbook(chart, v_elem, old_text: str, new_text: str) -> None:
    """按 c:f 公式和点序号定位内嵌 xlsx 的单元格并改写。"""
    from openpyxl import load_workbook
    from openpyxl.utils.cell import range_boundaries

    pt = v_elem.getparent()                       # c:pt
    cache = pt.getparent()                        # c:numCache / c:strCache
    ref = cache.getparent()                       # c:numRef / c:strRef
    f = ref.find(_c("f"))
    if f is None or not f.text or "!" not in f.text:
        return
    sheet_name, rng = f.text.rsplit("!", 1)
    sheet_name = sheet_name.strip("'").replace("''", "'")
    idx = int(pt.get("idx", "0"))

    min_col, min_row, max_col, max_row = range_boundaries(rng.replace("$", ""))
    if min_col == max_col:
        col, row = min_col, min_row + idx
    elif min_row == max_row:
        col, row = min_col + idx, min_row
    else:
        return

    wb_part = chart.part.chart_workbook
    xlsx_part = wb_part.xlsx_part
    if xlsx_part is None:
        return
    wb = load_workbook(io.BytesIO(xlsx_part.blob))
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    cell = ws.cell(row=row, column=col)
    if cell.value is None or str(cell.value).strip() != old_text.strip():
        try:
            if float(cell.value) != float(old_text):
                return
        except (TypeError, ValueError):
            return

    if ref.tag == _c("numRef"):
        try:
            num = float(new_text)
            cell.value = int(num) if num.is_integer() else num
        except ValueError:
            cell.value = new_text
    else:
        cell.value = new_text

    out = io.BytesIO()
    wb.save(out)
    wb_part.update_from_xlsx_blob(out.getvalue())


def replace_span_in_paragraph(p, start: int, end: int, new_text: str, highlight: bool = False) -> bool:
    """按位置替换段落合并文本的 [start:end)；highlight=True 时新文本标红。"""
    return _write_and_mark(p, start, end, new_text, highlight)


def mark_value_red(chart, v_elem) -> bool:
    """
    缓存数值（c:v）本身没有文字 run，改色只能落在该数据点的数据标签上：
    给该点单独建一个红色的 dLbl。系列原本没有 dLbls 时，python-pptx 新建的 dLbls 默认
    会让整个系列都显示数值，这里把系列级 showVal 压回 0，只留这一个点显示。
    只处理数值(c:val / c:yVal)，分类名和系列名没有对应的单点标签，不处理。
    """
    from pptx.dml.color import RGBColor

    pt = v_elem.getparent()                           # c:pt
    holder = pt.getparent().getparent().getparent()   # c:val / c:yVal / c:cat / c:tx
    if holder.tag not in (_c("val"), _c("yVal")):
        return False
    ser = holder.getparent()
    idx = int(pt.get("idx", "0"))
    had_dlbls = ser.find(_c("dLbls")) is not None

    for plot in chart.plots:
        for series in plot.series:
            if series._element is not ser:
                continue
            series.points[idx].data_label.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
            dlbls = ser.find(_c("dLbls"))
            if not had_dlbls:
                show_val = dlbls.find(_c("showVal"))
                if show_val is not None:
                    show_val.set("val", "0")
            else:
                _inherit_label_format(dlbls, idx)
            return True
    return False


def _inherit_label_format(dlbls, idx: int) -> None:
    """新建的单点标签沿用系列级标签的数字格式和位置，避免改色后格式丢失。"""
    from copy import deepcopy

    dlbl = next(
        (d for d in dlbls.findall(_c("dLbl"))
         if d.find(_c("idx")) is not None and d.find(_c("idx")).get("val") == str(idx)),
        None,
    )
    if dlbl is None:
        return
    for tag, before in (
        ("numFmt", ("spPr", "txPr", "dLblPos", "showLegendKey")),
        ("dLblPos", ("showLegendKey",)),
    ):
        source = dlbls.find(_c(tag))
        if source is None or dlbl.find(_c(tag)) is not None:
            continue
        anchor = next((dlbl.find(_c(b)) for b in before if dlbl.find(_c(b)) is not None), None)
        if anchor is not None:
            anchor.addprevious(deepcopy(source))
