from pathlib import Path
from typing import Optional, List

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE

from pptx.chart.data import CategoryChartData, XyChartData, BubbleChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

from app.models import SlideDeck, ChartSpec, SlideItem, ImageSpec

# ---------- 全局常量 ----------
TITLE_SIZE    = Pt(40)
SUBTITLE_SIZE = Pt(22)
BODY_SIZE     = Pt(24)
DETAIL_SIZE   = Pt(18)
FOOT_SIZE     = Pt(12)
CAPTION_PT    = Pt(14)
LEGEND_PT     = Pt(12)
TABLE_HEAD_PT = Pt(16)
TABLE_BODY_PT = Pt(14)

FONT_MAC = "PingFang SC"
FONT_WIN = "Microsoft YaHei"

SIDE_MARGIN       = Inches(1.0)
TOP_MARGIN        = Inches(1.0)
FOOTER_RESERVE    = Inches(0.9)
LINE_SPACING_MULT = 1.2

VIZ_CAPTION_H     = Inches(0.35)
MIN_BLOCK_IN      = 0.4
GAP               = Inches(0.25)   # 组件间距

BULLET_STYLE = "dot"       # "dot" 或 "num"
SUBTITLE_PREFIX = ""       # 你不喜欢破折号，这里默认空

BASE_W_IN = 13.333
BASE_H_IN = 7.5

# ---------- 字体 ----------
def _font() -> str:
    import os
    return FONT_WIN if os.name == "nt" else FONT_MAC

# ---------- 文本处理 ----------
def _config_tf(tf, *, auto: bool = False, margin = Inches(0.1)):
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE if auto else MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = margin
    tf.margin_top  = tf.margin_bottom = margin

def set_paragraph(p, text, size=BODY_SIZE, bold=False, color=RGBColor(20,20,20), align=None):
    p.text = text or ""
    p.font.name = _font()
    p.font.size = size
    p.font.bold = bool(bold)
    p.font.color.rgb = color
    if align is not None:
        p.alignment = align
    p.line_spacing = LINE_SPACING_MULT

def _wrap_text(s: str, max_chars: int) -> str:
    if not s:
        return s
    out, line, count = [], [], 0.0
    for ch in s:
        if ch == "\n":
            out.append("".join(line)); line, count = [], 0.0
            continue
        w = 0.6 if " " <= ch <= "~" else 1.0
        count += w; line.append(ch)
        if count >= max_chars:
            out.append("".join(line)); line, count = [], 0.0
    if line:
        out.append("".join(line))
    return "\n".join(out)

def _fit_text(tf, text: str, *, width_in: float, height_in: float,
              base_pt: float, min_pt: float, wrap_chars_per_in: float = 4.2) -> None:
    """
    更稳的自适应：按容器宽度粗略换行，再按高度逐点减小字号，直到不溢出或到达最小字号
    """
    tf.clear(); _config_tf(tf)
    max_chars_per_line = max(10, int(width_in * wrap_chars_per_in))
    wrapped = _wrap_text(text or "", max_chars_per_line)
    lines = wrapped.split("\n") if wrapped else [""]
    pt = float(base_pt)
    # 多一点裕量，避免边界抖动
    height_in_eff = height_in * 0.98
    while True:
        line_h = (pt / 72.0) * LINE_SPACING_MULT
        total_h = line_h * max(1, len(lines))
        if total_h <= height_in_eff or pt <= float(min_pt):
            break
        pt -= 1.0
    p = tf.paragraphs[0] if tf.paragraphs else tf.add_paragraph()
    set_paragraph(p, wrapped, size=Pt(pt))

# ---------- 工具 ----------
def add_footer(slide, idx, total, W, H):
    box = slide.shapes.add_textbox(W - Inches(1.5), H - Inches(0.55), Inches(1.3), Inches(0.4))
    tf = box.text_frame; _config_tf(tf)
    set_paragraph(tf.paragraphs[0], f"{idx}/{total}", size=FOOT_SIZE, color=RGBColor(120,120,120), align=PP_ALIGN.RIGHT)

def _ensure_pr() -> Presentation:
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5); return prs

def _scale_for_slide(W, H):
    w_in = float(W / Inches(1))
    return max(0.6, min(1.6, w_in / BASE_W_IN))

def _place_box(slide, left, top, width, height):
    if float(height / Inches(1)) < MIN_BLOCK_IN:
        return None
    return slide.shapes.add_textbox(left, top, width, height)

def _format_bullets(items):
    # 兼容传入纯字符串或列表
    if isinstance(items, str):
        items = [x.strip() for x in items.split("\n") if x.strip()]
    items = [str(x).strip() for x in (items or []) if str(x).strip()]
    if not items:
        return items
    if BULLET_STYLE == "num":
        return [f"{i+1}. {t}" for i, t in enumerate(items)]
    return [f"• {t}" for t in items]

# ---------- 自动小标题 ----------
def _init_viz_counters():
    return {"fig": 1, "tab": 1, "img": 1}

def _auto_viz_title(item, counters):
    vt = getattr(item, "viz_title", None)
    if vt:
        return vt
    if getattr(item, "image", None):
        t = f"图{counters['img']} 图片"; counters["img"] += 1; return t
    if getattr(item, "table", None):
        t = f"表{counters['tab']} 数据表"; counters["tab"] += 1; return t
    if getattr(item, "chart", None):
        t = f"图{counters['fig']} 图表"; counters["fig"] += 1; return t
    return None

# ---------- 表格 ----------
def _auto_table_font(rows: int, height_in: float) -> Pt:
    """
    按可用高度粗估单行高度，动态调小表格字号，避免遮挡
    """
    if rows <= 0:
        return TABLE_BODY_PT
    # 预留表头与内边距
    usable = max(0.5, height_in - 0.2)
    line_in = usable / rows
    # 经验换算
    pt = min(16.0, max(10.0, line_in * 72.0 * 0.9))
    return Pt(pt)

def _render_table(slide, data: List[List[str]], left, top, width, height):
    if not data or not data[0]:
        return
    rows, cols = len(data), len(data[0])
    shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    tbl = shape.table
    for c in range(cols):
        tbl.columns[c].width = int(width / cols)
    body_pt = _auto_table_font(rows, float(height / Inches(1)))
    head_pt = max(body_pt, Pt(12))
    for r in range(rows):
        for c in range(cols):
            tf = tbl.cell(r, c).text_frame
            tf.clear(); _config_tf(tf)
            p = tf.paragraphs[0]
            p.text = str(data[r][c])
            p.font.name = _font()
            p.font.size = head_pt if r == 0 else body_pt
            p.font.bold = (r == 0)

# ---------- 图表 ----------
def _render_chart(slide, chart: ChartSpec, left, top, width, height):
    """
    兼容 Column/Line/Bar 的基础渲染
    """
    kind = (getattr(chart, "kind", "") or "column").lower()
    if kind in ["line", "line_chart"]:
        chart_type = XL_CHART_TYPE.LINE_MARKERS
    elif kind in ["bar", "bar_chart"]:
        chart_type = XL_CHART_TYPE.BAR_CLUSTERED
    else:
        chart_type = XL_CHART_TYPE.COLUMN_CLUSTERED

    data = CategoryChartData()
    data.categories = list(chart.categories or [])
    for s in chart.series or []:
        data.add_series(s.name, list(s.values or []))

    ch = slide.shapes.add_chart(chart_type, left, top, width, height, data).chart
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM

# ---------- 图片 ----------
def _render_image(slide, image: ImageSpec, left, top, width, height):
    if getattr(image, "path", None):
        p = Path(image.path).expanduser()
        if p.exists():
            slide.shapes.add_picture(str(p), left, top, width=width, height=height)

# ---------- 可视化标题 ----------
def _render_viz_caption(slide, text, left, top, width):
    if not text:
        return
    box = _place_box(slide, left, top, width, VIZ_CAPTION_H)
    if not box:
        return
    tf = box.text_frame; _config_tf(tf)
    set_paragraph(tf.paragraphs[0], text, size=CAPTION_PT, color=RGBColor(90, 90, 90))

# ---------- 两栏布局：左文字右可视化 ----------
def _render_two_column(slide, item: SlideItem, W, H):
    scale = getattr(slide.part, "_text_scale", 1.0)
    # 标题与副标题
    title_h = Inches(0.9) if getattr(item, "title", None) else Inches(0.0)
    subtitle_h = Inches(0.45) if getattr(item, "subtitle", None) else Inches(0.0)

    if title_h > 0:
        tbox = _place_box(slide, SIDE_MARGIN, TOP_MARGIN, W - SIDE_MARGIN * 2, title_h)
        if tbox:
            _fit_text(
                tbox.text_frame, item.title,
                width_in=float((W - SIDE_MARGIN * 2) / Inches(1)),
                height_in=float(title_h / Inches(1)),
                base_pt=40 * scale, min_pt=24 * scale
            )

    if subtitle_h > 0:
        sbox = _place_box(slide, SIDE_MARGIN, TOP_MARGIN + title_h, W - SIDE_MARGIN * 2, subtitle_h)
        if sbox:
            sub = f"{SUBTITLE_PREFIX}{item.subtitle}".strip()
            _fit_text(
                sbox.text_frame, sub,
                width_in=float((W - SIDE_MARGIN * 2) / Inches(1)),
                height_in=float(subtitle_h / Inches(1)),
                base_pt=22 * scale, min_pt=14 * scale
            )

    # 工作区
    top_y = TOP_MARGIN + title_h + subtitle_h + (Inches(0.1) if (title_h or subtitle_h) else Inches(0))
    work_h = H - top_y - FOOTER_RESERVE
    col_gap = Inches(0.4)
    col_w   = (W - SIDE_MARGIN * 2 - col_gap) / 2

    # 左：文字
    left_box = _place_box(slide, SIDE_MARGIN, top_y, col_w, work_h)
    if left_box:
        text_join = ""
        blt = _format_bullets(getattr(item, "bullets", None))
        if blt:
            text_join += "\n".join(blt)
        detail = getattr(item, "detail", None)
        if detail:
            text_join = (text_join + ("\n\n" if text_join else "") + detail).strip()
        if not text_join:
            text_join = ""
        _fit_text(
            left_box.text_frame, text_join,
            width_in=float(col_w / Inches(1)),
            height_in=float(work_h / Inches(1)),
            base_pt=24 * scale, min_pt=14 * scale
        )

    # 右：可视化
    right_x = SIDE_MARGIN + col_w + col_gap
    viz_y   = top_y
    viz_w   = col_w
    viz_h   = work_h

    has_viz = any([
        getattr(item, "chart", None),
        getattr(item, "table", None),
        getattr(item, "image", None)
    ])

    if has_viz:
        auto_title = _auto_viz_title(item, slide.part._user_viz_counters)
        if auto_title:
            _render_viz_caption(slide, auto_title, right_x, viz_y, viz_w)
            viz_y += VIZ_CAPTION_H + GAP
            viz_h -= (VIZ_CAPTION_H + GAP)

        # 顺序优先级：image > table > chart
        if getattr(item, "image", None):
            _render_image(slide, item.image, right_x, viz_y, viz_w, viz_h)
        elif getattr(item, "table", None):
            _render_table(slide, item.table, right_x, viz_y, viz_w, viz_h)
        elif getattr(item, "chart", None):
            _render_chart(slide, item.chart, right_x, viz_y, viz_w, viz_h)

# ---------- 单列布局：标题+正文+可视化堆叠 ----------
def _render_one_column(slide, item: SlideItem, W, H):
    scale = getattr(slide.part, "_text_scale", 1.0)
    y = TOP_MARGIN
    content_w = W - SIDE_MARGIN * 2

    # 标题
    if getattr(item, "title", None):
        title_h = Inches(0.9)
        tbox = _place_box(slide, SIDE_MARGIN, y, content_w, title_h)
        if tbox:
            _fit_text(
                tbox.text_frame, item.title,
                width_in=float(content_w / Inches(1)),
                height_in=float(title_h / Inches(1)),
                base_pt=40 * scale, min_pt=22 * scale
            )
        y += title_h + GAP

    # 正文
    text_h = Inches(2.6)
    text_box = _place_box(slide, SIDE_MARGIN, y, content_w, text_h)
    if text_box:
        blt = _format_bullets(getattr(item, "bullets", None))
        detail = getattr(item, "detail", None)
        text_join = "\n".join(blt or [])
        if detail:
            text_join = (text_join + ("\n\n" if text_join else "") + detail).strip()
        _fit_text(
            text_box.text_frame, text_join,
            width_in=float(content_w / Inches(1)),
            height_in=float(text_h / Inches(1)),
            base_pt=24 * scale, min_pt=14 * scale
        )
    y += text_h + GAP

    # 可视化
    viz_h = H - y - FOOTER_RESERVE
    if viz_h > Inches(1.2):
        if getattr(item, "table", None):
            _render_viz_caption(slide, _auto_viz_title(item, slide.part._user_viz_counters),
                                SIDE_MARGIN, y, content_w)
            y += VIZ_CAPTION_H + GAP
            viz_h -= (VIZ_CAPTION_H + GAP)
            _render_table(slide, item.table, SIDE_MARGIN, y, content_w, viz_h)
        elif getattr(item, "chart", None):
            _render_viz_caption(slide, _auto_viz_title(item, slide.part._user_viz_counters),
                                SIDE_MARGIN, y, content_w)
            y += VIZ_CAPTION_H + GAP
            viz_h -= (VIZ_CAPTION_H + GAP)
            _render_chart(slide, item.chart, SIDE_MARGIN, y, content_w, viz_h)
        elif getattr(item, "image", None):
            _render_viz_caption(slide, _auto_viz_title(item, slide.part._user_viz_counters),
                                SIDE_MARGIN, y, content_w)
            y += VIZ_CAPTION_H + GAP
            viz_h -= (VIZ_CAPTION_H + GAP)
            _render_image(slide, item.image, SIDE_MARGIN, y, content_w, viz_h)

# ---------- 主渲染 ----------
def render_pptx(deck: "SlideDeck", path: str,
                template_path: Optional[str] = None,
                bg_image: Optional[str] = None) -> str:
    out = Path(path).expanduser().resolve()
    prs = Presentation(template_path) if template_path else _ensure_pr()
    W, H = prs.slide_width, prs.slide_height
    total = len(deck.slides)
    scale = _scale_for_slide(W, H)
    viz_counters = _init_viz_counters()

    for i, item in enumerate(deck.slides, start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.part._text_scale = scale
        slide.part._user_viz_counters = viz_counters

        stype = (getattr(item, "type", None) or "two_column").lower()
        if stype in ["two_column", "two-col", "two"]:
            _render_two_column(slide, item, W, H)
        elif stype in ["one_column", "one-col", "one", "content"]:
            _render_one_column(slide, item, W, H)
        else:
            _render_two_column(slide, item, W, H)  # 默认两栏

        # 备注放到 notes 区域
        if getattr(item, "notes", None):
            nt = slide.notes_slide.notes_text_frame
            _config_tf(nt); nt.clear()
            set_paragraph(nt.paragraphs[0], item.notes, size=Pt(14 * scale), color=RGBColor(30, 30, 30))

        add_footer(slide, i, total, W, H)

    prs.save(str(out))
    return str(out)
