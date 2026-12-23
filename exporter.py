"""导出研究成果：带图表与图表看板的 Excel、异常 CSV、单文件 HTML 汇报。"""
import base64
import csv
import html
import math
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import config
import collector

# ---------------------------------------------------------------------------
# 主题与通用样式
# ---------------------------------------------------------------------------
FONT_NAME = "Microsoft YaHei"
NAVY = "17324D"
BLUE = "2E6F95"
TEAL = "2A9D8F"
LIGHT_TEAL = "CFEAE4"
GOLD = "E9C46A"
LIGHT_GOLD = "FFF3D6"
CORAL = "E76F51"
LIGHT_CORAL = "FCE3DC"
LIGHT_BLUE = "EAF2F8"
LIGHT_BG = "F5F8FB"
ROW_ALT = "F8FAFC"
BORDER_COLOR = "D9E2EC"
TEXT = "1F2937"
MUTED = "64748B"
WHITE = "FFFFFF"
LINK = "0563C1"
SERIES_COLORS = [NAVY, TEAL, GOLD, CORAL, "7C6BB0", "4EA8DE", "86A873"]
ISSUE_CN = {
    "missing": "缺失", "invalid": "无法解析/非法", "suspicious": "可疑",
    "ambiguous": "多值歧义", "dirty": "格式脏数据", "duplicate": "疑似重复",
}
TIER_DEF = {
    "低配优先": f"规格完整；最低内存 ≤ {config.LOW_SPEC_RAM_GB:g}GB 且存储 ≤ {config.LOW_SPEC_STORAGE_GB:g}GB",
    "低配可考虑": f"规格完整；内存 ≤ {config.RELAXED_RAM_GB:g}GB 且存储 ≤ {config.RELAXED_STORAGE_GB:g}GB，未进入“优先”",
    "高于低配": "规格完整；至少一项超过“可考虑”的内存/存储门槛",
    "待核实": "规格项非空，但含多值替代要求或明显可疑数值，需人工核查",
    "信息不足": "PC 游戏但五项最低规格缺失、为占位符或无法解析",
    "非PC游戏": "仅支持浏览器，未纳入 PC 客户端硬件比较",
}


def _fill(color):
    return PatternFill("solid", fgColor=color)


def _font(size=10, bold=False, color=TEXT, italic=False, underline=None):
    return Font(name=FONT_NAME, size=size, bold=bold, color=color, italic=italic, underline=underline)


def _align(horizontal="left", vertical="center", wrap=False, indent=0):
    return Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap, indent=indent)


THIN_BOTTOM = Border(bottom=Side(style="thin", color=BORDER_COLOR))


def _get_dicts(conn, table, order_by=None):
    sql = f"SELECT * FROM {table}"
    if order_by:
        sql += f" ORDER BY {order_by}"
    cur = conn.execute(sql)
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


def _meta(conn):
    return dict(conn.execute("SELECT key, value FROM meta").fetchall())


def _as_beijing(raw):
    try:
        return datetime.strptime(raw, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc).astimezone(
            timezone(timedelta(hours=8))
        )
    except (TypeError, ValueError):
        return datetime.now(timezone(timedelta(hours=8)))


def _place(ws, row, col, value, *, font=None, fill=None, alignment=None, border=None, number_format=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"
    cell.value = value
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if alignment is not None:
        cell.alignment = alignment
    if border is not None:
        cell.border = border
    if number_format is not None:
        cell.number_format = number_format
    return cell


def _page_header(ws, title, subtitle, ncols, *, title_color=NAVY, subtitle_fill=LIGHT_BG):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 95
    for j in range(1, ncols + 1):
        ws.cell(row=1, column=j).fill = _fill(title_color)
        ws.cell(row=2, column=j).fill = _fill(subtitle_fill)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c = ws.cell(row=1, column=1, value=title)
    c.font = _font(19, True, WHITE)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[1].height = 37
    c = ws.cell(row=2, column=1, value=subtitle)
    c.font = _font(10, False, MUTED)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[2].height = 25
    ws.row_dimensions[3].height = 7
    return 4


def _table_header(ws, row, headers, *, height=32):
    for j, header in enumerate(headers, 1):
        c = ws.cell(row=row, column=j, value=str(header))
        c.font = _font(10, True, WHITE)
        c.fill = _fill(NAVY)
        c.alignment = _align("center", "center", wrap=True)
        c.border = Border(bottom=Side(style="medium", color=TEAL))
    ws.row_dimensions[row].height = height


def _set_widths(ws, widths):
    for j, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = width


def _band_data_row(ws, row, ncols, alt=False):
    fill = _fill(ROW_ALT) if alt else None
    for j in range(1, ncols + 1):
        cell = ws.cell(row=row, column=j)
        if fill is not None:
            cell.fill = fill
        cell.border = THIN_BOTTOM
        if cell.font == Font():  # 尚未单独设置字体
            cell.font = _font(10)


def _set_bar_series(series, color):
    series.graphicalProperties = GraphicalProperties(solidFill=color)
    series.graphicalProperties.line.solidFill = color


def _set_line_series(series, color):
    series.graphicalProperties = GraphicalProperties()
    series.graphicalProperties.line.solidFill = color
    series.graphicalProperties.line.width = 30000
    series.marker = Marker(symbol="circle", size=6)
    series.marker.graphicalProperties = GraphicalProperties(solidFill=color)
    series.marker.graphicalProperties.line = series.graphicalProperties.line
    series.smooth = False


def _native_bar(ws, anchor, title, data_col, cat_col, min_row, max_row, *, width=18, height=11.5, color=TEAL):
    ch = BarChart()
    ch.type = "bar"
    ch.grouping = "clustered"
    ch.style = 10
    ch.title = title
    ch.legend = None
    ch.y_axis.title = None
    ch.x_axis.title = None
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    # 水平条形图的分类轴是 x_axis：反向显示，让排名第一位于最上方；数值轴留在底部。
    ch.x_axis.scaling.orientation = "maxMin"
    ch.y_axis.crosses = "max"
    ch.gapWidth = 46
    data = Reference(ws, min_col=data_col, min_row=min_row - 1, max_row=max_row)
    cats = Reference(ws, min_col=cat_col, min_row=min_row, max_row=max_row)
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    _set_bar_series(ch.series[0], color)
    ch.dataLabels = DataLabelList()
    ch.dataLabels.showVal = True
    ch.dataLabels.showSerName = False
    ch.dataLabels.showCatName = False
    ch.dataLabels.showLegendKey = False
    ch.dataLabels.showPercent = False
    ch.dataLabels.showBubbleSize = False
    ch.width = width
    ch.height = height
    ws.add_chart(ch, anchor)
    return ch


# ---------------------------------------------------------------------------
# 1 研究摘要
# ---------------------------------------------------------------------------
def _sheet_summary(wb, conn, meta):
    ws = wb.active
    ws.title = "研究摘要"
    ws.sheet_properties.tabColor = NAVY
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 100
    _set_widths(ws, [3] + [14.5] * 12)

    total = conn.execute("SELECT COUNT(*) FROM games").fetchone()[0]
    detail_total = conn.execute(
        "SELECT COUNT(*) FROM raw_games WHERE is_active=1 AND detail_json IS NOT NULL"
    ).fetchone()[0]
    genre_n = conn.execute("SELECT COUNT(*) FROM analysis_genre").fetchone()[0]
    brand_n = conn.execute("SELECT COUNT(*) FROM analysis_developer").fetchone()[0]
    top_genre = conn.execute(
        "SELECT genre,game_count FROM analysis_genre ORDER BY game_count DESC,genre LIMIT 1"
    ).fetchone()
    tier = dict(conn.execute("SELECT tier,game_count FROM analysis_hardware_tiers").fetchall())
    priority = tier.get("低配优先", 0)
    consider = tier.get("低配可考虑", 0)
    answers = _get_dicts(conn, "analysis_answers", "key")
    as_of = meta.get("analysis_as_of_date", _as_beijing(meta.get("last_collect_at")).strftime("%Y-%m-%d"))

    # 主标题区
    for j in range(2, 14):
        ws.cell(row=2, column=j).fill = _fill(NAVY)
        ws.cell(row=3, column=j).fill = _fill(NAVY)
        ws.cell(row=4, column=j).fill = _fill(LIGHT_BG)
    ws.merge_cells("B2:M3")
    ws.merge_cells("B4:M4")
    c = ws["B2"]
    c.value = "海外免费游戏市场研究｜FreeToGame 数据简报"
    c.font = _font(23, True, WHITE)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[2].height = 29
    ws.row_dimensions[3].height = 19
    c = ws["B4"]
    c.value = f"FreeToGame 平台当前上架快照｜{total} 款免费 PC / 浏览器游戏｜数据截至 {as_of}（北京时间）"
    c.font = _font(10.5, False, MUTED)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[4].height = 26

    # KPI 卡片：B:D / E:G / H:J / K:M
    cards = [
        ("当前上架", total, f"有效详情 {detail_total} 款", NAVY, "EAF2F8"),
        ("游戏类型", genre_n, f"{top_genre[0]} 最多：{top_genre[1]} 款" if top_genre else "", TEAL, "E7F5F2"),
        ("开发商品牌", brand_n, "按保守品牌归并口径", BLUE, "EAF2F8"),
        ("低配候选", priority + consider, f"优先 {priority} 款 / 可考虑 {consider} 款", CORAL, "FCEDE8"),
    ]
    for i, (label, value, note, accent, tint) in enumerate(cards):
        start_col = 2 + i * 3
        end_col = start_col + 2
        ws.merge_cells(start_row=5, start_column=start_col, end_row=5, end_column=end_col)
        ws.merge_cells(start_row=6, start_column=start_col, end_row=6, end_column=end_col)
        ws.merge_cells(start_row=7, start_column=start_col, end_row=7, end_column=end_col)
        c = ws.cell(row=5, column=start_col, value=label)
        c.fill = _fill(accent)
        c.font = _font(10.5, True, WHITE)
        c.alignment = _align("left", "center", indent=1)
        c = ws.cell(row=6, column=start_col, value=value)
        c.fill = _fill(tint)
        c.font = _font(25, True, accent)
        c.alignment = _align("left", "center", indent=1)
        c = ws.cell(row=7, column=start_col, value=note)
        c.fill = _fill(tint)
        c.font = _font(9.2, False, MUTED)
        c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[5].height = 23
    ws.row_dimensions[6].height = 39
    ws.row_dimensions[7].height = 23

    # 核心发现
    for j in range(2, 14):
        ws.cell(row=9, column=j).fill = _fill(TEAL)
    ws.merge_cells("B9:M9")
    c = ws["B9"]
    c.value = "核心发现 / 四个研究问题"
    c.font = _font(12.5, True, WHITE)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[9].height = 28

    row = 10
    for idx, ans in enumerate(answers, 1):
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
        ws.merge_cells(start_row=row, start_column=5, end_row=row, end_column=13)
        qcell = ws.cell(row=row, column=2, value=f"Q{idx}  {ans['question']}")
        qcell.font = _font(11, True, NAVY)
        qcell.fill = _fill(LIGHT_BLUE)
        qcell.alignment = _align("left", "center", wrap=True, indent=1)
        acell = ws.cell(row=row, column=5, value=ans["answer"])
        acell.font = _font(10.2, False, TEXT)
        acell.fill = _fill(WHITE)
        acell.alignment = _align("left", "center", wrap=True, indent=1)
        for j in range(2, 14):
            ws.cell(row=row, column=j).border = THIN_BOTTOM
        chars_per_line = 57
        lines = max(1, math.ceil(len(ans["answer"]) / chars_per_line))
        ws.row_dimensions[row].height = max(42, lines * 19 + 13)
        row += 1

    # 研究范围与提醒
    section_row = row + 1
    for j in range(2, 14):
        ws.cell(row=section_row, column=j).fill = _fill(NAVY)
    ws.merge_cells(start_row=section_row, start_column=2, end_row=section_row, end_column=13)
    c = ws.cell(row=section_row, column=2, value="研究范围、口径与使用提醒")
    c.font = _font(12.5, True, WHITE)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[section_row].height = 27

    notes = [
        ("样本范围", "FreeToGame 是免费游戏目录，包含大量成熟 F2P／MMORPG 产品，并非独立游戏专属数据库。本报告只反映该目录的当前收录，不能外推为全部海外独立游戏市场。"),
        ("年度口径", f"趋势窗口为最近 {config.TREND_YEARS} 个自然年（{meta.get('analysis_trend_start_year', '')}–{meta.get('analysis_trend_end_year', '')}）；末年截至 {as_of}，为年内数据。目录是当前快照而非完整历史发行库，存在覆盖与幸存者偏差。"),
        ("硬件口径", "仅依据站点公开的最低配置，是非实测初筛。低配分层使用内存、存储硬门槛；CPU、显卡、操作系统保留原文供逐款复核，不能替代帧率测试。"),
        ("数据质量", f"当前上架 {total} 款，详情可用 {detail_total} 款；缺失与异常逐条登记在「异常清单」。原始 JSON、字段原值与历次采集批次保存在 SQLite 中，可追溯核查。"),
        ("来源署名", "数据来源：FreeToGame.com 公开 API。按其 API 文档要求，引用或分享时请保留对 FreeToGame.com 的署名和有效链接。"),
    ]
    r = section_row + 1
    for label, text in notes:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=13)
        cell = ws.cell(row=r, column=2, value=f"{label}｜{text}")
        cell.font = _font(9.8, False, TEXT)
        cell.alignment = _align("left", "center", wrap=True, indent=1)
        for j in range(2, 14):
            ws.cell(row=r, column=j).border = THIN_BOTTOM
        ws.row_dimensions[r].height = 35 if label not in ("样本范围", "年度口径", "硬件口径") else 42
        r += 1

    # 来源链接（活动超链接）
    ws.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=13)
    link_cell = ws.cell(row=r + 1, column=2, value="https://www.freetogame.com/  ·  API 文档：https://www.freetogame.com/api-doc")
    link_cell.hyperlink = config.BASE_URL
    link_cell.font = _font(9.5, False, LINK, underline="single")
    link_cell.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[r + 1].height = 24

    ws.print_area = f"A1:M{r + 1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    return ws


# ---------------------------------------------------------------------------
# 2 图表看板
# ---------------------------------------------------------------------------
def _sheet_chart_board(wb, meta):
    ws = wb.create_sheet("图表看板")
    ws.sheet_properties.tabColor = TEAL
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 82
    _set_widths(ws, [2.5] + [14] * 12)
    as_of = meta.get("analysis_as_of_date", "")

    for j in range(2, 14):
        ws.cell(row=2, column=j).fill = _fill(NAVY)
    ws.merge_cells("B2:M2")
    c = ws["B2"]
    c.value = "FreeToGame 市场研究｜图表看板"
    c.font = _font(21, True, WHITE)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[2].height = 39
    ws.merge_cells("B3:M3")
    c = ws["B3"]
    c.value = f"汇报用图｜数据截至 {as_of}（北京时间）｜共 7 张图，覆盖四项研究问题及硬件结构"
    c.font = _font(10.5, False, MUTED)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[3].height = 24

    images = [
        ("01_genre_counts.png", "B5"),
        ("02_developer_counts.png", "H5"),
        ("03_genre_trend.png", "B26"),
        ("04_genre_heatmap.png", "H26"),
        ("05_hardware_tiers.png", "B47"),
        ("06_low_spec_genres.png", "H47"),
        ("07_memory_by_genre.png", "B68"),
    ]
    from PIL import Image as PILImage

    for name, anchor in images:
        path = config.CHART_DIR / name
        if not path.exists():
            continue
        with PILImage.open(path) as pil:
            w, h = pil.size
        img = XLImage(str(path))
        img.width = 575
        img.height = int(575 * h / w)
        ws.add_image(img, anchor)

    ws.print_area = "A1:M89"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


# ---------------------------------------------------------------------------
# 3 游戏数据
# ---------------------------------------------------------------------------
def _sheet_games(wb, conn):
    ws = wb.create_sheet("游戏数据")
    ws.sheet_properties.tabColor = TEAL
    _page_header(
        ws, "清洗后的游戏主表",
        "一行一款当前上架游戏｜发行日期、平台、开发商标名、最低配置原值及派生字段｜可在表头筛选",
        24,
    )
    headers = [
        "游戏ID", "游戏名称", "游戏类型", "开发商(原始)", "开发商品牌", "发行商", "发行日期", "发行年份",
        "运行平台(原始)", "平台类型", "最低操作系统", "最低处理器", "最低内存(原文)", "最低内存(GB)",
        "最低显卡", "最低存储(原文)", "最低存储(GB)", "规格状态", "硬件适配分层", "游戏简介",
        "游玩/下载入口", "FreeToGame页面", "截图数量", "数据状态",
    ]
    widths = [8, 30, 15, 27, 26, 24, 12, 9, 27, 12, 25, 31, 19, 12, 32, 23, 12, 10, 13, 48, 42, 42, 9, 10]
    _set_widths(ws, widths)
    _table_header(ws, 4, headers)
    games = _get_dicts(conn, "games", "id")
    tier_font = {
        "低配优先": _font(10, True, TEAL), "低配可考虑": _font(10, True, BLUE),
        "高于低配": _font(10, False, CORAL), "待核实": _font(10, False, "9A6700"),
        "信息不足": _font(10, False, MUTED), "非PC游戏": _font(10, False, MUTED),
    }
    for i, g in enumerate(games, 1):
        r = 4 + i
        release = None
        if g["release_date"]:
            try:
                release = datetime.strptime(g["release_date"], "%Y-%m-%d").date()
            except ValueError:
                release = g["release_date"]
        row = [
            g["id"], g["title"], g["genre"], g["developer"], g["developer_brand"], g["publisher"],
            release, g["release_year"], g["platform_raw"], g["platform_type"], g["min_os"],
            g["min_processor"], g["min_memory_raw"], g["min_memory_gb"], g["min_graphics"],
            g["min_storage_raw"], g["min_storage_gb"], g["spec_status"], g["hardware_tier"],
            g["short_description"], g["game_url"], g["profile_url"], g["screenshot_count"],
            g["status"] or "未知（详情缺失）",
        ]
        for j, val in enumerate(row, 1):
            cell = ws.cell(row=r, column=j, value=val)
            if isinstance(val, str) and val.startswith("="):
                cell.data_type = "s"
            cell.font = _font(9.5)
            cell.alignment = _align("left" if j not in (1, 7, 8, 14, 17, 23) else "center", "center")
            if i % 2 == 1:
                cell.fill = _fill(ROW_ALT)
            cell.border = THIN_BOTTOM
        ws.cell(row=r, column=7).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=14).number_format = "0.000"
        ws.cell(row=r, column=17).number_format = "0.000"
        ws.cell(row=r, column=19).font = tier_font.get(g["hardware_tier"], _font(10))
        for col in (21, 22):
            value = row[col - 1]
            if value:
                cell = ws.cell(row=r, column=col)
                cell.hyperlink = value
                cell.font = _font(9.5, False, LINK, underline="single")
    last = 4 + len(games)
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:X{last}"
    ws.page_setup.orientation = "landscape"
    return ws


# ---------------------------------------------------------------------------
# 4 类型统计
# ---------------------------------------------------------------------------
def _sheet_genre(wb, conn, meta):
    ws = wb.create_sheet("类型统计")
    ws.sheet_properties.tabColor = BLUE
    _page_header(
        ws, "游戏类型数量（Q1）",
        f"当前上架 {conn.execute('SELECT COUNT(*) FROM games').fetchone()[0]} 款游戏｜占比为占全部游戏；完整类型列表见下表",
        5,
    )
    _set_widths(ws, [7, 25, 13, 11, 12])
    _table_header(ws, 4, ["排名", "游戏类型", "游戏数量", "占比", "累计占比"])
    rows = _get_dicts(conn, "analysis_genre", "game_count DESC, genre")
    cum = 0.0
    for i, r in enumerate(rows, 1):
        cum += r["share_pct"]
        rr = 4 + i
        vals = [i, r["genre"], r["game_count"], r["share_pct"], cum]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(10, i <= 3)
            c.alignment = _align("left" if j == 2 else "center", "center")
            c.border = THIN_BOTTOM
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
        ws.cell(row=rr, column=4).number_format = "0.0%"
        ws.cell(row=rr, column=5).number_format = "0.0%"
    last = 4 + len(rows)
    ws.auto_filter.ref = f"A4:E{last}"
    ws.freeze_panes = "A5"
    chart = _native_bar(
        ws, "G4", "游戏类型数量 Top 12", 3, 2, 5, min(16, last), width=17.5, height=11.3, color=TEAL,
    )
    return ws


# ---------------------------------------------------------------------------
# 5 开发商统计 + 6 开发商别名
# ---------------------------------------------------------------------------
def _sheet_developer(wb, conn):
    ws = wb.create_sheet("开发商统计")
    ws.sheet_properties.tabColor = BLUE
    rows = _get_dicts(conn, "analysis_developer", "game_count DESC, brand")
    total_assign = sum(r["game_count"] for r in rows)
    _page_header(
        ws, "开发商游戏数量（Q2 · 品牌归并口径）",
        f"同一游戏若有多个联合开发商则分别计入｜共 {total_assign} 个开发商-游戏归属｜别名规并及原始名称口径见「开发商别名」页",
        4,
    )
    _set_widths(ws, [7, 34, 13, 12])
    _table_header(ws, 4, ["排名", "开发商品牌", "游戏数量", "归属占比"])
    for i, r in enumerate(rows, 1):
        rr = 4 + i
        for j, val in enumerate([i, r["brand"], r["game_count"], r["share_pct"]], 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(10, i <= 3)
            c.alignment = _align("left" if j == 2 else "center", "center")
            c.border = THIN_BOTTOM
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
        ws.cell(row=rr, column=4).number_format = "0.0%"
    last = 4 + len(rows)
    ws.auto_filter.ref = f"A4:D{last}"
    ws.freeze_panes = "A5"
    _native_bar(ws, "F4", "开发商品牌游戏数量 Top 12", 3, 2, 5, min(16, last), width=18, height=11.5, color=BLUE)
    return ws


def _sheet_developer_alias(wb, conn):
    ws = wb.create_sheet("开发商别名")
    ws.sheet_properties.tabColor = "8E7DBE"
    aliases = _get_dicts(conn, "analysis_developer_alias", "game_count DESC, raw_name")
    raw_rows = _get_dicts(conn, "analysis_developer_raw", "game_count DESC, raw_name")
    changed = [r for r in aliases if r["mapping_type"] != "canonical"]
    _set_widths(ws, [34, 28, 11, 22, 28, 24])
    _page_header(
        ws, "开发商名称口径与别名归并记录",
        "Q2 主口径只合并明显同一开发商的别名与大小写变体；下表保留全部变更记录，便于审计或改用未归并口径",
        6,
    )
    _table_header(ws, 4, ["原始名称", "归并后品牌", "关联游戏数", "处理类型"])
    r = 5
    for item in changed:
        vals = [item["raw_name"], item["brand"], item["game_count"], item["mapping_type"]]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=val)
            c.font = _font(9.8)
            c.alignment = _align("left" if j in (1, 2, 4) else "center", "center")
            c.border = THIN_BOTTOM
            if r % 2 == 1:
                c.fill = _fill(ROW_ALT)
        r += 1
    ws.auto_filter.ref = f"A4:D{r - 1}"

    r += 1
    raw_top = raw_rows[:12]
    for j in range(1, 5):
        ws.cell(row=r, column=j).fill = _fill(NAVY)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(row=r, column=1, value="对照：完全按原始名称计数（不合并别名，仅拆联合开发并规范化空白）")
    c.font = _font(11, True, WHITE)
    c.alignment = _align("left", "center", indent=1)
    r += 1
    _table_header(ws, r, ["原始名称", "游戏数量", "备注", ""], height=26)
    r += 1
    for i, item in enumerate(raw_top, 1):
        vals = [item["raw_name"], item["game_count"], "未做品牌合并"]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=val)
            c.font = _font(9.8)
            c.alignment = _align("left" if j in (1, 3) else "center", "center")
            c.border = THIN_BOTTOM
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
        r += 1

    r += 1
    notes = [
        "处理顺序：先用逗号拆分联合开发（保留 Cygames, Inc. 这类公司后缀），再统一连续空白。",
        "品牌别名示例：NC=NCSOFT=NCSoft；Plarium=Plarium Games=Plarium Global Ltd；NetEase=NetEase Games；R2Games=R2 Games；Daybreak Game Company=Daybreak Games。",
        "未把母公司与独立子公司强行合并（如 Nexon 与 Neople、Nexon Games 分别列示）；因此这是保守口径，不是企业集团口径。",
        "全部原始开发商名称与归并结果保存在 SQLite 表 analysis_developer_alias 中；若需改口径，可修改 normalizers.py 后重跑 process/analyze/export。",
    ]
    for text in notes:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        c = ws.cell(row=r, column=1, value="• " + text)
        c.font = _font(9.6, False, TEXT)
        c.alignment = _align("left", "center", wrap=True, indent=1)
        ws.row_dimensions[r].height = 30 if len(text) < 70 else 42
        r += 1
    ws.freeze_panes = "A5"
    return ws


# ---------------------------------------------------------------------------
# 7 五年类型趋势
# ---------------------------------------------------------------------------
def _sheet_trend(wb, conn, meta):
    ws = wb.create_sheet("五年类型趋势")
    ws.sheet_properties.tabColor = GOLD
    years = [r["year"] for r in _get_dicts(conn, "analysis_year", "year")]
    year_map = {r["year"]: r["game_count"] for r in _get_dicts(conn, "analysis_year", "year")}
    trend = _get_dicts(conn, "analysis_trend_summary", "total_5y DESC, genre")
    all_genres = [r["genre"] for r in _get_dicts(conn, "analysis_genre", "game_count DESC, genre")]
    matrix = {g: {y: 0 for y in years} for g in all_genres}
    for r in _get_dicts(conn, "analysis_genre_year"):
        if r["genre"] in matrix and r["year"] in years:
            matrix[r["genre"]][r["year"]] = r["game_count"]
    top_n = min(config.TREND_TOP_N, len(trend))
    top = trend[:top_n]
    top_names = [r["genre"] for r in top]
    years_label = f"{min(years)}–{max(years)}" if years else ""
    start_year, end_year = (min(years), max(years)) if years else ("", "")
    as_of = meta.get("analysis_as_of_date", "")
    _page_header(
        ws, f"近五年各游戏类型发行数量变化（Q3）",
        f"窗口 {years_label}｜按 release_date 年份统计当前上架游戏｜* {end_year} 仅截至 {as_of}，为年内数据，不宜与完整年度直接比较",
        11,
    )
    _set_widths(ws, [23] + [11.5] * (top_n + 2) + [11.5, 11.5, 8, 8])
    # 上方：绘图数据（年份为行，类型为列）
    chart_headers = ["年份"] + [r["genre"] for r in top] + ["其他", "全年合计"]
    _table_header(ws, 4, chart_headers, height=31)
    for i, y in enumerate(years, 1):
        rr = 4 + i
        other = sum(matrix[g][y] for g in all_genres if g not in top_names)
        vals = [y] + [matrix[g][y] for g in top_names] + [other, year_map[y]]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(10, j == 1 or j == len(vals), NAVY if j != len(vals) else TEAL)
            c.alignment = _align("center", "center")
            c.border = THIN_BOTTOM
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
    for j in range(1, 2 + top_n + 2):
        ws.cell(row=4, column=j).fill = _fill(NAVY)
    ws.cell(row=4, column=2 + top_n).fill = _fill(TEAL)
    ws.cell(row=4, column=2 + top_n + 1).fill = _fill(TEAL)

    # 原生可编辑折线图
    ch = LineChart()
    ch.title = f"近五年重点类型发行数量（Top {top_n} + 其他）"
    ch.style = 12
    ch.y_axis.title = "发行数量（款）"
    ch.x_axis.title = "年份"
    ch.y_axis.delete = False
    ch.x_axis.delete = False
    ch.height = 10.8
    ch.width = 19.0
    data = Reference(ws, min_col=2, min_row=4, max_col=1 + len(top_names) + 1, max_row=4 + len(years))
    cats = Reference(ws, min_col=1, min_row=5, max_row=4 + len(years))
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    for i, series in enumerate(ch.series):
        _set_line_series(series, SERIES_COLORS[i % len(SERIES_COLORS)])
    ch.legend.position = "b"
    ws.add_chart(ch, f"{get_column_letter(len(chart_headers) + 3)}4")

    # 下方：全部类型 × 年份矩阵
    matrix_title_row = 4 + len(years) + 2
    for j in range(1, 11):
        ws.cell(row=matrix_title_row, column=j).fill = _fill(NAVY)
    ws.merge_cells(start_row=matrix_title_row, start_column=1, end_row=matrix_title_row, end_column=10)
    c = ws.cell(row=matrix_title_row, column=1, value="全部游戏类型 × 年份明细（款）｜按五年累计发行量降序")
    c.font = _font(11.5, True, WHITE)
    c.alignment = _align("left", "center", indent=1)
    header_row = matrix_title_row + 1
    _table_header(ws, header_row, ["游戏类型"] + [str(y) for y in years] + ["五年合计", "首末变化", "峰值年份", "峰值数量"], height=30)
    tr_map = {r["genre"]: r for r in trend}
    for i, g in enumerate(all_genres, 1):
        rr = header_row + i
        rinfo = tr_map.get(g, {})
        vals = [g] + [matrix[g][y] for y in years] + [
            sum(matrix[g][y] for y in years), rinfo.get("change_abs", ""), rinfo.get("peak_year", ""), rinfo.get("peak_count", ""),
        ]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(9.8, i <= top_n)
            c.alignment = _align("left" if j == 1 else "center", "center")
            c.border = THIN_BOTTOM
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
    total_row = header_row + len(all_genres) + 1
    totals = ["全年合计"] + [year_map[y] for y in years] + [sum(year_map.values()), "", "", ""]
    for j, val in enumerate(totals, 1):
        c = ws.cell(row=total_row, column=j, value=val)
        c.font = _font(10, True, NAVY)
        c.fill = _fill(LIGHT_TEAL)
        c.alignment = _align("left" if j == 1 else "center", "center")
        c.border = Border(top=Side(style="medium", color=TEAL), bottom=Side(style="medium", color=TEAL))
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A{header_row}:J{total_row - 1}"
    return ws


# ---------------------------------------------------------------------------
# 8 硬件适配总览 + 9 低配清单 + 10 类型硬件对比
# ---------------------------------------------------------------------------
def _sheet_hardware_overview(wb, conn, meta):
    ws = wb.create_sheet("硬件适配总览")
    ws.sheet_properties.tabColor = CORAL
    rows = _get_dicts(conn, "analysis_hardware_tiers", "rowid")
    order = {t: i for i, t in enumerate(["低配优先", "低配可考虑", "高于低配", "待核实", "信息不足", "非PC游戏"])}
    rows.sort(key=lambda r: order.get(r["tier"], 99))
    total = sum(r["game_count"] for r in rows)
    _page_header(
        ws, "PC 游戏低配置适配总览（Q4 方法）",
        f"全目录 {total} 款游戏分层｜“低配候选”仅指规格完整且内存/存储达到门槛的 PC 游戏，不等于实测流畅",
        4,
    )
    _set_widths(ws, [15, 11, 11, 70])
    _table_header(ws, 4, ["适配分层", "游戏数量", "占目录比例", "判定口径"], height=31)
    colors = {"低配优先": TEAL, "低配可考虑": BLUE, "高于低配": CORAL, "待核实": "9A6700", "信息不足": MUTED, "非PC游戏": MUTED}
    for i, r in enumerate(rows, 1):
        rr = 4 + i
        vals = [r["tier"], r["game_count"], r["share_pct"], TIER_DEF.get(r["tier"], "")]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(10, r["tier"] in ("低配优先", "低配可考虑"), colors.get(r["tier"], TEXT)) if j == 1 else _font(10)
            c.alignment = _align("left" if j in (1, 4) else "center", "center", wrap=(j == 4))
            c.border = THIN_BOTTOM
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
            if j == 1:
                c.fill = _fill({"低配优先": "E7F5F2", "低配可考虑": "EAF2F8", "高于低配": "FCEDE8", "待核实": LIGHT_GOLD}.get(r["tier"], LIGHT_BG))
        ws.cell(row=rr, column=3).number_format = "0.0%"
    last = 4 + len(rows)
    ws.auto_filter.ref = f"A4:D{last}"
    ws.freeze_panes = "A5"
    _native_bar(ws, "F4", "硬件适配分层（款）", 2, 1, 5, last, width=17.8, height=11.2, color=TEAL)

    r = last + 2
    notes = [
        ("分级参数", f"低配优先：内存 ≤ {config.LOW_SPEC_RAM_GB:g}GB 且存储 ≤ {config.LOW_SPEC_STORAGE_GB:g}GB；低配可考虑：内存 ≤ {config.RELAXED_RAM_GB:g}GB 且存储 ≤ {config.RELAXED_STORAGE_GB:g}GB；其余完整规格为高于低配。"),
        ("纳入条件", "仅 PC 客户端/双平台游戏参与自动分层；五项最低规格（OS、处理器、内存、显卡、存储）须齐全且非占位符；内存/存储须可解析、单一、无明显异常。"),
        ("不做什么", "不对 CPU、显卡型号做主观性能打分；不将最低配置当作推荐配置，也不保证现代系统兼容或实际帧率。详情见「低配游戏清单」及「数据质量与口径」。"),
    ]
    for label, text in notes:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        c = ws.cell(row=r, column=1, value=f"{label}｜{text}")
        c.font = _font(9.7, False, TEXT)
        c.alignment = _align("left", "center", wrap=True, indent=1)
        ws.row_dimensions[r].height = 33 if len(text) < 100 else 46
        r += 1
    return ws


def _sheet_low_spec(wb, conn, meta):
    ws = wb.create_sheet("低配游戏清单")
    ws.sheet_properties.tabColor = TEAL
    rows = _get_dicts(
        conn, "analysis_fit_low_spec",
        "CASE hardware_tier WHEN '低配优先' THEN 0 ELSE 1 END, min_memory_gb, min_storage_gb, title",
    )
    n_pri = sum(1 for r in rows if r["hardware_tier"] == "低配优先")
    n_con = len(rows) - n_pri
    _page_header(
        ws, "低配游戏初筛清单（Q4 明细）",
        f"低配优先 {n_pri} 款 + 低配可考虑 {n_con} 款 = {len(rows)} 款候选｜按分层、内存、存储升序｜CPU/显卡/OS 原文保留供人工复核，未做性能实测",
        13,
    )
    headers = [
        "适配分层", "游戏名称", "游戏类型", "发行日期", "开发商品牌", "最低操作系统", "最低处理器",
        "最低内存(原文)", "最低内存(GB)", "最低显卡", "最低存储(原文)", "最低存储(GB)", "FreeToGame页面",
    ]
    widths = [13, 30, 16, 12, 28, 27, 32, 21, 12, 35, 30, 12, 42]
    _set_widths(ws, widths)
    _table_header(ws, 4, headers, height=34)
    for i, r in enumerate(rows, 1):
        rr = 4 + i
        vals = [
            r["hardware_tier"], r["title"], r["genre"], r["release_date"], r["developer_brand"],
            r["min_os"], r["min_processor"], r["min_memory_raw"], r["min_memory_gb"], r["min_graphics"],
            r["min_storage_raw"], r["min_storage_gb"], r["profile_url"],
        ]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(9.3)
            c.alignment = _align("left" if j not in (1, 4, 9, 12) else "center", "center", wrap=(j in (6, 7, 10)))
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
            c.border = THIN_BOTTOM
        ws.cell(row=rr, column=1).font = _font(9.5, True, TEAL if r["hardware_tier"] == "低配优先" else BLUE)
        ws.cell(row=rr, column=9).number_format = "0.000"
        ws.cell(row=rr, column=12).number_format = "0.000"
        ws.cell(row=rr, column=13).hyperlink = r["profile_url"] if r["profile_url"] else None
        if r["profile_url"]:
            ws.cell(row=rr, column=13).font = _font(9.3, False, LINK, underline="single")
        # 规格原文是自由文本；按最长列估算换行高度，避免文字在行间重叠。
        max_lines = 1
        for col_idx, width in ((6, widths[5]), (7, widths[6]), (10, widths[9])):
            text_length = len(str(vals[col_idx - 1] or ""))
            chars_per_line = max(12, int(width * 1.05))
            max_lines = max(max_lines, math.ceil(text_length / chars_per_line))
        ws.row_dimensions[rr].height = max(21, max_lines * 12.6 + 4)
    ws.auto_filter.ref = f"A4:M{4 + len(rows)}"
    ws.freeze_panes = "C5"
    ws.page_setup.orientation = "landscape"
    return ws


def _sheet_hardware_by_genre(wb, conn):
    ws = wb.create_sheet("类型硬件对比")
    ws.sheet_properties.tabColor = CORAL
    rows = _get_dicts(
        conn, "analysis_hardware_by_genre",
        "median_memory_gb IS NULL, median_memory_gb DESC, genre",
    )
    _page_header(
        ws, "各游戏类型的最低硬件要求对比",
        "仅统计 PC 客户端/双平台游戏｜均值与中位数只使用单一、可解析且合理的内存/存储数值｜“低配候选”含优先与可考虑",
        9,
    )
    _set_widths(ws, [20, 10, 12, 13, 13, 14, 14, 11, 14])
    headers = ["游戏类型", "PC游戏数", "规格完整数", "内存有效样本", "平均内存(GB)", "中位内存(GB)", "中位存储(GB)", "低配优先", "低配候选合计"]
    _table_header(ws, 4, headers, height=34)
    for i, r in enumerate(rows, 1):
        rr = 4 + i
        vals = [r["genre"], r["pc_games"], r["complete_specs"], r["memory_samples"], r["avg_memory_gb"],
                r["median_memory_gb"], r["median_storage_gb"], r["low_spec_priority"], r["low_spec_candidates"]]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(10, i <= 3)
            c.alignment = _align("left" if j == 1 else "center", "center")
            c.border = THIN_BOTTOM
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
            if j in (5, 6, 7):
                c.number_format = "0.000"
    last = 4 + len(rows)
    ws.auto_filter.ref = f"A4:I{last}"
    ws.freeze_panes = "A5"
    note_row = last + 2
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=9)
    c = ws.cell(row=note_row, column=1, value="提示：部分类型内存样本量很小（见“内存有效样本”列），不宜据此比较类型间的硬件门槛。低配候选只按内存和存储筛出，CPU/显卡仍应逐款核对。")
    c.font = _font(9.5, False, MUTED)
    c.alignment = _align("left", "center", wrap=True, indent=1)
    ws.row_dimensions[note_row].height = 34
    return ws


# ---------------------------------------------------------------------------
# 11 原始数据 + 12 异常 + 13 数据质量 + 14 截图
# ---------------------------------------------------------------------------
def _sheet_raw(wb):
    ws = wb.create_sheet("原始数据")
    ws.sheet_properties.tabColor = "7B8794"
    if not config.RAW_CSV_PATH.exists():
        return ws
    with open(config.RAW_CSV_PATH, encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.reader(handle))
    if not rows:
        return ws
    header, data = rows[0], rows[1:]
    _page_header(
        ws, "原始数据（API 字段原值）",
        "目录字段 + 详情字段直接展开，不做单位换算、别名归并或清洗；缺失/异常也原样保留｜完整 JSON 见 data/raw 与 SQLite raw_games / raw_snapshots",
        len(header),
    )
    _table_header(ws, 4, header, height=34)
    widths = [7, 27, 14, 24, 23, 24, 11, 46, 38, 38, 40, 18, 15, 90, 23, 32, 20, 31, 25, 55, 21, 21, 14, 44]
    _set_widths(ws, widths[:len(header)])
    for i, row in enumerate(data, 1):
        rr = 4 + i
        for j, val in enumerate(row, 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(9)
            c.alignment = _align("left", "center")
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
            c.border = THIN_BOTTOM
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(header))}{4 + len(data)}"
    ws.page_setup.orientation = "landscape"
    return ws


def _sheet_anomalies(wb, conn):
    ws = wb.create_sheet("异常清单")
    ws.sheet_properties.tabColor = GOLD
    anomalies = _get_dicts(conn, "anomalies", "id")
    _page_header(
        ws, "数据异常与缺失清单",
        f"共 {len(anomalies)} 条记录（同一游戏可对应多条）｜类型：缺失 / 无效 / 多值歧义 / 可疑 / 脏格式 / 疑似重复｜原值及处理方式均可审计",
        8,
    )
    _set_widths(ws, [7, 9, 27, 29, 15, 36, 49, 48])
    _table_header(ws, 4, ["序号", "游戏ID", "游戏名称", "字段", "问题类型", "原始值", "问题描述", "处理方式"])
    for i, a in enumerate(anomalies, 1):
        rr = 4 + i
        vals = [i, a["game_id"], a["game_title"], a["field"], ISSUE_CN.get(a["issue_type"], a["issue_type"]),
                a["raw_value"], a["description"], a["handling"]]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(9.4)
            c.alignment = _align("left" if j >= 3 else "center", "top", wrap=(j in (6, 7, 8)))
            c.border = THIN_BOTTOM
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
        issue_color = {"缺失": MUTED, "无法解析/非法": CORAL, "多值歧义": "9A6700", "可疑": CORAL, "格式脏数据": BLUE, "疑似重复": "7C6BB0"}.get(ISSUE_CN.get(a["issue_type"], ""), TEXT)
        ws.cell(row=rr, column=5).font = _font(9.4, True, issue_color)
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:H{4 + len(anomalies)}"
    ws.page_setup.orientation = "landscape"
    return ws


def _sheet_quality(wb, conn, meta):
    ws = wb.create_sheet("数据质量与口径")
    ws.sheet_properties.tabColor = "7B8794"
    _page_header(
        ws, "数据质量、统计口径与局限",
        "用于快速理解数据来源、覆盖率、异常处理和分析边界｜所有原始响应均保留在 data/raw 与 SQLite",
        7,
    )
    _set_widths(ws, [31, 20, 22, 24, 22, 22, 24])
    games = conn.execute("SELECT COUNT(*) FROM games").fetchone()[0]
    detail = conn.execute("SELECT COUNT(*) FROM raw_games WHERE is_active=1 AND detail_json IS NOT NULL").fetchone()[0]
    fresh = conn.execute("SELECT COUNT(*) FROM raw_games WHERE is_active=1 AND detail_json IS NOT NULL AND detail_stale=0").fetchone()[0]
    failed = conn.execute("SELECT COUNT(*) FROM raw_games WHERE is_active=1 AND detail_status='failed'").fetchone()[0]
    shots = conn.execute("SELECT COUNT(*) FROM screenshots").fetchone()[0]
    anom_n = conn.execute("SELECT COUNT(*) FROM anomalies").fetchone()[0]
    runs = conn.execute("SELECT COUNT(*) FROM collection_runs").fetchone()[0]
    snapshot_dt = _as_beijing(meta.get("last_collect_at"))
    raw_count = conn.execute("SELECT COUNT(*) FROM raw_games").fetchone()[0]

    r = 4
    def section(title):
        nonlocal r
        for j in range(1, 8):
            ws.cell(row=r, column=j).fill = _fill(NAVY)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        c = ws.cell(row=r, column=1, value=title)
        c.font = _font(11.5, True, WHITE)
        c.alignment = _align("left", "center", indent=1)
        ws.row_dimensions[r].height = 26
        r += 1

    def kv_table(pairs, headers=("指标", "数值", "说明")):
        nonlocal r
        _table_header(ws, r, [headers[0], headers[1], headers[2], "", "", "", ""], height=25)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
        r += 1
        for i, (k, v, note) in enumerate(pairs):
            for j, val in enumerate([k, v, note], 1):
                c = ws.cell(row=r, column=j, value=val)
                c.font = _font(9.7, j == 1)
                c.alignment = _align("left", "center")
                if i % 2 == 0:
                    c.fill = _fill(ROW_ALT)
                c.border = THIN_BOTTOM
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
            r += 1
        r += 1

    section("一、采集快照与完整性")
    kv_table([
        ("数据来源", "FreeToGame 公开 API", "/api/games 目录；/api/game?id={id} 详情；无需登录/API Key"),
        ("最近采集完成时间（北京时间）", snapshot_dt.strftime("%Y-%m-%d %H:%M:%S"), "UTC 元数据见 SQLite meta.last_collect_at"),
        ("采集运行批次", f"第 {runs} 次；最近 run_id={meta.get('last_run_id', '')}", "历史响应按批次保存在 raw_snapshots，支持纵向复用"),
        ("当前上架游戏", games, f"raw_games 当前/历史共 {raw_count} 行；下架项标记 is_active=0 且不计入当前分析"),
        ("详情可用", detail, f"其中最新详情 {fresh} 款；接口失败 {failed} 款（保留目录字段并登记异常）"),
        ("有效截图", shots, "来自详情 screenshots；见「截图明细」"),
        ("异常/缺失记录", anom_n, "逐条见「异常清单」；同一游戏可有多条，不等于受影响游戏数"),
    ])

    section("二、关键字段覆盖（当前上架游戏）")
    fields = [
        ("developer", "开发商原始名称"), ("publisher", "发行商"), ("release_date", "发行日期"),
        ("min_os", "最低操作系统"), ("min_processor", "最低处理器"), ("min_memory_gb", "最低内存数值"),
        ("min_graphics", "最低显卡"), ("min_storage_gb", "最低存储数值"),
    ]
    header_row = r
    _table_header(ws, header_row, ["字段", "业务含义", "有效记录数", "覆盖率", "", "", ""], height=25)
    ws.merge_cells(start_row=header_row, start_column=4, end_row=header_row, end_column=7)
    r += 1
    for i, (col, label) in enumerate(fields):
        valid = conn.execute(f"SELECT COUNT(*) FROM games WHERE {col} IS NOT NULL AND TRIM(CAST({col} AS TEXT)) != ''").fetchone()[0]
        vals = [col, label, valid, valid / games if games else 0]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=val)
            c.font = _font(9.7)
            c.alignment = _align("left" if j <= 2 else "center", "center")
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
            c.border = THIN_BOTTOM
        ws.cell(row=r, column=4).number_format = "0.0%"
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        r += 1
    r += 1

    section("三、异常类型分布")
    issue_rows = conn.execute("SELECT issue_type, COUNT(*) AS n FROM anomalies GROUP BY issue_type ORDER BY n DESC").fetchall()
    header_row = r
    _table_header(ws, header_row, ["问题类型", "记录数", "说明", "", "", "", ""], height=25)
    ws.merge_cells(start_row=header_row, start_column=3, end_row=header_row, end_column=7)
    r += 1
    issue_note = {
        "missing": "字段为空或整个详情/系统要求不可得", "invalid": "占位符、无法解析或无法识别",
        "ambiguous": "同一文本有多个替代数值；保守取最大值，但不参与低配自动分层",
        "suspicious": "明显不合常理/过于极端的数值（例如 2MB 内存）", "dirty": "多余空白等格式问题",
        "duplicate": "同名同平台但不同 ID，仅登记，不擅自合并",
    }
    for i, (issue, n) in enumerate(issue_rows):
        vals = [ISSUE_CN.get(issue, issue), n, issue_note.get(issue, "")]
        for j, val in enumerate(vals, 1):
            c = ws.cell(row=r, column=j, value=val)
            c.font = _font(9.7)
            c.alignment = _align("left" if j != 2 else "center", "center")
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
            c.border = THIN_BOTTOM
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
        r += 1
    r += 1

    section("四、核心口径与局限")
    caveats = [
        "来源与代表性：FreeToGame 是免费游戏目录，含成熟 F2P/MMORPG，并非独立游戏专门库；样本为当前上架快照，不是完整历史发行库，存在覆盖偏差和幸存者偏差。",
        "游戏类型：按 genre 原标签计数，仅清理首尾/连续空白，不合并近义标签（如 RPG / ARPG / Action RPG）。",
        "开发商：主口径为品牌归并（同一游戏多开发商分别计入）；这是保守的品牌口径，不是企业集团/子公司合并口径。原始名称对照与全部别名映射均已保留。",
        "五年趋势：最近 5 个自然年（含快照年）；按 release_date 的年份归入；快照年只有截至采集日的年内数据，不能与完整年度直接比较。",
        "内存/存储换算：从原始自由文本提取数值；MB÷1024、TB×1024；多个不同数值按最大值保守记录并标为“多值歧义”；可疑值不参与低配自动分层/类型均值。",
        "低配初筛：只使用内存/存储硬门槛，需要五项规格齐全；CPU/显卡/操作系统原文逐款列示，未做跑分或实测。最低配置不等于推荐配置，也不保证现代系统可运行。",
        "重试与异常：失败的详情接口每次运行自动重试；持续失败不会阻塞其他记录，缺详情游戏在基础统计中保留目录记录，在硬件分析中按信息不足处理。",
    ]
    for i, text in enumerate(caveats, 1):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        c = ws.cell(row=r, column=1, value=f"{i}. {text}")
        c.font = _font(9.6, False, TEXT)
        c.alignment = _align("left", "center", wrap=True, indent=1)
        ws.row_dimensions[r].height = 38 if len(text) < 95 else 48
        r += 1
    return ws


def _sheet_screenshots(wb, conn):
    ws = wb.create_sheet("截图明细")
    ws.sheet_properties.tabColor = "7B8794"
    rows = conn.execute(
        "SELECT s.game_id, g.title, s.screenshot_id, s.image_url FROM screenshots s "
        "LEFT JOIN games g ON g.id=s.game_id ORDER BY s.game_id, s.screenshot_id"
    ).fetchall()
    _page_header(ws, "游戏截图地址明细", f"共 {len(rows)} 张截图｜保留源图片链接供核查与素材追踪", 4)
    _set_widths(ws, [9, 32, 10, 92])
    _table_header(ws, 4, ["游戏ID", "游戏名称", "截图ID", "截图地址"])
    for i, (gid, title, sid, url) in enumerate(rows, 1):
        rr = 4 + i
        for j, val in enumerate([gid, title, sid, url], 1):
            c = ws.cell(row=rr, column=j, value=val)
            c.font = _font(9.5)
            c.alignment = _align("left" if j in (2, 4) else "center", "center")
            c.border = THIN_BOTTOM
            if i % 2 == 0:
                c.fill = _fill(ROW_ALT)
        if url:
            ws.cell(row=rr, column=4).hyperlink = url
            ws.cell(row=rr, column=4).font = _font(9.3, False, LINK, underline="single")
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:D{4 + len(rows)}"
    return ws


# ---------------------------------------------------------------------------
# 导出入口
# ---------------------------------------------------------------------------
def export_anomalies_csv():
    conn = collector.connect()
    anomalies = _get_dicts(conn, "anomalies", "id")
    conn.close()
    with open(config.ANOMALIES_CSV_PATH, "w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["序号", "游戏ID", "游戏名称", "字段", "问题类型", "原始值", "问题描述", "处理方式"])
        for i, a in enumerate(anomalies, 1):
            writer.writerow([i, a["game_id"], a["game_title"], a["field"], ISSUE_CN.get(a["issue_type"], a["issue_type"]),
                             a["raw_value"], a["description"], a["handling"]])
    print(f"异常清单已导出：{config.ANOMALIES_CSV_PATH}（{len(anomalies)} 条）")
    return config.ANOMALIES_CSV_PATH


def export_excel():
    conn = collector.connect()
    meta = _meta(conn)
    wb = Workbook()
    wb.properties.title = "FreeToGame 海外免费游戏市场研究"
    wb.properties.subject = "FreeToGame 公开目录的采集、清洗、分析与硬件适配初筛"
    wb.properties.creator = "FreeToGame Research Collector"
    wb.properties.description = "Data source: https://www.freetogame.com/ ; see README for method and attribution."

    _sheet_summary(wb, conn, meta)
    _sheet_chart_board(wb, meta)
    _sheet_games(wb, conn)
    _sheet_genre(wb, conn, meta)
    _sheet_developer(wb, conn)
    _sheet_developer_alias(wb, conn)
    _sheet_trend(wb, conn, meta)
    _sheet_hardware_overview(wb, conn, meta)
    _sheet_low_spec(wb, conn, meta)
    _sheet_hardware_by_genre(wb, conn)
    _sheet_raw(wb)
    _sheet_anomalies(wb, conn)
    _sheet_quality(wb, conn, meta)
    _sheet_screenshots(wb, conn)

    conn.close()
    wb.active = 0
    wb.save(config.XLSX_PATH)
    print(f"Excel 已导出：{config.XLSX_PATH}")
    return config.XLSX_PATH


# ---------------------------------------------------------------------------
# 单文件 HTML 报告
# ---------------------------------------------------------------------------
def _image_data(name):
    path = config.CHART_DIR / name
    if not path.exists():
        return ""
    return "data:image/png;base64," + base64.b64encode(path.read_bytes()).decode("ascii")


def export_report():
    conn = collector.connect()
    meta = _meta(conn)
    answers = _get_dicts(conn, "analysis_answers", "key")
    genres = _get_dicts(conn, "analysis_genre", "game_count DESC, genre")
    brands = _get_dicts(conn, "analysis_developer", "game_count DESC, brand")
    years = _get_dicts(conn, "analysis_year", "year")
    tiers = _get_dicts(conn, "analysis_hardware_tiers", "rowid")
    total = conn.execute("SELECT COUNT(*) FROM games").fetchone()[0]
    detail = conn.execute("SELECT COUNT(*) FROM raw_games WHERE is_active=1 AND detail_json IS NOT NULL").fetchone()[0]
    anomaly_n = conn.execute("SELECT COUNT(*) FROM anomalies").fetchone()[0]
    low = conn.execute("SELECT COUNT(*) FROM analysis_fit_low_spec").fetchone()[0]
    conn.close()
    as_of = meta.get("analysis_as_of_date", "")
    snapshot_dt = _as_beijing(meta.get("last_collect_at"))
    esc = lambda x: html.escape(str(x))

    def img(name, alt):
        data = _image_data(name)
        return f'<figure><img src="{data}" alt="{esc(alt)}"><figcaption>{esc(alt)}</figcaption></figure>' if data else ""

    def table(headers, rows, cls="data"):
        th = "".join(f"<th>{esc(h)}</th>" for h in headers)
        tb = "".join("<tr>" + "".join(f"<td>{esc(v)}</td>" for v in row) + "</tr>" for row in rows)
        return f'<div class="table-wrap"><table class="{cls}"><thead><tr>{th}</tr></thead><tbody>{tb}</tbody></table></div>'

    q_cards = []
    for i, a in enumerate(answers, 1):
        q_cards.append(f'''<article class="finding"><div class="qnum">Q{i}</div><div><h3>{esc(a["question"])}</h3><p>{esc(a["answer"])}</p><details><summary>口径与说明</summary><p>{esc(a["detail"])}</p></details></div></article>''')

    primary_brand_rows = [(i + 1, r["brand"], r["game_count"], f"{r['share_pct'] * 100:.1f}%") for i, r in enumerate(brands[:15])]
    genre_rows = [(i + 1, r["genre"], r["game_count"], f"{r['share_pct'] * 100:.1f}%") for i, r in enumerate(genres)]
    year_headers = "".join(
        f"<th>{r['year']} 年{'*' if r['is_partial'] else ''}</th>" for r in years
    )
    year_counts = "".join(f"<td>{r['game_count']}</td>" for r in years)

    doc = f'''<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>FreeToGame 海外免费游戏市场研究</title>
<style>
:root{{--navy:#17324D;--teal:#2A9D8F;--gold:#E9C46A;--coral:#E76F51;--ink:#1F2937;--muted:#64748B;--line:#DDE5ED;--bg:#F2F6F9;}}
*{{box-sizing:border-box}} body{{margin:0;background:var(--bg);color:var(--ink);font:15px/1.7 "Microsoft YaHei","Segoe UI",sans-serif}}
.wrap{{max-width:1180px;margin:0 auto;padding:32px 24px 56px}}
header{{background:linear-gradient(125deg,#10283E 0%,var(--navy) 55%,#245A77 100%);color:white;border-radius:18px;padding:38px 42px;margin-bottom:24px}}
.eyebrow{{font-size:12px;letter-spacing:.16em;color:#9FDED6;font-weight:700}} h1{{font-size:34px;line-height:1.25;margin:10px 0 8px}} header p{{color:#D8E6F2;margin:6px 0 0}}
.kpis{{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin:18px 0 22px}} .kpi{{background:#fff;border:1px solid var(--line);border-radius:14px;padding:16px 20px}} .kpi b{{display:block;font-size:30px;color:var(--navy);line-height:1.3}} .kpi small{{color:var(--muted)}}
h2{{font-size:22px;margin:32px 0 14px;color:var(--navy);padding-left:12px;border-left:5px solid var(--teal)}} h3{{margin:0 0 6px;font-size:17px}}
.finding{{display:grid;grid-template-columns:52px 1fr;gap:16px;background:white;border:1px solid var(--line);border-radius:14px;padding:18px 22px;margin:12px 0}}
.qnum{{width:44px;height:44px;border-radius:12px;background:var(--navy);color:white;display:flex;align-items:center;justify-content:center;font-weight:800}} .finding p{{margin:4px 0}} details{{color:var(--muted);font-size:13px}} summary{{cursor:pointer;color:var(--teal);font-weight:600}}
figure{{margin:18px 0;background:white;border:1px solid var(--line);border-radius:14px;padding:12px}} figure img{{width:100%;display:block;border-radius:8px}} figcaption{{font-size:12px;color:var(--muted);padding:6px 4px 0}}
.table-wrap{{overflow-x:auto;background:white;border:1px solid var(--line);border-radius:12px}} table{{width:100%;border-collapse:collapse;font-size:13px}} th{{background:var(--navy);color:white;text-align:left;padding:9px 12px;white-space:nowrap}} td{{padding:7px 12px;border-bottom:1px solid var(--line)}} tr:nth-child(even) td{{background:#F8FAFC}}
.two{{display:grid;grid-template-columns:1fr 1fr;gap:18px}} .note{{background:#FFF7E5;border-left:4px solid var(--gold);padding:14px 18px;border-radius:0 10px 10px 0;font-size:13px;color:#5B4A1A}}
footer{{margin-top:32px;color:var(--muted);font-size:12px}} a{{color:#0A66A3}} @media(max-width:800px){{.kpis{{grid-template-columns:1fr 1fr}}.two{{grid-template-columns:1fr}}header{{padding:26px 24px}}h1{{font-size:26px}}}}
</style></head><body><div class="wrap">
<header><div class="eyebrow">FREETOGAME · MARKET RESEARCH SNAPSHOT</div><h1>海外免费游戏市场研究</h1><p>FreeToGame 当前上架目录的类型结构、开发商集中度、近五年发行变化与低配机会</p><p>数据截至 {esc(as_of)}（北京时间） · 来源：<a style="color:#9FDED6" href="https://www.freetogame.com/">FreeToGame.com</a></p></header>
<div class="kpis"><div class="kpi"><b>{total}</b><small>当前上架游戏</small></div><div class="kpi"><b>{len(genres)}</b><small>游戏类型</small></div><div class="kpi"><b>{len(brands)}</b><small>开发商品牌（归并口径）</small></div><div class="kpi"><b>{low}</b><small>低配候选游戏</small></div></div>
<div class="note"><b>先看边界：</b>FreeToGame 是免费游戏目录，包含成熟 F2P／MMORPG 产品，并非独立游戏专属数据库。以下结论只描述该站点当前上架样本，不代表全部海外独立游戏市场；年度数量是当前收录的回溯分布，存在覆盖与幸存者偏差。低配分级为依据公开最低内存/存储门槛的初筛，不是实测。</div>
<h2>四个研究问题 · 直接回答</h2>{''.join(q_cards)}
<h2>游戏类型与开发商结构</h2>{img("01_genre_counts.png", "图1 游戏类型数量 Top 12")}
<div class="two"><div>{table(["排名", "游戏类型", "游戏数", "占比"], genre_rows)}</div><div>{img("02_developer_counts.png", "图2 开发商品牌游戏数量 Top 12")}{table(["排名", "开发商品牌", "游戏数", "归属占比"], primary_brand_rows)}</div></div>
<h2>最近五年 · 各类型发行变化</h2><div class="table-wrap"><table><thead><tr><th>年度发行总量</th>{year_headers}</tr></thead><tbody><tr><td>游戏数（款）</td>{year_counts}</tr></tbody></table></div>
{img("03_genre_trend.png", "图3 近五年重点类型发行数量变化")}{img("04_genre_heatmap.png", "图4 近五年游戏类型 × 年份发行热力图 Top 10")}
<h2>硬件配置与低配机会</h2><div class="kpis"><div class="kpi"><b>{next((r["game_count"] for r in tiers if r["tier"]=="低配优先"), 0)}</b><small>低配优先（规格完整，内存≤{config.LOW_SPEC_RAM_GB:g}GB、存储≤{config.LOW_SPEC_STORAGE_GB:g}GB）</small></div><div class="kpi"><b>{next((r["game_count"] for r in tiers if r["tier"]=="低配可考虑"), 0)}</b><small>低配可考虑（≤{config.RELAXED_RAM_GB:g}GB / ≤{config.RELAXED_STORAGE_GB:g}GB）</small></div><div class="kpi"><b>{low}</b><small>低配候选合计</small></div><div class="kpi"><b>{next((r["game_count"] for r in tiers if r["tier"]=="信息不足"), 0)}</b><small>硬件信息不足的 PC 游戏</small></div></div>
{img("05_hardware_tiers.png", "图5 PC 游戏低配置适配分层")}{img("06_low_spec_genres.png", "图6 低配候选游戏集中在哪些类型")}{img("07_memory_by_genre.png", "图7 各游戏类型的最低内存要求中位数")}
<h2>数据质量与复用</h2><p>当前上架 {total} 款，成功取得详情 {detail} 款，异常/缺失记录 {anomaly_n} 条。全部目录与详情原始 JSON、按采集批次保存的历史快照、清洗表、分析表均保存在 SQLite 数据库；研究同事可直接使用配套 Excel 的「研究摘要」「图表看板」「游戏数据」「低配游戏清单」「原始数据」「异常清单」等页签。</p>
<div class="note"><b>来源署名：</b>数据来自 <a href="https://www.freetogame.com/">FreeToGame.com</a> 公开 API（<a href="https://www.freetogame.com/api-doc">API 文档</a>）。按其 API 文档要求，引用或分享时请保留对 FreeToGame.com 的署名和有效链接。</div>
<footer>报告生成：{datetime.now().strftime("%Y-%m-%d %H:%M")}｜快照：{esc(snapshot_dt.strftime("%Y-%m-%d %H:%M:%S"))}（北京时间）｜由可重复运行的 FreeToGame 数据采集工具生成</footer>
</div></body></html>'''
    config.REPORT_PATH.write_text(doc, encoding="utf-8")
    print(f"HTML 报告已导出：{config.REPORT_PATH}")
    return config.REPORT_PATH


def export_all():
    export_anomalies_csv()
    export_excel()
    export_report()


if __name__ == "__main__":
    export_all()
