"""生成人工抽样核验工作底稿（Excel）与抽样清单（JSON）。

默认：按硬件适配分层抽取 80 款随机样本；完整纳入高风险项
（详情接口失败 + 多值歧义/可疑值/格式脏数据）。固定随机种子，可复现。

用法（在 freetogame/ 目录）：
  python make_qa_sample.py
  python make_qa_sample.py --size 30 --seed 20261223 --force
  python make_qa_sample.py --size 200 --seed 20261223 --force

注意：工作底稿一旦分发并开始人工填写，不要覆盖原文件。脚本默认拒绝覆盖已存在文件；
重新抽样请用 --output 指定新文件，或在归档旧文件后显式使用 --force。
"""
import argparse
import hashlib
import json
import math
import random
import sqlite3
import sys
from collections import Counter, OrderedDict
from datetime import datetime, timedelta, timezone
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import config

FONT_NAME = "Microsoft YaHei"
NAVY = "17324D"
TEAL = "2A9D8F"
BLUE = "2E6F95"
GOLD = "C7921B"
CORAL = "C94C32"
MUTED = "64748B"
TEXT = "1F2937"
WHITE = "FFFFFF"
BORDER_COLOR = "D9E2EC"
ROW_ALT = "F8FAFC"
LIGHT_BLUE = "EAF2F8"
LIGHT_TEAL = "E3F4F0"
LIGHT_GOLD = "FFF4D6"
LIGHT_CORAL = "FCE8E2"

DEFAULT_SIZE = 80
DEFAULT_SEED = 20261223
DEFAULT_OUTPUT = config.OUTPUT_DIR / "freetogame_manual_verification.xlsx"
DEFAULT_MANIFEST = config.OUTPUT_DIR / "manual_verification_manifest.json"
TIER_ORDER = ["低配优先", "低配可考虑", "高于低配", "待核实", "信息不足", "非PC游戏"]
DETAIL_LABEL = {"ok": "详情成功", "failed": "详情接口失败", None: "未采集", "": "未采集"}
ISSUE_LABEL = {"ambiguous": "多值歧义", "suspicious": "可疑值", "dirty": "格式脏数据"}
FIELD_LABEL = {
    "min_memory": "最低内存", "min_storage": "最低存储", "genre": "游戏类型",
    "min_os": "最低操作系统", "min_processor": "最低处理器", "min_graphics": "最低显卡",
}


# ---------------------------------------------------------------------------
# 样式
# ---------------------------------------------------------------------------
def _fill(color):
    return PatternFill("solid", fgColor=color)


def _font(size=10, bold=False, color=TEXT, italic=False, underline=None):
    return Font(name=FONT_NAME, size=size, bold=bold, color=color, italic=italic, underline=underline)


def _align(horizontal="left", vertical="center", wrap=False, indent=0):
    return Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap, indent=indent)


def _header(ws, title, subtitle, ncols):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 92
    for j in range(1, ncols + 1):
        ws.cell(row=1, column=j).fill = _fill(NAVY)
        ws.cell(row=2, column=j).fill = _fill(LIGHT_BLUE)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c = ws.cell(row=1, column=1, value=title)
    c.font = _font(18, True, WHITE)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[1].height = 36
    c = ws.cell(row=2, column=1, value=subtitle)
    c.font = _font(9.8, False, MUTED)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[2].height = 25
    ws.row_dimensions[3].height = 6


def _table_header(ws, row, headers, height=33):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=j, value=h)
        c.font = _font(9.6, True, WHITE)
        c.fill = _fill(NAVY)
        c.alignment = _align("center", "center", wrap=True)
        c.border = Border(bottom=Side(style="medium", color=TEAL))
    ws.row_dimensions[row].height = height


def _widths(ws, values):
    for j, w in enumerate(values, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _body_cell(ws, r, c, value, *, alt=False, font=None, wrap=False, h="left", fill=None, fmt=None, formula=False):
    cell = ws.cell(row=r, column=c, value=value)
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "f" if formula else "s"
    cell.font = font or _font(9.4)
    cell.alignment = _align(h, "center", wrap=wrap)
    cell.border = Border(bottom=Side(style="thin", color=BORDER_COLOR))
    if fill is not None:
        cell.fill = _fill(fill)
    elif alt:
        cell.fill = _fill(ROW_ALT)
    if fmt:
        cell.number_format = fmt
    return cell


def _dv(ws, options, ranges, title, prompt):
    formula = '"' + ",".join(options) + '"'
    dv = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=False)
    dv.errorTitle = "录入值不在允许范围"
    dv.error = "请从下拉列表选择：" + " / ".join(options)
    dv.showErrorMessage = True
    dv.promptTitle = title
    dv.prompt = prompt
    dv.showInputMessage = True
    ws.add_data_validation(dv)
    for rng in ranges:
        dv.add(rng)
    return dv


def _color_results(ws, rng, mapping):
    for text, color in mapping.items():
        # FormulaRule 的公式返回布尔值；用 EXACT 保证中文精确匹配。
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'EXACT(A1,"{text}")'.replace("A1", rng.split(":")[0].replace("$", ""))],
                        fill=_fill(color), font=_font(9.4, True, TEXT), stopIfTrue=False),
        )


def _sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


# ---------------------------------------------------------------------------
# 抽样
# ---------------------------------------------------------------------------
def allocate_largest_remainder(counts, size):
    """按总体规模比例分配整数样本量：先取整，再按余数从大到小补足。"""
    total = sum(counts.values())
    if not 0 < size <= total:
        raise ValueError(f"样本量必须在 1..{total} 之间")
    quotas = OrderedDict((k, size * counts[k] / total) for k in counts)
    alloc = OrderedDict((k, math.floor(v)) for k, v in quotas.items())
    remain = size - sum(alloc.values())
    order = sorted(counts, key=lambda k: (-(quotas[k] - alloc[k]), TIER_ORDER.index(k)))
    for key in order[:remain]:
        alloc[key] += 1
    return alloc, quotas


def load_frame(conn):
    conn.row_factory = sqlite3.Row
    rows = conn.execute(
        """
        SELECT g.*, r.detail_status, r.detail_error, r.detail_fetched_at
        FROM games g JOIN raw_games r ON r.id = g.id
        WHERE r.is_active = 1
        ORDER BY g.id
        """
    ).fetchall()
    return [dict(r) for r in rows]


def build_sample(frame, size, seed):
    counts = OrderedDict()
    for tier in TIER_ORDER:
        n = sum(1 for g in frame if g["hardware_tier"] == tier)
        if n:
            counts[tier] = n
    assert sum(counts.values()) == len(frame)
    alloc, quotas = allocate_largest_remainder(counts, size)
    selected = []
    for tier in TIER_ORDER:
        ids = sorted(g["id"] for g in frame if g["hardware_tier"] == tier)
        k = alloc.get(tier, 0)
        rng = random.Random(f"{seed}|{tier}")
        picked = sorted(rng.sample(ids, k))
        selected.extend(picked)
    # 统一按 分层顺序 + ID 编号，便于人工按种类检查；抽样结果本身由固定种子决定。
    by_id = {g["id"]: g for g in frame}
    selected = sorted(selected, key=lambda gid: (TIER_ORDER.index(by_id[gid]["hardware_tier"]), gid))
    sample = []
    for i, gid in enumerate(selected, 1):
        g = by_id[gid]
        sample.append({**g, "sample_no": f"R-{i:03d}"})
    return sample, counts, alloc, quotas


def build_risks(conn, frame, sample):
    by_id = {g["id"]: g for g in frame}
    rmap = {g["id"]: g["sample_no"] for g in sample}
    conn.row_factory = sqlite3.Row
    anomalies = [dict(r) for r in conn.execute(
        "SELECT * FROM anomalies WHERE issue_type IN ('ambiguous','suspicious','dirty') ORDER BY game_id, id"
    )]
    risks = []
    for g in frame:
        if g["detail_status"] == "failed":
            risks.append({
                "kind": "详情接口失败", "game_id": g["id"], "title": g["title"],
                "raw_value": g["detail_error"] or "HTTP 500（详情接口）",
                "handling": "仅保留目录基础字段；简介全文、最低系统要求、截图置空；登记 detail missing；硬件分层=信息不足",
                "check": "重抓是否仍失败？详情是否未被编造？目录字段是否进入清洗表？异常已登记？硬件未纳入候选？",
                "evidence": "无详情快照；目录项见 data/raw/games_list.json",
                "overlap": rmap.get(g["id"], "—"), "url": g["profile_url"], "sort": (0, g["id"], 0),
            })
    for a in anomalies:
        gid = a["game_id"]
        field_label = FIELD_LABEL.get(a["field"], a["field"])
        kind = f"{ISSUE_LABEL.get(a['issue_type'], a['issue_type'])}·{field_label}"
        check_map = {
            "ambiguous": "原文是否确含多个不同数值？是否保守取最大值记录？是否明确排除在低配自动分层与类型均值之外？",
            "suspicious": "原文是否确为明显异常值？是否标可疑并排除在低配自动分层/类型均值之外？原值是否保留？",
            "dirty": "原始值是否确有多余空白？清洗后的值是否规范化且已登记异常？",
        }
        risks.append({
            "kind": kind, "game_id": gid, "title": a["game_title"], "raw_value": a["raw_value"],
            "handling": a["handling"], "check": check_map.get(a["issue_type"], "原文、处理方式与异常记录是否一致？"),
            "evidence": f"data/raw/details/{gid}.json（对应字段原值）",
            "overlap": rmap.get(gid, "—"), "url": by_id[gid]["profile_url"], "sort": (1, gid, a["id"]),
        })
    risks.sort(key=lambda r: r["sort"])
    for i, r in enumerate(risks, 1):
        r["risk_no"] = f"T-{i:03d}"
    return risks, anomalies


# ---------------------------------------------------------------------------
# 工作表
# ---------------------------------------------------------------------------
def _instructions(wb, meta):
    ws = wb.active
    ws.title = "使用说明"
    ws.sheet_properties.tabColor = NAVY
    _widths(ws, [2.8] + [15] * 8)
    for j in range(2, 10):
        ws.cell(row=2, column=j).fill = _fill(NAVY)
    ws.merge_cells("B2:I2")
    c = ws["B2"]
    c.value = "FreeToGame 人工抽样核验工作底稿"
    c.font = _font(22, True, WHITE)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[2].height = 39
    ws.merge_cells("B3:I3")
    c = ws["B3"]
    c.value = f"快照：{meta['as_of_date']}｜当前上架 {meta['total']} 款｜本文件只生成抽样清单和录入模板，人工结论尚未填写"
    c.font = _font(10.2, False, MUTED)
    c.alignment = _align("left", "center", indent=1)
    ws.row_dimensions[3].height = 25

    def section(row, text, fill=TEAL):
        for j in range(2, 10):
            ws.cell(row=row, column=j).fill = _fill(fill)
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        c = ws.cell(row=row, column=2, value=text)
        c.font = _font(12, True, WHITE)
        c.alignment = _align("left", "center", indent=1)
        ws.row_dimensions[row].height = 27

    def para(row, label, text, height=None):
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=9)
        c = ws.cell(row=row, column=2, value=f"{label}｜{text}")
        c.font = _font(9.9, False, TEXT)
        c.alignment = _align("left", "center", wrap=True, indent=1)
        c.border = Border(bottom=Side(style="thin", color=BORDER_COLOR))
        ws.row_dimensions[row].height = height or max(28, math.ceil(len(label) + len(text)) / 78 * 18 + 12)

    section(5, "一、这份底稿怎么用（四步）")
    steps = [
        ("第1步 · 冻结版本", "先记录并核对「抽样方案」中的数据库/Excel SHA-256；核验完成前不要重新 collect/update/export，否则快照改变，样本与期望值失效。"),
        ("第2步 · 先盲后比", "打开「随机抽检清单」。先看源站页面或 data/raw 中原始 JSON，独立记录源值；再对照 DB 期望列。请勿只盯期望值点“通过”。80 条每条都需在原始层、清洗层、硬件层选一个结果。"),
        ("第3步 · 重点风险全查", "打开「重点风险核验」：详情接口失败的记录，以及多值歧义/可疑值/格式脏数据对应的异常行，必须逐条核验；这些是程序专门做保守处理的地方。"),
        ("第4步 · 汇总、记差异、签字", "在「汇总口径复核」独立复算四个结论；发现差异立即在「差异记录」逐条登记并定 S1/S2/S3；最后在「汇总与结论」统计、给出验收结论并签字。"),
    ]
    r = 6
    for label, text in steps:
        para(r, label, text)
        r += 1

    section(r + 1, "二、录入字段与判定")
    r += 2
    para(r, "单条结果", "原始层核验 / 清洗层核验 / 硬件层核验：通过 / 异常 / 不适用。综合结论：通过 / 有问题 / 待复核。重点风险核验结果同样三选一。", 37)
    r += 1
    para(r, "原始层", "源站/原始 JSON 是否确有该字段与原值？ID、标题、URL 是否对应？是否发生采集遗漏、串行、截断？源站时点变化不算采集错误，但应记录并核对原始快照仍与数据库一致。", 47)
    r += 1
    para(r, "清洗层", "日期格式、开发商原始名称/品牌/联合开发拆分、单位换算、多值歧义/可疑/占位符处理、平台分类是否符合已公开口径；异常是否登记；原文是否保留。", 47)
    r += 1
    para(r, "硬件层", "仅 PC 游戏需要检查分层：优先=完整且内存≤4GB、存储≤5GB；可考虑=完整且内存≤8GB、存储≤10GB；待核实/信息不足/非PC不应被误分入候选。非PC可选“不适用”。", 47)
    r += 1
    para(r, "差异编号", "有异常/有问题/待复核时必须填写，并在「差异记录」创建同编号的条目（D-001 起）；无问题填“—”。核验人、日期不得留空，备注写证据来源（页面、JSON 路径、截图文件名）。", 37)
    r += 2

    section(r, "三、通过标准（发布前）")
    r += 1
    criteria = [
        "必须：所有随机样本与重点风险条目均已填写结果；无 S1 严重错误；无未解决的 S2 重要错误；四项汇总口径独立复算全部一致。",
        "S1 严重：编造/错配游戏、原始数据缺失、内存换算/低配分层错误、汇总计数与发布值不一致且影响结论。",
        "S2 重要：开发商/日期/类型等关键字段错填或口径未披露，可能改变排名或判断，但未达到 S1；应修复后复核。",
        "S3 轻微：仅格式、空白、大小写或表述瑕疵，不影响计数/分层/结论；记录并更正方可通过。",
        "发现系统性问题（同一种错误影响多条）时：停止验收，修复程序并重建全量结果；再对修复后总体重新抽样，不得只改被抽中的样本。",
    ]
    for text in criteria:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
        c = ws.cell(row=r, column=2, value="• " + text)
        c.font = _font(9.8, False, TEXT)
        c.alignment = _align("left", "center", wrap=True, indent=1)
        ws.row_dimensions[r].height = 32 if len(text) < 65 else 44
        r += 1
    r += 1
    section(r, "四、推荐阅读")
    r += 1
    para(r, "SOP全文", "项目根目录「人工抽样核验流程.md」：含抽样公式、分层理由、统计口径、缺陷分级、复核归档要求。", 28)
    r += 1
    para(r, "重新抽样", f"python make_qa_sample.py --size 30|80|200 --seed {meta['seed']} --output 新文件.xlsx。已分发的工作底稿不要覆盖；需要重新抽样时使用新文件名。", 28)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:I{ws.max_row}"
    return ws


def _plan_sheet(wb, meta, frame, counts, alloc, quotas, sample, risks):
    ws = wb.create_sheet("抽样方案")
    ws.sheet_properties.tabColor = BLUE
    _widths(ws, [22, 20, 16, 16, 20, 16, 16])
    _header(ws, "抽样方案与可复现记录", "固定随机种子；框架=当前上架游戏（games 与 raw_games.is_active=1 内连接）；抽样单位=游戏 ID；无放回", 7)
    r = 4

    def bar(text, row):
        for j in range(1, 8):
            ws.cell(row=row, column=j).fill = _fill(NAVY)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
        c = ws.cell(row=row, column=1, value=text)
        c.font = _font(11.5, True, WHITE)
        c.alignment = _align("left", "center", indent=1)
        ws.row_dimensions[row].height = 26

    bar("A. 快照、版本与复现信息", r)
    r += 1
    kv = [
        ("数据快照日期（北京时间）", meta["as_of_date"], "来自 SQLite meta.analysis_as_of_date / 最近采集时间"),
        ("当前上架总体 N", meta["total"], "raw_games.is_active=1 且能在 games 找到；包含详情失败项，不剔除"),
        ("随机种子", meta["seed"], "每个分层使用 random.Random(f'{seed}|{分层}') 独立抽样"),
        ("随机样本量 n", meta["sample_size"], "标准报告档，按硬件适配分层比例分配（最大余数法）"),
        ("重点风险条目", len(risks), f"详情接口失败 {meta['n_failed']} + 多值歧义/可疑/脏格式异常 {len(risks) - meta['n_failed']}；覆盖 {len({x['game_id'] for x in risks})} 款游戏（按异常行核验）"),
        ("工作底稿生成时间", meta["generated_at"], "北京时间"),
        ("数据库 SHA-256", meta["db_sha"], str(config.DB_PATH)),
        ("研究 Excel SHA-256", meta["xlsx_sha"], str(config.XLSX_PATH)),
    ]
    for i, (k, v, note) in enumerate(kv):
        _body_cell(ws, r, 1, k, alt=i % 2 == 1, font=_font(9.6, True, NAVY), wrap=True)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        c = _body_cell(ws, r, 2, v, alt=i % 2 == 1, wrap=True)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        _body_cell(ws, r, 4, note, alt=i % 2 == 1, wrap=True)
        r += 1
    r += 1

    bar("B. 样本量档位（95% 置信、最保守 p=0.5、有限总体校正）", r)
    r += 1
    _table_header(ws, r, ["档位", "随机样本量 n", "估计比例的最坏边际误差", "发现≥5%缺陷的概率", "适用场景", "是否本底稿", "说明"], 32)
    r += 1
    tiers = [
        ("日常验收", 30, "约 ±17 个百分点", "约 78.5%", "内部小版本/快速检查", "否", "成本低，漏检风险较高"),
        ("标准报告", 80, "约 ±10 个百分点", "约 98.3%", "研究部门正式发布", "是", "本底稿采用；计算见下"),
        ("对外/审计", 200, "约 ±5 个百分点", "约 99.99%+", "对外引用、尽调或争议复核", "否", "工作量较大，可与标准档结合风险项"),
    ]
    for i, row in enumerate(tiers):
        for j, v in enumerate(row, 1):
            _body_cell(ws, r, j, v, alt=i % 2 == 1, wrap=True, h="center" if j in (2, 6) else "left")
        if row[5] == "是":
            ws.cell(row=r, column=6).font = _font(9.6, True, TEAL)
        r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    c = ws.cell(row=r, column=1, value="边际误差 ≈ z·sqrt(0.25/n)·sqrt((N−n)/(N−1))，z=1.96，N=419；检出概率 = 1−0.95^n（假设真实缺陷率≥5%）。这是属性抽样的保守近似，不是对加权分层结果的正式总体推断。")
    c.font = _font(9.2, False, MUTED)
    c.alignment = _align("left", "center", wrap=True, indent=1)
    ws.row_dimensions[r].height = 37
    r += 2

    bar("C. 随机样本的分层与分配（按硬件适配分层，比例分配）", r)
    r += 1
    _table_header(ws, r, ["硬件适配分层", "总体数量", "总体占比", "比例配额", "分配样本量", "抽样框 ID", "实际抽样数"], 30)
    r += 1
    sample_ids = {g["id"] for g in sample}
    for i, tier in enumerate(counts):
        got = sum(1 for g in sample if g["hardware_tier"] == tier)
        vals = [tier, counts[tier], counts[tier] / meta["total"], round(quotas[tier], 2), alloc.get(tier, 0), f"{min(g['id'] for g in sample if g['hardware_tier']==tier) if got else '—'}…", got]
        for j, v in enumerate(vals, 1):
            fmt = "0.0%" if j == 3 else None
            _body_cell(ws, r, j, v, alt=i % 2 == 1, h="left" if j == 1 else "center", fmt=fmt)
        r += 1
    _body_cell(ws, r, 1, "合计", font=_font(9.6, True, NAVY), fill=LIGHT_TEAL)
    _body_cell(ws, r, 2, meta["total"], font=_font(9.6, True), fill=LIGHT_TEAL, h="center")
    _body_cell(ws, r, 3, 1.0, font=_font(9.6, True), fill=LIGHT_TEAL, h="center", fmt="0.0%")
    _body_cell(ws, r, 4, meta["sample_size"], font=_font(9.6, True), fill=LIGHT_TEAL, h="center")
    _body_cell(ws, r, 5, meta["sample_size"], font=_font(9.6, True), fill=LIGHT_TEAL, h="center")
    _body_cell(ws, r, 6, "—", font=_font(9.6, True), fill=LIGHT_TEAL, h="center")
    _body_cell(ws, r, 7, len(sample_ids), font=_font(9.6, True), fill=LIGHT_TEAL, h="center")
    r += 2

    bar("D. 高风险必查项（不依赖随机抽样是否抽中）", r)
    r += 1
    _table_header(ws, r, ["风险类别", "条目数", "涉及游戏数", "处理方式", "核验位置", "", ""], 28)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    r += 1
    failed_risks = [x for x in risks if x["kind"] == "详情接口失败"]
    other_risks = [x for x in risks if x["kind"] != "详情接口失败"]
    groups = [
        ("详情接口失败", len(failed_risks), len({x["game_id"] for x in failed_risks}), "保留目录字段，不编造详情；异常登记；硬件信息不足", "重点风险核验"),
        ("多值歧义/可疑值/格式脏数据", len(other_risks), len({x["game_id"] for x in other_risks}), "逐条核对原值、换算、异常标记及是否排除自动分层/均值", "重点风险核验"),
    ]
    for i, (k, n, ng, action, where) in enumerate(groups):
        _body_cell(ws, r, 1, k, alt=i % 2 == 1)
        _body_cell(ws, r, 2, n, alt=i % 2 == 1, h="center")
        _body_cell(ws, r, 3, ng, alt=i % 2 == 1, h="center")
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        _body_cell(ws, r, 4, action, alt=i % 2 == 1, wrap=True)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        _body_cell(ws, r, 6, where, alt=i % 2 == 1)
        r += 1
    _body_cell(ws, r, 1, "合计（条目）", font=_font(9.6, True), fill=LIGHT_GOLD)
    _body_cell(ws, r, 2, len(risks), font=_font(9.6, True), fill=LIGHT_GOLD, h="center")
    _body_cell(ws, r, 3, len({x["game_id"] for x in risks}), font=_font(9.6, True), fill=LIGHT_GOLD, h="center")
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
    _body_cell(ws, r, 4, "重点风险全部纳入，不能从清单中删除；发现同类模式问题应扩大到全批次。", font=_font(9.6), fill=LIGHT_GOLD, wrap=True)
    r += 2

    bar("E. 随机样本与高风险交叠（已同时出现在两份清单中，不重复计为额外工作量以外的新游戏）", r)
    r += 1
    overlap = [g["sample_no"] for g in sample if g["id"] in {x["game_id"] for x in risks}]
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    c = ws.cell(row=r, column=1, value=(f"交叠样本号：{'、'.join(overlap)}（{len(overlap)} 款）。随机样本 80 款代表总体；高风险条目额外全查，不用于估计总体缺陷率。" if overlap else "本次随机样本与高风险条目无交叠。"))
    c.font = _font(9.4, False, TEXT)
    c.alignment = _align("left", "center", wrap=True, indent=1)
    ws.row_dimensions[r].height = 30
    ws.freeze_panes = "A4"
    return ws


def _random_sheet(wb, sample, frame, meta):
    ws = wb.create_sheet("随机抽检清单")
    ws.sheet_properties.tabColor = TEAL
    headers = [
        "样本号", "硬件分层", "详情状态", "游戏ID", "游戏名称", "FreeToGame页面", "详情API地址", "原始JSON文件",
        "DB-类型", "DB-开发商原始", "DB-开发商品牌", "DB-发行日期", "DB-平台类型", "DB-规格状态",
        "DB-内存原文", "DB-内存GB", "DB-存储原文", "DB-存储GB", "DB-硬件分层",
        "原始层核验", "清洗层核验", "硬件层核验", "综合结论", "差异编号", "核验人", "核验日期", "备注/证据",
    ]
    widths = [8, 13, 13, 7, 28, 42, 48, 26, 13, 24, 22, 12, 10, 10, 20, 10, 22, 10, 12, 11, 11, 11, 11, 10, 10, 12, 38]
    _widths(ws, widths)
    _header(ws, "随机抽检清单（标准报告档 n=%d）" % len(sample), "先看源站/原始 JSON 独立核验，再比对 DB 期望值；期望值不是正确答案。每个条目的原始层、清洗层、硬件层均需选择结果；非PC游戏硬件层可选“不适用”。", len(headers))
    ws.row_dimensions[3].height = 28
    _table_header(ws, 4, headers, height=38)
    for i, g in enumerate(sample, 1):
        r = 4 + i
        failed = g["detail_status"] == "failed"
        vals = [
            g["sample_no"], g["hardware_tier"], DETAIL_LABEL.get(g["detail_status"], g["detail_status"]),
            g["id"], g["title"], g["profile_url"], config.DETAIL_URL.format(id=g["id"]),
            "—" if failed else f"data/raw/details/{g['id']}.json",
            g["genre"], g["developer"], g["developer_brand"], g["release_date"] or "—", g["platform_type"],
            g["spec_status"], g["min_memory_raw"] or "—", g["min_memory_gb"] if g["min_memory_gb"] is not None else "—",
            g["min_storage_raw"] or "—", g["min_storage_gb"] if g["min_storage_gb"] is not None else "—",
            g["hardware_tier"], None, None, None, None, None, None, None, None,
        ]
        for j, v in enumerate(vals, 1):
            is_input = j >= 20
            fill = "FFFDF5" if is_input else None
            c = _body_cell(ws, r, j, v, alt=(i % 2 == 0 and not is_input), fill=fill,
                           h="left" if j in (5, 6, 7, 8, 10, 11, 15, 17, 27) else "center",
                           wrap=j in (5, 10, 11, 15, 17, 27), font=_font(9.2))
            if j in (16, 18) and isinstance(v, float):
                c.number_format = "0.000"
        for col in (6, 7):
            if vals[col - 1]:
                ws.cell(row=r, column=col).hyperlink = vals[col - 1]
                ws.cell(row=r, column=col).font = _font(9.0, False, "0563C1", underline="single")
        ws.row_dimensions[r].height = 26
    last = 4 + len(sample)
    ws.freeze_panes = "F5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{last}"
    # 黄色底纹为人工录入区，蓝色表头为期望值/参考区。
    for j in range(20, len(headers) + 1):
        ws.cell(row=4, column=j).fill = _fill(BLUE)
    _dv(ws, ["通过", "异常", "不适用"], [f"T5:V{last}"], "分层核验", "通过 / 异常 / 不适用")
    _dv(ws, ["通过", "有问题", "待复核"], [f"W5:W{last}"], "综合结论", "通过 / 有问题 / 待复核")
    _dv(ws, ["是", "否", "—"], [f"X5:X{last}"], "差异编号", "有问题请在「差异记录」登记并填编号，否则填 —")
    _color_results(ws, f"W5:W{last}", {"通过": "D9EAD3", "有问题": "F4CCCC", "待复核": LIGHT_GOLD})
    _color_results(ws, f"T5:V{last}", {"通过": "D9EAD3", "异常": "F4CCCC", "不适用": "E2E8F0"})
    return ws


def _risk_sheet(wb, risks, meta):
    ws = wb.create_sheet("重点风险核验")
    ws.sheet_properties.tabColor = CORAL
    headers = ["风险号", "风险类别", "游戏ID", "游戏名称", "页面/详情来源", "原始JSON/证据", "原始值/错误摘要", "系统处理方式", "核验要点", "同时入选随机样本", "核验结果", "差异编号", "核验人", "日期", "备注/证据"]
    widths = [8, 25, 8, 26, 52, 35, 38, 42, 52, 13, 12, 10, 10, 12, 34]
    _widths(ws, widths)
    _header(ws, f"重点风险核验清单（{len(risks)} 条异常记录，覆盖 {len({r['game_id'] for r in risks})} 款游戏）", "高风险项全部核验，不依赖随机抽样；详情接口失败项不编造规格，歧义/可疑/脏格式项检查原文—处理—排除逻辑。", len(headers))
    _table_header(ws, 4, headers, height=38)
    for i, rinfo in enumerate(risks, 1):
        r = 4 + i
        gid = rinfo["game_id"]
        vals = [
            rinfo["risk_no"], rinfo["kind"], gid, rinfo["title"], rinfo["url"],
            rinfo["evidence"], rinfo["raw_value"], rinfo["handling"], rinfo["check"], rinfo["overlap"],
            None, None, None, None, None,
        ]
        for j, v in enumerate(vals, 1):
            fill = "FFFDF5" if j >= 11 else None
            _body_cell(ws, r, j, v, fill=fill, h="left" if j in (2, 4, 6, 7, 8, 9, 15) else "center",
                       wrap=j in (2, 4, 6, 7, 8, 9, 15), font=_font(9.1))
        ws.cell(row=r, column=5).hyperlink = rinfo["url"]
        ws.cell(row=r, column=5).font = _font(9.0, False, "0563C1", underline="single")
        ws.row_dimensions[r].height = max(30, min(60, math.ceil(max(len(rinfo["handling"]), len(rinfo["check"])) / 30) * 15 + 8))
    last = 4 + len(risks)
    ws.freeze_panes = "D5"
    ws.auto_filter.ref = f"A4:O{last}"
    for j in range(11, len(headers) + 1):
        ws.cell(row=4, column=j).fill = _fill(BLUE)
    _dv(ws, ["通过", "有问题", "待复核"], [f"K5:K{last}"], "核验结果", "通过 / 有问题 / 待复核")
    _color_results(ws, f"K5:K{last}", {"通过": "D9EAD3", "有问题": "F4CCCC", "待复核": LIGHT_GOLD})
    return ws


def _recompute_sheet(wb, conn, meta):
    ws = wb.create_sheet("汇总口径复核")
    ws.sheet_properties.tabColor = GOLD
    _widths(ws, [10, 31, 22, 22, 52, 13, 10, 12, 28])
    _header(ws, "四项研究结论｜独立复算工作底稿", "人工用原始表/数据库独立重算，不照抄发布值。可留空“独立复算值”逐个筛选/透视；所有与发布值不一致的须写入差异记录。", 9)
    headers = ["组别", "复核指标", "数据库/发布值", "独立复算值（人工填）", "建议复算方法（人工可执行）", "结论", "复核人", "日期", "备注"]
    _table_header(ws, 4, headers, height=34)
    conn.row_factory = sqlite3.Row
    def one(sql, args=()):
        return conn.execute(sql, args).fetchone()[0]
    y = list(conn.execute("SELECT year,game_count FROM analysis_year ORDER BY year"))
    ymap = {r["year"]: r["game_count"] for r in y}
    rows = []
    rows += [
        ("Q1", "目录游戏总数", meta["total"], "对 games 行数计数，或对原始数据按唯一 id 去重；确认=raw_games.is_active 合计。"),
        ("Q1", "游戏类型数", one("SELECT COUNT(*) FROM analysis_genre"), "对 games.genre 做数据透视（去空白后唯一值计数）。"),
        ("Q1", "MMORPG 游戏数", one("SELECT game_count FROM analysis_genre WHERE genre='MMORPG'"), "Excel 筛选 游戏类型=MMORPG；或 SQL: SELECT COUNT(*) FROM games WHERE genre='MMORPG'。"),
        ("Q1", "Shooter 游戏数", one("SELECT game_count FROM analysis_genre WHERE genre='Shooter'"), "筛选 游戏类型=Shooter；逐行计数。"),
        ("Q1", "Strategy 游戏数", one("SELECT game_count FROM analysis_genre WHERE genre='Strategy'"), "筛选 游戏类型=Strategy；逐行计数。"),
        ("Q1", "前三大类型合计 / 占全部", f"{one('SELECT SUM(game_count) FROM (SELECT game_count FROM analysis_genre ORDER BY game_count DESC LIMIT 3)')} / {one('SELECT ROUND(100.0*SUM(game_count)/? ,1) FROM (SELECT game_count FROM analysis_genre ORDER BY game_count DESC LIMIT 3)', (meta['total'],))}%", "前三计数相加后除以 419；与 Excel「类型统计」累计占比核对。"),
        ("Q2", "品牌归并后的开发商归属总数", one("SELECT SUM(game_count) FROM analysis_developer"), "对 games.developer_brand 按“; ”拆分后计数（联合开发分别计）；检查是否=423。"),
        ("Q2", "品牌数（归并口径）", one("SELECT COUNT(*) FROM analysis_developer"), "去重 developer_brand 拆分后的品牌名。"),
        ("Q2", "NCSoft 品牌游戏数", one("SELECT game_count FROM analysis_developer WHERE brand='NCSoft'"), "筛选 developer_brand 含 NCSoft；人工检查 NC/NCSOFT 归并记录是否合理。"),
        ("Q2", "Plarium 品牌游戏数", one("SELECT game_count FROM analysis_developer WHERE brand='Plarium'"), "筛选 Plarium/Plarium Games/Plarium Global Ltd 合并后计数。"),
        ("Q2", "NetEase 品牌游戏数", one("SELECT game_count FROM analysis_developer WHERE brand='NetEase'"), "筛选 NetEase / NetEase Games 合并后计数。"),
        ("Q2", "原始名称口径：NCSoft", one("SELECT game_count FROM analysis_developer_raw WHERE raw_name='NCSoft'"), "不合并别名的原始名称计数；另有 NCSOFT 1 款，不要混入。"),
        ("Q2", "原始名称口径：Valve", one("SELECT game_count FROM analysis_developer_raw WHERE raw_name='Valve'"), "原始名称=Valve 计数；与 NCSoft 并列第一。"),
        ("Q3", "2022–2026 五年合计", one("SELECT SUM(total_5y) FROM analysis_trend_summary"), "按 release_year 筛选 2022≤year≤2026，计数；或对年度表求和。"),
        ("Q3", "2022 年发行数", ymap.get(2022, 0), "原始数据筛选 release_date 以 2022- 开头；排除 2021 等界外年份。"),
        ("Q3", "2023 年发行数", ymap.get(2023, 0), "原始数据筛选 release_date 以 2023- 开头。"),
        ("Q3", "2024 年发行数", ymap.get(2024, 0), "原始数据筛选 release_date 以 2024- 开头。"),
        ("Q3", "2025 年发行数", ymap.get(2025, 0), "原始数据筛选 release_date 以 2025- 开头。"),
        ("Q3", "2026 年（年内截至快照）发行数", ymap.get(2026, 0), "筛选 release_date 以 2026- 开头；确认最晚日期≤2026-12-23，未把未来日期混入。"),
        ("Q3", "Shooter 2022→2026 各年（合计）", "7→5→9→8→4（33）", "筛选 genre=Shooter，再按 release_year 2022–2026 做透视；核对五年合计 33。"),
        ("Q3", "MMORPG 2022→2026 各年（合计）", "5→5→4→8→7（29）", "筛选 genre=MMORPG，再按 release_year 2022–2026 做透视；核对五年合计 29。"),
        ("Q4", "PC 游戏数（含双平台）", sum(1 for _ in conn.execute("SELECT 1 FROM games WHERE is_pc=1")), "筛选 is_pc=1 或 platform_type in (PC, PC+Browser) 计数；应=357。"),
        ("Q4", "低配优先", one("SELECT game_count FROM analysis_hardware_tiers WHERE tier='低配优先'"), "筛选 hardware_tier=低配优先；抽 3 条核对规格完整且内存≤4GB、存储≤5GB。"),
        ("Q4", "低配可考虑", one("SELECT game_count FROM analysis_hardware_tiers WHERE tier='低配可考虑'"), "筛选 hardware_tier=低配可考虑；核对规格完整且内存≤8GB、存储≤10GB且未达优先。"),
        ("Q4", "高于低配", one("SELECT game_count FROM analysis_hardware_tiers WHERE tier='高于低配'"), "筛选 hardware_tier=高于低配；核对至少有一项超可考虑门槛。"),
        ("Q4", "待核实", one("SELECT game_count FROM analysis_hardware_tiers WHERE tier='待核实'"), "筛选 hardware_tier=待核实；核对多值/可疑原文与异常记录一一对应。"),
        ("Q4", "信息不足", one("SELECT game_count FROM analysis_hardware_tiers WHERE tier='信息不足'"), "筛选 hardware_tier=信息不足；核对规格缺失/占位/无法解析，不应当作 0 GB 计入。"),
        ("Q4", "非PC游戏", one("SELECT game_count FROM analysis_hardware_tiers WHERE tier='非PC游戏'"), "筛选 hardware_tier=非PC游戏；核对 is_pc=0（仅浏览器）。"),
        ("Q4", "低配候选合计（优先+可考虑）", one("SELECT COUNT(*) FROM analysis_fit_low_spec"), "对「低配游戏清单」行数计数，或两份分层数量相加；应为 199。"),
    ]
    for i, (group, metric, expected, method) in enumerate(rows, 1):
        r = 4 + i
        vals = [group, metric, expected, None, method, None, None, None, None]
        for j, v in enumerate(vals, 1):
            fill = "FFFDF5" if j >= 4 and j not in (5,) else None
            _body_cell(ws, r, j, v, alt=i % 2 == 0 and fill is None, fill=fill,
                       font=_font(9.4, j == 3, TEAL if j == 3 else TEXT), wrap=j in (2, 5, 9),
                       h="left" if j in (2, 5, 9) else "center")
        ws.row_dimensions[r].height = max(27, math.ceil(len(method) / 25) * 14 + 11)
    last = 4 + len(rows)
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:I{last}"
    for j in range(4, 10):
        ws.cell(row=4, column=j).fill = _fill(BLUE)
    _dv(ws, ["一致", "不一致", "无法复核"], [f"F5:F{last}"], "复算结论", "一致 / 不一致 / 无法复核")
    _color_results(ws, f"F5:F{last}", {"一致": "D9EAD3", "不一致": "F4CCCC", "无法复核": LIGHT_GOLD})
    return ws


def _diff_sheet(wb, n_rows=30):
    ws = wb.create_sheet("差异记录")
    ws.sheet_properties.tabColor = "8E7DBE"
    _widths(ws, [10, 14, 8, 20, 20, 24, 24, 38, 11, 12, 14, 34, 10, 11, 10, 12, 28])
    _header(ws, "差异记录（发现一条、登记一条）", "没有差异时保持空表并在汇总页签字；有异常必须在随机/风险/汇总表填同编号，并链接到原始证据。单条差异一行，不要把多个问题塞进一行。", 17)
    headers = ["差异编号", "来源/样本号", "游戏ID", "所在层", "字段/指标", "数据库或发布值", "源站或正确值", "差异描述", "严重级别", "是否影响结论", "根因分类", "更正措施", "负责人", "状态", "复核人", "复核日期", "证据/备注"]
    _table_header(ws, 4, headers, height=36)
    for i in range(1, n_rows + 1):
        r = 4 + i
        for j in range(1, len(headers) + 1):
            _body_cell(ws, r, j, None, fill="FFFDF5" if i % 2 else "FFFBF0", font=_font(9.2))
        ws.row_dimensions[r].height = 24
    last = 4 + n_rows
    for j in range(1, len(headers) + 1):
        ws.cell(row=4, column=j).fill = _fill(BLUE if j >= 6 else NAVY)
    _dv(ws, ["源站→原始", "原始→清洗", "清洗→分析", "分析→Excel", "汇总口径", "其他"], [f"D5:D{last}"], "所在层", "选择错误发生的环节")
    _dv(ws, ["S1", "S2", "S3"], [f"I5:I{last}"], "严重级别", "S1 严重 / S2 重要 / S3 轻微")
    _dv(ws, ["是", "否", "待定"], [f"J5:J{last}"], "是否影响结论", "是 / 否 / 待定")
    _dv(ws, ["采集", "解析/清洗", "口径/映射", "展示/导出", "源站时点变化", "人工操作", "待定"], [f"K5:K{last}"], "根因分类", "选择根因")
    _dv(ws, ["待处理", "已修复", "已复核", "不修复(需批准)"], [f"N5:N{last}"], "状态", "待处理 / 已修复 / 已复核 / 不修复(需批准)")
    _color_results(ws, f"I5:I{last}", {"S1": "F4CCCC", "S2": LIGHT_GOLD, "S3": "E2E8F0"})
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:Q{last}"
    return ws


def _summary_sheet(wb, meta, n_random, n_risk):
    ws = wb.create_sheet("汇总与结论")
    ws.sheet_properties.tabColor = NAVY
    _widths(ws, [5, 36, 18, 16, 16, 16, 16, 44])
    _header(ws, "抽样核验汇总与验收结论", "本页自动统计录入结果（以 Excel 实际打开为准）；未完成样本不得签字。验收前请确保没有未解决 S1/S2。", 8)
    r = 4
    def bar(text):
        nonlocal r
        for j in range(1, 9):
            ws.cell(row=r, column=j).fill = _fill(NAVY)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        c = ws.cell(row=r, column=1, value=text)
        c.font = _font(11.5, True, WHITE)
        c.alignment = _align("left", "center", indent=1)
        ws.row_dimensions[r].height = 25
        r += 1
    bar("一、完成与结果统计（自动）")
    _table_header(ws, r, ["序号", "统计项", "数值/公式结果", "说明", "", "", "", ""], 27)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
    r += 1
    rr_start, rr_end = 5, 4 + n_random
    rk_start, rk_end = 5, 4 + n_risk
    dm_start, dm_end = 5, 34
    stats = [
        ("随机样本应核验数量", n_random, "总体分层随机抽取；见随机抽检清单"),
        ("随机样本已填写综合结论", f"=COUNTA('随机抽检清单'!W{rr_start}:W{rr_end})", "统计综合结论非空的数量；应=80"),
        ("随机样本-通过", f"=COUNTIF('随机抽检清单'!W{rr_start}:W{rr_end},\"通过\")", "综合结论=通过"),
        ("随机样本-有问题", f"=COUNTIF('随机抽检清单'!W{rr_start}:W{rr_end},\"有问题\")", "综合结论=有问题"),
        ("随机样本-待复核", f"=COUNTIF('随机抽检清单'!W{rr_start}:W{rr_end},\"待复核\")", "综合结论=待复核"),
        ("重点风险应核验条目", n_risk, "详情失败 + 歧义/可疑/脏格式异常行"),
        ("重点风险已填写结果", f"=COUNTA('重点风险核验'!K{rk_start}:K{rk_end})", "核验结果非空；应=全部"),
        ("重点风险-通过", f"=COUNTIF('重点风险核验'!K{rk_start}:K{rk_end},\"通过\")", "核验结果=通过"),
        ("重点风险-有问题", f"=COUNTIF('重点风险核验'!K{rk_start}:K{rk_end},\"有问题\")", "核验结果=有问题"),
        ("差异记录条数", f"=COUNTA('差异记录'!A{dm_start}:A{dm_end})", "差异记录页的差异条目数；每条需有证据与状态"),
        ("其中 S1 严重", f"=COUNTIF('差异记录'!I{dm_start}:I{dm_end},\"S1\")", "S1 必须为 0 才可通过"),
        ("其中 S2 重要", f"=COUNTIF('差异记录'!I{dm_start}:I{dm_end},\"S2\")", "S2 需修复并复核；未解决则不得发布"),
        ("其中 S3 轻微", f"=COUNTIF('差异记录'!I{dm_start}:I{dm_end},\"S3\")", "记录并更正后可放行"),
        ("差异-待处理", f"=COUNTIF('差异记录'!N{dm_start}:N{dm_end},\"待处理\")", "应清零或明确批准不放行"),
        ("差异-未复核/已修复待复核", f"=COUNTIF('差异记录'!N{dm_start}:N{dm_end},\"已修复\")", "已修复还需复核"),
    ]
    for i, (label, formula, note) in enumerate(stats, 1):
        idx = r
        _body_cell(ws, r, 1, i, alt=i % 2 == 0, h="center")
        _body_cell(ws, r, 2, label, alt=i % 2 == 0, font=_font(9.6, i <= 2))
        c = _body_cell(
            ws, r, 3, formula, alt=i % 2 == 0, h="center", font=_font(11, True, TEAL),
            formula=isinstance(formula, str) and formula.startswith("="),
        )
        if isinstance(formula, str):
            c.number_format = "0"
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        _body_cell(ws, r, 4, note, alt=i % 2 == 0, wrap=True)
        r += 1
    r += 1
    bar("二、人工验收结论（必填）")
    fields = [
        ("人工验收结论", "通过 / 有条件通过 / 不通过", "请从下拉选择；应与下方签字核对"),
        ("核验人", "", "至少 1 名独立核验人；写明姓名/部门"),
        ("复核人", "", "第二位复核（分析或数据负责人）"),
        ("数据负责人批准", "", "批准发布/归档"),
        ("验收日期", "", "YYYY-MM-DD"),
        ("版本/快照标识", meta["as_of_date"] + f" · seed={meta['seed']} · n={n_random}", "若重新采集或重新抽样，须重新走流程"),
    ]
    field_rows = {}
    for label, placeholder, note in fields:
        field_rows[label] = r
        _body_cell(ws, r, 2, label, font=_font(9.8, True, NAVY), fill=LIGHT_BLUE)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        c = _body_cell(ws, r, 3, None, fill="FFFDF5", font=_font(11, True, NAVY))
        if label == "人工验收结论":
            # 由外部添加验证（见下）
            pass
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        _body_cell(ws, r, 5, note, font=_font(9.2, False, MUTED), wrap=True)
        ws.row_dimensions[r].height = 25
        r += 1
    dv = _dv(ws, ["通过", "有条件通过", "不通过"], [f"C{field_rows['人工验收结论']}"], "人工验收结论", "根据判定标准选择")
    r += 1
    bar("三、判定标准（发布前逐项确认）")
    criteria = [
        "随机样本与重点风险项全部有明确结果、核验人和日期；不得留空或只抽看容易的条目。",
        "S1 必须为 0；S2 必须为 0（已修复并复核）或经数据负责人书面批准降级/不修复；所有差异均有证据与闭环状态。",
        "汇总口径复核全部“一致”；若不一致，必须定位到原始值/清洗/汇总中的具体行并记录 S1/S2。",
        "如发生系统性口径错误或代码错误：修复程序 -> 重建全量结果 -> 用新底稿重新抽样；原底稿和差异记录归档，不覆盖。",
        "通过后，由数据负责人签字并保存：本工作底稿、差异证据、冻结版本的 SQLite + Excel + SHA-256 清单。",
    ]
    for text in criteria:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        c = ws.cell(row=r, column=2, value="□ " + text)
        c.font = _font(9.6, False, TEXT)
        c.alignment = _align("left", "center", wrap=True, indent=1)
        ws.row_dimensions[r].height = 31 if len(text) < 64 else 42
        r += 1
    r += 1
    bar("四、签字")
    for label in ("核验人签字 / 日期", "复核人签字 / 日期", "数据负责人签字 / 日期"):
        _body_cell(ws, r, 2, label + "：", font=_font(9.4, True), fill=LIGHT_BLUE)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=8)
        c = ws.cell(row=r, column=3, value="")
        c.border = Border(bottom=Side(style="thin", color=NAVY))
        r += 1
    ws.print_area = f"A1:H{r - 1}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


# ---------------------------------------------------------------------------
# 入口
# ---------------------------------------------------------------------------
def generate(size=DEFAULT_SIZE, seed=DEFAULT_SEED, output=DEFAULT_OUTPUT, manifest_path=DEFAULT_MANIFEST, force=False):
    output = Path(output)
    manifest_path = Path(manifest_path)
    if output.exists() and not force:
        raise FileExistsError(f"{output} 已存在。为避免覆盖人工填写结果，请用 --output 指定新文件，或确认后加 --force。")
    conn = sqlite3.connect(config.DB_PATH)
    frame = load_frame(conn)
    if len(frame) != 419:
        print(f"提示：当前总体为 {len(frame)} 款（与原发布 419 可能不同），本底稿按当前快照生成。")
    sample, counts, alloc, quotas = build_sample(frame, size, seed)
    risks, risk_anomalies = build_risks(conn, frame, sample)
    meta = {
        "as_of_date": dict(conn.execute("SELECT key,value FROM meta WHERE key='analysis_as_of_date'").fetchall()).get("analysis_as_of_date", ""),
        "total": len(frame), "seed": seed, "sample_size": size,
        "generated_at": datetime.now(timezone(timedelta(hours=8))).strftime("%Y-%m-%d %H:%M:%S"),
        "db_sha": _sha256(config.DB_PATH) if config.DB_PATH.exists() else "",
        "xlsx_sha": _sha256(config.XLSX_PATH) if config.XLSX_PATH.exists() else "",
        "n_failed": sum(1 for g in frame if g["detail_status"] == "failed"),
    }
    wb = Workbook()
    wb.properties.title = "FreeToGame 人工抽样核验工作底稿"
    wb.properties.subject = "80 款分层随机样本 + 高风险项全查 + 四问独立复算"
    wb.properties.creator = "FreeToGame Research QA"
    wb.properties.description = f"seed={seed}; n={size}; snapshot={meta['as_of_date']}; template only, not completed."
    _instructions(wb, meta)
    _plan_sheet(wb, meta, frame, counts, alloc, quotas, sample, risks)
    _random_sheet(wb, sample, frame, meta)
    _risk_sheet(wb, risks, meta)
    _recompute_sheet(wb, conn, meta)
    _diff_sheet(wb)
    _summary_sheet(wb, meta, len(sample), len(risks))
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)

    manifest = {
        "generated_at": meta["generated_at"], "snapshot_as_of": meta["as_of_date"],
        "frame_size": len(frame), "random_size": size, "seed": seed,
        "strategy": "proportional stratified random sampling by hardware_tier, without replacement; fixed per-stratum RNG",
        "allocation": {k: {"population": counts[k], "allocated": alloc.get(k, 0)} for k in counts},
        "random_ids": [g["id"] for g in sample],
        "random_sample_nos": {str(g["id"]): g["sample_no"] for g in sample},
        "high_risk_entries": len(risks),
        "high_risk_game_count": len({x["game_id"] for x in risks}),
        "high_risk": [{k: x[k] for k in ("risk_no", "kind", "game_id", "title", "overlap")} for x in risks],
        "output": str(output), "manifest": str(manifest_path),
        "sha256_output": _sha256(output),
        "sha256_db": meta["db_sha"], "sha256_xlsx": meta["xlsx_sha"],
        "note": "Template only. Human verification fields are blank; no manual sampling has been completed by this script.",
    }
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    conn.close()
    print(f"已生成抽样底稿：{output}（{output.stat().st_size:,} bytes）")
    print(f"总体 {len(frame)}；随机样本 {len(sample)}（seed={seed}）；重点风险 {len(risks)} 条/覆盖 {len({x['game_id'] for x in risks})} 款")
    print("分层分配：" + "，".join(f"{k} {alloc.get(k, 0)}/{counts[k]}" for k in counts))
    print(f"抽样清单：{manifest_path}")
    return output, manifest_path


def main():
    parser = argparse.ArgumentParser(description="生成 FreeToGame 人工抽样核验工作底稿")
    parser.add_argument("--size", type=int, default=DEFAULT_SIZE, help="随机样本量（默认80）")
    parser.add_argument("--seed", type=int, default=DEFAULT_SEED, help="随机种子（默认20261223）")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="输出 Excel 路径")
    parser.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST, help="输出 JSON 抽样清单路径")
    parser.add_argument("--force", action="store_true", help="允许覆盖已有文件（谨慎：不要覆盖已填写的底稿）")
    args = parser.parse_args()
    try:
        generate(args.size, args.seed, args.output, args.manifest, args.force)
    except FileExistsError as exc:
        print(exc)
        sys.exit(2)


if __name__ == "__main__":
    main()
