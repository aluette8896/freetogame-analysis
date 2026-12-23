"""统计分析、结论生成与可直接用于汇报的图表。

分析问题（与需求一一对应）：
Q1 游戏类型数量；Q2 开发商游戏数量；Q3 最近五个自然年各类型发行变化；
Q4 适合较低配置电脑运行的 PC 游戏（按最低内存/存储门槛筛选）。
每次运行会根据当前 games 表重建 analysis_* 表与 output/charts/*.png。
"""
import math
import re
import sqlite3
import statistics
from collections import Counter, defaultdict, OrderedDict
from datetime import datetime, timedelta, timezone

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.ticker import MaxNLocator

import collector
import config
from normalizers import (
    build_developer_mapping,
    brand_for_developer_list,
    clean_text,
    parse_size_details,
    split_contributors,
)

# ---------------------------------------------------------------------------
# 视觉规范
# ---------------------------------------------------------------------------
NAVY = "#17324D"
BLUE = "#2E6F95"
TEAL = "#2A9D8F"
LIGHT_TEAL = "#7FC8BE"
GOLD = "#E9C46A"
CORAL = "#E76F51"
PURPLE = "#7C6BB0"
SKY = "#4EA8DE"
MOSS = "#86A873"
RUST = "#D98C5F"
MUTED = "#64748B"
GRID = "#DDE5ED"
LIGHT_BG = "#F5F8FB"
WHITE = "#FFFFFF"
SERIES_COLORS = [NAVY, TEAL, GOLD, CORAL, PURPLE, SKY, MOSS, RUST, BLUE, "#B279A2"]

plt.rcParams.update({
    "font.sans-serif": ["Microsoft YaHei", "SimHei", "Arial Unicode MS", "DejaVu Sans"],
    "axes.unicode_minus": False,
    "font.size": 11,
    "axes.titlesize": 14,
    "axes.labelsize": 11,
    "xtick.labelsize": 10,
    "ytick.labelsize": 10,
    "figure.facecolor": WHITE,
    "axes.facecolor": WHITE,
    "savefig.facecolor": WHITE,
})

ANALYSIS_TABLES = [
    "analysis_genre", "analysis_developer", "analysis_developer_raw", "analysis_developer_alias",
    "analysis_year", "analysis_genre_year", "analysis_trend_summary",
    "analysis_hardware_tiers", "analysis_hardware_by_genre", "analysis_fit_low_spec", "analysis_answers",
    # 旧版本口径的派生表（若从旧数据库升级，重建时一并清除，避免误读为当前结果）。
    "analysis_publisher", "analysis_memory_by_genre", "analysis_fit_8gb", "analysis_both_platforms",
]

SCHEMA = """
CREATE TABLE analysis_genre (
    genre        TEXT PRIMARY KEY,
    game_count   INTEGER NOT NULL,
    share_pct    REAL NOT NULL
);
CREATE TABLE analysis_developer (
    brand        TEXT PRIMARY KEY,
    game_count   INTEGER NOT NULL,
    share_pct    REAL NOT NULL
);
CREATE TABLE analysis_developer_raw (
    raw_name     TEXT PRIMARY KEY,
    game_count   INTEGER NOT NULL
);
CREATE TABLE analysis_developer_alias (
    raw_name     TEXT PRIMARY KEY,
    brand        TEXT NOT NULL,
    game_count   INTEGER NOT NULL,
    mapping_type TEXT NOT NULL
);
CREATE TABLE analysis_year (
    year       INTEGER PRIMARY KEY,
    game_count INTEGER NOT NULL,
    is_partial INTEGER NOT NULL
);
CREATE TABLE analysis_genre_year (
    year         INTEGER NOT NULL,
    genre        TEXT NOT NULL,
    game_count   INTEGER NOT NULL,
    share_in_year REAL NOT NULL,
    PRIMARY KEY (year, genre)
);
CREATE TABLE analysis_trend_summary (
    genre            TEXT PRIMARY KEY,
    total_5y         INTEGER NOT NULL,
    first_year_count INTEGER NOT NULL,
    last_year_count  INTEGER NOT NULL,
    change_abs       INTEGER NOT NULL,
    change_pct       REAL,
    peak_year        INTEGER,
    peak_count       INTEGER
);
CREATE TABLE analysis_hardware_tiers (
    tier       TEXT PRIMARY KEY,
    game_count INTEGER NOT NULL,
    share_pct  REAL NOT NULL
);
CREATE TABLE analysis_hardware_by_genre (
    genre               TEXT PRIMARY KEY,
    pc_games            INTEGER NOT NULL,
    complete_specs      INTEGER NOT NULL,
    memory_samples      INTEGER NOT NULL,
    avg_memory_gb       REAL,
    median_memory_gb    REAL,
    median_storage_gb   REAL,
    low_spec_priority   INTEGER NOT NULL,
    low_spec_candidates INTEGER NOT NULL
);
CREATE TABLE analysis_fit_low_spec (
    id                  INTEGER PRIMARY KEY,
    hardware_tier       TEXT NOT NULL,
    title               TEXT NOT NULL,
    genre               TEXT,
    release_date        TEXT,
    developer_brand     TEXT,
    min_os              TEXT,
    min_processor       TEXT,
    min_memory_raw      TEXT,
    min_memory_gb       REAL NOT NULL,
    min_graphics        TEXT,
    min_storage_raw     TEXT,
    min_storage_gb      REAL NOT NULL,
    profile_url         TEXT
);
CREATE TABLE analysis_answers (
    key      TEXT PRIMARY KEY,
    question TEXT NOT NULL,
    answer   TEXT NOT NULL,
    detail   TEXT NOT NULL
);
"""


# ---------------------------------------------------------------------------
# 小工具
# ---------------------------------------------------------------------------
def _gb(value):
    if value < 1:
        return f"{value * 1024:.0f} MB"
    text = f"{value:.3f}".rstrip("0").rstrip(".")
    return f"{text} GB" if text else "0 GB"


def _pct(value):
    return f"{value * 100:.1f}%"


def _snapshot_datetime(meta):
    raw = meta.get("last_collect_at")
    if raw:
        try:
            return datetime.strptime(raw, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc).astimezone(
                timezone(timedelta(hours=8))
            )
        except ValueError:
            pass
    return datetime.now(timezone(timedelta(hours=8)))


def _set_title(fig, title, subtitle, footnote):
    fig.text(0.055, 0.975, title, ha="left", va="top", fontsize=21, fontweight="bold", color=NAVY)
    fig.text(0.055, 0.918, subtitle, ha="left", va="top", fontsize=11.5, color=MUTED)
    fig.text(0.055, 0.025, footnote, ha="left", va="bottom", fontsize=8.8, color=MUTED)


def _clean_axes(ax, axis="x"):
    ax.set_facecolor(WHITE)
    ax.grid(axis=axis, color=GRID, linewidth=0.85, zorder=0)
    ax.set_axisbelow(True)
    for side in ("top", "right", "left", "bottom"):
        ax.spines[side].set_visible(False)
    ax.tick_params(colors="#334155", length=0, pad=7)


def _save(fig, path):
    fig.savefig(path, dpi=170, bbox_inches="tight", facecolor=WHITE)
    plt.close(fig)


def _grouped_counter_phrases(counter, max_groups=3):
    grouped = OrderedDict()
    for name, count in sorted(counter.items(), key=lambda kv: (-kv[1], kv[0].casefold(), kv[0])):
        grouped.setdefault(count, []).append(name)
    phrases = []
    for count, names in list(grouped.items())[:max_groups]:
        if len(names) == 1:
            phrases.append(f"{names[0]} {count} 款")
        else:
            phrases.append(f"{'、'.join(names)} 各 {count} 款")
    return phrases


def _genres_with_zero(matrix, all_genres, years):
    return [g for g in all_genres if all(matrix.get(g, {}).get(y, 0) == 0 for y in years)]


def _bar_chart(labels, values, title, subtitle, footnote, path, value_labels=None, colors=None, xlabel="游戏数量"):
    fig, ax = plt.subplots(figsize=(11.2, 6.5))
    y_pos = list(range(len(labels)))
    if colors is None:
        colors = [TEAL] * len(labels)
    bars = ax.barh(y_pos, values, color=colors, height=0.64, zorder=3)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels)
    ax.invert_yaxis()
    _clean_axes(ax, axis="x")
    ax.set_xlabel(xlabel, color=MUTED, labelpad=10)
    ax.xaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_xlim(0, max(values) * 1.24 if values else 1)
    for i, (bar, value) in enumerate(zip(bars, values)):
        label = value_labels[i] if value_labels else str(value)
        ax.text(
            value + max(values) * 0.012, i, label, va="center", ha="left",
            color=NAVY, fontsize=10.5, fontweight="bold" if i < 3 else "normal",
        )
    _set_title(fig, title, subtitle, footnote)
    fig.subplots_adjust(left=0.17, right=0.97, top=0.84, bottom=0.14)
    _save(fig, path)


def _style_series(series, color, line=False):
    series.graphicalProperties.solidFill = color
    series.graphicalProperties.line.solidFill = color
    if line:
        series.graphicalProperties.line.width = 32000
        series.marker.symbol = "circle"
        series.marker.size = 7
        series.marker.graphicalProperties.solidFill = color
        series.marker.graphicalProperties.line.solidFill = color
        series.smooth = False


# ---------------------------------------------------------------------------
# 主分析
# ---------------------------------------------------------------------------
def analyze():
    conn = collector.connect()
    config.CHART_DIR.mkdir(parents=True, exist_ok=True)
    for old in config.CHART_DIR.glob("*.png"):
        old.unlink()

    for table in ANALYSIS_TABLES:
        conn.execute(f"DROP TABLE IF EXISTS {table}")
    conn.executescript(SCHEMA)

    cur = conn.execute("SELECT * FROM games ORDER BY id")
    cols = [d[0] for d in cur.description]
    games = [dict(zip(cols, row)) for row in cur.fetchall()]
    if not games:
        raise RuntimeError("games 表为空，请先运行 collect / process")
    total = len(games)

    meta = dict(conn.execute("SELECT key, value FROM meta").fetchall())
    snapshot_dt = _snapshot_datetime(meta)
    as_of_date = snapshot_dt.strftime("%Y-%m-%d")
    end_year = snapshot_dt.year
    start_year = end_year - config.TREND_YEARS + 1
    years = list(range(start_year, end_year + 1))
    footnote = f"数据来源：FreeToGame 公开 API（freetogame.com）｜数据快照：{as_of_date}（北京时间）"

    # =====================================================================
    # Q1 游戏类型数量
    # =====================================================================
    genre_counter = Counter(g["genre"] or "未知" for g in games)
    genre_rows = [(g, n, n / total) for g, n in sorted(genre_counter.items(), key=lambda kv: (-kv[1], kv[0]))]
    conn.executemany("INSERT INTO analysis_genre VALUES (?,?,?)", genre_rows)
    top_genres = genre_rows[:12]
    _bar_chart(
        [r[0] for r in top_genres], [r[1] for r in top_genres],
        "游戏类型数量 Top 12", f"当前上架 {total} 款游戏｜按 FreeToGame 的 genre 字段统计",
        footnote, config.CHART_DIR / "01_genre_counts.png",
        value_labels=[f"{r[1]}  ({_pct(r[2])})" for r in top_genres],
        colors=[NAVY if i == 0 else TEAL if i < 3 else LIGHT_TEAL for i in range(len(top_genres))],
    )
    q1_answer = (
        f"目录共有 {len(genre_counter)} 个游戏类型。数量最多的是 {genre_rows[0][0]}（{genre_rows[0][1]} 款，"
        f"占 {_pct(genre_rows[0][2])}）；随后为 {genre_rows[1][0]}（{genre_rows[1][1]} 款，{_pct(genre_rows[1][2])}）、"
        f"{genre_rows[2][0]}（{genre_rows[2][1]} 款，{_pct(genre_rows[2][2])}）。"
        f"前三大类型合计 {sum(r[1] for r in genre_rows[:3])} 款，占 {_pct(sum(r[1] for r in genre_rows[:3]) / total)}。"
    )
    q1_detail = "按 genre 原始标签计数（仅去首尾/多余空白），不合并近义标签，如 RPG 与 ARPG 各自独立。全部类型：" + "；".join(
        f"{g} {n} 款（{_pct(s)}）" for g, n, s in genre_rows
    )

    # =====================================================================
    # Q2 开发商游戏数量（品牌归并口径 + 原始名称口径）
    # =====================================================================
    dev_mapping = build_developer_mapping([g["developer"] or "" for g in games])
    brand_counter = Counter()
    raw_counter = Counter()
    for g in games:
        brands, raw_names = brand_for_developer_list(g["developer"] or "", dev_mapping)
        for brand in brands:
            brand_counter[brand] += 1
        for raw_name in raw_names:
            raw_counter[raw_name] += 1
    assignments = sum(brand_counter.values())
    brand_rows = [(b, n, n / assignments) for b, n in sorted(brand_counter.items(), key=lambda kv: (-kv[1], kv[0]))]
    conn.executemany("INSERT INTO analysis_developer VALUES (?,?,?)", brand_rows)
    conn.executemany(
        "INSERT INTO analysis_developer_raw VALUES (?,?)",
        sorted(raw_counter.items(), key=lambda kv: (-kv[1], kv[0])),
    )
    alias_rows = []
    for raw_name, count in sorted(raw_counter.items(), key=lambda kv: (-kv[1], kv[0])):
        brand = dev_mapping.get(raw_name, raw_name)
        if raw_name == brand:
            kind = "canonical"
        elif re.sub(r"\s+", " ", raw_name).strip().casefold() == brand.casefold():
            kind = "大小写/空格规范化"
        else:
            kind = "品牌别名归并"
        alias_rows.append((raw_name, brand, count, kind))
    conn.executemany("INSERT INTO analysis_developer_alias VALUES (?,?,?,?)", alias_rows)

    b_top = brand_rows[:12]
    _bar_chart(
        [r[0] for r in b_top], [r[1] for r in b_top],
        "开发商品牌游戏数量 Top 12",
        f"品牌归并口径｜同一游戏由多家联合开发时分别计入｜共 {assignments} 个开发商-游戏归属",
        footnote, config.CHART_DIR / "02_developer_counts.png",
        value_labels=[f"{r[1]}  ({_pct(r[2])})" for r in b_top],
        colors=[NAVY if i == 0 else TEAL if i < 2 else LIGHT_TEAL for i in range(len(b_top))],
        xlabel="游戏数量（联合开发分别计入）",
    )
    brand_phrases = _grouped_counter_phrases(brand_counter, max_groups=3)
    raw_best = max(raw_counter.values()) if raw_counter else 0
    raw_leaders = [name for name, n in raw_counter.most_common() if n == raw_best]
    q2_answer = (
        "按保守的开发商品牌归并口径，" + "；".join(brand_phrases) + "。"
        "若完全不合并品牌别名（仅拆联合开发、保留原始名称），"
        f"{'、'.join(raw_leaders)} 各 {raw_best} 款并列第一。"
    )
    q2_detail = (
        f"主口径：先按逗号拆分联合开发（保留 Cygames, Inc. 等公司后缀），再合并明显同一开发商的大小写与别名，"
        f"最终计 {assignments} 个归属（{total} 款游戏，部分为联合开发）。开发商标名与归并记录见 analysis_developer_alias 表。"
        "注：该指标是 FreeToGame 当前目录中的收录数量，不等于开发商全部作品数或市场份额。"
    )

    # =====================================================================
    # Q3 最近五个自然年：各类型发行数量变化
    # =====================================================================
    year_counter = Counter(g["release_year"] for g in games if g["release_year"] in years)
    year_rows = [(y, year_counter.get(y, 0), int(y == end_year)) for y in years]
    conn.executemany("INSERT INTO analysis_year VALUES (?,?,?)", year_rows)
    year_totals = {y: c for y, c, _ in year_rows}

    all_genres = [g for g, _ in sorted(genre_counter.items(), key=lambda kv: (-kv[1], kv[0]))]
    matrix = {g: {y: 0 for y in years} for g in all_genres}
    for g in games:
        y = g["release_year"]
        if y in matrix.get(g["genre"] or "未知", {}):
            matrix[g["genre"] or "未知"][y] += 1

    conn.executemany(
        "INSERT INTO analysis_genre_year VALUES (?,?,?,?)",
        [
            (y, g, matrix[g][y], matrix[g][y] / year_totals[y] if year_totals[y] else 0.0)
            for g in all_genres for y in years
        ],
    )

    trend_rows = []
    for g in all_genres:
        seq = [matrix[g][y] for y in years]
        total5 = sum(seq)
        peak = max(seq)
        peak_year = years[seq.index(peak)] if peak > 0 else None
        change = seq[-1] - seq[0]
        change_pct = (change / seq[0]) if seq[0] else None
        trend_rows.append({
            "genre": g, "total_5y": total5, "first_year_count": seq[0], "last_year_count": seq[-1],
            "change_abs": change, "change_pct": change_pct,
            "peak_year": peak_year, "peak_count": peak if peak > 0 else None,
            "sequence": seq,
        })
    trend_rows.sort(key=lambda r: (-r["total_5y"], -genre_counter[r["genre"]], r["genre"]))
    conn.executemany(
        "INSERT INTO analysis_trend_summary VALUES (?,?,?,?,?,?,?,?)",
        [
            (r["genre"], r["total_5y"], r["first_year_count"], r["last_year_count"],
             r["change_abs"], r["change_pct"], r["peak_year"], r["peak_count"])
            for r in trend_rows
        ],
    )

    top_n = min(config.TREND_TOP_N, len(all_genres))
    top_trend = trend_rows[:top_n]
    top_names = [r["genre"] for r in top_trend]
    other_seq = [sum(matrix[g][y] for g in all_genres if g not in top_names) for y in years]
    chart_series = [(r["genre"], r["sequence"]) for r in top_trend] + [("其他", other_seq)]

    # 图 03：Top N + 其他 折线
    fig, ax = plt.subplots(figsize=(11.4, 6.5))
    x = list(range(len(years)))
    for i, (name, seq) in enumerate(chart_series):
        ax.plot(
            x, seq, marker="o", markersize=6.5, linewidth=2.6, label=name,
            color=SERIES_COLORS[i % len(SERIES_COLORS)], markeredgecolor=WHITE, markeredgewidth=1.0, zorder=3,
        )
    ax.set_xticks(x)
    ax.set_xticklabels([f"{y}{'*' if y == end_year else ''}" for y in years])
    ax.set_ylabel("发行数量（款）", color=MUTED, labelpad=10)
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    _clean_axes(ax, axis="y")
    ax.set_ylim(bottom=0)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.13), ncol=min(len(chart_series), 7), frameon=False, fontsize=10)
    _set_title(
        fig, "近五年重点类型发行数量变化",
        f"{start_year}–{end_year} 年｜展示五年累计发行量最高的 {top_n} 个类型，其余合并为“其他”｜* {end_year} 为截至 {as_of_date} 的年内数据",
        footnote,
    )
    fig.subplots_adjust(left=0.085, right=0.975, top=0.84, bottom=0.24)
    _save(fig, config.CHART_DIR / "03_genre_trend.png")

    # 图 04：Top 10 热力图
    heat_rows = trend_rows[:10]
    vmax = max((max(r["sequence"]) for r in heat_rows), default=1) or 1
    cmap = LinearSegmentedColormap.from_list("ftg_teal", ["#F7FAFC", "#CDEAE3", "#72C2B5", "#2A9D8F", NAVY])
    fig, ax = plt.subplots(figsize=(10.8, 6.7))
    data = [r["sequence"] for r in heat_rows]
    im = ax.imshow(data, aspect="auto", cmap=cmap, vmin=0, vmax=vmax)
    ax.set_xticks(range(len(years)))
    ax.set_xticklabels([f"{y}{'*' if y == end_year else ''}" for y in years], fontsize=11)
    ax.set_yticks(range(len(heat_rows)))
    ax.set_yticklabels([f"{r['genre']}   ({r['total_5y']})" for r in heat_rows], fontsize=10.5)
    ax.tick_params(length=0, colors=NAVY, pad=8)
    for spine in ax.spines.values():
        spine.set_visible(False)
    for i, row in enumerate(data):
        for j, value in enumerate(row):
            ax.text(j, i, str(value), ha="center", va="center", fontsize=11.5, fontweight="bold",
                    color=WHITE if value / vmax > 0.53 else NAVY)
    cbar = fig.colorbar(im, ax=ax, fraction=0.028, pad=0.025)
    cbar.set_label("年度发行数量（款）", color=MUTED, labelpad=8)
    cbar.outline.set_visible(False)
    cbar.ax.tick_params(colors=MUTED, length=0)
    _set_title(
        fig, "近五年游戏类型 × 年份发行热力图（Top 10）",
        f"行末括号为 {start_year}–{end_year} 五年累计发行量｜* {end_year} 为截至 {as_of_date} 的年内数据",
        footnote,
    )
    fig.subplots_adjust(left=0.19, right=0.94, top=0.84, bottom=0.11)
    _save(fig, config.CHART_DIR / "04_genre_heatmap.png")

    # Q3 结论文字（随快照年度自动更新）
    window_total = sum(year_totals.values())
    total_seq = [year_totals[y] for y in years]
    peak_total = max(total_seq)
    peak_years = [str(y) for y in years if year_totals[y] == peak_total]
    top3_phrases = "、".join(f"{r['genre']} {r['total_5y']} 款" for r in trend_rows[:3])
    first_two = trend_rows[:2]
    first_two_text = "；".join(
        f"{r['genre']} " + "→".join(str(n) for n in r["sequence"]) + f"（五年合计 {r['total_5y']} 款）"
        for r in first_two
    )
    seq_changes = [
        r for r in trend_rows if r["total_5y"] > 0 and r["change_abs"] != 0
    ]
    riser = max(seq_changes, key=lambda r: (r["change_abs"], r["total_5y"]), default=None)
    falling = [r for r in seq_changes if r["change_abs"] < 0]
    faller = min(
        falling,
        key=lambda r: (r["change_pct"] if r["change_pct"] is not None else -1.0, r["change_abs"]),
        default=None,
    )
    change_bits = []
    if riser and riser["change_abs"] > 0:
        change_bits.append(f"上升最多的是 {riser['genre']}（{riser['first_year_count']}→{riser['last_year_count']} 款）")
    if faller and faller["change_abs"] < 0:
        change_bits.append(f"回落最多的是 {faller['genre']}（{faller['first_year_count']}→{faller['last_year_count']} 款）")
    partial_note = (
        f"{end_year} 年仅有截至 {as_of_date} 的年内数据，不宜与完整年度直接比较；"
        if end_year == datetime.now(timezone(timedelta(hours=8))).year
        else f"{end_year} 年数据截至 {as_of_date}，按快照日期口径解读；"
    )
    q3_answer = (
        f"{start_year}–{end_year} 年目录内共收录 {window_total} 款游戏的发行记录。年度总量为 "
        + "、".join(f"{y} 年 {c} 款" for y, c in zip(years, total_seq))
        + f"，{ '、'.join(peak_years) } 年为区间高点（{peak_total} 款）。{partial_note}"
        f"五年累计发行量前三：{top3_phrases}。头部类型走势：{first_two_text}。"
        + "；".join(change_bits) + "。小样本年度波动较大，应结合目录覆盖偏差理解。"
    )
    q3_detail = (
        f"窗口={start_year}–{end_year}（含快照所在自然年的最近 {config.TREND_YEARS} 个自然年）；"
        "按 release_date 的年份计数，全部当前上架记录参与（包含仅有目录字段的对象）；"
        f"{end_year} 年仅覆盖至 {as_of_date}。热力图列示五年累计 Top 10，Excel/数据库保留全部类型的 年份×类型 矩阵。"
    )

    # =====================================================================
    # Q4 低配置适配
    # =====================================================================
    tier_order = ["低配优先", "低配可考虑", "高于低配", "待核实", "信息不足", "非PC游戏"]
    tier_counter = Counter(g["hardware_tier"] for g in games)
    tier_rows = [(t, tier_counter.get(t, 0), tier_counter.get(t, 0) / total) for t in tier_order]
    conn.executemany("INSERT INTO analysis_hardware_tiers VALUES (?,?,?)", tier_rows)

    pc_games = [g for g in games if g["is_pc"]]
    priority = [g for g in pc_games if g["hardware_tier"] == "低配优先"]
    consider = [g for g in pc_games if g["hardware_tier"] == "低配可考虑"]
    priority.sort(key=lambda g: (g["min_memory_gb"], g["min_storage_gb"], g["title"].casefold()))
    consider.sort(key=lambda g: (g["min_memory_gb"], g["min_storage_gb"], g["title"].casefold()))
    low_candidates = priority + consider
    for g in priority + consider:
        conn.execute(
            "INSERT INTO analysis_fit_low_spec VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (
                g["id"], g["hardware_tier"], g["title"], g["genre"], g["release_date"], g["developer_brand"],
                g["min_os"], g["min_processor"], g["min_memory_raw"], g["min_memory_gb"], g["min_graphics"],
                g["min_storage_raw"], g["min_storage_gb"], g["profile_url"],
            ),
        )

    # 各类型硬件统计（均值/中位数只使用可靠的内存/存储值）
    def _reliable_values(g, key, lo, hi):
        info = parse_size_details(g[key])
        value = info["value_gb"]
        if value is None or info["multi"] or value < lo or value > hi:
            return None
        return value

    by_genre = []
    for genre in all_genres:
        group = [g for g in games if (g["genre"] or "未知") == genre]
        group_pc = [g for g in group if g["is_pc"]]
        mem_values = [
            v for g in group_pc for v in [_reliable_values(g, "min_memory_raw", 0.05, 64)] if v is not None
        ]
        storage_values = [
            v for g in group_pc for v in [_reliable_values(g, "min_storage_raw", 0.005, 1024)] if v is not None
        ]
        by_genre.append({
            "genre": genre,
            "pc_games": len(group_pc),
            "complete_specs": sum(1 for g in group_pc if g["spec_status"] == "完整"),
            "memory_samples": len(mem_values),
            "avg_memory_gb": round(statistics.mean(mem_values), 3) if mem_values else None,
            "median_memory_gb": round(statistics.median(mem_values), 3) if mem_values else None,
            "median_storage_gb": round(statistics.median(storage_values), 3) if storage_values else None,
            "low_spec_priority": sum(1 for g in group if g["hardware_tier"] == "低配优先"),
            "low_spec_candidates": sum(1 for g in group if g["hardware_tier"] in ("低配优先", "低配可考虑")),
        })
    by_genre.sort(key=lambda r: (-(r["median_memory_gb"] if r["median_memory_gb"] is not None else -1), r["genre"]))
    conn.executemany(
        "INSERT INTO analysis_hardware_by_genre VALUES (?,?,?,?,?,?,?,?,?)",
        [
            (r["genre"], r["pc_games"], r["complete_specs"], r["memory_samples"], r["avg_memory_gb"],
             r["median_memory_gb"], r["median_storage_gb"], r["low_spec_priority"], r["low_spec_candidates"])
            for r in by_genre
        ],
    )

    # 图 05：硬件适配分层（全目录）
    tier_color = {
        "低配优先": TEAL, "低配可考虑": LIGHT_TEAL, "高于低配": CORAL,
        "待核实": GOLD, "信息不足": "#94A3B8", "非PC游戏": "#CBD5E1",
    }
    fig, ax = plt.subplots(figsize=(10.8, 5.7))
    labels = [r[0] for r in tier_rows]
    vals = [r[1] for r in tier_rows]
    bars = ax.barh(range(len(labels)), vals, color=[tier_color[t] for t in labels], height=0.62, zorder=3)
    ax.set_yticks(range(len(labels)))
    ax.set_yticklabels(labels)
    ax.invert_yaxis()
    _clean_axes(ax, axis="x")
    ax.set_xlabel("游戏数量（款）", color=MUTED, labelpad=10)
    ax.set_xlim(0, max(vals) * 1.25 if vals else 1)
    ax.xaxis.set_major_locator(MaxNLocator(integer=True))
    for bar, value, share in zip(bars, vals, [r[2] for r in tier_rows]):
        ax.text(value + max(vals) * 0.012, bar.get_y() + bar.get_height() / 2,
                f"{value}  ({_pct(share)})", va="center", ha="left", color=NAVY, fontweight="bold")
    _set_title(
        fig, "PC 游戏低配置适配分层",
        "“低配优先/可考虑”仅适用于公开最低规格完整且数值可核的 PC 游戏；不等同于实测帧率",
        footnote,
    )
    fig.subplots_adjust(left=0.16, right=0.97, top=0.83, bottom=0.15)
    _save(fig, config.CHART_DIR / "05_hardware_tiers.png")

    # 图 06：低配候选按类型堆叠
    low_genre_counts = []
    for genre in all_genres:
        n_pri = sum(1 for g in low_candidates if (g["genre"] or "未知") == genre and g["hardware_tier"] == "低配优先")
        n_con = sum(1 for g in low_candidates if (g["genre"] or "未知") == genre and g["hardware_tier"] == "低配可考虑")
        if n_pri + n_con:
            low_genre_counts.append((genre, n_pri, n_con))
    low_genre_counts.sort(key=lambda r: (-(r[1] + r[2]), r[0]))
    low_plot = low_genre_counts[:10]
    fig, ax = plt.subplots(figsize=(11.0, 6.3))
    y_pos = list(range(len(low_plot)))
    pri_vals = [r[1] for r in low_plot]
    con_vals = [r[2] for r in low_plot]
    ax.barh(y_pos, pri_vals, color=TEAL, height=0.64, label="低配优先", zorder=3)
    ax.barh(y_pos, con_vals, left=pri_vals, color=LIGHT_TEAL, height=0.64, label="低配可考虑", zorder=3)
    ax.set_yticks(y_pos)
    ax.set_yticklabels([r[0] for r in low_plot])
    ax.invert_yaxis()
    _clean_axes(ax, axis="x")
    ax.set_xlabel("游戏数量（款）", color=MUTED, labelpad=10)
    ax.xaxis.set_major_locator(MaxNLocator(integer=True))
    totals = [a + b for a, b in zip(pri_vals, con_vals)]
    ax.set_xlim(0, max(totals) * 1.23 if totals else 1)
    for i, (a, b) in enumerate(zip(pri_vals, con_vals)):
        if a:
            ax.text(a / 2, i, str(a), ha="center", va="center", color=WHITE, fontsize=10, fontweight="bold")
        if b:
            ax.text(a + b / 2, i, str(b), ha="center", va="center", color=NAVY, fontsize=10)
        ax.text(a + b + max(totals) * 0.012, i, f"合计 {a + b}", va="center", ha="left", color=NAVY, fontweight="bold")
    ax.legend(loc="lower right", frameon=False, ncol=2)
    _set_title(
        fig, f"低配候选游戏集中在哪些类型（Top {len(low_plot)}）",
        f"低配候选 = 低配优先 + 低配可考虑，共 {len(low_candidates)} 款 PC 游戏；数字为按最低内存/存储门槛的初筛",
        footnote,
    )
    fig.subplots_adjust(left=0.16, right=0.97, top=0.84, bottom=0.14)
    _save(fig, config.CHART_DIR / "06_low_spec_genres.png")

    # 图 07：各类型内存中位数（样本≥阈值）
    mem_plot = [r for r in by_genre if r["memory_samples"] >= config.MIN_GENRE_MEMORY_SAMPLE and r["median_memory_gb"] is not None]
    mem_plot.sort(key=lambda r: (-r["median_memory_gb"], r["genre"]))
    mem_plot = mem_plot[:14]
    fig, ax = plt.subplots(figsize=(11.0, 6.3))
    y_pos = list(range(len(mem_plot)))
    vals = [r["median_memory_gb"] for r in mem_plot]
    bars = ax.barh(y_pos, vals, color=[NAVY if i == 0 else TEAL for i in range(len(mem_plot))], height=0.64, zorder=3)
    ax.set_yticks(y_pos)
    ax.set_yticklabels([f"{r['genre']}  (n={r['memory_samples']})" for r in mem_plot])
    ax.invert_yaxis()
    _clean_axes(ax, axis="x")
    ax.set_xlabel("最低内存要求的中位数（GB）", color=MUTED, labelpad=10)
    ax.set_xlim(0, max(vals) * 1.24 if vals and max(vals) > 0 else 1)
    for bar, value in zip(bars, vals):
        ax.text(value + (max(vals) * 0.012 if max(vals) > 0 else 0.05), bar.get_y() + bar.get_height() / 2,
                _gb(value), va="center", ha="left", color=NAVY, fontweight="bold")
    _set_title(
        fig, "各游戏类型的最低内存要求中位数",
        f"仅统计最低内存为单一、可解析、合理数值的 PC 游戏；仅展示有效样本 ≥ {config.MIN_GENRE_MEMORY_SAMPLE} 的类型",
        footnote,
    )
    fig.subplots_adjust(left=0.19, right=0.97, top=0.83, bottom=0.14)
    _save(fig, config.CHART_DIR / "07_memory_by_genre.png")

    # Q4 结论
    examples = "、".join(f"{g['title']}（{_gb(g['min_memory_gb'])} 内存 / {_gb(g['min_storage_gb'])} 存储）" for g in priority[:4])
    q4_answer = (
        f"按公开最低配置初筛，{len(pc_games)} 款 PC 游戏中，{len(priority)} 款进入“低配优先”"
        f"（规格完整且最低内存≤{config.LOW_SPEC_RAM_GB:g}GB、存储≤{config.LOW_SPEC_STORAGE_GB:g}GB），"
        f"{len(consider)} 款为“低配可考虑”（规格完整且内存≤{config.RELAXED_RAM_GB:g}GB、存储≤{config.RELAXED_STORAGE_GB:g}GB），"
        f"合计 {len(low_candidates)} 款候选。优先代表：{examples}。"
        f"另有 {tier_counter.get('待核实', 0)} 款规格文本待核实、{tier_counter.get('信息不足', 0)} 款硬件信息不足，未纳入自动推荐。"
    )
    q4_detail = (
        "分级规则：仅 PC（含 PC+浏览器）参与。① 五项最低规格均非空/非占位符；② 内存、存储可解析，非多值歧义、非可疑值；"
        f"③ 低配优先=内存≤{config.LOW_SPEC_RAM_GB:g}GB且存储≤{config.LOW_SPEC_STORAGE_GB:g}GB；"
        f"低配可考虑=未达优先但内存≤{config.RELAXED_RAM_GB:g}GB且存储≤{config.RELAXED_STORAGE_GB:g}GB；否则高于低配。"
        "CPU、显卡、OS 为自由文本，不做性能打分，已在低配清单逐款保留原文。最低配置是站点声明而非实际测试，不能保证同等流畅度。"
    )

    answers = [
        ("q1", "哪些游戏类型数量最多？", q1_answer, q1_detail),
        ("q2", "哪些开发商开发的游戏最多？", q2_answer, q2_detail),
        ("q3", f"最近五年（{start_year}–{end_year}），各类型游戏发行数量有什么变化？", q3_answer, q3_detail),
        ("q4", "哪些游戏适合配置较低的电脑运行？", q4_answer, q4_detail),
    ]
    conn.executemany("INSERT INTO analysis_answers VALUES (?,?,?,?)", answers)
    generated = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    meta_updates = {
        "analysis_generated_at": generated,
        "analysis_as_of_date": as_of_date,
        "analysis_trend_start_year": str(start_year),
        "analysis_trend_end_year": str(end_year),
        "analysis_trend_years": str(config.TREND_YEARS),
        "analysis_low_spec_ram_gb": str(config.LOW_SPEC_RAM_GB),
        "analysis_low_spec_storage_gb": str(config.LOW_SPEC_STORAGE_GB),
        "analysis_relaxed_ram_gb": str(config.RELAXED_RAM_GB),
        "analysis_relaxed_storage_gb": str(config.RELAXED_STORAGE_GB),
    }
    conn.executemany("INSERT OR REPLACE INTO meta(key,value) VALUES (?,?)", list(meta_updates.items()))
    conn.commit()
    conn.close()

    print("分析完成：")
    for key, question, answer, _detail in answers:
        print(f"[{key}] {question}\n    {answer}")
    print(f"图表已生成：{config.CHART_DIR}")
    return answers


if __name__ == "__main__":
    analyze()
