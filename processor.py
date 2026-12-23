"""清洗原始数据并生成可审计的派生表。

输入：SQLite raw_games（最新目录 + 详情原始 JSON，仅当前上架游戏参与分析）
输出：SQLite games / screenshots / anomalies，以及 output/raw_games.csv（保留原值）
清洗表与异常表每次运行重建；原始表 raw_games / raw_snapshots 永不删除。
"""
import csv
import json
import sqlite3
from collections import Counter
from datetime import date, datetime, timezone

import collector
import config
from normalizers import (
    brand_for_developer_list,
    build_developer_mapping,
    classify_platform,
    clean_text,
    is_placeholder,
    normalize_date,
    parse_size_details,
    split_contributors,
)

SCHEMA = """
DROP TABLE IF EXISTS games;
DROP TABLE IF EXISTS screenshots;
DROP TABLE IF EXISTS anomalies;

CREATE TABLE games (
    id                INTEGER PRIMARY KEY,
    title             TEXT NOT NULL,
    genre             TEXT,
    platform_raw      TEXT,
    platform_type     TEXT NOT NULL,
    is_pc             INTEGER NOT NULL,
    is_browser        INTEGER NOT NULL,
    developer         TEXT,
    developer_brand   TEXT,
    publisher         TEXT,
    release_date      TEXT,
    release_year      INTEGER,
    short_description TEXT,
    description       TEXT,
    game_url          TEXT,
    profile_url       TEXT,
    thumbnail         TEXT,
    status            TEXT,
    min_os            TEXT,
    min_processor     TEXT,
    min_memory_raw    TEXT,
    min_memory_gb     REAL,
    min_graphics      TEXT,
    min_storage_raw   TEXT,
    min_storage_gb    REAL,
    spec_status       TEXT,
    hardware_tier     TEXT,
    screenshots       TEXT,
    screenshot_count  INTEGER NOT NULL DEFAULT 0,
    cleaned_at        TEXT NOT NULL
);

CREATE TABLE screenshots (
    game_id       INTEGER NOT NULL,
    screenshot_id INTEGER NOT NULL,
    image_url     TEXT NOT NULL,
    PRIMARY KEY (game_id, screenshot_id)
);

CREATE TABLE anomalies (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    game_id     INTEGER,
    game_title  TEXT,
    field       TEXT,
    issue_type  TEXT,
    raw_value   TEXT,
    description TEXT,
    handling    TEXT
);

CREATE INDEX idx_games_genre ON games(genre);
CREATE INDEX idx_games_year ON games(release_year);
CREATE INDEX idx_games_tier ON games(hardware_tier);
CREATE INDEX idx_anomalies_game ON anomalies(game_id);
"""

GAME_COLUMNS = [
    "id", "title", "genre", "platform_raw", "platform_type", "is_pc", "is_browser",
    "developer", "developer_brand", "publisher", "release_date", "release_year",
    "short_description", "description", "game_url", "profile_url", "thumbnail", "status",
    "min_os", "min_processor", "min_memory_raw", "min_memory_gb", "min_graphics",
    "min_storage_raw", "min_storage_gb", "spec_status", "hardware_tier", "screenshots",
    "screenshot_count", "cleaned_at",
]

RAW_FIELDS = [
    "id", "title", "genre", "platform", "publisher", "developer", "release_date",
    "short_description", "game_url", "freetogame_profile_url", "thumbnail",
    "detail_platform", "detail_status", "description", "min_os", "min_processor",
    "min_memory", "min_graphics", "min_storage", "screenshots_json",
    "list_fetched_at", "detail_fetched_at", "detail_status_code", "detail_error",
]


class AnomalyLog:
    def __init__(self):
        self.rows = []

    def add(self, game_id, title, field, issue_type, raw_value, description, handling):
        raw_text = "" if raw_value is None else str(raw_value)
        if len(raw_text) > 300:
            raw_text = raw_text[:297] + "..."
        self.rows.append(
            (game_id, title or "", field, issue_type, raw_text, description, handling)
        )


def _within(value, strict, limit):
    """value 是否满足 <= limit；strict=True 表示原文是 >value 的下界。"""
    if value is None:
        return False
    epsilon = 1e-9
    return value < limit - epsilon or (abs(value - limit) <= epsilon and not strict)


def _spec_assessment(is_pc, spec_values, memory, storage, flags):
    """返回 (spec_status, hardware_tier)。

    spec_values 为 OS/CPU/内存原文/显卡/存储原文 清理后的五元组。
    只有五项均有效、内存/存储可解析且不存在多值/可疑数值时才自动分层。
    """
    if not is_pc:
        return "不适用", "非PC游戏"
    fields_ok = all(not is_placeholder(v) for v in spec_values)
    numeric_ok = memory["value_gb"] is not None and storage["value_gb"] is not None
    if not fields_ok or not numeric_ok:
        return "信息不足", "信息不足"
    if flags["memory_suspicious"] or flags["storage_suspicious"]:
        return "待核实", "待核实"
    if flags["memory_ambiguous"] or flags["storage_ambiguous"]:
        return "待核实", "待核实"
    if _within(memory["value_gb"], memory["strict"], config.LOW_SPEC_RAM_GB) and _within(
        storage["value_gb"], storage["strict"], config.LOW_SPEC_STORAGE_GB
    ):
        return "完整", "低配优先"
    if _within(memory["value_gb"], memory["strict"], config.RELAXED_RAM_GB) and _within(
        storage["value_gb"], storage["strict"], config.RELAXED_STORAGE_GB
    ):
        return "完整", "低配可考虑"
    return "完整", "高于低配"


def clean_all():
    conn = collector.connect()
    raw = collector.detail_rows(conn, active_only=True)
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    today = date.today()
    anomalies = AnomalyLog()
    games = {}

    def picked(lst, det, key, detail_only=False):
        if detail_only:
            value = det.get(key)
        else:
            value = lst.get(key) if lst.get(key) not in (None, "") else det.get(key)
        return clean_text(value) if isinstance(value, str) else value

    developer_values = []
    for _gid, lst, det in raw:
        raw_dev = picked(lst, det, "developer")
        developer_values.append(raw_dev or "")
    dev_mapping = build_developer_mapping(developer_values)

    shots = []
    seen_title_platform = {}

    for gid, lst, det in raw:
        title = clean_text(lst.get("title") or det.get("title") or "")
        has_detail = bool(det)

        # ---------- 基本字段：目录优先，详情补充 ----------
        genre_raw = lst.get("genre") if lst.get("genre") is not None else det.get("genre")
        genre = clean_text(genre_raw)
        if genre_raw is not None and str(genre_raw) != genre:
            anomalies.add(gid, title, "genre", "dirty", genre_raw, "类型字段含多余空白", f"规范化 -> {genre!r}")

        platform_raw = clean_text(lst.get("platform") if lst.get("platform") else det.get("platform"))
        platform_type, is_pc, is_browser = classify_platform(platform_raw)
        if platform_type == "Unknown":
            anomalies.add(gid, title, "platform", "invalid", platform_raw, "无法识别运行平台", "platform_type=Unknown")

        release_raw = lst.get("release_date") if lst.get("release_date") else det.get("release_date")
        release_date, date_err, d_obj = normalize_date(release_raw)
        if date_err == "missing":
            anomalies.add(gid, title, "release_date", "missing", release_raw, "缺少发行日期", "置空，不计入年度趋势")
        elif date_err:
            anomalies.add(gid, title, "release_date", "invalid", release_raw, date_err, "置空")
        elif d_obj.year < 1990 or d_obj > today:
            anomalies.add(
                gid, title, "release_date", "suspicious", release_raw,
                "发行日期早于1990年或晚于采集日，疑似占位/错误数据",
                "保留原值，但在年度统计前请人工复核",
            )

        developer = clean_text(picked(lst, det, "developer"))
        publisher = clean_text(picked(lst, det, "publisher"))
        short_desc = clean_text(picked(lst, det, "short_description"))
        description = clean_text(picked(lst, det, "description", detail_only=True))
        game_url = clean_text(picked(lst, det, "game_url"))
        profile_url = clean_text(picked(lst, det, "freetogame_profile_url"))
        thumbnail = clean_text(picked(lst, det, "thumbnail"))
        status = clean_text(det.get("status"))

        for fname, val in (("developer", developer), ("publisher", publisher),
                           ("short_description", short_desc), ("game_url", game_url),
                           ("freetogame_profile_url", profile_url), ("thumbnail", thumbnail)):
            if not val:
                anomalies.add(gid, title, fname, "missing", "", f"缺少字段 {fname}", "保留空值")

        # 开发商可包含联合开发（逗号分隔）；公司后缀不拆，别名归并见 normalizers.py。
        brands, _raw_names = brand_for_developer_list(developer, dev_mapping)
        developer_brand = "; ".join(brands)

        # ---------- 最低系统要求 ----------
        min_os = min_processor = min_graphics = ""
        min_memory_raw = min_storage_raw = ""
        min_memory_gb = min_storage_gb = None
        memory_info = {"value_gb": None, "values_gb": [], "multi": False, "strict": False}
        storage_info = {"value_gb": None, "values_gb": [], "multi": False, "strict": False}
        flags = {
            "memory_suspicious": False, "storage_suspicious": False,
            "memory_ambiguous": False, "storage_ambiguous": False,
        }
        msr = det.get("minimum_system_requirements") if has_detail else None

        if not has_detail:
            anomalies.add(
                gid, title, "detail", "missing", "",
                "详情接口未成功采集；当前仅有目录字段",
                "简介全文、最低系统要求和截图置空；保留目录基础信息并纳入基础统计",
            )
        elif not isinstance(msr, dict) or not msr:
            anomalies.add(
                gid, title, "minimum_system_requirements", "missing", "",
                "详情接口未提供最低系统要求", "五项规格置空；不参与硬件统计",
            )
        else:
            raw_msr = {k: msr.get(k) for k in ("os", "processor", "memory", "graphics", "storage")}
            cleaned = {k: clean_text(v) for k, v in raw_msr.items()}

            for key, field, label in (
                ("os", "min_os", "最低操作系统"), ("processor", "min_processor", "最低处理器"),
                ("graphics", "min_graphics", "最低显卡"), ("memory", "min_memory", "最低内存"),
                ("storage", "min_storage", "最低存储"),
            ):
                value = cleaned[key]
                if not value:
                    anomalies.add(gid, title, field, "missing", raw_msr[key], f"缺少{label}要求", "置空，不参与硬件统计")
                elif is_placeholder(raw_msr[key]):
                    anomalies.add(gid, title, field, "invalid", raw_msr[key], f"{label}为占位符/无效文本", "按缺失处理，不参与硬件统计")

            min_os = "" if is_placeholder(cleaned["os"]) else cleaned["os"]
            min_processor = "" if is_placeholder(cleaned["processor"]) else cleaned["processor"]
            min_graphics = "" if is_placeholder(cleaned["graphics"]) else cleaned["graphics"]

            # 内存
            if cleaned["memory"] and not is_placeholder(raw_msr["memory"]):
                min_memory_raw = cleaned["memory"]
                memory_info = parse_size_details(raw_msr["memory"])
                min_memory_gb = memory_info["value_gb"]
                if min_memory_gb is None:
                    anomalies.add(gid, title, "min_memory", "invalid", raw_msr["memory"], "无法从文本提取内存容量", "置空，保留原文")
                elif min_memory_gb < 0.05 or min_memory_gb > 64:
                    flags["memory_suspicious"] = True
                    anomalies.add(
                        gid, title, "min_memory", "suspicious", raw_msr["memory"],
                        f"换算后的最低内存 {min_memory_gb} GB 不合常理",
                        "保留换算值供核查，不参与低配自动分层/内存类型均值",
                    )
                elif memory_info["multi"]:
                    flags["memory_ambiguous"] = True
                    shown = " / ".join(str(v) for v in memory_info["values_gb"])
                    anomalies.add(
                        gid, title, "min_memory", "ambiguous", raw_msr["memory"],
                        f"同一文本包含多个替代要求（{shown} GB，常见于按操作系统分列）",
                        f"min_memory_gb 保守记录最大值 {min_memory_gb} GB；不参与低配自动分层/内存类型均值",
                    )
            # 存储
            if cleaned["storage"] and not is_placeholder(raw_msr["storage"]):
                min_storage_raw = cleaned["storage"]
                storage_info = parse_size_details(raw_msr["storage"])
                value = storage_info["value_gb"]
                min_storage_gb = value if value is not None and value <= 1024 else None
                if value is None:
                    anomalies.add(gid, title, "min_storage", "invalid", raw_msr["storage"], "无法从文本提取存储容量", "置空，保留原文")
                elif value > 1024:
                    anomalies.add(gid, title, "min_storage", "invalid", raw_msr["storage"], f"换算后的存储 {value} GB 超出合理范围", "置空，保留原文")
                elif value < 0.005:
                    flags["storage_suspicious"] = True
                    anomalies.add(
                        gid, title, "min_storage", "suspicious", raw_msr["storage"],
                        f"换算后的最低存储 {value} GB 不合常理",
                        "保留换算值供核查，不参与低配自动分层",
                    )
                elif storage_info["multi"]:
                    flags["storage_ambiguous"] = True
                    shown = " / ".join(str(v) for v in storage_info["values_gb"])
                    anomalies.add(
                        gid, title, "min_storage", "ambiguous", raw_msr["storage"],
                        f"同一文本包含多个存储数值（{shown} GB）",
                        f"min_storage_gb 保守记录最大值 {min_storage_gb} GB；不参与低配自动分层",
                    )

        spec_values = (min_os, min_processor, min_memory_raw, min_graphics, min_storage_raw)
        spec_status, hardware_tier = _spec_assessment(
            is_pc, spec_values, memory_info, storage_info, flags
        )

        # ---------- 截图 ----------
        shot_list = det.get("screenshots") or []
        shot_urls = []
        if has_detail and not shot_list:
            anomalies.add(gid, title, "screenshots", "missing", "", "没有游戏截图", "screenshot_count=0")
        for idx, shot in enumerate(shot_list, 1):
            if not isinstance(shot, dict):
                continue
            img = clean_text(shot.get("image"))
            sid = shot.get("id")
            if img:
                shot_urls.append(img)
                try:
                    sid_num = int(sid)
                except (TypeError, ValueError):
                    sid_num = idx
                shots.append((gid, sid_num, img))

        # ---------- 主键去重与疑似同名同平台 ----------
        tp_key = (title.casefold(), platform_raw.casefold())
        if tp_key in seen_title_platform:
            anomalies.add(
                gid, title, "id", "duplicate", f"title={title}, platform={platform_raw}",
                f"与 id={seen_title_platform[tp_key]} 同名同平台，疑似重复记录",
                "按游戏 ID 去重，保留两条独立记录，不擅自合并",
            )
        else:
            seen_title_platform[tp_key] = gid
        if gid in games:
            anomalies.add(gid, title, "id", "duplicate", gid, "游戏 ID 重复", "保留首次出现的版本")
            continue

        games[gid] = {
            "id": gid,
            "title": title,
            "genre": genre,
            "platform_raw": platform_raw,
            "platform_type": platform_type,
            "is_pc": is_pc,
            "is_browser": is_browser,
            "developer": developer,
            "developer_brand": developer_brand,
            "publisher": publisher,
            "release_date": release_date,
            "release_year": d_obj.year if d_obj else None,
            "short_description": short_desc,
            "description": description,
            "game_url": game_url,
            "profile_url": profile_url,
            "thumbnail": thumbnail,
            "status": status,
            "min_os": min_os,
            "min_processor": min_processor,
            "min_memory_raw": min_memory_raw,
            "min_memory_gb": min_memory_gb,
            "min_graphics": min_graphics,
            "min_storage_raw": min_storage_raw,
            "min_storage_gb": min_storage_gb,
            "spec_status": spec_status,
            "hardware_tier": hardware_tier,
            "screenshots": ";".join(shot_urls),
            "screenshot_count": len(shot_urls),
            "cleaned_at": now,
        }

    # ---------- 重建派生表（幂等） ----------
    conn.executescript(SCHEMA)
    conn.executemany(
        f"INSERT INTO games ({','.join(GAME_COLUMNS)}) VALUES ({','.join(['?'] * len(GAME_COLUMNS))})",
        [tuple(games[k][col] for col in GAME_COLUMNS) for k in sorted(games)],
    )
    conn.executemany("INSERT INTO screenshots(game_id, screenshot_id, image_url) VALUES (?,?,?)", shots)
    conn.executemany(
        "INSERT INTO anomalies(game_id, game_title, field, issue_type, raw_value, description, handling) "
        "VALUES (?,?,?,?,?,?,?)",
        anomalies.rows,
    )
    conn.execute("INSERT OR REPLACE INTO meta(key,value) VALUES ('last_process_at',?)", (now,))
    conn.commit()

    # ---------- 原始数据扁平化 CSV（原值，不做单位换算/别名规并） ----------
    meta_cur = conn.execute(
        "SELECT id, list_fetched_at, detail_fetched_at, detail_status, detail_error FROM raw_games"
    )
    meta_cols = [d[0] for d in meta_cur.description]
    raw_meta = {row[0]: dict(zip(meta_cols, row)) for row in meta_cur.fetchall()}
    raw_rows = []
    for gid, lst, det in raw:
        msr = det.get("minimum_system_requirements") if isinstance(det, dict) else None
        if not isinstance(msr, dict):
            msr = {}
        meta = raw_meta.get(gid, {})
        raw_rows.append({
            "id": gid,
            "title": lst.get("title", ""),
            "genre": lst.get("genre", ""),
            "platform": lst.get("platform", ""),
            "publisher": lst.get("publisher", ""),
            "developer": lst.get("developer", ""),
            "release_date": lst.get("release_date", ""),
            "short_description": lst.get("short_description", ""),
            "game_url": lst.get("game_url", ""),
            "freetogame_profile_url": lst.get("freetogame_profile_url", ""),
            "thumbnail": lst.get("thumbnail", ""),
            "detail_platform": det.get("platform", ""),
            "detail_status": det.get("status", ""),
            "description": det.get("description", ""),
            "min_os": msr.get("os", ""),
            "min_processor": msr.get("processor", ""),
            "min_memory": msr.get("memory", ""),
            "min_graphics": msr.get("graphics", ""),
            "min_storage": msr.get("storage", ""),
            "screenshots_json": json.dumps(det.get("screenshots") or [], ensure_ascii=False),
            "list_fetched_at": meta.get("list_fetched_at", ""),
            "detail_fetched_at": meta.get("detail_fetched_at", "") or "",
            "detail_status_code": meta.get("detail_status", "") or "",
            "detail_error": meta.get("detail_error", "") or "",
        })

    config.OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with open(config.RAW_CSV_PATH, "w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=RAW_FIELDS)
        writer.writeheader()
        writer.writerows(raw_rows)

    conn.close()
    tier_counts = Counter(g["hardware_tier"] for g in games.values())
    print(f"清洗完成：游戏 {len(games)} 条，截图 {len(shots)} 张，异常记录 {len(anomalies.rows)} 条")
    print("硬件适配分层：" + "，".join(f"{k} {v}" for k, v in tier_counts.most_common()))
    print(f"原始数据已导出：{config.RAW_CSV_PATH}")
    print("异常类型分布：" + str(dict(Counter((r[3]) for r in anomalies.rows).most_common())))
    return {"games": len(games), "screenshots": len(shots), "anomalies": len(anomalies.rows)}


if __name__ == "__main__":
    clean_all()
