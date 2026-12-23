"""采集 FreeToGame 公开 JSON API：目录 + 每个游戏的详情。

关键机制
- 限速：串行请求，任意两次请求间隔不小于 config.MIN_INTERVAL 秒。
- 重试：超时、连接错误、429、5xx 按指数退避重试；尊重 Retry-After；其他 4xx 不重试。
- 断点续传：每个详情成功后立即落盘并提交 SQLite；中断后重跑只补缺失/失败/过期项。
- 增量更新：目录变化会重抓对应详情；也可用 --full-refresh 全量刷新详情。
- 保留历史：raw_games 保存当前原始 JSON；raw_snapshots 按运行批次保留历次目录和详情原始响应。
- 下架处理：不在最新目录中的游戏标记 is_active=0，保留历史但不计入当前分析。
"""
import hashlib
import json
import sqlite3
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

import requests

import config

SESSION = requests.Session()
SESSION.headers.update(config.HEADERS)

_last_request_ts = 0.0
_stats = {"requests": 0, "retries": 0, "failed": 0}

SCHEMA = """
CREATE TABLE IF NOT EXISTS raw_games (
    id                INTEGER PRIMARY KEY,
    list_json         TEXT NOT NULL,
    content_hash      TEXT NOT NULL,
    list_fetched_at   TEXT NOT NULL,
    detail_json       TEXT,
    detail_hash       TEXT,
    detail_status     TEXT,
    detail_error      TEXT,
    detail_stale      INTEGER NOT NULL DEFAULT 0,
    detail_fetched_at TEXT,
    is_active         INTEGER NOT NULL DEFAULT 1,
    delisted_at       TEXT
);
CREATE TABLE IF NOT EXISTS meta (
    key   TEXT PRIMARY KEY,
    value TEXT
);
CREATE TABLE IF NOT EXISTS collection_runs (
    run_id          INTEGER PRIMARY KEY AUTOINCREMENT,
    started_at      TEXT NOT NULL,
    finished_at     TEXT,
    status          TEXT NOT NULL DEFAULT 'running',
    full_refresh    INTEGER NOT NULL DEFAULT 0,
    list_count      INTEGER NOT NULL DEFAULT 0,
    detail_ok       INTEGER NOT NULL DEFAULT 0,
    detail_failed   INTEGER NOT NULL DEFAULT 0,
    detail_skipped  INTEGER NOT NULL DEFAULT 0,
    http_requests   INTEGER NOT NULL DEFAULT 0,
    retries         INTEGER NOT NULL DEFAULT 0,
    note            TEXT
);
CREATE TABLE IF NOT EXISTS raw_snapshots (
    snapshot_id  INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id       INTEGER NOT NULL,
    kind         TEXT NOT NULL CHECK (kind IN ('catalog', 'detail')),
    game_id      INTEGER NOT NULL DEFAULT 0,
    fetched_at   TEXT NOT NULL,
    content_hash TEXT NOT NULL,
    payload_json TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_raw_snapshots_run ON raw_snapshots(run_id, kind);
CREATE INDEX IF NOT EXISTS idx_raw_snapshots_game ON raw_snapshots(game_id, kind);
"""


def log(msg):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def _now():
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _hash(obj):
    return hashlib.sha256(
        json.dumps(obj, sort_keys=True, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    ).hexdigest()


def _atomic_write(path, text):
    path = Path(path)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(text, encoding="utf-8")
    tmp.replace(path)


def connect():
    """打开数据库并确保原始数据表存在；兼容旧版数据库的字段升级。"""
    for folder in (config.DATA_DIR, config.RAW_DIR, config.RAW_DETAIL_DIR, config.OUTPUT_DIR):
        folder.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(config.DB_PATH)
    conn.executescript(SCHEMA)
    columns = {row[1] for row in conn.execute("PRAGMA table_info(raw_games)")}
    if "is_active" not in columns:
        conn.execute("ALTER TABLE raw_games ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1")
    if "delisted_at" not in columns:
        conn.execute("ALTER TABLE raw_games ADD COLUMN delisted_at TEXT")
    conn.commit()
    return conn


def _wait_rate_limit():
    global _last_request_ts
    gap = time.monotonic() - _last_request_ts
    if gap < config.MIN_INTERVAL:
        time.sleep(config.MIN_INTERVAL - gap)
    _last_request_ts = time.monotonic()


def _backoff(attempt, resp=None):
    if resp is not None:
        raw_ra = resp.headers.get("Retry-After")
        if raw_ra:
            try:
                return min(max(float(raw_ra), 0.0), config.MAX_RETRY_AFTER)
            except ValueError:
                pass
    return config.RETRY_BACKOFF ** attempt


def fetch_json(url):
    """GET 一个 JSON 地址，返回 (status_code, parsed_json)。重试耗尽后抛 RuntimeError。"""
    last_err = None
    for attempt in range(1, config.MAX_ATTEMPTS + 1):
        _wait_rate_limit()
        _stats["requests"] += 1
        try:
            resp = SESSION.get(url, timeout=config.TIMEOUT)
        except requests.RequestException as exc:
            last_err = f"{type(exc).__name__}: {exc}"
            if attempt < config.MAX_ATTEMPTS:
                wait = _backoff(attempt)
                _stats["retries"] += 1
                log(f"  retry {attempt}/{config.MAX_ATTEMPTS} {url} -> {last_err}, wait {wait:.1f}s")
                time.sleep(wait)
                continue
            raise RuntimeError(f"{url}: {last_err}") from exc

        if resp.status_code == 200:
            try:
                return resp.status_code, resp.json()
            except ValueError as exc:
                last_err = f"bad JSON: {exc}"
                if attempt < config.MAX_ATTEMPTS:
                    wait = _backoff(attempt)
                    _stats["retries"] += 1
                    log(f"  retry {attempt}/{config.MAX_ATTEMPTS} {url} -> {last_err}, wait {wait:.1f}s")
                    time.sleep(wait)
                    continue
                raise RuntimeError(f"{url}: {last_err}") from exc

        if resp.status_code == 429 or 500 <= resp.status_code < 600:
            last_err = f"HTTP {resp.status_code}"
            if attempt < config.MAX_ATTEMPTS:
                wait = _backoff(attempt, resp)
                _stats["retries"] += 1
                log(f"  retry {attempt}/{config.MAX_ATTEMPTS} {url} -> {last_err}, wait {wait:.1f}s")
                time.sleep(wait)
                continue
            raise RuntimeError(f"{url}: {last_err}")

        # 其他 4xx 属于确定性客户端错误，不重试。
        raise RuntimeError(f"{url}: HTTP {resp.status_code} (不重试)")

    raise RuntimeError(f"{url}: {last_err}")


def _snapshot(conn, run_id, kind, game_id, fetched_at, obj):
    conn.execute(
        "INSERT INTO raw_snapshots(run_id, kind, game_id, fetched_at, content_hash, payload_json) "
        "VALUES (?,?,?,?,?,?)",
        (run_id, kind, game_id, fetched_at, _hash(obj), json.dumps(obj, ensure_ascii=False)),
    )


def collect(full_refresh=False, retry_failed=True):
    """执行一次采集；返回本次运行摘要（同时写入 data/state.json）。"""
    global _stats, _last_request_ts
    _stats = {"requests": 0, "retries": 0, "failed": 0}
    _last_request_ts = 0.0

    conn = connect()
    started = _now()
    cur = conn.execute(
        "INSERT INTO collection_runs(started_at, status, full_refresh) VALUES (?,?,?)",
        (started, "running", int(bool(full_refresh))),
    )
    run_id = cur.lastrowid
    conn.commit()

    # ---------- 1. 目录 ----------
    log(f"拉取目录接口 {config.LIST_URL}")
    try:
        status, items = fetch_json(config.LIST_URL)
        if not isinstance(items, list):
            raise RuntimeError("目录接口返回的不是数组")
    except Exception as exc:
        conn.execute(
            "UPDATE collection_runs SET finished_at=?, status='failed', note=?, http_requests=?, retries=? "
            "WHERE run_id=?",
            (_now(), str(exc)[:500], _stats["requests"], _stats["retries"], run_id),
        )
        conn.commit()
        conn.close()
        raise

    now = _now()
    _atomic_write(
        config.RAW_LIST_PATH,
        json.dumps(
            {"fetched_at": now, "source": config.LIST_URL, "items": items},
            ensure_ascii=False,
            indent=1,
        ),
    )
    _snapshot(conn, run_id, "catalog", 0, now, items)
    log(f"目录共 {len(items)} 条（HTTP {status}）")

    # ---------- 2. 把目录 upsert 到 raw_games，并处理下架 ----------
    new_cnt = changed_cnt = reactivated_cnt = 0
    active_ids = set()
    for item in items:
        if not isinstance(item, dict) or item.get("id") is None:
            log(f"  [skip] 目录项缺少 id: {str(item)[:120]}")
            continue
        gid = int(item["id"])
        active_ids.add(gid)
        item_hash = _hash(item)
        row = conn.execute(
            "SELECT content_hash, detail_json, is_active FROM raw_games WHERE id=?", (gid,)
        ).fetchone()
        list_json = json.dumps(item, ensure_ascii=False)
        if row is None:
            conn.execute(
                "INSERT INTO raw_games(id, list_json, content_hash, list_fetched_at, is_active) "
                "VALUES (?,?,?,?,1)",
                (gid, list_json, item_hash, now),
            )
            new_cnt += 1
        elif row[0] != item_hash:
            conn.execute(
                "UPDATE raw_games SET list_json=?, content_hash=?, list_fetched_at=?, is_active=1, "
                "delisted_at=NULL, detail_stale=CASE WHEN detail_json IS NULL THEN 0 ELSE 1 END WHERE id=?",
                (list_json, item_hash, now, gid),
            )
            changed_cnt += 1
        elif not row[2]:
            conn.execute(
                "UPDATE raw_games SET list_json=?, list_fetched_at=?, is_active=1, delisted_at=NULL, "
                "detail_stale=CASE WHEN detail_json IS NULL THEN 0 ELSE 1 END WHERE id=?",
                (list_json, now, gid),
            )
            reactivated_cnt += 1
        else:
            conn.execute(
                "UPDATE raw_games SET list_json=?, list_fetched_at=? WHERE id=?", (list_json, now, gid)
            )

    # 旧版数据库可能保留了已不在目录中的项；本次目录中没有的当前活跃项全部下架。
    inactive_candidates = [
        r[0]
        for r in conn.execute("SELECT id FROM raw_games WHERE is_active=1").fetchall()
        if r[0] not in active_ids
    ]
    for gid in inactive_candidates:
        conn.execute(
            "UPDATE raw_games SET is_active=0, delisted_at=?, "
            "detail_stale=CASE WHEN detail_json IS NULL THEN detail_stale ELSE 1 END WHERE id=?",
            (now, gid),
        )
    conn.commit()
    log(
        f"目录比对：新增 {new_cnt}，内容变动 {changed_cnt}，重新上架 {reactivated_cnt}，"
        f"本轮下架 {len(inactive_candidates)}"
    )

    # ---------- 3. 选择要抓取的详情 ----------
    if full_refresh:
        where = "1=1"
    elif retry_failed:
        where = "detail_json IS NULL OR detail_stale=1 OR detail_error IS NOT NULL"
    else:
        # 不重试已知失败项时，即使它没有详情也不应再次请求。
        where = "detail_error IS NULL AND (detail_json IS NULL OR detail_stale=1)"
    pending = conn.execute(
        f"SELECT id FROM raw_games WHERE is_active=1 AND ({where}) ORDER BY id"
    ).fetchall()
    log(f"待抓详情 {len(pending)} 条" + ("（全量刷新）" if full_refresh else "（仅缺失/变化/上次失败）"))

    ok = fail = 0
    for i, (gid,) in enumerate(pending, 1):
        url = config.DETAIL_URL.format(id=gid)
        try:
            _st, detail = fetch_json(url)
            if not isinstance(detail, dict):
                raise ValueError("详情接口返回的不是对象")
            if str(detail.get("id")) != str(gid):
                raise ValueError(f"详情 id 不匹配：请求 {gid}，返回 {detail.get('id')}")
        except (RuntimeError, ValueError) as exc:
            _stats["failed"] += 1
            fail += 1
            conn.execute(
                "UPDATE raw_games SET detail_error=?, detail_status='failed', "
                "detail_stale=CASE WHEN detail_json IS NULL THEN detail_stale ELSE 1 END WHERE id=?",
                (str(exc)[:1000], gid),
            )
            conn.commit()
            log(f"  [{i}/{len(pending)}] id={gid} 失败: {str(exc)[:180]}")
            continue

        detail_json = json.dumps(detail, ensure_ascii=False)
        _atomic_write(config.RAW_DETAIL_DIR / f"{gid}.json", detail_json)
        fetched_at = _now()
        conn.execute(
            "UPDATE raw_games SET detail_json=?, detail_hash=?, detail_status='ok', detail_error=NULL, "
            "detail_stale=0, detail_fetched_at=? WHERE id=?",
            (detail_json, _hash(detail), fetched_at, gid),
        )
        _snapshot(conn, run_id, "detail", gid, fetched_at, detail)
        conn.commit()
        ok += 1
        if i % 25 == 0 or i == len(pending):
            log(f"  进度 {i}/{len(pending)}（本轮成功 {ok}，失败 {fail}）")

    # ---------- 4. 运行摘要 ----------
    finished = _now()
    total = conn.execute("SELECT COUNT(*) FROM raw_games").fetchone()[0]
    active_total = conn.execute("SELECT COUNT(*) FROM raw_games WHERE is_active=1").fetchone()[0]
    with_detail = conn.execute(
        "SELECT COUNT(*) FROM raw_games WHERE is_active=1 AND detail_json IS NOT NULL"
    ).fetchone()[0]
    fresh_detail = conn.execute(
        "SELECT COUNT(*) FROM raw_games WHERE is_active=1 AND detail_json IS NOT NULL AND detail_stale=0"
    ).fetchone()[0]
    failed_rows = conn.execute(
        "SELECT id, detail_error FROM raw_games WHERE is_active=1 AND detail_status='failed' ORDER BY id"
    ).fetchall()
    skipped = max(active_total - len(pending), 0)
    conn.execute(
        "UPDATE collection_runs SET finished_at=?, status='completed', list_count=?, detail_ok=?, "
        "detail_failed=?, detail_skipped=?, http_requests=?, retries=? WHERE run_id=?",
        (finished, active_total, ok, fail, skipped, _stats["requests"], _stats["retries"], run_id),
    )
    conn.execute("INSERT OR REPLACE INTO meta(key,value) VALUES ('last_collect_at',?)", (finished,))
    conn.execute("INSERT OR REPLACE INTO meta(key,value) VALUES ('last_run_id',?)", (str(run_id),))
    conn.commit()
    conn.close()

    state = {
        "last_collect_at": finished,
        "run_id": run_id,
        "list_count": len(items),
        "active_total": active_total,
        "db_total": total,
        "inactive_total": total - active_total,
        "with_detail": with_detail,
        "fresh_detail": fresh_detail,
        "detail_fetched_this_run": ok,
        "detail_failed_this_run": fail,
        "detail_skipped_this_run": skipped,
        "failed_ids": [r[0] for r in failed_rows],
        "http_requests": _stats["requests"],
        "retries": _stats["retries"],
        "full_refresh": bool(full_refresh),
    }
    _atomic_write(config.STATE_PATH, json.dumps(state, ensure_ascii=False, indent=2))
    log(
        f"完成：当前上架 {active_total} 条，详情可用 {with_detail} 条（有效且未过期 {fresh_detail}），"
        f"本轮成功 {ok}，失败 {fail}，请求 {_stats['requests']} 次，重试 {_stats['retries']} 次"
    )
    if fail:
        log("存在失败条目；再次运行 collect 会自动只重试这些失败条目")
    return state


def detail_rows(conn, active_only=True):
    """返回 [(id, list_dict, detail_dict)]；默认只包含当前上架游戏。"""
    where = "WHERE is_active=1" if active_only else ""
    rows = conn.execute(f"SELECT id, list_json, detail_json FROM raw_games {where} ORDER BY id").fetchall()
    out = []
    for gid, list_json, detail_json in rows:
        out.append((gid, json.loads(list_json), json.loads(detail_json) if detail_json else {}))
    return out


if __name__ == "__main__":
    collect(full_refresh="--full-refresh" in sys.argv)
