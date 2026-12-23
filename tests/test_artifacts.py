import json
import sqlite3
import sys
import unittest
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import config  # noqa: E402
from normalizers import brand_for_developer_list, build_developer_mapping  # noqa: E402


@unittest.skipUnless(config.DB_PATH.exists(), "先运行 python main.py update 生成数据库")
class DatabaseIntegrityTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.conn = sqlite3.connect(config.DB_PATH)
        cls.conn.row_factory = sqlite3.Row
        cls.games = [dict(r) for r in cls.conn.execute("SELECT * FROM games ORDER BY id")]

    @classmethod
    def tearDownClass(cls):
        cls.conn.close()

    def scalar(self, sql, params=()):
        return self.conn.execute(sql, params).fetchone()[0]

    def test_current_catalog_and_raw_retention(self):
        active = self.scalar("SELECT COUNT(*) FROM raw_games WHERE is_active=1")
        self.assertEqual(active, len(self.games))
        self.assertGreater(active, 400)
        self.assertEqual(len({g["id"] for g in self.games}), len(self.games))
        # 所有当前上架对象都有原始目录 JSON；有详情 JSON 的必须能解析且 id 一致。
        for r in self.conn.execute("SELECT id,list_json,detail_json FROM raw_games WHERE is_active=1"):
            self.assertIsInstance(json.loads(r["list_json"]), dict)
            if r["detail_json"]:
                detail = json.loads(r["detail_json"])
                self.assertEqual(int(detail["id"]), r["id"])
        # 历次快照存在且最新一次完整运行至少保存了目录与成功详情。
        self.assertGreater(self.scalar("SELECT COUNT(*) FROM raw_snapshots WHERE kind='catalog'"), 0)
        self.assertGreater(self.scalar("SELECT COUNT(*) FROM raw_snapshots WHERE kind='detail'"), 0)
        bad = self.scalar("SELECT COUNT(*) FROM raw_games WHERE is_active=1 AND detail_status='failed' AND detail_json IS NOT NULL AND detail_stale=0")
        self.assertEqual(bad, 0)
        # 原始 JSON 文件与数据库详情数量一致（失败项没有详情文件）。
        detail_in_db = self.scalar("SELECT COUNT(*) FROM raw_games WHERE is_active=1 AND detail_json IS NOT NULL")
        files = list(config.RAW_DETAIL_DIR.glob("*.json"))
        self.assertGreaterEqual(len(files), detail_in_db)

    def test_genre_and_developer_counts_reconcile(self):
        n = len(self.games)
        self.assertEqual(self.scalar("SELECT SUM(game_count) FROM analysis_genre"), n)
        self.assertEqual(self.scalar("SELECT COUNT(*) FROM analysis_genre"), len({g["genre"] for g in self.games}))
        mapping = build_developer_mapping([g["developer"] or "" for g in self.games])
        expected = Counter()
        for g in self.games:
            brands, _ = brand_for_developer_list(g["developer"] or "", mapping)
            expected.update(brands)
        actual = {r["brand"]: r["game_count"] for r in self.conn.execute("SELECT * FROM analysis_developer")}
        self.assertEqual(dict(expected), actual)
        self.assertEqual(self.scalar("SELECT SUM(game_count) FROM analysis_developer"), sum(expected.values()))
        self.assertGreaterEqual(sum(expected.values()), n)
        self.assertEqual(self.scalar("SELECT SUM(game_count) FROM analysis_developer_raw"), sum(expected.values()))

    def test_five_year_matrix_reconciles(self):
        start = int(self.scalar("SELECT value FROM meta WHERE key='analysis_trend_start_year'"))
        end = int(self.scalar("SELECT value FROM meta WHERE key='analysis_trend_end_year'"))
        self.assertEqual(end - start + 1, config.TREND_YEARS)
        expected_years = Counter(g["release_year"] for g in self.games if g["release_year"] and start <= g["release_year"] <= end)
        actual_years = {r["year"]: r["game_count"] for r in self.conn.execute("SELECT * FROM analysis_year")}
        self.assertEqual(actual_years, {y: expected_years.get(y, 0) for y in range(start, end + 1)})
        for y in range(start, end + 1):
            self.assertEqual(
                self.scalar("SELECT SUM(game_count) FROM analysis_genre_year WHERE year=?", (y,)),
                actual_years[y],
            )
        self.assertEqual(self.scalar("SELECT SUM(game_count) FROM analysis_genre_year"), sum(actual_years.values()))
        self.assertEqual(self.scalar("SELECT SUM(total_5y) FROM analysis_trend_summary"), sum(actual_years.values()))
        # 最近一年必须标记为年内/部分年度口径。
        self.assertEqual(self.scalar("SELECT is_partial FROM analysis_year WHERE year=?", (end,)), 1)

    def test_hardware_tiers_and_low_spec_lists_reconcile(self):
        self.assertEqual(self.scalar("SELECT SUM(game_count) FROM analysis_hardware_tiers"), len(self.games))
        counts = dict(self.conn.execute("SELECT tier,game_count FROM analysis_hardware_tiers").fetchall())
        low_n = self.scalar("SELECT COUNT(*) FROM analysis_fit_low_spec")
        self.assertEqual(low_n, counts.get("低配优先", 0) + counts.get("低配可考虑", 0))
        self.assertGreater(counts.get("低配优先", 0), 0)
        for r in self.conn.execute("SELECT * FROM analysis_fit_low_spec"):
            self.assertLessEqual(r["min_memory_gb"], config.RELAXED_RAM_GB + 1e-9)
            self.assertLessEqual(r["min_storage_gb"], config.RELAXED_STORAGE_GB + 1e-9)
            if r["hardware_tier"] == "低配优先":
                self.assertLessEqual(r["min_memory_gb"], config.LOW_SPEC_RAM_GB + 1e-9)
                self.assertLessEqual(r["min_storage_gb"], config.LOW_SPEC_STORAGE_GB + 1e-9)
        # 低配候选在 games 表中的硬件分层和状态必须一致。
        gmap = {g["id"]: g for g in self.games}
        for r in self.conn.execute("SELECT id,hardware_tier FROM analysis_fit_low_spec"):
            self.assertEqual(gmap[r["id"]]["hardware_tier"], r["hardware_tier"])
            self.assertEqual(gmap[r["id"]]["spec_status"], "完整")

    def test_answers_and_anomalies_exist(self):
        keys = [r[0] for r in self.conn.execute("SELECT key FROM analysis_answers ORDER BY key")]
        self.assertEqual(keys, ["q1", "q2", "q3", "q4"])
        for q, answer in self.conn.execute("SELECT question,answer FROM analysis_answers"):
            self.assertTrue(q and answer and len(answer) > 30)
        self.assertGreater(self.scalar("SELECT COUNT(*) FROM anomalies"), 0)
        # 异常类型受控
        allowed = {"missing", "invalid", "suspicious", "ambiguous", "dirty", "duplicate"}
        actual = {r[0] for r in self.conn.execute("SELECT DISTINCT issue_type FROM anomalies")}
        self.assertTrue(actual <= allowed, actual - allowed)


@unittest.skipUnless(config.XLSX_PATH.exists(), "先运行 python main.py export 生成 Excel")
class WorkbookTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        from openpyxl import load_workbook
        cls.wb = load_workbook(config.XLSX_PATH, data_only=False)
        cls.names = cls.wb.sheetnames
        cls.conn = sqlite3.connect(config.DB_PATH)

    @classmethod
    def tearDownClass(cls):
        cls.wb.close()
        cls.conn.close()

    def test_sheets_and_charts(self):
        required = {
            "研究摘要", "图表看板", "游戏数据", "类型统计", "开发商统计", "开发商别名", "五年类型趋势",
            "硬件适配总览", "低配游戏清单", "类型硬件对比", "原始数据", "异常清单", "数据质量与口径", "截图明细",
        }
        self.assertTrue(required <= set(self.names), required - set(self.names))
        for name in ("类型统计", "开发商统计", "五年类型趋势", "硬件适配总览"):
            self.assertGreaterEqual(len(self.wb[name]._charts), 1, name)
        self.assertGreaterEqual(len(self.wb["图表看板"]._images), 7)
        self.assertGreaterEqual(len(self.wb["研究摘要"]._images) + len(self.wb["图表看板"]._images), 7)

    def test_data_sheet_row_counts(self):
        n_games = self.conn.execute("SELECT COUNT(*) FROM games").fetchone()[0]
        n_low = self.conn.execute("SELECT COUNT(*) FROM analysis_fit_low_spec").fetchone()[0]
        n_anom = self.conn.execute("SELECT COUNT(*) FROM anomalies").fetchone()[0]
        n_shot = self.conn.execute("SELECT COUNT(*) FROM screenshots").fetchone()[0]
        self.assertEqual(self.wb["游戏数据"].max_row, 4 + n_games)
        self.assertEqual(self.wb["低配游戏清单"].max_row, 4 + n_low)
        self.assertEqual(self.wb["异常清单"].max_row, 4 + n_anom)
        self.assertEqual(self.wb["截图明细"].max_row, 4 + n_shot)
        self.assertEqual(self.wb["原始数据"].max_row, 4 + n_games)
        # 摘要/口径页有可点击的数据来源超链接。
        links = [c.hyperlink.target for row in self.wb["研究摘要"].iter_rows() for c in row if c.hyperlink]
        self.assertTrue(any("freetogame.com" in (l or "") for l in links))

    def test_no_excel_error_values(self):
        errors = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!"}
        for ws in self.wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value in errors:
                        self.fail(f"{ws.title}!{cell.coordinate} has Excel error {cell.value}")

    def test_charts_and_html_present(self):
        self.assertTrue(config.REPORT_PATH.exists())
        text = config.REPORT_PATH.read_text(encoding="utf-8")
        self.assertIn("FreeToGame", text)
        self.assertIn("data:image/png;base64,", text)
        self.assertEqual(len(list(config.CHART_DIR.glob("*.png"))), 7)


if __name__ == "__main__":
    unittest.main(verbosity=2)
