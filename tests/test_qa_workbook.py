import hashlib
import json
import sqlite3
import sys
import unittest
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from openpyxl import load_workbook  # noqa: E402

import config  # noqa: E402

BOOK = config.OUTPUT_DIR / "freetogame_manual_verification.xlsx"
MANIFEST = config.OUTPUT_DIR / "manual_verification_manifest.json"


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


@unittest.skipUnless(BOOK.exists() and MANIFEST.exists(), "先生成人工抽样核验底稿")
class QAWorkbookTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.wb = load_workbook(BOOK, data_only=False)
        cls.manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
        cls.conn = sqlite3.connect(config.DB_PATH)

    @classmethod
    def tearDownClass(cls):
        cls.wb.close()
        cls.conn.close()

    def test_structure_and_blank_manual_fields(self):
        required = {"使用说明", "抽样方案", "随机抽检清单", "重点风险核验", "汇总口径复核", "差异记录", "汇总与结论"}
        self.assertTrue(required <= set(self.wb.sheetnames))
        random_ws = self.wb["随机抽检清单"]
        risk_ws = self.wb["重点风险核验"]
        diff_ws = self.wb["差异记录"]
        self.assertEqual(random_ws.max_row, 84)
        self.assertEqual(risk_ws.max_row, 29)
        # 模板不能预填任何人工结论，且差异记录必须为空。
        for row in range(5, 85):
            for col in (20, 21, 22, 23, 24, 25, 26):
                self.assertIsNone(random_ws.cell(row=row, column=col).value, f"随机样本人工列不应预填：{row}/{col}")
        for row in range(5, 30):
            for col in (11, 12, 13, 14, 15):
                self.assertIsNone(risk_ws.cell(row=row, column=col).value, f"风险项人工列不应预填：{row}/{col}")
        for row in range(5, 35):
            for col in range(1, 18):
                self.assertIsNone(diff_ws.cell(row=row, column=col).value, f"差异记录应为空：{row}/{col}")

    def test_random_sample_reconciles_with_manifest_and_db(self):
        ws = self.wb["随机抽检清单"]
        rows = [r for r in range(5, 85)]
        self.assertEqual(ws["A5"].value, "R-001")
        self.assertEqual(ws["A84"].value, "R-080")
        ids = [ws.cell(row=r, column=4).value for r in rows]
        self.assertEqual(len(set(ids)), 80)
        self.assertEqual(ids, self.manifest["random_ids"])
        self.assertEqual(ids, list(ws.cell(row=r, column=4).value for r in rows))
        self.assertEqual(len(self.manifest["random_ids"]), self.manifest["random_size"])
        # 分层分配与清单一致
        actual_alloc = Counter(ws.cell(row=r, column=2).value for r in rows)
        expected_alloc = {tier: x["allocated"] for tier, x in self.manifest["allocation"].items()}
        self.assertEqual(dict(actual_alloc), expected_alloc)
        # 期望值与数据库同快照一致
        db = {r[0]: r[1:] for r in self.conn.execute(
            "SELECT id,genre,developer,release_date,hardware_tier FROM games"
        )}
        for r in rows:
            gid = ws.cell(row=r, column=4).value
            self.assertEqual(tuple([ws.cell(row=r, column=c).value for c in (9, 10, 12, 19)]), db[gid])
            self.assertEqual(ws.cell(row=r, column=6).hyperlink.target, ws.cell(row=r, column=6).value)

    def test_high_risk_sample_reconciles(self):
        ws = self.wb["重点风险核验"]
        nos = [ws.cell(row=r, column=1).value for r in range(5, 30)]
        self.assertEqual(nos, [f"T-{i:03d}" for i in range(1, 26)])
        ids = [ws.cell(row=r, column=3).value for r in range(5, 30)]
        self.assertEqual(len(set(ids)), self.manifest["high_risk_game_count"])
        self.assertEqual(ids, [x["game_id"] for x in self.manifest["high_risk"]])
        kinds = Counter(ws.cell(row=r, column=2).value for r in range(5, 30))
        self.assertEqual(kinds["详情接口失败"], 13)
        self.assertEqual(sum(kinds.values()), 25)

    def test_summary_formulas_and_manifest_hash(self):
        ws = self.wb["汇总与结论"]
        formula_cells = [ws.cell(row=r, column=3) for r in range(6, 25) if isinstance(ws.cell(row=r, column=3).value, str) and ws.cell(row=r, column=3).value.startswith("=")]
        self.assertGreaterEqual(len(formula_cells), 10)
        self.assertTrue(all(c.data_type == "f" for c in formula_cells))
        by_label = {
            ws.cell(row=r, column=2).value: ws.cell(row=r, column=3).value
            for r in range(6, 25)
        }
        self.assertEqual(by_label["随机样本应核验数量"], 80)
        self.assertEqual(by_label["重点风险应核验条目"], 25)
        self.assertEqual(self.manifest["sha256_output"], sha256(BOOK))
        self.assertEqual(self.manifest["sha256_db"], sha256(config.DB_PATH))
        self.assertEqual(self.manifest["frame_size"], 419)
        self.assertEqual(self.manifest["seed"], 20261223)
        self.assertEqual(self.manifest["random_size"], 80)


if __name__ == "__main__":
    unittest.main(verbosity=2)
