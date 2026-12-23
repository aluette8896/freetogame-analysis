"""项目配置：接口、限速、路径与分析口径。"""
from pathlib import Path

BASE_URL = "https://www.freetogame.com"
API_DOC_URL = BASE_URL + "/api-doc"
LIST_URL = BASE_URL + "/api/games"
DETAIL_URL = BASE_URL + "/api/game?id={id}"

PROJECT_DIR = Path(__file__).resolve().parent
DATA_DIR = PROJECT_DIR / "data"
RAW_DIR = DATA_DIR / "raw"
RAW_LIST_PATH = RAW_DIR / "games_list.json"
RAW_DETAIL_DIR = RAW_DIR / "details"
OUTPUT_DIR = PROJECT_DIR / "output"
CHART_DIR = OUTPUT_DIR / "charts"
DB_PATH = DATA_DIR / "freetogame.db"
STATE_PATH = DATA_DIR / "state.json"
RAW_CSV_PATH = OUTPUT_DIR / "raw_games.csv"
ANOMALIES_CSV_PATH = OUTPUT_DIR / "anomalies.csv"
XLSX_PATH = OUTPUT_DIR / "freetogame_research.xlsx"
REPORT_PATH = OUTPUT_DIR / "freetogame_market_report.html"

# 请求频率：公开 API 文档建议不超过 10 次/秒；本项目保守采用 ≤2 次/秒、串行请求。
MIN_INTERVAL = 0.5
TIMEOUT = (10, 30)
MAX_ATTEMPTS = 4
RETRY_BACKOFF = 1.5  # 第 n 次失败后等待 RETRY_BACKOFF ** n 秒
MAX_RETRY_AFTER = 30
HEADERS = {
    "User-Agent": "FreeToGame-Research-Collector/2.0 (research data tool; Python requests)",
    "Accept": "application/json",
}

# 分析口径（修改后重新运行 analyze / export 即可）。
TREND_YEARS = 5  # 含数据快照所在自然年在内的最近五个自然年
TREND_TOP_N = 6  # 趋势图展示的类型数，其余合并为“其他”
LOW_SPEC_RAM_GB = 4.0       # 低配优先：最低内存 ≤ 4GB
LOW_SPEC_STORAGE_GB = 5.0   # 低配优先：最低存储 ≤ 5GB
RELAXED_RAM_GB = 8.0        # 低配可考虑：最低内存 ≤ 8GB
RELAXED_STORAGE_GB = 10.0   # 低配可考虑：最低存储 ≤ 10GB
MIN_GENRE_MEMORY_SAMPLE = 3  # 类型内存对比图只展示有效样本≥3的类型
