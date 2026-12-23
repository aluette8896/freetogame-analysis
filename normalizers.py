"""可单测的数据规范化函数：日期、平台、容量文本与开发商名称。"""
import re
from collections import Counter, defaultdict
from datetime import datetime

SIZE_RE = re.compile(
    r"(?<![\w.])(\d+(?:\.\d+)?)\s*(terabytes?|tb|gigabytes?|gb|megabytes?|mb|g|m)(?![a-z])",
    re.IGNORECASE,
)
STRICT_PREFIX_RE = re.compile(
    r"(?:higher\s+than|more\s+than|greater\s+than|above|over|>)\s*$", re.IGNORECASE
)
CORP_SUFFIX_RE = re.compile(
    r"^(inc\.?|incorporated|ltd\.?|limited|llc|l\.l\.c\.?|co\.?|corp\.?|corporation|gmbh|"
    r"s\.?a\.?|b\.?v\.?|plc|pte\.? ltd\.?|k\.?k\.?)$",
    re.IGNORECASE,
)
PLACEHOLDER_TEXTS = {"", "?", "??", "n/a", "na", "none", "null", "not listed", "unknown", "tbd", "probe"}


def clean_text(value):
    """去首尾空白并合并连续空白；None -> ''。"""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def is_placeholder(value):
    return clean_text(value).casefold() in PLACEHOLDER_TEXTS


def parse_size_details(raw):
    """从自由文本提取容量（GB）。

    返回 dict:
      value_gb: 多个数值时取最大值（保守口径）；无法提取为 None
      values_gb: 全部不同数值（升序）
      multi: 是否存在多个不同数值（常常是按操作系统分列的替代要求）
      strict: 是否出现 higher than / above / more than / over 等下界措辞
    """
    text = clean_text(raw)
    if not text or is_placeholder(text):
        return {"value_gb": None, "values_gb": [], "multi": False, "strict": False}
    values = []
    strict = False
    for match in SIZE_RE.finditer(text):
        num = float(match.group(1))
        unit = match.group(2).casefold()
        if unit.startswith("t"):
            gb = num * 1024.0
        elif unit.startswith("g"):
            gb = num
        else:
            gb = num / 1024.0
        rounded = round(gb, 3)
        if rounded > 0:
            values.append(rounded)
        prefix = text[max(0, match.start() - 24):match.start()]
        if STRICT_PREFIX_RE.search(prefix):
            strict = True
    unique = sorted(set(values))
    return {
        "value_gb": max(unique) if unique else None,
        "values_gb": unique,
        "multi": len(unique) > 1,
        "strict": strict,
    }


def parse_size_gb(raw):
    """兼容旧调用：只返回换算后的 GB 或 None。"""
    return parse_size_details(raw)["value_gb"]


def normalize_date(raw):
    """返回 (ISO date or None, error_kind or None, date or None)。"""
    text = clean_text(raw)
    if not text:
        return None, "missing", None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y", "%b %d, %Y"):
        try:
            dt = datetime.strptime(text, fmt).date()
            return dt.isoformat(), None, dt
        except ValueError:
            continue
    return None, f"无法解析的日期格式: {raw!r}", None


def classify_platform(raw):
    """返回 (platform_type, is_pc, is_browser)。"""
    text = (raw or "").casefold()
    is_pc = ("windows" in text) or ("pc" in text)
    is_browser = ("browser" in text) or ("web" in text)
    if is_pc and is_browser:
        return "PC+Browser", 1, 1
    if is_pc:
        return "PC", 1, 0
    if is_browser:
        return "Browser", 0, 1
    return "Unknown", 0, 0


def split_contributors(value):
    """拆分逗号分隔的联合开发者/发行商，但保留 'Cygames, Inc.' 这类公司后缀。"""
    if not value:
        return []
    parts = [clean_text(part) for part in str(value).split(",")]
    merged = []
    for part in parts:
        if not part:
            continue
        if merged and CORP_SUFFIX_RE.match(part):
            merged[-1] = merged[-1] + ", " + part
        else:
            merged.append(part)
    return merged


# 仅在名称明显指向同一开发商品牌时归并；这是研究口径假设，完整映射可审计。
# 键为 clean_text(name).casefold()，值为用于展示与计数的品牌名。
DEVELOPER_BRAND_ALIASES = {
    "nc": "NCSoft",
    "ncsoft": "NCSoft",
    "plarium": "Plarium",
    "plarium games": "Plarium",
    "plarium global ltd": "Plarium",
    "netease": "NetEase",
    "netease games": "NetEase",
    "daybreak games": "Daybreak Games",
    "daybreak game company": "Daybreak Games",
    "wargaming": "Wargaming",
    "wargaming group limited": "Wargaming",
    "r2 games": "R2 Games",
    "r2games": "R2 Games",
    "netmarble": "Netmarble",
    "netmarble corp": "Netmarble",
    "hoyoverse": "HoYoverse",
    "gaijin": "Gaijin Entertainment",
    "gaijin entertainment": "Gaijin Entertainment",
    "goodgame studios": "Goodgame Studios",
    "imc games": "IMC Games",
    "imc games co. limited": "IMC Games",
    "x-legend": "X-Legend Entertainment",
    "x-legend entertainment": "X-Legend Entertainment",
    "game hollywood": "Game Hollywood",
    "game hollywood games": "Game Hollywood",
    "gamehollywood": "Game Hollywood",
    "gtarcade": "GTArcade",
    "gtarcade entertainment": "GTArcade",
}


def build_developer_mapping(developer_values):
    """为全部原始 developer 字段建立 raw name -> 品牌名 的映射。

    对没有人工别名的名称，仅做空白规范化并合并大小写变体：
    展示名取该大小写组中出现次数最多的原始写法。
    """
    groups = defaultdict(Counter)
    for raw in developer_values:
        for name in split_contributors(raw):
            groups[clean_text(name).casefold()][clean_text(name)] += 1
    mapping = {}
    for key, variants in groups.items():
        if key in DEVELOPER_BRAND_ALIASES:
            brand = DEVELOPER_BRAND_ALIASES[key]
        else:
            # 频次优先；并列时取排序靠后的稳定结果中的字典序最小者，避免依赖输入顺序。
            best_count = max(variants.values())
            brand = sorted(v for v, c in variants.items() if c == best_count)[0]
        for raw_name in variants:
            mapping[raw_name] = brand
    return mapping


def brand_for_developer_list(raw_value, mapping):
    """返回 (canonical_brands, raw_names)，保留多开发者联合归属，去重保序。"""
    brands = []
    raw_names = []
    for name in split_contributors(raw_value):
        cleaned = clean_text(name)
        raw_names.append(cleaned)
        brand = mapping.get(cleaned, cleaned)
        if brand not in brands:
            brands.append(brand)
    return brands, raw_names
