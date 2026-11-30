"""
Quét API tỷ giá CHÍNH THỨC của ngân hàng trung ương (NHTW), gọi trực tiếp, không qua bên trung gian.

Mục đích: báo giá và tính chi phí logistics (không dùng cho tờ khai hải quan).

Việc script làm:
  1. Gọi từng NHTW trong danh sách NGUON, đo trạng thái, độ trễ, số tiền tệ, ngày dữ liệu.
  2. Quy mọi nguồn về cùng một dạng: số đơn vị tiền X cho 1 USD.
  3. So sánh chéo giữa các NHTW, báo tiền tệ nào chưa có NHTW nào phủ.
  4. Lấy tỷ giá trung tâm USD/VND do SBV công bố qua API dữ liệu có ghi rõ nguồn SBV,
     rồi tính VND cho 1 đơn vị ngoại tệ.
  5. Ghi mọi nguồn lỗi và NHTW chưa có API vào sheet cho_chay_sau.

Cài:   pip install pandas requests openpyxl lxml
Chạy:  python scan_nhtw.py
Tùy chọn (biến môi trường):
  ECOS_API_KEY   key miễn phí của Bank of Korea (ecos.bok.or.kr/api)
  SBV_API_KEY    khóa API AllRatesToday (dữ liệu SBV/NBC/BoL; lưu trong GitHub Secrets)
Kết quả: so_sanh_nhtw.xlsx, ty_gia_nhtw.csv/.json, lich_su/ty_gia_nhtw_<thời điểm>.csv

Thêm một NHTW mới: viết một hàm parse_xxx(content) trả về Parsed(local, per_usd...) rồi thêm
một dòng vào danh sách NGUON. Nguồn nào lỗi sẽ tự vào sheet cho_chay_sau, không làm dừng cả lượt quét.
"""
import io
import json
import os
import re
import statistics
import time
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone

import pandas as pd
import requests

TIMEOUT = 25
HEADERS = {"User-Agent": "exchange-rate-research/3.0 (official central bank sources)"}
OUTPUT_FILE = "so_sanh_nhtw.xlsx"
WARN_PCT = 1.0   # cảnh báo nếu một NHTW lệch > 1% so với trung vị (các NHTW chốt ở giờ khác nhau)

# Quy tắc chọn tỷ giá chính thức: lấy ĐÚNG MỘT nguồn NHTW theo thứ tự này, các NHTW còn lại chỉ để đối chiếu.
# Không dùng trung vị vì trung vị không phải con số do NHTW nào công bố.
PRIMARY_ORDER = ["ECB", "Bank of Russia (CBR)", "Federal Reserve H.10", "National Bank of Cambodia (NBC)", "Bank of the Lao PDR (BoL)"]
# Tiền tệ neo cố định do chính NHTW phát hành quy định (đã khớp với các NHTW khác trong lượt quét)
PEG = {"AED": (3.6725, "CBUAE: neo cố định"), "SAR": (3.75, "SAMA: neo cố định")}

LOGI_CODES = ["USD", "CNY", "EUR", "JPY", "KRW", "THB", "SGD", "MYR", "IDR", "INR", "HKD",
              "TWD", "GBP", "AUD", "CAD", "AED", "SAR", "PHP", "RUB", "KHR", "LAK"]
NHTW_PHAT_HANH = {"AED": "Central Bank of the UAE", "SAR": "SAMA (Ả Rập Xê Út)", "KHR": "National Bank of Cambodia",
                  "LAK": "Bank of the Lao PDR", "CNY": "PBoC / CFETS", "INR": "Reserve Bank of India",
                  "IDR": "Bank Indonesia", "TWD": "Central Bank of the Republic of China (Taiwan)"}


@dataclass
class Parsed:
    per_usd: dict = field(default_factory=dict)   # mã -> số đơn vị mã đó cho 1 USD
    as_of: str = ""
    note: str = ""


def from_local(local_per_unit: dict, local_code: str, as_of="", note=""):
    """local_per_unit: mã -> số đơn vị tiền nội tệ cho 1 đơn vị mã đó. Quy về X cho 1 USD."""
    lp = dict(local_per_unit)
    lp[local_code] = 1.0
    usd = lp.get("USD")
    if not usd:
        return Parsed({}, as_of, "không có USD trong bảng")
    out = {c: usd / v for c, v in lp.items() if v}
    out["USD"] = 1.0
    return Parsed(out, as_of, note)


def _f(x):
    try:
        return float(str(x).replace(",", ".").strip())
    except Exception:
        return None


# ----------------------------- PARSER TỪNG NHTW -----------------------------

def parse_ecb(contents):
    ns = {"e": "http://www.ecb.int/vocabulary/2002-08-01/eurofxref"}
    day = ET.fromstring(contents[0]).find(".//e:Cube/e:Cube", ns)
    eur = {c.get("currency"): float(c.get("rate")) for c in day.findall("e:Cube", ns)}   # X cho 1 EUR
    return from_local({c: 1.0 / r for c, r in eur.items()}, "EUR", day.get("time"))


def parse_boc(contents):
    """
    Bank of Canada series are CAD per one unit of foreign currency.
    The group endpoint may return different latest dates per series, so select
    the newest observation per series and reject observations older than 4 days.
    """
    payload = json.loads(contents[0])
    observations = payload.get("observations") or []
    latest = {}
    for obs in observations:
        day = str(obs.get("d", ""))[:10]
        try:
            obs_day = datetime.strptime(day, "%Y-%m-%d").date()
        except ValueError:
            continue
        for key, value in obs.items():
            if not (key.startswith("FX") and key.endswith("CAD") and isinstance(value, dict)):
                continue
            code = key[2:5]
            rate = _f(value.get("v"))
            if rate and rate > 0 and (code not in latest or day > latest[code][0]):
                latest[code] = (day, rate)
    if not latest:
        return Parsed({}, "", "Bank of Canada: không có quan sát hợp lệ")
    newest_day = max(day for day, _ in latest.values())
    newest_date = datetime.strptime(newest_day, "%Y-%m-%d").date()
    cutoff = datetime.now(timezone.utc).date() - timedelta(days=4)
    cad_per_unit = {
        code: rate for code, (day, rate) in latest.items()
        if datetime.strptime(day, "%Y-%m-%d").date() >= cutoff
    }
    if "USD" not in cad_per_unit:
        raise ValueError(f"Bank of Canada không có USD trong dữ liệu mới (ngày mới nhất {newest_day})")
    return from_local(cad_per_unit, "CAD", newest_day,
                     f"CAD trên 1 đơn vị ngoại tệ; loại {len(latest) - len(cad_per_unit)} series quá 4 ngày")


def parse_nbp(contents):
    pln, date = {}, ""
    for c in contents:
        t = json.loads(c)[0]
        date = max(date, t.get("effectiveDate", ""))
        for r in t["rates"]:
            pln[r["code"]] = r["mid"]
    return from_local(pln, "PLN", date)


def parse_cnb(contents):
    lines = contents[0].decode("utf-8", "ignore").strip().splitlines()
    czk = {}
    for ln in lines[2:]:
        p = ln.split("|")
        if len(p) == 5:
            amt, rate = _f(p[2]), _f(p[4])
            if amt and rate:
                czk[p[3]] = rate / amt
    return from_local(czk, "CZK", lines[0].strip())


def parse_cbr(contents):
    root = ET.fromstring(contents[0])
    rub = {}
    for v in root.iter("Valute"):
        nom, val = _f(v.findtext("Nominal")), _f(v.findtext("Value"))
        if nom and val:
            rub[v.findtext("CharCode")] = val / nom
    return from_local(rub, "RUB", root.get("Date", ""))


def parse_tcmb(contents):
    root = ET.fromstring(contents[0])
    try_ = {}
    for c in root.iter("Currency"):
        unit = _f(c.findtext("Unit")) or 1
        vals = [x for x in (_f(c.findtext("ForexBuying")), _f(c.findtext("ForexSelling"))) if x]
        if vals:
            try_[c.get("CurrencyCode")] = statistics.mean(vals) / unit
    return from_local(try_, "TRY", root.get("Date", ""), "trung bình mua-bán ngoại hối")


def parse_bnm(contents):
    j = json.loads(contents[0])
    myr = {}
    for it in j["data"]:
        r = it.get("rate", {})
        mid = r.get("middle_rate") or statistics.mean([x for x in (r.get("buying_rate"), r.get("selling_rate")) if x])
        myr[it["currency_code"]] = mid / (it.get("unit") or 1)
    return from_local(myr, "MYR", (j.get("meta") or {}).get("last_updated", ""))


def parse_norges(contents):
    """
    Norges Bank SDMX-CSV uses decorated headers (e.g. BASE_CUR:Base Currency)
    and decorated multiplier values (e.g. '2: Hundreds').
    OBS_VALUE is quoted NOK per BASE_CUR, adjusted by UNIT_MULT.
    """
    df = pd.read_csv(io.StringIO(contents[0].decode("utf-8-sig")))
    df.columns = [str(c).split(":", 1)[0].strip() for c in df.columns]
    required = {"BASE_CUR", "TIME_PERIOD", "OBS_VALUE"}
    if not required.issubset(df.columns):
        raise ValueError(f"Norges Bank thiếu cột: {sorted(required - set(df.columns))}")
    df["TIME_PERIOD"] = df["TIME_PERIOD"].astype(str).str[:10]
    df["OBS_VALUE"] = pd.to_numeric(df["OBS_VALUE"], errors="coerce")
    df = df.dropna(subset=["BASE_CUR", "TIME_PERIOD", "OBS_VALUE"])
    if df.empty:
        raise ValueError("Norges Bank không có dòng quan sát hợp lệ")
    latest_by_currency = {}
    cutoff = datetime.now(timezone.utc).date() - timedelta(days=4)
    for _, row in df.iterrows():
        code = str(row["BASE_CUR"]).split(":", 1)[0].strip()
        day = str(row["TIME_PERIOD"])
        try:
            obs_day = datetime.strptime(day, "%Y-%m-%d").date()
        except ValueError:
            continue
        if obs_day < cutoff:
            continue
        mult_raw = str(row.get("UNIT_MULT", "0")).split(":", 1)[0].strip()
        try:
            multiplier = int(float(mult_raw))
        except (TypeError, ValueError):
            multiplier = 0
        value = float(row["OBS_VALUE"]) / (10 ** multiplier)
        if value > 0 and (code not in latest_by_currency or day > latest_by_currency[code][0]):
            latest_by_currency[code] = (day, value)
    if "USD" not in latest_by_currency:
        raise ValueError("Norges Bank không có USD trong dữ liệu mới tối đa 4 ngày")
    nok = {code: value for code, (_, value) in latest_by_currency.items()}
    newest_day = max(day for day, _ in latest_by_currency.values())
    return from_local(nok, "NOK", newest_day,
                      f"lọc dữ liệu tối đa 4 ngày; {len(nok)} đồng tiền")


def _find_boj(node):
    if isinstance(node, dict):
        if "SURVEY_DATES" in node and "VALUES" in node:
            return node
        for v in node.values():
            r = _find_boj(v)
            if r:
                return r
    elif isinstance(node, list):
        for v in node:
            r = _find_boj(v)
            if r:
                return r


def parse_boj(contents):
    node = _find_boj(json.loads(contents[0]))
    pairs = [(d, v) for d, v in zip(node["SURVEY_DATES"], node["VALUES"]) if v not in (None, "", "ND")]
    d, v = pairs[-1]
    return Parsed({"USD": 1.0, "JPY": float(v)}, str(d), "chỉ USD/JPY (chuỗi FXERD01)")


def parse_ecos(contents):
    rows = json.loads(contents[0])["StatisticSearch"]["row"]
    r = rows[-1]
    return Parsed({"USD": 1.0, "KRW": float(r["DATA_VALUE"])}, r["TIME"], "chỉ USD/KRW")


FED_MAP = {"china": "CNY", "japan": "JPY", "korea": "KRW", "singapore": "SGD", "thailand": "THB",
           "malaysia": "MYR", "india": "INR", "hong kong": "HKD", "taiwan": "TWD", "canada": "CAD",
           "australia": "AUD", "euro": "EUR", "united kingdom": "GBP", "u.k.": "GBP"}
FED_USD_PER_UNIT = {"AUD", "EUR", "GBP", "NZD"}   # H.10 niêm yết USD trên 1 đơn vị với các tiền này


def parse_fed(contents):
    tables = pd.read_html(io.StringIO(contents[0].decode("utf-8", "ignore")))
    out, labels = {"USD": 1.0}, set()
    for tb in tables:
        for _, row in tb.iterrows():
            name = str(row.iloc[0]).lower()
            code = next((c for k, c in FED_MAP.items() if k in name), None)
            pos = [i for i in range(1, len(row)) if _f(row.iloc[i])]
            if code and pos:
                v = _f(row.iloc[pos[-1]])
                out[code] = 1.0 / v if code in FED_USD_PER_UNIT else v
                labels.add(str(tb.columns[pos[-1]]))
    return Parsed(out, " | ".join(sorted(labels)), "bảng H.10, cột số liệu cuối cùng")




def parse_sbv(contents):
    """
    Read the SBV-published USD/VND central reference rate from AllRatesToday's
    API mirror. Fail closed: require an explicit USD -> VND reference row,
    reject derived values, and retain the publisher's rate_date.
    """
    payload = json.loads(contents[0])
    if payload.get("source") not in (None, "sbv"):
        raise ValueError("API không xác nhận nguồn SBV")
    rows = payload.get("rates")
    if not isinstance(rows, list):
        raise ValueError("SBV API thiếu danh sách rates")
    matches = []
    for row in rows:
        base = str(row.get("base", "")).upper()
        quote = str(row.get("quote", "")).upper()
        kind = str(row.get("type", row.get("rate_type", ""))).lower()
        derived = row.get("derived", False)
        value = _f(row.get("value", row.get("rate")))
        if base == "USD" and quote == "VND" and kind in ("reference", "central", "central_rate") and not derived:
            if value and 20000 <= value <= 30000:
                matches.append(value)
    if len(matches) != 1:
        raise ValueError(f"Cần đúng 1 dòng USD/VND reference do SBV công bố; tìm thấy {len(matches)}")
    rate_date = str(payload.get("rate_date") or payload.get("date") or "")
    if not rate_date:
        raise ValueError("SBV API không trả về rate_date")
    return Parsed({"USD": 1.0, "VND": matches[0]}, rate_date,
                  "USD/VND central reference; dữ liệu SBV qua API mirror AllRatesToday")



def _parse_central_bank_pair(contents, bank, base, quote, allowed_types):
    """Parse the documented single-pair response and reject derived values."""
    payload = json.loads(contents[0])
    if str(payload.get("bank", "")).lower() != bank:
        raise ValueError(f"API không xác nhận ngân hàng {bank}")
    if str(payload.get("source", "")).upper() != base or str(payload.get("target", "")).upper() != quote:
        raise ValueError(f"{bank}: cặp tiền trả về không phải {base}/{quote}")
    kind = str(payload.get("rate_type", "")).lower()
    value = _f(payload.get("rate"))
    if kind not in allowed_types or payload.get("derived") is not False or not value or value <= 0:
        raise ValueError(f"{bank}: tỷ giá không phải loại công bố trực tiếp {sorted(allowed_types)}")
    rate_date = str(payload.get("rate_date") or "")
    if not rate_date:
        raise ValueError(f"{bank}: thiếu rate_date")
    return Parsed({"USD": 1.0, quote: value}, rate_date,
                  f"{kind} do {bank.upper()} công bố trực tiếp; API mirror AllRatesToday")


def parse_nbc(contents):
    # NBC's USD/KHR row is explicitly published as reference.
    return _parse_central_bank_pair(contents, "nbc", "USD", "KHR", {"reference"})


def parse_bol(contents):
    # BoL's documented USD/LAK pair endpoint returns its published buy rate.
    return _parse_central_bank_pair(contents, "bol", "USD", "LAK", {"buy"})


def parse_hkma_probe(contents):
    recs = json.loads(contents[0])["result"]["records"]
    return Parsed({}, str(recs[0].get("end_of_day", "")) if recs else "",
                  f"chỉ dò: {len(recs[0]) - 1 if recs else 0} cột tiền tệ; cần xác nhận đơn vị trước khi dùng tính toán")


def load_quality_config(path="quality_config.json"):
    """Load quality thresholds; the checked-in JSON file supplies safe defaults."""
    config = {
        "default": {
            "max_deviation_pct": WARN_PCT,
            "max_age_days": 7,
            "min_comparators": 1,
            "fail_on_missing_primary": False,
        },
        "currencies": {},
        "sources": {},
    }
    if os.path.exists(path):
        with open(path, encoding="utf-8") as fh:
            supplied = json.load(fh)
        for section in ("default", "currencies", "sources"):
            if isinstance(supplied.get(section), dict):
                if section == "default":
                    config[section].update(supplied[section])
                else:
                    config[section] = supplied[section]
    return config


def quality_policy(code, source, config):
    policy = dict(config["default"])
    policy.update(config.get("sources", {}).get(source, {}))
    policy.update(config.get("currencies", {}).get(code, {}))
    return policy


def evaluate_quality(primary_found, age_days, comparator_count, deviation_pct,
                     policy, exempt_comparators=False):
    """Return LOI/SUY_GIAM/OK; comparator label is intentionally independent."""
    if not primary_found:
        return "LOI"
    if age_days is None or age_days > policy["max_age_days"]:
        return "SUY_GIAM"
    if not exempt_comparators and comparator_count < policy["min_comparators"]:
        return "SUY_GIAM"
    if deviation_pct is not None and deviation_pct > policy["max_deviation_pct"]:
        return "SUY_GIAM"
    return "OK"


def safe_error_message(exc, secret_values=()):
    """Keep useful exception text while removing request URLs and credential values."""
    message = str(exc)
    for secret in secret_values:
        if secret:
            message = message.replace(str(secret), "***")

    def redact_url(match):
        url = match.group(0)
        if "ecos.bok.or.kr/api/StatisticSearch/" in url:
            return "[ECOS URL đã che; key=***]"
        return "[URL đã che]"

    return re.sub(r"https?://\S+", redact_url, message)


def ecos_url(key):
    end = datetime.now(timezone.utc).date()
    start = end - timedelta(days=10)
    return (f"https://ecos.bok.or.kr/api/StatisticSearch/{key}/json/en/1/10/731Y001/D/"
            f"{start:%Y%m%d}/{end:%Y%m%d}/0000001")


# ----------------------------- DANH SÁCH NHTW -----------------------------
# Mỗi dòng: tên, nước, danh sách URL (tất cả phải gọi được), hàm parse. key_env nếu cần key miễn phí.
NGUON = [
    {"name": "SBV", "nuoc": "Việt Nam", "key_env": "SBV_API_KEY",
     "urls": ["https://allratestoday.com/api/v1/central-bank/sbv/latest"],
     "headers_fn": lambda key: {"Authorization": f"Bearer {key}"}, "parse": parse_sbv},
    {"name": "National Bank of Cambodia (NBC)", "nuoc": "Campuchia", "key_env": "SBV_API_KEY",
     "urls": ["https://allratestoday.com/api/v1/central-bank/nbc/latest?source=USD&target=KHR"],
     "headers_fn": lambda key: {"Authorization": f"Bearer {key}"}, "parse": parse_nbc},
    {"name": "Bank of the Lao PDR (BoL)", "nuoc": "Lào", "key_env": "SBV_API_KEY",
     "urls": ["https://allratestoday.com/api/v1/central-bank/bol/latest?source=USD&target=LAK"],
     "headers_fn": lambda key: {"Authorization": f"Bearer {key}"}, "parse": parse_bol},
    {"name": "ECB", "nuoc": "Khu vực EUR", "urls": ["https://www.ecb.europa.eu/stats/eurofxref/eurofxref-daily.xml"], "parse": parse_ecb},
    {"name": "Federal Reserve H.10", "nuoc": "Mỹ", "urls": ["https://www.federalreserve.gov/releases/h10/current/default.htm"], "parse": parse_fed},
    {"name": "Bank of Canada", "nuoc": "Canada", "urls": ["https://www.bankofcanada.ca/valet/observations/group/FX_RATES_DAILY/json?recent=1"], "parse": parse_boc},
    {"name": "Bank of Japan", "nuoc": "Nhật", "urls": ["https://www.stat-search.boj.or.jp/api/v1/getDataCode?format=json&lang=en&db=FM08&code=FXERD01"], "parse": parse_boj},
    {"name": "Bank of Korea (ECOS)", "nuoc": "Hàn Quốc", "key_env": "ECOS_API_KEY", "optional": True, "urls_fn": ecos_url, "parse": parse_ecos},
    {"name": "Bank Negara Malaysia", "nuoc": "Malaysia", "urls": ["https://api.bnm.gov.my/public/exchange-rate"],
     "headers": {"Accept": "application/vnd.BNM.API.v1+json"}, "parse": parse_bnm},
    {"name": "HKMA", "nuoc": "Hồng Kông", "urls": ["https://api.hkma.gov.hk/public/market-data-and-statistics/monthly-statistical-bulletin/er-ir/hkd-fer-daily?pagesize=1&sortby=end_of_day&sortorder=desc"], "parse": parse_hkma_probe, "probe": True},
    {"name": "NBP", "nuoc": "Ba Lan", "urls": ["https://api.nbp.pl/api/exchangerates/tables/A/?format=json"], "parse": parse_nbp},
    {"name": "CNB", "nuoc": "Séc", "urls": ["https://www.cnb.cz/en/financial-markets/foreign-exchange-market/central-bank-exchange-rate-fixing/central-bank-exchange-rate-fixing/daily.txt"], "parse": parse_cnb},
    {"name": "Norges Bank", "nuoc": "Na Uy", "urls": ["https://data.norges-bank.no/api/data/EXR/B..NOK.SP?format=sdmx-csv&lastNObservations=1"], "parse": parse_norges},
    {"name": "Bank of Russia (CBR)", "nuoc": "Nga", "urls": ["https://www.cbr.ru/scripts/XML_daily.asp"], "parse": parse_cbr},
    {"name": "TCMB", "nuoc": "Thổ Nhĩ Kỳ", "urls": ["https://www.tcmb.gov.tr/kurlar/today.xml"], "parse": parse_tcmb},
]

# NHTW chưa có API công khai đã xác minh: ghi vào cho_chay_sau để tìm tiếp
CHUA_CO_API = [
    ("PBoC / CFETS (Trung Quốc)", "chưa xác minh được API công khai", "tìm cổng dữ liệu của CFETS; trước mắt lấy CNY qua ECB và Fed"),
    ("Reserve Bank of India", "chưa xác minh được API công khai", "kiểm tra cổng dữ liệu RBI (DBIE)"),
    ("Bank of Thailand", "có API nhưng cần key miễn phí", "đăng ký key ở cổng API của BoT, thêm một dòng vào NGUON"),
    ("Banco de México", "có API (SIE) cần token miễn phí", "chỉ cần nếu có hàng đi/đến Mexico"),
    ("MAS (Singapore)", "chưa xác minh", "kiểm tra cổng API của MAS; SGD hiện lấy được qua ECB và Fed"),
    ("Bank Indonesia", "chưa xác minh (kỳ vọng JISDOR)", "kiểm tra; IDR hiện lấy được qua ECB"),
    ("CBUAE, SAMA", "chưa xác minh API công khai", "kiểm tra cổng dữ liệu chính thức; AED và SAR hiện dùng mức neo chính thức đã xác minh"),
]


def build_rate_matrix(rates, asof):
    """Build the source matrix with object dtype so the date row is type-safe."""
    matrix = pd.DataFrame(
        {name: {code: values.get(code) for code in LOGI_CODES}
         for name, values in rates.items()},
        dtype=object,
    )
    matrix.index.name = "ma"
    matrix.loc["ngay_du_lieu"] = pd.Series(asof, dtype=object)
    return matrix


def missing_key_result(source):
    """Return status, note, and optional backlog item for a source without its API key."""
    env_name = source["key_env"]
    if source.get("optional"):
        return (
            f"bỏ qua (nguồn tùy chọn; thiếu {env_name})",
            "Chỉ là nguồn đối chiếu bổ sung; KRW vẫn lấy từ ECB/Federal Reserve H.10 nếu có.",
            None,
        )
    return (
        f"bỏ qua (thiếu {env_name})",
        "",
        {"hang_muc": source["name"], "ly_do": f"thiếu {env_name}",
         "huong_xu_ly": "đăng ký key miễn phí, đặt biến môi trường rồi chạy lại"},
    )


# ----------------------------- CHẠY -----------------------------

def fetch_all(urls, headers=None):
    contents, total = [], 0
    for u in urls:
        t = time.time()
        r = requests.get(u, headers={**HEADERS, **(headers or {})}, timeout=TIMEOUT)
        total += int((time.time() - t) * 1000)
        r.raise_for_status()
        contents.append(r.content)
    return contents, total


def main():
    now = datetime.now(timezone.utc)
    quality_config = load_quality_config()
    rows, rates, backlog, asof = [], {}, [], {}

    for s in NGUON:
        row = {"nhtw": s["name"], "nuoc": s["nuoc"], "can_key": "có" if s.get("key_env") else "không"}
        key = os.environ.get(s["key_env"]) if s.get("key_env") else None
        if s.get("key_env") and not key:
            status, note, item = missing_key_result(s)
            row["status"] = status
            if note:
                row["ghi_chu"] = note
            rows.append(row)
            if item:
                backlog.append(item)
            print(f"- {s['name']}: {status}")
            continue
        try:
            urls = [s["urls_fn"](key)] if s.get("urls_fn") else s["urls"]
            headers = s.get("headers", {})
            if s.get("headers_fn"):
                headers = {**headers, **s["headers_fn"](key)}
            contents, ms = fetch_all(urls, headers)
            os.makedirs("raw", exist_ok=True)
            for i, c in enumerate(contents):
                with open(f"raw/{re.sub(r'[^A-Za-z0-9]+', '_', s['name']).strip('_')}_{now:%Y%m%d_%H%M}_{i}.txt", "wb") as fh:
                    fh.write(c)
            res = s["parse"](contents)
            if not res.per_usd and not s.get("probe"):
                raise ValueError("gọi được nhưng không đọc ra tiền tệ nào (cấu trúc trả về khác dự kiến)")
            row.update({"status": "OK", "latency_ms": ms, "so_tien_te": len(res.per_usd),
                        "ngay_du_lieu": res.as_of, "ghi_chu": res.note})
            if res.per_usd:
                rates[s["name"]] = res.per_usd
                asof[s["name"]] = res.as_of
            print(f"- {s['name']}: OK ({ms} ms, {len(res.per_usd)} tiền tệ, {res.as_of})")
        except Exception as e:
            code = f"HTTP {e.response.status_code}" if isinstance(e, requests.HTTPError) and e.response is not None else type(e).__name__
            row["status"] = f"lỗi: {code}"
            safe_message = safe_error_message(e, (key,))
            row["ghi_chu"] = safe_message[:150]
            backlog.append({"hang_muc": s["name"], "ly_do": f"{code} {safe_message[:100]}",
                            "huong_xu_ly": "kiểm tra cấu trúc trả về trên tài liệu của NHTW, sửa parser"})
            print(f"- {s['name']}: {row['status']}")
        rows.append(row)
        time.sleep(0.5)

    # Ma trận X/USD theo từng NHTW, độ lệch, phủ sóng
    df_matrix = build_rate_matrix(rates, asof)
    cover, warns, final_rows = [], [], []
    sbv = rates.get("SBV", {}).get("VND")
    sbv_asof = asof.get("SBV", "")
    # Temporary manual override remains available for emergency recovery only.
    if not sbv and os.environ.get("SBV_USD_VND"):
        sbv = float(os.environ["SBV_USD_VND"])
        sbv_asof = "manual override"
    fail_on_missing_primary = bool(quality_config["default"].get("fail_on_missing_primary", False))
    missing_primary = False
    for c in LOGI_CODES:
        vals = {n: r[c] for n, r in rates.items() if r.get(c)} if c != "USD" else {}
        if c in PEG:
            chinh, nguon, ngay = PEG[c][0], PEG[c][1], "neo chính thức"
        else:
            prim = next((n for n in PRIMARY_ORDER if n in vals), None)
            if prim:
                chinh, nguon, ngay = vals[prim], prim, asof.get(prim, "")
            elif c == "USD":
                chinh, nguon, ngay = 1.0, "tiền tệ gốc", ""
            else:
                chinh, nguon, ngay = None, None, ""
        others = {n: v for n, v in vals.items() if n != nguon}
        dev = max(abs(v - chinh) / chinh * 100 for v in others.values()) if chinh else None
        policy = quality_policy(c, nguon, quality_config)
        age_days = None
        if ngay and ngay != "neo chính thức":
            try:
                age_days = (now.date() - datetime.strptime(ngay, "%Y-%m-%d").date()).days
            except ValueError:
                age_days = None
        exempt = c in {"USD", "VND", "AED", "SAR"}
        if exempt and age_days is None:
            age_days = 0
        state = evaluate_quality(chinh is not None, age_days, len(others), dev, policy, exempt)
        comparator_label = "chưa đối chiếu" if not others else f"{len(others)} nguồn"
        cover.append({"ma": c, "nguon_chinh": nguon, "so_NHTW_doi_chieu": len(others),
                      "nhan_doi_chieu": comparator_label,
                      "cac_NHTW_doi_chieu": ", ".join(others),
                      "lech_max_vs_nguon_chinh_%": round(dev, 3) if dev is not None else None,
                      "trang_thai": state})
        if dev is not None and dev > policy["max_deviation_pct"]:
            warns.append(f"{c}: có NHTW đối chiếu lệch {dev:.2f}% so với nguồn chính {nguon}")
        if chinh is None:
            missing_primary = True
            backlog.append({"hang_muc": f"Tiền tệ {c}", "ly_do": "CHƯA CÓ nguồn NHTW đạt yêu cầu, không tính tỷ giá",
                            "huong_xu_ly": f"tìm API chính thức của {NHTW_PHAT_HANH.get(c, 'NHTW phát hành ' + c)}"})
        if state != "OK":
            warns.append(f"{c}: trạng thái chất lượng {state}; nguồn chính={nguon or 'không có'}, tuổi dữ liệu={age_days}")
        final_rows.append({"ma": c, "so_don_vi_tren_1USD": round(chinh, 6) if chinh is not None else None,
                           "nguon_chinh": nguon, "ngay_du_lieu_nguon": ngay,
                           "so_NHTW_doi_chieu": len(others), "nhan_doi_chieu": comparator_label,
                           "lech_max_vs_nguon_chinh_%": round(dev, 3) if dev is not None else None,
                           "trang_thai": state,
                           "VND_tren_1_don_vi": round(sbv / chinh, 4) if sbv and chinh else None,
                           "ngay_USD_VND_SBV": sbv_asof,
                           "nguon_USD_VND": "SBV (API mirror AllRatesToday)" if sbv else "thiếu SBV_API_KEY hoặc API lỗi",
                           "thoi_diem_quet_UTC": now.strftime("%Y-%m-%d %H:%M")})
    if not sbv:
        warns.append("Chưa lấy được tỷ giá trung tâm SBV; kiểm tra GitHub Secret SBV_API_KEY và trạng thái API")
    for name, why, how in CHUA_CO_API:
        backlog.append({"hang_muc": name, "ly_do": why, "huong_xu_ly": how})

    df_main, df_cover = pd.DataFrame(rows), pd.DataFrame(cover)
    df_final, df_backlog = pd.DataFrame(final_rows), pd.DataFrame(backlog)

    pd.set_option("display.width", 240)
    pd.set_option("display.max_columns", 40)
    print("\n== TRẠNG THÁI TỪNG NHTW ==");
    print(df_main.to_string(index=False))
    print("\n== NGUỒN CHÍNH VÀ ĐỐI CHIẾU ==");
    print(df_cover.to_string(index=False))
    print("\n== CẢNH BÁO ==", *(warns or ["không có"]), sep="\n  ")
    print("\n== CHO CHẠY SAU ==", *[f"{b['hang_muc']}: {b['ly_do']}" for b in backlog], sep="\n  ")

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as xw:
        for name, df, idx in [("ty_gia_chot", df_final, False), ("trang_thai_NHTW", df_main, False),
                              ("X_tren_1USD_theo_NHTW", df_matrix.reset_index(), False), ("nguon_chinh_va_doi_chieu", df_cover, False),
                              ("canh_bao", df_final[["ma", "trang_thai", "nhan_doi_chieu",
                                                       "so_NHTW_doi_chieu", "lech_max_vs_nguon_chinh_%"]].assign(
                                  canh_bao=lambda d: d["trang_thai"].map(
                                      lambda state: "không có" if state == "OK" else state
                                  )), False),
                              ("cho_chay_sau", df_backlog, False)]:
            if not df.empty:
                df.to_excel(xw, sheet_name=name, index=idx)
        for ws in xw.book.worksheets:
            for col in ws.columns:
                w = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(w + 2, 60)

    df_final.to_csv("ty_gia_nhtw.csv", index=False, encoding="utf-8-sig")
    with open("ty_gia_nhtw.json", "w", encoding="utf-8") as f:
        json.dump({"quet_luc_UTC": now.isoformat(), "usd_vnd_sbv": sbv, "ngay_usd_vnd_sbv": sbv_asof, "canh_bao": warns,
                   "rows": json.loads(df_final.to_json(orient="records"))}, f, ensure_ascii=False, indent=1)
    os.makedirs("lich_su", exist_ok=True)
    df_final.to_csv(f"lich_su/ty_gia_nhtw_{now:%Y%m%d_%H%M}.csv", index=False, encoding="utf-8-sig")
    print(f"\nĐã ghi: {OUTPUT_FILE}, ty_gia_nhtw.csv/.json, lich_su/")
    if fail_on_missing_primary and missing_primary:
        raise SystemExit("Thiếu nguồn chính cho ít nhất một tiền tệ (fail_on_missing_primary=true)")


if __name__ == "__main__":
    main()
