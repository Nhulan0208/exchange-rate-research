"""
Quét, so sánh API tỷ giá và quy đổi ra VND cho logistics Việt Nam - các nước.

Yêu cầu gốc: nền tảng cung cấp API tỷ giá từ ngân hàng trung ương (NHTW) các nước.
Bản này làm 5 việc:
  1. So sánh các API (độ trễ, số tiền tệ, có VND, lịch sử, độ lệch).
  2. Quy đổi VND/1 đơn vị ngoại tệ cho các tiền tệ logistics.
  3. Tầng NHTW: tỷ giá theo từng NHTW của Frankfurter + NHTW phát hành từng tiền tệ.
  4. Tầng Việt Nam: Vietcombank (XML) -> ứng viên tỷ giá hải quan (mua chuyển khoản).
  5. Ghi danh sách "cho_chay_sau": nguồn chưa lấy được, để xử lý ở lần sau.

Chạy: python scan.py
Biến môi trường tùy chọn (key): OXR_API_KEY, CURRENCYLAYER_API_KEY, FASTFOREX_API_KEY
Kết quả: so_sanh_api.xlsx, ty_gia_VND_chot.csv/.json, lich_su/ty_gia_chot_<thời điểm>.csv
"""
import json
import os
import statistics
import time
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime, timezone

import pandas as pd
import requests

TIMEOUT = 20
HEADERS = {"User-Agent": "exchange-rate-research/2.0"}
OUTPUT_FILE = "so_sanh_api.xlsx"
HIST_DATE = "2025-01-02"        # fawazahmed0 chỉ có lịch sử từ 2024-03, nên không dùng 2020
CHECK_CODES = ["VND", "EUR", "JPY", "GBP", "CNY"]
CRYPTO_SOURCES = {"CM", "ESTV", "JVCEA"}
METALS = {"XAU", "XAG", "XPT", "XPD"}

# Tiền tệ logistics Việt Nam - các nước (quy đổi ra VND)
LOGI_CODES = ["USD", "CNY", "EUR", "JPY", "KRW", "THB", "SGD", "MYR", "IDR", "INR", "HKD",
              "TWD", "GBP", "AUD", "CAD", "AED", "SAR", "PHP", "RUB", "KHR", "LAK"]
NHTW_TEN = {"KRW": "Bank of Korea", "TWD": "Central Bank of the Republic of China (Taiwan)",
            "AED": "Central Bank of the UAE", "LAK": "Bank of the Lao PDR",
            "VND": "Ngân hàng Nhà nước Việt Nam (SBV)", "USD": "Federal Reserve"}
CCY_QUOC_GIA = {"USD": {"US"}, "CNY": {"CN"}, "EUR": {"EU", "DE", "IT", "FR", "ES", "NL", "HR"},
                "JPY": {"JP"}, "KRW": {"KR"}, "THB": {"TH"}, "SGD": {"SG"}, "MYR": {"MY"}, "IDR": {"ID"},
                "INR": {"IN"}, "HKD": {"HK"}, "TWD": {"TW"}, "GBP": {"GB"}, "AUD": {"AU"}, "CAD": {"CA"},
                "AED": {"AE"}, "SAR": {"SA"}, "PHP": {"PH"}, "RUB": {"RU"}, "KHR": {"KH"}, "LAK": {"LA"},
                "VND": {"VN"}}
# Nguồn trong Frankfurter KHÔNG phải ngân hàng trung ương (hải quan, kho bạc, crypto, tổ chức quốc tế)
NGUON_KHONG_PHAI_NHTW = {"CM", "ESTV", "JVCEA", "HMRC", "UST", "CBIC", "JPC", "INFOREURO", "BIS", "IMF"}
VCB_XML_URL = "https://portal.vietcombank.com.vn/Usercontrols/TVPortal.TyGia/pXML.aspx"
WARN_PCT = 1.0                  # cảnh báo nếu một API lệch > 1% so với trung vị
VCB_MID_PCT = 1.5               # trung điểm mua-bán của VCB phải lệch <= 1,5% so với trung vị
NHTW_PCT = 2.0                  # cảnh báo nếu một NHTW lệch > 2% so với trung vị của các NHTW


@dataclass
class Parsed:
    rates: dict = field(default_factory=dict)      # mã -> số đơn vị tiền đó cho 1 USD
    total_codes: int = 0
    fiat_codes: int | None = None
    as_of: str = ""
    vnd_providers: list = field(default_factory=list)
    providers: dict = field(default_factory=dict)  # mã -> danh sách NHTW (chỉ Frankfurter v2)


# ----------------------------- PARSERS -----------------------------

def parse_frankfurter_v2(j):
    """v2 trả LIST: [{date, base, quote, rate, providers:[{key,date,rate,excluded?}]}]"""
    p = Parsed(total_codes=len(j))
    dates = []
    for item in j:
        quote = item["quote"]
        provs = item.get("providers") or []
        keys = {x.get("key") for x in provs}
        if keys and keys <= CRYPTO_SOURCES:
            continue
        if quote in METALS:
            continue
        p.rates[quote] = item["rate"]
        p.providers[quote] = provs
        dates.append(item.get("date", ""))
        if quote == "VND":
            p.vnd_providers = provs
    p.fiat_codes = len(p.rates)
    p.as_of = max(dates) if dates else ""
    return p


def parse_frankfurter_v1(j):
    rates = dict(j["rates"])
    rates[j.get("base", "USD")] = 1.0
    return Parsed(rates=rates, total_codes=len(rates), fiat_codes=len(rates), as_of=j.get("date", ""))


def parse_fawaz(j):
    rates = {k.upper(): v for k, v in j["usd"].items() if isinstance(v, (int, float))}
    return Parsed(rates=rates, total_codes=len(rates), fiat_codes=None, as_of=j.get("date", ""))


def parse_open_er(j):
    rates = dict(j["rates"])
    return Parsed(rates=rates, total_codes=len(rates), fiat_codes=len(rates),
                  as_of=j.get("time_last_update_utc", ""))


def parse_oxr(j):
    rates = dict(j["rates"])
    ts = j.get("timestamp")
    as_of = time.strftime("%Y-%m-%d %H:%M UTC", time.gmtime(ts)) if ts else ""
    return Parsed(rates=rates, total_codes=len(rates), fiat_codes=None, as_of=as_of)


def parse_currencylayer(j):
    """{"success":true,"timestamp":..,"source":"USD","quotes":{"USDVND":25850,...}}.
    Lỗi vẫn trả HTTP 200 với success=false nên phải kiểm tra thủ công."""
    if not j.get("success", False):
        err = j.get("error", {})
        raise ValueError(f"currencylayer lỗi {err.get('code')}: {err.get('info')}")
    src = j.get("source", "USD")
    rates = {k[len(src):]: v for k, v in j["quotes"].items() if k.startswith(src)}
    rates[src] = 1.0
    ts = j.get("timestamp")
    as_of = time.strftime("%Y-%m-%d %H:%M UTC", time.gmtime(ts)) if ts else ""
    return Parsed(rates=rates, total_codes=len(rates), fiat_codes=None, as_of=as_of)


def parse_fastforex(j):
    """/fetch-all: {"base":"USD","results":{"EUR":0.91,...},"updated":"...","ms":4}"""
    if "results" not in j:
        raise ValueError(f"fastforex lỗi: {str(j)[:120]}")
    rates = {k: v for k, v in j["results"].items() if isinstance(v, (int, float))}
    rates[j.get("base", "USD")] = 1.0
    return Parsed(rates=rates, total_codes=len(rates), fiat_codes=None, as_of=j.get("updated", ""))


def parse_ecb_xml(text):
    """ECB công bố theo EUR -> quy đổi sang cơ sở USD."""
    ns = {"e": "http://www.ecb.int/vocabulary/2002-08-01/eurofxref"}
    root = ET.fromstring(text)
    day = root.find(".//e:Cube/e:Cube", ns)
    eur = {c.get("currency"): float(c.get("rate")) for c in day.findall("e:Cube", ns)}
    usd = eur["USD"]
    rates = {k: v / usd for k, v in eur.items() if k != "USD"}
    rates["USD"] = 1.0
    rates["EUR"] = 1.0 / usd
    return Parsed(rates=rates, total_codes=len(rates), fiat_codes=len(rates), as_of=day.get("time", ""))


# ----------------------------- DANH SÁCH API -----------------------------
APIS = [
    {
        "name": "Frankfurter v2 (tổng hợp NHTW)",
        "nhom": "NHTW tổng hợp - không cần key",
        "nguon": "Tổng hợp từ nhiều ngân hàng trung ương (theo frankfurter.dev)",
        "urls": ["https://api.frankfurter.dev/v2/rates?base=USD&expand=providers"],
        "hist": "https://api.frankfurter.dev/v2/rates?base=USD&date={date}",
        "parse": parse_frankfurter_v2,
    },
    {
        "name": "Frankfurter v1 (ECB)",
        "nhom": "NHTW - không cần key",
        "nguon": "ECB",
        "urls": ["https://api.frankfurter.dev/v1/latest?base=USD"],
        "hist": "https://api.frankfurter.dev/v1/{date}?base=USD",
        "parse": parse_frankfurter_v1,
    },
    {
        "name": "ECB trực tiếp (XML)",
        "nhom": "NHTW - không cần key",
        "nguon": "ECB (tỷ giá tham chiếu theo EUR, đã quy đổi sang USD)",
        "urls": ["https://www.ecb.europa.eu/stats/eurofxref/eurofxref-daily.xml"],
        "hist": None,
        "text": True,
        "parse": parse_ecb_xml,
    },
    {
        "name": "fawazahmed0/exchange-api",
        "nhom": "Thương mại/mã nguồn mở - không cần key",
        "nguon": "Tổng hợp mid-market tham khảo, KHÔNG phải ngân hàng trung ương",
        "urls": [
            "https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@latest/v1/currencies/usd.json",
            "https://latest.currency-api.pages.dev/v1/currencies/usd.json",
        ],
        "hist": "https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@{date}/v1/currencies/usd.json",
        "parse": parse_fawaz,
    },
    {
        "name": "open.er-api.com",
        "nhom": "Thương mại - không cần key",
        "nguon": "Chưa rõ - cần đọc trang methodology của nhà cung cấp",
        "urls": ["https://open.er-api.com/v6/latest/USD"],
        "hist": None,
        "parse": parse_open_er,
    },
    {
        "name": "Open Exchange Rates",
        "nhom": "Thương mại - cần key",
        "nguon": "Chưa rõ - cần đọc trang tài liệu của nhà cung cấp",
        "key_env": "OXR_API_KEY",
        "urls": ["https://openexchangerates.org/api/latest.json?app_id={key}"],
        "hist": "https://openexchangerates.org/api/historical/{date}.json?app_id={key}",
        "parse": parse_oxr,
    },
    {
        "name": "currencylayer (gói Free)",
        "nhom": "Thương mại - cần key",
        "nguon": "Tổng hợp thương mại (apilayer), KHÔNG phải NHTW; gói Free: 100 lượt/tháng, cập nhật theo ngày",
        "key_env": "CURRENCYLAYER_API_KEY",
        "urls": ["http://api.currencylayer.com/live?access_key={key}&source=USD"],  # gói Free chỉ có HTTP
        "hist": None,
        "parse": parse_currencylayer,
    },
    {
        "name": "FastForex (dùng thử)",
        "nhom": "Thương mại - cần key",
        "nguon": "Tổng hợp thương mại (fastforex.io), KHÔNG phải NHTW; đang dùng thử 7 ngày",
        "key_env": "FASTFOREX_API_KEY",
        "key_header": "X-API-Key",
        "urls": ["https://api.fastforex.io/fetch-all?from=USD"],
        "hist": "https://api.fastforex.io/historical?date={date}&from=USD",
        "parse": parse_fastforex,
    },
]


# ----------------------------- HÀM PHỤ -----------------------------

def fetch(urls, as_text=False, headers=None):
    """Thử lần lượt các URL, trả về (dữ liệu, ms, status, url_đã_dùng)."""
    last = None
    for u in urls:
        try:
            t = time.time()
            r = requests.get(u, headers={**HEADERS, **(headers or {})}, timeout=TIMEOUT)
            ms = int((time.time() - t) * 1000)
            r.raise_for_status()
            return (r.text if as_text else r.json()), ms, r.status_code, u
        except Exception as e:
            last = e
    raise last


def status_of(exc):
    if isinstance(exc, requests.HTTPError) and exc.response is not None:
        return f"HTTP {exc.response.status_code}"
    return f"lỗi: {type(exc).__name__}"


def api_headers(api, key):
    return {api["key_header"]: key} if api.get("key_header") and key else None


def check_history(api, key):
    if not api.get("hist"):
        return "n/a"
    try:
        url = api["hist"].format(date=HIST_DATE, key=key)
        data, _, _, _ = fetch([url], api.get("text", False), api_headers(api, key))
        return "OK" if api["parse"](data).rates else "không có dữ liệu"
    except Exception as e:
        return status_of(e)


def check_frankfurter_providers():
    """Danh sách nhà cung cấp (NHTW) của Frankfurter; tìm xem có Việt Nam không."""
    try:
        data, _, _, _ = fetch(["https://api.frankfurter.dev/v2/providers"])
        df = pd.json_normalize(data if isinstance(data, list) else data.get("providers", data))
        text = df.astype(str).apply(lambda col: col.str.lower())
        mask = text.apply(lambda col: col.str.contains("viet|sbv|nhnn|vnd")).any(axis=1)
        return df, df[mask]
    except Exception as e:
        print(f"  (không lấy được /v2/providers: {status_of(e)})")
        return pd.DataFrame(), pd.DataFrame()


def tidy(df):
    """Chuyển ô dạng list/dict thành chuỗi để ghi Excel."""
    df = df.copy()
    for c in df.columns:
        df[c] = df[c].apply(lambda x: str(x) if isinstance(x, (list, dict)) else x)
    return df


def _num(x):
    try:
        return float(str(x).replace(",", "").strip())
    except Exception:
        return None


# ----------------------------- QUY ĐỔI VND -----------------------------

def build_vnd_table(all_rates, codes):
    """all_rates: {api: {mã: số đơn vị mã đó/1 USD}} -> (DataFrame VND/1 đơn vị, VND/USD tham chiếu, cảnh báo).
    API không có VND (ECB) được tính chéo qua VND/USD tham chiếu = trung vị các API có VND."""
    vnd_usd = [r["VND"] for r in all_rates.values() if r.get("VND")]
    if not vnd_usd:
        return pd.DataFrame(), None, ["Không API nào có VND"]
    ref = statistics.median(vnd_usd)
    warns, rows = [], []
    for c in codes:
        row = {"ma": c}
        vals = []
        for name, r in all_rates.items():
            if r.get(c):
                v = r.get("VND", ref) / r[c]
                row[name] = round(v, 4)
                vals.append(v)
        if len(vals) >= 2:
            med = statistics.median(vals)
            row["trung_vi_VND"] = round(med, 4)
            dev = max(abs(v - med) / med * 100 for v in vals)
            row["lech_max_%"] = round(dev, 3)
            if dev > WARN_PCT:
                warns.append(f"{c}: lệch {dev:.2f}% giữa các API")
        rows.append(row)
    return pd.DataFrame(rows), ref, warns


# ----------------------------- TẦNG NHTW -----------------------------

def build_nguon_goc(df_prov, codes):
    """Với mỗi tiền tệ: các nhà cung cấp của đúng quốc gia đó (hoặc phát hành theo tiền đó) trong Frankfurter.
    Chỉ tính là 'có NHTW' khi có nguồn không thuộc nhóm hải quan/kho bạc/crypto/tổ chức quốc tế."""
    rows, missing = [], []
    today = datetime.now(timezone.utc).date()
    for c in codes + ["VND"]:
        qg = CCY_QUOC_GIA.get(c, set())
        m = df_prov[df_prov["country_code"].isin(qg) | (df_prov["pivot_currency"] == c)] if not df_prov.empty else pd.DataFrame()
        found_cb = False
        for _, r in m.iterrows():
            la_nhtw = r["key"] not in NGUON_KHONG_PHAI_NHTW
            found_cb = found_cb or la_nhtw
            try:
                tuoi = (today - pd.to_datetime(r["end_date"]).date()).days
            except Exception:
                tuoi = None
            rows.append({"ma": c, "nhtw_key": r["key"], "nhtw_ten": r["name"], "quoc_gia": r["country_code"],
                         "la_NHTW": la_nhtw, "loai_ty_gia": r["rate_type"], "tan_suat": r["publish_cadence"],
                         "ngay_cuoi": r["end_date"], "tuoi_du_lieu_ngay": tuoi,
                         "link_du_lieu_goc": r["data_url"]})
        if not found_cb:
            rows.append({"ma": c, "nhtw_key": None, "nhtw_ten": NHTW_TEN.get(c, ""), "la_NHTW": None,
                         "ghi_chu": "KHÔNG CÓ trong Frankfurter"})
            missing.append(c)
    return pd.DataFrame(rows), missing


def build_nhtw_layer(frank_prov, df_prov, codes):
    """Tỷ giá theo từng NHTW (từ Frankfurter v2 expand=providers): mã, NHTW, ngày, X/USD, loại trừ, độ lệch."""
    names = {}
    if not df_prov.empty:
        names = {r["key"]: (r["name"], r["country_code"]) for _, r in df_prov.iterrows()}
    rows, warns = [], []
    for c in codes:
        provs = frank_prov.get(c) or []
        good = [p["rate"] for p in provs if p.get("rate") and not p.get("excluded")]
        med = statistics.median(good) if good else None
        for p in provs:
            k = p.get("key")
            dev = (p["rate"] - med) / med * 100 if med and p.get("rate") else None
            rows.append({"ma": c, "nhtw_key": k, "nhtw_ten": names.get(k, ("", ""))[0],
                         "quoc_gia": names.get(k, ("", ""))[1], "ngay": p.get("date"),
                         "so_don_vi_tren_1USD": p.get("rate"), "bi_loai": bool(p.get("excluded", False)),
                         "lech_vs_trung_vi_NHTW_%": round(dev, 3) if dev is not None else None})
            if dev is not None and abs(dev) > NHTW_PCT and not p.get("excluded"):
                warns.append(f"NHTW {k} {c}: lệch {dev:.1f}% so với trung vị các NHTW nhưng vẫn vào phép tính")
    return pd.DataFrame(rows), warns


# ----------------------------- TẦNG VIỆT NAM (VIETCOMBANK) -----------------------------

def fetch_vcb_xml():
    """Trang XML công khai của Vietcombank (không có cam kết hỗ trợ). Trả (dict, thời điểm)."""
    r = requests.get(VCB_XML_URL, headers=HEADERS, timeout=TIMEOUT)
    print(f"  [vcb_xml] HTTP {r.status_code}, {len(r.content)} byte")
    r.raise_for_status()
    root = ET.fromstring(r.content)
    out = {}
    for e in root.iter("Exrate"):
        out[e.get("CurrencyCode")] = {"buy_cash": _num(e.get("Buy")),
                                       "buy_transfer": _num(e.get("Transfer")),
                                       "sell": _num(e.get("Sell"))}
    return out, root.findtext("DateTime")


def build_vn_table(vcb, med, codes):
    """So trung điểm mua-bán của VCB với trung vị các API (giá mua thấp hơn thị trường là bình thường)."""
    rows, warns = [], []
    for c in codes:
        rec = vcb.get(c)
        row = {"ma": c, "trung_vi_API_VND": med.get(c)}
        if rec:
            mua, ban = rec.get("buy_transfer"), rec.get("sell")
            row.update({"vcb_mua_tien_mat": rec.get("buy_cash"), "vcb_mua_chuyen_khoan": mua, "vcb_ban": ban})
            m = med.get(c)
            if mua and m:
                mid = (mua + ban) / 2 if ban else mua
                dev = (mid - m) / m * 100
                row["vcb_lech_trung_diem_%"] = round(dev, 3)
                ok = abs(dev) <= VCB_MID_PCT and (not ban or ban >= mua)
                row["vcb_hop_le"] = "OK" if ok else "SAI"
                if not ok:
                    warns.append(f"vcb {c}: mua CK={mua}, bán={ban}, trung điểm lệch {dev:.1f}% -> KHÔNG TIN")
            else:
                row["vcb_hop_le"] = "thiếu số"
        else:
            row["vcb_hop_le"] = "VCB không niêm yết"
        rows.append(row)
    return pd.DataFrame(rows), warns


# ----------------------------- BẢNG CHỐT -----------------------------

def build_final(f2_rates, df_vnd, df_vn, nhtw_count, now, vcb_time):
    """Bảng đưa vào hệ thống: mỗi tiền tệ một dòng."""
    med = df_vnd.set_index("ma")["trung_vi_VND"].to_dict() if not df_vnd.empty else {}
    vn = df_vn.set_index("ma").to_dict("index") if not df_vn.empty else {}
    f2_rates = {**f2_rates, "USD": 1.0}
    f2_vnd = f2_rates.get("VND")
    rows = []
    for c in LOGI_CODES:
        gia, nguon = None, None
        if f2_vnd and f2_rates.get(c):
            gia, nguon = f2_vnd / f2_rates[c], "Frankfurter v2 (tổng hợp NHTW)"
        elif med.get(c):
            gia, nguon = med[c], "trung vị các API (không có ở Frankfurter v2)"
        v = vn.get(c, {})
        ok = v.get("vcb_hop_le") == "OK"
        rows.append({
            "ma": c,
            "gia_VND_tham_khao": round(gia, 4) if gia else None,
            "nguon_gia": nguon,
            "trung_vi_cac_API": med.get(c),
            "lech_vs_trung_vi_%": round((gia - med[c]) / med[c] * 100, 3) if gia and med.get(c) else None,
            "so_NHTW_trong_tinh_toan": nhtw_count.get(c),
            "vcb_mua_chuyen_khoan": v.get("vcb_mua_chuyen_khoan") if ok else None,
            "vcb_ban": v.get("vcb_ban") if ok else None,
            "ung_vien_ty_gia_hai_quan": v.get("vcb_mua_chuyen_khoan") if ok else None,
            "vcb_trang_thai": v.get("vcb_hop_le"),
            "vcb_thoi_diem": vcb_time,
            "thoi_diem_quet_UTC": now.strftime("%Y-%m-%d %H:%M"),
        })
    return pd.DataFrame(rows)


# ----------------------------- CHẠY CHÍNH -----------------------------

def main():
    now = datetime.now(timezone.utc)
    rows, cross, vnd_rows = [], {}, []
    all_rates, frank_prov = {}, {}
    backlog = []                    # nguồn chưa lấy được -> chạy sau

    for api in APIS:
        row = {"api": api["name"], "nhom": api["nhom"], "nguon_theo_tai_lieu": api["nguon"],
               "can_key": "có" if api.get("key_env") else "không"}
        key = os.environ.get(api["key_env"]) if api.get("key_env") else None
        if api.get("key_env") and not key:
            row["status"] = f"bỏ qua (thiếu {api['key_env']})"
            rows.append(row)
            print(f"- {api['name']}: bỏ qua, chưa có key")
            backlog.append({"hang_muc": api["name"], "ly_do": f"thiếu {api['key_env']}",
                            "huong_xu_ly": "đăng ký key, thêm vào GitHub Secrets rồi chạy lại"})
            continue
        try:
            urls = [u.format(key=key) for u in api["urls"]]
            data, ms, code, _ = fetch(urls, api.get("text", False), api_headers(api, key))
            res = api["parse"](data)
            hist = check_history(api, key)
            row.update({
                "status": code, "latency_ms": ms, "so_ma_tien_te": res.total_codes,
                "so_tien_phap_dinh": res.fiat_codes if res.fiat_codes is not None else "không tách được",
                "co_VND": "VND" in res.rates, "VND_per_USD": res.rates.get("VND"),
                "ngay_du_lieu": res.as_of, "lich_su_" + HIST_DATE: hist,
            })
            if hist not in ("OK", "n/a"):
                backlog.append({"hang_muc": f"{api['name']} - lịch sử", "ly_do": hist,
                                "huong_xu_ly": "kiểm tra gói/key hoặc cú pháp ngày; không dùng làm nguồn lịch sử"})
            cross[api["name"]] = {c: res.rates.get(c) for c in CHECK_CODES}
            all_rates[api["name"]] = res.rates
            if res.providers:
                frank_prov = res.providers
            for p in res.vnd_providers:
                vnd_rows.append({"nguon_NHTW": p.get("key"), "ngay": p.get("date"),
                                 "VND_per_USD": p.get("rate"),
                                 "bi_loai_khoi_tinh_toan": bool(p.get("excluded", False))})
            print(f"- {api['name']}: OK ({ms} ms, {res.total_codes} mã, VND={'có' if 'VND' in res.rates else 'không'})")
        except Exception as e:
            row["status"] = status_of(e)
            print(f"- {api['name']}: {row['status']} {type(e).__name__}")
            backlog.append({"hang_muc": api["name"], "ly_do": f"{row['status']} {str(e)[:80]}",
                            "huong_xu_ly": "chạy lại; nếu vẫn lỗi, xem log và sửa parser/key"})
        rows.append(row)
        time.sleep(0.5)

    df_main = pd.DataFrame(rows)

    # So sánh chéo 5 cặp
    df_cross = pd.DataFrame(cross).T
    df_dev = pd.DataFrame(index=df_cross.index)
    for c in CHECK_CODES:
        vals = df_cross[c].dropna() if c in df_cross else []
        if len(vals) >= 2:
            med = statistics.median(vals)
            df_dev[f"{c}_lech_%_so_voi_trung_vi"] = ((df_cross[c] - med) / med * 100).round(3)
    df_cross = df_cross.reset_index().rename(columns={"index": "api"})
    df_dev = df_dev.reset_index().rename(columns={"index": "api"})

    df_vnd_src = pd.DataFrame(vnd_rows)
    if not df_vnd_src.empty:
        df_vnd_src = df_vnd_src.sort_values("VND_per_USD")

    # Quy đổi VND
    df_vnd, ref, warns = build_vnd_table(all_rates, LOGI_CODES)
    med = df_vnd.set_index("ma")["trung_vi_VND"].to_dict() if not df_vnd.empty else {}

    # Tầng NHTW
    df_prov, df_prov_vn = check_frankfurter_providers()
    df_goc, missing_cb = (build_nguon_goc(df_prov, LOGI_CODES) if not df_prov.empty else (pd.DataFrame(), []))
    df_nhtw, nhtw_warns = build_nhtw_layer(frank_prov, df_prov, LOGI_CODES)
    warns += nhtw_warns
    nhtw_count = ({c: int(((df_nhtw["ma"] == c) & (~df_nhtw["bi_loai"])).sum()) for c in LOGI_CODES}
                  if not df_nhtw.empty else {})
    for c in missing_cb:
        backlog.append({"hang_muc": f"NHTW phát hành {c}: {NHTW_TEN.get(c, c)}",
                        "ly_do": "không có trong danh sách nhà cung cấp của Frankfurter",
                        "huong_xu_ly": "tích hợp trực tiếp API/cổng dữ liệu của ngân hàng này (chạy sau)"})

    # Tầng Việt Nam
    vcb, vcb_time = {}, None
    try:
        vcb, vcb_time = fetch_vcb_xml()
        print(f"  [vcb_xml] {len(vcb)} tiền tệ, thời điểm {vcb_time}")
        warns.append(f"THÔNG TIN: bảng Vietcombank (XML) có thời điểm {vcb_time}; "
                     f"quét lúc {now:%Y-%m-%d %H:%M} UTC ({now:%A})")
        if "USD" not in vcb:
            warns.append("vcb_xml: không có USD")
    except Exception as e:
        print(f"  [vcb_xml] LỖI {type(e).__name__}: {e}")
        warns.append(f"vcb_xml: LỖI {type(e).__name__} {str(e)[:100]}")
        backlog.append({"hang_muc": "Vietcombank XML", "ly_do": f"{type(e).__name__}",
                        "huong_xu_ly": "chạy lại; nếu vẫn lỗi, thử cách khác hoặc xin dịch vụ dữ liệu chính thức"})
    df_vn, vn_warns = build_vn_table(vcb, med, LOGI_CODES)
    warns += vn_warns
    khong_niem_yet = [c for c in LOGI_CODES if vcb and c not in vcb]
    if khong_niem_yet:
        backlog.append({"hang_muc": "Tỷ giá hải quan: " + ", ".join(khong_niem_yet),
                        "ly_do": "Vietcombank không niêm yết các tiền tệ này",
                        "huong_xu_ly": "theo NĐ 252/2026 tính chéo theo tỷ giá SBV; cần nguồn SBV (chạy sau)"})
    backlog.append({"hang_muc": "SBV - tỷ giá trung tâm VND/USD", "ly_do": "chưa có API xác nhận; Frankfurter không có SBV",
                    "huong_xu_ly": "tìm cổng dữ liệu sbv.gov.vn hoặc xin dịch vụ dữ liệu chính thức (chạy sau)"})

    # Bảng chốt
    f2 = all_rates.get("Frankfurter v2 (tổng hợp NHTW)", {})
    df_final = build_final(f2, df_vnd, df_vn, nhtw_count, now, vcb_time)
    df_backlog = pd.DataFrame(backlog)

    # In màn hình
    pd.set_option("display.width", 240)
    pd.set_option("display.max_columns", 40)
    print("\n== BẢNG SO SÁNH ==");
    print(df_main.to_string(index=False))
    print(f"\n== QUY ĐỔI VND (VND/USD tham chiếu = {ref}) ==")
    print(df_vnd.to_string(index=False))
    print("\n== VIỆT NAM (VCB) ==");
    print(df_vn.to_string(index=False))
    print("\n== BẢNG CHỐT ==");
    print(df_final.to_string(index=False))
    print("\n== CẢNH BÁO ==", *(warns or ["không có"]), sep="\n  ")
    print("\n== CHO CHẠY SAU ==", *([f"{b['hang_muc']}: {b['ly_do']}" for b in backlog] or ["không có"]), sep="\n  ")

    # Ghi file
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as xw:
        sheets = [("ty_gia_chot", df_final), ("so_sanh", df_main), ("ty_gia", df_cross), ("do_lech", df_dev),
                  ("quy_doi_VND", df_vnd), ("VN_Vietcombank", df_vn), ("NHTW_theo_nuoc", df_nhtw),
                  ("NHTW_phat_hanh", df_goc), ("VND_nguon_frankfurter", df_vnd_src),
                  ("canh_bao", pd.DataFrame({"canh_bao": warns or ["không có"]})),
                  ("cho_chay_sau", df_backlog), ("frankfurter_providers", df_prov)]
        for name, df in sheets:
            if df is not None and not df.empty:
                tidy(df).to_excel(xw, sheet_name=name, index=False)
        for ws in xw.book.worksheets:
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(width + 2, 60)

    df_final.to_csv("ty_gia_VND_chot.csv", index=False, encoding="utf-8-sig")
    with open("ty_gia_VND_chot.json", "w", encoding="utf-8") as f:
        json.dump({"quet_luc_UTC": now.isoformat(), "vnd_per_usd_tham_chieu": ref, "vcb_thoi_diem": vcb_time,
                   "canh_bao": warns, "rows": json.loads(df_final.to_json(orient="records"))},
                  f, ensure_ascii=False, indent=1)
    os.makedirs("lich_su", exist_ok=True)
    df_final.to_csv(f"lich_su/ty_gia_chot_{now:%Y%m%d_%H%M}.csv", index=False, encoding="utf-8-sig")
    print(f"\nĐã ghi: {OUTPUT_FILE}, ty_gia_VND_chot.csv/.json, lich_su/")


if __name__ == "__main__":
    main()
