"""
Quét và so sánh các API tỷ giá (Exchange Rate).
Kết quả: in ra màn hình + ghi file so_sanh_api.xlsx (nhiều sheet).

Chạy: python scan.py
Tùy chọn: đặt biến môi trường OXR_API_KEY để thêm Open Exchange Rates.
"""
import os
import time
import statistics
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

import pandas as pd
import requests

TIMEOUT = 20
HEADERS = {"User-Agent": "exchange-rate-research/1.0"}
OUTPUT_FILE = "so_sanh_api.xlsx"
HIST_DATE = "2020-01-02"                       # ngày dùng để thử dữ liệu lịch sử
CHECK_CODES = ["VND", "EUR", "JPY", "GBP", "CNY"]  # các cặp dùng để so sánh chéo
CRYPTO_SOURCES = {"CM", "ESTV", "JVCEA"}       # nguồn crypto trong Frankfurter v2
METALS = {"XAU", "XAG", "XPT", "XPD"}
# Tiền tệ logistics Việt Nam - các nước (quy đổi ra VND)
LOGI_CODES = ["USD", "CNY", "EUR", "JPY", "KRW", "THB", "SGD", "MYR", "IDR", "INR", "HKD",
              "TWD", "GBP", "AUD", "CAD", "AED", "SAR", "PHP", "RUB", "KHR", "LAK"]
VN_BANKS = ["sbv", "vcb"]                      # vapi.vnappmob.com: SBV + Vietcombank
WARN_PCT = 1.0                                 # cảnh báo nếu lệch > 1% so với trung vị


@dataclass
class Parsed:
    rates: dict = field(default_factory=dict)  # mã tiền -> số đơn vị tiền đó cho 1 USD
    total_codes: int = 0                       # tổng số mã trả về (gồm cả crypto nếu có)
    fiat_codes: int | None = None              # số tiền pháp định (None nếu không tách được)
    as_of: str = ""                            # ngày của dữ liệu
    vnd_providers: list = field(default_factory=list)


# ----------------------------- PARSERS -----------------------------

def parse_frankfurter_v2(j):
    """v2 trả về LIST: [{date, base, quote, rate, providers:[{key,date,rate,excluded?}]}]"""
    p = Parsed(total_codes=len(j))
    dates = []
    for item in j:
        quote = item["quote"]
        provs = item.get("providers") or []
        keys = {x.get("key") for x in provs}
        if keys and keys <= CRYPTO_SOURCES:    # crypto -> bỏ khỏi danh sách tiền pháp định
            continue
        if quote in METALS:
            continue
        p.rates[quote] = item["rate"]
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
    """currencylayer: {"success":true,"timestamp":..,"source":"USD","quotes":{"USDVND":25850,...}}.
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
    """fastforex /fetch-all: {"base":"USD","results":{"EUR":0.91,...},"updated":"...","ms":4}"""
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
# Thêm API mới: copy một khối dict, đổi url + parse.
APIS = [
    {
        "name": "Frankfurter v2 (tổng hợp NHTW)",
        "nhom": "Tổng hợp - không cần key",
        "nguon": "Tổng hợp từ nhiều ngân hàng trung ương (theo frankfurter.dev)",
        "urls": ["https://api.frankfurter.dev/v2/rates?base=USD&expand=providers"],
        "hist": "https://api.frankfurter.dev/v2/rates?base=USD&date={date}",
        "parse": parse_frankfurter_v2,
    },
    {
        "name": "Frankfurter v1 (ECB)",
        "nhom": "Tổng hợp - không cần key",
        "nguon": "ECB",
        "urls": ["https://api.frankfurter.dev/v1/latest?base=USD"],
        "hist": "https://api.frankfurter.dev/v1/{date}?base=USD",
        "parse": parse_frankfurter_v1,
    },
    {
        "name": "ECB trực tiếp (XML)",
        "nhom": "Ngân hàng trung ương - không cần key",
        "nguon": "ECB (tỷ giá tham chiếu theo EUR, đã quy đổi sang USD)",
        "urls": ["https://www.ecb.europa.eu/stats/eurofxref/eurofxref-daily.xml"],
        "hist": None,
        "text": True,
        "parse": parse_ecb_xml,
    },
    {
        "name": "fawazahmed0/exchange-api",
        "nhom": "Mã nguồn mở - không cần key",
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
        "nhom": "Tổng hợp - không cần key",
        "nguon": "Chưa rõ - cần đọc trang methodology của nhà cung cấp",
        "urls": ["https://open.er-api.com/v6/latest/USD"],
        "hist": None,
        "parse": parse_open_er,
    },
    {
        "name": "Open Exchange Rates",
        "nhom": "Tổng hợp - cần key",
        "nguon": "Chưa rõ - cần đọc trang tài liệu của nhà cung cấp",
        "key_env": "OXR_API_KEY",
        "urls": ["https://openexchangerates.org/api/latest.json?app_id={key}"],
        "hist": "https://openexchangerates.org/api/historical/{date}.json?app_id={key}",
        "parse": parse_oxr,
    },
    {
        "name": "currencylayer (gói Free)",
        "nhom": "Tổng hợp - cần key",
        "nguon": "Tổng hợp thương mại (apilayer), KHÔNG phải ngân hàng trung ương; gói Free: 100 lượt/tháng, cập nhật theo ngày",
        "key_env": "CURRENCYLAYER_API_KEY",
        "urls": ["http://api.currencylayer.com/live?access_key={key}&source=USD"],   # gói Free chỉ có HTTP
        "hist": None,                                                                 # gói Free không có lịch sử
        "parse": parse_currencylayer,
    },
    {
        "name": "FastForex (dùng thử)",
        "nhom": "Tổng hợp - cần key",
        "nguon": "Tổng hợp thương mại (fastforex.io), KHÔNG phải ngân hàng trung ương; đang dùng thử 7 ngày",
        "key_env": "FASTFOREX_API_KEY",
        "key_header": "X-API-Key",                     # gửi key bằng header, không để trong URL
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
    """Lấy danh sách nhà cung cấp của Frankfurter, tìm xem có Việt Nam không."""
    try:
        data, _, _, _ = fetch(["https://api.frankfurter.dev/v2/providers"])
        df = pd.json_normalize(data if isinstance(data, list) else data.get("providers", data))
        text = df.astype(str).apply(lambda col: col.str.lower())
        mask = text.apply(lambda col: col.str.contains("viet|sbv|nhnn|vnd")).any(axis=1)
        return df, df[mask]
    except Exception as e:
        print(f"  (không lấy được /v2/providers: {status_of(e)})")
        return pd.DataFrame(), pd.DataFrame()


def build_vnd_table(all_rates, codes):
    """all_rates: {tên_api: {mã: số đơn vị mã đó cho 1 USD}}.
    Trả về (DataFrame VND/1 đơn vị, VND/USD tham chiếu, danh sách cảnh báo).
    API không có VND (ECB) được tính chéo qua VND/USD tham chiếu = trung vị các API có VND."""
    vnd_usd = [r["VND"] for r in all_rates.values() if r.get("VND")]
    warns = []
    if not vnd_usd:
        return pd.DataFrame(), None, ["Không API nào có VND"]
    ref = statistics.median(vnd_usd)
    rows = []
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


def _num(x):
    try:
        return float(str(x).replace(",", "").strip())
    except Exception:
        return None


def fetch_vcb_xml():
    """Trang XML công khai của Vietcombank (chưa có tài liệu chính thức). Trả (dict, thời điểm)."""
    url = "https://portal.vietcombank.com.vn/Usercontrols/TVPortal.TyGia/pXML.aspx"
    r = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
    print(f"  [vcb_xml] HTTP {r.status_code}, {len(r.content)} byte, đầu file: {r.text[:200]!r}")
    r.raise_for_status()
    root = ET.fromstring(r.content)
    out = {}
    for e in root.iter("Exrate"):
        out[e.get("CurrencyCode")] = {"buy_cash": _num(e.get("Buy")),
                                       "buy_transfer": _num(e.get("Transfer")),
                                       "sell": _num(e.get("Sell"))}
    return out, root.findtext("DateTime")


def fetch_vn_banks():
    """Nguồn Việt Nam: vcb_xml (Vietcombank), vcb và sbv (vapi.vnappmob.com). Mỗi nguồn gọi riêng,
    in chẩn đoán chi tiết. Trả (dict nguồn -> {mã: {buy_cash, buy_transfer, sell}}, cảnh báo)."""
    out, warns = {}, []
    try:
        d, when = fetch_vcb_xml()
        out["vcb_xml"] = d
        print(f"  [vcb_xml] {len(d)} tiền tệ, thời điểm {when}, USD={d.get('USD')}")
        if not d:
            warns.append("vcb_xml: đọc được nhưng không có dòng Exrate")
    except Exception as e:
        warns.append(f"vcb_xml: LỖI {type(e).__name__} {e}")
        print(f"  [vcb_xml] LỖI {type(e).__name__}: {e}")

    key = os.environ.get("VAPI_KEY")
    try:
        if not key:
            j, _, _, _ = fetch(["https://vapi.vnappmob.com/api/request_api_key?scope=exchange_rate"])
            key = j["results"] if isinstance(j, dict) else j
    except Exception as e:
        warns.append(f"vapi: không xin được key: {type(e).__name__} {e}")
        print(f"  [vapi] không xin được key: {e}")
        return out, warns
    for bank in VN_BANKS:
        try:
            r = requests.get(f"https://vapi.vnappmob.com/api/v2/exchange_rate/{bank}",
                             headers={**HEADERS, "Authorization": f"Bearer {key}"}, timeout=TIMEOUT)
            print(f"  [vapi/{bank}] HTTP {r.status_code}, đầu phản hồi: {r.text[:200]!r}")
            r.raise_for_status()
            res = r.json().get("results", [])
            print(f"  [vapi/{bank}] {len(res)} dòng, mã: {[x.get('currency') for x in res][:30]}")
            out["vapi_" + bank] = {x["currency"]: {
                "buy_cash": x.get("buy_cash", x.get("buy")), "buy_transfer": x.get("buy_transfer"),
                "sell": x.get("sell")} for x in res if x.get("currency")}
        except Exception as e:
            warns.append(f"vapi/{bank}: LỖI {type(e).__name__} {e}")
            print(f"  [vapi/{bank}] LỖI {type(e).__name__}: {e}")
    return out, warns


# ----------------------------- CHẠY CHÍNH -----------------------------

def main():
    rows, cross, vnd_rows = [], {}, []
    all_rates = {}

    for api in APIS:
        row = {
            "api": api["name"],
            "nhom": api["nhom"],
            "nguon_theo_tai_lieu": api["nguon"],
            "can_key": "có" if api.get("key_env") else "không",
        }
        key = os.environ.get(api["key_env"]) if api.get("key_env") else None
        if api.get("key_env") and not key:
            row["status"] = f"bỏ qua (thiếu {api['key_env']})"
            rows.append(row)
            print(f"- {api['name']}: bỏ qua, chưa có key")
            continue

        try:
            urls = [u.format(key=key) for u in api["urls"]]
            data, ms, code, _ = fetch(urls, api.get("text", False), api_headers(api, key))
            res = api["parse"](data)
            row.update({
                "status": code,
                "latency_ms": ms,
                "so_ma_tien_te": res.total_codes,
                "so_tien_phap_dinh": res.fiat_codes if res.fiat_codes is not None else "không tách được",
                "co_VND": "VND" in res.rates,
                "VND_per_USD": res.rates.get("VND"),
                "ngay_du_lieu": res.as_of,
                "lich_su_" + HIST_DATE: check_history(api, key),
            })
            cross[api["name"]] = {c: res.rates.get(c) for c in CHECK_CODES}
            all_rates[api["name"]] = res.rates
            for p in res.vnd_providers:
                vnd_rows.append({
                    "nguon_NHTW": p.get("key"),
                    "ngay": p.get("date"),
                    "VND_per_USD": p.get("rate"),
                    "bi_loai_khoi_tinh_toan": bool(p.get("excluded", False)),
                })
            print(f"- {api['name']}: OK ({ms} ms, {res.total_codes} mã, VND={'có' if 'VND' in res.rates else 'không'})")
        except Exception as e:
            row["status"] = status_of(e)
            print(f"- {api['name']}: {row['status']}")
        rows.append(row)
        time.sleep(0.5)

    df_main = pd.DataFrame(rows)

    # So sánh chéo: mỗi cặp so với trung vị của các API
    df_cross = pd.DataFrame(cross).T
    df_dev = pd.DataFrame(index=df_cross.index)
    for c in CHECK_CODES:
        vals = df_cross[c].dropna()
        if len(vals) >= 2:
            med = statistics.median(vals)
            df_dev[f"{c}_lech_%_so_voi_trung_vi"] = ((df_cross[c] - med) / med * 100).round(3)
    df_cross = df_cross.reset_index().rename(columns={"index": "api"})
    df_dev = df_dev.reset_index().rename(columns={"index": "api"})

    df_vnd = pd.DataFrame(vnd_rows)
    if not df_vnd.empty:
        df_vnd = df_vnd.sort_values("VND_per_USD")

    # ---- BƯỚC MỚI: quy đổi ra VND + nguồn Việt Nam ----
    df_vnd_conv, ref, warns = build_vnd_table(all_rates, LOGI_CODES)
    med = df_vnd_conv.set_index("ma")["trung_vi_VND"].to_dict() if not df_vnd_conv.empty else {}
    vn, vn_warns = fetch_vn_banks()
    warns += vn_warns
    vn_rows = []
    for c in LOGI_CODES:
        row = {"ma": c, "trung_vi_API_VND": med.get(c)}
        for src, d in vn.items():
            rec = d.get(c)
            if not rec:
                continue
            mua = rec.get("buy_transfer") or rec.get("buy_cash")     # ưu tiên mua chuyển khoản
            row[f"{src}_mua_tien_mat"] = rec.get("buy_cash")
            row[f"{src}_mua_chuyen_khoan"] = rec.get("buy_transfer")
            row[f"{src}_ban"] = rec.get("sell")
            m = med.get(c)
            if mua and m:
                dev = (mua - m) / m * 100
                row[f"{src}_lech_%"] = round(dev, 3)
                ok = abs(dev) <= 3 and (not rec.get("sell") or rec["sell"] >= mua)
                row[f"{src}_hop_le"] = "OK" if ok else "SAI"
                if not ok:
                    warns.append(f"{src} {c}: mua={mua}, bán={rec.get('sell')} lệch {dev:.1f}% so với trung vị -> KHÔNG TIN")
            else:
                row[f"{src}_hop_le"] = "thiếu số"
        vn_rows.append(row)
    for src in vn:
        if "USD" not in vn[src]:
            warns.append(f"{src}: không có USD")
    df_vn = pd.DataFrame(vn_rows)
    if len(df_vn.columns) <= 2:
        df_vn = pd.DataFrame()
    if not vn:
        warns.append("Không lấy được nguồn Việt Nam nào")
    print(f"\n== QUY ĐỔI VND (VND/USD tham chiếu = {ref}) ==")
    print(df_vnd_conv.to_string(index=False))
    if not df_vn.empty:
        print("\n== NGUỒN VIỆT NAM (vcb_xml, vapi_vcb, vapi_sbv) ==")
        print(df_vn.to_string(index=False))
    print("\n== CẢNH BÁO ==", *(warns or ["không có"]), sep="\n  ")

    print("\n== Nhà cung cấp của Frankfurter có Việt Nam/SBV không? ==")
    df_prov, df_prov_vn = check_frankfurter_providers()
    if df_prov_vn.empty:
        print("  Không thấy mục nào nhắc tới Việt Nam/SBV/VND trong danh sách nhà cung cấp.")
    else:
        print(df_prov_vn.to_string(index=False))

    pd.set_option("display.width", 220)
    pd.set_option("display.max_columns", 30)
    print("\n== BẢNG SO SÁNH ==")
    print(df_main.to_string(index=False))
    print("\n== TỶ GIÁ (1 USD = ?) ==")
    print(df_cross.to_string(index=False))
    print("\n== ĐỘ LỆCH SO VỚI TRUNG VỊ (%) ==")
    print(df_dev.to_string(index=False))
    if not df_vnd.empty:
        print("\n== NGUỒN CỦA VND TRONG FRANKFURTER V2 ==")
        print(df_vnd.to_string(index=False))

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as xw:
        df_main.to_excel(xw, sheet_name="so_sanh", index=False)
        df_cross.to_excel(xw, sheet_name="ty_gia", index=False)
        df_dev.to_excel(xw, sheet_name="do_lech", index=False)
        df_vnd_conv.to_excel(xw, sheet_name="quy_doi_VND", index=False)
        if not df_vn.empty:
            df_vn.to_excel(xw, sheet_name="VN_SBV_VCB", index=False)
        pd.DataFrame({"canh_bao": warns or ["không có"]}).to_excel(xw, sheet_name="canh_bao", index=False)
        if not df_vnd.empty:
            df_vnd.to_excel(xw, sheet_name="VND_nguon_frankfurter", index=False)
        if not df_prov.empty:
            df_prov.to_excel(xw, sheet_name="frankfurter_providers", index=False)
        for ws in xw.book.worksheets:
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(width + 2, 60)
    print(f"\nĐã ghi file: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()