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
]


# ----------------------------- HÀM PHỤ -----------------------------

def fetch(urls, as_text=False):
    """Thử lần lượt các URL, trả về (dữ liệu, ms, status, url_đã_dùng)."""
    last = None
    for u in urls:
        try:
            t = time.time()
            r = requests.get(u, headers=HEADERS, timeout=TIMEOUT)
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


def check_history(api, key):
    if not api.get("hist"):
        return "n/a"
    try:
        url = api["hist"].format(date=HIST_DATE, key=key)
        data, _, _, _ = fetch([url], api.get("text", False))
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


def fetch_vn_banks():
    """SBV + Vietcombank qua vapi.vnappmob.com (key miễn phí, hết hạn 15 ngày; hoặc đặt VAPI_KEY)."""
    out = {}
    try:
        key = os.environ.get("VAPI_KEY")
        if not key:
            j, _, _, _ = fetch(["https://vapi.vnappmob.com/api/request_api_key?scope=exchange_rate"])
            key = j["results"] if isinstance(j, dict) else j
        for bank in VN_BANKS:
            r = requests.get(f"https://vapi.vnappmob.com/api/v2/exchange_rate/{bank}",
                             headers={**HEADERS, "Authorization": f"Bearer {key}"}, timeout=TIMEOUT)
            r.raise_for_status()
            out[bank] = {x["currency"]: x for x in r.json()["results"]}
    except Exception as e:
        print(f"  (không lấy được vapi.vnappmob.com: {status_of(e)} {e})")
    return out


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
            data, ms, code, _ = fetch(urls, api.get("text", False))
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
    vn = fetch_vn_banks()
    vn_rows = []
    for c in LOGI_CODES:
        v, s = vn.get("vcb", {}).get(c), vn.get("sbv", {}).get(c)
        if v or s:
            vn_rows.append({
                "ma": c,
                "VCB_mua_tien_mat": v.get("buy_cash") if v else None,
                "VCB_mua_chuyen_khoan": v.get("buy_transfer") if v else None,   # ứng viên tỷ giá hải quan (NĐ 252/2026)
                "VCB_ban": v.get("sell") if v else None,
                "SBV_mua": s.get("buy") if s else None,
                "SBV_ban": s.get("sell") if s else None,
            })
    df_vn = pd.DataFrame(vn_rows)
    if not df_vn.empty and not df_vnd_conv.empty:       # so VCB với trung vị các API
        m = df_vnd_conv.set_index("ma").get("trung_vi_VND")
        df_vn["lech_VCB_ck_vs_trung_vi_%"] = [
            round((r.VCB_mua_chuyen_khoan - m[r.ma]) / m[r.ma] * 100, 3)
            if r.ma in m.index and pd.notna(r.VCB_mua_chuyen_khoan) else None
            for r in df_vn.itertuples()]
    if not vn:
        warns.append("Không lấy được SBV/Vietcombank (vapi.vnappmob.com)")
    print(f"\n== QUY ĐỔI VND (VND/USD tham chiếu = {ref}) ==")
    print(df_vnd_conv.to_string(index=False))
    if not df_vn.empty:
        print("\n== SBV / VIETCOMBANK ==")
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