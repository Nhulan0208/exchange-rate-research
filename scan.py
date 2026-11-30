import requests, time
import pandas as pd

APIS = {
    "Frankfurter (ECB)": {
        "url": "https://api.frankfurter.dev/v1/latest?base=USD",
        "get_rates": lambda j: j["rates"],
    },
    "open.er-api.com": {
        "url": "https://open.er-api.com/v6/latest/USD",
        "get_rates": lambda j: j["rates"],
    },
}

rows = []
for name, cfg in APIS.items():
    try:
        t = time.time()
        r = requests.get(cfg["url"], timeout=10)
        ms = int((time.time() - t) * 1000)
        rates = cfg["get_rates"](r.json())
        rows.append({
            "api": name,
            "status": r.status_code,
            "latency_ms": ms,
            "so_tien_te": len(rates),
            "co_VND": "VND" in rates,
            "VND": rates.get("VND"),
        })
    except Exception as e:
        rows.append({"api": name, "status": f"lỗi: {e}"})

df = pd.DataFrame(rows)
print(df)
df.to_excel("so_sanh_api.xlsx", index=False)
