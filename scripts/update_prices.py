"""Fetch the latest close for every covered company and write data/prices.json.

Runs in GitHub Actions after the ASX close each trading day. If a fetch fails,
the previous value is kept and marked stale, so the site never shows a blank.
"""
import json, datetime, pathlib, urllib.request

TICKERS = {  # site key -> Yahoo Finance symbol
    "CHC": "CHC.AX", "SHL": "SHL.AX", "MTS": "MTS.AX", "NXT": "NXT.AX",
    "TCL": "TCL.AX", "COH": "COH.AX", "AMCR": "AMCR", "HON": "HON",
}
OUT = pathlib.Path(__file__).resolve().parent.parent / "data" / "prices.json"


def fetch(symbol):
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}?range=1mo&interval=1d"
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (portfolio price updater)"})
    with urllib.request.urlopen(req, timeout=20) as r:
        res = json.load(r)["chart"]["result"][0]
    meta = res["meta"]
    closes = [c for c in res["indicators"]["quote"][0]["close"] if c is not None]
    stamps = res["timestamp"][-len(closes):]
    return {
        "price": round(meta.get("regularMarketPrice") or closes[-1], 4),
        "currency": meta.get("currency"),
        "date": datetime.datetime.utcfromtimestamp(meta.get("regularMarketTime") or stamps[-1]).strftime("%Y-%m-%d"),
        "history": [[datetime.datetime.utcfromtimestamp(t).strftime("%Y-%m-%d"), round(c, 4)] for t, c in zip(stamps, closes)],
        "stale": False,
    }


def main():
    old = json.loads(OUT.read_text()) if OUT.exists() else {"quotes": {}}
    quotes = {}
    for key, sym in TICKERS.items():
        try:
            quotes[key] = fetch(sym)
        except Exception as e:  # keep the last good value
            prev = old.get("quotes", {}).get(key)
            if prev:
                prev["stale"] = True
                quotes[key] = prev
            print(f"warn: {sym}: {e}")
    OUT.write_text(json.dumps({"updated": datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%MZ"), "quotes": quotes}, indent=1))
    print("wrote", OUT, len(quotes), "quotes")


if __name__ == "__main__":
    main()
