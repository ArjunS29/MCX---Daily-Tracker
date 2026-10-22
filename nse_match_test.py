"""
Test 2: do NSE's official daily files give the same numbers as the
'NSE & BSE daily dump' sheet?  And what are the BSE "files" really?

Uses 19-Oct-2026, a day already typed into the dump (row 696).
Nothing is saved or changed.
"""
import io
import zipfile
from collections import defaultdict

import requests

DAY = "20261019"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36")

# What the dump has for 19-Oct-2026 (raw exchange units, before the /100 etc.)
DUMP = {
    "NSE cash turnover (Rs cr)": 96325.64,
    "NSE cash no. of trades": 37472377,
    "NSE F&O notional (Rs cr)": 63644779.11,
    "NSE index option premium (Rs cr)": 88644.39,
    "NSE stock option premium (Rs cr)": 6372.02,
    "NSE contracts traded": 430513108,
}


def get_csv(session, url):
    r = session.get(url, headers={"User-Agent": UA, "Referer": "https://www.nseindia.com/"}, timeout=60)
    r.raise_for_status()
    data = r.content
    if data[:2] == b"PK":
        z = zipfile.ZipFile(io.BytesIO(data))
        data = z.read(z.namelist()[0])
    lines = data.decode("utf-8", errors="replace").strip().splitlines()
    head = [h.strip() for h in lines[0].split(",")]
    rows = [dict(zip(head, [c.strip() for c in ln.split(",")])) for ln in lines[1:]]
    return head, rows


def f(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return 0.0


def main():
    s = requests.Session()
    cands = {}

    # ---------------- NSE cash ----------------
    head, cm = get_csv(s, f"https://nsearchives.nseindia.com/content/cm/BhavCopy_NSE_CM_0_0_0_{DAY}_F_0000.csv.zip")
    print(f"NSE cash file: {len(cm)} rows. Columns: {head}")
    by_series = defaultdict(float)
    for r in cm:
        by_series[r.get("SctySrs", "?")] += f(r.get("TtlTrfVal")) / 1e7
    print("  Turnover by series (Rs cr, top 8):",
          {k: round(v, 2) for k, v in sorted(by_series.items(), key=lambda x: -x[1])[:8]})
    cands["NSE cash turnover (Rs cr)"] = {
        "all series": sum(by_series.values()),
        "EQ+BE+BZ+SM+ST": sum(v for k, v in by_series.items() if k in ("EQ", "BE", "BZ", "SM", "ST")),
        "EQ only": by_series.get("EQ", 0.0),
    }
    cands["NSE cash no. of trades"] = {
        "all series": sum(f(r.get("TtlNbOfTxsExctd")) for r in cm),
        "EQ only": sum(f(r.get("TtlNbOfTxsExctd")) for r in cm if r.get("SctySrs") == "EQ"),
    }

    # ---------------- NSE F&O ----------------
    head, fo = get_csv(s, f"https://nsearchives.nseindia.com/content/fo/BhavCopy_NSE_FO_0_0_0_{DAY}_F_0000.csv.zip")
    print(f"\nNSE F&O file: {len(fo)} rows. Columns: {head}")
    t = defaultdict(lambda: defaultdict(float))
    for r in fo:
        k = r.get("FinInstrmTp", "?")
        vol, val, lot = f(r.get("TtlTradgVol")), f(r.get("TtlTrfVal")), f(r.get("NewBrdLotQty"))
        t[k]["val_cr"] += val / 1e7
        t[k]["vol"] += vol
        t[k]["contracts"] += vol / lot if lot else 0
        t[k]["strike_x_vol_cr"] += f(r.get("StrkPric")) * vol / 1e7
        t[k]["undl_x_vol_cr"] += f(r.get("UndrlygPric")) * vol / 1e7
        t[k]["txns"] += f(r.get("TtlNbOfTxsExctd"))
    for k, v in t.items():
        print(f"  {k}: " + ", ".join(f"{a}={b:,.2f}" for a, b in v.items()))

    opt = [k for k in t if k in ("IDO", "STO")]
    fut = [k for k in t if k in ("IDF", "STF")]
    S = lambda keys, a: sum(t[k][a] for k in keys)  # noqa: E731
    cands["NSE index option premium (Rs cr)"] = {"IDO TtlTrfVal": t["IDO"]["val_cr"]}
    cands["NSE stock option premium (Rs cr)"] = {"STO TtlTrfVal": t["STO"]["val_cr"]}
    cands["NSE F&O notional (Rs cr)"] = {
        "futures val + options (strike*vol + premium)": S(fut, "val_cr") + S(opt, "strike_x_vol_cr") + S(opt, "val_cr"),
        "futures val + options strike*vol": S(fut, "val_cr") + S(opt, "strike_x_vol_cr"),
        "futures val + options underlying*vol": S(fut, "val_cr") + S(opt, "undl_x_vol_cr"),
        "options only (strike*vol + premium)": S(opt, "strike_x_vol_cr") + S(opt, "val_cr"),
        "options only underlying*vol": S(opt, "undl_x_vol_cr"),
    }
    cands["NSE contracts traded"] = {
        "all F&O vol/lot": S(fut + opt, "contracts"),
        "options vol/lot": S(opt, "contracts"),
        "all F&O no. of trades": S(fut + opt, "txns"),
    }

    print("\n=============== NSE: FILE vs YOUR DUMP (19-Oct-2026) ===============")
    for name, expected in DUMP.items():
        print(f"\n{name}:  dump = {expected:,.2f}")
        best = None
        for how, val in cands.get(name, {}).items():
            diff = (val / expected - 1) * 100 if expected else 0
            print(f"   {how:48s} {val:>20,.2f}   diff {diff:+.3f}%")
            if best is None or abs(diff) < abs(best[1]):
                best = (how, diff)
        if best:
            verdict = "MATCH" if abs(best[1]) < 0.05 else ("CLOSE" if abs(best[1]) < 2 else "NO MATCH")
            print(f"   -> best: {best[0]}  ({verdict})")

    # ---------------- BSE: what are those files? ----------------
    print("\n=============== BSE: what the 'files' actually contain ===============")
    b = requests.Session()
    for url in [f"https://www.bseindia.com/download/BhavCopy/Equity/BhavCopy_BSE_CM_0_0_0_{d}_F_0000.CSV"
                for d in (DAY, "20261020")] + \
               [f"https://www.bseindia.com/download/Bhavcopy/Derivative/BhavCopy_BSE_FO_0_0_0_{d}_F_0000.CSV"
                for d in (DAY, "20261020")]:
        try:
            r = b.get(url, headers={"User-Agent": UA, "Referer": "https://www.bseindia.com/"}, timeout=30)
            print(f"\n{url}\n  HTTP {r.status_code}, type {r.headers.get('Content-Type')}, {len(r.content):,} bytes")
            print("  First lines:")
            for ln in r.text.strip().splitlines()[:6]:
                print("   |", ln[:200])
        except Exception as e:  # noqa: BLE001
            print(f"\n{url}\n  {type(e).__name__}: {e}")


if __name__ == "__main__":
    main()
