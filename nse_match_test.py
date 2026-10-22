"""
Test 3: do NSE's and BSE's official daily files give exactly the numbers in the
'NSE & BSE daily dump' sheet?  Uses 19-Oct-2026 (dump row 696). Changes nothing.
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
    "NSE": {"cash turnover (Rs cr)": 96325.64, "cash no. of trades": 37472377,
            "F&O notional (Rs cr)": 63644779.11, "index option premium (Rs cr)": 88644.39,
            "stock option premium (Rs cr)": 6372.02, "contracts traded": 430513108},
    "BSE": {"cash turnover (Rs cr)": 7474.78, "cash no. of trades": 3059619,
            "F&O notional (Rs cr)": 4853230.27, "option premium (Rs cr)": 13066.54,
            "contracts traded": 32609976},
}
URLS = {
    "NSE": (f"https://nsearchives.nseindia.com/content/cm/BhavCopy_NSE_CM_0_0_0_{DAY}_F_0000.csv.zip",
            f"https://nsearchives.nseindia.com/content/fo/BhavCopy_NSE_FO_0_0_0_{DAY}_F_0000.csv.zip",
            "https://www.nseindia.com/"),
    "BSE": (f"https://www.bseindia.com/download/BhavCopy/Equity/BhavCopy_BSE_CM_0_0_0_{DAY}_F_0000.CSV",
            f"https://www.bseindia.com/download/Bhavcopy/Derivative/BhavCopy_BSE_FO_0_0_0_{DAY}_F_0000.CSV",
            "https://www.bseindia.com/"),
}


def get_csv(session, url, referer):
    r = session.get(url, headers={"User-Agent": UA, "Referer": referer}, timeout=60)
    r.raise_for_status()
    data = r.content
    if data[:2] == b"PK":
        z = zipfile.ZipFile(io.BytesIO(data))
        data = z.read(z.namelist()[0])
    lines = data.decode("utf-8", errors="replace").strip().splitlines()
    head = [h.strip() for h in lines[0].split(",")]
    return [dict(zip(head, [c.strip() for c in ln.split(",")])) for ln in lines[1:]]


def f(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return 0.0


def candidates(cm, fo):
    c = defaultdict(dict)
    c["cash turnover (Rs cr)"]["sum of turnover, all rows"] = sum(f(r["TtlTrfVal"]) for r in cm) / 1e7
    c["cash no. of trades"]["sum of trades, all rows"] = sum(f(r["TtlNbOfTxsExctd"]) for r in cm)
    t = defaultdict(lambda: defaultdict(float))
    for r in fo:
        k = r["FinInstrmTp"]
        vol, val, lot, k_ = f(r["TtlTradgVol"]), f(r["TtlTrfVal"]), f(r["NewBrdLotQty"]) or 1, f(r["StrkPric"])
        t[k]["val"] += val
        t[k]["vol"] += vol
        t[k]["vol/lot"] += vol / lot
        # premium if volume is in contracts (NSE) vs in shares/units (BSE)
        t[k]["prem_contracts"] += val - k_ * vol * lot
        t[k]["prem_units"] += val - k_ * vol
        t[k]["prem_close_contracts"] += f(r["ClsPric"]) * vol * lot
        t[k]["prem_close_units"] += f(r["ClsPric"]) * vol
    types = sorted(t)
    print("   instrument types in F&O file:", {k: int(t[k]["vol"]) for k in types})
    opt = [k for k in types if k.endswith("O")]
    S = lambda keys, a: sum(t[k][a] for k in keys)  # noqa: E731
    c["F&O notional (Rs cr)"]["sum of turnover, all F&O"] = S(types, "val") / 1e7
    c["F&O notional (Rs cr)"]["sum of turnover, options only"] = S(opt, "val") / 1e7
    c["contracts traded"]["sum of volume, all F&O"] = S(types, "vol")
    c["contracts traded"]["sum of volume / lot size, all F&O"] = S(types, "vol/lot")
    for label, keys in [("index option premium (Rs cr)", ["IDO"]), ("stock option premium (Rs cr)", ["STO"]),
                        ("option premium (Rs cr)", opt)]:
        c[label]["turnover - strike x volume x lot"] = S(keys, "prem_contracts") / 1e7
        c[label]["turnover - strike x volume"] = S(keys, "prem_units") / 1e7
        c[label]["close price x volume x lot"] = S(keys, "prem_close_contracts") / 1e7
        c[label]["close price x volume"] = S(keys, "prem_close_units") / 1e7
    return c


def main():
    summary = []
    for ex in ("NSE", "BSE"):
        s = requests.Session()
        cm_url, fo_url, ref = URLS[ex]
        print(f"\n==================== {ex} (19-Oct-2026) ====================")
        cm, fo = get_csv(s, cm_url, ref), get_csv(s, fo_url, ref)
        print(f"   cash file rows: {len(cm)}, F&O file rows: {len(fo)}")
        cands = candidates(cm, fo)
        for name, expected in DUMP[ex].items():
            print(f"\n {ex} {name}:  dump = {expected:,.2f}")
            best = None
            for how, val in cands[name].items():
                diff = (val / expected - 1) * 100
                print(f"     {how:40s} {val:>20,.2f}   diff {diff:+.4f}%")
                if best is None or abs(diff) < abs(best[1]):
                    best = (how, diff)
            verdict = "MATCH" if abs(best[1]) < 0.01 else ("CLOSE" if abs(best[1]) < 1 else "NO MATCH")
            print(f"     -> best: {best[0]}  [{verdict}]")
            summary.append((f"{ex} {name}", verdict, best[0], best[1]))

    print("\n======================== SUMMARY ========================")
    for name, verdict, how, diff in summary:
        print(f" {name:38s} {verdict:9s} ({diff:+.4f}%)  {how}")
    print("=========================================================")


if __name__ == "__main__":
    main()
