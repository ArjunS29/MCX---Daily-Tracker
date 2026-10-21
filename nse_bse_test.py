"""
One-time test: can GitHub's servers reach NSE and BSE data sources?

Checks the main places daily exchange data is published and prints, for each one,
REACHABLE or BLOCKED. Nothing is saved or changed.
"""
import asyncio
import datetime as dt
import io
import zipfile

import requests
from playwright.async_api import async_playwright

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36")


def last_weekdays(n=3):
    d, out = dt.date.today() - dt.timedelta(days=1), []
    while len(out) < n:
        if d.weekday() < 5:
            out.append(d)
        d -= dt.timedelta(days=1)
    return out


def check_file(session, name, urls, referer):
    """Try each URL (one per recent day) until one returns a real file."""
    last = ""
    for url in urls:
        try:
            r = session.get(url, headers={"User-Agent": UA, "Referer": referer}, timeout=30)
            size = len(r.content)
            if r.status_code == 200 and size > 500:
                rows = ""
                try:
                    data = r.content
                    if data[:2] == b"PK":
                        z = zipfile.ZipFile(io.BytesIO(data))
                        data = z.read(z.namelist()[0])
                    rows = f", {data.count(b'\n'):,} rows"
                except Exception:  # noqa: BLE001
                    pass
                return ("REACHABLE", f"HTTP 200, {size:,} bytes{rows}  <- {url}")
            last = f"HTTP {r.status_code}, {size:,} bytes  <- {url}"
        except Exception as e:  # noqa: BLE001
            last = f"{type(e).__name__}: {str(e)[:120]}  <- {url}"
    return ("BLOCKED / NOT FOUND", last)


def check_api(session, name, warmup, url, referer):
    try:
        session.get(warmup, headers={"User-Agent": UA}, timeout=30)
        r = session.get(url, headers={"User-Agent": UA, "Referer": referer,
                                      "Accept": "application/json, text/plain, */*"}, timeout=30)
        ok = r.status_code == 200 and r.text.strip()[:1] in "[{"
        return ("REACHABLE" if ok else "BLOCKED",
                f"HTTP {r.status_code}, starts: {r.text.strip()[:120]!r}")
    except Exception as e:  # noqa: BLE001
        return ("BLOCKED", f"{type(e).__name__}: {str(e)[:150]}")


async def check_pages():
    results = []
    async with async_playwright() as p:
        browser = await p.chromium.launch()
        for name, url in [("NSE website (browser)", "https://www.nseindia.com/"),
                          ("BSE website (browser)", "https://www.bseindia.com/")]:
            page = await browser.new_page()
            try:
                resp = await page.goto(url, wait_until="domcontentloaded", timeout=45000)
                await page.wait_for_timeout(3000)
                title = await page.title()
                status = resp.status if resp else None
                ok = status == 200 and "denied" not in title.lower()
                results.append((name, "REACHABLE" if ok else "BLOCKED", f"HTTP {status}, title {title!r}"))
            except Exception as e:  # noqa: BLE001
                results.append((name, "BLOCKED", f"{type(e).__name__}: {str(e)[:150]}"))
            await page.close()
        await browser.close()
    return results


def main():
    days = last_weekdays()
    ymd = [d.strftime("%Y%m%d") for d in days]
    results = asyncio.run(check_pages())

    nse = requests.Session()
    results.append(("NSE data service (API)", *check_api(
        nse, "nse", "https://www.nseindia.com/", "https://www.nseindia.com/api/marketStatus",
        "https://www.nseindia.com/")))
    results.append(("NSE cash daily report file", *check_file(
        nse, "nse cm", [f"https://nsearchives.nseindia.com/content/cm/BhavCopy_NSE_CM_0_0_0_{d}_F_0000.csv.zip"
                        for d in ymd], "https://www.nseindia.com/")))
    results.append(("NSE F&O daily report file", *check_file(
        nse, "nse fo", [f"https://nsearchives.nseindia.com/content/fo/BhavCopy_NSE_FO_0_0_0_{d}_F_0000.csv.zip"
                        for d in ymd], "https://www.nseindia.com/")))

    bse = requests.Session()
    results.append(("BSE data service (API)", *check_api(
        bse, "bse", "https://www.bseindia.com/",
        "https://api.bseindia.com/BseIndiaAPI/api/GetSensexData/w", "https://www.bseindia.com/")))
    results.append(("BSE cash daily report file", *check_file(
        bse, "bse cm", [f"https://www.bseindia.com/download/BhavCopy/Equity/BhavCopy_BSE_CM_0_0_0_{d}_F_0000.CSV"
                        for d in ymd], "https://www.bseindia.com/")))
    results.append(("BSE derivatives daily report file", *check_file(
        bse, "bse fo", [f"https://www.bseindia.com/download/Bhavcopy/Derivative/BhavCopy_BSE_FO_0_0_0_{d}_F_0000.CSV"
                        for d in ymd], "https://www.bseindia.com/")))

    print("\n==================== RESULTS ====================")
    for name, status, detail in results:
        print(f"{name:36s} {status}")
        print(f"{'':36s} {detail}")
    print("=================================================")
    ok_nse = sum(1 for n, s, _ in results if n.startswith("NSE") and s == "REACHABLE")
    ok_bse = sum(1 for n, s, _ in results if n.startswith("BSE") and s == "REACHABLE")
    print(f"NSE: {ok_nse}/4 reachable    BSE: {ok_bse}/4 reachable")


if __name__ == "__main__":
    main()
