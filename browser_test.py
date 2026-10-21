"""
One-time test: can a normal Chrome browser running on GitHub open the MCX
Historical Data page and get data from it?

It does three things and prints a clear verdict:
  1. Opens https://www.mcxindia.com/market-data/historical-data
  2. Asks for one day of data the same way the page's "Detail Report" button does
  3. Saves a screenshot of what the browser saw (mcx_page.png)
Nothing is written to the workbook.
"""
import asyncio
import datetime as dt
import json

from playwright.async_api import async_playwright

PAGE = "https://www.mcxindia.com/market-data/historical-data"
API = "https://www.mcxindia.com/backpage.aspx/GetHistoricalDataDetails"


def last_weekday() -> dt.date:
    d = dt.date.today() - dt.timedelta(days=1)
    while d.weekday() >= 5:
        d -= dt.timedelta(days=1)
    return d


async def main() -> None:
    day = last_weekday().strftime("%Y%m%d")
    async with async_playwright() as p:
        browser = await p.chromium.launch()
        page = await browser.new_page()

        print(f"1) Opening {PAGE}")
        page_ok = False
        try:
            resp = await page.goto(PAGE, wait_until="domcontentloaded", timeout=60000)
            status = resp.status if resp else "no response"
            await page.wait_for_timeout(5000)
            title = await page.title()
            print(f"   HTTP status: {status}   Page title: {title!r}")
            page_ok = resp is not None and resp.status == 200 and "denied" not in title.lower()
        except Exception as e:  # noqa: BLE001
            print(f"   Could not open the page: {e}")
        await page.screenshot(path="mcx_page.png", full_page=False)
        print("   Screenshot saved (download 'browser-test-screenshot' from this run).")

        data_ok = False
        if page_ok:
            print(f"2) Requesting data for {day} from inside the page (like the Detail Report button)")
            payload = {"GroupBy": "D", "Segment": "ALL", "CommodityHead": "ALL", "Commodity": "ALL",
                       "Startdate": day, "EndDate": day, "InstrumentName": "ALL"}
            result = await page.evaluate(
                """async ([url, body]) => {
                    const r = await fetch(url, {method: 'POST',
                        headers: {'Content-Type': 'application/json; charset=UTF-8',
                                  'X-Requested-With': 'XMLHttpRequest'},
                        body: JSON.stringify(body)});
                    return {status: r.status, text: (await r.text()).slice(0, 600)};
                }""", [API, payload])
            print(f"   HTTP status: {result['status']}")
            try:
                rows = json.loads(result["text"] + ("" if result["status"] != 200 else ""))["d"]
                rows = rows.get("Data", rows) if isinstance(rows, dict) else rows
                data_ok = bool(rows)
                print(f"   Rows received: {len(rows)}. First row: {json.dumps(rows[0])[:300]}")
            except Exception:  # noqa: BLE001
                print(f"   Response (first 600 characters): {result['text']}")
                data_ok = result["status"] == 200 and '"d"' in result["text"]

        await browser.close()

    print("\n================ VERDICT ================")
    if page_ok and data_ok:
        print("WORKS: MCX gave data to a browser on GitHub. A browser-based daily update is possible.")
    elif page_ok:
        print("PARTLY: the page opened, but MCX refused the data request from GitHub.")
    else:
        print("BLOCKED: MCX refused to open the page for GitHub's servers.")
    print("=========================================")


if __name__ == "__main__":
    asyncio.run(main())
