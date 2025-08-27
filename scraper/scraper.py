import asyncio
from pathlib import Path
from typing import Dict, List, Tuple, Optional

import pandas as pd
from playwright.async_api import async_playwright, Page
from selectolax.parser import HTMLParser

BASE_URL = "https://www.idbourse.com"
MASI_URL = f"{BASE_URL}/masi"

async def new_page():
    pw = await async_playwright().start()
    browser = await pw.chromium.launch(headless=True)
    page = await browser.new_page()
    return pw, browser, page

async def get_page_html(url: str, wait_selector: Optional[str] = None, timeout_ms: int = 45000) -> str:
    pw, browser, page = await new_page()
    try:
        # Using domcontentloaded is often more reliable than networkidle on ad-heavy sites
        await page.goto(url, wait_until="domcontentloaded", timeout=timeout_ms)
        if wait_selector:
            await page.wait_for_selector(wait_selector, timeout=timeout_ms)
        await page.wait_for_timeout(1200)
        html = await page.content()
        return html
    finally:
        await browser.close()
        await pw.stop()

def table_to_df(table_node) -> pd.DataFrame:
    headers = [th.text(strip=True) for th in table_node.css("thead tr th")]
    rows: List[List[str]] = []
    for tr in table_node.css("tbody tr"):
        cells = [td.text(strip=True) for td in tr.css("td")]
        if any(cells):
            rows.append(cells)
    if not rows:
        return pd.DataFrame(columns=headers)
    width = max(len(headers), max(len(r) for r in rows))
    headers = (headers + [f"col_{i}" for i in range(len(headers), width)])[:width]
    rows = [r + [""] * (width - len(r)) for r in rows]
    return pd.DataFrame(rows, columns=headers)

def parse_masi(html: str) -> Tuple[pd.DataFrame, List[str]]:
    tree = HTMLParser(html)
    table = tree.css_first("table")
    if not table:
        raise RuntimeError("MASI table not found (structure likely changed).")
    df = table_to_df(table)
    tickers: List[str] = []
    for tr in table.css("tbody tr"):
        a = tr.css_first("a")
        href = a.attributes.get("href", "") if a else ""
        tick = href.split("/stocks/")[-1] if "/stocks/" in href else ""
        tickers.append(tick)
    if "Ticker" not in df.columns:
        df.insert(1, "Ticker", tickers[: len(df)])
    else:
        df["Ticker"] = df["Ticker"].where(df["Ticker"].astype(str).str.len() > 0, pd.Series(tickers[: len(df)]))
    df = df[df["Ticker"].astype(str).str.len() > 0].reset_index(drop=True)
    unique_tickers = [t for t in df["Ticker"].tolist() if t]
    return df, unique_tickers

async def goto_finances_tab(page: Page) -> None:
    candidates = [
        "text=Finances",
        "a:has-text('Finances')",
        "button:has-text('Finances')",
        "[role=tab]:has-text('Finances')",
    ]
    for sel in candidates:
        try:
            el = await page.wait_for_selector(sel, timeout=4000)
            await el.click()
            await page.wait_for_timeout(800)
            break
        except Exception:
            continue

async def scrape_finance_tables_for_ticker(ticker: str) -> Dict[str, pd.DataFrame]:
    url = f"{BASE_URL}/stocks/{ticker}"
    pw = await async_playwright().start()
    browser = await pw.chromium.launch(headless=True)
    page = await browser.new_page()
    try:
        # Retry navigation a couple of times in case of transient networkidle timeouts
        last_err = None
        for attempt in range(3):
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=45000)
                await page.wait_for_timeout(1200)
                await goto_finances_tab(page)
                await page.wait_for_timeout(1200)
                html = await page.content()
                break
            except Exception as e:
                last_err = e
                # small backoff before retrying
                await page.wait_for_timeout(1500)
        else:
            raise last_err
    finally:
        await browser.close()
        await pw.stop()
    tree = HTMLParser(html)
    tables = tree.css("table")
    result: Dict[str, pd.DataFrame] = {}
    for idx, tbl in enumerate(tables, start=1):
        name = None
        node = tbl.parent
        while node:
            heading = None
            for tag in ("h1", "h2", "h3", "h4", "h5"):
                hd = node.css_first(tag)
                if hd:
                    heading = hd.text(strip=True)
                    if heading:
                        break
            if heading:
                name = heading
                break
            node = node.parent
        sheet = (name or f"Table_{idx}").strip().replace("/", "-").replace(":", "-")[:30]
        df = table_to_df(tbl)
        if not df.empty:
            base = sheet
            k = 2
            while sheet in result:
                sheet = f"{base}_{k}"[:30]
                k += 1
            result[sheet] = df
    return result

async def main():
    out_dir = Path("output")
    out_dir.mkdir(exist_ok=True)
    masi_html = await get_page_html(MASI_URL, wait_selector="table")
    masi_df, tickers = parse_masi(masi_html)
    masi_path = out_dir / "masi.xlsx"
    with pd.ExcelWriter(masi_path, engine="openpyxl") as writer:
        masi_df.to_excel(writer, index=False, sheet_name="MASI")
    print(f"Saved: {masi_path.resolve()}  (tickers: {len(tickers)})")
    for ticker in tickers:
        try:
            tables = await scrape_finance_tables_for_ticker(ticker)
            if not tables:
                print(f"[{ticker}] No finance tables found.")
                continue
            xlsx = out_dir / f"{ticker}.xlsx"
            with pd.ExcelWriter(xlsx, engine="openpyxl") as writer:
                for sheet, df in tables.items():
                    df.to_excel(writer, index=False, sheet_name=sheet[:31])
            print(f"[{ticker}] Saved: {xlsx.name} ({len(tables)} sheets)")
        except Exception as e:
            print(f"[{ticker}] Error: {e}")

if __name__ == "__main__":
    asyncio.run(main())
