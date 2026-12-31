import csv
import json
import os
import time
from pathlib import Path
from openpyxl import Workbook
from playwright.sync_api import sync_playwright

urls = list(dict.fromkeys(json.loads(Path("lumi_urls.json").read_text(encoding="utf-8"))))
start = int(os.getenv("START", "0"))
limit = int(os.getenv("LIMIT", str(len(urls))))
batch_urls = urls[start : start + limit]

records = []
with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    page = browser.new_page(
        user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )

    for offset, url in enumerate(batch_urls):
        idx = start + offset + 1
        slug = url.rstrip("/").split("/")[-1]
        is_variant = slug.endswith("-variant")
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=30000)
            page.wait_for_timeout(1500)

            name = page.locator("h1").first.inner_text().strip() if page.locator("h1").count() else slug
            selectors = "main section, main article, main table tr, [class*='skill'], [class*='trait'], [class*='passive']"
            blocks = [
                " ".join(el.inner_text().split())
                for el in page.locator(selectors).all()
                if el.inner_text().strip()
            ]
            dedup_blocks = list(dict.fromkeys(blocks))

            records.append({
                "index": idx,
                "slug": slug,
                "name": name,
                "is_variant": is_variant,
                "url": url,
                "blocks_count": len(dedup_blocks),
                "raw_text": " | ".join(dedup_blocks),
                "error": "",
            })
            print(f"[{idx}/{len(urls)}] OK: {name}")
        except Exception as e:
            records.append({
                "index": idx,
                "slug": slug,
                "name": slug,
                "is_variant": is_variant,
                "url": url,
                "blocks_count": 0,
                "raw_text": "",
                "error": str(e),
            })
            print(f"[{idx}/{len(urls)}] ERR: {slug} -> {e}")

        time.sleep(0.8)

    browser.close()

out_json = Path(f"lumi_dex_{start}_{start + len(batch_urls)}.json")
out_csv = Path(f"lumi_dex_{start}_{start + len(batch_urls)}.csv")
out_xlsx = Path(f"lumi_dex_{start}_{start + len(batch_urls)}.xlsx")

out_json.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")

headers = ["index", "slug", "name", "is_variant", "url", "blocks_count", "raw_text", "error"]
with out_csv.open("w", newline="", encoding="utf-8-sig") as f:
    writer = csv.DictWriter(f, fieldnames=headers)
    writer.writeheader()
    writer.writerows(records)

wb = Workbook()
ws = wb.active
ws.title = "LumiDex"
ws.append(headers)
for r in records:
    ws.append([r[h] for h in headers])
wb.save(out_xlsx)

print("Selesai:", out_xlsx.name)
