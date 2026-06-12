import json, re, asyncio, os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from playwright.async_api import async_playwright

JSON_FILE   = "property_urls.json"
OUTPUT_FILE = "dekhojamin_properties.xlsx"
PROGRESS_FILE = "progress.json"

if os.path.exists(OUTPUT_FILE):
    os.remove(OUTPUT_FILE)

DELAY_SEC = 1.0
MAX_URLS  = None


async def safe_text(page, selector):
    try:
        el = page.locator(selector).first
        await el.wait_for(timeout=3000)
        return (await el.inner_text()).strip()
    except Exception:
        return ""


async def scrape():
    with open(JSON_FILE, encoding="utf-8") as f:
        urls = json.load(f)
    if MAX_URLS:
        urls = urls[:MAX_URLS]

    total = len(urls)
    print(f"🔗 {total} URLs loaded. Starting...\n")
    records = []
    
    start_idx = 0
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE, "r", encoding="utf-8-sig") as f:
            progress = json.load(f)
            start_idx = progress.get("last_completed", 0)

    if os.path.exists("live_backup.xlsx") and start_idx > 0:
        try:
            df_prev = pd.read_excel("live_backup.xlsx")
            records = df_prev.to_dict("records")
            print(f"📂 Resuming from record {start_idx + 1} ({len(records)} already done)")
        except Exception as e:
            print(f"⚠️ Could not load previous backup: {e}")
            start_idx = 0
            records = []

    print(f"🔗 {total} URLs loaded. Starting from {start_idx + 1}...\n")




















    async with async_playwright() as pw:
        browser = await pw.chromium.launch(headless=True)
        context = await browser.new_context(user_agent=(
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
        ))
        page = await context.new_page()

        for idx, url in enumerate(urls, 1):

            if idx <= start_idx:
                continue



            phone = ""
            whatsapp = ""
            title = price = location = prop_id = size = agent = prop_type = ""

            try:
                await page.goto(url, timeout=30000, wait_until="domcontentloaded")
                await page.wait_for_timeout(2000)

                # Title
                title = await safe_text(page, "h1")

                # Price
                try:
                    price = (await page.locator("text=/₹/").first.inner_text()).strip()
                except Exception:
                    pass

                # Location
                try:
                    location = (await page.locator("text=/India/").first.inner_text()).strip()
                except Exception:
                    pass

                # Property ID
                try:
                    pid_text = await page.locator("text=/Property ID:/").first.inner_text()
                    prop_id = pid_text.replace("Property ID:", "").strip()
                except Exception:
                    pass

                # Size
                try:
                    size_text = await page.locator(
                        "text=/Sq yard|Sqft|Bigha|Vigha|Guntha/"
                    ).first.inner_text()
                    size = size_text.strip()
                except Exception:
                    pass

                # Agent Name
                # Agent/Owner Name
                    
                # Agent/Owner Name
                agent = ""
                try:
                    agent = await page.locator("h6.agent-name").first.inner_text()
                    agent = agent.strip()
                except Exception:
                    pass














                
                verified = "Yes"
                listing_type = "FEATURED"

                # Property Type
                try:
                    rows = await page.locator("table tr").all()
                    for row in rows:
                        t = await row.inner_text()
                        if "Property Type" in t:
                            prop_type = t.split(":")[-1].strip()
                except Exception:
                    pass

                
                # Phone
                try:
                    call_btn = page.locator("button.btn-call").first
                    onclick = await call_btn.get_attribute("onclick")
                    if onclick:
                        match = re.search(r"phone:\s*'(\d+)'", onclick)
                        if match:
                            phone = match.group(1)
                except Exception:
                    pass

                # WhatsApp
                try:
                    wa_btn = page.locator("button.btn-whatsapp").first
                    wa_onclick = await wa_btn.get_attribute("onclick")
                    if wa_onclick:
                        match = re.search(r"phone:\s*'(\d+)'", wa_onclick)
                        if match:
                            whatsapp = match.group(1)
                except Exception:
                    pass

                records.append({
                    "Sr No": idx, "Title": title, "Price": price,
                    "Location": location, "Size": size,
                    "Property Type": prop_type, "Listing Type": listing_type,
                    "Property ID": prop_id, "Verified": verified,
                    "Agent/Owner": agent, "Phone": phone, "WhatsApp": whatsapp,
                    "URL": url
                })

                if idx % 50 == 0:
                    pd.DataFrame(records).to_excel(f"backup_{idx}.xlsx", index=False)
                    print(f"💾 Auto-saved backup at {idx} records")

                print(f"[{idx}/{total}] ✅ {title[:50]:<50} | 📞 {phone or '—'} | 💬 {whatsapp or '—'}")

            except Exception as e:
                print(f"[{idx}/{total}] ❌ Error: {e}")
                print("=" * 70)
                records.append({
                    "Sr No": idx, "Title": "ERROR", "Price": "", "Location": "",
                    "Size": "", "Property Type": "", "Listing Type": "",
                    "Property ID": "", "Verified": "", "Agent/Owner": "",
                    "Phone": "", "WhatsApp": "", "URL": url
                })

            pd.DataFrame(records).to_excel("live_backup.xlsx", index=False)
            await asyncio.sleep(DELAY_SEC)

        await browser.close()

    # Save to Excel
    df = pd.DataFrame(records)
    wb = Workbook()
    ws = wb.active
    ws.title = "Properties"

    hfill = PatternFill("solid", fgColor="1F4E79")
    hfont = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    bd = Border(left=Side(style="thin"), right=Side(style="thin"),
                 top=Side(style="thin"), bottom=Side(style="thin"))

    for ci, h in enumerate(df.columns, 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font, c.fill = hfont, hfill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bd

    ws.row_dimensions[1].height = 30
    alt = PatternFill("solid", fgColor="EBF3FB")
    dfont = Font(name="Arial", size=10)

    for ri, row in enumerate(df.itertuples(index=False), 2):
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.font, c.border = dfont, bd
            c.alignment = Alignment(vertical="center")
            if ri % 2 == 0:
                c.fill = alt

    widths = [6, 40, 14, 30, 16, 16, 14, 20, 10, 22, 16, 16, 60]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(OUTPUT_FILE)
    print(f"\n🎉 Done! {len(df)} properties saved to '{OUTPUT_FILE}'")
    print(f"📁 File saved at: {os.path.abspath(OUTPUT_FILE)}")


if __name__ == "__main__":
    asyncio.run(scrape())
