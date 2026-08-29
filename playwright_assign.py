import asyncio
import random
import json
import os
from datetime import datetime
import openpyxl
from playwright.async_api import async_playwright

def load_contacts():
    filename = os.path.join(os.path.dirname(__file__), "contacts.xlsx")
    wb = openpyxl.load_workbook(filename)
    ws = wb.active
    contacts = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        name, phone, message = row
        contacts.append({
            "name": name,
            "phone": str(phone),
            "message": message or "Hello {name}, this is an automated message!"
        })
    print(f"Loaded {len(contacts)} contacts from {filename} successfully.")
    return contacts

def save_reports(results):
    date_str = datetime.now().strftime("%Y-%m-%d")
    json_file = f"whatsapp_report_{date_str}.json"
    excel_file = f"whatsapp_report_{date_str}.xlsx"

    with open(json_file, "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2, ensure_ascii=False)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Name", "Phone", "Status", "Last 3 Messages"])
    for r in results:
        ws.append([r["name"], r["phone"], r["status"], "\n".join(r["last_messages"])])
    wb.save(excel_file)

async def main():
    contacts = load_contacts()
    results = []

    async with async_playwright() as p:
        user_data_dir = os.path.join(os.path.dirname(__file__), "chrome_profile")
        browser = await p.chromium.launch_persistent_context(
            user_data_dir=user_data_dir,
            headless=False
        )
        page = await browser.new_page()

        await page.goto("https://web.whatsapp.com")
        print("Scan QR code manually on first run...")

        # Wait for search bar (stable selector)
        await page.wait_for_selector("input[aria-label='Search or start a new chat']", timeout=60000)

        for contact in contacts:
            try:
                # Search contact
                await page.fill("input[aria-label='Search or start a new chat']", contact["phone"])
                await page.keyboard.press("Enter")
                await page.wait_for_timeout(random.randint(2000, 5000))

                # Step 4: Wait for message box using data-testid
                msg_box = await page.wait_for_selector("div[data-testid='conversation-compose-box-input']", timeout=60000)

                # Send personalized message
                message = contact["message"].replace("{name}", contact["name"])
                await msg_box.type(message)
                await page.keyboard.press("Enter")
                await page.wait_for_timeout(random.randint(2000, 5000))

                # Screenshot
                screenshot_file = f"screenshot_{contact['phone']}.png"
                await page.screenshot(path=screenshot_file)

                # Extract last 3 messages
                messages = await page.query_selector_all("div.copyable-text")
                last_msgs = [await m.inner_text() for m in messages[-3:]]

                results.append({
                    "name": contact["name"],
                    "phone": contact["phone"],
                    "status": "Message sent",
                    "last_messages": last_msgs
                })

            except Exception as e:
                results.append({
                    "name": contact["name"],
                    "phone": contact["phone"],
                    "status": f"Error: {str(e)}",
                    "last_messages": []
                })

        await browser.close()

    save_reports(results)

if __name__ == "__main__":
    asyncio.run(main())
