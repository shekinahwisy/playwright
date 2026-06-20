from playwright.sync_api import sync_playwright
from openpyxl import load_workbook, Workbook
from datetime import datetime
import json
import random
import time
import os

CONTACT_FILE = "contacts.xlsx"
SESSION_FOLDER = "whatsapp_session"
SCREENSHOT_FOLDER = "screenshots"

os.makedirs(SCREENSHOT_FOLDER, exist_ok=True)


def random_delay():
    time.sleep(random.randint(2, 5))


def read_contacts():
    workbook = load_workbook(CONTACT_FILE)
    sheet = workbook.active

    contacts = []

    for row in sheet.iter_rows(min_row=2, values_only=True):
        name, phone, message = row

        if name is None or phone is None:
            continue

        name = str(name).strip()
        phone = str(phone).replace("+", "").replace(" ", "").strip()

        if message is None:
            message = "Hi {name}, this is a test message"

        message = str(message).replace("{name}", name)

        contacts.append({
            "name": name,
            "phone": phone,
            "message": message
        })

    return contacts


def save_reports(results):
    today = datetime.now().strftime("%Y-%m-%d")

    json_file = f"whatsapp_report_{today}.json"
    excel_file = f"whatsapp_report_{today}.xlsx"

    with open(json_file, "w", encoding="utf-8") as file:
        json.dump(results, file, indent=4, ensure_ascii=False)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "WhatsApp Report"

    sheet.append([
        "Name",
        "Phone",
        "Message",
        "Status",
        "Screenshot",
        "Last 3 Messages"
    ])

    for result in results:
        sheet.append([
            result["name"],
            result["phone"],
            result["message"],
            result["status"],
            result["screenshot"],
            " | ".join(result["last_messages"])
        ])

    workbook.save(excel_file)

    print("Reports saved:")
    print(json_file)
    print(excel_file)


def main():
    contacts = read_contacts()
    results = []

    print("Contacts loaded:")
    for contact in contacts:
        print(contact["name"], contact["phone"])

    with sync_playwright() as p:
        browser = p.chromium.launch_persistent_context(
            user_data_dir=SESSION_FOLDER,
            headless=False
        )

        page = browser.new_page()
        page.goto("https://web.whatsapp.com")

        print("WhatsApp Web opened.")
        print("If QR code appears, scan it once.")
        input("After WhatsApp chats are visible, press ENTER here...")

        for contact in contacts:
            name = contact["name"]
            phone = contact["phone"]
            message = contact["message"]

            result = {
                "name": name,
                "phone": phone,
                "message": message,
                "status": "Failed",
                "screenshot": "",
                "last_messages": []
            }

            try:
                print(f"Opening chat for {name}...")

                url = f"https://web.whatsapp.com/send?phone={phone}&text={message}"
                page.goto(url)

                page.wait_for_timeout(8000)
                random_delay()

                # Send message
                page.keyboard.press("Enter")
                page.wait_for_timeout(5000)

                screenshot_path = f"{SCREENSHOT_FOLDER}/{name}_{datetime.now().strftime('%H%M%S')}.png"
                page.screenshot(path=screenshot_path)

                # Extract last messages
                messages = page.locator("div.message-in, div.message-out").all_text_contents()

                if len(messages) >= 3:
                    last_3 = messages[-3:]
                else:
                    last_3 = messages

                result["status"] = "Sent"
                result["screenshot"] = screenshot_path
                result["last_messages"] = last_3

                print(f"Message sent to {name}")

            except Exception as error:
                result["status"] = f"Error: {error}"
                print(f"Error for {name}: {error}")

            results.append(result)
            random_delay()

        save_reports(results)

        input("Bot finished. Press ENTER to close browser...")
        browser.close()


if __name__ == "__main__":
    main()