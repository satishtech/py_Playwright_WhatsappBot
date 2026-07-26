from playwright.sync_api import sync_playwright
from openpyxl import load_workbook, Workbook
import os
import json

print("=" * 60)
print("WhatsApp Message Sender + Smart Data Extractor")
print("Milestone 3 - Read Excel & Search Contact")
print("=" * 60)

PROFILE_FOLDER = "whatsapp_profile"
EXCEL_FILE = "contacts.xlsx"

# ---------------------------------------------
# Verify Excel File
# ---------------------------------------------

if not os.path.exists(EXCEL_FILE):
    print("contacts.xlsx not found.")
    exit()

print("\nReading contacts from Excel...")

workbook = load_workbook(EXCEL_FILE)

# Read the first worksheet
sheet = workbook.active

contacts = []

for row in sheet.iter_rows(min_row=2, values_only=True):

    name, phone, message = row

    contact = {
        "Name": name,
        "Phone": str(phone),
        "Message": message
    }

    contacts.append(contact)

print(f"{len(contacts)} contact(s) loaded successfully.")


report = []


# ---------------------------------------------
# Launch Playwright
# ---------------------------------------------

with sync_playwright() as p:

    print("\nLaunching Chromium Browser...")

    context = p.chromium.launch_persistent_context(
        user_data_dir=PROFILE_FOLDER,
        headless=False
    )

    page = context.new_page()

    page.goto("https://web.whatsapp.com")

    print("Waiting for WhatsApp...")

    page.wait_for_selector("div[role='grid']", timeout=50000)

    print("WhatsApp Ready.")

    # Give WhatsApp a little time to finish rendering
    page.wait_for_timeout(3000)

    # -----------------------------------------
    # Process First Contact
    # -----------------------------------------

    # contact = contacts[0]

    for contact in contacts:

        print("\nProcessing Contact...")
        print("Name :", contact["Name"])
        print("Phone:", contact["Phone"])

        # -----------------------------------------
        # Search Contact
        # -----------------------------------------

        print("\nSearching Contact...")

        print("Name :", contact["Name"])
        print("Phone:", contact["Phone"])

        print("\nLocating Search Box...")

        search_box = page.get_by_role(
            "textbox",
            name="Search or start a new chat"
        )

        search_box.click()

        # Clear existing search text
        search_box.fill("")

        print("Typing Phone Number...")

        search_box.type(contact["Phone"], delay=120)

        page.wait_for_timeout(3000)

        print("Opening Contact...")

        page.keyboard.press("Enter")

        page.wait_for_timeout(2000)

        print("Contact Opened Successfully.")

        #page.pause()

        page.wait_for_timeout(8000)

        # context.close()

        print("\nMilestone 3 Completed Successfully.")

        # -----------------------------------------
        # Prepare Personalized Message
        # -----------------------------------------

        message = contact["Message"].replace("{name}", contact["Name"])

        print("\nPreparing Personalized Message...")

        print(message)

        # -----------------------------------------
        # Locate Message Box
        # -----------------------------------------

        status = "Failed"

        print("\nLocating Message Box...")

        message_box = page.get_by_test_id("conversation-compose-box-input")

        message_box.click()

        print("Typing Message...")

        message_box.type(message, delay=80)

        page.wait_for_timeout(1000)

        print("Sending Message...")

        page.keyboard.press("Enter")

        page.wait_for_timeout(3000)

        print("Message Sent Successfully.")

        status = "Sent"

        # -----------------------------------------
        # Create Screenshot Folder
        # -----------------------------------------

        if not os.path.exists("screenshots"):
            os.makedirs("screenshots", exist_ok=True)

        screenshot_file = f"screenshots/{contact['Name']}.png"

        print("\nCapturing Screenshot...")

        page.screenshot(
            path=screenshot_file,
            full_page=True
        )

        print("Screenshot Saved Successfully.")

        print(screenshot_file)

        
        # =========================================
        # Extract Last 3 Messages
        # =========================================

        print("\nExtracting Last 3 Messages...")

        messages = page.locator("div[data-testid='msg-container']")

        total = messages.count()

        print("Total Messages :", total)

        last_messages = []

        start = max(0, total - 3)

        for i in range(start, total):

            msg = messages.nth(i)

            try:

                text = msg.inner_text()

                print("-" * 60)
                print(text)

                last_messages.append(text)

            except Exception as e:

                print("Unable to read message :", e)

        print("-" * 60)


        report.append(
            {
                "Name": contact["Name"],
                "Phone": contact["Phone"],
                "Status": status,
                "Screenshot": screenshot_file,
                "Messages": last_messages
            }
        )

    context.close()


    # =========================================
    # Json Report
    # =========================================
    

    if not os.path.exists("reports"):
        os.makedirs("reports", exist_ok=True)

    json_file = "reports/whatsapp_report.json"

    with open(json_file, "w", encoding="utf-8") as file:

        json.dump(
            report,
            file,
            indent=4,
            ensure_ascii=False
        )

    print("\nJSON Report Created Successfully.")



    # =========================================
    # Create Excel Report
    # =========================================

    excel = Workbook()

    summary_sheet = excel.active
    summary_sheet.title = "Summary"

    summary_sheet.append(
        [
            "Name",
            "Phone",
            "Status",
            "Screenshot"
        ]
    )

    messages_sheet = excel.create_sheet("Messages")

    messages_sheet.append(
        [
            "Contact",
            "Message"
        ]
    )

    for item in report:

        summary_sheet.append(
            [
                item["Name"],
                item["Phone"],
                item["Status"],
                item["Screenshot"]
            ]
        )

        for msg in item["Messages"]:

            messages_sheet.append(
                [
                    item["Name"],
                    msg
                ]
            )

    excel.save("reports/whatsapp_report.xlsx")

    print("Excel Report Created Successfully.")

    print("\n" + "=" * 60)
    print("Automation Completed Successfully")
    print("=" * 60)

    print(f"Total Contacts Processed : {len(report)}")
    print(f"Messages Sent            : {len(report)}")

    print("\nGenerated Files")
    print("------------------------------")
    print(f"JSON Report  : {json_file}")
    print("Excel Report : reports/whatsapp_report.xlsx")
    print("Screenshots  : screenshots/")