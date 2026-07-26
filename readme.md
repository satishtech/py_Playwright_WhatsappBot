# 📱 WhatsApp Message Sender + Smart Data Extractor

## 📌 Project Overview

This project is a browser automation application developed using **Python** and **Playwright**.

The bot automatically reads contacts from an Excel file, searches each contact in WhatsApp Web, sends personalized messages, captures screenshots, extracts recent chat messages, and generates JSON and Excel reports.

---

# 🚀 Features

- Login using persistent WhatsApp session
- Read contacts from Excel
- Search contacts using phone number
- Send personalized messages
- Capture full-page screenshots
- Extract last 3 chat messages
- Generate JSON report
- Generate Excel report
- Process multiple contacts automatically

---

# 🛠 Technologies Used

- Python
- Playwright
- OpenPyXL
- JSON
- WhatsApp Web

---

# 📂 Project Structure

```
Project Folder
│
├── contacts.xlsx
├── playwright_assignment.py
├── whatsapp_profile/
├── screenshots/
├── reports/
│   ├── whatsapp_report.json
│   └── whatsapp_report.xlsx
└── README.md
```

---

# 📄 Excel Input Format

| Name | Phone | Message |
|------|-------|----------|
| John | +91Number | Hello {name}, Welcome! |

**Message Template**

The placeholder

```
{name}
```

is automatically replaced with the contact's name.

Example

```
Hello {name}

↓

Hello John
```

---

# 📊 Generated Reports

### JSON Report

Contains

- Contact Name
- Phone Number
- Status
- Screenshot Path
- Last 3 Messages

---

### Excel Report

#### Summary Sheet

- Name
- Phone
- Status
- Screenshot

#### Messages Sheet

- Contact
- Last Extracted Messages

---

# ▶️ How to Run

Install dependencies

```bash
pip install playwright
pip install openpyxl
playwright install
```

Run the application

```bash
python playwright_assignment.py
```

---

# 📚 Concepts Used

### Python

- Variables
- Lists
- Dictionaries
- Loops
- String Manipulation
- File Handling
- JSON

### Playwright

- Browser Automation
- Persistent Context
- Role Locators
- Test ID Locators
- Keyboard Actions
- Waits
- Screenshots
- Text Extraction

### OpenPyXL

- Read Excel
- Create Workbook
- Create Sheets
- Save Workbook

---

# 👨‍💻 Developed By

Developed as part of the AI Automation Learning Journey using **Python + Playwright**.