
import win32com.client
import re
import logging

from pathlib import Path
from datetime import datetime
from openpyxl import Workbook, load_workbook


# 1. Configuration

BASE_DIR = Path(r"C:\Outlook_Automation")
OUTPUT_DIR = BASE_DIR / "Output"
LOG_DIR = BASE_DIR / "Logs"

EXCEL_FILE = OUTPUT_DIR / "Employee_Data.xlsx"
LOG_FILE = LOG_DIR / "automation.log"

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
LOG_DIR.mkdir(parents=True, exist_ok=True)

SUBJECT_FILTER = "Employee Details"

HEADERS = [
    "Employee ID",
    "Employee Name",
    "Department",
    "Location",
    "Joining Date",
    "Email Subject",
    "Sender",
    "Received Date",
    "Outlook Entry ID"
]


# 2. Logging configuration

logging.basicConfig(
    filename=str(LOG_FILE),
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    force=True
)


# 3. Connect to Outlook

def connect_outlook():

    outlook = win32com.client.Dispatch(
        "Outlook.Application"
    )

    namespace = outlook.GetNamespace("MAPI")

    inbox = namespace.GetDefaultFolder(6)

    return inbox


# 4. Fetch matching emails

def fetch_emails(inbox):

    emails = inbox.Items

    emails.Sort("[ReceivedTime]", True)

    filtered_emails = []

    for mail in emails:

        if mail.Class != 43:
            continue

        subject = mail.Subject or ""

        if SUBJECT_FILTER.lower() in subject.lower():
            filtered_emails.append(mail)

    return filtered_emails


# 5. Extract individual values

def extract_value(body, field):

    pattern = rf"^{re.escape(field)}\s*:\s*(.*?)\s*$"

    match = re.search(
        pattern,
        body,
        re.IGNORECASE | re.MULTILINE
    )

    return match.group(1).strip() if match else None


# 6. Extract employee details

def extract_employee_details(mail):

    body = mail.Body

    data = {
        "Employee ID": extract_value(body, "Employee ID"),
        "Employee Name": extract_value(body, "Employee Name"),
        "Department": extract_value(body, "Department"),
        "Location": extract_value(body, "Location"),
        "Joining Date": extract_value(body, "Joining Date")
    }

    if data["Joining Date"]:
        data["Joining Date"] = datetime.strptime(
            data["Joining Date"], "%d-%m-%Y"
        ).date()

    return data


# 7. Validate extracted data

def validate_data(data):

    missing_fields = [
        field for field, value in data.items()
        if value is None or value == ""
    ]

    if missing_fields:
        raise ValueError(
            "Missing fields: " + ", ".join(missing_fields)
        )


# 8. Create or load Excel workbook

def get_workbook():

    if EXCEL_FILE.exists():

        wb = load_workbook(EXCEL_FILE)

        if "Employee_Data" in wb.sheetnames:
            ws = wb["Employee_Data"]
        else:
            ws = wb.create_sheet("Employee_Data")
            ws.append(HEADERS)

    else:

        wb = Workbook()

        ws = wb.active
        ws.title = "Employee_Data"

        ws.append(HEADERS)
        ws.freeze_panes = "A2"

    return wb, ws


# 9. Identify previously processed emails

def get_processed_ids(ws):

    entry_id_column = HEADERS.index("Outlook Entry ID") + 1

    return {
        ws.cell(row=row, column=entry_id_column).value
        for row in range(2, ws.max_row + 1)
        if ws.cell(row=row, column=entry_id_column).value
    }


# 10. Save extracted data into Excel

def save_to_excel(mail, data, ws):

    received_date = mail.ReceivedTime

    if received_date.tzinfo is not None:
        received_date = received_date.replace(tzinfo=None)

    row = [
        data["Employee ID"],
        data["Employee Name"],
        data["Department"],
        data["Location"],
        data["Joining Date"],
        mail.Subject,
        mail.SenderName,
        received_date,
        mail.EntryID
    ]

    ws.append(row)


# 11. Main automation

def run_automation():

    success_count = 0
    duplicate_count = 0
    failed_count = 0

    try:

        inbox = connect_outlook()

        filtered_emails = fetch_emails(inbox)

        wb, ws = get_workbook()

        processed_ids = get_processed_ids(ws)

        print("Matching emails:", len(filtered_emails))

        for mail in filtered_emails:

            try:

                entry_id = mail.EntryID

                if entry_id in processed_ids:

                    duplicate_count += 1
                    continue

                data = extract_employee_details(mail)

                validate_data(data)

                save_to_excel(mail, data, ws)

                processed_ids.add(entry_id)

                success_count += 1

                logging.info(
                    f"Processed successfully: {mail.Subject}"
                )

            except Exception as error:

                failed_count += 1

                logging.error(
                    f"Failed: {mail.Subject} | {error}"
                )

        wb.save(EXCEL_FILE)

        print("\nAutomation completed!")
        print("----------------------")
        print("Successfully processed:", success_count)
        print("Duplicates skipped:", duplicate_count)
        print("Failed emails:", failed_count)
        print("Excel file:", EXCEL_FILE)

        logging.info("Automation completed")

    except Exception as error:

        logging.exception(
            f"Automation failed: {error}"
        )

        print("Automation failed:", error)


# 12. Execute automation

run_automation()
