import os
import imaplib
import email
import re
from email.utils import parsedate_to_datetime
import openpyxl

# ==================== CONFIGURATION ====================
EXCEL_FILE = r"C:\Users\alsalenga.ASYADESIGN\Desktop\JULY 28 TO 31 ONLY.xlsx"   # Path to your Excel file
SHEET_NAME = "JULY 28 TO 31"          # Excel sheet tab name
GMAIL_USER = "asya@asyadesign.com.ph"    # Your Gmail address
GMAIL_PASS = "gsrf pnhj ydkv ocxh"       # Your 16-character Gmail App Password

BACKUP_ROOT = r"\\192.168.2.203\it\Email in Backup\2026 FILES (January-December)\OUT"

# Folder mapping if Excel name differs from actual server folder name
PROJECT_MAP = {
    "GOLD PH 1": "GOLD",
    "GOLD PH 2": "GOLD",
    "GOLD RESO": "GOLD",
    "JOY PH 1": "JOY",
    "JOY PH 2": "JOY",
    "BLOOM PH 1": "BLOOM",
    "BLOOM PH 2A": "BLOOM",
    "CALM PH 1A": "CALM",
    "PARK PH 1": "PARK"
}
# =======================================================

def connect_gmail():
    """Helper function to connect or reconnect to Gmail."""
    mail = imaplib.IMAP4_SSL("imap.gmail.com")
    mail.login(GMAIL_USER, GMAIL_PASS)
    mail.select('"[Gmail]/Sent Mail"')
    return mail

def get_email_body_and_subject(msg):
    """Extracts both subject and plain text/HTML body from an email message."""
    subject = str(msg.get('Subject', ''))
    body = ""

    if msg.is_multipart():
        for part in msg.walk():
            content_type = part.get_content_type()
            content_disposition = str(part.get("Content-Disposition"))
            if content_type in ["text/plain", "text/html"] and "attachment" not in content_disposition:
                try:
                    payload = part.get_payload(decode=True)
                    if payload:
                        body += payload.decode('utf-8', errors='ignore') + " "
                except Exception:
                    pass
    else:
        try:
            payload = msg.get_payload(decode=True)
            if payload:
                body = payload.decode('utf-8', errors='ignore')
        except Exception:
            pass

    return subject, body

def run_submittal_automation():
    print("Loading Excel spreadsheet (preserving formatting)...", flush=True)
    wb = openpyxl.load_workbook(EXCEL_FILE)
    
    if SHEET_NAME not in wb.sheetnames:
        print(f"❌ Sheet name '{SHEET_NAME}' not found in Excel file!", flush=True)
        return
        
    ws = wb[SHEET_NAME]

    col_code_idx, col_project_idx, col_target_idx = None, None, None

    for col in range(1, ws.max_column + 1):
        header_val = str(ws.cell(row=1, column=col).value or "").strip()
        if header_val == "SUBMITTAL CODE":
            col_code_idx = col
        elif header_val == "PROJECT NAME":
            col_project_idx = col
        elif header_val == "EMAILED OUT TO CM/SMDC":
            col_target_idx = col

    if not col_target_idx:
        col_target_idx = 14

    if not col_code_idx or not col_project_idx:
        print("❌ Could not locate 'SUBMITTAL CODE' or 'PROJECT NAME' in Row 1.", flush=True)
        return

    print("Connecting to Gmail...", flush=True)
    try:
        mail = connect_gmail()
        print("✓ Successfully connected to Gmail!\n", flush=True)
    except Exception as e:
        print(f"❌ Gmail Connection Failed: {e}", flush=True)
        return

    total_rows = ws.max_row
    print(f"--- STARTING AUTOMATION ({total_rows - 1} data rows) ---\n", flush=True)

    for row_num in range(2, total_rows + 1):
        code_cell = ws.cell(row=row_num, column=col_code_idx).value
        project_cell = ws.cell(row=row_num, column=col_project_idx).value
        target_cell = ws.cell(row=row_num, column=col_target_idx).value

        code = str(code_cell).strip() if code_cell is not None else ""
        project_raw = str(project_cell).strip() if project_cell is not None else ""
        existing_path = str(target_cell).strip() if target_cell is not None else ""

        if not code or code.lower() == 'none' or code.lower() == 'nan':
            continue

        if existing_path and existing_path.lower() != 'none' and existing_path.lower() != 'nan':
            print(f"[{row_num}/{total_rows}] ⏩ SKIP: '{code}' already has a filepath.", flush=True)
            continue

        print(f"[{row_num}/{total_rows}] 🔍 Searching Gmail for '{code}'...", end=" ", flush=True)

        target_project = PROJECT_MAP.get(project_raw, project_raw)

        # Clean search query: strip characters that break IMAP search
        clean_code = re.sub(r'[\"\']', '', code)
        raw_query = f'from:me {clean_code}'

        status, data = None, None
        try:
            status, data = mail.uid('search', None, f'X-GM-RAW "{raw_query}"')
        except Exception:
            try:
                mail = connect_gmail()
                status, data = mail.uid('search', None, f'X-GM-RAW "{raw_query}"')
            except Exception as e:
                print(f"❌ Search Error for '{code}': {e}", flush=True)
                continue

        if status == "OK" and data and data[0]:
            email_ids = data[0].split()
            
            exact_email_id = None
            sent_date_str = None

            # Verify matches from newest to oldest
            for eid in reversed(email_ids):
                try:
                    res, msg_data = mail.uid('fetch', eid, '(RFC822)')
                except Exception:
                    mail = connect_gmail()
                    res, msg_data = mail.uid('fetch', eid, '(RFC822)')

                for response_part in msg_data:
                    if isinstance(response_part, tuple):
                        msg = email.message_from_bytes(response_part[1])
                        subject, body = get_email_body_and_subject(msg)
                        
                        # CHECK BOTH SUBJECT AND BODY FOR EXACT CODE MATCH
                        full_email_text = f"{subject} {body}".lower()
                        if code.lower() in full_email_text:
                            exact_email_id = eid
                            sent_date_str = msg.get('Date')
                            break
                if exact_email_id:
                    break

            if exact_email_id and sent_date_str:
                dt = parsedate_to_datetime(sent_date_str)
                month_folder = dt.strftime("%m %b").upper()  # e.g. "07 JUL"
                day_folder   = dt.strftime("%m%d%y")         # e.g. "073126"

                expected_path = os.path.join(
                    BACKUP_ROOT, month_folder, day_folder, "SMDC", target_project
                )

                if os.path.exists(expected_path):
                    ws.cell(row=row_num, column=col_target_idx).value = expected_path
                    print(f"✅ FOUND & VERIFIED ({dt.strftime('%b %d')}): {expected_path}", flush=True)
                else:
                    found = False
                    for root, dirs, files in os.walk(BACKUP_ROOT):
                        if root.endswith(os.path.join("SMDC", target_project)) and day_folder in root:
                            ws.cell(row=row_num, column=col_target_idx).value = root
                            print(f"✅ FOUND (Scanned Path): {root}", flush=True)
                            found = True
                            break
                    if not found:
                        print(f"⚠️ Exact email verified ({dt.strftime('%b %d')}), but folder NOT on server: {expected_path}", flush=True)
            else:
                print(f"❌ Discarded partial match (code not found in subject/body).", flush=True)
        else:
            print("❌ NOT FOUND in Gmail.", flush=True)

    print("\nSaving updates to Excel file...", flush=True)
    wb.save(EXCEL_FILE)
    try:
        mail.logout()
    except Exception:
        pass
    print(f"🎉 COMPLETE! Updated original file while keeping all styling: {EXCEL_FILE}", flush=True)

if __name__ == "__main__":
    run_submittal_automation()