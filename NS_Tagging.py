import os
import re
import PySimpleGUI as sg
import pandas as pd
from tkinter import Tk, filedialog
from datetime import datetime, timedelta
import openpyxl
import pdfplumber
from langdetect import detect
from langdetect.lang_detect_exception import LangDetectException
import traceback
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import win32com.client
import os
import pandas as pd
import shutil
from datetime import datetime
import zipfile
import win32com.client as win32


os.environ["SE_DRIVER_MIRROR_URL"] = "https://msedgedriver.microsoft.com"

currentfile_location = os.getcwd()
filepath_requestor = currentfile_location + "\\NSTaggingFiles\\RequestorDetails.xlsx" 
num = 0
# def log(msg):
#     window.write_event_value('-OUTPUT-', msg + '\n')

def refresh_task_elements(driver):

    WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.ID, "listTabPanel"))
    )
    
    status_cells = driver.find_elements(By.CSS_SELECTOR, "div.odsp-spartan-cell.heightLimit_fb6db39e.field-Status-htmlGrid_1")
    task_name_cells = driver.find_elements(By.CSS_SELECTOR, "div.odsp-spartan-cell.field-LinkTitle-htmlGrid_1 > span") # div.odsp-spartan-cell.userField_4e37bf66.field-Requestor-htmlGrid_1 > div
    requestor_name = driver.find_elements(By.CSS_SELECTOR, "div.odsp-spartan-cell.field-Requestor-htmlGrid_1 > div")
    return status_cells, task_name_cells, requestor_name

def safe_filename(name, max_length=100):
    name = re.sub(r'[<>:"/\\|?*]', '_', name)
    return name[:max_length]


def detect_court_and_criteria_from_excel(court_str):
    up = str(court_str).strip().upper()
    if "COURT OF QUEEN'S BENCH" in up or "COURT OF KING'S BENCH" in up:
        return True, "COURT OF QUEEN’S BENCH", 16
    elif "PROVINCIAL COURT" in up:
        return True, "PROVINCIAL COURT", 28
    elif "SMALL CLAIMS COURT" in up:
        return True, "SMALL CLAIMS COURT", 28
    elif "COURT OF JUSTICE" in up:
        return True, "COURT OF JUSTICE", 16
    elif "SUPREME COURT" in up:
        return True, "SUPREME COURT", 16
    elif "FEDERAL COURT" in up:
        return True, "FEDERAL COURT", 18
    elif "TAX COURT" in up:
        return True, "TAX COURT", 18
    return False, "", 0

def export_to_pdf_via_word(input_path, output_path):
    try:
        import win32com.client
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        # Workaround: move to short temp path
        temp_dir = r"C:\temp"
        os.makedirs(temp_dir, exist_ok=True)
        temp_input = os.path.join(temp_dir, "temp_input.docx")
        temp_output = os.path.join(temp_dir, "temp_output.pdf")

        shutil.copy2(input_path, temp_input)

        doc = word.Documents.Open(temp_input, ReadOnly=True, ConfirmConversions=False)
        doc.SaveAs(temp_output, FileFormat=17)
        doc.Close(False)
        word.Quit()

        shutil.move(temp_output, output_path)
        os.remove(temp_input)  # clean up

        return True

    except Exception as e:
        print(f"❌ Word PDF export failed for {input_path}: {e}")
        try:
            word.Quit()
        except:
            pass
        return False


def convert_doc_to_pdf(doc_path):
    try:
        doc_path = os.path.abspath(os.path.normpath(doc_path))
        if not os.path.isfile(doc_path):
            print(f"❌ File not found: {doc_path}")
            return None
        if doc_path.lower().endswith(".doc") and not doc_path.lower().endswith(".docx"):
            try:
                import win32com.client
                word = win32com.client.DispatchEx("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0
                doc = word.Documents.Open(doc_path)
                docx_path_new = os.path.splitext(doc_path)[0] + ".docx"
                doc.SaveAs(docx_path_new, FileFormat=16)
                doc.Close(False)
                word.Quit()
                doc_path = docx_path_new
            except Exception as e:
                print(f"❌ Cannot convert .doc to .docx: {e}")
                return None
        pdf_path = os.path.splitext(doc_path)[0] + ".pdf"
        if os.path.isfile(pdf_path):
            return pdf_path
        success = export_to_pdf_via_word(doc_path, pdf_path)
        return pdf_path if success else None
    except Exception as e:
        print(f"❌ Error in convert_doc_to_pdf: {e}")
        return None

def get_last_para_num_from_pdf(pdf_path, x_thresh=150):
    # Patterns for paragraph numbering
    bracket = re.compile(r"^\[\s*(\d{1,4})\s*\]")
    dotted = re.compile(r"^(\d{1,4})\.\s")

    def extract_lines_bottom_up(page):
        try:
            lines = page.extract_text().split('\n')
            return list(reversed(lines))  # bottom-up
        except Exception:
            return []

    def find_max_para_num_in_lines(lines):
        for line in lines:
            stripped = line.lstrip()
            indent = len(line) - len(stripped)
            if indent > 3:
                continue  # Ignore indented lines

            for pattern in [bracket, dotted]:
                match = pattern.match(stripped)
                if match:
                    n = int(match.group(1))
                    if not (1900 <= n <= 2099):  # Ignore year-like numbers
                        return n
        return 0

    try:
        with pdfplumber.open(pdf_path) as pdf:
            total_pages = len(pdf.pages)
            if total_pages == 0:
                return 0

            max_para_num = 0

            # Scan from last page up to first page without skipping appendix pages
            for i in range(total_pages - 1, -1, -1):
                page = pdf.pages[i]
                lines = extract_lines_bottom_up(page)
                para_num = find_max_para_num_in_lines(lines)

                if para_num > max_para_num:
                    max_para_num = para_num

                # Optional early exit if you want to stop on first found para number (comment out if you want full scan)
                if max_para_num > 0:
                    break

            return max_para_num



    except Exception as e:
        print(f"❌ Error reading {pdf_path}: {e}")
        return 0


def is_french_pdf(pdf_path, num_pages=2):
    try:
        with pdfplumber.open(pdf_path) as pdf:
            pages = pdf.pages[:num_pages]
            full_text = " ".join(page.extract_text() or "" for page in pages)
            
            if not full_text.strip():
                return "NO"
            
            try:
                # Analyze multiple chunks to see language mix
                chunks = [chunk.strip() for chunk in full_text.split('.') if chunk.strip()]
                detected_languages = []

                for chunk in chunks:
                    try:
                        lang = detect(chunk)
                        detected_languages.append(lang)
                    except LangDetectException:
                        continue  # Skip undetectable chunks
                
                if not detected_languages:
                    return "NO"
                
                french_count = detected_languages.count("fr")
                total_count = len(detected_languages)

                if french_count == total_count:
                    return "YES"
                elif french_count > 0:
                    return "For Checking"
                else:
                    return "NO"

            except LangDetectException:
                return "NO"

    except Exception as e:
        print(f"❌ Error detecting language in {pdf_path}: {e}")
        return "No"
    
def is_cost_in_pdf(pdf_path, num_pages=2):
    try:
        with pdfplumber.open(pdf_path) as pdf:
            pages = pdf.pages[:num_pages]
            for page in pages:
                text = page.extract_text() or ""
                if "cost" in text.lower():
                    return "YES"
        return "NO"
    except Exception as e:
        print(f"❌ Error checking 'cost' in {pdf_path}: {e}")
        return "NO"

def process_excel(file_path, num):
    df = pd.read_excel(file_path)
    df = df.iloc[:, [1, 6, 8, 4]].copy()
    df.columns = ['Original_File_Name', 'Decision_date', 'CaseName', 'Court']
    df['Decision_date'] = pd.to_datetime(df['Decision_date'], errors='coerce')
    cutoff = datetime.now() - timedelta(days=182)
    df['Date Above 6 months'] = df['Decision_date'].apply(lambda d: 'YES' if pd.notnull(d) and d < cutoff else 'NO')

    folder = os.path.dirname(file_path)
    rows = []
    skipped_files = []

    print("📄 Starting document processing...")
    # with tqdm(total=len(df), desc="Processing", bar_format="{l_bar}{bar} | {elapsed}") as pbar:
    for fname in df['Original_File_Name']:
        filepath = os.path.join(folder, fname)
        base_data = {
            "Original_File_Name": fname,
            "Decision_date": df.loc[df['Original_File_Name'] == fname, 'Decision_date'].values[0],
            "CaseName": df.loc[df['Original_File_Name'] == fname, 'CaseName'].values[0],
            "Court": df.loc[df['Original_File_Name'] == fname, 'Court'].values[0],
            "Date Above 6 months": df.loc[df['Original_File_Name'] == fname, 'Date Above 6 months'].values[0]
        }

        if not os.path.isfile(filepath):
            skipped_files.append(filepath)
            rows.append({**base_data, "No. of Paras": "For Checking", "Paras Below Criteria": "NO", "Is_French": "No", "is_Cost": "NO"})
            #pbar.update(1)
            continue

        ext = os.path.splitext(filepath)[1].lower()
        pdf_path = None
        if ext in [".doc", ".docx", ".rtf"]:
            pdf_path = convert_doc_to_pdf(filepath)
        elif ext == ".pdf":
            pdf_path = filepath
        else:
            print(f"⚠️ Unsupported file type: {filepath}")
            skipped_files.append(filepath)
            rows.append({**base_data, "No. of Paras": num, "Paras Below Criteria": "NO", "Is_French": "NO", "is_Cost": "NO"})
            #pbar.update(1)
            continue

        if not pdf_path or not os.path.isfile(pdf_path):
            skipped_files.append(filepath)
            rows.append({**base_data, "No. of Paras": num, "Paras Below Criteria": "NO", "Is_French": "NO", "is_Cost": "NO"})
            #pbar.update(1)
            continue

        num = get_last_para_num_from_pdf(pdf_path)
        court_found, court_name, crit = detect_court_and_criteria_from_excel(base_data["Court"])
        above = "For Checking" if num == 0 else "YES" if num < crit else "NO"
        is_french = is_french_pdf(pdf_path)
        is_cost = is_cost_in_pdf(pdf_path)

        rows.append({
            **base_data,
            "Court": court_name if court_found else base_data["Court"],
            "No. of Paras": num,
            "Paras Below Criteria": above,
            "Is_French": is_french,
            "is_Cost": is_cost,
        })

        if ext in [".doc", ".docx"] and pdf_path and os.path.exists(pdf_path):
            try:
                os.remove(pdf_path)
            except Exception as e:
                print(f"❌ Failed to delete temp PDF {pdf_path}: {e}")
        # pbar.update(1)

    df_result = pd.DataFrame(rows)

    # Final Tag
    df_result["Final Tag"] = df_result.apply(
            lambda row: "NS" if (
                row["Date Above 6 months"] == "YES" or
                row['Court'].lower() == "small claims court" or
                row["Paras Below Criteria"] == "YES" or
                row["Is_French"] == "YES" or
                row["is_Cost"] == "YES"
            ) else "",
            axis=1
        )
    df_result['Decision_date'] = df_result['Decision_date'].dt.date

    base_filename = os.path.splitext(os.path.basename(file_path))[0]
    log_filename = f"processed_log_{base_filename}.xlsx"
    log_path = os.path.join(folder, log_filename)
    df_result.to_excel(log_path, index=False)
    print(f"✅ Log saved to: {log_path}")

    # Log skipped files
    if skipped_files:
        with open("skipped_files.txt", "w", encoding="utf-8") as f:
            for path in skipped_files:
                f.write(path + "\n")
        print(f"⚠️ Skipped {len(skipped_files)} missing/unsupported files. Logged to skipped_files.txt")

    return df_result

def choose_main_folder():
    root = Tk()
    root.withdraw()
    return filedialog.askdirectory(title="Select Main Folder")

def truncate_text(text, max_len=30):
    text = str(text)
    return text if len(text) <= max_len else text[:max_len-3] + "..."

def scan_attachment(num):
    main_folder = choose_main_folder()
    if not main_folder:
        print("❌ No folder selected")
        return

    excel_files_found = 0
    print("-" * 100)
    for root_dir, dirs, files in os.walk(main_folder):
        for file in files:
            if file.lower().endswith((".xlsx", ".xls")) and not file.startswith("~$"):
                excel_path = os.path.join(root_dir, file)
                print(f"\n📂 Processing Excel: {excel_path}")
                try:
                    result = process_excel(excel_path, num)
                    result_short = result.rename(columns={
                        "Original_File_Name": "File",
                        "Decision_date": "Date",
                        "CaseName": "Case",
                        "Court": "Court",
                        "Date Above 6 months": "Above 6 Months",
                        "No. of Paras": "No. of Paras",
                        "Paras Below Criteria": "Paras Below Crit",
                        "Is_French": "Is_French",
                        "is_Cost": "Is_Cost",
                        "Final Tag": "Final_Tag"
                    })

                    result_short['Case'] = result_short['Case'].apply(truncate_text)
                    result_short['Court'] = result_short['Court'].apply(truncate_text)

                    print("=" * 170)  # Upper border line (adjust length as needed)
                    print(result_short.to_string(index=False))
                    print("=" * 170)  # Lower border line


                    wb = openpyxl.load_workbook(excel_path)
                    ws = wb.active

                    # Write Final Tag and Is_French
                    for i in range(len(result)):
                        tag = result.at[i, 'Final Tag']
                        row_num = i + 2  
                        if tag: 
                            ws[f'J{row_num}'] = tag

                    wb.save(excel_path)
                    print(f"✅ Updated Excel file: {excel_path}")
                    excel_files_found += 1

                except Exception as e:
                    print(f"❌ Failed to process {excel_path}: {e}")
                    traceback.print_exc()

    if excel_files_found == 0:
        print("⚠️ No Excel files found in selected folder.")
    else:
        print(f"✅ Processed {excel_files_found} Excel file(s).")

    try:
        zip_filename = os.path.basename(main_folder.rstrip(os.sep)) + ".zip"
        zip_path = os.path.join(main_folder, zip_filename)

        # Remove existing zip if exists
        if os.path.exists(zip_path):
            os.remove(zip_path)

        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for root, dirs, files in os.walk(main_folder):
                for file in files:
                    if file == zip_filename:
                        continue  # skip existing zip file
                    file_path = os.path.join(root, file)
                    # store the relative path inside the zip
                    arcname = os.path.relpath(file_path, start=main_folder)
                    zipf.write(file_path, arcname)

        print(f"✅ Created zip archive: {zip_path}")

    except Exception as e:
        print(f"❌ Failed to create zip archive: {e}")
        traceback.print_exc()

    
    print("-" * 100)

def send_email(to_email, cc_emails, subject, html_body, attachment_paths):
    outlook = win32.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)

    mail.To = to_email
    mail.CC = cc_emails
    mail.Subject = subject
    mail.HTMLBody = html_body

    if attachment_paths:
        for attachment in attachment_paths:
            if os.path.exists(attachment):
                mail.Attachments.Add(attachment)

    mail.Display()
    print(f"Email queued for: {to_email} | CC: REQUESTORS")

def send_email_process():
    # Load requestor contact details
    legal_id = 'LEGAL ID'
    username = os.environ.get('USERNAME')
    requestor_details = pd.read_excel(filepath_requestor, engine='openpyxl', sheet_name='REQUESTOR', usecols='A,B,C')
    requestor_details[legal_id] = requestor_details[legal_id].str.lower()
    matched_row = requestor_details[requestor_details[legal_id] == username.lower()]

    if not matched_row.empty:
        requestor_name = matched_row['REQUESTOR'].values[0]
        req_email = matched_row['EMAIL'].values[0]
        print("-" * 100)
        print(f"Requestor: {requestor_name}, Email: {req_email}")
    else:
        print("No matching legal ID found for the username.")

    # Choose the main folder (containing subfolders per task)
    main_folder = choose_main_folder()
    if not main_folder:
        print("❌ No folder selected.")
        return

    print("-" * 100)

    # Walk through subfolders inside the main folder
    for task_name in os.listdir(main_folder):
        task_folder = os.path.join(main_folder, task_name)

        if not os.path.isdir(task_folder):
            continue  # Skip files, only process folders

        print(f"📂 Processing task: {task_name}")

        # Collect all .xlsx and .zip files (excluding temp files)
        all_attachments = [
            os.path.join(task_folder, f)
            for f in os.listdir(task_folder)
            if (
                (f.lower().endswith('.xlsx') and not f.startswith('~$')) or
                f.lower().endswith('.zip')
            )
        ]

        if not all_attachments:
            print(f"⚠️ No Excel or ZIP files found in: {task_folder}")
            continue

        # For NS check: only Excel files NOT containing 'processed_log' in filename
        excel_files_for_ns_check = [
            f for f in all_attachments
            if f.lower().endswith('.xlsx') and 'processed_log' not in os.path.basename(f).lower()
        ]

        contains_ns = False
        for excel_file in excel_files_for_ns_check:
            try:
                df = pd.read_excel(excel_file, usecols='J', engine='openpyxl')
                if df.iloc[:, 0].astype(str).str.contains('NS').any():
                    contains_ns = True
                    break
            except Exception as e:
                print(f"⚠️ Error reading {excel_file}: {e}")
                traceback.print_exc()
        cc_emails_list = requestor_details['EMAIL'].dropna().tolist()
        cc_emails = "; ".join(cc_emails_list)

        subject = f"{task_name}"

        if contains_ns:
            html_body = f"""
                <html>
                <body style="text-align: left; font-family: Calibri, sans-serif; font-size: 11pt;">
                    <p>Hi All,</p>
                    <p>Please find attached processed shipment tracker<br>
                    <strong>{task_name}</strong>.</p>
                    <p>Regards,<br>{requestor_name}</p>
                </body>
                </html>"""
        else:
            html_body = f"""
                <html>
                <body style="text-align: left; font-family: Calibri, sans-serif; font-size: 11pt;">
                    <p>Hi All,</p>
                    <p>No tag/s to be applied on the case/s.</p><br>
                    <p>Regards,<br>{requestor_name}</p>
                </body>
                </html>"""

        # Send email
        send_email(
            to_email=req_email,
            cc_emails=cc_emails,
            subject=subject,
            html_body=html_body,
            attachment_paths=all_attachments
        )

    print("-" * 100)

# ---------------------------------------------------MAIN---------------------------------------------------------------------------

win32com.client.gencache.is_readonly = True

frame_layout = [
    [sg.Button("Read/Process Attachment", size=(31, 2)), sg.Button("Send Email", size=(31, 2))]
]


# Wrap in a frame to create a border outline
layout = [
    [sg.Frame("📄 NS Tagging Assistant", frame_layout, border_width=2, title_color="white", font=("Helvetica", 12), element_justification="center")]
]
window = sg.Window("NS Tagging Tool", layout, element_justification="c")

start_time = None
running = False

# Event loop
while True:
    event, values = window.read()

    if event in (sg.WINDOW_CLOSED, "Exit"):
        break

    elif event == "Read/Process Attachment" and not running:
        scan_attachment(num)

    elif event == "Send Email":
        # if new_data:
        new_data = send_email_process()

window.close()
