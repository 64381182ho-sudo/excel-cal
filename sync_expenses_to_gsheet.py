import datetime
import io
import json
import os
import gspread
import msoffcrypto
import openpyxl
from google.oauth2.service_account import Credentials

EXCEL_FILE = os.environ.get("EXCEL_FILE", "最新.xlsm")
EXCEL_PASSWORD = os.environ.get("EXCEL_PASSWORD", "")
GSHEET_ID = os.environ["GSHEET_ID"]
GSHEET_SA_JSON = os.environ["GSHEET_SA_JSON"].strip()

# (Excel 工作表名稱, Google Sheet 分頁名稱, 起始欄 1-based, 結束欄 1-based)
# A=1, C=3, E=5, G=7, I=9, K=11, N=14, P=16, U=21
SYNC_TARGETS = [
    ("費用詳細記錄", "家人", 1, 5),
    ("費用詳細記錄", "專屬自己", 7, 9),
    ("費用詳細記錄", "人民幣", 11, 14),
    ("費用詳細記錄", "外幣", 16, 21),
    ("欠條", "欠條", 1, 5),
    ("日常消費", "食飯", 1, 3),
    ("日常消費", "野飲", 5, 7),
    ("日常消費", "零食", 9, 11),
]


def format_cell(value):
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, datetime.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def extract_section_rows(ws, start_col: int, end_col: int) -> list:
    rows = []
    for row in ws.iter_rows(
        min_row=1,
        max_row=ws.max_row,
        min_col=start_col,
        max_col=end_col,
        values_only=True,
    ):
        formatted = [format_cell(cell) for cell in row]
        if any(cell != "" for cell in formatted):
            rows.append(formatted)

    while rows and all(cell == "" for cell in rows[-1]):
        rows.pop()

    return rows


def get_or_create_worksheet(spreadsheet, title: str, rows_needed: int, cols_needed: int):
    safe_rows = max(rows_needed + 10, 50)
    safe_cols = max(cols_needed + 2, 10)
    try:
        ws = spreadsheet.worksheet(title)
        if ws.row_count < safe_rows:
            ws.add_rows(safe_rows - ws.row_count)
        if ws.col_count < safe_cols:
            ws.add_cols(safe_cols - ws.col_count)
    except gspread.WorksheetNotFound:
        ws = spreadsheet.add_worksheet(title=title, rows=safe_rows, cols=safe_cols)
    return ws


def load_workbook_with_password(file_path: str, password: str):
    if password:
        decrypted = io.BytesIO()
        with open(file_path, "rb") as f:
            office_file = msoffcrypto.OfficeFile(f)
            office_file.load_key(password=password)
            office_file.decrypt(decrypted)
        decrypted.seek(0)
        return openpyxl.load_workbook(decrypted, data_only=True)
    return openpyxl.load_workbook(file_path, data_only=True)


def main():
    wb = load_workbook_with_password(EXCEL_FILE, EXCEL_PASSWORD)

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_info = json.loads(GSHEET_SA_JSON)
    creds = Credentials.from_service_account_info(creds_info, scopes=scopes)
    client = gspread.authorize(creds)
    spreadsheet = client.open_by_key(GSHEET_ID)

    for excel_sheet, gsheet_title, start_col, end_col in SYNC_TARGETS:
        if excel_sheet not in wb.sheetnames:
            print(f"⚠ 找不到工作表: {excel_sheet}，跳過 [{gsheet_title}]")
            continue

        ws_excel = wb[excel_sheet]
        rows = extract_section_rows(ws_excel, start_col, end_col)
        cols_count = end_col - start_col + 1
        ws_gsheet = get_or_create_worksheet(spreadsheet, gsheet_title, len(rows), cols_count)
        ws_gsheet.clear()
        if rows:
            ws_gsheet.update(range_name="A1", values=rows)
        print(f"已同步 [{excel_sheet} -> {gsheet_title}]: {len(rows)} 列")


if __name__ == "__main__":
    main()
