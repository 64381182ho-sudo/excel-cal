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
SHEET_NAME = os.environ.get("EXPENSE_SHEET_NAME", "費用詳細記錄")
GSHEET_ID = os.environ["GSHEET_ID"]
GSHEET_SA_JSON = os.environ["GSHEET_SA_JSON"].strip()

# 1-based column indices: G=7, I=9, K=11, N=14, P=16, U=21
SECTIONS = [
    ("專屬自己", 7, 9),
    ("人民幣", 11, 14),
    ("外幣", 16, 21),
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
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(f"找不到工作表: {SHEET_NAME}，現有工作表: {wb.sheetnames}")

    ws_excel = wb[SHEET_NAME]

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_info = json.loads(GSHEET_SA_JSON)
    creds = Credentials.from_service_account_info(creds_info, scopes=scopes)
    client = gspread.authorize(creds)
    spreadsheet = client.open_by_key(GSHEET_ID)

    for title, start_col, end_col in SECTIONS:
        rows = extract_section_rows(ws_excel, start_col, end_col)
        cols_count = end_col - start_col + 1
        ws_gsheet = get_or_create_worksheet(spreadsheet, title, len(rows), cols_count)
        ws_gsheet.clear()
        if rows:
            ws_gsheet.update(range_name="A1", values=rows)
        print(f"已同步 [{title}]: {len(rows)} 列")


if __name__ == "__main__":
    main()
