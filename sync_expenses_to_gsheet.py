import datetime
import json
import os
import re
import gspread
import openpyxl
from google.oauth2.service_account import Credentials

EXCEL_FILE = os.environ.get("EXCEL_FILE", "最新.xlsm")
SHEET_NAME = os.environ.get("EXPENSE_SHEET_NAME", "費用詳細記錄")
GSHEET_ID = os.environ["GSHEET_ID"].strip()
GSHEET_SA_JSON = os.environ["GSHEET_SA_JSON"].strip()

# 1-based column indices: G=7, I=9, K=11, N=14, P=16, U=21
SECTIONS = [
    {"title": "專屬自己", "start_col": 7, "end_col": 9},
    {"title": "人民幣", "start_col": 11, "end_col": 14},
    {"title": "外幣", "start_col": 16, "end_col": 21},
]

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.file",
]


def load_service_account_info(raw_json: str) -> dict:
    try:
        return json.loads(raw_json)
    except json.JSONDecodeError:
        # 兼容部分貼入 Secret 時將換行轉成 \n 或多餘空白嘅情況
        cleaned = re.sub(r"[\r\n]+", " ", raw_json).strip()
        return json.loads(cleaned)


def normalize_cell(value):
    if value is None:
        return ""
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def extract_section_rows(ws, start_col: int, end_col: int) -> list[list]:
    rows = []
    for row in ws.iter_rows(min_col=start_col, max_col=end_col, values_only=True):
        normalized = [normalize_cell(v) for v in row]
        if any(cell != "" for cell in normalized):
            rows.append(normalized)

    # 去除尾端完全空白嘅欄，保持每列長度一致
    if not rows:
        return []

    max_len = max(len(r) for r in rows)
    padded = [r + [""] * (max_len - len(r)) for r in rows]

    non_empty_cols = [
        idx for idx in range(max_len) if any(r[idx] != "" for r in padded)
    ]
    if not non_empty_cols:
        return []

    trimmed = [[r[idx] for idx in non_empty_cols] for r in padded]

    # 若最後幾列全係總計或空白以外嘅正常記錄，原封不動保留
    while trimmed and all(cell == "" for cell in trimmed[-1]):
        trimmed.pop()

    return trimmed


def get_or_create_worksheet(spreadsheet, title: str, rows_needed: int, cols_needed: int):
    safe_rows = max(rows_needed + 10, 50)
    safe_cols = max(cols_needed + 2, 10)
    try:
        ws = spreadsheet.worksheet(title)
        if ws.row_count < safe_rows:
            ws.add_rows(safe_rows - ws.row_count)
        if ws.col_count < safe_cols:
            ws.add_cols(safe_cols - ws.col_count)
        return ws
    except gspread.WorksheetNotFound:
        return spreadsheet.add_worksheet(title=title, rows=safe_rows, cols=safe_cols)


def main():
    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"找不到 Excel 檔案：{EXCEL_FILE}")

    sa_info = load_service_account_info(GSHEET_SA_JSON)
    creds = Credentials.from_service_account_info(sa_info, scopes=SCOPES)
    gc = gspread.authorize(creds)
    spreadsheet = gc.open_by_key(GSHEET_ID)

    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(
            f"工作簿中找不到分頁「{SHEET_NAME}」，現有分頁：{wb.sheetnames}"
        )
    ws = wb[SHEET_NAME]

    for sec in SECTIONS:
        sec_title = sec["title"]
        data = extract_section_rows(ws, sec["start_col"], sec["end_col"])
        target_ws = get_or_create_worksheet(
            spreadsheet,
            sec_title,
            rows_needed=len(data),
            cols_needed=max((len(r) for r in data), default=1),
        )
        target_ws.clear()
        if data:
            target_ws.update(values=data, range_name="A1", value_input_option="USER_ENTERED")
        print(f"已同步「{sec_title}」：{len(data)} 列")


if __name__ == "__main__":
    main()
