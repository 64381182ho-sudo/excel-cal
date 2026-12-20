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

# (Excel 工作表名稱, Google Sheet 分頁名稱, 欄號清單 1-based, 是否過濾某欄為空或0的列 [0-based 索引或 None])
# A=1, C=3, E=5, G=7, I=9, K=11, N=14, P=16, U=21
SYNC_TARGETS = [
    ("費用詳細記錄", "家人", list(range(1, 6)), None),
    ("費用詳細記錄", "專屬自己", list(range(7, 10)), None),
    ("費用詳細記錄", "人民幣", list(range(11, 15)), None),
    ("費用詳細記錄", "外幣", list(range(16, 22)), None),
    ("欠條", "欠條", list(range(1, 6)), None),
    ("日常消費", "食飯", list(range(1, 4)), None),
    ("日常消費", "野飲", list(range(5, 8)), None),
    ("日常消費", "零食", list(range(9, 12)), None),
    ("每日表格", "麵包", [1, 3], 1),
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


def extract_section_rows(ws, cols: list, skip_zero_col=None) -> list:
    min_c, max_c = min(cols), max(cols)
    offsets = [c - min_c for c in cols]
    rows = []

    for row_idx, row in enumerate(
        ws.iter_rows(
            min_row=1,
            max_row=ws.max_row,
            min_col=min_c,
            max_col=max_c,
            values_only=True,
        ),
        start=1,
    ):
        formatted = [format_cell(row[o]) for o in offsets]
        if not any(cell != "" for cell in formatted):
            continue

        # 過濾指定欄位為空或 0 的資料列（保留第 1 列標題）
        if skip_zero_col is not None and row_idx > 1:
            val = formatted[skip_zero_col]
            if val in ("", 0, "0", 0.0):
                continue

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

    for excel_sheet, gsheet_title, cols, skip_zero_col in SYNC_TARGETS:
        if excel_sheet not in wb.sheetnames:
            print(f"⚠ 找不到工作表: {excel_sheet}，跳過 [{gsheet_title}]")
            continue

        ws_excel = wb[excel_sheet]
        rows = extract_section_rows(ws_excel, cols, skip_zero_col=skip_zero_col)
        ws_gsheet = get_or_create_worksheet(spreadsheet, gsheet_title, len(rows), len(cols))
        ws_gsheet.clear()
        if rows:
            ws_gsheet.update(range_name="A1", values=rows)
        print(f"已同步 [{excel_sheet} -> {gsheet_title}]: {len(rows)} 列")


if __name__ == "__main__":
    main()
