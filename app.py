from datetime import datetime
from pathlib import Path
from threading import Lock

import openpyxl
import streamlit as st
from openpyxl.utils import get_column_letter, range_boundaries


EXCEL_FILE = "成人式.xlsx"
MEMBER_SHEET_NAME = "名簿"
PAYMENT_SHEET_NAME = "入金管理"
UNCHECKED_STATUS = "未確認"

BASE_DIR = Path(__file__).resolve().parent
EXCEL_PATH = BASE_DIR / EXCEL_FILE
EXCEL_LOCK = Lock()

REQUIRED_MEMBER_HEADERS = ["氏名", "クラス", "備考"]
REQUIRED_PAYMENT_HEADERS = [
    "氏名",
    "入金日",
    "入金額",
    "入金方法",
    "管理確認",
    "登録日時",
]


def get_header_map(worksheet):
    first_row = next(
        worksheet.iter_rows(min_row=1, max_row=1, values_only=True),
        [],
    )

    header_map = {}
    for index, value in enumerate(first_row, start=1):
        header = str(value).strip() if value is not None else ""
        if header:
            header_map[header] = index

    return header_map


def get_worksheet(workbook, sheet_name, required_headers):
    if sheet_name not in workbook.sheetnames:
        raise ValueError(f"{sheet_name}シートが見つかりません")

    worksheet = workbook[sheet_name]
    header_map = get_header_map(worksheet)
    missing_headers = [
        header for header in required_headers if header not in header_map
    ]

    if missing_headers:
        missing = "、".join(missing_headers)
        raise ValueError(f"{sheet_name}シートに必要な列がありません: {missing}")

    return worksheet, header_map


def get_member_choices():
    workbook = openpyxl.load_workbook(EXCEL_PATH, read_only=True, data_only=True)

    try:
        worksheet, header_map = get_worksheet(
            workbook,
            MEMBER_SHEET_NAME,
            REQUIRED_MEMBER_HEADERS,
        )
        name_column = header_map["氏名"]
        class_column = header_map["クラス"]

        choices = []
        for row in worksheet.iter_rows(min_row=2, values_only=True):
            name = row[name_column - 1] if len(row) >= name_column else ""
            member_class = row[class_column - 1] if len(row) >= class_column else ""

            name = str(name).strip() if name is not None else ""
            member_class = (
                str(member_class).strip() if member_class is not None else ""
            )

            if name:
                choices.append(
                    {
                        "name": name,
                        "class": member_class,
                    }
                )

        return choices
    finally:
        workbook.close()


def format_member_choice(member):
    if member is None:
        return "選択してください"

    if member["class"]:
        return f"{member['name']}（{member['class']}）"

    return member["name"]


def expand_tables_to_row(worksheet, target_row):
    for table in worksheet.tables.values():
        min_col, min_row, max_col, max_row = range_boundaries(table.ref)
        if min_row == 1 and target_row > max_row:
            table.ref = (
                f"{get_column_letter(min_col)}{min_row}:"
                f"{get_column_letter(max_col)}{target_row}"
            )


def row_has_payment_data(worksheet, row_number, header_map):
    for header in REQUIRED_PAYMENT_HEADERS:
        value = worksheet.cell(row=row_number, column=header_map[header]).value
        if value not in (None, ""):
            return True

    return False


def find_next_payment_row(worksheet, header_map):
    last_data_row = 1
    max_row = worksheet.max_row or 1

    for row_number in range(2, max_row + 1):
        if row_has_payment_data(worksheet, row_number, header_map):
            last_data_row = row_number

    return last_data_row + 1


def get_saved_payment_row(row_number):
    workbook = openpyxl.load_workbook(EXCEL_PATH, data_only=True)

    try:
        worksheet, _ = get_worksheet(
            workbook,
            PAYMENT_SHEET_NAME,
            REQUIRED_PAYMENT_HEADERS,
        )
        header_map = get_header_map(worksheet)

        return {
            header: worksheet.cell(
                row=row_number,
                column=header_map[header],
            ).value
            for header in REQUIRED_PAYMENT_HEADERS
        }
    finally:
        workbook.close()


def value_as_text(value):
    if value is None:
        return ""

    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")

    return str(value).strip()


def verify_payment_saved(row_number, expected_values):
    saved_values = get_saved_payment_row(row_number)

    for header, expected_value in expected_values.items():
        if value_as_text(saved_values.get(header)) != value_as_text(expected_value):
            return False

    return True


def append_payment(name, payment_date, amount, payment_method):
    with EXCEL_LOCK:
        workbook = openpyxl.load_workbook(EXCEL_PATH)

        try:
            worksheet, header_map = get_worksheet(
                workbook,
                PAYMENT_SHEET_NAME,
                REQUIRED_PAYMENT_HEADERS,
            )
            added_row = find_next_payment_row(worksheet, header_map)
            registered_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            payment_date_text = payment_date.strftime("%Y-%m-%d")
            values_by_header = {
                "氏名": name,
                "入金日": payment_date_text,
                "入金額": amount,
                "入金方法": payment_method,
                "管理確認": UNCHECKED_STATUS,
                "登録日時": registered_at,
            }

            for header, value in values_by_header.items():
                worksheet.cell(
                    row=added_row,
                    column=header_map[header],
                    value=value,
                )

            expand_tables_to_row(worksheet, added_row)
            workbook.save(EXCEL_PATH)
        finally:
            workbook.close()

        if not verify_payment_saved(added_row, values_by_header):
            raise RuntimeError("Excelへの保存確認に失敗しました")

        return added_row, registered_at


st.set_page_config(
    page_title="成人式同窓会 入金登録",
    layout="centered",
)

st.title("成人式同窓会 入金登録")
st.caption(f"保存先: {EXCEL_PATH}")

if not EXCEL_PATH.exists():
    st.error(f"{EXCEL_FILE} を app.py と同じフォルダに配置してください")
    st.stop()

try:
    member_choices = get_member_choices()
except Exception as error:
    st.error("名簿シートを読み込めませんでした")
    st.caption(str(error))
    st.stop()

if not member_choices:
    st.error("名簿シートの「氏名」列に名前がありません")
    st.caption(f"{EXCEL_FILE} の 名簿 シートで、2行目以降の氏名列に名前を入力してください")
    st.stop()

with st.form("payment_form"):
    selected_member = st.selectbox(
        "氏名",
        [None] + member_choices,
        format_func=format_member_choice,
    )
    payment_date = st.date_input("入金日", value=datetime.now().date())
    amount = st.number_input("入金額", min_value=0, value=0, step=1000)
    payment_method = st.radio(
        "入金方法",
        ["銀行", "PayPay"],
        index=None,
    )

    submitted = st.form_submit_button("登録")

if submitted:
    if selected_member is None:
        st.error("氏名を選択してください")
    elif amount <= 0:
        st.error("入金額を正しく入力してください")
    elif not payment_method:
        st.error("入金方法を選択してください")
    else:
        try:
            added_row, registered_at = append_payment(
                selected_member["name"],
                payment_date,
                int(amount),
                payment_method,
            )
            st.success("登録しました")
            st.caption(
                f"{PAYMENT_SHEET_NAME}シートの{added_row}行目に追加しました / 登録日時: {registered_at}"
            )
        except PermissionError:
            st.error("Excelファイルを保存できませんでした")
            st.caption("成人式.xlsx をExcelで開いている場合は、閉じてから再度登録してください")
        except Exception as error:
            st.error("登録に失敗しました")
            st.caption(str(error))
