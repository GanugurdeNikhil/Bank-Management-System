"""Excel storage layer for the Bank Management System using OpenPyXL."""

from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

DEFAULT_FILE_PATH = Path(__file__).resolve().parent / "bank_data.xlsx"
SHEET_NAME = "Accounts"
HEADERS = [
    "Account Number",
    "Customer Name",
    "Contact Number",
    "Address",
    "Balance",
]
STARTING_ACCOUNT_NUMBER = 1001


def _style_header_row(worksheet: Any) -> None:
    """Apply clean formatting and column widths to the worksheet header."""
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center")

    for col_idx in range(1, len(HEADERS) + 1):
        cell = worksheet.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align

    column_widths = {
        "A": 18,
        "B": 24,
        "C": 18,
        "D": 24,
        "E": 15,
    }
    for col_letter, width in column_widths.items():
        worksheet.column_dimensions[col_letter].width = width


def initialize_workbook(file_path: Path | str = DEFAULT_FILE_PATH) -> Path:
    """Ensure the Excel database file and Accounts sheet exist."""
    path = Path(file_path)
    if path.exists():
        workbook = load_workbook(path)
        if SHEET_NAME not in workbook.sheetnames:
            worksheet = workbook.active
            worksheet.title = SHEET_NAME
            if worksheet.max_row == 1 and worksheet.cell(row=1, column=1).value is None:
                worksheet.append(HEADERS)
                _style_header_row(worksheet)
            workbook.save(path)
        workbook.close()
        return path

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = SHEET_NAME
    worksheet.append(HEADERS)
    _style_header_row(worksheet)
    workbook.save(path)
    workbook.close()
    return path


def _row_to_account(row_values: tuple[Any, ...]) -> dict[str, Any]:
    """Convert an Excel row tuple into a normalized account dictionary."""
    account_number, customer_name, contact_number, address, balance = row_values[:5]
    return {
        "account_number": int(account_number),
        "customer_name": str(customer_name).strip(),
        "contact_number": str(contact_number).strip(),
        "address": str(address).strip(),
        "balance": round(float(balance), 2),
    }


def load_accounts(file_path: Path | str = DEFAULT_FILE_PATH) -> list[dict[str, Any]]:
    """Load all customer account records from the Excel file."""
    path = initialize_workbook(file_path)
    workbook = load_workbook(path, data_only=True)
    worksheet = workbook[SHEET_NAME]

    accounts: list[dict[str, Any]] = []
    for row in worksheet.iter_rows(min_row=2, max_col=5, values_only=True):
        if all(cell is None for cell in row):
            continue
        accounts.append(_row_to_account(row))

    workbook.close()
    return accounts


def find_account_by_contact(
    contact_number: str,
    file_path: Path | str = DEFAULT_FILE_PATH,
) -> tuple[int | None, dict[str, Any] | None]:
    """Find a customer account by contact number and return its row index and data."""
    path = initialize_workbook(file_path)
    target = str(contact_number).strip()
    workbook = load_workbook(path, data_only=True)
    worksheet = workbook[SHEET_NAME]

    for row_idx, row in enumerate(
        worksheet.iter_rows(min_row=2, max_col=5, values_only=True),
        start=2,
    ):
        if all(cell is None for cell in row):
            continue
        row_contact = str(row[2]).strip() if row[2] is not None else ""
        if row_contact == target:
            account = _row_to_account(row)
            workbook.close()
            return row_idx, account

    workbook.close()
    return None, None


def get_next_account_number(file_path: Path | str = DEFAULT_FILE_PATH) -> int:
    """Return the next unique sequential account number."""
    accounts = load_accounts(file_path)
    if not accounts:
        return STARTING_ACCOUNT_NUMBER
    return max(acc["account_number"] for acc in accounts) + 1


def append_account(
    account_number: int,
    customer_name: str,
    contact_number: str,
    address: str,
    balance: float,
    file_path: Path | str = DEFAULT_FILE_PATH,
) -> dict[str, Any]:
    """Append a new customer account record to the Excel file."""
    path = initialize_workbook(file_path)
    workbook = load_workbook(path)
    worksheet = workbook[SHEET_NAME]

    clean_balance = round(float(balance), 2)
    next_row = worksheet.max_row + 1
    worksheet.cell(row=next_row, column=1, value=int(account_number))
    worksheet.cell(row=next_row, column=2, value=customer_name.strip())

    contact_cell = worksheet.cell(row=next_row, column=3, value=str(contact_number).strip())
    contact_cell.number_format = "@"

    worksheet.cell(row=next_row, column=4, value=address.strip())

    balance_cell = worksheet.cell(row=next_row, column=5, value=clean_balance)
    balance_cell.number_format = "0.00"

    workbook.save(path)
    workbook.close()

    return {
        "account_number": int(account_number),
        "customer_name": customer_name.strip(),
        "contact_number": str(contact_number).strip(),
        "address": address.strip(),
        "balance": clean_balance,
    }


def update_balance(
    row_index: int,
    new_balance: float,
    file_path: Path | str = DEFAULT_FILE_PATH,
) -> float:
    """Update the balance cell for an existing customer row in Excel."""
    path = initialize_workbook(file_path)
    workbook = load_workbook(path)
    worksheet = workbook[SHEET_NAME]

    clean_balance = round(float(new_balance), 2)
    balance_cell = worksheet.cell(row=row_index, column=5, value=clean_balance)
    balance_cell.number_format = "0.00"

    workbook.save(path)
    workbook.close()
    return clean_balance

