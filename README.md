# Bank Management System (BMS)

A menu-driven Command-Line Interface (CLI) **Bank Management System** built with Python and **OpenPyXL** for persistent Excel data storage.

## Features

1. **Create Account**
   - Collects Customer Name, Contact Number, Address, and Initial Balance.
   - Generates unique sequential account numbers starting from `1001`.
   - Prevents duplicate contact number registrations and validates all inputs.
2. **Deposit Money**
   - Verifies customer records in Excel using the contact number.
   - Prevents negative or zero deposit amounts and updates the Excel balance.
3. **Withdraw Money**
   - Verifies customer records and available balance in Excel.
   - Prevents negative/zero withdrawals and overdrafts exceeding available balance.
4. **View Balance**
   - Searches customer details by contact number and displays Customer Name, Account Number, Contact Number, Address, and Available Balance.
5. **Exit**
   - Displays a thank-you message and exits cleanly.

## Excel Database Schema (`bank_data.xlsx`)

The Excel workbook (`Accounts` sheet) is automatically created if missing and stores records with the following columns:

| Account Number | Customer Name | Contact Number | Address  | Balance |
| -------------- | ------------- | -------------- | -------- | ------- |
| 1001           | Rahul Patil   | 9876543210     | Amravati | 5000.00 |
| 1002           | Priya Sharma  | 9876543211     | Nagpur   | 8000.00 |

## Project Structure

- `main.py` — Menu-driven CLI entry point and user interaction handlers
- `bank_operations.py` — Core banking functions (`create_account`, `deposit`, `withdraw`, `view_balance`) and input validation
- `excel_db.py` — OpenPyXL Excel initialization, search, append, and update helpers
- `bank_data.xlsx` — Excel database file storing customer account records
- `requirements.txt` — Python package dependencies (`openpyxl`)
- `tests/test_bms.py` — Automated unit and CLI integration tests

## Setup & Usage

1. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
2. Run the application:
   ```bash
   python main.py
   ```
3. Run the automated test suite:
   ```bash
   python -m unittest discover -s tests -v
   ```

