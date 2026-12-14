"""Automated tests for the Bank Management System (BMS)."""

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from bank_operations import create_account, deposit, view_balance, withdraw
from excel_db import HEADERS, SHEET_NAME, initialize_workbook, load_accounts


class TestBankManagementSystem(unittest.TestCase):
    """Test suite covering Excel storage, banking operations, validation, and CLI."""

    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.db_path = Path(self.temp_dir.name) / "test_bank.xlsx"

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def test_auto_create_excel_with_expected_headers(self) -> None:
        self.assertFalse(self.db_path.exists())
        initialize_workbook(self.db_path)
        self.assertTrue(self.db_path.exists())

        workbook = load_workbook(self.db_path)
        self.assertIn(SHEET_NAME, workbook.sheetnames)
        worksheet = workbook[SHEET_NAME]
        row1 = [worksheet.cell(row=1, column=i).value for i in range(1, 6)]
        workbook.close()
        self.assertEqual(row1, HEADERS)

    def test_create_accounts_unique_numbers_and_persistence(self) -> None:
        acc1 = create_account("Rahul Patil", "9876543210", "Amravati", 5000, self.db_path)
        acc2 = create_account("Priya Sharma", "9876543211", "Nagpur", 8000, self.db_path)

        self.assertEqual(acc1["account_number"], 1001)
        self.assertEqual(acc2["account_number"], 1002)

        accounts = load_accounts(self.db_path)
        self.assertEqual(len(accounts), 2)
        self.assertEqual(accounts[0]["customer_name"], "Rahul Patil")
        self.assertEqual(accounts[1]["customer_name"], "Priya Sharma")

    def test_duplicate_contact_number_rejected(self) -> None:
        create_account("Rahul Patil", "9876543210", "Amravati", 5000, self.db_path)
        with self.assertRaises(ValueError) as ctx:
            create_account("Other User", "9876543210", "Pune", 1000, self.db_path)
        self.assertIn("already registered", str(ctx.exception))

    def test_invalid_inputs_rejected(self) -> None:
        with self.assertRaises(ValueError):
            create_account("", "9876543210", "Amravati", 500, self.db_path)
        with self.assertRaises(ValueError):
            create_account("Rahul", "12345", "Amravati", 500, self.db_path)
        with self.assertRaises(ValueError):
            create_account("Rahul", "abcdefghij", "Amravati", 500, self.db_path)
        with self.assertRaises(ValueError):
            create_account("Rahul", "9876543210", "", 500, self.db_path)
        with self.assertRaises(ValueError):
            create_account("Rahul", "9876543210", "Amravati", -100, self.db_path)

    def test_deposit_updates_balance_and_preserves_other_records(self) -> None:
        create_account("Rahul Patil", "9876543210", "Amravati", 5000, self.db_path)
        create_account("Priya Sharma", "9876543211", "Nagpur", 8000, self.db_path)

        result = deposit("9876543210", 1500, self.db_path)
        self.assertEqual(result["previous_balance"], 5000.0)
        self.assertEqual(result["balance"], 6500.0)

        rahul = view_balance("9876543210", self.db_path)
        priya = view_balance("9876543211", self.db_path)
        self.assertEqual(rahul["balance"], 6500.0)
        self.assertEqual(priya["balance"], 8000.0)

    def test_deposit_validation_errors(self) -> None:
        create_account("Rahul Patil", "9876543210", "Amravati", 5000, self.db_path)
        with self.assertRaises(ValueError):
            deposit("9876543210", -500, self.db_path)
        with self.assertRaises(ValueError):
            deposit("9876543210", 0, self.db_path)
        with self.assertRaises(ValueError):
            deposit("9999999999", 100, self.db_path)

    def test_withdraw_updates_balance_and_prevents_overdraft(self) -> None:
        create_account("Rahul Patil", "9876543210", "Amravati", 5000, self.db_path)

        result = withdraw("9876543210", 1200, self.db_path)
        self.assertEqual(result["balance"], 3800.0)

        with self.assertRaises(ValueError) as ctx:
            withdraw("9876543210", 4000, self.db_path)
        self.assertIn("Insufficient balance", str(ctx.exception))

        with self.assertRaises(ValueError):
            withdraw("9876543210", -100, self.db_path)
        with self.assertRaises(ValueError):
            withdraw("9876543210", 0, self.db_path)

        # Balance must remain unchanged after failed withdrawals
        self.assertEqual(view_balance("9876543210", self.db_path)["balance"], 3800.0)

    def test_cli_end_to_end_flow(self) -> None:
        cli_dir = Path(self.temp_dir.name) / "cli_run"
        cli_dir.mkdir()
        # Copy project scripts into temp cli_dir so bank_data.xlsx is isolated
        for filename in ("excel_db.py", "bank_operations.py", "main.py"):
            (cli_dir / filename).write_text(
                (PROJECT_ROOT / filename).read_text(encoding="utf-8"),
                encoding="utf-8",
            )

        user_inputs = "\n".join(
            [
                "1",
                "Amit Verma",
                "9123456789",
                "Pune",
                "2500",
                "2",
                "9123456789",
                "500",
                "3",
                "9123456789",
                "1000",
                "4",
                "9123456789",
                "9",  # invalid menu option test
                "5",
            ]
        ) + "\n"

        proc = subprocess.run(
            [sys.executable, str(cli_dir / "main.py")],
            input=user_inputs,
            text=True,
            capture_output=True,
            cwd=str(cli_dir),
            check=True,
        )

        output = proc.stdout
        self.assertIn("Account created successfully!", output)
        self.assertIn("Deposit completed successfully!", output)
        self.assertIn("Withdrawal completed successfully!", output)
        self.assertIn("Amit Verma", output)
        self.assertIn("2000.00", output)
        self.assertIn("Invalid choice", output)
        self.assertIn("Thank you for using the Bank Management System", output)

        persisted = load_accounts(cli_dir / "bank_data.xlsx")
        self.assertEqual(len(persisted), 1)
        self.assertEqual(persisted[0]["account_number"], 1001)
        self.assertEqual(persisted[0]["balance"], 2000.0)


if __name__ == "__main__":
    unittest.main()

