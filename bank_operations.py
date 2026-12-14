"""Core banking operations and input validation for the Bank Management System."""

import math
from pathlib import Path
from typing import Any

from excel_db import (
    DEFAULT_FILE_PATH,
    append_account,
    find_account_by_contact,
    get_next_account_number,
    update_balance,
)


def validate_name(customer_name: str) -> str:
    """Validate and normalize a customer name."""
    cleaned = customer_name.strip()
    if not cleaned:
        raise ValueError("Customer name cannot be empty.")
    if not any(char.isalpha() for char in cleaned):
        raise ValueError("Customer name must contain alphabetic characters.")
    return cleaned


def validate_contact_number(contact_number: str) -> str:
    """Validate that the contact number is a 10-digit numeric string."""
    cleaned = str(contact_number).strip()
    if not cleaned.isdigit() or len(cleaned) != 10:
        raise ValueError("Invalid contact number. Please enter a 10-digit numeric number.")
    return cleaned


def validate_address(address: str) -> str:
    """Validate and normalize a customer address."""
    cleaned = address.strip()
    if not cleaned:
        raise ValueError("Address cannot be empty.")
    return cleaned


def validate_amount(raw_amount: str | int | float, allow_zero: bool = False) -> float:
    """Parse and validate a monetary amount."""
    try:
        amount = float(str(raw_amount).strip())
    except ValueError as exc:
        raise ValueError("Invalid amount. Please enter a numeric value.") from exc

    if math.isnan(amount) or math.isinf(amount):
        raise ValueError("Invalid amount. Please enter a finite numeric value.")

    if allow_zero:
        if amount < 0:
            raise ValueError("Initial balance cannot be negative.")
    else:
        if amount <= 0:
            raise ValueError("Amount must be greater than zero.")

    return round(amount, 2)


def create_account(
    customer_name: str,
    contact_number: str,
    address: str,
    initial_balance: str | int | float,
    file_path: Path | str = DEFAULT_FILE_PATH,
) -> dict[str, Any]:
    """Create a new bank account and store it in the Excel database."""
    valid_name = validate_name(customer_name)
    valid_contact = validate_contact_number(contact_number)
    valid_address = validate_address(address)
    valid_balance = validate_amount(initial_balance, allow_zero=True)

    _, existing_account = find_account_by_contact(valid_contact, file_path=file_path)
    if existing_account is not None:
        raise ValueError(
            f"Contact number {valid_contact} is already registered "
            f"(Account #{existing_account['account_number']})."
        )

    account_number = get_next_account_number(file_path=file_path)
    return append_account(
        account_number=account_number,
        customer_name=valid_name,
        contact_number=valid_contact,
        address=valid_address,
        balance=valid_balance,
        file_path=file_path,
    )


def deposit(
    contact_number: str,
    amount: str | int | float,
    file_path: Path | str = DEFAULT_FILE_PATH,
) -> dict[str, Any]:
    """Deposit money into an existing customer account identified by contact number."""
    valid_contact = validate_contact_number(contact_number)
    row_idx, account = find_account_by_contact(valid_contact, file_path=file_path)
    if row_idx is None or account is None:
        raise ValueError(f"No account found for contact number {valid_contact}.")

    valid_amount = validate_amount(amount, allow_zero=False)
    previous_balance = account["balance"]
    new_balance = update_balance(
        row_index=row_idx,
        new_balance=previous_balance + valid_amount,
        file_path=file_path,
    )

    return {
        **account,
        "previous_balance": previous_balance,
        "transaction_amount": valid_amount,
        "balance": new_balance,
    }


def withdraw(
    contact_number: str,
    amount: str | int | float,
    file_path: Path | str = DEFAULT_FILE_PATH,
) -> dict[str, Any]:
    """Withdraw money from an existing customer account identified by contact number."""
    valid_contact = validate_contact_number(contact_number)
    row_idx, account = find_account_by_contact(valid_contact, file_path=file_path)
    if row_idx is None or account is None:
        raise ValueError(f"No account found for contact number {valid_contact}.")

    valid_amount = validate_amount(amount, allow_zero=False)
    previous_balance = account["balance"]
    if valid_amount > previous_balance:
        raise ValueError(
            f"Insufficient balance. Available balance is {previous_balance:.2f}."
        )

    new_balance = update_balance(
        row_index=row_idx,
        new_balance=previous_balance - valid_amount,
        file_path=file_path,
    )

    return {
        **account,
        "previous_balance": previous_balance,
        "transaction_amount": valid_amount,
        "balance": new_balance,
    }


def view_balance(
    contact_number: str,
    file_path: Path | str = DEFAULT_FILE_PATH,
) -> dict[str, Any]:
    """Retrieve account details and available balance by contact number."""
    valid_contact = validate_contact_number(contact_number)
    _, account = find_account_by_contact(valid_contact, file_path=file_path)
    if account is None:
        raise ValueError(f"No account found for contact number {valid_contact}.")
    return account

