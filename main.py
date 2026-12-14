"""Menu-driven Command-Line Interface for the Bank Management System (BMS)."""

from bank_operations import (
    create_account,
    deposit,
    validate_contact_number,
    view_balance,
    withdraw,
)
from excel_db import DEFAULT_FILE_PATH, initialize_workbook


def display_menu() -> None:
    """Display the main Bank Management System menu."""
    print("\n" + "=" * 44)
    print("       BANK MANAGEMENT SYSTEM (BMS)")
    print("=" * 44)
    print("1. Create Account")
    print("2. Deposit Money")
    print("3. Withdraw Money")
    print("4. View Balance")
    print("5. Exit")
    print("=" * 44)


def handle_create_account() -> None:
    """Prompt for customer details and create a new bank account."""
    print("\n--- Create New Bank Account ---")
    customer_name = input("Enter Customer Name    : ")
    contact_number = input("Enter Contact Number   : ")
    address = input("Enter Address          : ")
    initial_balance = input("Enter Initial Balance  : ")

    try:
        account = create_account(
            customer_name=customer_name,
            contact_number=contact_number,
            address=address,
            initial_balance=initial_balance,
        )
    except ValueError as err:
        print(f"\n[Error] {err}")
        return

    print("\n[Success] Account created successfully!")
    print(f"Account Number : {account['account_number']}")
    print(f"Customer Name  : {account['customer_name']}")
    print(f"Contact Number : {account['contact_number']}")
    print(f"Address        : {account['address']}")
    print(f"Balance        : {account['balance']:.2f}")


def handle_deposit() -> None:
    """Prompt for contact number and amount to deposit money."""
    print("\n--- Deposit Money ---")
    contact_number = input("Enter Contact Number   : ")
    try:
        valid_contact = validate_contact_number(contact_number)
        account = view_balance(valid_contact)
    except ValueError as err:
        print(f"\n[Error] {err}")
        return

    print(
        f"Verified Customer: {account['customer_name']} "
        f"(Account #{account['account_number']}, Balance: {account['balance']:.2f})"
    )
    amount = input("Enter Deposit Amount   : ")

    try:
        result = deposit(valid_contact, amount)
    except ValueError as err:
        print(f"\n[Error] {err}")
        return

    print("\n[Success] Deposit completed successfully!")
    print(f"Deposited Amount : {result['transaction_amount']:.2f}")
    print(f"Updated Balance  : {result['balance']:.2f}")


def handle_withdraw() -> None:
    """Prompt for contact number and amount to withdraw money."""
    print("\n--- Withdraw Money ---")
    contact_number = input("Enter Contact Number   : ")
    try:
        valid_contact = validate_contact_number(contact_number)
        account = view_balance(valid_contact)
    except ValueError as err:
        print(f"\n[Error] {err}")
        return

    print(
        f"Verified Customer: {account['customer_name']} "
        f"(Account #{account['account_number']}, Available Balance: {account['balance']:.2f})"
    )
    amount = input("Enter Withdrawal Amount: ")

    try:
        result = withdraw(valid_contact, amount)
    except ValueError as err:
        print(f"\n[Error] {err}")
        return

    print("\n[Success] Withdrawal completed successfully!")
    print(f"Withdrawn Amount : {result['transaction_amount']:.2f}")
    print(f"Updated Balance  : {result['balance']:.2f}")


def handle_view_balance() -> None:
    """Prompt for contact number and display customer account details."""
    print("\n--- View Account Balance ---")
    contact_number = input("Enter Contact Number   : ")

    try:
        account = view_balance(contact_number)
    except ValueError as err:
        print(f"\n[Error] {err}")
        return

    print("\n--- Account Details ---")
    print(f"Customer Name     : {account['customer_name']}")
    print(f"Account Number    : {account['account_number']}")
    print(f"Contact Number    : {account['contact_number']}")
    print(f"Address           : {account['address']}")
    print(f"Available Balance : {account['balance']:.2f}")


def main() -> None:
    """Run the main menu-driven loop for the Bank Management System."""
    initialize_workbook(DEFAULT_FILE_PATH)
    print("Welcome to the Bank Management System!")

    while True:
        display_menu()
        try:
            choice = input("Enter your choice (1-5): ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n\nThank you for using the Bank Management System. Goodbye!")
            break

        if choice == "1":
            handle_create_account()
        elif choice == "2":
            handle_deposit()
        elif choice == "3":
            handle_withdraw()
        elif choice == "4":
            handle_view_balance()
        elif choice == "5":
            print("\nThank you for using the Bank Management System. Goodbye!")
            break
        else:
            print("\n[Error] Invalid choice. Please select an option between 1 and 5.")


if __name__ == "__main__":
    main()
