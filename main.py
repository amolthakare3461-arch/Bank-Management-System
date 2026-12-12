
import os
from openpyxl import Workbook, load_workbook

# Excel database file
FILE_NAME = "bank_database.xlsx"


# 1. Create Excel database automatically

def create_database():

    if not os.path.exists(FILE_NAME):

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Customers"

        sheet.append([
            "Account Number",
            "Customer Name",
            "Contact Number",
            "Address",
            "Balance"
        ])

        # Format headings
        for cell in sheet[1]:
            cell.font = cell.font.copy(bold=True)

        # Set column widths
        sheet.column_dimensions["A"].width = 18
        sheet.column_dimensions["B"].width = 25
        sheet.column_dimensions["C"].width = 18
        sheet.column_dimensions["D"].width = 25
        sheet.column_dimensions["E"].width = 18

        workbook.save(FILE_NAME)
        workbook.close()

        print("Excel database created successfully!")


# 2. Create new bank account

def create_account():

    print("\n========== CREATE ACCOUNT ==========")

    name = input("Enter customer name: ").strip()
    contact = input("Enter 10-digit contact number: ").strip()
    address = input("Enter address: ").strip()

    if not name or not address:
        print("Name and address cannot be empty!")
        return

    if not contact.isdigit() or len(contact) != 10:
        print("Invalid contact number!")
        return

    try:
        balance = float(input("Enter initial balance: "))

        if balance < 0:
            print("Balance cannot be negative!")
            return

    except ValueError:
        print("Please enter a valid amount!")
        return

    workbook = load_workbook(FILE_NAME)
    sheet = workbook["Customers"]

    # Check duplicate contact number
    for row in sheet.iter_rows(min_row=2, values_only=True):

        if str(row[2]) == contact:
            print("Contact number already registered!")
            workbook.close()
            return

    # Generate unique account number
    account_number = 1001

    for row in sheet.iter_rows(min_row=2, values_only=True):

        if row[0] is not None:
            account_number = max(account_number, int(row[0]) + 1)

    # Save customer details
    sheet.append([
        account_number,
        name,
        contact,
        address,
        balance
    ])

    workbook.save(FILE_NAME)
    workbook.close()

    print("\nAccount created successfully!")
    print("Account Number:", account_number)
    print("Customer Name:", name)
    print("Initial Balance: ₹", balance)


# 3. Deposit money

def deposit_money():

    print("\n========== DEPOSIT MONEY ==========")

    contact = input("Enter registered contact number: ").strip()

    if not contact.isdigit() or len(contact) != 10:
        print("Invalid contact number!")
        return

    try:
        amount = float(input("Enter deposit amount: "))

        if amount <= 0:
            print("Deposit amount must be greater than zero!")
            return

    except ValueError:
        print("Invalid amount!")
        return

    workbook = load_workbook(FILE_NAME)
    sheet = workbook["Customers"]

    for row in sheet.iter_rows(min_row=2):

        if str(row[2].value) == contact:

            new_balance = float(row[4].value) + amount
            row[4].value = new_balance

            workbook.save(FILE_NAME)
            workbook.close()

            print("\nDeposit successful!")
            print("Deposited Amount: ₹", amount)
            print("Updated Balance: ₹", new_balance)
            return

    workbook.close()
    print("Customer account not found!")


# 4. Withdraw money

def withdraw_money():

    print("\n========== WITHDRAW MONEY ==========")

    contact = input("Enter registered contact number: ").strip()

    if not contact.isdigit() or len(contact) != 10:
        print("Invalid contact number!")
        return

    try:
        amount = float(input("Enter withdrawal amount: "))

        if amount <= 0:
            print("Withdrawal amount must be greater than zero!")
            return

    except ValueError:
        print("Invalid amount!")
        return

    workbook = load_workbook(FILE_NAME)
    sheet = workbook["Customers"]

    for row in sheet.iter_rows(min_row=2):

        if str(row[2].value) == contact:

            balance = float(row[4].value)

            if amount > balance:
                print("Insufficient account balance!")
                workbook.close()
                return

            new_balance = balance - amount
            row[4].value = new_balance

            workbook.save(FILE_NAME)
            workbook.close()

            print("\nWithdrawal successful!")
            print("Withdrawn Amount: ₹", amount)
            print("Remaining Balance: ₹", new_balance)
            return

    workbook.close()
    print("Customer account not found!")


# 5. View account balance and details

def view_balance():

    print("\n========== ACCOUNT DETAILS ==========")

    contact = input("Enter registered contact number: ").strip()

    if not contact.isdigit() or len(contact) != 10:
        print("Invalid contact number!")
        return

    workbook = load_workbook(FILE_NAME)
    sheet = workbook["Customers"]

    for row in sheet.iter_rows(min_row=2, values_only=True):

        if str(row[2]) == contact:

            print("\n--------- CUSTOMER DETAILS ---------")
            print("Account Number :", row[0])
            print("Customer Name  :", row[1])
            print("Contact Number :", row[2])
            print("Address        :", row[3])
            print("Available Balance: ₹", row[4])
            print("------------------------------------")

            workbook.close()
            return

    workbook.close()
    print("Customer account not found!")


# 6. Main menu

def main():

    create_database()

    while True:

        print("\n====================================")
        print("        AMOL BANK MANAGEMENT")
        print("====================================")
        print("1. Create New Account")
        print("2. Deposit Money")
        print("3. Withdraw Money")
        print("4. View Account Balance")
        print("5. Exit")
        print("====================================")

        choice = input("Enter your choice (1-5): ").strip()

        if choice == "1":

            create_account()

        elif choice == "2":

            deposit_money()

        elif choice == "3":

            withdraw_money()

        elif choice == "4":

            view_balance()

        elif choice == "5":

            print("\nThank you for using AMOL Bank!")
            print("Have a nice day!")
            break

        else:

            print("Invalid choice! Please select 1 to 5.")


# Start application

if __name__ == "__main__":
    main()
