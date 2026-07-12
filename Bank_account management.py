import time # IMPORT TIME FOR PAUSE PRINT STATEMENT TO MAKE REAL VIBE
import openpyxl

# Excel file configuration
FILE_NAME = "Bank_Accounts.xlsx"

try:
    wb = openpyxl.load_workbook(FILE_NAME)
    sheet = wb["Accounts"]
except FileNotFoundError:
    print(f"Error: The file '{FILE_NAME}' was not found. Please create it first.")
    exit()


def transaction(fx):
    def bb(*args, **kwargs):
        print("_____TRANSACTION STARTED_____")
        obj = fx(*args, **kwargs)
        print("Transaction ended")
        return obj
    return bb
# MAKE A CLASSS WITH 2 ARGUMENTS PASSES

class BankAccount:
    def __init__(self, account_row, account_number, account_holder, balance):      
        self.row = account_row
        self.account_number = account_number
        self.account_holder = account_holder
        self.balance = balance
        
        print(f"\nWelcome, {self.account_holder}!")
        self.menu()

    def menu(self):
        """Displays options to the user."""
        while True:

            print("\n=== CHOOSE AN OPTION ===")
            print("D --> DEPOSIT")
            print("W --> WITHDRAW")
            print("B --> CHECK BALANCE")
            print("E --> EXIT")
            
            choice = input("Enter option: ").strip().upper()
            
            if choice == "D":
                self.deposit()                
            elif choice == "W":                  
                self.withdraw()
            elif choice == "B":
                print(f"\nCurrent Balance: {self.balance}")
                print("_________ THANKS FOR USING OUR BANK _________") 
            elif choice == "E" :
                print("\n_________ THANKS FOR USING OUR BANK _________")
                break

            else:
                print("\n_________ THANKS FOR USING OUR BANK _________")

    def update_excel_balance(self):
        """Saves the current self.balance back into the Excel spreadsheet."""
        # Column 2 is the Balance column in your Excel sheet
        sheet.cell(row=self.row, column=2).value = self.balance
        wb.save(FILE_NAME)
        print("📝 Bank ledger updated successfully.")

    @transaction
    def deposit(self):
        try:
            amount = int(input("Enter amount to be deposited: "))
            if amount <= 0:
                print("Amount must be greater than zero!")
                return
        except ValueError:
            print("Invalid input! Please enter a valid number.")
            return

        print(f"You entered: {amount}")
        confirm = input("CONFIRM DEPOSIT? (Y/N): ").strip().upper()
        
        if confirm == "Y":            
            # Simulated delay
            print("Processing your deposit...", flush=True)
            time.sleep(1.5)
            
            # Update values
            self.balance += amount
            self.update_excel_balance() # Crucial step to save to Excel!
            
            print(f"🎉 Successfully deposited {amount}!")
            self.post_transaction_menu()

    @transaction       
    def withdraw(self):
        try:
            amount = int(input("Enter amount to withdraw: "))
            if amount <= 0:
                print("Amount must be greater than zero!")
                return
        except ValueError:
            print("Invalid input! Please enter a valid number.")
            return

        print(f"You entered: {amount}")
        confirm = input("CONFIRM WITHDRAWAL? (Y/N): ").strip().upper()
        
        if confirm == "Y":            
            if amount > self.balance:
                print("❌ INSUFFICIENT BALANCE! ☠️")
            else:
                print("Processing your withdrawal...", flush=True)
                time.sleep(1.5)
                
                # Update values
                self.balance -= amount
                self.update_excel_balance() # Crucial step to save to Excel!
                
                print(f"💸 Successfully withdrew {amount}!")
                self.post_transaction_menu()

    def post_transaction_menu(self):
        """Prompt user after successful deposit/withdrawal."""
        print("\n1 --> Check Current Balance")
        print("2 --> Exit")
        try:
            choice = int(input("Enter choice: "))
            if choice == 1:
                print(f"\nYour Current Balance is: {self.balance}")
        except ValueError:
            print("Invalid selection.")
        print("\n_________ THANKS FOR USING OUR BANK _________")


# ==========================================
#               MAIN PROGRAM
# ==========================================
print("******** WELCOME TO OUR BANK ********")
try:
    account_number = int(input("Enter Account Number: "))
    pin = int(input("Enter ATM PIN: "))
except ValueError:
    print("Account Number and PIN must be numeric integers.")
    exit()

found = False

# Search account in Excel
for row in range(2, sheet.max_row + 1):
    excel_account = sheet.cell(row, 1).value
    excel_balance = sheet.cell(row, 2).value
    excel_pin = sheet.cell(row, 3).value
    # Assuming Column 4 has the account holder name, if not, it falls back to a default label
    excel_name = sheet.cell(row, 4).value if sheet.max_column >= 4 else f"User {excel_account}"

    if excel_account == account_number:
        found = True
        if excel_pin == pin:
            print("\nLOGIN SUCCESSFUL ✅")
            print("-------------------------")
            
            
            
            # Start the banking operations using the data fetched from Excel
            user_account = BankAccount(account_row=row, account_number=excel_account, account_holder=excel_name, balance=excel_balance)
        else:
            print("\nIncorrect PIN ❌")
        break

if not found:
    print("\nAccount not found ❌")

# Safely close the workbook at termination
wb.close()



