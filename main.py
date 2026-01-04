import os
from rich.text import Text
import datetime
from pathlib import Path
from  openpyxl import load_workbook, Workbook
from rich.progress import track
from time import sleep
from colorama import Fore, init
from rich.console import Console
from rich.panel import Panel
init(autoreset=True)

categories = ["Food", "Transport", "Shopping", "Household & living", "Education", "Health", "Entertinment", "Finance and saving", "Others"]
expenses = []
list_expense = []

# user = int(input("Enter the number of categories you want: "))
# for i in range(1,user+1):
#     cat = input("Enter your desired category: ").lower().strip()
#     categories.append(cat)
def welcome():
    var = """╔══════════════════════════════════════════════════════════════╗
║                     EXPENSE TRACKER                          ║
║                                                              ║
║         Your one-stop destination for daily updates!         ║
║                                                              ║
║   Summary  |   Budget  |   view  |   Search                  ║
╚══════════════════════════════════════════════════════════════╝"""
    print(Fore.GREEN + var)

def template():
    var = """┌─xxxxxxxxxxxx─────────xxxxxxxxxxxxxx────────xxxxxxxx┐
│x┌──────────xxxxxxxxxxx────────────xxxxxxxxxx────┐  │
│ │                                               │  │
│ │      1. Add new expenses                      │  │
│ │                                               │  │
│ │      2. View expenses                         │  │
│ │                                               │  │
│ │      3. Category wise summary                 │  │
│ │                                               │  │
│ │      4. Check budget                          │  │
│ │                                               │  │
│ │      5. Search the expense                    │  │
│ │                                               │  │
│ │      6. Exit                                  │  │
│ │                                               │  │
│ └───────────────────────────────────────────────┘  │
└────────────────────────────────────────────────────┘"""
    print(Fore.BLUE + var)

def cat():
    var = """╔══════════════════════════════════════════════════════════╗
║                     CATEGORIES                           ║
║                                                          ║
║               1. 🍔  Food                                ║ 
║               2. 🚗  Transport                           ║
║               3. 🛍️  Shopping                             ║
║               4. 🏠  Household & living                  ║
║               5. 🏫  Education                           ║
║               6. 🩺  Health                              ║
║               7. 🎬  Entertinment                        ║
║               8. 💸  Finance and saving                  ║
║               9. ➕  Others                              ║
╚══════════════════════════════════════════════════════════╝"""
    print(Fore.LIGHTMAGENTA_EX + var)

def see():
     var = """╔══════════════════════════════════════════════════════════════╗
║                          ~~ SEARCH ~~                        ║
║                                                              ║
║         1. Category                                          ║
║         2. Amount                                            ║
║         3. Description                                       ║
╚══════════════════════════════════════════════════════════════╝"""
     print(Fore.LIGHTMAGENTA_EX + var)


def setup_directory():
    Path('C:\\Users\\srush\\OneDrive\\Desktop\\python_sem1\\course_project\\data').mkdir(exist_ok=True)
    Path('C:\\Users\\srush\\OneDrive\\Desktop\\python_sem1\\course_project\\log').mkdir(exist_ok=True)

def init_excel():
    if not os.path.exists("C:\\Users\\srush\\OneDrive\\Desktop\\python_sem1\\course_project\\data\\expense.xlsx"):
        wb = Workbook()
        sheet = wb.active
        sheet.title = "expenses"
        sheet.append(["Category", "Amount", "Description"])
        wb.save("C:\\Users\\srush\\OneDrive\\Desktop\\python_sem1\\course_project\\data\\expense.xlsx")


def excel(x):
    wb = load_workbook("C:\\Users\\srush\\OneDrive\\Desktop\\python_sem1\\course_project\\data\\expense.xlsx",read_only=False)
    sheet = wb.active
    sheet.append(x)
    wb.save("C:\\Users\\srush\\OneDrive\\Desktop\\python_sem1\\course_project\\data\\expense.xlsx")

def read():
    wb = load_workbook("C:\\Users\\srush\\OneDrive\\Desktop\\python_sem1\\course_project\\data\\expense.xlsx")
    sheet = wb.active
    for row in sheet.iter_rows(values_only=True):
         expense = {}
         if row[0] != "Category":
            expense["Category"] = row[0]
            expense["Amount"] = row[1]
            expense["Description"] = row[2]
            expenses.append(expense)


   
def add_expense():
    try:
        print("ADD NEW EXPENSE".center(21,"-"))
        print(f'Available categories:')
        cat()
        category = (input("Enter category(select 1-9): "))
        amount = float(input("Enter the amount: "))
        desc = input("Enter the description: ")
        expense = {}
        excel_expense = []
        if category == "1":
            expense["Category"] = "Food"
            category = "Food"
        elif category == "2":
            expense["Category"] = "Transport"
            category = "Transport"
        elif category == "3":
            expense["Category"] = "Shopping"
            category = "Shopping"
        elif category == "4":
            expense["Category"] = "Household & living"
            category = "Household & living"
        elif category == "5":
            expense["Category"] = "Education"
            category = "Education"
        elif category == "6":
            expense["Category"] = "Health"
            category = "Health"
        elif category == "7":
            expense["Category"] = "Entertainment"
            category = "Entertainment"
        elif category == "8":
            expense["Category"] = "Finance & saving"
            category = "Finance & saving "
        elif category == "9":
            expense["Category"] = "Others"
            category = "Others"
        else:
            print("❌ Invalid option chosen")
            print("Category not saved")
            expense["Category"] = "Not saved"
            category = "Not saved"

        expense["Amount"] = amount
        expense["Description"] = desc
        expenses.append(expense)
        excel_expense.append(category)
        excel_expense.append(amount)
        excel_expense.append(desc)
        list_expense.append(excel_expense)
        excel(excel_expense)
        show_loading()
        print("✅ Expense added successfully\n\n")
    except Exception as e:
        log_error(f"Excel Save Error for add expense : {str(e)}")
        return False


def view_expense():
    try:
        show_loading()
        print("ALL EXPENSES".center(18,"-"))
        count = 1
        money = 0
        for i in expenses:
            print(Fore.LIGHTCYAN_EX + f'# {count:>3} | {i["Category"]:>10} | ₹{i["Amount"]:>5} | {i["Description"]:>7}')
            count = count + 1
            money = money + i["Amount"]
        print("-"*40)
        print(f"Total Expenses: ₹{money}") 
        print("\n\n")
    except Exception as e:
        log_error(f"Excel Save Error for add expense : {str(e)}")
        return False


def cat_sum():
    try:
        show_loading()
        print("CATEGORY SUMMARY".center(22,"-"))
        summary = {}
        for i in categories:
            summary[i] = 0
        for i in expenses:
            item = i["Category"]
            amount = i["Amount"]
            summary[item] = summary[item] + amount
        categories_sum = 0
        for i,j in summary.items():
            if j != 0:
                print(Fore.LIGHTCYAN_EX + f"{i} : ₹{j}")
                categories_sum = categories_sum + j
        print(Fore.LIGHTCYAN_EX + "-"*40)
        print(Fore.LIGHTCYAN_EX + f"Total Expenses: ₹{categories_sum}")
        print("\n\n")
    except Exception as e:
        log_error(f"Excel Save Error for add expense : {str(e)}")
        return False

def budget():
    try:
        print("KNOW YOUR BUDGET".center(22,"-"))
        total_expense = 0
        for i in expenses:
            total_expense = total_expense + i["Amount"]
        budget = float(input("Enter your current monthly budget: "))
        if total_expense > budget:
            print(Fore.LIGHTCYAN_EX + f'Current monthly budget | {budget:>5}')
            print(Fore.LIGHTCYAN_EX + f'Total Expense          | {total_expense:>5}')
            print(Fore.LIGHTCYAN_EX + f'Remaining budget       | {budget-total_expense:>5}')
            print(Fore.LIGHTRED_EX + "Out of budget!!")
        elif budget > total_expense:
            print(Fore.LIGHTCYAN_EX + f'Current monthly budget | {budget:>5}')
            print(Fore.LIGHTCYAN_EX + f'Total Expense          | {total_expense:>5}')
            print(Fore.LIGHTCYAN_EX + f'Remaining budget       | {budget-total_expense:>5}')
            print(Fore.LIGHTGREEN_EX + "Within budget! Keep it up!!")
    except Exception as e:
        log_error(f"Excel Save Error for add expense : {str(e)}")
        return False


def search():
    try:
        print("SEARCH".center(22,"-"))
        see()
        select = int(input("Select the type you want to search: "))
        if select == 1:
            cat()
            search = int(input("Enter category you want to search: "))
            if search == 1:
                search = "Food"
            elif search == 2:
                search = "Transport"
            elif search == 3:
                search = "Shopping"
            elif search == 4:
                search = "Household & living"
            elif search == 5:
                search = "Education"
            elif search == 6:
                search = "Health"
            elif search == 7:
                search = "Entertainment"
            elif search == 8:
                search = "Finance and saving"
            elif search == 9:
                search = "Others"

            for i in expenses:
                if i["Category"] == search:
                    print(Fore.LIGHTYELLOW_EX + f"Category: {i['Category']:<10} | Amount: {i['Amount']:<5} | Description: {i["Description"]}")
        elif select == 2:
            search = float(input("Enter amount you want to search:"))
            for i in expenses:
                if i["Amount"] == search:
                    print(Fore.LIGHTYELLOW_EX + f"Category: {i['Category']:<10} | Amount: {i['Amount']:<5} | Description: {i["Description"]}")
        elif select == 3:
            search = input("Enter description you want to search:").lower().strip()
            for i in expenses:
                if i["Description"] == search:
                    print(Fore.LIGHTYELLOW_EX + f"Category: {i['Category']:<10} | Amount: {i['Amount']:<5} | Description: {i["Description"]}")
    except Exception as e:
        log_error(f"Excel Save Error for add expense : {str(e)}")
        return False

def log_error(error_message):
    """Log errors to file"""
    with open('log/app.log', 'a') as log_file:
        log_file.write(f"[{time_now()}] ERROR: {error_message}\n")

def process_data():
    sleep(0.02)

def show_loading():
    for _ in track(range(100), description='[green]Processing data'):
        process_data()

def time_now():
    x = datetime.datetime.now()
    return x.strftime("%c")

def main():
    """Main application function"""
    #setup application
    setup_directory()
    init_excel()
    read()
    #Display welcome
    welcome()
    print("\n\n")

if __name__ == "__main__":
    main()
    while True:
        try:
            template()
            choice = (input("Enter your choice(1-6): "))
            if choice == "1":
                add_expense()
                process_data()
            elif choice == "2":
                view_expense()
                process_data()
            elif choice == "3":
                cat_sum()
                process_data()
            elif choice == "4":
                budget()
                process_data()
            elif choice == "5":
                search()
                process_data()
            elif choice == "6":
                break
            else:
                print("Incorrect choice entered. Please Try Again")
                process_data()
            
            if choice in ['1', '2', '3', '4', '5', '6']:
                input(f"\n{Fore.LIGHTBLACK_EX}Press Enter to continue...")
                print("\n" * 2)


        except KeyboardInterrupt:
            print(f"\n\n{Fore.YELLOW}👋 Goodbye! Thanks for using Daily expense tracker!")
            break
        except Exception as e:
            print(f"{Fore.RED}❌ An unexpected error occurred: {str(e)}")
            log_error(f"Unexpected error in main loop: {str(e)}")

