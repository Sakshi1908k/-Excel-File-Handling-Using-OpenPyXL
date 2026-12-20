from openpyxl import load_workbook

def question_3():

    wb = load_workbook("company_records.xlsx")
    ws = wb["Employees"]

    employee_id = int(input("Enter Employee ID: "))

    found_row = 0

    # Search employee
    for row_num in range(2, ws.max_row + 1):

        if ws.cell(row_num, 1).value == employee_id:
            found_row = row_num
            break

    if found_row == 0:
        print("Employee does not exist.")
        wb.close()
        return

    # Display employee details
    print("Employee Found:")

    for cell in ws[found_row]:
        print(cell.value, end=" | ")

    print()

    print("\n1. Update Salary")
    print("2. Update City")
    print("3. Delete Employee")

    choice = input("Enter your choice: ")

    if choice == "1":

        new_salary = float(input("Enter new salary: "))

        ws.cell(found_row, 4).value = new_salary

        print("Salary updated successfully.")

    elif choice == "2":

        new_city = input("Enter new city: ")

        ws.cell(found_row, 6).value = new_city

        print("City updated successfully.")

    elif choice == "3":

        confirm = input("Are you sure? (yes/no): ")

        if confirm.lower() == "yes":

            ws.delete_rows(found_row, 1)

            print("Employee deleted successfully.")

        else:
            print("Delete cancelled.")

    else:
        print("Invalid choice.")
        wb.close()
        return

    wb.save("updated_company_records.xlsx")

    print("Changes saved in updated_company_records.xlsx")
    print("Original file remains unchanged.")

    wb.close()
question_3()    