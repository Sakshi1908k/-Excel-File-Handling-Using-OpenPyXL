from openpyxl import load_workbook

wb = load_workbook("company_records.xlsx")
print(wb.sheetnames)
print(wb.active)
ws=wb["Employees"]
employees=[]
total_salary=0
#Display all employee record
print("All Employees Record")
for row in ws.iter_rows(min_row=2,values_only=True):
    employees.append(row)
    print(row)
    total_salary+=row[3]

#salary greater than 45000
print("Display employees whose salary is greater than ₹45,000.")
for emp in employees:
    if emp[3] > 45000:
        print(emp)

# Display employees with more than 3 years of experience. 
print("Display employees with more than 3 years of experience. ")
for emp in employees:
    if emp[4]>3:
        print(emp)

 #  . Calculate the average salary of all employees. 
print(". Calculate the average salary of all employees. ")
avg_salary=total_salary/len(employees)
print("Average Salary:",avg_salary)

#Create a new worksheet named Employee_Report and save only
#  employees whose salary is greater than ₹45,000. 
if "Employee_Report" in wb.sheetnames:
    del wb["Employee_Report"]
report=wb.create_sheet("Employee_Report")
report.append(['Employee_ID', 'Employee_Name','Department', 'Salary', 'Experience', 'City'])
for emp in employees:
    if emp[3]>45000:
        report.append(list(emp))
wb.save("company_records.xlsx")
print("Employee report created Successfulyy ")

wb.close()
