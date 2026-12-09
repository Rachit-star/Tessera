from openpyxl import Workbook

wb = Workbook()

emp = wb.active
emp.title = "Employees"
emp.append(["employee_id", "name", "department_id", "salary", "hire_date"])
emp.append([101, "Aarav", "D1", 95000, "2023-01-15"])
emp.append([102, "Diya", "D2", 82000, "2022-07-01"])
emp.append([103, "Kabir", "D1", None, "2024-03-10"])
emp.append([104, "Meera", "D3", 76000, "2023-11-20"])
emp.append([102, "Diya", "D2", 82000, "2022-07-01"])
emp.append([105, "Rohan", "D1", "TBD", "2024-06-05"])

dept = wb.create_sheet("Departments")
dept.append(["department_id", "department_name", "location"])
dept.append(["D1", "Engineering", "Bengaluru"])
dept.append(["D2", "Marketing", "Mumbai"])
dept.append(["D3", "Finance", "Delhi"])

pay = wb.create_sheet("Payroll")
pay.append(["employee_id", "base_pay", "bonus", "total_pay"])
pay.append([101, 95000, 10000, "=B2+C2"])
pay.append([102, 82000, 5000, "=B3+C3"])
pay.append([104, 76000, 4000, "=B4+C4"])

wb.create_sheet("EmptyNotes")

wb.save("test-workbooks/employee_data.xlsx")
print("Created test-workbooks/employee_data.xlsx")