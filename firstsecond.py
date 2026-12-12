
from openpyxl import Workbook, load_workbook
import os

FILE_NAME = "students.xlsx"


# Create Excel file if it does not exist
def create_file():
    if not os.path.exists(FILE_NAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "Students"

        ws.append(["Name", "Address", "Contact Number", "Class"])

        wb.save(FILE_NAME)
        wb.close()


# Add New Student
def add():
    print("\n--- Add New Student ---")

    name = input("Enter Student Name: ")
    address = input("Enter Address: ")
    contact = input("Enter Contact Number: ")
    student_class = input("Enter Class: ")

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    ws.append([name, address, contact, student_class])

    wb.save(FILE_NAME)
    wb.close()

    print("Student added successfully!")


# Update Student
def update():
    print("\n--- Update Student ---")
    name = input("Enter Student Name: ")

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in range(2, ws.max_row + 1):
        if ws.cell(row, 1).value == name:

            ws.cell(row, 1).value = input("Enter New Name: ")
            ws.cell(row, 2).value = input("Enter New Address: ")
            ws.cell(row, 3).value = input("Enter New Contact Number: ")
            ws.cell(row, 4).value = input("Enter New Class: ")

            wb.save(FILE_NAME)
            wb.close()

            print("Student updated successfully!")
            return

    wb.close()
    print("Student not found!")


# View Students
def view():
    print("\n--- Student Details ---")

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    if ws.max_row <= 1:
        print("No student records found!")
    else:
        for row in range(2, ws.max_row + 1):
            print("----------------------")
            print("Name:", ws.cell(row, 1).value)
            print("Address:", ws.cell(row, 2).value)
            print("Contact Number:", ws.cell(row, 3).value)
            print("Class:", ws.cell(row, 4).value)

    wb.close()


# Delete Student
def delete():
    print("\n--- Delete Student ---")
    name = input("Enter Student Name: ")

    wb = load_workbook(FILE_NAME)
    ws = wb.active

    for row in range(2, ws.max_row + 1):
        if ws.cell(row, 1).value == name:

            ws.delete_rows(row, 1)

            wb.save(FILE_NAME)
            wb.close()

            print("Student deleted successfully!")
            return

    wb.close()
    print("Student not found!")


# Main Menu
def menu():
    while True:
        print("\n===== WELCOME TO STUDENT MANAGEMENT SYSTEM =====")
        print("1. Add New Student")
        print("2. Update Student")
        print("3. View Students")
        print("4. Delete Student")
        print("5. Exit")

        ch = input("Enter your choice (1 to 5): ")

        if ch == "1":
            add()

        elif ch == "2":
            update()

        elif ch == "3":
            view()

        elif ch == "4":
            delete()

        elif ch == "5":
            print("Thank you for using Student Management System!")
            break

        else:
            print("Please enter a valid choice!")


# Program starts here
create_file()
menu()
