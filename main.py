from openpyxl import Workbook, load_workbook
from fpdf import FPDF
from fpdf.enums import XPos, YPos
import os

file = "students.xlsx"

if not os.path.exists(file):
    wb = Workbook()
    sheet = wb.active
    sheet.append(["id", "name", "science", "math", "phone"])
    wb.save(file)


def add_student():
    wb = load_workbook(file)
    sheet = wb.active

    id = input("enter id: ")
    name=input("enter name: ")
    science = int(input("enter science marks: "))
    math = int(input("enter math marks: "))
    phone=input("enter phone number: ")

    sheet.append([id, name, science, math, phone])
    wb.save(file)
    print("student added")


def view_student():
    wb = load_workbook(file)
    sheet = wb.active

    id=input("enter student id: ")

    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0] == id:
            print(row)
            return row

    print("student not found")


def edit_student():
    wb = load_workbook(file)
    sheet = wb.active

    id = input("enter student id: ")

    for row in range(2, sheet.max_row + 1):
        if sheet.cell(row, 1).value == id:
            sheet.cell(row, 3).value = int(input("new science marks: "))
            sheet.cell(row, 4).value = int(input("new math marks: "))
            wb.save(file)
            print("marks updated")
            return

    print("student not found")


def result():
    student = view_student()

    if student:
        total = student[2] + student[3]
        percentage = (total / 200) * 100

        pdf = FPDF()
        pdf.add_page()
        pdf.set_font("Helvetica", size=15)

        pdf.cell(0, 10, "Student Result", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.cell(0, 10, f"Name: {student[1]}", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.cell(0, 10, f"ID: {student[0]}", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.cell(0, 10, f"Science: {student[2]}", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.cell(0, 10, f"Math: {student[3]}", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.cell(0, 10, f"Total: {total}", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.cell(0, 10, f"Percentage: {percentage:.2f}%", new_x=XPos.LMARGIN, new_y=YPos.NEXT)

        pdf.output(f"result_{student[0]}.pdf")

        print("PDF created successfully!")


while True:
    print("1. add a studntet")
    print("2. view  a student")
    print("3. edit marks")
    print("4. generate pdf")
    print("5. exit")

    choice = input("enter choice: ")

    if choice == "1":
        add_student()
    elif choice == "2":
        view_student()
    elif choice == "3":
        edit_student()
    elif choice == "4":
        result()
    elif choice == "5":
        break
    else:
        print("wrong choice")