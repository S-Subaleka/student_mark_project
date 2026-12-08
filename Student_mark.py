import os

from openpyxl import Workbook, load_workbook


class Student:
    def __init__(self, name, marks):
        if not name.strip():
            raise ValueError("Name cannot be empty.")

        marks = float(marks)  # raises ValueError for text like "abc"
        if not 0 <= marks <= 100:
            raise ValueError("Marks must be between 0 and 100.")

        self.name = name.strip()
        self.marks = marks

    def calculate_grade(self):
        if self.marks >= 90:
            return "A"
        elif self.marks >= 75:
            return "B"
        elif self.marks >= 50:
            return "C"
        else:
            return "Needs improvement"


def show_summary(students):
    if not students:
        return

    average = sum(s.marks for s in students) / len(students)
    topper = max(students, key=lambda s: s.marks)

    print(f"\nClass average: {average:.2f}")
    print(f"Topper: {topper.name} ({topper.marks} marks)")

    try:
        with open("results.txt", "w", encoding="utf-8") as file:
            for s in students:
                file.write(f"{s.name}, {s.marks}, {s.calculate_grade()}\n")
        print("Results saved to results.txt")
    except OSError as error:
        print(f"Could not save file: {error}")


def load_students():
    students = []
    try:
        sheet = load_workbook("students.xlsx").active
    except FileNotFoundError:
        return students
    except PermissionError:
        raise SystemExit("Close students.xlsx in Excel and run the program again.")

    for row in sheet.iter_rows(min_row=2, values_only=True):
        try:
            students.append(Student(str(row[0] or ""), str(row[1])))
        except ValueError as error:
            print(f"Skipped row {row}: {error}")
    return students


def save_students(students):
    book = Workbook()
    sheet = book.active
    sheet.append(["Name", "Marks", "Grade"])
    for s in students:
        sheet.append([s.name, s.marks, s.calculate_grade()])

    try:
        book.save("students.xlsx")
        print("Saved to students.xlsx")
    except PermissionError:
        print("Close students.xlsx in Excel and run the program again.")


def main():
    students = load_students()

    while True:
        name = input("Enter student name (or 'done' to finish): ")
        if name.strip().lower() == "done":
            break

        marks = input("Enter marks (0-100): ")

        try:
            students.append(Student(name, marks))
            print("Student added.\n")
        except ValueError as error:
            print(f"Invalid input: {error}\n")

    print("\n--- Results ---")
    if not students:
        print("No students added.")

    for s in students:
        print(f"{s.name}: {s.marks} marks, Grade: {s.calculate_grade()}")

    show_summary(students)
    save_students(students)


os.chdir(os.path.dirname(os.path.abspath(__file__)))  # save next to this file
main()
