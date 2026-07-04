import os
import re
from typing import List, Dict, Optional

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover - fallback when openpyxl isn't installed
    openpyxl = None
    Workbook = None
    get_column_letter = None

DATA_FILE = "students.xlsx"


def _resolve_storage_path(file_path: str) -> str:
    """Use a CSV fallback when openpyxl is unavailable."""
    if file_path.lower().endswith(".xlsx") and openpyxl is None:
        base_name, _ = os.path.splitext(file_path)
        return f"{base_name}.csv"
    return file_path


def validate_email(email: str) -> bool:
    """Validate a student email using a regular expression."""
    pattern = r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$"
    if re.fullmatch(pattern, email):
        return True
    raise ValueError("Invalid email format. Please enter a valid email address.")


def load_data(file_path: str = DATA_FILE) -> List[Dict[str, object]]:
    """Load student records from Excel if available, otherwise from CSV."""
    resolved_path = _resolve_storage_path(file_path)
    if not os.path.exists(resolved_path):
        save_data([], file_path)
        return []

    if resolved_path.lower().endswith(".xlsx") and openpyxl is not None:
        workbook = openpyxl.load_workbook(resolved_path)
        sheet = workbook.active
        headers = [cell.value for cell in sheet[1]]
        records = []
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if not any(cell is not None and str(cell).strip() != "" for cell in row):
                continue
            record = dict(zip(headers, row))
            record["age"] = int(record.get("age", 0))
            records.append(record)
        workbook.close()
        return records

    if resolved_path.lower().endswith(".csv"):
        import csv

        with open(resolved_path, "r", newline="", encoding="utf-8") as handle:
            reader = csv.DictReader(handle)
            records = []
            for row in reader:
                row["age"] = int(row.get("age", 0))
                records.append(row)
            return records

    raise FileNotFoundError("Unsupported file format. Use .xlsx or .csv.")


def save_data(students: List[Dict[str, object]], file_path: str = DATA_FILE) -> None:
    """Save student records to Excel or CSV immediately after every change."""
    resolved_path = _resolve_storage_path(file_path)
    if resolved_path.lower().endswith(".xlsx") and openpyxl is not None:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Students"
        sheet.append(["student_id", "name", "email", "age", "course"])
        for student in students:
            sheet.append([
                student.get("student_id"),
                student.get("name"),
                student.get("email"),
                student.get("age"),
                student.get("course"),
            ])
        workbook.save(resolved_path)
        workbook.close()
        return

    if resolved_path.lower().endswith(".csv"):
        import csv

        with open(resolved_path, "w", newline="", encoding="utf-8") as handle:
            writer = csv.DictWriter(handle, fieldnames=["student_id", "name", "email", "age", "course"])
            writer.writeheader()
            for student in students:
                writer.writerow(student)
        return

    raise FileNotFoundError("Unsupported file format. Use .xlsx or .csv.")


def add_student(students: List[Dict[str, object]], student: Dict[str, object], file_path: str = DATA_FILE) -> None:
    """Add a new student and save the updated list to disk."""
    if not student.get("student_id") or not student.get("name") or not student.get("email") or not student.get("age") or not student.get("course"):
        raise ValueError("All fields are required.")

    validate_email(str(student.get("email")))

    try:
        age = int(student.get("age"))
    except (TypeError, ValueError):
        raise ValueError("Age must be a valid integer.")

    if age <= 0:
        raise ValueError("Age must be greater than zero.")

    existing_ids = {s.get("student_id") for s in students}
    if student.get("student_id") in existing_ids:
        raise ValueError("Student ID already exists. Please choose a different one.")

    students.append(student)
    save_data(students, file_path)


def view_students(students: List[Dict[str, object]]) -> None:
    """Display all students in a formatted table."""
    if not students:
        print("No student records found.")
        return

    headers = ["Student ID", "Name", "Email", "Age", "Course"]
    rows = [[s.get("student_id"), s.get("name"), s.get("email"), s.get("age"), s.get("course")] for s in students]

    column_widths = [len(header) for header in headers]
    for row in rows:
        for index, value in enumerate(row):
            column_widths[index] = max(column_widths[index], len(str(value)))

    def format_row(values):
        return " | ".join(str(value).ljust(column_widths[idx]) for idx, value in enumerate(values))

    print("-" * (sum(column_widths) + 3 * len(headers) - 1))
    print(format_row(headers))
    print("-" * (sum(column_widths) + 3 * len(headers) - 1))
    for row in rows:
        print(format_row(row))
    print("-" * (sum(column_widths) + 3 * len(headers) - 1))


def search_student(students: List[Dict[str, object]], query: str) -> List[Dict[str, object]]:
    """Search for a student by ID or name."""
    query = query.strip().lower()
    return [student for student in students if query in str(student.get("student_id", "")).lower() or query in str(student.get("name", "")).lower()]


def update_student(students: List[Dict[str, object]], student_id: str, updated_fields: Dict[str, object], file_path: str = DATA_FILE) -> None:
    """Update a student's details using the student ID."""
    for student in students:
        if str(student.get("student_id")) == str(student_id):
            if "email" in updated_fields and updated_fields["email"]:
                validate_email(str(updated_fields["email"]))
                student["email"] = updated_fields["email"]
            if "name" in updated_fields and updated_fields["name"]:
                student["name"] = updated_fields["name"]
            if "age" in updated_fields and updated_fields["age"] is not None:
                try:
                    age = int(updated_fields["age"])
                except (TypeError, ValueError):
                    raise ValueError("Age must be a valid integer.")
                if age <= 0:
                    raise ValueError("Age must be greater than zero.")
                student["age"] = age
            if "course" in updated_fields and updated_fields["course"]:
                student["course"] = updated_fields["course"]
            save_data(students, file_path)
            return
    raise ValueError("Student ID not found.")


def delete_student(students: List[Dict[str, object]], student_id: str, file_path: str = DATA_FILE) -> None:
    """Delete a student by student ID and save the updated records."""
    for index, student in enumerate(students):
        if str(student.get("student_id")) == str(student_id):
            del students[index]
            save_data(students, file_path)
            return
    raise ValueError("Student ID not found.")


def display_menu() -> None:
    """Show the main menu to the user."""
    print("\nStudent Record Manager")
    print("1. Add Student")
    print("2. View Students")
    print("3. Search Student")
    print("4. Update Student")
    print("5. Delete Student")
    print("6. Exit")


def main() -> None:
    """Run the console-based student management system."""
    if not os.path.exists(DATA_FILE):
        save_data([], DATA_FILE)

    students = load_data(DATA_FILE)

    while True:
        display_menu()
        choice = input("Enter your choice: ").strip()

        try:
            if choice == "1":
                print("\nAdd Student")
                student_id = input("Student ID: ").strip()
                name = input("Name: ").strip()
                email = input("Email: ").strip()
                age = input("Age: ").strip()
                course = input("Course: ").strip()

                add_student(students, {
                    "student_id": student_id,
                    "name": name,
                    "email": email,
                    "age": age,
                    "course": course,
                }, DATA_FILE)
                print("Student added successfully.")

            elif choice == "2":
                print("\nAll Students")
                view_students(students)

            elif choice == "3":
                query = input("Enter Student ID or Name to search: ").strip()
                matches = search_student(students, query)
                if matches:
                    view_students(matches)
                else:
                    print("No matching student found.")

            elif choice == "4":
                student_id = input("Enter Student ID to update: ").strip()
                print("Leave empty to keep existing values.")
                name = input("New Name: ").strip()
                email = input("New Email: ").strip()
                age = input("New Age: ").strip()
                course = input("New Course: ").strip()

                updated_fields = {}
                if name:
                    updated_fields["name"] = name
                if email:
                    updated_fields["email"] = email
                if age:
                    updated_fields["age"] = age
                if course:
                    updated_fields["course"] = course

                update_student(students, student_id, updated_fields, DATA_FILE)
                print("Student updated successfully.")

            elif choice == "5":
                student_id = input("Enter Student ID to delete: ").strip()
                delete_student(students, student_id, DATA_FILE)
                print("Student deleted successfully.")

            elif choice == "6":
                print("Goodbye!")
                break

            else:
                print("Invalid choice. Please select a valid option.")

        except ValueError as exc:
            print(f"Error: {exc}")
        except FileNotFoundError as exc:
            print(f"File error: {exc}")
        except Exception as exc:  # pragma: no cover - unexpected runtime errors
            print(f"Unexpected error: {exc}")


if __name__ == "__main__":
    main()
