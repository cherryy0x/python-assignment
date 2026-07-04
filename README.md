# Student Record Manager

A beginner-friendly Python console application for managing student records.

## Features
- Add, view, search, update, and delete student records
- Validate email addresses using Python regular expressions
- Store data permanently in a local Excel file (`students.xlsx`) when available
- Fall back to CSV automatically if Excel support is unavailable
- Handle invalid input and runtime errors with clear messages

## Project Structure
- `main.py` – Main application logic
- `tests/` – Basic unit tests
- `students.xlsx` – Data file created automatically on first run

## Required Libraries
Install the optional Excel library if you want to use `.xlsx` storage:

```bash
pip install openpyxl
```

## How to Run
```bash
python main.py
```

## Sample Input/Output
```text
Student Record Manager
1. Add Student
2. View Students
3. Search Student
4. Update Student
5. Delete Student
6. Exit
```

Example add flow:
```text
Enter your choice: 1
Student ID: 101
Name: Alice Johnson
Email: alice@example.com
Age: 20
Course: Computer Science
Student added successfully.
```
