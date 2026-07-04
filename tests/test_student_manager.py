import os
import tempfile
import unittest

from main import load_data, save_data, validate_email


class StudentManagerTests(unittest.TestCase):
    def setUp(self):
        self.temp_file = os.path.join(tempfile.gettempdir(), "student_manager_test.xlsx")
        if os.path.exists(self.temp_file):
            os.remove(self.temp_file)

    def test_validate_email_accepts_valid_format(self):
        self.assertTrue(validate_email("student@example.com"))

    def test_validate_email_rejects_invalid_format(self):
        with self.assertRaisesRegex(ValueError, "Invalid email"):
            validate_email("student.example.com")

    def test_save_and_load_data(self):
        sample_students = [
            {
                "student_id": "1001",
                "name": "Alice",
                "email": "alice@example.com",
                "age": 20,
                "course": "Computer Science",
            }
        ]

        save_data(sample_students, self.temp_file)
        loaded_students = load_data(self.temp_file)

        self.assertEqual(len(loaded_students), 1)
        self.assertEqual(loaded_students[0]["student_id"], "1001")
        self.assertEqual(loaded_students[0]["name"], "Alice")


if __name__ == "__main__":
    unittest.main()
