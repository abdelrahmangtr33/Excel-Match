import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from ui.messages import friendly_error


class FriendlyErrorTests(unittest.TestCase):
    def test_missing_file_explains_what_happened_and_the_next_step(self):
        headline, hint = friendly_error(
            "FileNotFoundError: [Errno 2] No such file or directory: 'schedule.xlsx'")
        self.assertIn("مش موجود", headline)
        self.assertIn("راجع", hint)

    def test_file_open_elsewhere_is_explained_with_close_and_retry(self):
        headline, hint = friendly_error(
            "PermissionError: [Errno 13] Permission denied: 'schedule_filled.xlsx'")
        self.assertIn("مفتوح", headline)
        self.assertIn("اقفل", hint)

    def test_corrupt_or_non_excel_file_is_named_clearly(self):
        for raw in ("BadZipFile: File is not a zip file",
                    "KeyError: \"There is no item named '[Content_Types].xml' in the archive\""):
            with self.subTest(raw=raw):
                headline, hint = friendly_error(raw)
                self.assertIn("مش ملف إكسل سليم", headline)
                self.assertIn("تاني", hint)

    def test_empty_library_folder_explains_how_to_add_a_reference(self):
        headline, hint = friendly_error("SystemExit: لا توجد ملفات مكتبة في: C:\\lib")
        self.assertIn("فولدر المراجع", headline)
        self.assertIn("حط ملف إكسيل", hint)

    def test_unknown_failure_stays_honest_and_suggests_retry(self):
        headline, hint = friendly_error("ValueError: something unexpected")
        self.assertIn("غير متوقع", headline)
        self.assertIn("جرّب", hint)


if __name__ == "__main__":
    unittest.main(verbosity=2)
