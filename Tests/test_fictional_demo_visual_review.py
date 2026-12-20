"""Visual review must preserve known source bytes; never claim operational acceptance."""
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from openpyxl import Workbook
from tools import review_fictional_demo_native as review


def fixture(marker=True, external=False, hidden=False):
    book = Workbook()
    book.remove(book.active)
    for name in sorted(review.REQUIRED | {review.MARKER_SHEET}):
        book.create_sheet(name)
    if marker:
        book[review.MARKER_SHEET]["A1"] = "DIOMIL_FICTIONAL_OPEN_DAY_V1"
        book[review.MARKER_SHEET]["B1"] = "NO_CLINICAL_SOURCE"
    if hidden:
        book["DAILY_INPUT"].sheet_state = "hidden"
    raw = BytesIO()
    book.save(raw)
    book.close()
    with ZipFile(raw, "a") as archive:
        archive.writestr("xl/vbaProject.bin", b"TEST ONLY, not executable VBA")
        if external:
            archive.writestr("xl/connections.xml", b"test")
    return raw.getvalue()


class ReviewTest(unittest.TestCase):
    def test_validate_fixture_and_deny_unsafe_sources(self):
        review.validate_snapshot(fixture())
        for data in (fixture(marker=False), fixture(external=True), fixture(hidden=True)):
            with self.assertRaises(RuntimeError):
                review.validate_snapshot(data)

    def test_exact_copies_and_existing_output_refused(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            data = fixture()
            for _, loc in review.INVENTORY:
                path = root / loc
                path.parent.mkdir(exist_ok=True)
                path.write_bytes(data)
            output = root / "DIOMIL_SYNTHETIC_VISUAL_REVIEW_TEST"
            evidence, copies = review.prepare(root, output)
            self.assertEqual(len(copies), 4)
            self.assertTrue(all(path.read_bytes() == data for path in copies))
            self.assertTrue((output / "READ_ME.txt").exists())
            evidence.unchanged()
            with self.assertRaises(RuntimeError):
                review.prepare(root, output)

    def test_missing_or_unmarked_input_stops_before_output(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            for _, loc in review.INVENTORY:
                path = root / loc
                path.parent.mkdir(exist_ok=True)
                path.write_bytes(fixture())
            last = root / review.INVENTORY[-1][1]
            last.write_bytes(fixture(marker=False))
            output = root / "DIOMIL_SYNTHETIC_VISUAL_REVIEW_TEST"
            with self.assertRaises(RuntimeError):
                review.prepare(root, output)
            self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
