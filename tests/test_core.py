from __future__ import annotations

import csv
import tempfile
import threading
import unittest
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

from death_proccer.core import (
    OperationCancelled,
    RequestConfig,
    UifConfig,
    create_output_file_name,
    create_uif_output_file_name,
    default_reference_prefix,
    default_uif_create_datetime,
    default_uif_file_date,
    generate_uif_file,
    generate_request_files,
    gregorian_to_jalali,
    inspect_csv_header,
    inspect_shahab_xlsx,
    process_response_directory,
)


class DateTests(unittest.TestCase):
    def test_known_jalali_date(self) -> None:
        self.assertEqual(gregorian_to_jalali(2026, 10, 11), (1405, 7, 19))
        self.assertEqual(default_reference_prefix(date(2026, 10, 11)), "NHFSABC14050719")


class CsvValidationTests(unittest.TestCase):
    def test_accepts_bom_mixed_case_and_extra_columns(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            path = Path(temp_name) / "customers.csv"
            path.write_text(
                "first_name,LAST_NAME,National_Id,CIVIL_ID_CERT_NO,BIRTH_DATE,EXTRA\n",
                encoding="utf-8-sig",
            )
            headers = inspect_csv_header(path)
            self.assertEqual(headers[0], "FIRST_NAME")
            self.assertEqual(headers[-1], "EXTRA")

    def test_rejects_missing_and_duplicate_headers(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            missing = root / "missing.csv"
            missing.write_text("FIRST_NAME,LAST_NAME\n", encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "Missing CSV columns"):
                inspect_csv_header(missing)

            duplicate = root / "duplicate.csv"
            duplicate.write_text(
                "FIRST_NAME,FIRST_NAME,LAST_NAME,NATIONAL_ID,CIVIL_ID_CERT_NO,BIRTH_DATE\n",
                encoding="utf-8",
            )
            with self.assertRaisesRegex(ValueError, "Duplicate CSV headers"):
                inspect_csv_header(duplicate)

    def test_rejects_non_utf8_csv(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            path = Path(temp_name) / "windows-1256.csv"
            path.write_bytes(
                b"FIRST_NAME,LAST_NAME,NATIONAL_ID,CIVIL_ID_CERT_NO,BIRTH_DATE\n"
                b"\xff,Test,1,2,3\n"
            )
            with self.assertRaisesRegex(ValueError, "UTF-8"):
                inspect_csv_header(path)


class UifGenerationTests(unittest.TestCase):
    @staticmethod
    def _workbook(path: Path) -> None:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Codes"
        sheet.append(("گزارش کدهای شهاب",))
        sheet.append(("ROW", "SHAHAB_CODE", "NOTE"))
        sheet.append((1, "0012345678", "text"))
        sheet.append((2, 12345, "formatted number"))
        sheet["B4"].number_format = "0000000000"
        sheet.append((3, "A&B<9>", "escape"))
        sheet.append((4, "", "blank"))
        workbook.save(path)
        workbook.close()

    @staticmethod
    def _config(source: Path, output: Path) -> UifConfig:
        return UifConfig(
            xlsx_path=source,
            output_dir=output,
            create_date_time="1405-05-14T16:07:11",
            file_date="2026-08-05",
            file_number=10009,
        )

    def test_builds_uif_from_first_sheet_and_preserves_identifiers(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            source = root / "shahab.xlsx"
            output = root / "out"
            self._workbook(source)

            info = inspect_shahab_xlsx(source)
            self.assertEqual(info.sheet_title, "Codes")
            self.assertEqual(info.header_row, 2)
            self.assertEqual(info.column_number, 2)

            result = generate_uif_file(self._config(source, output))
            self.assertEqual(result.records, 3)
            self.assertEqual(
                result.output_path.name,
                "2026-08-05-10009.bat.rp.uif",
            )
            xml = result.output_path.read_text(encoding="utf-8")
            self.assertIn("<RecordCount>3</RecordCount>", xml)
            self.assertIn("<ShahabCode>0012345678</ShahabCode>", xml)
            self.assertIn("<ShahabCode>0000012345</ShahabCode>", xml)
            self.assertIn("<ShahabCode>A&amp;B&lt;9&gt;</ShahabCode>", xml)
            self.assertEqual(xml.count("<Status>INVALID</Status>"), 3)
            self.assertEqual(xml.count("<ErrorCode>206</ErrorCode>"), 3)
            self.assertTrue(result.output_path.read_bytes().startswith(b'<?xml version="1.0"'))
            self.assertIn(b"\r\n", result.output_path.read_bytes())

    def test_uif_defaults_and_filename_format(self) -> None:
        self.assertEqual(default_uif_file_date(date(2026, 8, 5)), "2026-08-05")
        self.assertEqual(create_uif_output_file_name("2026-08-05", 9), "2026-08-05-00009.bat.rp.uif")
        self.assertEqual(
            default_uif_create_datetime(datetime(2026, 8, 5, 16, 7, 11)),
            "1405-05-14T16:07:11",
        )

    def test_rejects_missing_header_and_does_not_overwrite(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            missing = root / "missing.xlsx"
            workbook = Workbook()
            workbook.active.append(("OTHER",))
            workbook.save(missing)
            workbook.close()
            with self.assertRaisesRegex(ValueError, "SHAHAB_CODE"):
                inspect_shahab_xlsx(missing)

            source = root / "shahab.xlsx"
            output = root / "out"
            output.mkdir()
            self._workbook(source)
            existing = output / "2026-08-05-10009.bat.rp.uif"
            existing.write_text("do not overwrite", encoding="utf-8")
            with self.assertRaises(FileExistsError):
                generate_uif_file(self._config(source, output))
            self.assertEqual(existing.read_text(encoding="utf-8"), "do not overwrite")

    def test_cancelled_uif_leaves_no_partial_file(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            source = root / "shahab.xlsx"
            output = root / "out"
            self._workbook(source)
            cancel = threading.Event()
            cancel.set()
            with self.assertRaises(OperationCancelled):
                generate_uif_file(self._config(source, output), cancel_event=cancel)
            self.assertEqual(list(output.glob("*.uif")), [])
            self.assertEqual(list(output.glob("*.part")), [])


class RequestGenerationTests(unittest.TestCase):
    @staticmethod
    def _config(source: Path, output: Path, chunk_size: int = 2) -> RequestConfig:
        return RequestConfig(
            csv_path=source,
            output_dir=output,
            chunk_size=chunk_size,
            reference_prefix="NHFSABC14050719",
            file_date="20261011",
            file_name_prefix="samanL",
            start_file_number=2001,
        )

    def test_generates_chunked_xml_and_skip_report(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            source = root / "customers.csv"
            output = root / "out"
            with source.open("w", encoding="utf-8-sig", newline="") as stream:
                writer = csv.writer(stream)
                writer.writerow(
                    (
                        "FIRST_NAME",
                        "LAST_NAME",
                        "NATIONAL_ID",
                        "CIVIL_ID_CERT_NO",
                        "BIRTH_DATE",
                    )
                )
                writer.writerow(("Ali", "A&B", "0012345678", "12", "1360/01/01"))
                writer.writerow(("Sara", 'Quoted "Name"', "0012345679", "13", "1361/02/02"))
                writer.writerow(("Reza", "Last", "0012345680", "14", "1362/03/03"))
                writer.writerow(("Missing", "National", "", "15", "1363/04/04"))
                writer.writerow(("", "", "", "", ""))

            result = generate_request_files(
                RequestConfig(
                    csv_path=source,
                    output_dir=output,
                    chunk_size=2,
                    reference_prefix="NHFSABC14050719",
                    file_date="20261011",
                    file_name_prefix="samanL",
                    start_file_number=2001,
                )
            )

            self.assertEqual(result.valid_records, 3)
            self.assertEqual(result.incomplete_records, 1)
            self.assertEqual(result.blank_records, 1)
            self.assertEqual(len(result.created_files), 2)
            self.assertIsNotNone(result.skipped_report)

            first = result.created_files[0].read_text(encoding="utf-8")
            second = result.created_files[1].read_text(encoding="utf-8")
            self.assertIn("<record-count>2</record-count>", first)
            self.assertIn("A&amp;B", first)
            self.assertIn("&quot;Name&quot;", first)
            self.assertIn('reference-id="NHFSABC1405071900000001"', first)
            self.assertIn("<record-count>1</record-count>", second)
            self.assertIn('reference-id="NHFSABC1405071900000003"', second)

    def test_rolls_back_new_files_when_later_filename_collides(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            source = root / "customers.csv"
            output = root / "out"
            output.mkdir()
            with source.open("w", encoding="utf-8", newline="") as stream:
                writer = csv.writer(stream)
                writer.writerow(
                    ("FIRST_NAME", "LAST_NAME", "NATIONAL_ID", "CIVIL_ID_CERT_NO", "BIRTH_DATE")
                )
                for index in range(3):
                    writer.writerow(("Ali", "Test", f"00{index}", "1", "1360/01/01"))

            first_name = create_output_file_name("20261011", "samanL", 2001)
            second_name = create_output_file_name("20261011", "samanL", 2002)
            existing = output / second_name
            existing.write_text("do not overwrite", encoding="utf-8")

            with self.assertRaises(FileExistsError):
                generate_request_files(self._config(source, output, chunk_size=2))

            self.assertFalse((output / first_name).exists())
            self.assertEqual(existing.read_text(encoding="utf-8"), "do not overwrite")

    def test_cancellation_leaves_no_partial_request(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            source = root / "customers.csv"
            output = root / "out"
            source.write_text(
                "FIRST_NAME,LAST_NAME,NATIONAL_ID,CIVIL_ID_CERT_NO,BIRTH_DATE\n"
                "Ali,Test,001,1,1360/01/01\n",
                encoding="utf-8",
            )
            cancel = threading.Event()
            cancel.set()
            with self.assertRaises(OperationCancelled):
                generate_request_files(
                    self._config(source, output),
                    cancel_event=cancel,
                )
            self.assertEqual(list(output.glob("*.req")), [])
            self.assertEqual(list(output.glob("*.part")), [])

    def test_rejects_csv_with_no_valid_records_and_keeps_skip_report(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            source = root / "customers.csv"
            output = root / "out"
            source.write_text(
                "FIRST_NAME,LAST_NAME,NATIONAL_ID,CIVIL_ID_CERT_NO,BIRTH_DATE\n"
                "Ali,Test,,1,1360/01/01\n",
                encoding="utf-8",
            )
            with self.assertRaisesRegex(ValueError, "No valid records"):
                generate_request_files(self._config(source, output))
            self.assertEqual(list(output.glob("*.req")), [])
            self.assertEqual(len(list(output.glob("skipped_records_*.csv"))), 1)


class ResponseProcessingTests(unittest.TestCase):
    @staticmethod
    def _response(
        reference: str,
        national_code: str,
        status: str,
        error_code: str,
        description: str,
    ) -> str:
        return f"""
        <PersonResponse>
          <ReferenceId>{reference}</ReferenceId>
          <Person>
            <NationalCode>{national_code}</NationalCode>
            <FirstName>Ali</FirstName>
            <LastName>Test</LastName>
            <BirthDate>1360/01/01</BirthDate>
            <IssueNumber>12</IssueNumber>
          </Person>
          <Status>{status}</Status>
          <ErrorCode>{error_code}</ErrorCode>
          <ErrorDescription>{description}</ErrorDescription>
        </PersonResponse>
        """

    def test_creates_excel_and_isolates_failed_files(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            responses = root / "responses"
            folder = responses / "batch1"
            folder.mkdir(parents=True)

            good_xml = (
                "<Responses>"
                + self._response("ref-1", "0012345678", "INVALID", "206", "person is dead")
                + self._response("ref-2", "0012345679", "VALID", "", "")
                + "</Responses>"
            )
            (folder / "result1.res").write_text(good_xml, encoding="utf-8")
            (folder / "broken.res").write_text(
                "<Responses><PersonResponse><ReferenceId>broken</ReferenceId>",
                encoding="utf-8",
            )
            utf16_xml = (
                "<Responses>"
                + self._response("ref-3", "0000000001", "INVALID", "206", "Person Is Dead")
                + "</Responses>"
            )
            (folder / "result2.res").write_text(utf16_xml, encoding="utf-16")

            output = root / "dead_persons.xlsx"
            result = process_response_directory(responses, output)

            self.assertEqual(result.files, 3)
            self.assertEqual(result.responses, 3)
            self.assertEqual(result.dead, 2)
            self.assertEqual(result.failed, 1)
            self.assertTrue(output.is_file())

            workbook = load_workbook(output, read_only=True, data_only=False)
            self.assertIn("Summary", workbook.sheetnames)
            self.assertIn("Dead Persons", workbook.sheetnames)
            self.assertIn("Failed Files", workbook.sheetnames)

            dead_sheet = workbook["Dead Persons"]
            rows = list(dead_sheet.iter_rows(values_only=True))
            self.assertEqual(len(rows), 3)
            self.assertEqual(rows[1][1], "0012345678")
            self.assertEqual(rows[2][1], "0000000001")

            failed_sheet = workbook["Failed Files"]
            failed_rows = list(failed_sheet.iter_rows(values_only=True))
            self.assertEqual(len(failed_rows), 2)
            self.assertIn("broken.res", failed_rows[1][0])
            workbook.close()

    def test_namespace_cdata_and_excel_formula_are_handled_as_text(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            responses = root / "responses"
            responses.mkdir()
            xml = """
            <n:Responses xmlns:n="urn:test">
              <n:PersonResponse>
                <n:ReferenceId>ref-namespace</n:ReferenceId>
                <n:Person>
                  <n:NationalCode>0000123456</n:NationalCode>
                  <n:FirstName>=2+2</n:FirstName>
                  <n:LastName>Test</n:LastName>
                  <n:BirthDate>1360/01/01</n:BirthDate>
                  <n:IssueNumber>1</n:IssueNumber>
                </n:Person>
                <n:Status>invalid</n:Status>
                <n:ErrorCode>206</n:ErrorCode>
                <n:ErrorDescription><![CDATA[Person Is Dead]]></n:ErrorDescription>
              </n:PersonResponse>
            </n:Responses>
            """
            (responses / "namespaced.res").write_text(xml, encoding="utf-8-sig")
            output = root / "report.xlsx"

            result = process_response_directory(responses, output)
            self.assertEqual(result.dead, 1)

            workbook = load_workbook(output, read_only=False, data_only=False)
            sheet = workbook["Dead Persons"]
            self.assertEqual(sheet["B2"].value, "0000123456")
            self.assertEqual(sheet["C2"].value, "=2+2")
            self.assertEqual(sheet["C2"].data_type, "s")
            workbook.close()

    def test_no_res_files_is_an_explicit_error(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            responses = root / "responses"
            responses.mkdir()
            with self.assertRaisesRegex(ValueError, "No \\.res files"):
                process_response_directory(responses, root / "report.xlsx")

    def test_cancelled_response_does_not_replace_existing_excel(self) -> None:
        with tempfile.TemporaryDirectory() as temp_name:
            root = Path(temp_name)
            responses = root / "responses"
            responses.mkdir()
            (responses / "one.res").write_text(
                "<Responses>" + self._response("ref", "001", "VALID", "", "") + "</Responses>",
                encoding="utf-8",
            )
            output = root / "report.xlsx"
            output.write_bytes(b"existing")
            cancel = threading.Event()
            cancel.set()
            with self.assertRaises(OperationCancelled):
                process_response_directory(responses, output, cancel_event=cancel)
            self.assertEqual(output.read_bytes(), b"existing")
            self.assertEqual(list(root.glob("*.part.xlsx")), [])


if __name__ == "__main__":
    unittest.main()
