from __future__ import annotations

import csv
import logging
import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook


WINDOWS_UI_AVAILABLE = os.name == "nt"

if WINDOWS_UI_AVAILABLE:
    import death_proccer.app as app_module


@unittest.skipUnless(WINDOWS_UI_AVAILABLE, "Windows Tk UI test")
class WindowsUiTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.config_patch = patch.object(
            app_module,
            "config_directory",
            return_value=self.root / "config",
        )
        config_dir = self.root / "config"
        config_dir.mkdir()
        self.config_patch.start()
        self.message_patches = (
            patch.object(app_module.messagebox, "askyesno", return_value=False),
            patch.object(app_module.messagebox, "showerror", return_value=None),
            patch.object(app_module.messagebox, "showinfo", return_value=None),
        )
        for item in self.message_patches:
            item.start()
        self.app = app_module.DeathOpreatorApp()
        self.app.geometry("900x700+0+0")
        self.app.update()

    def tearDown(self) -> None:
        try:
            for after_id in self.app.tk.call("after", "info"):
                self.app.after_cancel(after_id)
            self.app.destroy()
        except Exception:
            pass
        logging.shutdown()
        for handler in list(logging.getLogger().handlers):
            logging.getLogger().removeHandler(handler)
            handler.close()
        for item in reversed(self.message_patches):
            item.stop()
        self.config_patch.stop()
        self.temp.cleanup()

    def _assert_visible_inside_window(self, widget) -> None:
        self.app.update_idletasks()
        self.assertTrue(widget.winfo_viewable())
        self.assertGreaterEqual(widget.winfo_height(), 28)
        widget_bottom = widget.winfo_rooty() + widget.winfo_height()
        window_bottom = self.app.winfo_rooty() + self.app.winfo_height()
        self.assertLessEqual(widget_bottom, window_bottom)

    def _wait_for_operation(self, timeout: float = 10.0) -> None:
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            self.app.update()
            worker_alive = self.app.worker is not None and self.app.worker.is_alive()
            if not worker_alive and self.app.active_operation is None and self.app.event_queue.empty():
                return
            time.sleep(0.01)
        self.fail("UI operation did not finish before timeout")

    def test_primary_actions_are_visible_at_minimum_window_size(self) -> None:
        self.app.notebook.select(self.app.request_tab)
        self.app.update()
        for widget in (
            self.app.csv_entry,
            self.app.request_output_entry,
            self.app.chunk_box,
            self.app.reference_entry,
            self.app.file_date_entry,
            self.app.file_prefix_entry,
            self.app.start_number_entry,
            self.app.request_start_button,
        ):
            self._assert_visible_inside_window(widget)

        self.app.notebook.select(self.app.response_tab)
        self.app.update()
        self._assert_visible_inside_window(self.app.response_start_button)

        self.app.notebook.select(self.app.uif_tab)
        self.app.update()
        for widget in (
            self.app.shahab_xlsx_entry,
            self.app.uif_output_entry,
            self.app.uif_create_datetime_entry,
            self.app.uif_file_date_entry,
            self.app.uif_file_number_entry,
            self.app.uif_start_button,
        ):
            self._assert_visible_inside_window(widget)

    def test_complete_request_and_response_workflows_from_ui(self) -> None:
        source = self.root / "customers.csv"
        request_output = self.root / "request-output"
        with source.open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(
                ("FIRST_NAME", "LAST_NAME", "NATIONAL_ID", "CIVIL_ID_CERT_NO", "BIRTH_DATE")
            )
            writer.writerow(("Ali", "Test", "0012345678", "12", "1360/01/01"))
            writer.writerow(("Sara", "Test", "0012345679", "13", "1361/02/02"))

        self.app.csv_path_var.set(str(source))
        self.app.request_output_var.set(str(request_output))
        self.app.chunk_size_var.set("1")
        self.app.file_date_var.set("20261011")
        self.app.file_prefix_var.set("samanL")
        self.app.start_number_var.set("2001")
        self.app._start_request()
        self._wait_for_operation()

        self.assertEqual(len(list(request_output.glob("*.bat.rp.req"))), 2)
        self.assertEqual(float(self.app.request_progress["value"]), 100.0)
        self.assertEqual(str(self.app.request_start_button["state"]), "normal")

        responses = self.root / "responses"
        responses.mkdir()
        (responses / "result.res").write_text(
            """
            <Responses><PersonResponse>
              <ReferenceId>ref-1</ReferenceId>
              <Person><NationalCode>0012345678</NationalCode><FirstName>Ali</FirstName>
              <LastName>Test</LastName><BirthDate>1360/01/01</BirthDate><IssueNumber>12</IssueNumber></Person>
              <Status>INVALID</Status><ErrorCode>206</ErrorCode><ErrorDescription>person is dead</ErrorDescription>
            </PersonResponse></Responses>
            """,
            encoding="utf-8",
        )
        excel_output = self.root / "dead-persons.xlsx"
        self.app.response_input_var.set(str(responses))
        self.app.response_output_var.set(str(excel_output))
        self.app.notebook.select(self.app.response_tab)
        self.app._start_response()
        self._wait_for_operation()

        self.assertTrue(excel_output.is_file())
        self.assertEqual(float(self.app.response_progress["value"]), 100.0)
        self.assertEqual(str(self.app.response_start_button["state"]), "normal")

        shahab_xlsx = self.root / "shahab.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(("SHAHAB_CODE",))
        sheet.append(("0012345678",))
        sheet.append(("0098765432",))
        workbook.save(shahab_xlsx)
        workbook.close()

        uif_output = self.root / "uif-output"
        self.app.shahab_xlsx_var.set(str(shahab_xlsx))
        self.app.uif_output_var.set(str(uif_output))
        self.app.uif_create_datetime_var.set("1405-05-14T16:07:11")
        self.app.uif_file_date_var.set("2026-08-05")
        self.app.uif_file_number_var.set("10009")
        self.app.notebook.select(self.app.uif_tab)
        self.app._start_uif()
        self._wait_for_operation()

        uif_file = uif_output / "2026-08-05-10009.bat.rp.uif"
        self.assertTrue(uif_file.is_file())
        self.assertIn("<RecordCount>2</RecordCount>", uif_file.read_text(encoding="utf-8"))
        self.assertEqual(float(self.app.uif_progress["value"]), 100.0)
        self.assertEqual(str(self.app.uif_start_button["state"]), "normal")
