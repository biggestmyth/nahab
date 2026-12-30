from __future__ import annotations

import argparse
import csv
import json
import math
import tempfile
import time
import tracemalloc
from pathlib import Path

from openpyxl import Workbook

from death_proccer.core import (
    RequestConfig,
    UifConfig,
    generate_request_files,
    generate_uif_file,
    process_response_directory,
)


def request_load(rows: int, chunk_size: int) -> dict[str, float | int]:
    with tempfile.TemporaryDirectory() as temp_name:
        root = Path(temp_name)
        source = root / "customers.csv"
        output = root / "request-output"
        with source.open("w", encoding="utf-8", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerow(
                ("FIRST_NAME", "LAST_NAME", "NATIONAL_ID", "CIVIL_ID_CERT_NO", "BIRTH_DATE")
            )
            for index in range(rows):
                writer.writerow(("Ali", "Load", f"{index:010d}", "1", "1360/01/01"))

        tracemalloc.start()
        started = time.perf_counter()
        result = generate_request_files(
            RequestConfig(
                csv_path=source,
                output_dir=output,
                chunk_size=chunk_size,
                reference_prefix="NHFSABC14050824",
                file_date="20261115",
                file_name_prefix="samanL",
                start_file_number=2001,
            )
        )
        elapsed = time.perf_counter() - started
        _, peak = tracemalloc.get_traced_memory()
        tracemalloc.stop()

        expected_files = math.ceil(rows / chunk_size)
        assert result.valid_records == rows
        assert len(result.created_files) == expected_files
        return {
            "rows": rows,
            "chunk_size": chunk_size,
            "files": len(result.created_files),
            "seconds": round(elapsed, 3),
            "peak_python_mib": round(peak / 1024 / 1024, 2),
        }


def response_load(rows: int) -> dict[str, float | int]:
    with tempfile.TemporaryDirectory() as temp_name:
        root = Path(temp_name)
        responses = root / "responses"
        responses.mkdir()
        source = responses / "load.res"
        with source.open("w", encoding="utf-8", newline="\n") as stream:
            stream.write("<Responses>\n")
            for index in range(rows):
                is_dead = index % 2 == 0
                status = "INVALID" if is_dead else "VALID"
                error_code = "206" if is_dead else ""
                description = "person is dead" if is_dead else ""
                stream.write(
                    "<PersonResponse>"
                    f"<ReferenceId>ref-{index}</ReferenceId>"
                    "<Person>"
                    f"<NationalCode>{index:010d}</NationalCode>"
                    "<FirstName>Ali</FirstName><LastName>Load</LastName>"
                    "<BirthDate>1360/01/01</BirthDate><IssueNumber>1</IssueNumber>"
                    "</Person>"
                    f"<Status>{status}</Status><ErrorCode>{error_code}</ErrorCode>"
                    f"<ErrorDescription>{description}</ErrorDescription>"
                    "</PersonResponse>\n"
                )
            stream.write("</Responses>\n")

        output = root / "report.xlsx"
        tracemalloc.start()
        started = time.perf_counter()
        result = process_response_directory(responses, output)
        elapsed = time.perf_counter() - started
        _, peak = tracemalloc.get_traced_memory()
        tracemalloc.stop()

        assert result.responses == rows
        assert result.dead == (rows + 1) // 2
        assert output.is_file()
        return {
            "responses": rows,
            "dead": result.dead,
            "seconds": round(elapsed, 3),
            "peak_python_mib": round(peak / 1024 / 1024, 2),
            "xlsx_mib": round(output.stat().st_size / 1024 / 1024, 2),
        }


def uif_load(rows: int) -> dict[str, float | int]:
    with tempfile.TemporaryDirectory() as temp_name:
        root = Path(temp_name)
        source = root / "shahab.xlsx"
        output = root / "uif-output"
        workbook = Workbook(write_only=True)
        sheet = workbook.create_sheet("Codes")
        sheet.append(("SHAHAB_CODE",))
        for index in range(rows):
            sheet.append((f"{index:010d}",))
        workbook.save(source)
        workbook.close()

        tracemalloc.start()
        started = time.perf_counter()
        result = generate_uif_file(
            UifConfig(
                xlsx_path=source,
                output_dir=output,
                create_date_time="1405-09-29T12:00:00",
                file_date="2026-12-20",
                file_number=10009,
            )
        )
        elapsed = time.perf_counter() - started
        _, peak = tracemalloc.get_traced_memory()
        tracemalloc.stop()

        assert result.records == rows
        assert result.output_path.name == "2026-12-20-10009.bat.rp.uif"
        return {
            "rows": rows,
            "seconds": round(elapsed, 3),
            "peak_python_mib": round(peak / 1024 / 1024, 2),
            "uif_mib": round(result.output_path.stat().st_size / 1024 / 1024, 2),
        }


def main() -> None:
    parser = argparse.ArgumentParser(description="Death Opreator streaming load smoke")
    parser.add_argument("--request-rows", type=int, default=100_000)
    parser.add_argument("--chunk-size", type=int, default=25_000)
    parser.add_argument("--response-rows", type=int, default=10_000)
    parser.add_argument("--uif-rows", type=int, default=100_000)
    args = parser.parse_args()
    evidence = {
        "request": request_load(args.request_rows, args.chunk_size),
        "response": response_load(args.response_rows),
        "uif": uif_load(args.uif_rows),
    }
    print(json.dumps(evidence, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
