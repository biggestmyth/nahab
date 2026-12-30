from __future__ import annotations

import csv
import html
import os
import re
import shutil
import tempfile
import uuid
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Iterable, TextIO


REQUIRED_COLUMNS = (
    "FIRST_NAME",
    "LAST_NAME",
    "NATIONAL_ID",
    "CIVIL_ID_CERT_NO",
    "BIRTH_DATE",
)

RESPONSE_COLUMNS = (
    "ReferenceId",
    "NationalCode",
    "FirstName",
    "LastName",
    "BirthDate",
    "IssueNumber",
    "Status",
    "ErrorCode",
    "ErrorDescription",
    "SourceFolder",
    "SourceFile",
    "SourcePath",
)

BIC = "SABCIRTHXXX"
REFERENCE_COUNTER_LENGTH = 8
MAX_RESPONSE_BLOCK_SIZE = 64 * 1024 * 1024
EXCEL_MAX_ROWS = 1_048_576
INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
ILLEGAL_EXCEL_CHARS = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")

ProgressCallback = Callable[[float, str, dict[str, Any]], None]


class OperationCancelled(Exception):
    """Raised when the user safely cancels a running operation."""


@dataclass(frozen=True)
class RequestConfig:
    csv_path: Path
    output_dir: Path
    chunk_size: int
    reference_prefix: str
    file_date: str
    file_name_prefix: str
    start_file_number: int


@dataclass
class RequestResult:
    created_files: list[Path] = field(default_factory=list)
    records_read: int = 0
    valid_records: int = 0
    blank_records: int = 0
    column_mismatch_records: int = 0
    incomplete_records: int = 0
    skipped_report: Path | None = None

    @property
    def skipped_records(self) -> int:
        return (
            self.blank_records
            + self.column_mismatch_records
            + self.incomplete_records
        )


@dataclass(frozen=True)
class UifConfig:
    xlsx_path: Path
    output_dir: Path
    create_date_time: str
    file_date: str
    file_number: int


@dataclass(frozen=True)
class UifResult:
    output_path: Path
    records: int
    source_sheet: str


@dataclass(frozen=True)
class ShahabWorkbookInfo:
    sheet_title: str
    header_row: int
    column_number: int


@dataclass
class FolderStats:
    files: int = 0
    responses: int = 0
    dead: int = 0
    failed: int = 0


@dataclass(frozen=True)
class FileFailure:
    path: Path
    message: str


@dataclass
class ResponseResult:
    output_path: Path
    files: int
    responses: int
    dead: int
    failed: int
    failures: list[FileFailure]
    folder_stats: dict[str, FolderStats]


def _notify(
    callback: ProgressCallback | None,
    percent: float,
    message: str,
    **details: Any,
) -> None:
    if callback:
        callback(max(0.0, min(100.0, percent)), message, details)


def _check_cancel(cancel_event: Any | None) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise OperationCancelled("Operation cancelled by user.")


def gregorian_to_jalali(gy: int, gm: int, gd: int) -> tuple[int, int, int]:
    """Convert a Gregorian date to a Jalali date."""
    cumulative_days = (0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334)

    if gy > 1600:
        jy = 979
        gy -= 1600
    else:
        jy = 0
        gy -= 621

    gy2 = gy + 1 if gm > 2 else gy
    days = (
        365 * gy
        + (gy2 + 3) // 4
        - (gy2 + 99) // 100
        + (gy2 + 399) // 400
        - 80
        + gd
        + cumulative_days[gm - 1]
    )

    jy += 33 * (days // 12053)
    days %= 12053
    jy += 4 * (days // 1461)
    days %= 1461

    if days > 365:
        jy += (days - 1) // 365
        days = (days - 1) % 365

    if days < 186:
        jm = 1 + days // 31
        jd = 1 + days % 31
    else:
        jm = 7 + (days - 186) // 30
        jd = 1 + (days - 186) % 30

    return jy, jm, jd


def default_reference_prefix(today: date | None = None) -> str:
    today = today or date.today()
    jy, jm, jd = gregorian_to_jalali(today.year, today.month, today.day)
    return f"NHFSABC{jy:04d}{jm:02d}{jd:02d}"


def default_file_date(today: date | None = None) -> str:
    return (today or date.today()).strftime("%Y%m%d")


def default_uif_file_date(today: date | None = None) -> str:
    return (today or date.today()).strftime("%Y-%m-%d")


def default_uif_create_datetime(now: datetime | None = None) -> str:
    current = now or datetime.now()
    jy, jm, jd = gregorian_to_jalali(current.year, current.month, current.day)
    return f"{jy:04d}-{jm:02d}-{jd:02d}T{current:%H:%M:%S}"


def create_uif_output_file_name(file_date: str, file_number: int) -> str:
    return f"{file_date}-{file_number:05d}.bat.rp.uif"


def create_reference_id(prefix: str, counter: int) -> str:
    return f"{prefix}{counter:0{REFERENCE_COUNTER_LENGTH}d}"


def create_output_file_name(
    file_date: str,
    file_name_prefix: str,
    file_number: int,
) -> str:
    return f"{file_date}{file_name_prefix}{file_number:04d}.bat.rp.req"


def xml_escape(value: Any) -> str:
    return html.escape(str(value), quote=True).replace("&#x27;", "&apos;")


def normalize_shahab_header(value: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(value or "").lstrip("\ufeff").strip().upper())


def _validate_xlsx_path(xlsx_path: Path | str) -> Path:
    path = Path(xlsx_path).expanduser().resolve()
    if not path.is_file():
        raise ValueError(f"Excel file not found: {path}")
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Input file must have the .xlsx extension.")
    return path


def inspect_shahab_xlsx(xlsx_path: Path | str) -> ShahabWorkbookInfo:
    path = _validate_xlsx_path(xlsx_path)
    try:
        from openpyxl import load_workbook
    except ImportError as error:
        raise RuntimeError("The openpyxl package is required to read Excel files.") from error

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if not workbook.worksheets:
            raise ValueError("No sheet was found inside the Excel file.")
        sheet = workbook.worksheets[0]
        for row_number, row in enumerate(sheet.iter_rows(), 1):
            for column_number, cell in enumerate(row, 1):
                if normalize_shahab_header(cell.value) == "SHAHABCODE":
                    return ShahabWorkbookInfo(
                        sheet_title=sheet.title,
                        header_row=row_number,
                        column_number=column_number,
                    )
    finally:
        workbook.close()
    raise ValueError("Excel must contain a 'SHAHAB_CODE' column in its first sheet.")


def _excel_identifier_text(value: Any, number_format: str = "") -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        text = str(value)
    elif isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        return str(value).strip()

    primary_format = str(number_format or "").split(";", 1)[0].strip()
    if re.fullmatch(r"0+", primary_format):
        sign = "-" if text.startswith("-") else ""
        digits = text.lstrip("-")
        return sign + digits.zfill(len(primary_format))
    return text


def _validate_uif_create_datetime(value: str) -> str:
    clean = value.strip()
    match = re.fullmatch(
        r"(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})",
        clean,
    )
    if not match:
        raise ValueError("CreateDateTime must use YYYY-MM-DDTHH:MM:SS format.")
    _year, month, day, hour, minute, second = map(int, match.groups())
    if not (
        1 <= month <= 12
        and 1 <= day <= 31
        and 0 <= hour <= 23
        and 0 <= minute <= 59
        and 0 <= second <= 59
    ):
        raise ValueError("CreateDateTime contains an invalid date or time value.")
    return clean


def validate_uif_config(config: UifConfig) -> UifConfig:
    xlsx_path = _validate_xlsx_path(config.xlsx_path)
    output_dir = Path(config.output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    if not output_dir.is_dir():
        raise ValueError(f"Output path is not a directory: {output_dir}")

    file_date = config.file_date.strip()
    try:
        datetime.strptime(file_date, "%Y-%m-%d")
    except ValueError as error:
        raise ValueError("UIF file date must use a valid YYYY-MM-DD value.") from error
    if not 0 <= int(config.file_number) <= 99_999:
        raise ValueError("UIF file number must be between 0 and 99999.")

    return UifConfig(
        xlsx_path=xlsx_path,
        output_dir=output_dir,
        create_date_time=_validate_uif_create_datetime(config.create_date_time),
        file_date=file_date,
        file_number=int(config.file_number),
    )


def generate_uif_file(
    config: UifConfig,
    progress: ProgressCallback | None = None,
    cancel_event: Any | None = None,
) -> UifResult:
    config = validate_uif_config(config)
    info = inspect_shahab_xlsx(config.xlsx_path)
    output_path = config.output_dir / create_uif_output_file_name(
        config.file_date,
        config.file_number,
    )
    if output_path.exists():
        raise FileExistsError(f"Output file already exists: {output_path}")

    try:
        from openpyxl import load_workbook
    except ImportError as error:
        raise RuntimeError("The openpyxl package is required to read Excel files.") from error

    body_descriptor, body_name = tempfile.mkstemp(
        prefix=".death-opreator-uif-",
        suffix=".part",
        dir=config.output_dir,
    )
    os.close(body_descriptor)
    body_path = Path(body_name)
    part_path = config.output_dir / f".{output_path.name}.{uuid.uuid4().hex}.part"
    workbook = None
    records = 0
    rows_seen = 0

    try:
        workbook = load_workbook(config.xlsx_path, read_only=True, data_only=True)
        sheet = workbook.worksheets[0]
        estimated_rows = max(1, (sheet.max_row or info.header_row) - info.header_row)
        with body_path.open("w", encoding="utf-8", newline="") as body:
            for row_number, row in enumerate(sheet.iter_rows(), 1):
                _check_cancel(cancel_event)
                if row_number <= info.header_row:
                    continue
                rows_seen += 1
                cell = row[info.column_number - 1] if len(row) >= info.column_number else None
                value = _excel_identifier_text(
                    cell.value if cell is not None else None,
                    cell.number_format if cell is not None else "",
                ).strip()
                if value:
                    body.write("  <Responses>\r\n")
                    body.write("    <PersonInfo>\r\n")
                    body.write(f"      <ShahabCode>{xml_escape(value)}</ShahabCode>\r\n")
                    body.write("      <Status>INVALID</Status>\r\n")
                    body.write("      <ErrorCode>206</ErrorCode>\r\n")
                    body.write("      <ErrorDescription>person is dead</ErrorDescription>\r\n")
                    body.write("    </PersonInfo>\r\n")
                    body.write("  </Responses>\r\n")
                    records += 1
                if rows_seen % 1_000 == 0:
                    _notify(
                        progress,
                        min(88.0, 5.0 + rows_seen * 83.0 / estimated_rows),
                        "Reading SHAHAB_CODE values",
                        rows_read=rows_seen,
                        records=records,
                    )

        _check_cancel(cancel_event)
        if records == 0:
            raise ValueError("No SHAHAB_CODE values were found below the header.")

        _notify(
            progress,
            92,
            "Assembling UIF XML",
            rows_read=rows_seen,
            records=records,
        )
        with part_path.open("w", encoding="utf-8", newline="") as output:
            output.write('<?xml version="1.0" encoding="utf-8"?>\r\n')
            output.write("<OfflineNahab>\r\n")
            output.write("  <Header>\r\n")
            output.write(f"    <BIC>{BIC}</BIC>\r\n")
            output.write(
                f"    <CreateDateTime>{xml_escape(config.create_date_time)}</CreateDateTime>\r\n"
            )
            output.write(f"    <RecordCount>{records}</RecordCount>\r\n")
            output.write("  </Header>\r\n")
            with body_path.open("r", encoding="utf-8", newline="") as body:
                shutil.copyfileobj(body, output, length=1024 * 1024)
            output.write("</OfflineNahab>\r\n")
            output.flush()
            os.fsync(output.fileno())
        os.replace(part_path, output_path)
        result = UifResult(output_path=output_path, records=records, source_sheet=info.sheet_title)
        _notify(
            progress,
            100,
            "UIF file created successfully",
            rows_read=rows_seen,
            records=records,
        )
        return result
    except Exception:
        part_path.unlink(missing_ok=True)
        raise
    finally:
        if workbook is not None:
            workbook.close()
        body_path.unlink(missing_ok=True)


def create_person_xml(row: dict[str, str], reference_id: str) -> str:
    return (
        "    <person "
        f'birth-date="{xml_escape(row["BIRTH_DATE"])}" '
        f'issue-number="{xml_escape(row["CIVIL_ID_CERT_NO"])}" '
        f'last-name="{xml_escape(row["LAST_NAME"])}" '
        f'name="{xml_escape(row["FIRST_NAME"])}" '
        f'national-code="{xml_escape(row["NATIONAL_ID"])}" '
        f'reference-id="{xml_escape(reference_id)}"/>'
        "\n"
    )


def normalize_headers(values: Iterable[str]) -> list[str]:
    return [str(value or "").lstrip("\ufeff").strip().upper() for value in values]


def inspect_csv_header(csv_path: Path | str) -> list[str]:
    path = Path(csv_path)
    if not path.is_file():
        raise ValueError(f"CSV file not found: {path}")

    with path.open("r", encoding="utf-8-sig", newline="") as stream:
        reader = csv.reader(stream)
        try:
            values = next(reader)
        except StopIteration as error:
            raise ValueError("CSV file is empty.") from error
        except UnicodeDecodeError as error:
            raise ValueError("CSV must be UTF-8 encoded.") from error

    headers = normalize_headers(values)
    duplicates = sorted(
        {header for header in headers if header and headers.count(header) > 1}
    )
    if duplicates:
        raise ValueError(f"Duplicate CSV headers: {', '.join(duplicates)}")

    missing = [column for column in REQUIRED_COLUMNS if column not in headers]
    if missing:
        raise ValueError(f"Missing CSV columns: {', '.join(missing)}")
    return headers


def _validate_file_component(value: str, label: str) -> str:
    clean = value.strip()
    if not clean:
        raise ValueError(f"{label} cannot be empty.")
    if clean in {".", ".."} or clean.endswith((" ", ".")):
        raise ValueError(f"{label} is not a valid Windows filename component.")
    if INVALID_FILENAME_CHARS.search(clean):
        raise ValueError(f"{label} contains a character that is invalid on Windows.")
    return clean


def validate_request_config(config: RequestConfig) -> RequestConfig:
    csv_path = Path(config.csv_path).expanduser().resolve()
    output_dir = Path(config.output_dir).expanduser().resolve()

    if not csv_path.is_file():
        raise ValueError(f"CSV file not found: {csv_path}")
    if config.chunk_size <= 0:
        raise ValueError("Chunk size must be a positive number.")
    if config.start_file_number < 0:
        raise ValueError("Start file number cannot be negative.")

    reference_prefix = config.reference_prefix.strip()
    if not reference_prefix:
        raise ValueError("Reference prefix cannot be empty.")
    if any(ord(character) < 32 for character in reference_prefix):
        raise ValueError("Reference prefix contains a control character.")

    file_date = _validate_file_component(config.file_date, "File date")
    file_name_prefix = _validate_file_component(
        config.file_name_prefix,
        "File name prefix",
    )

    output_dir.mkdir(parents=True, exist_ok=True)
    if not output_dir.is_dir():
        raise ValueError(f"Output path is not a directory: {output_dir}")

    inspect_csv_header(csv_path)
    return RequestConfig(
        csv_path=csv_path,
        output_dir=output_dir,
        chunk_size=int(config.chunk_size),
        reference_prefix=reference_prefix,
        file_date=file_date,
        file_name_prefix=file_name_prefix,
        start_file_number=int(config.start_file_number),
    )


class _SkippedRecordWriter:
    def __init__(self, output_dir: Path) -> None:
        self.output_dir = output_dir
        self.temp_path: Path | None = None
        self.stream: TextIO | None = None
        self.writer: csv.writer | None = None

    def write(self, record_number: int, reason: str) -> None:
        if self.stream is None:
            descriptor, name = tempfile.mkstemp(
                prefix=".death-proccer-skipped-",
                suffix=".part.csv",
                dir=self.output_dir,
            )
            os.close(descriptor)
            self.temp_path = Path(name)
            self.stream = self.temp_path.open(
                "w",
                encoding="utf-8-sig",
                newline="",
            )
            self.writer = csv.writer(self.stream)
            self.writer.writerow(("CSVRecord", "Reason"))
        assert self.writer is not None
        self.writer.writerow((record_number, reason))

    def finish(self) -> Path | None:
        if self.stream is None or self.temp_path is None:
            return None
        self.stream.close()
        self.stream = None
        final_path = self.output_dir / (
            f"skipped_records_{datetime.now():%Y%m%d_%H%M%S}.csv"
        )
        counter = 2
        while final_path.exists():
            final_path = self.output_dir / (
                f"skipped_records_{datetime.now():%Y%m%d_%H%M%S}_{counter}.csv"
            )
            counter += 1
        os.replace(self.temp_path, final_path)
        self.temp_path = None
        return final_path

    def discard(self) -> None:
        if self.stream is not None:
            self.stream.close()
            self.stream = None
        if self.temp_path is not None:
            self.temp_path.unlink(missing_ok=True)
            self.temp_path = None


class _RequestChunkWriter:
    def __init__(self, config: RequestConfig) -> None:
        self.config = config
        self.body_path: Path | None = None
        self.body_stream: TextIO | None = None
        self.records = 0
        self.file_index = 0
        self.created_files: list[Path] = []

    def append(self, person_xml: str) -> None:
        if self.body_stream is None:
            descriptor, name = tempfile.mkstemp(
                prefix=".death-proccer-body-",
                suffix=".part",
                dir=self.config.output_dir,
            )
            os.close(descriptor)
            self.body_path = Path(name)
            self.body_stream = self.body_path.open(
                "w",
                encoding="utf-8",
                newline="\n",
            )
        self.body_stream.write(person_xml)
        self.records += 1

    def is_full(self) -> bool:
        return self.records >= self.config.chunk_size

    def finalize(self) -> Path | None:
        if self.body_stream is None or self.body_path is None or self.records == 0:
            return None

        self.body_stream.close()
        self.body_stream = None
        file_number = self.config.start_file_number + self.file_index
        output_name = create_output_file_name(
            self.config.file_date,
            self.config.file_name_prefix,
            file_number,
        )
        output_path = self.config.output_dir / output_name
        if output_path.exists():
            raise FileExistsError(
                f"Output file already exists and was not overwritten: {output_path}"
            )

        part_path = self.config.output_dir / f".{output_name}.{uuid.uuid4().hex}.part"
        try:
            with part_path.open("x", encoding="utf-8", newline="\n") as output:
                output.write('<?xml version="1.0" encoding="UTF-8"?>\n')
                output.write("<individual-activity-level>\n")
                output.write("  <header>\n")
                output.write(f"    <bic>{BIC}</bic>\n")
                output.write(f"    <record-count>{self.records}</record-count>\n")
                output.write("  </header>\n")
                output.write("  <persons>\n")
                with self.body_path.open("r", encoding="utf-8", newline="") as body:
                    shutil.copyfileobj(body, output, length=1024 * 1024)
                output.write("  </persons>\n")
                output.write("</individual-activity-level>\n")
                output.flush()
                os.fsync(output.fileno())
            os.replace(part_path, output_path)
        except Exception:
            part_path.unlink(missing_ok=True)
            raise
        finally:
            self.body_path.unlink(missing_ok=True)
            self.body_path = None

        self.created_files.append(output_path)
        self.file_index += 1
        self.records = 0
        return output_path

    def discard_incomplete(self) -> None:
        if self.body_stream is not None:
            self.body_stream.close()
            self.body_stream = None
        if self.body_path is not None:
            self.body_path.unlink(missing_ok=True)
            self.body_path = None
        self.records = 0

    def rollback(self) -> None:
        self.discard_incomplete()
        for output_path in self.created_files:
            output_path.unlink(missing_ok=True)
        self.created_files.clear()


def generate_request_files(
    config: RequestConfig,
    progress: ProgressCallback | None = None,
    cancel_event: Any | None = None,
) -> RequestResult:
    config = validate_request_config(config)
    source_size = max(1, config.csv_path.stat().st_size)
    result = RequestResult()
    chunks = _RequestChunkWriter(config)
    skipped = _SkippedRecordWriter(config.output_dir)

    try:
        with config.csv_path.open("rb") as raw_stream:
            import io

            text_stream = io.TextIOWrapper(
                raw_stream,
                encoding="utf-8-sig",
                newline="",
            )
            reader = csv.reader(text_stream)
            try:
                headers = normalize_headers(next(reader))
            except StopIteration as error:
                raise ValueError("CSV file is empty.") from error

            header_count = len(headers)
            header_index = {name: index for index, name in enumerate(headers)}
            result.records_read = 1

            for values in reader:
                _check_cancel(cancel_event)
                result.records_read += 1

                if all(not str(value or "").strip() for value in values):
                    result.blank_records += 1
                    skipped.write(result.records_read, "Blank record")
                    continue

                if len(values) != header_count:
                    result.column_mismatch_records += 1
                    skipped.write(
                        result.records_read,
                        f"Column count is {len(values)}; expected {header_count}",
                    )
                    continue

                row = {
                    column: str(values[header_index[column]] or "").strip()
                    for column in REQUIRED_COLUMNS
                }
                missing = [column for column, value in row.items() if not value]
                if missing:
                    result.incomplete_records += 1
                    skipped.write(
                        result.records_read,
                        f"Missing values: {', '.join(missing)}",
                    )
                    continue

                reference_id = create_reference_id(
                    config.reference_prefix,
                    result.valid_records + 1,
                )
                chunks.append(create_person_xml(row, reference_id))
                result.valid_records += 1

                if chunks.is_full():
                    output_path = chunks.finalize()
                    if output_path:
                        _notify(
                            progress,
                            raw_stream.tell() * 100 / source_size,
                            f"Created {output_path.name}",
                            records_read=result.records_read,
                            valid_records=result.valid_records,
                            files=len(chunks.created_files),
                        )

                if result.records_read % 2_000 == 0:
                    _notify(
                        progress,
                        min(99.0, raw_stream.tell() * 100 / source_size),
                        "Processing CSV records",
                        records_read=result.records_read,
                        valid_records=result.valid_records,
                        skipped_records=result.skipped_records,
                        files=len(chunks.created_files),
                    )

            _check_cancel(cancel_event)
            chunks.finalize()

        if result.valid_records == 0:
            result.skipped_report = skipped.finish()
            report_hint = (
                f" Rejected rows report: {result.skipped_report}"
                if result.skipped_report
                else ""
            )
            raise ValueError(
                "No valid records were found in the CSV."
                + report_hint
            )

        result.created_files = list(chunks.created_files)
        result.skipped_report = skipped.finish()
        _notify(
            progress,
            100,
            "Request files created successfully",
            records_read=result.records_read,
            valid_records=result.valid_records,
            skipped_records=result.skipped_records,
            files=len(result.created_files),
        )
        return result
    except OperationCancelled:
        chunks.discard_incomplete()
        skipped.discard()
        raise
    except UnicodeDecodeError as error:
        chunks.rollback()
        skipped.discard()
        raise ValueError("CSV must be UTF-8 encoded.") from error
    except csv.Error as error:
        chunks.rollback()
        skipped.discard()
        raise ValueError(f"Invalid CSV near record {result.records_read}: {error}") from error
    except Exception:
        chunks.rollback()
        skipped.discard()
        raise


def natural_sort_key(value: str) -> list[Any]:
    return [
        int(part) if part.isdigit() else part.casefold()
        for part in re.split(r"(\d+)", value)
    ]


def list_res_files(directory: Path | str) -> list[Path]:
    input_dir = Path(directory).expanduser().resolve()
    if not input_dir.is_dir():
        raise ValueError(f"Response directory not found: {input_dir}")
    files = [path for path in input_dir.rglob("*") if path.is_file() and path.suffix.lower() == ".res"]
    return sorted(files, key=lambda path: natural_sort_key(str(path.relative_to(input_dir))))


def detect_text_encoding(file_path: Path) -> str:
    with file_path.open("rb") as stream:
        prefix = stream.read(3)
    if prefix.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16"
    if prefix.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    return "utf-8"


def _decode_xml_value(value: str) -> str:
    value = re.sub(r"<!\[CDATA\[([\s\S]*?)\]\]>", r"\1", value, flags=re.I)
    value = html.unescape(value)
    value = re.sub(r"<[^>]+>", "", value)
    return value.strip()


def _extract_tag(xml: str, tag_name: str) -> str:
    if not xml:
        return ""
    prefix = r"(?:[A-Za-z_][\w.-]*:)?"
    pattern = re.compile(
        rf"<{prefix}{re.escape(tag_name)}\b[^>]*>([\s\S]*?)</{prefix}{re.escape(tag_name)}\s*>",
        re.I,
    )
    match = pattern.search(xml)
    return _decode_xml_value(match.group(1)) if match else ""


def _extract_raw_tag(xml: str, tag_name: str) -> str:
    if not xml:
        return ""
    prefix = r"(?:[A-Za-z_][\w.-]*:)?"
    pattern = re.compile(
        rf"<{prefix}{re.escape(tag_name)}\b[^>]*>[\s\S]*?</{prefix}{re.escape(tag_name)}\s*>",
        re.I,
    )
    match = pattern.search(xml)
    return match.group(0) if match else ""


def get_source_folder(input_dir: Path, file_path: Path) -> str:
    relative = file_path.relative_to(input_dir)
    if len(relative.parts) > 1:
        return relative.parts[0]
    return input_dir.name


def parse_person_response(
    block: str,
    input_dir: Path,
    file_path: Path,
) -> dict[str, str] | None:
    person_block = _extract_raw_tag(block, "Person")
    response_block = block.replace(person_block, "", 1) if person_block else block

    status = _extract_tag(response_block, "Status")
    error_code = _extract_tag(response_block, "ErrorCode")
    error_description = _extract_tag(response_block, "ErrorDescription")

    is_dead = (
        status.strip().upper() == "INVALID"
        and error_code.strip() == "206"
        and error_description.strip().lower() == "person is dead"
    )
    if not is_dead:
        return None

    return {
        "ReferenceId": _extract_tag(response_block, "ReferenceId"),
        "NationalCode": _extract_tag(person_block, "NationalCode"),
        "FirstName": _extract_tag(person_block, "FirstName"),
        "LastName": _extract_tag(person_block, "LastName"),
        "BirthDate": _extract_tag(person_block, "BirthDate"),
        "IssueNumber": _extract_tag(person_block, "IssueNumber"),
        "Status": status,
        "ErrorCode": error_code,
        "ErrorDescription": error_description,
        "SourceFolder": get_source_folder(input_dir, file_path),
        "SourceFile": file_path.name,
        "SourcePath": str(file_path),
    }


def process_res_file(
    input_dir: Path,
    file_path: Path,
    on_dead_person: Callable[[dict[str, str]], None],
    progress: Callable[[float], None] | None = None,
    cancel_event: Any | None = None,
) -> tuple[int, int]:
    encoding = detect_text_encoding(file_path)
    file_size = max(1, file_path.stat().st_size)
    start_pattern = re.compile(r"<(?:[A-Za-z_][\w.-]*:)?PersonResponse\b[^>]*>", re.I)
    end_pattern = re.compile(r"</(?:[A-Za-z_][\w.-]*:)?PersonResponse\s*>", re.I)
    buffer = ""
    response_count = 0
    dead_count = 0

    with file_path.open("r", encoding=encoding, newline="") as stream:
        while True:
            _check_cancel(cancel_event)
            chunk = stream.read(64 * 1024)
            is_final = chunk == ""
            if chunk:
                buffer += chunk

            while True:
                start = start_pattern.search(buffer)
                if not start:
                    if not is_final and len(buffer) > 8192:
                        buffer = buffer[-8192:]
                    break

                if start.start() > 0:
                    buffer = buffer[start.start():]

                end = end_pattern.search(buffer)
                if not end:
                    if len(buffer) > MAX_RESPONSE_BLOCK_SIZE:
                        raise ValueError("PersonResponse element is larger than 64 MB.")
                    break

                end_index = end.end()
                response_block = buffer[:end_index]
                buffer = buffer[end_index:]
                response_count += 1
                row = parse_person_response(response_block, input_dir, file_path)
                if row is not None:
                    on_dead_person(row)
                    dead_count += 1

            if progress:
                try:
                    progress(min(1.0, stream.buffer.tell() / file_size))
                except (AttributeError, OSError):
                    pass
            if is_final:
                break

    if start_pattern.search(buffer) and not end_pattern.search(buffer):
        raise ValueError("The file ends with an incomplete PersonResponse element.")
    return response_count, dead_count


def _clean_excel_text(value: Any) -> str:
    return ILLEGAL_EXCEL_CHARS.sub("", "" if value is None else str(value))


class _ResponseWorkbook:
    def __init__(self) -> None:
        try:
            from openpyxl import Workbook
            from openpyxl.cell import WriteOnlyCell
            from openpyxl.styles import Alignment, Font, PatternFill
        except ImportError as error:
            raise RuntimeError(
                "The openpyxl package is required to create Excel files."
            ) from error

        self.WriteOnlyCell = WriteOnlyCell
        self.Alignment = Alignment
        self.Font = Font
        self.PatternFill = PatternFill
        self.workbook = Workbook(write_only=True)
        self.workbook.properties.creator = "Death Opreator"
        self.workbook.properties.title = "Nahab deceased persons report"
        self.summary_sheet = self.workbook.create_sheet("Summary")
        self.summary_sheet.sheet_view.showGridLines = False
        self.current_detail_sheet = None
        self.current_detail_rows = 0
        self.detail_sheet_count = 0

    def _header_cells(self, sheet: Any, values: Iterable[Any]) -> list[Any]:
        cells = []
        for value in values:
            cell = self.WriteOnlyCell(sheet, value=value)
            cell.font = self.Font(color="FFFFFF", bold=True)
            cell.fill = self.PatternFill("solid", fgColor="1E293B")
            cell.alignment = self.Alignment(horizontal="center", vertical="center")
            cells.append(cell)
        return cells

    def _new_detail_sheet(self) -> None:
        self._finalize_current_detail_sheet()
        self.detail_sheet_count += 1
        title = "Dead Persons" if self.detail_sheet_count == 1 else f"Dead Persons {self.detail_sheet_count}"
        sheet = self.workbook.create_sheet(title)
        sheet.freeze_panes = "A2"
        sheet.sheet_view.showGridLines = False
        widths = (22, 18, 18, 22, 14, 16, 12, 12, 24, 20, 30, 55)
        for index, width in enumerate(widths, 1):
            from openpyxl.utils import get_column_letter

            sheet.column_dimensions[get_column_letter(index)].width = width
        sheet.append(self._header_cells(sheet, RESPONSE_COLUMNS))
        self.current_detail_sheet = sheet
        self.current_detail_rows = 1

    def _finalize_current_detail_sheet(self) -> None:
        if self.current_detail_sheet is not None:
            self.current_detail_sheet.auto_filter.ref = (
                f"A1:L{self.current_detail_rows}"
            )

    def append_dead_person(self, row: dict[str, str]) -> None:
        if (
            self.current_detail_sheet is None
            or self.current_detail_rows >= EXCEL_MAX_ROWS
        ):
            self._new_detail_sheet()
        assert self.current_detail_sheet is not None

        cells = []
        for column in RESPONSE_COLUMNS:
            cell = self.WriteOnlyCell(
                self.current_detail_sheet,
                value=_clean_excel_text(row.get(column, "")),
            )
            cell.data_type = "s"
            cell.alignment = self.Alignment(vertical="top")
            if column == "NationalCode":
                cell.number_format = "@"
            cells.append(cell)
        self.current_detail_sheet.append(cells)
        self.current_detail_rows += 1

    def write_summary(
        self,
        files: int,
        responses: int,
        dead: int,
        failed: int,
        folder_stats: dict[str, FolderStats],
    ) -> None:
        sheet = self.summary_sheet
        sheet.column_dimensions["A"].width = 34
        sheet.column_dimensions["B"].width = 20
        sheet.column_dimensions["C"].width = 20
        sheet.column_dimensions["D"].width = 20
        sheet.column_dimensions["E"].width = 20
        sheet.append(self._header_cells(sheet, ("Nahab response summary", "Value")))
        for label, value in (
            ("Generated at", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("RES files", files),
            ("PersonResponse records", responses),
            ("Dead persons", dead),
            ("Failed files", failed),
        ):
            sheet.append((label, value))
        sheet.append(())
        sheet.append(
            self._header_cells(
                sheet,
                ("Source folder", "Files", "Responses", "Dead persons", "Failed"),
            )
        )
        for folder in sorted(folder_stats, key=natural_sort_key):
            stats = folder_stats[folder]
            sheet.append((folder, stats.files, stats.responses, stats.dead, stats.failed))

    def write_failures(self, failures: list[FileFailure]) -> None:
        sheet = self.workbook.create_sheet("Failed Files")
        sheet.sheet_view.showGridLines = False
        sheet.freeze_panes = "A2"
        sheet.column_dimensions["A"].width = 70
        sheet.column_dimensions["B"].width = 80
        sheet.append(self._header_cells(sheet, ("Source path", "Error")))
        for failure in failures:
            sheet.append(
                (
                    _clean_excel_text(failure.path),
                    _clean_excel_text(failure.message),
                )
            )
        sheet.auto_filter.ref = f"A1:B{max(1, len(failures) + 1)}"

    def save(self, path: Path) -> None:
        if self.current_detail_sheet is None:
            self._new_detail_sheet()
        self._finalize_current_detail_sheet()
        self.workbook.save(path)

    def close(self) -> None:
        try:
            self.workbook.close()
        except Exception:
            pass


def process_response_directory(
    input_directory: Path | str,
    output_xlsx: Path | str,
    progress: ProgressCallback | None = None,
    cancel_event: Any | None = None,
) -> ResponseResult:
    input_dir = Path(input_directory).expanduser().resolve()
    output_path = Path(output_xlsx).expanduser().resolve()
    if output_path.suffix.lower() != ".xlsx":
        output_path = output_path.with_suffix(".xlsx")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    files = list_res_files(input_dir)
    if not files:
        raise ValueError(f"No .res files found inside: {input_dir}")

    workbook = _ResponseWorkbook()
    failures: list[FileFailure] = []
    folder_stats: dict[str, FolderStats] = {}
    total_responses = 0
    total_dead = 0
    temp_output = output_path.parent / (
        f".{output_path.stem}.{uuid.uuid4().hex}.part.xlsx"
    )

    try:
        for index, file_path in enumerate(files):
            _check_cancel(cancel_event)
            folder = get_source_folder(input_dir, file_path)
            stats = folder_stats.setdefault(folder, FolderStats())
            stats.files += 1

            descriptor, spool_name = tempfile.mkstemp(
                prefix=".death-proccer-res-",
                suffix=".csv",
                dir=output_path.parent,
            )
            os.close(descriptor)
            spool_path = Path(spool_name)

            try:
                with spool_path.open("w", encoding="utf-8", newline="") as spool:
                    writer = csv.writer(spool)

                    def save_dead_person(row: dict[str, str]) -> None:
                        writer.writerow([row[column] for column in RESPONSE_COLUMNS])

                    response_count, dead_count = process_res_file(
                        input_dir,
                        file_path,
                        save_dead_person,
                        progress=lambda fraction: _notify(
                            progress,
                            ((index + fraction) / len(files)) * 92,
                            f"Processing {file_path.name}",
                            current_file=index + 1,
                            total_files=len(files),
                            responses=total_responses,
                            dead=total_dead,
                            failed=len(failures),
                        ),
                        cancel_event=cancel_event,
                    )

                _check_cancel(cancel_event)
                with spool_path.open("r", encoding="utf-8", newline="") as spool:
                    for values in csv.reader(spool):
                        row = dict(zip(RESPONSE_COLUMNS, values))
                        workbook.append_dead_person(row)

                total_responses += response_count
                total_dead += dead_count
                stats.responses += response_count
                stats.dead += dead_count
            except OperationCancelled:
                raise
            except Exception as error:
                stats.failed += 1
                failures.append(FileFailure(file_path, str(error)))
            finally:
                spool_path.unlink(missing_ok=True)

            _notify(
                progress,
                ((index + 1) / len(files)) * 92,
                f"Finished {file_path.name}",
                current_file=index + 1,
                total_files=len(files),
                responses=total_responses,
                dead=total_dead,
                failed=len(failures),
            )

        _check_cancel(cancel_event)
        _notify(progress, 94, "Creating Excel summary", dead=total_dead)
        workbook.write_summary(
            files=len(files),
            responses=total_responses,
            dead=total_dead,
            failed=len(failures),
            folder_stats=folder_stats,
        )
        workbook.write_failures(failures)
        _notify(progress, 97, "Saving Excel workbook", dead=total_dead)
        workbook.save(temp_output)
        os.replace(temp_output, output_path)
        _notify(
            progress,
            100,
            "Excel report created successfully",
            files=len(files),
            responses=total_responses,
            dead=total_dead,
            failed=len(failures),
        )
        return ResponseResult(
            output_path=output_path,
            files=len(files),
            responses=total_responses,
            dead=total_dead,
            failed=len(failures),
            failures=failures,
            folder_stats=folder_stats,
        )
    except Exception:
        temp_output.unlink(missing_ok=True)
        workbook.close()
        raise
