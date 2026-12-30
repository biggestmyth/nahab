# Death Opreator 1.3 — Release Test Plan

## Scope and coverage

| Requirement | Scenario | Priority | Test type | Evidence | Status |
|---|---|---|---|---|---|
| UI-01 | CTA هر سه تب در 900×700 دیده و قابل کلیک باشد | P0 | Windows UI | `test_primary_actions_are_visible_at_minimum_window_size` | Automated |
| UI-02 | ورودی‌های اصلی اندازه قابل استفاده و داخل Window داشته باشند | P0 | Windows UI | همان تست Bounds/Height | Automated |
| REQ-01 | CSV UTF-8/BOM و Header با Case متفاوت پذیرفته شود | P0 | Unit | `CsvValidationTests` | Automated |
| REQ-02 | Header ناقص/تکراری و Encoding نامعتبر رد شود | P0 | Unit | `CsvValidationTests` | Automated |
| REQ-03 | Chunk، XML Escape، نام فایل و Reference صحیح باشد | P0 | Integration | `test_generates_chunked_xml_and_skip_report` | Automated |
| REQ-04 | Collision باعث Rollback شود و فایل موجود تغییر نکند | P0 | Integration | `test_rolls_back_new_files_when_later_filename_collides` | Automated |
| REQ-05 | Cancel فایل ناقص باقی نگذارد | P0 | Integration | دو تست Cancellation | Automated |
| REQ-06 | CSV بدون رکورد معتبر موفق گزارش نشود | P1 | Unit | `test_rejects_csv_with_no_valid_records...` | Automated |
| RES-01 | UTF-8/UTF-16 و فایل خراب هم‌زمان پردازش شوند | P0 | Integration | `test_creates_excel_and_isolates_failed_files` | Automated |
| RES-02 | Namespace و CDATA پشتیبانی شود | P1 | Integration | `test_namespace_cdata...` | Automated |
| XLSX-01 | صفر ابتدایی کد ملی حفظ شود | P0 | Workbook inspection | Response processing tests | Automated |
| XLSX-02 | مقدار شبیه Formula به‌صورت Text بماند | P0 | Security/data test | `test_namespace_cdata_and_excel_formula...` | Automated |
| E2E-01 | کل Request و Response از خود GUI تکمیل شود | P0 | Windows E2E | `test_complete_request_and_response_workflows_from_ui` | Automated |
| UIF-01 | ستون SHAHAB_CODE از اولین Sheet خوانده و UIF صحیح ساخته شود | P0 | Unit/Integration | `UifGenerationTests` | Automated |
| UIF-02 | نام خروجی الگوی YYYY-MM-DD-NNNNN.bat.rp.uif داشته باشد | P0 | Unit/UI | filename + Windows E2E assertions | Automated |
| UIF-03 | صفر ابتدایی، XML Escape، Cancel و عدم Overwrite کنترل شود | P0 | Unit | `UifGenerationTests` | Automated |
| PKG-01 | EXE از نوع PE32+ GUI x64 و قابل اجرا باشد | P0 | Build/smoke | `file`, SHA-256, Wine smoke | Release gate |
| PERF-01 | ورودی حجیم Streaming بماند | P1 | Load smoke | benchmark evidence | Release gate |
| A11Y-01 | Tab order، Focus و Keyboard shortcut درست باشد | P1 | Manual/Windows | Keyboard exploratory charter | Manual |

## Entry criteria

- Source compile شود.
- تمام تست‌های Linux سبز باشند.
- Windows Python، Tk و Dependencyهای Build آماده باشند.

## Exit criteria

- تمام تست‌های P0 خودکار روی Windows سبز باشند.
- هیچ فایل ناقص یا Overwrite ناخواسته در تست‌ها مشاهده نشود.
- CTA و تمام ورودی‌های ضروری در حداقل اندازه پنجره داخل Bounds باشند.
- EXE نهایی ساخته و حداقل ۱۵ ثانیه بدون Crash باز بماند.
- Screenshot هر سه تب بازبینی شود.
- هش SHA-256 خروجی ثبت شود.

## Manual exploratory charter

- فقط با Keyboard بین Tabها و کنترل‌ها حرکت کنید؛ Focus باید دیده شود.
- یک CSV غلط انتخاب کنید و مسیر اصلاح خطا را بررسی کنید.
- اجرای طولانی را Cancel کنید و نبود فایل `.part` را بررسی کنید.
- فایل Excel را در Microsoft Excel باز و NationalCode را کنترل کنید.
- Windows display scaling را روی 125% و 150% بررسی کنید.

## Known release constraints

- EXE امضای دیجیتال سازمانی ندارد و ممکن است SmartScreen هشدار دهد.
- تست Screen Reader و Display Scaling واقعی باید روی دستگاه مقصد انجام شود.
- فرمت Request/Response با اسکریپت‌های فعلی هم‌راستا است؛ UAT با فایل واقعی ناشناس‌شده نهاب همچنان توصیه می‌شود.

## Load-smoke evidence — 2026-12-20

| Platform | Request rows | Files | Peak Python memory | Response rows | Dead rows | Peak Python memory |
|---|---:|---:|---:|---:|---:|---:|
| Linux source | 100,000 | 4 | 4.41 MiB | 10,000 | 5,000 | 1.13 MiB |
| Windows Python/Wine | 50,000 | 5 | 3.06 MiB | 5,000 | 2,500 | 7.40 MiB |

این اعداد Benchmark قطعی سخت‌افزار مقصد نیستند؛ هدف آن‌ها اثبات رفتار Streaming و نبود رشد حافظه متناسب با کل ورودی است.

| UIF platform | SHAHAB_CODE rows | Time | Peak Python memory | Output size |
|---|---:|---:|---:|---:|
| Linux source | 100,000 | 6.251 s | 10.39 MiB | 22.51 MiB |

## Coverage evidence

- Core test coverage: **88%** with branch measurement (`coverage.py 7.17.3`).
- Windows suite: **18/18 passed**؛ شامل ۱۶ تست Core و ۲ تست UI/End-to-End.
- UI geometry test علاوه بر CTA، تمام Entryهای ضروری را در اندازه `900×700` از نظر Viewable، Bounds و حداقل ارتفاع کنترل می‌کند.
- Visual evidence: [نسخه قبل](qa-screenshots/before.png)، [تب ساخت Request](qa-screenshots/request-tab.png)، [تب پردازش پاسخ](qa-screenshots/response-tab.png)، [تب ساخت UIF](qa-screenshots/uif-tab.png).

## Final release artifact — 2026-12-20

- Artifact: `dist/Death Opreator.exe`
- Size: `18,037,334` bytes
- Format: PE32+ Windows GUI, x86-64 (`Machine=0x8664`)
- Embedded metadata: Product `Death Opreator`, Version `1.3.0`
- SHA-256: `7d6083d774745127a9d09f779a66e7b8f6c01b7eebcb30c79f5783339de49668`
- Packaged smoke: application remained open for 15 seconds under Wine/Xvfb.
- Windows automated suite: **18/18 passed** after the UIF integration.
- Final logo SHA-256: `e6a1be63059988d7d57b81a4c10e6e3bb378600c241eca643952ef5606416e07`؛ برابر با فایل تحویلی کاربر.
