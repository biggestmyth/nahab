# Death Opreator QA Project Context

## Critical flows

1. CSV معتبر → Chunkهای Request با نام و Reference صحیح.
2. توقف/خطا/تداخل نام فایل → بدون فایل ناقص یا بازنویسی داده موجود.
3. پوشه RES → تشخیص دقیق فوت‌شده‌ها → Excel قابل اتکا.
4. GUI Windows → CTA قابل مشاهده → Progress/Cancel → نتیجه نهایی.

## Risk matrix

| ID | Risk item | Impact | Probability | Score | Zone | Required action |
|---|---|---:|---:|---:|---|---|
| R1 | CTA اصلی دیده نشود یا قابل استفاده نباشد | 4 | 4 | 16 | CRITICAL | UI automation + visual review + minimum-size test |
| R2 | Chunk/Reference/نام فایل اشتباه تولید شود | 5 | 3 | 15 | CRITICAL | Unit + integration + end-to-end workflow |
| R3 | فرد فوت‌شده اشتباه تشخیص داده یا حذف شود | 5 | 3 | 15 | CRITICAL | Positive/negative/encoding/namespace tests |
| R4 | Excel کد ملی را تغییر دهد یا داده را فرمول تلقی کند | 5 | 3 | 15 | CRITICAL | Workbook inspection + leading-zero/formula tests |
| R5 | فایل موجود بازنویسی یا فایل ناقص باقی بماند | 4 | 3 | 12 | HIGH | Collision, cancellation and atomic-write tests |
| R6 | CSV نامعتبر دیر یا مبهم رد شود | 4 | 3 | 12 | HIGH | Header, BOM, encoding, missing-value tests |
| R7 | فایل حجیم UI را قفل یا حافظه را پر کند | 4 | 3 | 12 | HIGH | Background-thread workflow + streaming load smoke |
| R8 | یک RES خراب کل گزارش را متوقف کند | 4 | 3 | 12 | HIGH | Per-file isolation and Failed Files verification |
| R9 | EXE روی Windows اجرا نشود | 4 | 2 | 8 | MEDIUM | Windows build + PE inspection + 15-second smoke |
| R10 | تنظیمات ذخیره نشوند | 2 | 2 | 4 | LOW | Initial/manual check |

## Failure mode analysis for score ≥ 10

### R1 — Primary action inaccessible

- **Trigger:** ارتفاع محدود پنجره و چیدمان عمودی بدون Action Bar ثابت.
- **Blast radius:** همه کاربران؛ مسیر اصلی محصول غیرقابل انجام می‌شود.
- **Detection:** تست `test_primary_actions_are_visible_at_minimum_window_size` و بازبینی Screenshot.
- **Current mitigation:** حداقل اندازه پنجره، نوار عملیات ثابت و تست Viewable/Bounds.
- **Gap:** Screen reader واقعی در محیط سازمانی هنوز نیازمند تست دستی است.

### R2 — Incorrect request output

- **Trigger:** شمارنده Reference، مرز Chunk، Escape XML یا تنظیم نام‌گذاری نادرست.
- **Blast radius:** Batch ردشده یا نسبت‌دادن پاسخ به مشتری اشتباه.
- **Detection:** تست محتوای XML، تعداد رکورد، نام فایل و Reference ID.
- **Current mitigation:** تولید Streaming، Escape استاندارد، Preview و تست مرز Chunk.
- **Gap:** تأیید نهایی Schema توسط محیط واقعی نهاب باید در UAT انجام شود.

### R3 — Incorrect deceased classification

- **Trigger:** Encoding متفاوت، Namespace، بزرگی/کوچکی حروف یا شرط ناقص.
- **Blast radius:** گزارش عملیاتی اشتباه درباره وضعیت حیات مشتری.
- **Detection:** UTF-8/UTF-16، Namespace/CDATA و positive/negative tests.
- **Current mitigation:** الزام هم‌زمان سه شرط و Fail isolation.
- **Gap:** Fixture واقعی و ناشناس‌شده نهاب برای Regression نهایی لازم است.

### R4 — Excel data corruption

- **Trigger:** تبدیل کد ملی به عدد یا تفسیر مقدار با `=` به‌عنوان Formula.
- **Blast radius:** تغییر شناسه مشتری یا اجرای Formula هنگام بازشدن فایل.
- **Detection:** بازکردن Workbook و بررسی Value/Data Type.
- **Current mitigation:** همه مقادیر Detail به‌صورت String و NationalCode با Format متنی.
- **Gap:** تست دستی با نسخه Excel سازمان مقصد.

### R5 — Overwrite/partial files

- **Trigger:** نام تکراری، Cancel یا Exception در میانه نوشتن.
- **Blast radius:** از دست‌رفتن فایل قبلی یا ارسال Request ناقص.
- **Detection:** Collision rollback، pre-cancel و temp-file assertions.
- **Current mitigation:** فایل `.part`، `os.replace` اتمیک و عدم Overwrite Request.
- **Gap:** تست قطع برق واقعی خارج از محدوده تست خودکار است.

### R6 — Invalid input accepted

- **Trigger:** Header ناقص/تکراری، Encoding غیر UTF-8 یا CSV بدون رکورد معتبر.
- **Blast radius:** خروجی ناقص یا اجرای ظاهراً موفق بدون فایل مفید.
- **Detection:** مجموعه تست قرارداد CSV و zero-valid-record.
- **Current mitigation:** Validation قبل از Worker و گزارش ردیف‌های ردشده.
- **Gap:** CSVهای Exportشده از تمام نسخه‌های ابزار دیتابیس در UAT نمونه‌برداری شوند.

### R7 — Large-file resource exhaustion

- **Trigger:** Chunk یک‌میلیونی یا RES بسیار بزرگ.
- **Blast radius:** کندی/Crash سیستم کاربر و توقف عملیات.
- **Detection:** Streaming load smoke، Progress و UI worker test.
- **Current mitigation:** Spool روی Disk، خواندن بلوکی و Thread پس‌زمینه.
- **Gap:** Benchmark یک‌میلیون رکورد روی سخت‌افزار مقصد ثبت شود.

### R8 — One corrupt response stops all output

- **Trigger:** XML ناقص، Encoding نامعتبر یا PersonResponse بیش از حد مجاز.
- **Blast radius:** از دست‌رفتن گزارش تمام Batchها به‌خاطر یک فایل.
- **Detection:** Fixture فایل خراب کنار فایل‌های سالم.
- **Current mitigation:** Spool مستقل هر فایل و Sheet مخصوص Failed Files.
- **Gap:** Alert بیرونی برای Failed Files فعلاً وجود ندارد.

## Reassessment

- بعد از هر Incident حداکثر طی ۴۸ ساعت.
- با هر تغییر فرمت CSV/RES یا قواعد تشخیص نهاب.
- با هر تغییر عمده UI یا نسخه Python/PyInstaller.
- حداقل هر سه ماه یک‌بار.
