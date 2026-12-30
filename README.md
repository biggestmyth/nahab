# Death Opreator

ابزار دسکتاپ ویندوز برای ساخت فایل‌های درخواست نهاب از CSV و استخراج افراد فوت‌شده از فایل‌های پاسخ RES.

نسخه فعلی: **1.3.0**

## قابلیت‌ها

- انتخاب CSV با Encoding برابر UTF-8 و جداکنندهٔ کاما
- کنترل پنج ستون `FIRST_NAME`، `LAST_NAME`، `NATIONAL_ID`، `CIVIL_ID_CERT_NO` و `BIRTH_DATE`
- تعیین اندازه Chunk، پوشه خروجی، Reference Prefix و تنظیمات نام فایل
- تولید خودکار Reference Prefix براساس تاریخ شمسی روز
- تولید فایل‌های XML بدون نگهداری کل Chunk در حافظه
- توقف امن و حذف فایل ناقص
- پردازش بازگشتی تمام فایل‌های `.res`
- پشتیبانی از UTF-8 و UTF-16 در پاسخ‌ها
- تولید Excel با شیت‌های `Summary`، `Dead Persons` و `Failed Files`
- حفظ صفر ابتدایی کد ملی به‌صورت Text
- تقسیم خودکار افراد فوت‌شده بین چند Sheet در صورت عبور از محدودیت ردیف Excel
- ذخیره آخرین پوشه‌ها و تنظیمات کاربر
- تبدیل اولین Sheet فایل Excel دارای ستون `SHAHAB_CODE` به XML نوع `OfflineNahab`
- ساخت فایل UIF با الگوی `YYYY-MM-DD-NNNNN.bat.rp.uif`
- حفظ صفر ابتدایی کد شهاب متنی یا عددی با قالب صفرگذاری Excel
- نوار عملیات ثابت با دکمه شروع همیشه قابل مشاهده
- میانبر `Ctrl+Enter` برای شروع عملیات فعال و `Esc` برای توقف امن
- اعتبارسنجی نزدیک به ورودی و Focus قابل مشاهده برای کار با Keyboard

## اجرای نسخه Python

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python -m death_proccer.app
```

## ساخت EXE روی Windows

فایل `build-windows.bat` را اجرا کنید. خروجی در مسیر زیر ساخته می‌شود:

```text
dist\Death Opreator.exe
```

نسخه EXE به Python نصب‌شده روی سیستم مقصد نیاز ندارد.

## تست و مستندات کیفیت

- [راهنمای PDF پنج‌صفحه‌ای](output/pdf/Death-Opreator-Guide-FA.pdf)
- [راهنمای جامع فارسی ۱۵صفحه‌ای](docs/Death-Opreator-Manual-FA.md)
- [User story map](docs/user-story-map.md)
- [QA risk matrix](.agents/qa-project-context.md)
- [Release test plan](docs/release-test-plan.md)

اجرای تست‌ها:

```bash
python -m unittest discover -v
```

## قرارداد CSV

- Encoding: UTF-8 یا UTF-8 with BOM
- Separator: comma
- Headerها نسبت به بزرگی و کوچکی حروف حساس نیستند.
- رکورد خالی، دارای تعداد ستون اشتباه یا مقدار ضروری خالی رد می‌شود.
- گزارش ردیف‌های ردشده در پوشه خروجی ذخیره می‌شود.

## منطق تشخیص فرد فوت‌شده

هر سه شرط زیر باید برقرار باشند:

```text
Status = INVALID
ErrorCode = 206
ErrorDescription = person is dead
```

## ساخت فایل UIF از کد شهاب

در تب سوم، فایل `.xlsx` دارای ستون `SHAHAB_CODE` را انتخاب کنید. برنامه اولین Sheet را می‌خواند، سلول‌های خالی را رد می‌کند و برای تمام کدها ساختار `OfflineNahab` با وضعیت `INVALID`، کد `206` و توضیح `person is dead` می‌سازد.

نام خروجی از تاریخ میلادی و شماره پنج‌رقمی تشکیل می‌شود:

```text
2026-08-05-10009.bat.rp.uif
```
