from __future__ import annotations

import math
import os
import textwrap
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "output" / "pdf"
TMP_DIR = ROOT / "tmp" / "pdfs"
LOGO = ROOT / "death_proccer" / "assets" / "logo.png"
REGULAR = Path("/home/mo_hasanzadeh/.local/share/fonts/Vazirmatn-Regular.ttf")
BOLD = Path("/home/mo_hasanzadeh/.local/share/fonts/Vazirmatn-Bold.ttf")
MONO = Path("/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf")

W, H = 1240, 1754
NAVY = (30, 58, 95)
BLUE = (37, 99, 235)
INK = (15, 23, 42)
MUTED = (71, 85, 105)
PALE = (244, 247, 251)
CARD = (255, 255, 255)
GREEN = (4, 120, 87)
LIGHT_GREEN = (236, 253, 245)
LINE = (220, 227, 237)


def font(path: Path, size: int):
    return ImageFont.truetype(str(path), size)


def rtl(draw: ImageDraw.ImageDraw, text: str, xy: tuple[int, int], size: int = 25,
        fill=INK, bold: bool = False, anchor: str = "ra") -> None:
    draw.text(xy, text, font=font(BOLD if bold else REGULAR, size), fill=fill,
              anchor=anchor, direction="rtl", language="fa")


def ltr(draw: ImageDraw.ImageDraw, text: str, xy: tuple[int, int], size: int = 22,
        fill=INK, anchor: str = "la") -> None:
    draw.text(xy, text, font=font(MONO, size), fill=fill, anchor=anchor)


def wrap_rtl(text: str, width_chars: int = 70) -> list[str]:
    lines: list[str] = []
    for paragraph in text.split("\n"):
        if not paragraph:
            lines.append("")
            continue
        lines.extend(textwrap.wrap(paragraph, width=width_chars, break_long_words=False,
                                   break_on_hyphens=False) or [""])
    return lines


def paragraph(draw, text, y, size=24, width_chars=70, line_gap=12, color=INK, x=None):
    right_edge = W - 72 if x is None else x
    for line in wrap_rtl(text, width_chars):
        rtl(draw, line, (right_edge, y), size=size, fill=color)
        y += size + line_gap
    return y


def heading(draw, title, subtitle=None, page=None):
    draw.rectangle((0, 0, W, 170), fill=NAVY)
    if LOGO.exists():
        logo = Image.open(LOGO).convert("RGBA")
        logo.thumbnail((112, 112), Image.Resampling.LANCZOS)
        tile = Image.new("RGBA", (132, 132), (255, 255, 255, 255))
        tile.alpha_composite(logo, ((132 - logo.width) // 2, (132 - logo.height) // 2))
        image = Image.new("RGB", tile.size, NAVY)
        image.paste(tile.convert("RGB"), mask=tile.getchannel("A"))
        draw._image.paste(image, (56, 20))
    rtl(draw, "Death Opreator", (W - 72, 58), size=34, fill=(255, 255, 255), bold=True)
    rtl(draw, "راهنمای عملیاتی و فنی", (W - 72, 111), size=21, fill=(214, 226, 240))
    rtl(draw, title, (W - 72, 220), size=38, fill=NAVY, bold=True)
    if subtitle:
        rtl(draw, subtitle, (W - 72, 274), size=21, fill=MUTED)
    if page is not None:
        ltr(draw, f"PAGE {page} / 5", (72, H - 48), size=16, fill=MUTED)
        rtl(draw, "نسخه 1.3.0  |  2026-12-30", (W - 72, H - 48), size=16, fill=MUTED)


def card(draw, box, title, body, accent=BLUE):
    x1, y1, x2, y2 = box
    draw.rounded_rectangle(box, radius=18, fill=CARD, outline=LINE, width=2)
    draw.rectangle((x1, y1, x1 + 8, y2), fill=accent)
    rtl(draw, title, (x2 - 28, y1 + 38), size=25, bold=True)
    paragraph(draw, body, y1 + 84, size=20, width_chars=max(30, (x2 - x1) // 18), line_gap=8, x=x2 - 28)


def code_box(draw, code, y, height=126):
    draw.rounded_rectangle((72, y, W - 72, y + height), radius=14, fill=(15, 23, 42))
    for i, line in enumerate(code.splitlines()):
        ltr(draw, line, (98, y + 34 + i * 30), size=19, fill=(226, 232, 240))


def build_page(page: int) -> Image.Image:
    image = Image.new("RGB", (W, H), PALE)
    draw = ImageDraw.Draw(image)
    if page == 1:
        heading(draw, "Death Opreator در یک نگاه", "هدف محصول، سه عملیات و مرزبندی مسئولیت‌ها", page)
        card(draw, (72, 330, 1168, 555), "کار محصول چیست؟",
             "Death Opreator ابزار دسکتاپ آفلاین برای تبدیل خروجی دیتابیس به فایل‌های تبادل نهاب است. برنامه به دیتابیس یا اینترنت وصل نمی‌شود؛ کاربر ورودی را انتخاب می‌کند، خروجی را کنترل می‌کند و انتقال FTP را طبق رویه سازمان انجام می‌دهد.")
        card(draw, (72, 590, 575, 960), "سه تب عملیاتی",
             "۱. ساخت Request از CSV و تقسیم رکوردها به Chunk\n۲. پردازش پاسخ‌های RES و ساخت Excel\n۳. ساخت UIF از Excel دارای SHAHAB_CODE", accent=GREEN)
        card(draw, (665, 590, 1168, 960), "خروجی‌های اصلی",
             "فایل‌های درخواست با پسوند .bat.rp.req\nگزارش Excel با شیت‌های Summary، Dead Persons و Failed Files\nفایل UIF با ساختار OfflineNahab و پسوند .bat.rp.uif", accent=(180, 83, 9))
        draw.rounded_rectangle((72, 1020, 1168, 1370), radius=18, fill=LIGHT_GREEN, outline=(167, 243, 208), width=2)
        rtl(draw, "اصل کنترل داده", (W - 100, 1070), size=28, fill=GREEN, bold=True)
        paragraph(draw, "هر Batch باید با نام فایل، تاریخ، شماره شروع، Reference Prefix، پوشه پاسخ و نسخه برنامه قابل ردیابی باشد. فایل‌های ورودی اصلی را نگه دارید و خروجی را قبل از انتقال بازبینی کنید.", 1120, size=23, width_chars=68, color=GREEN)
    elif page == 2:
        heading(draw, "ساخت Request از CSV", "قرارداد ورودی، Chunking و نام‌گذاری فایل‌ها", page)
        rtl(draw, "پنج ستون ضروری CSV", (W - 72, 340), size=28, bold=True)
        code_box(draw, "FIRST_NAME,LAST_NAME,NATIONAL_ID,CIVIL_ID_CERT_NO,BIRTH_DATE\nAli,Ahmadi,0012345678,12,1360/01/01", 385, 115)
        y = 555
        y = paragraph(draw, "CSV باید UTF-8 یا UTF-8 with BOM و جداکننده کاما داشته باشد. Headerها نسبت به بزرگی حروف حساس نیستند، اما پنج ستون ضروری باید موجود و غیرتکراری باشند. ردیف خالی، تعداد ستون نادرست یا مقدار ضروری خالی در گزارش ردشدگان ثبت می‌شود.", y, size=23, width_chars=72)
        card(draw, (72, 800, 1168, 1080), "پارامترهای اجرایی",
             "Chunk Size تعداد افراد هر فایل است. Reference Prefix پیش‌فرض بر پایه تاریخ شمسی روز ساخته می‌شود. تاریخ فایل، Prefix نام و شماره شروع قابل تغییرند. برنامه نام فایل و اولین Reference ID را پیش‌نمایش می‌دهد.")
        rtl(draw, "نمونه نام خروجی Request", (W - 72, 1160), size=27, bold=True)
        code_box(draw, "20261230samanL2001.bat.rp.req\nReference: NHFSABC1405092900000001", 1205, 105)
        paragraph(draw, "فایل موجود بدون اجازه بازنویسی نمی‌شود. هنگام Cancel، Chunk ناقص حذف و Chunkهای کامل قبلی حفظ می‌شوند.", 1380, size=22, width_chars=70, color=MUTED)
    elif page == 3:
        heading(draw, "ساخت UIF از Excel", "تب سوم برای تبدیل کدهای شهاب به OfflineNahab", page)
        card(draw, (72, 330, 1168, 575), "ورودی و منطق خواندن",
             "برنامه اولین Sheet را به‌صورت Streaming می‌خواند و در هر ردیفی که Header برابر SHAHAB_CODE باشد شروع داده را پیدا می‌کند. مقدارهای خالی کنار گذاشته می‌شوند و ترتیب کدها حفظ می‌شود. شناسه‌ها بهتر است در Excel از ابتدا Text باشند.")
        rtl(draw, "تنظیمات قابل ویرایش", (W - 72, 650), size=28, bold=True)
        rows = [
            ("CreateDateTime", "فرمت شمسی YYYY-MM-DDTHH:MM:SS"),
            ("تاریخ نام فایل", "فرمت میلادی YYYY-MM-DD"),
            ("شماره فایل", "عدد پنج‌رقمی؛ نمونه 10009"),
        ]
        y = 710
        for label, detail in rows:
            draw.rounded_rectangle((72, y, 1168, y + 82), radius=12, fill=CARD, outline=LINE, width=2)
            rtl(draw, label, (W - 100, y + 41), size=22, bold=True)
            ltr(draw, detail, (420, y + 41), size=20, fill=MUTED, anchor="lm")
            y += 98
        rtl(draw, "ساختار خروجی", (W - 72, 1035), size=28, bold=True)
        code_box(draw, "2026-08-05-10009.bat.rp.uif\n\n<OfflineNahab>\n  <Header><BIC>SABCIRTHXXX</BIC> ...", 1090, 180)
        paragraph(draw, "برای هر کد، سه مقدار ثابت نوشته می‌شود: Status برابر INVALID، ErrorCode برابر 206 و ErrorDescription برابر person is dead. این تب برای Excel مورد تأیید عملیاتی طراحی شده است.", 1325, size=22, width_chars=70)
    elif page == 4:
        heading(draw, "پردازش پاسخ و کنترل گزارش", "RES، تشخیص قطعی فوت و Excel نهایی", page)
        card(draw, (72, 330, 575, 770), "ورودی پاسخ",
             "پوشه RES و زیرپوشه‌های آن بازگشتی خوانده می‌شوند. UTF-8، BOM و UTF-16 پشتیبانی می‌شوند. خطای یک فایل در Failed Files ثبت می‌شود و فایل‌های سالم ادامه پیدا می‌کنند.")
        card(draw, (665, 330, 1168, 770), "تشخیص فرد فوت‌شده",
             "هر سه شرط باید هم‌زمان برقرار باشند:\nStatus = INVALID\nErrorCode = 206\nErrorDescription = person is dead", accent=(180, 83, 9))
        rtl(draw, "شیت‌های Excel", (W - 72, 850), size=28, bold=True)
        y = 920
        for title, body, color in [
            ("Summary", "تعداد فایل‌ها، پاسخ‌ها، فوت‌شده‌ها و خطاها", BLUE),
            ("Dead Persons", "جزئیات ۱۲ستونه افراد فوت‌شده با حفظ صفر کد ملی", GREEN),
            ("Failed Files", "مسیر و پیام خطای هر فایل پاسخ", (180, 83, 9)),
        ]:
            draw.rounded_rectangle((72, y, 1168, y + 86), radius=12, fill=CARD, outline=LINE, width=2)
            draw.ellipse((98, y + 24, 132, y + 58), fill=color)
            ltr(draw, title, (160, y + 43), size=22, fill=INK, anchor="lm")
            rtl(draw, body, (W - 100, y + 43), size=21, fill=MUTED, anchor="rm")
            y += 105
        paragraph(draw, "پیش از استفاده، مقدار Summary را با پیام برنامه مقایسه کنید، چند NationalCode را کنترل کنید و وجود خطا در Failed Files را تعیین تکلیف کنید. Excel مقصد نباید هم‌زمان در برنامه دیگری باز باشد.", 1305, size=23, width_chars=70)
    else:
        heading(draw, "اجرای امن و چک‌لیست تحویل", "تست، امنیت، عیب‌یابی و مسیر انتشار", page)
        rtl(draw, "چک‌لیست اپراتور", (W - 72, 335), size=29, bold=True)
        checklist = [
            "CSV یا Excel ورودی با قرارداد صحیح انتخاب شده است.",
            "پوشه خروجی مخصوص همان Batch است و فضای کافی دارد.",
            "پیش‌نمایش نام فایل با تاریخ و شماره ثبت‌شده مطابقت دارد.",
            "فایل ناقص یا .part برای انتقال انتخاب نمی‌شود.",
            "Summary یا RecordCount با انتظار عملیاتی مقایسه شده است.",
            "نام نسخه، زمان اجرا و مسیر خروجی در گزارش ثبت شده است.",
        ]
        y = 400
        for item in checklist:
            draw.rounded_rectangle((72, y, 1168, y + 64), radius=10, fill=CARD, outline=LINE, width=2)
            draw.ellipse((100, y + 18, 132, y + 50), fill=GREEN)
            rtl(draw, item, (W - 100, y + 32), size=21, anchor="rm")
            y += 76
        card(draw, (72, 900, 1168, 1210), "تست و امنیت",
             "نسخه 1.3.0 با تست‌های Core، رابط ویندوز، End-to-End و Load Smoke بررسی شده است. برنامه به دیتابیس/اینترنت متصل نمی‌شود. CSV، XML و Excel حاوی داده حساس‌اند؛ فقط از مسیرها و ابزارهای سازمانی استفاده کنید.")
        draw.rounded_rectangle((72, 1270, 1168, 1455), radius=18, fill=(239, 246, 255), outline=(191, 219, 254), width=2)
        rtl(draw, "پشتیبانی", (W - 100, 1320), size=26, fill=BLUE, bold=True)
        paragraph(draw, "برای خطا، نسخه برنامه، گام‌های بازتولید، پیام دقیق و نمونه ماسک‌شده را ارائه کنید. مسیر log در Windows برابر %APPDATA%\\Death Opreator\\death-opreator.log است. EXE بدون امضای تجاری ممکن است هشدار SmartScreen نشان دهد.", 1370, size=20, width_chars=68, color=BLUE)
    return image


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    TMP_DIR.mkdir(parents=True, exist_ok=True)
    pdf_path = OUT_DIR / "Death-Opreator-Guide-FA.pdf"
    canvas_pdf = canvas.Canvas(str(pdf_path), pagesize=A4)
    for page_number in range(1, 6):
        image = build_page(page_number)
        image_path = TMP_DIR / f"page-{page_number}.png"
        image.save(image_path, optimize=True)
        canvas_pdf.drawImage(str(image_path), 0, 0, width=A4[0], height=A4[1])
        canvas_pdf.showPage()
    canvas_pdf.save()
    print(pdf_path)


if __name__ == "__main__":
    main()
