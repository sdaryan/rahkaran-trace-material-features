<p align="center">
  <img src="assets/banner.webp" alt="بنر مهارت فارسی ردیابی بچ راهکاران" width="1100">
</p>

# مهارت ردیابی بچ و ویژگی مواد در راهکاران

این مهارت، فایل اکسل خام گزارش **«محاسبات بچ‌های مصرف‌شده (چندسطحی)»** راهکاران را به یک گزارش فارسی ردیابی تبدیل می‌کند. می‌توانید آن را در Pi فراخوانی کنید یا اسکریپت را مستقیماً با Python اجرا کنید. فایل ورودی تغییر نمی‌کند.

## دامنهٔ کارایی

| کار | نتیجه |
| --- | --- |
| مرور بچ‌های نهایی | در برگهٔ «خلاصه»، اطلاعات تولید، اسناد مرتبط و جمع PVC را در صورت وجود داده نشان می‌دهد. |
| ردیابی چندسطحی | برای هر جفت «کد محصول + بچ نهایی» یک برگهٔ «درخت …» می‌سازد. |
| بررسی مواد PVC | در برگهٔ «مواد PVC ادغام‌شده»، مقادیر را به تفکیک بچ نهایی، کد ماده و بچ ماده نشان می‌دهد. |
| بررسی ویژگی‌های بچ | تاریخ تولید، تاریخ انقضا، شمارهٔ کیفی، سازنده، عرضه‌کننده، رسید موقت و شمارهٔ آمادگی را، در صورت وجود در ورودی، در ستون‌های جداگانه می‌آورد. |
| گزارش انتخابی | می‌توانید برگهٔ ورودی یا یک یا چند بچ نهایی مشخص را انتخاب کنید. |

**محدودیت‌ها:** مهارت مستقیماً به راهکاران یا پایگاه داده متصل نمی‌شود و خروجی فعلی فقط `.xlsx` است؛ PDF و Word تولید نمی‌کند. دامنهٔ هر گزارش **۱ تا ۱۰۰۰ ریشه** است. ردیف‌های کاملاً یکسان در جمع هر ریشه یک بار لحاظ می‌شوند؛ اگر دو تراکنش مستقل داده‌های کاملاً یکسان داشته باشند، از هم قابل تشخیص نیستند. برای تطبیق رسمی موجودی یا مصرف، نتیجه را با اسناد منبع کنترل کنید.

## پیش‌نیازها

- **Python 3.9 یا جدیدتر**، با `openpyxl` و `XlsxWriter`.
- **Pi** فقط برای فراخوانی مهارت در گفتگو لازم است. Pi باید به فایل ورودی و Python دارای وابستگی‌ها دسترسی داشته باشد.
- فایل خام `.xlsx` صادرشده از راهکاران. فایل `rahkaran-trace/scripts/sample-template.xlsx` قالب داخلی است، نه ورودی؛ آن را کنار اسکریپت‌ها نگه دارید.

## نصب منودار با `npx skills`

برای نصب هم‌زمان کتابخانه‌های Python و مهارت در Pi، Codex، Claude Code، Cursor و ابزارهای دیگر، از [راهنمای فارسی نصب منودار](INSTALL_NPX.md) استفاده کنید.

## نصب دستی

بستهٔ پروژه را استخراج کنید و **پوشهٔ کامل `rahkaran-trace`**، شامل `SKILL.md` و `scripts/`، را به یکی از محل‌های زیر منتقل کنید:

- **برای حساب کاربری:** `~/.agents/skills/rahkaran-trace/` (در ویندوز: `%USERPROFILE%\.agents\skills\rahkaran-trace\`).
- **فقط برای یک پروژه:** `.agents/skills/rahkaran-trace/` در پوشهٔ پروژهٔ مقصد. Pi را از همان پروژه اجرا کنید.

وابستگی‌ها را در همان محیط Python که Pi استفاده می‌کند نصب کنید:

```bash
python3 -m pip install openpyxl XlsxWriter
```

در Windows می‌توانید از `py -3 -m pip install openpyxl XlsxWriter` استفاده کنید. اگر با محیط مجازی کار می‌کنید، آن را پیش از باز کردن Pi فعال کنید. سپس Pi را دوباره باز کنید یا در نشست فعال `/reload` بزنید.

## نصب با دستور

این دستورها را **از ریشهٔ بستهٔ استخراج‌شده** اجرا کنید؛ در این پوشه باید `rahkaran-trace/SKILL.md` را ببینید. دستورها نسخهٔ موجود را بازنویسی نمی‌کنند؛ برای به‌روزرسانی، ابتدا از نصب قبلی نسخهٔ پشتیبان بگیرید و آن را به خارج از پوشهٔ `skills` منتقل کنید.

**Linux / macOS:**

```bash
python3 -m pip install openpyxl XlsxWriter &&
mkdir -p "$HOME/.agents/skills" &&
if [ -e "$HOME/.agents/skills/rahkaran-trace" ]; then
  printf '%s\n' 'rahkaran-trace is already installed.'
else
  cp -R ./rahkaran-trace "$HOME/.agents/skills/"
fi
```

**Windows PowerShell — نصب کتابخانه‌ها و اسکیل با یک دستور**

ZIP را استخراج کنید و PowerShell را در پوشه‌ای باز کنید که `rahkaran-trace` داخل آن است. اگر از محیط مجازی Python استفاده می‌کنید، ابتدا آن را فعال کنید. سپس کل خط زیر را یک‌جا کپی کنید و Enter بزنید:

```powershell
& { $ErrorActionPreference = 'Stop'; if (-not (Test-Path -LiteralPath '.\rahkaran-trace\SKILL.md' -PathType Leaf)) { throw 'Run this command from the extracted project folder.' }; if ($env:VIRTUAL_ENV -or -not (Get-Command py -ErrorAction SilentlyContinue)) { python -m pip install openpyxl XlsxWriter } else { py -3 -m pip install openpyxl XlsxWriter }; if ($LASTEXITCODE -ne 0) { throw 'Python dependency installation failed.' }; $skills = Join-Path $HOME '.agents\skills'; $dest = Join-Path $skills 'rahkaran-trace'; if (Test-Path -LiteralPath $dest) { Write-Host 'Dependencies installed; existing skill was not overwritten.' } else { New-Item -ItemType Directory -Force -Path $skills | Out-Null; Copy-Item -LiteralPath '.\rahkaran-trace' -Destination $dest -Recurse; Write-Host 'Dependencies and rahkaran-trace installed.' } }
```

بعد از نصب، Pi را دوباره باز کنید یا `/reload` بزنید.

## اجرا در Pi: پرامپت‌های قابل کپی

فایل خام را همراه پرامپت پیوست کنید. اگر Pi امکان پیوست ندارد، مسیر فایل را صریحاً بدهید. نام‌های نمونهٔ بچ، برگه و فایل را با مقادیر واقعی جایگزین کنید.

**گزارش کامل برای تمام بچ‌ها**

```text
/skill:rahkaran-trace از فایل خام اکسل پیوست‌شده گزارش ردیابی همهٔ بچ‌های نهایی را بساز و فایل خروجی را تحویل بده. فایل ورودی را تغییر نده.
```

**گزارش برای چند بچ انتخابی**

```text
/skill:rahkaran-trace از فایل پیوست‌شده فقط بچ‌های نهایی BATCH-01 و BATCH-02 را گزارش کن. اگر یکی از شناسه‌ها پیدا نشد، نتیجه را حدس نزن و نام بچ پیدا‌نشده را بگو.
```

**انتخاب فایل محلی و برگهٔ مشخص**

```text
/skill:rahkaran-trace فایل ./rahkaran-export.xlsx را باز کن و فقط برگهٔ «خروجی راهکاران» را برای ساخت گزارش ردیابی استفاده کن. نتیجه را در یک فایل اکسل جدید ذخیره کن.
```

## اجرای مستقیم، بدون Pi

از ریشهٔ پروژه اجرا کنید. پوشهٔ خروجی باید از قبل وجود داشته باشد و فایل مقصد نباید موجود باشد.

```bash
python3 rahkaran-trace/scripts/trace_template.py "rahkaran-export.xlsx" -o "rahkaran-report.xlsx"
```

برای انتخاب برگه و چند بچ نهایی:

```bash
python3 rahkaran-trace/scripts/trace_template.py "rahkaran-export.xlsx" -o "rahkaran-selected.xlsx" --sheet "خروجی راهکاران" --batch "BATCH-01" --batch "BATCH-02"
```

کدهای پیش‌فرض PVC عبارت‌اند از `101121`، `10143` و `10144`. در اجرای مستقیم، برای **جایگزینی کل فهرست پیش‌فرض**، گزینهٔ `--pvc-code` را برای هر کد دلخواه تکرار کنید؛ مثلاً `--pvc-code 10143 --pvc-code 10144`.

## کنترل ورودی و رفع خطا

- **برگه پیدا نشد:** عنوان‌های `سطح`، `کد کالا`، `عنوان کالا`، `بچ`، `سند انبار` و `مقدار مصرف/تولید` باید در یک ردیف از ۳۰ ردیف اول برگه باشند. اگر چند برگه معتبر است، برگهٔ درست را مشخص کنید.
- **سطح یا مقدار نامعتبر:** ترتیب سلسله‌مراتبی فایل خام را حفظ کنید. ردیف محصول نهایی سطح `0` دارد و بچ آن نباید خالی باشد. مقدار مصرف/تولید باید عدد معتبر باشد.
- **بچ یافت نشد:** شناسهٔ بچ نهایی را دقیقاً مطابق فایل ورودی وارد کنید. ورودی و گزارش را با هم اشتباه نگیرید.
- **پیش از انتشار عمومی:** `sample-template.xlsx` نمونه‌های پرشده دارد؛ نبود دادهٔ حساس یا شناسه‌های واقعی را بررسی کنید. فایل خام سازمان را در GitHub بارگذاری نکنید.

[راهنمای تکمیلی](INSTALL.md) · [یادداشت انتشار](RELEASE_NOTES.md) · [مجوز MIT](LICENSE)
