# مهارت ردیابی بچ و ویژگی مواد در راهکاران

![بنر مهارت فارسی ردیابی بچ راهکاران](./assets/banner.webp)

`rahkaran-trace` فایل اکسل خام گزارش **«محاسبات بچ‌های مصرف‌شده (چندسطحی)»** راهکاران را به یک گزارش فارسی ردیابی تبدیل می‌کند. فایل ورودی تغییر نمی‌کند. می‌توانید مهارت را در یک دستیار سازگار فراخوانی کنید یا اسکریپت را مستقیماً با Python اجرا کنید.

**طراحی مهارت توسط [سیاوش کردی داریان](https://github.com/sdaryan)**\
**بهینه‌شده برای کلاد و چت‌جی‌پی‌تی**

اگر نخستین بار از مهارت استفاده می‌کنید، از [راهنمای نصب](#راهنمای-نصب) شروع کنید. برای امتحان کردن مهارت بدون فایل سازمانی، از [آزمون با دادهٔ ساختگی](#آزمون-با-دادهٔ-ساختگی) استفاده کنید.

## امکانات

| کار | نتیجه |
| --- | --- |
| مرور بچ‌های نهایی | در برگهٔ «خلاصه»، اطلاعات تولید، اسناد مرتبط و جمع PVC را در صورت وجود داده نشان می‌دهد. |
| ردیابی چندسطحی | برای هر جفت «کد محصول + بچ نهایی» یک برگهٔ «درخت …» می‌سازد. |
| بررسی مواد PVC | در برگهٔ «مواد PVC ادغام‌شده»، مقادیر را به تفکیک بچ نهایی، کد ماده و بچ ماده نشان می‌دهد. |
| بررسی ویژگی‌های بچ | تاریخ تولید، تاریخ انقضا، شمارهٔ کیفی، سازنده، عرضه‌کننده، رسید موقت و شمارهٔ آمادگی را، در صورت وجود در ورودی، در ستون‌های جداگانه می‌آورد. |
| گزارش انتخابی | می‌توانید برگهٔ ورودی یا یک یا چند بچ نهایی مشخص را انتخاب کنید. |

**محدودیت‌ها:** مهارت مستقیماً به راهکاران یا پایگاه داده متصل نمی‌شود و خروجی فعلی فقط `.xlsx` است؛ PDF و Word تولید نمی‌کند. دامنهٔ هر گزارش **۱ تا ۱۰۰۰ ریشه** است. ردیف‌های کاملاً یکسان در جمع هر ریشه یک بار لحاظ می‌شوند؛ اگر دو تراکنش مستقل داده‌های کاملاً یکسان داشته باشند، از هم قابل تشخیص نیستند. برای تطبیق رسمی موجودی یا مصرف، نتیجه را با اسناد منبع کنترل کنید.

## شروع سریع

پس از نصب، فایل اکسل خام را به دستیار بدهید و بخواهید: «از این فایل گزارش ردیابی همهٔ بچ‌های نهایی را بساز. نتیجه را در یک فایل اکسل جداگانه تحویل بده و فایل ورودی را تغییر نده.» دستیار باید به فایل ورودی و محیط Python محلی دسترسی داشته باشد؛ نصب مهارت در Claude Code با بارگذاری آن در رابط وب Claude یا ChatGPT یکی نیست.

## راهنمای نصب

### پیش‌نیازها

- **Python 3.9 یا جدیدتر** همراه `pip`. مهارت به `openpyxl` و `XlsxWriter` نیاز دارد.
- **فقط برای روش `npx`:** Node.js **22.20 یا جدیدتر** به‌همراه `npm` و `npx`، و اینترنت برای دریافت CLI و کتابخانه‌ها. ابزار مقصد، مانند Pi یا Claude Code، باید از قبل نصب باشد. برای اجرای مستقیم اسکریپت نیازی به Node.js یا دستیار هوش مصنوعی نیست.
- فایل خام `.xlsx` صادرشده از راهکاران. `sample-template.xlsx` قالب داخلی است، نه فایل ورودی؛ آن را در پوشهٔ `rahkaran-trace/scripts/` نگه دارید.
- کل ZIP را استخراج کنید و ترمینال را در پوشه‌ای باز کنید که `install_skills.py` و پوشهٔ `rahkaran-trace/` کنار هم هستند. برای کنترل نصب ابزارها، `node --version`، `npx --version` و `python3 --version` را بزنید؛ در ویندوز برای Python می‌توانید از `py -3 --version` استفاده کنید.

### روش اول: نصب منودار با npx skills

نصب‌کننده ابتدا کتابخانه‌ها را در همان Python که با آن اجرا شده نصب می‌کند، سپس اسکیل را **از داخل ZIP استخراج‌شده** با `npx skills` نصب می‌کند. لازم نیست مخزن پروژه را کلون کنید یا مهارت را از GitHub دریافت کنید.

**Windows PowerShell**

```powershell
if ($env:VIRTUAL_ENV -or -not (Get-Command py -ErrorAction SilentlyContinue)) { python .\install_skills.py } else { py -3 .\install_skills.py }
```

**Linux / macOS**

```bash
python3 ./install_skills.py
```

یک یا چند شماره وارد کنید؛ مثلاً `1 3` برای Pi و Claude Code. سپس با `Y` یا «بله» تأیید کنید. نصب در سطح حساب کاربری است و ممکن است نسخهٔ قبلی همین مهارت را جایگزین کند. بعد از نصب، ابزار را دوباره باز کنید؛ در Pi می‌توانید `/reload` بزنید.

| شماره | ابزار | شناسه برای `--agent` |
| --- | --- | --- |
| ۱ | Pi | `pi` |
| ۲ | OpenAI Codex | `codex` |
| ۳ | Claude Code | `claude-code` |
| ۴ | Cursor | `cursor` |
| ۵ | Gemini CLI | `gemini-cli` |
| ۶ | GitHub Copilot | `github-copilot` |
| ۷ | OpenCode | `opencode` |
| ۸ | Windsurf | `windsurf` |

### روش دوم: نصب مستقیم با npx، بدون منو

از ریشهٔ بستهٔ استخراج‌شده اجرا کنید. `--agent` مقصد را مشخص می‌کند؛ برای یک ابزار، فقط شناسهٔ همان ابزار را بنویسید. `--global` یعنی نصب برای حساب کاربری و `--copy` یعنی کپی فایل‌ها، نه ساخت پیوند به پوشهٔ ZIP. برای نصب در سطح پروژه، ZIP را در پروژهٔ مقصد استخراج کنید، فرمان را از همان ریشه اجرا کنید و `--global` را بردارید.

**Windows PowerShell — نمونه برای Codex و Claude Code**

```powershell
if ($env:VIRTUAL_ENV -or -not (Get-Command py -ErrorAction SilentlyContinue)) { python -m pip install openpyxl XlsxWriter } else { py -3 -m pip install openpyxl XlsxWriter }
if ($LASTEXITCODE -eq 0) { npx.cmd --yes skills@1.10.1 add ./rahkaran-trace --skill rahkaran-trace --agent codex claude-code --global --copy --yes }
```

**Linux / macOS — نمونه برای Pi و Claude Code**

```bash
python3 -m pip install openpyxl XlsxWriter &&
npx --yes skills@1.10.1 add ./rahkaran-trace --skill rahkaran-trace --agent pi claude-code --global --copy --yes
```

**بررسی نصب:** در Linux/macOS دستور زیر را اجرا کنید؛ در PowerShell می‌توانید به‌جای `npx` از `npx.cmd` استفاده کنید. برای نصب پروژه‌ای، `--global` را از دستور بررسی هم حذف کنید.

```bash
npx --yes skills@1.10.1 list --global
```

باید `rahkaran-trace` را در فهرست ببینید. مسیرهای درج‌شده توسط CLI ملاک‌اند؛ بعضی ابزارها پوشهٔ `.agents/skills/` را مشترک می‌خوانند. انتخاب ابزار تضمین نمی‌کند که اسکیل فقط در همان ابزار دیده شود. این روش اسکیل را برای عامل‌های دارای دسترسی محلی نصب می‌کند، نه در رابط وب ChatGPT یا Claude.

### روش سوم: نصب دستی از فایل ZIP (بدون npx)

این مسیرهای نمونه برای **Pi** هستند. اگر عامل دیگری دارید، از روش `npx` یا مسیر مستند همان عامل استفاده کنید.

بستهٔ پروژه را استخراج کنید و **پوشهٔ کامل `rahkaran-trace`**، شامل `SKILL.md` و `scripts/`، را به یکی از محل‌های زیر منتقل کنید:

- **برای حساب کاربری:** `~/.agents/skills/rahkaran-trace/` (در ویندوز: `%USERPROFILE%\.agents\skills\rahkaran-trace\`).
- **فقط برای یک پروژه:** `.agents/skills/rahkaran-trace/` در پوشهٔ پروژهٔ مقصد. Pi را از همان پروژه اجرا کنید.

وابستگی‌ها را در همان محیط Python که Pi استفاده می‌کند نصب کنید:

```bash
python3 -m pip install openpyxl XlsxWriter
```

در Windows می‌توانید از `py -3 -m pip install openpyxl XlsxWriter` استفاده کنید. اگر با محیط مجازی کار می‌کنید، آن را پیش از باز کردن Pi فعال کنید. سپس Pi را دوباره باز کنید یا در نشست فعال `/reload` بزنید.

### نصب با دستور در Linux، macOS و Windows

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

## چطور گزارش دلخواه بگیرید؟

### پرامپت‌های پیشنهادی برای کپی در Pi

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

### فراخوانی در Codex، Claude Code و عامل‌های دیگر

پوشه‌ای را باز کنید که فایل ورودی در دسترس عامل باشد. در حالت دارای امکان اجرای Python بنویسید:

```text
از مهارت rahkaran-trace استفاده کن. از فایل ./rahkaran-export.xlsx گزارش ردیابی بساز، فایل ورودی را تغییر نده و مسیر فایل اکسل خروجی را اعلام کن. اگر چند برگهٔ معتبر وجود دارد، اول نامشان را بگو و از من بپرس کدام را انتخاب کنم.
```

### اجرای مستقیم، بدون دستیار

از ریشهٔ بسته اجرا کنید. پوشهٔ خروجی باید از قبل وجود داشته باشد و فایل مقصد نباید موجود باشد. در Windows، اگر محیط مجازی فعال است از `python` و در غیر این صورت می‌توانید به‌جای `python3` از `py -3` استفاده کنید.

```bash
python3 rahkaran-trace/scripts/trace_template.py "rahkaran-export.xlsx" -o "rahkaran-report.xlsx"
```

برای انتخاب برگه و چند بچ نهایی:

```bash
python3 rahkaran-trace/scripts/trace_template.py "rahkaran-export.xlsx" -o "rahkaran-selected.xlsx" --sheet "خروجی راهکاران" --batch "BATCH-01" --batch "BATCH-02"
```

کدهای پیش‌فرض PVC عبارت‌اند از `101121`، `10143` و `10144`. در اجرای مستقیم، برای **جایگزینی کل فهرست پیش‌فرض**، گزینهٔ `--pvc-code` را برای هر کد دلخواه تکرار کنید؛ مثلاً `--pvc-code 10143 --pvc-code 10144`.

## آزمون با دادهٔ ساختگی

فایل [`examples/demo-input.xlsx`](examples/demo-input.xlsx) یک ورودی ساختگی با دو بچ نهایی و ردیف‌های نمونهٔ مصرف PVC است. بعد از نصب کتابخانه‌ها، از ریشهٔ بسته این فرمان را اجرا کنید:

```bash
python3 rahkaran-trace/scripts/trace_template.py examples/demo-input.xlsx -o demo-report.xlsx
```

در خروجی باید برگهٔ `خلاصه`، دو برگهٔ `درخت DEMO-01` و `درخت DEMO-02` و برگهٔ `مواد PVC ادغام‌شده` را ببینید. برای اجرا در Windows، همان جایگزین‌های `python3` که بالاتر آمده‌اند قابل استفاده‌اند. اگر دوباره آزمایش می‌کنید، نام خروجی تازه‌ای بدهید.

## کنترل ورودی و رفع خطا

- **`npx` پیدا نمی‌شود یا نسخهٔ Node.js قدیمی است:** Node.js و npm را نصب یا به‌روز کنید، ترمینال تازه‌ای باز کنید و `node --version` را بررسی کنید. اگر PowerShell `npx.ps1` را مسدود کرد، از `npx.cmd` استفاده کنید؛ لازم نیست سیاست اجرای PowerShell را تغییر دهید.
- **خطای `externally-managed-environment` یا `ModuleNotFoundError`:** در ریشهٔ بسته `python3 -m venv .venv` (Windows: `py -3 -m venv .venv`) بزنید. برای نصب‌کننده از `.venv/bin/python ./install_skills.py` در Linux/macOS یا از `& .\.venv\Scripts\python.exe .\install_skills.py` در PowerShell استفاده کنید. عامل نیز باید با همان Python اجرا کند؛ در صورت لزوم مسیر Python محیط مجازی را به عامل بدهید.
- **اسکیل در عامل دیده نمی‌شود:** دستور `list` را با دامنهٔ نصب درست اجرا کنید، مقصد `--agent` را بررسی کنید و عامل را دوباره باز کنید. برای نصب پروژه‌ای، همان پروژه را در عامل باز کنید.

- **برگه پیدا نشد:** عنوان‌های `سطح`، `کد کالا`، `عنوان کالا`، `بچ`، `سند انبار` و `مقدار مصرف/تولید` باید در یک ردیف از ۳۰ ردیف اول برگه باشند. اگر چند برگه معتبر است، برگهٔ درست را مشخص کنید.
- **سطح یا مقدار نامعتبر:** ترتیب سلسله‌مراتبی فایل خام را حفظ کنید. ردیف محصول نهایی سطح `0` دارد و بچ آن نباید خالی باشد. مقدار مصرف/تولید باید عدد معتبر باشد.
- **بچ یافت نشد:** شناسهٔ بچ نهایی را دقیقاً مطابق فایل ورودی وارد کنید. ورودی و گزارش را با هم اشتباه نگیرید.
- **پیش از انتشار عمومی:** `sample-template.xlsx` نمونه‌های پرشده دارد؛ نبود دادهٔ حساس یا شناسه‌های واقعی را بررسی کنید. فایل خام سازمان را در GitHub بارگذاری نکنید.

## راهنماهای پروژه

[تعریف مهارت (`SKILL.md`)](rahkaran-trace/SKILL.md) · [نصب‌کنندهٔ منودار](install_skills.py) · [راهنمای نصب و استفاده](INSTALL.md) · [راهنمای نصب با npx](INSTALL_NPX.md) · [یادداشت انتشار](RELEASE_NOTES.md)

برای خواندن نسخهٔ فارسی با فونت وزیرمتن، بعد از استخراج کامل بسته، `README.html` را در مرورگر باز کنید. برای نمایش خود راهنما به اینترنت نیاز نیست.

## مجوز

کد پروژه با [مجوز MIT](LICENSE) منتشر می‌شود. فونت وزیرمتن با [مجوز SIL Open Font License](assets/fonts/OFL.txt) همراه مستندات است.
