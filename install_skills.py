#!/usr/bin/env python3
"""Install the bundled Rahkaran skill with the official Skills CLI."""
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
CLI = 'skills@1.10.1'
AGENTS = (
    ('Pi', 'pi'), ('OpenAI Codex', 'codex'), ('Claude Code', 'claude-code'),
    ('Cursor', 'cursor'), ('Gemini CLI', 'gemini-cli'),
    ('GitHub Copilot', 'github-copilot'), ('OpenCode', 'opencode'),
    ('Windsurf', 'windsurf'),
)


def main():
    if sys.version_info < (3, 9):
        raise RuntimeError('Python 3.9 یا جدیدتر لازم است.')
    if not (ROOT / 'rahkaran-trace' / 'SKILL.md').is_file():
        raise RuntimeError('پوشهٔ مهارت پیدا نشد. کل ZIP را استخراج کنید.')
    node = shutil.which('node')
    npx = shutil.which('npx.cmd' if os.name == 'nt' else 'npx')
    if not node or not npx:
        raise RuntimeError('Node.js 22.20 یا جدیدتر و npm/npx را نصب کنید و ترمینال را دوباره باز کنید.')
    raw = subprocess.check_output([node, '--version'], text=True).strip()
    version = re.fullmatch(r'v(\d+)\.(\d+)\.(\d+)', raw)
    if not version or tuple(map(int, version.groups())) < (22, 20, 0):
        raise RuntimeError(f'نسخهٔ Node.js ({raw}) کافی نیست؛ حداقل 22.20 لازم است.')
    print('نصب مهارت ردیابی راهکاران — ابزار مورد نظر را انتخاب کنید:', flush=True)
    for i, (label, slug) in enumerate(AGENTS, 1):
        print(f'  {i}. {label} ({slug})')
    print('  0. خروج')
    while True:
        reply = input('شماره‌ها را با فاصله یا ویرگول وارد کنید: ').strip()
        parts = re.split(r'[\s,،]+', reply)
        if parts == ['0'] or (len(parts) == 1 and len(parts[0]) == 1 and parts[0].isdecimal() and int(parts[0]) == 0):
            return 0
        if all(len(p) == 1 and p.isdecimal() and 1 <= int(p) <= len(AGENTS) for p in parts):
            selected = [AGENTS[i - 1] for i in dict.fromkeys(map(int, parts))]
            break
        print('شمارهٔ معتبر وارد کنید؛ برای نمونه: 1 3')
    print('ابزارهای انتخاب‌شده: ' + '، '.join(label for label, _ in selected))
    print('محیط Python: ' + sys.executable)
    print('نصب در سطح حساب کاربری است و ممکن است نسخهٔ قبلی همین مهارت را به‌روزرسانی کند.')
    if input('برای تأیید Y را وارد کنید: ').strip().lower() not in ('y', 'yes', 'بله'):
        print('نصب لغو شد.')
        return 0
    step = 'نصب کتابخانه‌های Python'
    try:
        subprocess.run([sys.executable, '-m', 'pip', 'install', 'openpyxl', 'XlsxWriter'], check=True)
        step = 'نصب مهارت با npx skills'
        command = [npx, '--yes', CLI, 'add', './rahkaran-trace', '--skill', 'rahkaran-trace',
                   '--agent', *(slug for _, slug in selected), '--global', '--copy', '--yes']
        env = {**os.environ, 'DISABLE_TELEMETRY': '1', 'DO_NOT_TRACK': '1'}
        subprocess.run(command, cwd=ROOT, env=env, check=True)
    except subprocess.CalledProcessError as exc:
        raise RuntimeError(f'{step} ناموفق بود (کد {exc.returncode}). پیام بالا را بررسی کنید.') from exc
    print('نصب انجام شد. ابزار انتخاب‌شده را دوباره باز کنید و از همین محیط Python استفاده کنید.')
    return 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except (KeyboardInterrupt, EOFError):
        print('\nنصب متوقف شد.', file=sys.stderr)
        sys.exit(130)
    except (RuntimeError, OSError, subprocess.CalledProcessError) as exc:
        print(f'خطا: {exc}', file=sys.stderr)
        sys.exit(1)
