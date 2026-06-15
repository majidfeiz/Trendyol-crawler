# راهنمای استفاده از Trendyol Scraper

## فایل‌ها

| فایل | توضیح |
|------|-------|
| `scraper.py` | نسخه اصلی v2 – موازی، قابل ادامه، با Selenium خودکار |
| `trendyol_scraper.py` | نسخه سریع با requests (بدون مرورگر) |
| `trendyol_scraper_selenium.py` | نسخه Selenium با مرورگر واقعی – پایدارتر |
| `Dockerfile` | تصویر Docker با Python 3.12 و Chrome |
| `docker-compose.yml` | اجرای آسان با Docker Compose |

---

## اجرا با Docker (پیشنهادی)

### پیش‌نیاز

- [Docker Desktop](https://www.docker.com/products/docker-desktop/) نصب شده باشد

### ساخت تصویر

```bash
docker compose build
```

### اجرای اسکرپر اصلی

```bash
docker compose run scraper
```

نتایج در پوشه `output/` روی سیستم شما ذخیره می‌شوند:

```
output/
├── products.jsonl          # داده‌های خام محصولات (یک محصول در هر خط)
├── trendyol_products.xlsx  # فایل اکسل نهایی
└── state.json              # وضعیت فعلی (برای ادامه دادن اجرا)
```

### دستورات مفید

```bash
# فقط یک برند خاص
docker compose run scraper python scraper.py --brand Nike

# با محدودیت تعداد محصول (برای تست)
docker compose run scraper python scraper.py --brand Nike --limit 50

# شروع مجدد از ابتدا (نادیده گرفتن state.json)
docker compose run scraper python scraper.py --reset

# فقط با requests (بدون Selenium)
docker compose run scraper-requests

# نسخه تمام-Selenium
docker compose run scraper-selenium
```

### ادامه دادن اجرای قبلی

چون `state.json` در پوشه `output/` ذخیره می‌شود، اجرای مجدد همان دستور از جایی که متوقف شده ادامه می‌دهد:

```bash
# بار اول — شروع می‌کند
docker compose run scraper

# بار دوم — از صفحه‌ای که متوقف شده ادامه می‌دهد
docker compose run scraper
```

### نکته برای کاربران Apple Silicon (M1/M2/M3)

Google Chrome فقط برای معماری amd64 ارائه می‌شود. در `docker-compose.yml` خط زیر را از حالت comment خارج کنید:

```yaml
# platform: linux/amd64  ← این خط را uncomment کنید
```

---

## اجرا بدون Docker

### نصب پیش‌نیازها

```bash
pip install requests beautifulsoup4 openpyxl selenium webdriver-manager
```

### اجرا

**نسخه اصلی v2 (پیشنهادی):**
```bash
python scraper.py
python scraper.py --brand Nike --limit 50
python scraper.py --reset
python scraper.py --no-selenium
```

**نسخه ساده (requests):**
```bash
python trendyol_scraper.py
```

**نسخه Selenium:**
```bash
python trendyol_scraper_selenium.py
```

---

## تنظیم برندها

در فایل `scraper.py`، بخش `BRANDS` را ویرایش کنید:

```python
BRANDS = [
    {"name": "نام برند", "url": "https://www.trendyol.com/brand-x-b12345"},
    # ...
]
```

**چطور URL برند را پیدا کنیم؟**
1. در ترندیول به صفحه برند بروید
2. URL صفحه را کپی کنید
3. مثال: `https://www.trendyol.com/nike-x-b44`

---

## تنظیمات دیگر

```python
CONCURRENCY = 5              # تعداد درخواست‌های موازی برای جزئیات محصول
PAGE_DELAY = 0.4             # تأخیر بین صفحات (ثانیه)
RETRY_MAX = 3                # تعداد تلاش مجدد در صورت خطا
EXCEL_REBUILD_EVERY_N_PAGES = 10  # بازسازی اکسل هر چند صفحه
```

---

## بروزرسانی هفتگی خودکار با Docker

```bash
# هر شنبه ساعت ۹ صبح — لینوکس/مک
crontab -e
0 9 * * 6 cd /path/to/project && docker compose run scraper >> output/scraper.log 2>&1
```

### بدون Docker — ویندوز (Task Scheduler)

1. Win+S → "Task Scheduler" را باز کنید
2. روی "Create Basic Task" کلیک کنید
3. نام: `Trendyol Weekly Update`
4. Trigger: **Weekly** – روز و ساعت دلخواه
5. Action: Start a Program
   - Program: `python`
   - Arguments: `C:\path\to\scraper.py`
   - Start in: `C:\path\to\folder`

### بدون Docker — مک/لینوکس (Cron)

```bash
crontab -e
0 9 * * 6 cd /path/to/folder && python scraper.py >> scraper.log 2>&1
```

---

## خروجی اکسل

فایل `trendyol_products.xlsx` شامل دو شیت است:

**Products:**
| ستون | توضیح |
|------|-------|
| Brand | نام برند |
| Product Name | نام محصول |
| Product ID | شناسه محصول |
| Price | قیمت |
| Available Sizes | سایزهای موجود |
| Product URL | لینک محصول |
| Main Image URL | لینک تصویر اصلی |
| All Images | تمام تصاویر (تا ۸ عدد) |
| Last Updated | آخرین بروزرسانی |

**Summary:**
- تاریخ و ساعت آخرین اجرا
- تعداد کل محصولات
- تعداد محصول به تفکیک برند

---

## نکات مهم

- ترندیول گاهی IP را بلاک می‌کند → `PAGE_DELAY` را افزایش دهید
- اگر محصولی سایز نداشت، ستون خالی می‌ماند (مثلاً لوازم جانبی)
- نسخه v2 (scraper.py) به صورت خودکار از Selenium به عنوان fallback استفاده می‌کند
- هر بار اجرا، داده‌های قبلی بروزرسانی می‌شوند نه اضافه
