# Quantum Assistant / دستیار کوانتوم

[English](#english) · [فارسی](#فارسی)

---

## English

A bilingual (Persian / English) desktop chatbot for quantum physics and differential equations.
It runs in its own window (pywebview), talks to any OpenAI-compatible API (default: AvalAI), and
uses exact tools (SymPy / SciPy / NumPy) instead of guessing numbers.

### Features
- Solve and verify ODEs/PDEs symbolically or numerically, with plots
- Quantum tools: eigenstates, time evolution, Lindblad dynamics, circuits, spin chains, tunneling
- Attach images, PDF, Word and text files; build a personal searchable library (keyword + semantic)
- Search and read arXiv papers; multi-step research mode with sources
- LaTeX rendering, chat history in SQLite, notes/memory, export to PDF/Word/Markdown
- Run Python code on your machine **only after your explicit approval**
- UI language toggle (EN / فا); replies follow the language you write in

### Install
```
git clone https://github.com/nmnima820/quantum-assistant.git
cd quantum-assistant
pip install -r requirements.txt
python quantum_app.py
```
Then click ⚙ and enter your API key and model. The key is stored only in a local
`settings.json` (never committed; it is in `.gitignore`).

### Windows desktop icon / exe
- `build_launcher.py` – builds a small exe that launches `quantum_app.py` (recommended: updating the app only means replacing `quantum_app.py`)
- `build_exe.py` – builds a full standalone exe with PyInstaller
- `setup_shortcut.py` – simple desktop shortcut

### Security
Never put your API key in the code or commit `settings.json`, `api_key.txt` or `quantum.db`.
If a key was ever published, revoke it and create a new one.

### License
MIT

---

## فارسی

یک چت‌بات دسکتاپ دو زبانه (فارسی / انگلیسی) برای فیزیک کوانتوم و معادلات دیفرانسیل.
در پنجره‌ی مستقل اجرا می‌شود، به هر API سازگار با OpenAI (پیش‌فرض: AvalAI) وصل می‌شود و
به‌جای حدس زدن عدد، از ابزارهای دقیق (SymPy / SciPy / NumPy) استفاده می‌کند.

### امکانات
- حل و راستی‌آزمایی معادلات دیفرانسیل (نمادین و عددی) همراه با نمودار
- ابزارهای کوانتومی: ویژه‌حالت‌ها، تحول زمانی، لیندبلاد، مدار کوانتومی، زنجیره اسپینی، تونل‌زنی
- پیوست عکس، PDF، Word و متن؛ کتابخانه شخصی با جستجوی کلمه‌ای و معنایی
- جستجو و خواندن مقالات arXiv؛ حالت پژوهش چندمرحله‌ای با ذکر منبع
- نمایش LaTeX، تاریخچه گفتگو در SQLite، یادداشت‌ها، خروجی PDF/Word/Markdown
- اجرای کد پایتون روی کامپیوتر شما **فقط با تأیید صریح خودتان**
- دکمه تغییر زبان (EN / فا)؛ جواب‌ها به زبانی است که شما می‌نویسید

### نصب
```
git clone https://github.com/nmnima820/quantum-assistant.git
cd quantum-assistant
pip install -r requirements.txt
python quantum_app.py
```
بعد دکمه ⚙ را بزنید و کلید API و مدل را وارد کنید. کلید فقط در فایل محلی `settings.json`
ذخیره می‌شود (در `.gitignore` است و منتشر نمی‌شود).

### آیکون دسکتاپ / exe در ویندوز
- `build_launcher.py` – ساخت یک exe کوچک که `quantum_app.py` را اجرا می‌کند (پیشنهادی: برای آپدیت فقط `quantum_app.py` را جایگزین کنید)
- `build_exe.py` – ساخت exe کامل با PyInstaller
- `setup_shortcut.py` – میانبر ساده روی دسکتاپ

### امنیت
کلید API را هرگز داخل کد نگذارید و `settings.json`، `api_key.txt` و `quantum.db` را commit نکنید.
اگر کلیدی یک بار منتشر شد، آن را باطل و کلید جدید بسازید.

### مجوز
MIT
