"""
یک بار اجرا کن. فایل QuantumAssistant.exe را به‌صورت «راه‌انداز کوچک» می‌سازد.
این exe هر بار که باز شود، quantum_app.py کنار خودش را اجرا می‌کند؛
پس بعد از این برای نسخه جدید فقط quantum_app.py را جایگزین کن و exe را دوباره نساز.
(پایتون و کتابخانه‌ها باید روی همین کامپیوتر نصب باشند.)
"""
import importlib.util
import os
import subprocess
import sys
from pathlib import Path

FOLDER = Path(__file__).resolve().parent
WORK = FOLDER / "launcher_build"

# کدی که داخل پایتون سیستم اجرا می‌شود؛ خطاها در پنجره و error.log نشان داده می‌شوند
WRAPPER = r'''
import os, runpy, sys, traceback
from pathlib import Path
folder = Path(sys.argv[1])
for name in ("stdout", "stderr"):
    if getattr(sys, name) is None:
        setattr(sys, name, open(os.devnull, "w", encoding="utf-8"))
try:
    runpy.run_path(str(folder / "quantum_app.py"), run_name="__main__")
except Exception:
    error = traceback.format_exc()
    (folder / "error.log").write_text(error, encoding="utf-8")
    import tkinter
    from tkinter import messagebox
    tkinter.Tk().withdraw()
    messagebox.showerror("Quantum Assistant", error[-1500:])
'''

ENTRY = r'''import os, shutil, subprocess, sys
from pathlib import Path

PYTHON = __PYTHON__
WRAPPER = __WRAPPER__


def fail(text):
    import tkinter
    from tkinter import messagebox
    tkinter.Tk().withdraw()
    messagebox.showerror("Quantum Assistant", text)
    raise SystemExit(1)


folder = Path(sys.executable).resolve().parent
if not (folder / "quantum_app.py").exists():
    fail("فایل quantum_app.py کنار این برنامه پیدا نشد:\n" + str(folder))
python = PYTHON if Path(PYTHON).exists() else shutil.which("pythonw") or shutil.which("pyw")
if not python:
    fail("پایتون پیدا نشد. اگه جابه‌جا یا حذفش کردی، build_launcher.py رو دوباره اجرا کن.")
subprocess.Popen([python, "-c", WRAPPER, str(folder)], cwd=str(folder),
                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
'''

POWERSHELL = (
    "$ErrorActionPreference='Stop';"
    "$d=[Environment]::GetFolderPath('Desktop');"
    "$s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $d 'Quantum Assistant.lnk'));"
    "$s.TargetPath=$env:QA_EXE;"
    "$s.WorkingDirectory=$env:QA_FOLDER;"
    "$s.IconLocation=$env:QA_EXE+',0';"
    "$s.Save()"
)

PACKAGES = {"PyInstaller": "pyinstaller", "PIL": "pillow", "matplotlib": "matplotlib"}


def entry_code(python):
    return ENTRY.replace("__PYTHON__", repr(str(python))).replace("__WRAPPER__", repr(WRAPPER))


def make_icon(path):
    import matplotlib
    from PIL import Image, ImageDraw, ImageFont

    size = 256
    gradient = Image.new("RGB", (size, size))
    draw = ImageDraw.Draw(gradient)
    for x in range(size):
        t = x / (size - 1)
        draw.line([(x, 0), (x, size)], fill=(int(43 + 80 * t), int(188 - 96 * t), int(240 + 5 * t)))
    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle([8, 8, 248, 248], radius=62, fill=255)
    icon = Image.new("RGBA", (size, size))
    icon.paste(gradient, (0, 0), mask)
    font = ImageFont.truetype(str(Path(matplotlib.get_data_path()) / "fonts/ttf/DejaVuSans-Bold.ttf"), 160)
    ImageDraw.Draw(icon).text((128, 128), "ψ", font=font, fill="white", anchor="mm")
    icon.save(path, sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (256, 256)])




def main():
    if os.name != "nt":
        raise SystemExit("این اسکریپت فقط برای ویندوزه.")
    if not (FOLDER / "quantum_app.py").exists():
        raise SystemExit("فایل quantum_app.py باید کنار همین اسکریپت باشه.")
    missing = [pip for module, pip in PACKAGES.items() if importlib.util.find_spec(module) is None]
    if missing:
        print("نصب:", ", ".join(missing))
        subprocess.check_call([sys.executable, "-m", "pip", "install", *missing])

    python = Path(sys.executable).with_name("pythonw.exe")
    if not python.exists():
        python = Path(sys.executable)
    WORK.mkdir(exist_ok=True)
    (WORK / "entry.py").write_text(entry_code(python), encoding="utf-8")
    make_icon(WORK / "quantum.ico")

    print("در حال ساختن exe کوچک...")
    command = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile", "--windowed",
               "--name", "QuantumAssistant", "--icon", str(WORK / "quantum.ico"),
               "--distpath", str(FOLDER), "--workpath", str(WORK / "temp"), "--specpath", str(WORK)]
    result = subprocess.run(command + [str(WORK / "entry.py")], capture_output=True, text=True, errors="replace")
    exe = FOLDER / "QuantumAssistant.exe"
    if result.returncode != 0 or not exe.exists():
        print(result.stderr[-3000:])
        raise SystemExit("ساخت exe ناموفق بود (اگه برنامه بازه ببندش). متن بالا رو بفرست.")

    env = {**os.environ, "QA_EXE": str(exe), "QA_FOLDER": str(FOLDER)}
    subprocess.check_call(["powershell", "-NoProfile", "-Command", POWERSHELL], env=env)
    print("تمام شد. از این به بعد فقط quantum_app.py رو عوض کن؛ exe رو دوباره نساز.")


if __name__ == "__main__":
    main()
