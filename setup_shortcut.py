"""یک بار اجرا کن تا آیکون «Quantum Assistant» روی دسکتاپ ویندوز ساخته شود."""
import importlib.util
import os
import subprocess
import sys
from pathlib import Path

FOLDER = Path(__file__).resolve().parent

# اگر برنامه هنگام باز شدن خطا بدهد، کنسولی نیست؛ پس خطا در پنجره و error.log نشان داده می‌شود
LAUNCHER = r'''import os, runpy, sys, traceback
from pathlib import Path

folder = Path(__file__).resolve().parent
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")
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

# مسیرها از طریق متغیر محیطی داده می‌شوند تا فاصله و نقل‌قول مشکلی نسازد
POWERSHELL = (
    "$ErrorActionPreference='Stop';"
    "$d=[Environment]::GetFolderPath('Desktop');"
    "$s=(New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path $d 'Quantum Assistant.lnk'));"
    "$s.TargetPath=$env:QA_PYTHON;"
    "$s.Arguments='\"'+$env:QA_LAUNCHER+'\"';"
    "$s.WorkingDirectory=$env:QA_FOLDER;"
    "$s.IconLocation=$env:QA_ICON;"
    "$s.Save()"
)

PACKAGES = {"numpy": "numpy", "scipy": "scipy", "sympy": "sympy", "matplotlib": "matplotlib",
            "openai": "openai", "webview": "pywebview", "pypdf": "pypdf", "PIL": "pillow"}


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

    # pythonw همان پایتون است ولی بدون پنجره سیاه
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    if not pythonw.exists():
        raise SystemExit(f"pythonw.exe پیدا نشد: {pythonw}")

    launcher, icon = FOLDER / "launcher.pyw", FOLDER / "quantum.ico"
    launcher.write_text(LAUNCHER, encoding="utf-8")
    make_icon(icon)
    env = {**os.environ, "QA_PYTHON": str(pythonw), "QA_LAUNCHER": str(launcher),
           "QA_FOLDER": str(FOLDER), "QA_ICON": str(icon)}
    subprocess.check_call(["powershell", "-NoProfile", "-Command", POWERSHELL], env=env)
    print("تمام شد. روی دسکتاپ روی «Quantum Assistant» دوبار کلیک کن.")


if __name__ == "__main__":
    main()
