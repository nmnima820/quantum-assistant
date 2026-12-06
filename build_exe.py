"""یک بار اجرا کن: فایل QuantumAssistant.exe می‌سازد و آیکونش را روی دسکتاپ می‌گذارد."""
import importlib.util
import os
import subprocess
import sys
from pathlib import Path

FOLDER = Path(__file__).resolve().parent
WORK = FOLDER / "build_files"

PACKAGES = {"numpy": "numpy", "scipy": "scipy", "sympy": "sympy", "matplotlib": "matplotlib",
            "openai": "openai", "webview": "pywebview", "pypdf": "pypdf", "PIL": "pillow",
            "PyInstaller": "pyinstaller"}

# نقطه شروع exe؛ چون کنسول ندارد، خطا در پنجره و error.log نشان داده می‌شود
ENTRY = r'''import os, sys, traceback
from pathlib import Path

if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")
try:
    import quantum_build
    quantum_build.main()
except Exception:
    error = traceback.format_exc()
    (Path(sys.executable).parent / "error.log").write_text(error, encoding="utf-8")
    import tkinter
    from tkinter import messagebox
    tkinter.Tk().withdraw()
    messagebox.showerror("Quantum Assistant", error[-1500:])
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


def prepare():
    """نسخه مخصوص ساخت: داده‌ها (quantum.db) کنار exe ذخیره شوند، نه در پوشه موقت."""
    source = (FOLDER / "quantum_app.py").read_text(encoding="utf-8-sig")
    line = "BASE_DIR = Path(__file__).resolve().parent"
    if line not in source:
        raise SystemExit("این quantum_app.py آخرین نسخه نیست.")
    source = source.replace(line, "BASE_DIR = Path(sys.executable).resolve().parent", 1)
    WORK.mkdir(exist_ok=True)
    (WORK / "quantum_build.py").write_text(source, encoding="utf-8")
    (WORK / "entry.py").write_text(ENTRY, encoding="utf-8")


def main():
    if os.name != "nt":
        raise SystemExit("این اسکریپت فقط برای ویندوزه.")
    if not (FOLDER / "quantum_app.py").exists():
        raise SystemExit("فایل quantum_app.py باید کنار همین اسکریپت باشه.")

    missing = [pip for module, pip in PACKAGES.items() if importlib.util.find_spec(module) is None]
    if missing:
        print("نصب:", ", ".join(missing))
        subprocess.check_call([sys.executable, "-m", "pip", "install", *missing])

    prepare()
    make_icon(WORK / "quantum.ico")
    print("در حال ساختن exe... ممکنه چند دقیقه طول بکشه.")
    command = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onefile", "--windowed",
               "--name", "QuantumAssistant", "--icon", str(WORK / "quantum.ico"),
               "--distpath", str(FOLDER), "--workpath", str(WORK / "temp"), "--specpath", str(WORK),
               "--paths", str(WORK)]
    for module in ["PyQt5", "PyQt6", "PySide2", "PySide6", "IPython", "torch", "tensorflow"]:
        command += ["--exclude-module", module]
    result = subprocess.run(command + [str(WORK / "entry.py")], capture_output=True,
                            text=True, errors="replace")
    exe = FOLDER / "QuantumAssistant.exe"
    if result.returncode != 0 or not exe.exists():
        print(result.stderr[-3000:])
        raise SystemExit("ساخت exe ناموفق بود. متن بالا رو بفرست.")

    env = {**os.environ, "QA_EXE": str(exe), "QA_FOLDER": str(FOLDER)}
    subprocess.check_call(["powershell", "-NoProfile", "-Command", POWERSHELL], env=env)
    print("تمام شد. روی دسکتاپ روی «Quantum Assistant» دوبار کلیک کن.")


if __name__ == "__main__":
    main()
