"""
Скрипт сборки PyInstaller-билда для текущей ОС.

Запуск:
    python build.py

Определяет операционную систему и выполняет:
    - Windows: pyinstaller --add-data "json;." (разделитель ;)
    - macOS:   pyinstaller --add-data "json:." (разделитель :) + chmod
"""

import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path

# --- Настройки (менять здесь при переносе на другой проект) ---

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
MAIN_SCRIPT = os.path.join(BASE_DIR, "payments_report.py")
EXTRA_DATA_FILE = os.path.join(BASE_DIR, "config.json")
APP_NAME = "PaymentsReport"
# Куда положить extra-data внутри бандла (обычно "." — корень)
EXTRA_DATA_DEST = "."


# --- Логика ---


def get_os():
    """Возвращает 'windows', 'macos' или 'linux'."""
    system = platform.system().lower()
    if system == "windows":
        return "windows"
    if system == "darwin":
        return "macos"
    if system == "linux":
        return "linux"
    return "unknown"


def check_pyinstaller():
    """Проверяет, что pyinstaller установлен."""
    if shutil.which("pyinstaller") is None:
        print("❌ pyinstaller не найден в PATH.")
        print("   Установите: pip install pyinstaller")
        sys.exit(1)


def check_paths():
    """Проверяет существование файлов."""
    if not Path(MAIN_SCRIPT).exists():
        print(f"❌ Не найден основной скрипт: {MAIN_SCRIPT}")
        sys.exit(1)
    if not Path(EXTRA_DATA_FILE).exists():
        print(f"❌ Не найден extra-data файл: {EXTRA_DATA_FILE}")
        sys.exit(1)


def build():
    """Запускает сборку через PyInstaller."""
    check_pyinstaller()
    check_paths()

    os_type = get_os()
    if os_type == "unknown":
        print(f"❌ Неизвестная ОС: {platform.system()}")
        sys.exit(1)

    # Разделитель для --add-data: ";" на Windows, ":" на остальных
    separator = ";" if os_type == "windows" else ":"
    add_data_arg = f"{EXTRA_DATA_FILE}{separator}{EXTRA_DATA_DEST}"

    cmd = [
        "pyinstaller",
        "--onefile",
        "--console",
        "--name",
        APP_NAME,
        "--add-data",
        add_data_arg,
        MAIN_SCRIPT,
    ]

    print(f"🔨 ОС: {os_type}")
    print(f"🔨 Команда: {' '.join(cmd)}")
    print("-" * 60)

    result = subprocess.run(cmd, check=False)
    if result.returncode != 0:
        print(f"\n❌ PyInstaller завершился с кодом {result.returncode}")
        sys.exit(result.returncode)

    print("\n✅ Сборка завершена.")

    # На macOS — сделать бинарник исполняемым
    if os_type == "macos":
        binary_path = Path("dist") / APP_NAME
        if binary_path.exists():
            subprocess.run(["chmod", "+x", str(binary_path)], check=True)
            print(f"✅ chmod +x {binary_path}")
        else:
            print(f"⚠️ Не найден бинарник: {binary_path}")
    elif os_type == "windows":
        exe_path = Path("dist") / f"{APP_NAME}.exe"
        if exe_path.exists():
            print(f"✅ Бинарник: {exe_path}")
    elif os_type == "linux":
        binary_path = Path("dist") / APP_NAME
        if binary_path.exists():
            subprocess.run(["chmod", "+x", str(binary_path)], check=True)
            print(f"✅ chmod +x {binary_path}")


if __name__ == "__main__":
    build()
