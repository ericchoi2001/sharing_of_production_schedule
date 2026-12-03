from __future__ import annotations

import os
import subprocess
import sys
import venv
from pathlib import Path

BASE_DIR = Path(r"C:\Users\7370\OneDrive - Anheuser-Busch InBev\APAC EA Proc. & Sust_ - General\DIRECT\12 - Operation\PKG\생산계획 2차 업체 전달 (py)")
VENV_DIR = BASE_DIR / ".venv"
REQUIREMENTS_FILE = BASE_DIR / "requirements.txt"
MAIN_FILE = BASE_DIR / "main.py"


def venv_python() -> Path:
    if os.name == "nt":
        return VENV_DIR / "Scripts" / "python.exe"
    return VENV_DIR / "bin" / "python"


def run(command: list[str]) -> None:
    subprocess.run(command, cwd=BASE_DIR, check=True)


def main() -> None:
    os.chdir(BASE_DIR)

    if not MAIN_FILE.is_file():
        raise FileNotFoundError(f"main.py를 찾을 수 없습니다: {MAIN_FILE}")
    if not REQUIREMENTS_FILE.is_file():
        raise FileNotFoundError(f"requirements.txt를 찾을 수 없습니다: {REQUIREMENTS_FILE}")

    python_exe = venv_python()
    if not python_exe.is_file():
        print("[초기 설정] 가상환경을 생성합니다.")
        venv.EnvBuilder(with_pip=True).create(VENV_DIR)
        python_exe = venv_python()
        run([str(python_exe), "-m", "pip", "install", "-r", str(REQUIREMENTS_FILE)])

    print("[실행] 생산계획 분리 작업을 시작합니다.")
    run([str(python_exe), str(MAIN_FILE)])


if __name__ == "__main__":
    try:
        main()
    except subprocess.CalledProcessError as exc:
        print(f"실행 중 오류가 발생했습니다. 종료 코드: {exc.returncode}")
        raise SystemExit(exc.returncode)
    except Exception as exc:
        print(f"오류: {exc}")
        raise SystemExit(1)
