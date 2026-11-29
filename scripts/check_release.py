"""Cài gói Windows trong venv mới và kiểm tra ứng dụng sau giải nén."""
import argparse
import os
import platform
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from build_release import extract_release


def check_release(archive_path, wheelhouse=None):
    if sys.platform != "win32" or platform.machine().lower() not in {"amd64", "x86_64"}:
        raise ValueError("Kiểm tra phát hành yêu cầu Windows x64.")
    if sys.version_info[:2] != (3, 15):
        raise ValueError("Dùng Python 3.15 x64 để kiểm tra gói.")
    env = {key: value for key, value in os.environ.items() if not key.upper().startswith("PYTHON")}
    env.pop("WORD_SUPPORT_HOME", None)
    with TemporaryDirectory(prefix="word-support-check-") as temporary:
        scratch = Path(temporary)
        app = scratch / "app"
        version = extract_release(archive_path, app)
        venv = scratch / "venv"

        def run(python, *args):
            subprocess.run([python, "-B", "-X", "utf8", *args], check=True, cwd=app,
                           env=env, timeout=300)

        run(sys.executable, "-m", "venv", venv)
        python = venv / "Scripts" / "python.exe"
        sources = ["--no-index", "--find-links", Path(wheelhouse).resolve()] if wheelhouse else []
        run(python, "-m", "pip", "--isolated", "install", "--disable-pip-version-check",
            "--only-binary=:all:", "--no-deps", *sources, "-r", "requirements.txt")
        run(python, "-m", "pip", "check")
        run(python, "-m", "unittest", "discover", "-s", "tests", "-v")
        run(python, "main.py", "--help")
        env["QT_QPA_PLATFORM"] = "offscreen"
        for scale in ("1", "1.25", "1.5"):
            env["QT_SCALE_FACTOR"] = scale
            run(python, "-m", "scripts.smoke_pyside")
    return version


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", type=Path)
    parser.add_argument("--wheelhouse", type=Path, help="Thư mục wheel khi cài thử ngoại tuyến.")
    args = parser.parse_args()
    try:
        print(f"OK Windows {check_release(args.archive, args.wheelhouse)}")
    except (OSError, ValueError, BadZipFile, RuntimeError, subprocess.SubprocessError) as exc:
        parser.exit(1, f"Kiểm tra gói thất bại: {exc}\n")


if __name__ == "__main__":
    main()
