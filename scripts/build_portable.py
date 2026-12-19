"""Build, kiểm thử và xuất bản Windows x64 Portable vào thư mục mới."""
import argparse
import json
import os
import platform
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
from time import perf_counter

from verify_release import APP, package_name, version_from

ROOT = Path(__file__).resolve().parents[1]


def build(args):
    if sys.platform != "win32" or platform.machine().lower() not in {"amd64", "x86_64"}:
        raise ValueError("Yêu cầu Windows x64.")
    if sys.version_info[:2] != (3, 15) or sys.implementation.name != "cpython" or sys.maxsize <= 2**32:
        raise ValueError("Yêu cầu CPython 3.15 x64.")
    version = version_from((ROOT / "VERSION").read_bytes())
    destination = ROOT / "dist"
    destination.mkdir(exist_ok=True)
    started = perf_counter()
    with TemporaryDirectory(prefix=".word-support-portable-", dir=destination) as directory:
        scratch = Path(directory)
        timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        prefix = "QA-Portable" if args.qa else "Portable"
        release = scratch / f"{prefix}-{version}-{timestamp}-{scratch.name.rsplit('-', 1)[-1]}"
        release.mkdir()
        python = scratch / "venv/Scripts/python.exe"
        log = release / "BUILD_LOG.txt"
        env = {key: value for key, value in os.environ.items()
               if not key.upper().startswith(("PYTHON", "QT_", "QML", "PYINSTALLER", "_PYI"))
               and key.upper() != "WORD_SUPPORT_HOME"}
        env["PYINSTALLER_CONFIG_DIR"] = str(scratch / "pyinstaller-cache")

        def run(label, executable, *command, extra_env=None):
            print(label, flush=True)
            with log.open("ab", buffering=0) as output:
                output.write(("\n" + label + "\n").encode("utf-8"))
                result = subprocess.run([executable, "-B", "-X", "utf8", *command],
                                        cwd=ROOT, env={**env, **(extra_env or {})},
                                        stdout=output, stderr=subprocess.STDOUT, timeout=900)
            if result.returncode:
                tail = log.read_text(encoding="utf-8", errors="replace").splitlines()[-30:]
                raise RuntimeError(f"{label}: mã lỗi {result.returncode}.\n" + "\n".join(tail))

        run("Tạo môi trường build riêng", sys.executable, "-m", "venv", scratch / "venv")
        pip_options = ["--no-index", "--find-links", args.wheelhouse.resolve()] if args.wheelhouse else []
        run("Cài dependency đã khóa phiên bản", python, "-m", "pip", "--isolated", "install",
            "--disable-pip-version-check", "--only-binary=:all:", "--no-deps",
            *pip_options, "-r", ROOT / "requirements-build.txt")
        run("Kiểm tra dependency", python, "-m", "pip", "check")
        run("Kiểm thử mã nguồn", python, "-m", "unittest", "discover", "-s", "tests", "-v")
        for scale in ("1", "1.25", "1.5", "2"):
            run(f"Kiểm tra giao diện mã nguồn ở DPI {scale}", python, "-m", "scripts.smoke_pyside",
                extra_env={"QT_QPA_PLATFORM": "offscreen", "QT_SCALE_FACTOR": scale})
        run("Đóng gói bằng PyInstaller onedir", python, "-m", "PyInstaller",
            "--workpath", scratch / "work", "--distpath", release, ROOT / "Word_Support.spec")
        app = release / f"{APP}_v{version}"
        (release / APP).rename(app)
        args.source_cache = args.source_cache.resolve() if args.source_cache else None
        run("Lắp ráp ZIP và mã nguồn Qt tương ứng", python, ROOT / "scripts/package_release.py",
            str(version), app, release, scratch, *(
                ["--source-cache", args.source_cache] if args.source_cache else []
            ))
        archive = release / package_name(version)
        results = release / "RUNTIME_TESTS.json"
        run("Giải nén và kiểm thử EXE", python, ROOT / "scripts/check_portable.py", archive,
            "--report", results)
        report = json.loads(results.read_text(encoding="utf-8"))
        report.update({
            "qa_only": args.qa,
            "source_tests": "PASSED",
            "pyside_smoke_dpi": [100, 125, 150, 200],
            "build_seconds": round(perf_counter() - started, 3),
            "python": platform.python_version(),
            "pyinstaller": "6.22.3",
            "zip_bytes": archive.stat().st_size,
            "portable_bytes": sum(path.stat().st_size for path in app.rglob("*") if path.is_file()),
            "exe_bytes": (app / f"{APP}.exe").stat().st_size,
        })
        results.write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        published = destination / release.name
        release.rename(published)
    return published / archive.name


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--wheelhouse", type=Path)
    parser.add_argument("--source-cache", type=Path)
    parser.add_argument("--qa", action="store_true", help="Đặt kết quả trong thư mục QA riêng để kiểm thử nội bộ.")
    args = parser.parse_args()
    try:
        print(build(args))
    except (OSError, ValueError, RuntimeError, subprocess.TimeoutExpired) as exc:
        parser.exit(1, f"Build thất bại. {exc}\n")


if __name__ == "__main__":
    main()
