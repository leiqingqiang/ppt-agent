"""Install a self-contained skill plus a separate, versioned Python runtime."""

import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import uuid

ROOT = Path(__file__).resolve().parent


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--home",
        type=Path,
        default=Path.home(),
        help="Alternate home for isolated tests",
    )
    parser.add_argument(
        "--replace",
        action="store_true",
        help="Back up an existing skill and replace it",
    )
    parser.add_argument(
        "--chromium",
        action="store_true",
        help="Install Playwright Chromium if Chrome is unavailable",
    )
    args = parser.parse_args()
    if sys.version_info < (3, 10):
        sys.exit("Python 3.10+ required; Python 3.12 recommended")
    home = args.home.expanduser().resolve()
    dest = home / ".agents/skills/ppt-agent"
    data = home / ".local/share/ppt-agent"
    if dest.is_symlink() or (dest.exists() and not dest.is_dir()):
        sys.exit(f"Refusing to replace non-directory or link: {dest}")
    if dest.exists() and not args.replace:
        sys.exit("Already installed. Use --replace to back up and update.")
    shared = ROOT.parent / "skills/_shared"
    if (
        not (shared / "index.json").is_file()
        or len(list((shared / "references/styles").glob("*.yaml"))) < 17
    ):
        sys.exit("Missing shared styles. Clone the entire codex branch.")
    dest.parent.mkdir(parents=True, exist_ok=True)
    data.mkdir(parents=True, exist_ok=True)
    run_id = uuid.uuid4().hex
    env = data / ("runtime-" + run_id)
    py = env / ("Scripts/python.exe" if os.name == "nt" else "bin/python")

    def run(*cmd):
        subprocess.run([str(x) for x in cmd], check=True)

    with tempfile.TemporaryDirectory(dir=dest.parent) as tmp:
        stage = Path(tmp) / "ppt-agent"
        shutil.copytree(
            ROOT / "ppt-agent",
            stage,
            ignore=shutil.ignore_patterns("__pycache__", "*.pyc"),
        )
        for name in ["assets", "references"]:
            shutil.copytree(shared / name, stage / name, dirs_exist_ok=True)
        shutil.copy2(shared / "index.json", stage)
        try:
            if shutil.which("uv"):
                run("uv", "venv", "--python", sys.executable, env)
                run(
                    "uv",
                    "pip",
                    "install",
                    "--python",
                    py,
                    "-r",
                    ROOT / "requirements.txt",
                )
            else:
                run(sys.executable, "-m", "venv", env)
                run(py, "-m", "pip", "install", "-r", ROOT / "requirements.txt")
            if args.chromium:
                run(py, "-m", "playwright", "install", "chromium")
            (stage / "runtime.json").write_text(
                json.dumps({"python": str(py)}), encoding="utf-8"
            )
            run(py, "-X", "utf8", ROOT / "smoke.py", stage)
        except BaseException:
            print(
                "Setup failed before activation. Incomplete runtime:",
                env,
                file=sys.stderr,
            )
            raise
        backup = data / ("backup-" + run_id)
        if dest.exists():
            dest.rename(backup)
            print("Backup:", backup)
        try:
            stage.rename(dest)
        except BaseException:
            if backup.exists():
                backup.rename(dest)
            raise
        print("Installed:", dest)


if __name__ == "__main__":
    main()
