"""Run the isolated renderer; by default deliver both fidelity and native PPTX."""

import argparse
import json
from pathlib import Path
import subprocess
import sys
import uuid

here = Path(__file__).resolve().parent
runtime = json.loads((here.parent / "runtime.json").read_text(encoding="utf-8"))
parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument("directory", type=Path)
mode = parser.add_mutually_exclusive_group()
mode.add_argument("--native", action="store_true", help="Build native PPTX only")
mode.add_argument(
    "--editable", action="store_true", help="Legacy text-only editability plus fidelity"
)
mode.add_argument(
    "--fidelity", action="store_true", help="Render the original SVG outputs only"
)
args = parser.parse_args()
directory = args.directory.resolve(strict=True)


def run(engine, *extra):
    return subprocess.call(
        [runtime["python"], "-X", "utf8", str(here / engine), str(directory), *extra]
    )


if not args.native:
    status = run("export.py", *(["--editable"] if args.editable else []))
    if status or args.editable or args.fidelity:
        sys.exit(status)

# Keep a previous native deck recoverable even if a new SVG is unsupported.
out = directory / "export"
previous = directory / "previous-exports" / uuid.uuid4().hex
for name in ("native.pptx", "native-report.json"):
    old = out / name
    if old.is_file():
        previous.mkdir(parents=True, exist_ok=True)
        old.rename(previous / name)
status = run("native.py")
if status:
    if not args.native:
        print(
            "Native export failed; high-fidelity output is available:",
            out / "slides.pptx",
            file=sys.stderr,
        )
    if previous.exists():
        print("Previous native files:", previous, file=sys.stderr)
sys.exit(status)
