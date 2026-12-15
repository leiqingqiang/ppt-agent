"""Use the interpreter recorded by install.py without activating a shell."""

import json
from pathlib import Path
import subprocess
import sys

here = Path(__file__).resolve().parent
runtime = json.loads((here.parent / "runtime.json").read_text(encoding="utf-8"))
raise SystemExit(
    subprocess.call(
        [runtime["python"], "-X", "utf8", str(here / "export.py"), *sys.argv[1:]]
    )
)
