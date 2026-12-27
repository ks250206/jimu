"""Exercise both the interpreter process bridge and native plan file."""
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

root = Path(__file__).resolve().parents[1]
with TemporaryDirectory(dir=root) as tmp:
    tmp = Path(tmp)
    source = tmp / "book.xlsx"
    Workbook().save(source)
    target = tmp / "new.xlsx"
    args = [sys.executable, str(root / "tools/office.py"), str(source), str(target)]
    policy = tmp / "policy.json"
    policy.write_text(json.dumps({"spawns": [{"argv": [args[0], "-I", *args[1:]], "stdin": True}],
                                  "timeout_ms": 30000}))
    subprocess.run(["shiki", "run", "--policy", str(policy), "--", *args],
                   cwd=root / "examples/editor", check=True)
    assert load_workbook(target).sheetnames == ["Sheet", "Results"]
    target.unlink()
    policy.write_text(json.dumps({"files": {"root": str(tmp), "allow": ["create"]}}))
    subprocess.run(["shiki", "run", "--target", "native", "--policy", str(policy)],
                   cwd=root / "examples/plan", check=True)
    subprocess.run([args[0], "-I", *args[1:]], input=(tmp / "plan.json").read_bytes(), check=True)
    assert load_workbook(target).sheetnames == ["Sheet", "Results"]
