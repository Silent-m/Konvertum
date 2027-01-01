"""build_exe.bat leaves out parts of Python and of the libraries, to keep the program small. The program must not need them."""
import ast
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
LEFT_OUT = set(re.findall(r"--exclude-module (\S+)", (ROOT / "build_exe.bat").read_text(encoding="utf-8")))


def imported(file):
    """The names of everything that a source file imports, anywhere in it."""
    for node in ast.walk(ast.parse(file.read_text(encoding="utf-8"))):
        if isinstance(node, ast.Import):
            yield from (alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom) and node.module:
            yield node.module
            yield from (f"{node.module}.{alias.name}" for alias in node.names)


def test_no_part_of_the_program_imports_what_is_left_out():
    assert "PIL.ImageFont" in LEFT_OUT
    files = [file for file in ROOT.glob("*.py") if file.stem not in ("make_icon", "make_logo")]
    assert not [(file.name, name) for file in files for name in imported(file)
                if any(name == left or name.startswith(left + ".") for left in LEFT_OUT)]


def test_all_parts_can_be_loaded_without_it():
    names = sorted(file.stem for file in ROOT.glob("*.py") if file.stem not in ("make_icon", "make_logo", "fb2_gui"))
    left = sorted(name for name in LEFT_OUT if name.startswith(("PIL.", "lxml.", "reportlab.")))
    code = f"import sys, importlib\nsys.modules.update(dict.fromkeys({left}))\nfor name in {names}:\n    importlib.import_module(name)\n"
    done = subprocess.run([sys.executable, "-c", code], cwd=ROOT, capture_output=True, text=True)  # None in sys.modules stops an import
    assert done.returncode == 0, done.stderr
