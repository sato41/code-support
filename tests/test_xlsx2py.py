"""xlsx2py.py のテスト。変換した .py が動き、同じ中身の Excel を作り直せることを確かめる。"""
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation

TOOL = Path(__file__).parents[1] / "excel-work" / "xlsx2py.py"


@pytest.mark.parametrize("styled", [False, True])
def test_round_trip(tmp_path, styled):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "入力"
    for r in range(1, 6):
        ws.append([f"品{r}", r * 10, f"=B{r}*2"])
    rule = DataValidation(type="whole", operator="between", formula1="1", formula2="99")
    rule.add("B1:B5")
    ws.add_data_validation(rule)
    ws.print_area = "A1:C5"
    if styled:      # 書式が1つも無いブックで、壊れたコードを出したことがある
        ws["A1"].font = Font(bold=True)
    wb.save(tmp_path / "book.xlsx")
    r = subprocess.run([sys.executable, str(TOOL), "book.xlsx", "make.py"], cwd=tmp_path, capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stdout + r.stderr
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True)
    got = openpyxl.load_workbook(tmp_path / "again.xlsx")["入力"]
    assert [[c.value for c in row] for row in got.iter_rows()] == [[c.value for c in row] for row in ws.iter_rows()]
    assert got.print_area == ws.print_area
    assert got["A1"].font.b is styled and len(got.data_validations.dataValidation) == 1


def run(cwd, *args, **env):
    import os
    return subprocess.run([sys.executable, str(TOOL), *args], cwd=cwd, capture_output=True, env={**os.environ, **env})


def test_existing_py_is_not_overwritten(tmp_path):
    openpyxl.Workbook().save(tmp_path / "book.xlsx")
    (tmp_path / "make.py").write_text("# 直したもの\n", encoding="utf-8")
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 1 and "既にある" in r.stderr.decode("utf-8")
    assert (tmp_path / "make.py").read_text(encoding="utf-8") == "# 直したもの\n"


def test_unreadable_files_are_told_in_one_line(tmp_path):
    (tmp_path / "broken.xlsx").write_bytes(b"x")
    for name in ("none.xlsx", "old.xls", "broken.xlsx"):
        r = run(tmp_path, name)
        assert r.returncode == 1 and r.stderr.decode("utf-8").startswith(f"止めた: {name} を開けない") and b"Traceback" not in r.stderr
    openpyxl.Workbook().save(tmp_path / "book.xlsx")
    assert "フォルダが無い" in run(tmp_path, "book.xlsx", "none/make.py").stderr.decode("utf-8")


def test_output_does_not_stop_on_characters_the_console_lacks(tmp_path):
    from openpyxl.worksheet.formula import DataTableFormula
    wb = openpyxl.Workbook()
    wb.active.title = "計🙂"
    wb.active["A1"] = DataTableFormula(ref="A1:A2", r1="B1", dt2D=False)
    wb.save(tmp_path / "book.xlsx")
    r = run(tmp_path, "book.xlsx", PYTHONIOENCODING="cp932")
    assert "計🙂!A1: データテーブル" in r.stdout.decode("utf-8") and b"Traceback" not in r.stderr
