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
