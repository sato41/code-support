"""xlsx2py.py のテスト。変換した .py が動き、同じ中身の Excel を作り直せることを確かめる。"""
import os
import shutil
import subprocess
import sys
import zipfile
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


def test_whole_row_look_is_kept(tmp_path):
    from openpyxl.styles import Alignment, Border, PatternFill, Side
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    row = wb.active.row_dimensions[4]       # 値の無い行に塗った色
    row.fill, row.border, row.alignment = PatternFill("solid", fgColor="FFFF00"), Border(bottom=Side("thin")), Alignment(horizontal="center")
    wb.save(tmp_path / "book.xlsx")
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True)
    got = openpyxl.load_workbook(tmp_path / "again.xlsx").active.row_dimensions[4]
    assert (got.fill.fgColor.rgb, got.border.bottom.style, got.alignment.horizontal) == ("00FFFF00", "thin", "center")


def test_whole_row_and_column_look_is_compared_and_kept_short(tmp_path):
    """Excel が wrapText="0" と書いた配置を「違い」と言わない。同じ見た目の行が何千あっても、書式の本文は1回だけ。"""
    from openpyxl.styles import Alignment, PatternFill, Protection
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 1
    for r in range(3, 1003):
        ws.row_dimensions[r].fill, ws.row_dimensions[r].alignment = PatternFill("solid", fgColor="FFFF00"), Alignment(horizontal="center")
    ws.column_dimensions["C"].protection = Protection(locked=False)
    ws.column_dimensions["C"].alignment = Alignment(horizontal="right")
    ws.column_dimensions["C"].width = 20
    wb.save(tmp_path / "plain.xlsx")
    with zipfile.ZipFile(tmp_path / "plain.xlsx") as a, zipfile.ZipFile(tmp_path / "book.xlsx", "w") as b:
        for n in a.namelist():
            d = a.read(n)
            b.writestr(n, d.replace(b"<alignment ", b'<alignment wrapText="0" shrinkToFit="0" ') if n == "xl/styles.xml" else d)
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")
    made = (tmp_path / "make.py").read_text(encoding="utf-8")
    assert "'3:1002'" in made and made.count("FFFF00") == 1
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True)
    got = openpyxl.load_workbook(tmp_path / "again.xlsx").active
    assert (got.row_dimensions[1002].fill.fgColor.rgb, got.row_dimensions[1003].has_style) == ("00FFFF00", False)
    assert (got.column_dimensions["C"].protection.locked, got.column_dimensions["C"].alignment.horizontal) == (False, "right")


def test_diff_reports_a_lost_whole_row_look(tmp_path):
    sys.path.insert(0, str(TOOL.parent))
    import xlsx2py
    from openpyxl.styles import PatternFill
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(tmp_path / "b.xlsx")
    wb.active.row_dimensions[4].fill = PatternFill("solid", fgColor="FFFF00")
    wb.save(tmp_path / "a.xlsx")
    assert xlsx2py.diff(tmp_path / "a.xlsx", tmp_path / "b.xlsx") == ["Sheet: 列幅・行の高さ・非表示・列や行まるごとの書式"]


def test_works_with_openpyxl_outside_the_standard_place(tmp_path):
    """pip install --user のように、-I では見えない場所にある openpyxl でも、できた .py を試せる。"""
    home = Path(openpyxl.__file__).parents[1]
    (tmp_path / "lib").mkdir()
    for n in ("openpyxl", "et_xmlfile"):
        shutil.copytree(home / n, tmp_path / "lib" / n)
    subprocess.run([sys.executable, "-m", "venv", "--without-pip", "v"], cwd=tmp_path, check=True)
    py = next(p for p in (tmp_path / "v/bin/python", tmp_path / "v/Scripts/python.exe") if p.exists())
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(tmp_path / "book.xlsx")
    r = subprocess.run([str(py), str(TOOL), "book.xlsx", "make.py"], cwd=tmp_path, capture_output=True, env={**os.environ, "PYTHONPATH": str(tmp_path / "lib")})
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8", "replace")
