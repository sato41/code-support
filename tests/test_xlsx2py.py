"""xlsx2py.py のテスト。変換した .py が動き、同じ中身の Excel を作り直せることを確かめる。"""
import datetime
import os
import re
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


def edit(src, dst, part, *pairs):
    """Excel のほかの部品はそのままに、1つの XML の文字だけを替える（openpyxl が書かない形を作る）。"""
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(dst, "w") as b:
        for n in a.namelist():
            d = a.read(n)
            if n == part:
                d = d.replace(b" />", b"/>")      # lxml が無いと、openpyxl は「/>」の前に空白を入れて書く
            for old, new in pairs if n == part else ():
                old = old.replace(b" />", b"/>")
                assert old in d
                d = d.replace(old, new)
            b.writestr(n, d)


SHEET = "xl/worksheets/sheet1.xml"


def test_cells_and_rows_cleared_on_a_coloured_row_or_column_stay_clear(tmp_path):
    """色の付いた行や列の上で、色を消したセルや行。openpyxl は標準の書式の空セルを書かず、下の色が出てしまう。"""
    from openpyxl.styles import PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["C3"], ws["D3"] = 1, 7, 8
    ws.row_dimensions[3].fill = ws.column_dimensions["F"].fill = PatternFill("solid", fgColor="FFFF00")
    ws["F5"], ws["A6"] = 7, 1
    wb.save(tmp_path / "plain.xlsx")
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", SHEET,
         (b'<c r="C3" t="n"><v>7</v></c>', b'<c r="C3"/>'), (b'<c r="F5" t="n"><v>7</v></c>', b'<c r="F5"/>'), (b'<row r="6">', b'<row r="6" s="0" customFormat="1">'))
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True)
    got = openpyxl.load_workbook(tmp_path / "again.xlsx").active
    assert {(3, 3), (5, 6)} <= set(got._cells) and got["C3"].fill.fill_type is got["F5"].fill.fill_type is None
    assert got.row_dimensions[6]._style is not None and got.row_dimensions[6].fill.fill_type is None
    # 消えたときに黙らない
    sys.path.insert(0, str(TOOL.parent))
    import xlsx2py
    edit(tmp_path / "book.xlsx", tmp_path / "lost.xlsx", SHEET, (b'<c r="C3"/>', b""), (b'<c r="F5"/>', b""))
    assert xlsx2py.diff(tmp_path / "book.xlsx", tmp_path / "lost.xlsx") == ["Sheet: 書式 2 か所（C3, F5）"]
    edit(tmp_path / "book.xlsx", tmp_path / "lost2.xlsx", SHEET, (b' s="0" customFormat="1"', b""))
    assert xlsx2py.diff(tmp_path / "book.xlsx", tmp_path / "lost2.xlsx") == ["Sheet: 列幅・行の高さ・非表示・列や行まるごとの書式"]


def test_diff_reports_a_lost_whole_column_look_but_not_a_plain_one(tmp_path):
    sys.path.insert(0, str(TOOL.parent))
    import xlsx2py
    from openpyxl.styles import Alignment, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws.column_dimensions["C"].width = 20
    ws.row_dimensions[4].alignment = Alignment(wrapText=False, indent=1)
    wb.save(tmp_path / "b.xlsx")
    ws.column_dimensions["C"].fill = PatternFill("solid", fgColor="FFFF00")
    wb.save(tmp_path / "a.xlsx")
    assert xlsx2py.diff(tmp_path / "a.xlsx", tmp_path / "b.xlsx") == ["Sheet: 列幅・行の高さ・非表示・列や行まるごとの書式"]
    edit(tmp_path / "b.xlsx", tmp_path / "plain.xlsx", "xl/styles.xml", (b'<alignment indent="1"/>', b'<alignment horizontal="general" wrapText="0"/>'))      # 番号は違うが、標準と同じ見た目の行
    r = run(tmp_path, "plain.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")


@pytest.mark.parametrize("flag", [b"", b' customFormat="0"'])
def test_row_look_that_is_not_in_force_is_left_out(tmp_path, flag):
    """customFormat の無い行の書式番号は、Excel では効かない。作り直した行に色を付けない。"""
    from openpyxl.styles import PatternFill
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.active.row_dimensions[3].fill = PatternFill("solid", fgColor="FFFF00")
    wb.save(tmp_path / "plain.xlsx")
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", SHEET, (b' customFormat="1"', flag))
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")
    assert "FFFF00" not in (tmp_path / "make.py").read_text(encoding="utf-8")


def test_print_options_libreoffice_spells_out_are_not_a_difference(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.active.oddHeader.center.text = "表"
    wb.active.print_options.horizontalCentered = True
    wb.save(tmp_path / "plain.xlsx")
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", SHEET, (b'<printOptions ', b'<printOptions gridLinesSet="true" headings="false" '), (b"<headerFooter>", b'<headerFooter differentFirst="false" differentOddEven="false">'))
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")


@pytest.mark.parametrize("old, new", [
    (b"<headerFooter>", b'<headerFooter alignWithMargins="0">'),
    (b"<headerFooter>", b'<headerFooter scaleWithDoc="0">'),
    (b"<printOptions ", b'<printOptions gridLinesSet="0" '),
])
def test_print_options_that_do_matter_are_a_difference(tmp_path, old, new):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.active.oddHeader.center.text = "表"
    wb.active.print_options.gridLines = True
    wb.save(tmp_path / "plain.xlsx")
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", SHEET, (old, new))
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 1 and "Sheet: 印刷設定" in r.stdout.decode("utf-8")


def test_all_six_parts_of_a_look_reach_every_column_of_a_band(tmp_path):
    from openpyxl.styles import Alignment, Border, PatternFill, Protection, Side
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["D2"], ws["F9"] = 1, 7, 1
    for d in (ws.column_dimensions["C"], ws.row_dimensions[7]):
        d.font, d.fill, d.border, d.alignment, d.number_format, d.protection = Font(name="Arial", sz=9, b=True), PatternFill("solid", fgColor="FFFF00"), \
            Border(left=Side("thin")), Alignment(horizontal="right"), "0.0%", Protection(locked=False)
    ws.column_dimensions["C"].min, ws.column_dimensions["C"].max, ws.column_dimensions["C"].width = 3, 5, 20
    wb.save(tmp_path / "plain.xlsx")
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", SHEET, (b'<c r="D2" t="n"><v>7</v></c>', b'<c r="D2"/>'))      # 束の2列目で色を消したセル
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True)
    got = openpyxl.load_workbook(tmp_path / "again.xlsx").active
    for d in (got.column_dimensions["C"], got.row_dimensions[7]):
        assert (d.font.name, d.font.sz, d.font.b, d.fill.fgColor.rgb, d.border.left.style, d.alignment.horizontal, d.number_format, d.protection.locked) == \
            ("Arial", 9, True, "00FFFF00", "thin", "right", "0.0%", False)
    assert (got.column_dimensions["C"].min, got.column_dimensions["C"].max) == (3, 5) and got._cells[2, 4].fill.fill_type is None


def test_comment_where_no_cell_is_written(tmp_path):
    """まだ何も入れていない所へのメモ。セルがファイルに無く、例外で止まっていた。色の付いた行の上なら、その色のまま。"""
    from openpyxl.comments import Comment
    from openpyxl.styles import PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 1
    ws.row_dimensions[3].fill = PatternFill("solid", fgColor="FFFF00")
    ws["B2"].comment, ws["B3"].comment = Comment("メモ", "x"), Comment("メモ", "x")
    wb.save(tmp_path / "plain.xlsx")
    with zipfile.ZipFile(tmp_path / "plain.xlsx") as z:
        body = z.read(SHEET)
    cells = [m for m in re.findall(rb'<c r="B[23]"[^>]*/>|<c r="B[23]"[^>]*></c>', body)]
    assert len(cells) == 2
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", SHEET, *((c, b"") for c in cells))
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True)
    got = openpyxl.load_workbook(tmp_path / "again.xlsx").active
    assert (got["B2"].comment.text, got["B2"].fill.fill_type, got["B3"].comment.text, got["B3"].fill.fgColor.rgb) == ("メモ", None, "メモ", "00FFFF00")


def test_planted_modules_next_to_the_book_are_not_loaded(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(tmp_path / "book.xlsx")
    for n in ("runpy", "json", "calendar", "openpyxl"):
        (tmp_path / f"{n}.py").write_text("raise SystemExit('PLANTED')", encoding="utf-8")
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0 and b"PLANTED" not in r.stdout + r.stderr


@pytest.mark.parametrize("cell", [b"", b'<c r="B2"/>'])
def test_link_on_an_empty_cell_adds_no_text(tmp_path, cell):
    """openpyxl は、空のセルのリンクを読むとリンク先を値に入れる。作り直した Excel に、元に無い文字を出さない。"""
    from openpyxl.worksheet.hyperlink import Hyperlink
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B2"], ws["C2"] = 1, 7, "字"
    ws["B2"].hyperlink = Hyperlink(ref="B2", location="Sheet!A1")
    ws["C2"].hyperlink = "https://example.com/"
    wb.save(tmp_path / "plain.xlsx")
    with zipfile.ZipFile(tmp_path / "plain.xlsx") as z:
        old = re.search(rb'<c r="B2".*?</c>', z.read(SHEET))[0]
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", SHEET, (old, cell))
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True)
    with zipfile.ZipFile(tmp_path / "again.xlsx") as z:
        body = z.read(SHEET)
    assert re.search(rb'<c r="B2"[^>]*(/>|></c>)', body) and b'location="Sheet!A1"' in body
    got = openpyxl.load_workbook(tmp_path / "again.xlsx").active
    assert (got["C2"].value, got["C2"].hyperlink.target) == ("字", "https://example.com/")
    # リンクが消えたら黙らない
    sys.path.insert(0, str(TOOL.parent))
    import xlsx2py
    edit(tmp_path / "book.xlsx", tmp_path / "lost.xlsx", SHEET, (b'<hyperlink ref="B2" location="Sheet!A1"/>', b""))
    assert xlsx2py.diff(tmp_path / "book.xlsx", tmp_path / "lost.xlsx") == ["Sheet: リンク・メモ 1 か所（B2）"]


def test_plain_cells_with_values_and_rows_without_a_number_keep_their_own_look(tmp_path):
    """LibreOffice は、番号の無いセルに行の色を当てて見せる。色を消した値のセルにも番号を書く。"""
    from openpyxl.styles import PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A3"], ws["A6"] = 1, 1
    ws.row_dimensions[3].fill = ws.column_dimensions["C"].fill = PatternFill("solid", fgColor="FFFF00")
    wb.save(tmp_path / "plain.xlsx")
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", SHEET, (b'<row r="6">', b'<row r="6" customFormat="1">'))
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True)
    with zipfile.ZipFile(tmp_path / "again.xlsx") as z:
        body = z.read(SHEET)
    assert re.search(rb'<c r="A3" s="[1-9]', body) and re.search(rb'<row r="6"[^>]* customFormat="1"', body)


def test_values_and_looks_hidden_under_a_merge_survive(tmp_path):
    """結合の下に隠れた値は、見えないが式からは使われる。消えると合計が変わる。"""
    from openpyxl.styles import Border, PatternFill, Side
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"], ws["C1"], ws["A2"], ws["B2"], ws["E4"] = 1, 5, "=SUM(A1:B1)", "字", "=A1*2", 9
    ws["B1"].border, ws["B2"].number_format = Border(right=Side("thick")), "0.00"
    ws.row_dimensions[4].fill = PatternFill("solid", fgColor="FFFF00")
    for a in ("A1:B1", "A2:B2", "A4:D4", "G1:XFD1048576"):      # merge_cells だと下の値が消える
        ws.merged_cells.add(a)
    wb.save(tmp_path / "book.xlsx")
    r = run(tmp_path, "book.xlsx", "make.py")
    assert r.returncode == 0, (r.stdout + r.stderr).decode("utf-8")
    lines = (tmp_path / "make.py").read_text(encoding="utf-8").splitlines()
    assert [x.strip() for x in lines if "merged_cells.add" in x] == [
        "ws.merged_cells.add('A1:B1')      # 下に隠れた値がある: B1", "ws.merged_cells.add('A2:B2')      # 下に隠れた値がある: B2",
        "ws.merged_cells.add('A4:D4')", "ws.merged_cells.add('G1:XFD1048576')"]
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True)
    with zipfile.ZipFile(tmp_path / "again.xlsx") as z:
        body = z.read(SHEET)
    b1 = re.search(rb'<c r="B1".*?</c>', body)[0]
    assert b"<v>5</v>" in b1 and b' s="' in b1 and b"<f>A1*2</f>" in body and b'<mergeCell ref="A1:B1"' in body
    # 消えたら黙らない
    sys.path.insert(0, str(TOOL.parent))
    import xlsx2py
    edit(tmp_path / "again.xlsx", tmp_path / "lost.xlsx", SHEET, (b1, b1.replace(b"<v>5</v>", b"")))
    assert xlsx2py.diff(tmp_path / "book.xlsx", tmp_path / "lost.xlsx") == ["Sheet: 値・式 1 か所（B1）"]


def test_empty_text_in_a_chart_stays_empty(tmp_path):
    """openpyxl は、グラフの空の文字を None という文字に変える。変換した .py では空のまま残す。"""
    from openpyxl.chart import BarChart, Reference
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in range(1, 4):
        ws.append([r])
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=1, min_row=1, max_row=3))
    ch.title = "XYZ"
    ws.add_chart(ch, "C2")
    wb.save(tmp_path / "plain.xlsx")
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", "xl/charts/chart1.xml", (b">XYZ<", b"><"))
    r = subprocess.run([sys.executable, str(TOOL), "book.xlsx", "make.py"], cwd=tmp_path, capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stdout + r.stderr
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True, capture_output=True)
    with zipfile.ZipFile(tmp_path / "again.xlsx") as z:
        assert b"None" not in z.read("xl/charts/chart1.xml")


def test_dates_from_1904_stay_the_same(tmp_path):
    from openpyxl.utils.datetime import CALENDAR_MAC_1904
    wb = openpyxl.Workbook()
    wb.epoch = CALENDAR_MAC_1904
    wb.active["A1"], wb.active["B1"] = datetime.datetime(2020, 1, 5), "=A1+1"
    wb.save(tmp_path / "book.xlsx")
    r = subprocess.run([sys.executable, str(TOOL), "book.xlsx", "make.py"], cwd=tmp_path, capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stdout + r.stderr
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True, capture_output=True)
    for name in ("book.xlsx", "again.xlsx"):
        with zipfile.ZipFile(tmp_path / name) as z:
            assert b'date1904="1"' in z.read("xl/workbook.xml") and b"<v>42373</v>" in z.read(SHEET), name
    sys.path.insert(0, str(TOOL.parent))
    import xlsx2py
    wb.epoch = openpyxl.utils.datetime.WINDOWS_EPOCH
    wb.save(tmp_path / "moved.xlsx")
    assert xlsx2py.diff(tmp_path / "book.xlsx", tmp_path / "moved.xlsx") == ["日付の数え始め（1900年か1904年か）"]


def test_error_names_typed_as_text_stay_text(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"], ws["C1"], ws["D1"], ws["E1"] = "#N/A", "#N/A", "=IFERROR(A1,1)", "x#N/A", "#SPILL!"
    ws["A1"].data_type, ws["E1"].data_type = "s", "e"
    wb.save(tmp_path / "book.xlsx")
    r = subprocess.run([sys.executable, str(TOOL), "book.xlsx", "make.py"], cwd=tmp_path, capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stdout + r.stderr
    subprocess.run([sys.executable, "make.py", "again.xlsx"], cwd=tmp_path, check=True, capture_output=True)
    got = openpyxl.load_workbook(tmp_path / "again.xlsx").active
    assert [(c.value, c.data_type) for c in got[1]] == [("#N/A", "s"), ("#N/A", "e"), ("=IFERROR(A1,1)", "f"), ("x#N/A", "s"), ("#SPILL!", "e")]
    ws["A1"].data_type = "e"
    wb.save(tmp_path / "wrong.xlsx")
    sys.path.insert(0, str(TOOL.parent))
    import xlsx2py
    assert xlsx2py.diff(tmp_path / "book.xlsx", tmp_path / "wrong.xlsx") == ["Sheet: 値・式 1 か所（A1）"]


@pytest.mark.parametrize("formula, told", [("PHONETIC(A1)", True), ("LEN(A1)", False)])
def test_lost_readings_are_told_when_a_formula_uses_them(tmp_path, formula, told):
    wb = openpyxl.Workbook()
    wb.active["A1"], wb.active["B1"] = "XYZ", "=" + formula
    wb.save(tmp_path / "plain.xlsx")
    edit(tmp_path / "plain.xlsx", tmp_path / "book.xlsx", SHEET, (b"<t>XYZ</t>", '<t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh>'.encode()))
    r = run(tmp_path, "book.xlsx", "make.py")
    assert ("ふりがな" in r.stdout.decode("utf-8")) == told and r.returncode == int(told)
