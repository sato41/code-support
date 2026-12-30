"""excel_harness.py のテスト。小さなブックを実際に作り、コマンドと同じ入口から動かす。"""
import datetime
import html
import re
import shutil
import subprocess
import tempfile
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.chart import BarChart, Reference

sys.path.insert(0, str(Path(__file__).parents[1] / "excel-work"))
import excel_harness as h  # noqa: E402

needs_office = pytest.mark.skipif(not (shutil.which("soffice") or shutil.which("libreoffice")), reason="LibreOffice が無い")


def make(path="book.xlsx", factor=""):
    wb = openpyxl.Workbook()
    a = wb.active
    a.title = "入力"
    a.append(["品目", "基準値", "数量"])
    for i in range(1, 6):
        a.append([f"品{i}", i * 10, i])
    b = wb.create_sheet("集計")
    b.append(["品目", "小計"])
    for i in range(2, 7):
        b.append([f"=入力!A{i}", f"=入力!B{i}*入力!C{i}{factor}"])
    b["B8"] = "=SUM(B2:B6)"
    wb.create_sheet("まとめ")["B1"] = "=集計!B8*1.1"
    chart = BarChart()
    chart.add_data(Reference(b, min_col=2, min_row=1, max_row=6))
    b.add_chart(chart, "D2")
    wb.save(path)


def edit(**cells):
    wb = openpyxl.load_workbook("book.xlsx")
    for k, v in cells.items():
        s, c = k.rsplit("_", 1)
        wb[s][c] = v
    # openpyxl は読み込んだグラフを保持するので、部品の点検には影響しない
    wb.save("book.xlsx")


def spec(old, new):
    p = Path("spec.md")
    s = p.read_text(encoding="utf-8")
    assert old in s
    p.write_text(s.replace(old, new, 1), encoding="utf-8")


@pytest.fixture
def proj(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    make()
    assert h.main(["init", "book.xlsx"]) == 0
    spec("- 範囲: 集計!*", "- 範囲: 集計!*\n- 確認: 集計!B8 = 550")
    spec("- 範囲: まとめ!*", "- 範囲: まとめ!*\n- 確認: まとめ!B1 = 605 ± 0.001")
    assert h.main(["confirm", "R2", "手計算 10+40+90+160+250=550"]) == 0
    assert h.main(["confirm", "R3", "手計算 550*1.1=605"]) == 0
    capsys.readouterr()
    return tmp_path


def ids(out, title):
    block = out.split(title)[1].split("\n設計項目")[0].split("結果が変わりうる設計項目")[0]
    return re.findall(r"R\d+", block)


def test_without_expected_value_is_not_a_pass(tmp_path, monkeypatch, capsys):
    """触った項目には答えを求める。触っていない項目には求めず、確かめていないとだけ知らせる。"""
    monkeypatch.chdir(tmp_path)
    make()
    h.main(["init", "book.xlsx"])
    capsys.readouterr()
    assert h.main(["check"]) == 0
    assert "前の版から変わっていない項目 2 個は、計算の正しさを確かめていない: R2、R3" in capsys.readouterr().out
    edit(まとめ_B2="=1+2")
    h.main(["confirm", "R3", "式を足した"])
    capsys.readouterr()
    assert h.main(["check"]) == 2
    out = capsys.readouterr().out
    assert "未検証  R3 まとめ: 答えの分かっている値が無い" in out and "未検証  R2" not in out


def test_uncalculated_book_is_not_a_pass(proj, monkeypatch, capsys):
    monkeypatch.setattr(h.shutil, "which", lambda _: None)      # LibreOffice も Excel の計算結果も無い
    assert h.main(["check"]) == 2
    assert "Excel で開いて上書き保存" in capsys.readouterr().out


@needs_office
def test_check_passes_and_save_keeps_a_copy(proj, capsys):
    assert h.main(["check"]) == 0
    assert h.main(["save", "確認の値を足した"]) == 0
    assert (proj / "history_0002_book.xlsx").read_bytes() == (proj / "book.xlsx").read_bytes()
    assert "確認の値を足した" in (proj / "history_LOG.md").read_text(encoding="utf-8")


@needs_office
def test_change_is_traced_to_other_sheets_and_blocks_save_until_confirmed(proj, capsys):
    edit(入力_B2=20)
    assert h.main(["impact"]) == 0
    out = capsys.readouterr().out
    assert "入力!B2: 10 → 20" in out and "まとめ" in out.split("影響を受ける式（")[1]
    assert ids(out, "見直す設計項目") == ["R1"]
    assert set(re.findall(r"R\d+", out.split("結果が変わりうる設計項目")[1])) == {"R2", "R3"}
    assert h.main(["save", "基準値を変えた"]) == 1      # 見直していない・確認の値も合わない
    out = capsys.readouterr().out
    assert "今の値は 560" in out and not (proj / "history_0002_book.xlsx").exists()
    spec("= 550", "= 560")
    spec("= 605", "= 616")
    for i in ("R1", "R2", "R3"):
        h.main(["confirm", i, "基準値20で計算し直した"])
    assert h.main(["save", "基準値を変えた"]) == 0


def test_input_range_may_change_without_review(proj, capsys):
    spec("- 範囲: 入力!*", "- 範囲: 入力!*\n- 入力: 入力!B2:C6")
    h.main(["confirm", "R1", "入力欄を決めた"])
    edit(入力_B3=999)
    h.main(["impact"])
    assert ids(capsys.readouterr().out, "見直す設計項目") == []
    edit(入力_A1="名前")
    h.main(["impact"])
    assert ids(capsys.readouterr().out, "見直す設計項目") == ["R1"]


@pytest.mark.parametrize("cells, expected", [
    ({"まとめ_B2": "=無い!A1"}, "無いシート: 無い"),
    ({"まとめ_B2": "=#REF!+1"}, "壊れた参照"),
    ({"まとめ_B2": "=nashi*2"}, "無い名前: nashi"),
    ({"まとめ_B2": "=XLOOKUP(1,入力!B:B,入力!C:C)"}, "XLOOKUP に _xlfn."),
    ({"まとめ_B2": "=B3", "まとめ_B3": "=SUM(B1:B2)"}, "循環参照: まとめ!B2、まとめ!B3"),
    ({"集計_B4": 90}, "式の列に直接入れた数値: 集計!B4"),
    ({"集計_B4": "=入力!B4*入力!C5"}, "上下と違う式"),
])
def test_formula_problems_are_found(proj, capsys, cells, expected):
    edit(**cells)
    h.main(["check"])
    assert expected in capsys.readouterr().out


@pytest.mark.parametrize("formula", ["=SUM(B$1:B1)", "=_xlfn.XLOOKUP(20,入力!B:B,入力!C:C)", '=IF(入力!B2>1,"(","")', "=SUM(入力!2:3)"])
def test_good_formulas_are_not_reported(proj, capsys, formula):
    edit(まとめ_C5=formula)
    h.main(["confirm", "R3", "式を足して確かめた"])
    capsys.readouterr()
    h.main(["check"])
    assert "NG" not in capsys.readouterr().out


def test_new_sheet_must_be_in_the_spec(proj, capsys):
    wb = openpyxl.load_workbook("book.xlsx")
    wb.create_sheet("追加")["A1"] = "=1+1"
    wb.save("book.xlsx")
    assert h.main(["check"]) == 1
    assert "設計書に無い式: 追加 に 1 個" in capsys.readouterr().out


def test_lost_chart_is_found_even_after_a_wip_copy(proj, capsys):
    wb = openpyxl.load_workbook("book.xlsx")
    wb["集計"]._charts.clear()
    wb.save("book.xlsx")
    assert h.main(["save", "途中", "--wip"]) == 0      # 控えを挟んでも隠れない
    assert h.main(["check"]) == 1
    assert "グラフ 1→0" in capsys.readouterr().out


def test_restore_keeps_a_copy_of_unsaved_work(proj, capsys):
    before = Path("history_0001_book.xlsx").read_bytes()
    edit(入力_B2=77)
    assert h.main(["restore", "1"]) == 0
    assert Path("book.xlsx").read_bytes() == before
    kept = list(Path(".").glob("history_replaced_*_book.xlsx"))
    assert len(kept) == 1 and openpyxl.load_workbook(kept[0])["入力"]["B2"].value == 77


def test_broken_book_can_be_kept_and_restored(proj, capsys):
    Path("book.xlsx").write_bytes(b"broken")
    Path("spec.md").unlink()
    assert h.main(["check"]) == 1
    assert h.main(["save", "壊れた状態", "--wip"]) == 0
    assert h.main(["restore", "1"]) == 0
    assert Path("spec.md").exists() and h.Book(Path("book.xlsx")).formulas


def test_tampered_history_is_refused(proj, capsys):
    make("history_0001_book.xlsx", "*3")
    assert h.main(["impact"]) == 1
    assert "保存したときと違う" in capsys.readouterr().err


def test_brief_has_rules_and_formulas_of_a_small_book_in_one_piece(proj, capsys):
    spec("- （本人に直されたこと・守る約束を1行ずつ）", "- 小計は整数")
    h.main(["confirm", "R3", "変わっていない"])
    capsys.readouterr()
    h.main(["brief", "倍率を変える"])
    out = capsys.readouterr().out
    assert "倍率を変える" in out and "小計は整数" in out and "=SUM(B2:B6)" in out and ("AI への決まり" in out or "AGENTS.md に書いてある。先に読む" in out) and len(out) <= h.PAGE
    assert out.rstrip().splitlines()[-1].startswith("―― 終わり（1/1 ページ）")
    h.main(["brief", "--id", "R2"])
    out = capsys.readouterr().out
    assert "=SUM(B2:B6)" in out and "もとにしている項目: R1 入力" in out and "結果が変わりうる項目: R3 まとめ" in out


def big(rows=400):
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb["集計"]
    for r in range(10, 10 + rows):
        ws.cell(r, 1, f"行{r}")
        ws.cell(r, 3, f"=B{r}*{r}+入力!B2")
    ws["E5"] = "手数料"
    for r in range(50, 90):
        wb["入力"].cell(r, 1, r)
    wb.save("book.xlsx")


def test_brief_of_a_big_book_is_an_index_and_pages_lose_nothing(proj, capsys):
    big()
    capsys.readouterr()
    h.main(["brief", "手数料を足す", "--max", "3000"])
    out = capsys.readouterr().out
    assert len(out) <= 3000 and "R2 集計" in out and "「手数料」 1 か所: 集計!E5（R2）" in out and "決まりは AGENTS.md（先に読む）" in out
    total = int(re.search(r"R2 集計｜.*｜(\d+) ページ", out)[1])
    got = ""
    for n in range(1, total + 1):
        assert h.main(["brief", "--id", "R2", "--page", str(n), "--max", "3000"]) == 0
        page = capsys.readouterr().out
        assert len(page) <= 3000 and f"―― 終わり（{n}/{total} ページ）" in page
        got += page
    assert all(f"=B{r}*{r}+入力!B2" in got for r in range(10, 410))
    assert h.main(["brief", "--id", "R2", "--page", str(total + 1), "--max", "3000"]) == 1


def test_brief_says_what_it_left_out_and_cell_shows_it(proj, capsys):
    big()
    capsys.readouterr()
    h.main(["brief", "--id", "R1"])
    out = capsys.readouterr().out
    assert '（53〜88 行の値 36 行は省いた。見るときは brief --cell "入力!A53:A88"）' in out
    h.main(["brief", "--cell", "入力!A53:A88"])
    assert "入力!A70: 70" in capsys.readouterr().out
    h.main(["brief", "--cell", "集計!B8"])
    out = capsys.readouterr().out
    assert "見ている先: 集計!B2:B6" in out and "使っている式 1 個: まとめ!B1" in out
    h.main(["brief", "--find", "手数料", "SUM("])
    out = capsys.readouterr().out
    assert "R2 集計!E5: 手数料" in out and "R2 集計!B8: =SUM(B2:B6)" in out


def test_very_long_formula_is_not_shortened(proj, capsys):
    edit(まとめ_D1="=" + "+".join(f"入力!B{r}" for r in range(2, 700)))
    capsys.readouterr()
    text = ""
    for n in range(1, 6):
        if h.main(["brief", "--id", "R3", "--page", str(n), "--max", "2000"]) == 0:
            page = capsys.readouterr().out
            assert len(page) <= 2000
            text += "".join(x.replace("（続き）", "") for x in page.splitlines()[1:-1] if not x.startswith("[シート"))
    assert "入力!B350+入力!B351" in text and "入力!B699" in text


def test_brief_files_replace_only_their_own_old_files(proj, capsys):
    Path("brief_メモ.md").write_text("自分のメモ", encoding="utf-8")
    Path("brief_R9_1.md").write_text("古い", encoding="utf-8")
    assert h.main(["brief", "手数料を足す", "--files"]) == 0
    assert {x.name for x in Path(".").glob("brief_*")} == {"brief_メモ.md", "brief_00_index.md", "brief_01_rules.md", "brief_R1_1.md", "brief_R2_1.md", "brief_R3_1.md"}
    assert h.main(["save", "x", "--wip"]) == 0 and not list(Path(".").glob("history_*R1_1*"))


def test_everything_is_beside_the_book_and_no_folder_is_made(proj, monkeypatch):
    """フォルダを作れない環境でも動く。"""
    def refuse(*a, **k):
        raise PermissionError("フォルダは作れない")
    monkeypatch.setattr(h.os, "mkdir", refuse)
    edit(入力_B2=20)
    assert h.main(["save", "控え", "--wip"]) == 0 and h.main(["restore", "1"]) == 0 and h.main(["brief", "x", "--files"]) == 0
    assert not [x for x in Path(".").iterdir() if x.is_dir()]
    assert {"history_state.json", "history_LOG.md", "history_0001_book.xlsx", "history_0002_book.xlsx"} <= {x.name for x in Path(".").iterdir()}


@needs_office
def test_history_folder_of_the_former_version_is_used_as_it_is(proj, capsys):
    assert h.main(["save", "前の版で作った"]) == 0
    Path("history").mkdir()
    for x in list(Path(".").glob("history_*")):
        x.rename(Path("history") / x.name[len("history_"):])
    edit(入力_B2=20)
    capsys.readouterr()
    assert h.main(["save", "続き", "--wip"]) == 0 and h.main(["restore", "2"]) == 0
    assert Path("history/0003_book.xlsx").exists() and not list(Path(".").glob("history_*"))
    assert h.main(["init", "book.xlsx"]) == 1


def test_start_never_overwrites_leftover_history(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    make()
    Path("history_0001_book.xlsx").write_bytes(b"old")
    assert h.main(["init", "book.xlsx"]) == 1
    assert Path("history_0001_book.xlsx").read_bytes() == b"old" and "別の場所へ移して" in capsys.readouterr().err


def test_history_copy_of_a_py_is_not_a_part_of_the_source(pyproj):
    Path("make.py").write_text(SMALL_PY.replace("= 10", "= 11"), encoding="utf-8")
    h.main(["save", "途中", "--wip"])
    assert h.Project(Path.cwd()).tracked() == ["book.xlsx", "spec.md", "make.py"]


PY = "import sys; sys.path.insert(0, {d!r})\nimport test_excel_harness as t\nt.make(sys.argv[1], {f!r})\n"


def test_py_source_rebuilds_but_never_overwrites_hand_edits(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    d = str(Path(__file__).parent)
    Path("make.py").write_text(PY.format(d=d, f=""), encoding="utf-8")
    assert h.main(["init", "book.xlsx", "--py", "make.py"]) == 0
    Path("make.py").write_text(PY.format(d=d, f="*2"), encoding="utf-8")
    assert h.main(["impact"]) == 0
    assert "集計!B2:B6（5セル）" in capsys.readouterr().out
    edit(入力_B2=5)      # .py を通さず値を直した
    for f in ("*2", "*3"):      # .py が同じでも、変わっていても止まる
        Path("make.py").write_text(PY.format(d=d, f=f), encoding="utf-8")
        assert h.main(["impact"]) == 1
        assert "入力!B2" in capsys.readouterr().err
    assert openpyxl.load_workbook("book.xlsx")["入力"]["B2"].value == 5


def test_py_source_look_edited_by_hand_is_kept_and_look_in_py_is_applied(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    d = str(Path(__file__).parent)
    Path("make.py").write_text(PY.format(d=d, f=""), encoding="utf-8")
    h.main(["init", "book.xlsx", "--py", "make.py"])
    wb = openpyxl.load_workbook("book.xlsx")
    wb["集計"].column_dimensions["A"].width = 44      # 本人が Excel で幅を直した
    wb.save("book.xlsx")
    h.main(["impact"])
    assert openpyxl.load_workbook("book.xlsx")["集計"].column_dimensions["A"].width == 44      # .py が同じなら触らない
    look = "import openpyxl\nw = openpyxl.load_workbook(sys.argv[1]); w['集計'].column_dimensions['B'].width = 33; w.save(sys.argv[1])\n"
    Path("make.py").write_text(PY.format(d=d, f="") + look, encoding="utf-8")
    capsys.readouterr()
    h.main(["impact"])
    assert "前のブックの控え" in capsys.readouterr().err
    assert openpyxl.load_workbook("book.xlsx")["集計"].column_dimensions["B"].width == 33      # 見た目だけの変更も反映される
    kept = next(Path(".").glob("history_replaced_*_book.xlsx"))
    assert openpyxl.load_workbook(kept)["集計"].column_dimensions["A"].width == 44


def test_names_tables_and_untraceable(proj, capsys):
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.table import Table
    wb = openpyxl.load_workbook("book.xlsx")
    wb.defined_names["基準値"] = DefinedName("基準値", attr_text="入力!$B$2:$B$6")
    wb["入力"].add_table(Table(displayName="表1", ref="A1:C6"))
    wb["まとめ"]["C1"], wb["まとめ"]["C2"], wb["まとめ"]["C3"] = "=SUM(基準値)", "=SUM(表1[数量])", '=INDIRECT("入力!B2")'
    wb.save("book.xlsx")
    b = h.Book(Path("book.xlsx"))
    assert ("まとめ", 1, 3) in b.dependents({("入力", 3, 2)}) and ("まとめ", 2, 3) in b.dependents({("入力", 3, 3)})
    h.main(["impact"])
    assert "たどれていない参照がある" in capsys.readouterr().out


def test_formulas_turned_into_values_are_not_a_pass(proj, capsys):
    wb = openpyxl.load_workbook("book.xlsx")
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.value = 1
    wb.save("book.xlsx")
    for i in ("R2", "R3"):
        h.main(["confirm", i, "見ずに確認したことにする"])
    capsys.readouterr()
    assert h.main(["check"]) == 1
    out = capsys.readouterr().out
    assert "値に変わった式 12 個" in out and "R2 の確認が合わない" in out


@needs_office
def test_error_values_block_unless_allowed(proj, capsys):
    edit(まとめ_B3="=1/0")
    h.main(["confirm", "R3", "式を足した"])
    assert h.main(["check"]) == 1
    assert "エラー値の式 1 個" in capsys.readouterr().out
    spec("- 範囲: まとめ!*", "- 範囲: まとめ!*\n- エラー可: まとめ!B3")
    h.main(["confirm", "R3", "わざと出している"])
    assert h.main(["check"]) == 0


@needs_office
def test_item_without_expected_value_is_named(proj, capsys):
    edit(まとめ_B2="=1+2")
    spec("- 確認: まとめ!B1 = 605 ± 0.001", "")
    h.main(["confirm", "R3", "確認の値を消した"])
    assert h.main(["check"]) == 2
    assert "未検証  R3" in capsys.readouterr().out
    spec("- 範囲: まとめ!*", "- 範囲: まとめ!*\n- 確認: なし（端末の値しか無い）")
    h.main(["confirm", "R3", "確かめようが無い"])
    assert h.main(["check"]) == 0
    assert "「確認: なし」の項目 1 個は、計算の正しさを確かめていない: R3 まとめ" in capsys.readouterr().out


@needs_office
def test_deleting_the_expected_value_does_not_open_the_gate(proj, capsys):
    assert h.main(["save", "出発点"]) == 0
    for new in ("", "- 確認: なし（合わないので外した）"):
        text = Path("spec.md").read_text(encoding="utf-8")
        spec("- 確認: まとめ!B1 = 605 ± 0.001", new)
        h.main(["confirm", "R3", "確認の行を外した"])
        capsys.readouterr()
        assert h.main(["check"]) == 1
        assert "R3: 前の版にあった「確認」が無くなり" in capsys.readouterr().out
        Path("spec.md").write_text(text, encoding="utf-8")
    spec("まとめ!B1 = 605 ± 0.001", "まとめ!B1 = 605")      # 書き方を変えただけなら止めない
    h.main(["confirm", "R3", "幅を外しても合う"])
    assert h.main(["check"]) == 0


def test_pass_without_libreoffice_when_excel_saved_results(proj, monkeypatch, capsys):
    """Excel で上書き保存したブック（計算結果入り）なら、LibreOffice が無くても合格できる。"""
    import zipfile
    monkeypatch.setattr(h.shutil, "which", lambda _: None)
    results = {"集計": {**{f"A{i}": f"品{i - 1}" for i in range(2, 7)}, "B2": 10, "B3": 40, "B4": 90, "B5": 160, "B6": 250, "B8": 550},
               "まとめ": {"B1": 605}}
    with zipfile.ZipFile("book.xlsx") as z:
        data = {n: z.read(n) for n in z.namelist()}
    for n, sheet in (("xl/worksheets/sheet2.xml", "集計"), ("xl/worksheets/sheet3.xml", "まとめ")):
        def fill(m, vals=results[sheet]):
            v = vals[m[1]]
            return f'<c r="{m[1]}"{" t=" + chr(34) + "str" + chr(34) if isinstance(v, str) else ""}>{m[2]}<v>{v}</v></c>'
        data[n] = re.sub(r'<c r="([A-Z]+\d+)"[^>]*>(<f>[^<]*</f>)<v ?/?>(?:</v>)?</c>', fill, data[n].decode()).encode()
    data["xl/workbook.xml"] = re.sub(rb"<calcPr[^>]*>", b'<calcPr calcId="191029"/>', data["xl/workbook.xml"])
    with zipfile.ZipFile("book.xlsx", "w") as z:
        for n, v in data.items():
            z.writestr(n, v)
    assert h.uncalculated(Path("book.xlsx")) == 0
    assert h.main(["check"]) == 0
    assert h.main(["save", "Excel で計算した"]) == 0


def test_table_columns_are_not_loops_and_are_traced_by_column(proj, capsys):
    from openpyxl.worksheet.table import Table
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb.create_sheet("明細")
    ws.append(["基準値", "数量", "小計"])
    for i in range(2, 5):
        ws.append([i, 2, "=表1[[#This Row],[基準値]]*表1[[#This Row],[数量]]"])
    ws["C5"] = "=SUBTOTAL(109,表1[小計])"
    ws["E1"], ws["E2"], ws["E3"] = "=ROW(E1)", "=SUM(表1[[基準値]:[数量]])", "=SUM(表1[無い列])"
    t = Table(displayName="表1", ref="A1:C5", totalsRowCount=1)
    ws.add_table(t)
    wb.save("book.xlsx")
    b = h.Book(Path("book.xlsx"))
    assert b.loops() == []
    assert set(b.dependents({("明細", 3, 1)})) == {("明細", 3, 3), ("明細", 5, 3), ("明細", 2, 5)}
    h.main(["check"])
    assert "無い表の列: 表1[無い列]: 明細!E3" in capsys.readouterr().out


def test_changed_name_definition_is_an_impact(proj, capsys):
    from openpyxl.workbook.defined_name import DefinedName

    def define(text):
        wb = openpyxl.load_workbook("book.xlsx")
        wb.defined_names["倍率"] = DefinedName("倍率", attr_text=text)
        wb["まとめ"]["B1"] = "=集計!B8*倍率"
        wb.save("book.xlsx")
    define("1.1")
    h.main(["confirm", "R3", "倍率を名前にした"])
    capsys.readouterr()
    h.main(["impact"])
    assert "R3" not in capsys.readouterr().out.split("見直す設計項目")[1].split("結果が")[0]
    define("1.08")
    h.main(["impact"])
    out = capsys.readouterr().out
    assert "名前 倍率: （空） → 1.08" in out
    assert ids(out, "見直す設計項目") == ["R3"]


def test_input_label_does_not_hide_formula_changes_and_stray_cells_are_noted(proj, capsys):
    spec("- 範囲: 集計!*", "- 範囲: 集計!B2:B8\n- 入力: 集計!*")
    h.main(["confirm", "R2", "範囲をせばめた"])
    edit(集計_B8="=SUM(B2:B5)", 集計_D20=7)
    capsys.readouterr()
    h.main(["check"])
    out = capsys.readouterr().out
    assert "NG  R2 集計: 前に確かめたあと" in out and "入っていないセルが変わった: 集計!D20" in out


def test_interrupted_save_does_not_block_the_next_one(proj, capsys):
    Path("history_0002_book.xlsx").write_bytes(b"half")      # 途中で落ちた写し
    assert h.main(["save", "控え", "--wip"]) == 0
    assert Path("history_0002_book.xlsx").read_bytes() == Path("book.xlsx").read_bytes()


def test_validation_kept_by_excel_in_the_extension_is_read(proj, capsys):
    """Excel が拡張部分に書く「別シートを見る入力規則」。openpyxl で保存し直すと消えるので、消えたことも見つける。"""
    import zipfile
    ext = ('<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
           '<x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1"><x14:dataValidation type="list" allowBlank="1" '
           'showErrorMessage="1"><x14:formula1><xm:f>入力!$A$2:$A$6</xm:f></x14:formula1><xm:sqref>D1:D3</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>')
    with zipfile.ZipFile("book.xlsx") as z:
        data = {n: z.read(n) for n in z.namelist()}
    data["xl/worksheets/sheet3.xml"] = data["xl/worksheets/sheet3.xml"].replace(b"</worksheet>", ext.encode() + b"</worksheet>")
    with zipfile.ZipFile("book.xlsx", "w") as z:
        for n, v in data.items():
            z.writestr(n, v)
    b = h.Book(Path("book.xlsx"))
    assert b.rule_refs(("まとめ", "D1:D3"))[0] == [("入力", 2, 1, 6, 1)]
    h.main(["impact"])
    assert "入力規則 まとめ!D1:D3" in capsys.readouterr().out


def test_excel_style_rewrite_of_formulas_is_not_a_change(proj):
    old = h.Book(Path("book.xlsx"))
    edit(集計_B8="=sum(b2:b6)", まとめ_B1="='集計'!b8*1.1")
    assert h.changes(old, h.Book(Path("book.xlsx"))) == {}
    assert h.canonical("='1月'!A1&'a b'!A1&\"sum\"") == "='1月'!A1&'a b'!A1&\"sum\""


@needs_office
def test_lost_parts_need_a_reason_and_leave_a_trace(proj, capsys):
    wb = openpyxl.load_workbook("book.xlsx")
    wb["集計"]._charts.clear()
    wb.save("book.xlsx")
    assert h.main(["save", "整理"]) == 1
    assert h.main(["save", "整理", "--removed-ok", "グラフはもう要らない"]) == 0
    log = Path("history_LOG.md").read_text(encoding="utf-8")
    assert "グラフ 1→0（わざと: グラフはもう要らない）" in log


@needs_office
def test_item_without_answer_must_be_looked_at_when_its_source_changes(proj, capsys):
    spec("- 確認: まとめ!B1 = 605 ± 0.001", "- 確認: なし（端末の値しか無い）")
    h.main(["confirm", "R3", "見た目を確かめた"])
    assert h.main(["check"]) == 0
    edit(集計_B8="=SUM(B2:B5)")
    spec("= 550", "= 300")
    h.main(["confirm", "R2", "合計の範囲を変えた"])
    capsys.readouterr()
    assert h.main(["check"]) == 2
    assert "未検証  R3 まとめ: 式は同じだが" in capsys.readouterr().out
    h.main(["confirm", "R3", "330 で妥当と見た"])
    assert h.main(["check"]) == 0


def test_no_expected_value_needs_a_reason(proj, capsys):
    spec("- 確認: まとめ!B1 = 605 ± 0.001", "- 確認: なし")
    h.main(["confirm", "R3", "理由を書いていない"])
    h.main(["check"])
    assert "未検証  R3 まとめ: 答えの分かっている値が無い" in capsys.readouterr().out


def test_name_used_only_by_macro_and_unowned_rules_are_noticed(proj, capsys):
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation

    def define(ref):
        wb = openpyxl.load_workbook("book.xlsx")
        wb.defined_names["対象"] = DefinedName("対象", attr_text=ref)
        wb.save("book.xlsx")
    Path("vba_a.txt").write_text("' 貼る場所: 標準モジュール\nSub A()\nRange(\"対象\").Value = 1\nEnd Sub\n", encoding="utf-8")
    spec("- 範囲: まとめ!*", "- 範囲: まとめ!B1\n- マクロ: vba_a.txt")
    define("入力!$B$2")
    h.main(["confirm", "R3", "マクロを足した"])
    define("入力!$C$2")
    wb = openpyxl.load_workbook("book.xlsx")
    dv = DataValidation(type="whole", operator="lessThan", formula1="9")
    dv.add("H9")
    wb["まとめ"].add_data_validation(dv)
    wb.save("book.xlsx")
    capsys.readouterr()
    h.main(["check"])
    out = capsys.readouterr().out
    assert "NG  R3 まとめ: 前に確かめたあと" in out and "関わらない名前・入力規則が変わった: 入力規則 まとめ!H9" in out


@needs_office
def test_macro_handover_never_says_to_overwrite_the_old_xlsm(proj, capsys):
    Path("vba_a.txt").write_text("' 貼る場所: ThisWorkbook\nSub A()\nEnd Sub\n", encoding="utf-8")
    spec("- 範囲: まとめ!*", "- 範囲: まとめ!*\n- マクロ: vba_a.txt")
    h.main(["confirm", "R3", "マクロを足した"])
    assert h.main(["save", "マクロを足した"]) == 0
    out = capsys.readouterr().out
    assert "book_v2.xlsm" in out and "上書きしない" in out and "貼る場所: ThisWorkbook" in out
    assert "元の .xlsm は消さないで" in Path("AGENTS.md").read_text(encoding="utf-8")


SMALL_PY = """import sys, openpyxl
wb = openpyxl.Workbook()
wb.active.title = "計算"
wb.active["A1"] = 10
wb.active["B1"] = "=A1*2"
wb.save(sys.argv[1])
"""


@pytest.fixture
def pyproj(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    Path("make.py").write_text(SMALL_PY, encoding="utf-8")
    assert h.main(["init", "book.xlsx", "--py", "make.py"]) == 0


def test_restored_wip_with_newer_py_is_rebuilt(pyproj):
    Path("make.py").write_text(SMALL_PY.replace("= 10", "= 11"), encoding="utf-8")
    h.main(["save", "途中", "--wip"])
    h.main(["restore", "2"])
    h.main(["impact"])
    assert openpyxl.load_workbook("book.xlsx").active["A1"].value == 11


def test_restored_wip_with_hand_edit_still_stops(pyproj, capsys):
    edit(計算_A1=99)
    h.main(["save", "途中", "--wip"])
    h.main(["restore", "2"])
    assert h.main(["check"]) == 1
    assert ".py を通さずに直されている" in capsys.readouterr().err
    assert openpyxl.load_workbook("book.xlsx").active["A1"].value == 99


def test_look_made_by_hand_before_init_py_is_kept_and_told(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    Path("make.py").write_text(SMALL_PY, encoding="utf-8")
    wb = openpyxl.Workbook()
    wb.active.title = "計算"
    wb.active["A1"], wb.active["B1"] = 10, "=A1*2"
    wb.active.column_dimensions["A"].width = 44
    wb.save("book.xlsx")
    assert h.main(["init", "book.xlsx", "--py", "make.py"]) == 0
    Path("make.py").write_text(SMALL_PY.replace("= 10", "= 11"), encoding="utf-8")
    h.main(["impact"])
    assert "保存し直されている" in capsys.readouterr().err
    kept = next(Path(".").glob("history_replaced_*_book.xlsx"))
    assert openpyxl.load_workbook(kept).active.column_dimensions["A"].width == 44


def test_data_read_by_py_is_versioned_and_rebuilds(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    Path("data.csv").write_text("10", encoding="utf-8")
    Path("make.py").write_text(SMALL_PY.replace("= 10", '= int(open("data.csv").read())'), encoding="utf-8")
    assert h.main(["init", "book.xlsx", "--py", "make.py"]) == 0
    Path("data.csv").write_text("12", encoding="utf-8")
    h.main(["impact"])
    assert openpyxl.load_workbook("book.xlsx").active["A1"].value == 12
    h.main(["restore", "1"])
    assert Path("data.csv").read_text(encoding="utf-8") == "10"


@pytest.mark.parametrize("formula", ["=SUM(B2:OFFSET(B8,-1,0))", "=SUM(B2:INDEX(B:B,ROW()-1))"])
def test_sum_up_to_the_row_above_is_not_a_loop(proj, capsys, formula):
    edit(集計_B8=formula)
    book = h.Book(Path("book.xlsx"))
    assert book.loops() == []
    assert ("集計", 8, 2) in book.dependents({("集計", 4, 2)})      # 間のセルの変更も届く
    h.main(["check"])
    out = capsys.readouterr().out
    assert "循環参照" not in out and "自分を含む範囲" in out


def test_real_loop_next_to_offset_is_still_found(proj):
    edit(集計_B8="=SUM(B2:B8)+OFFSET(B8,-1,0)")
    assert h.Book(Path("book.xlsx")).loops() == [("集計", 8, 2)]


def test_running_total_in_a_table_and_shrunk_table(proj):
    from openpyxl.worksheet.table import Table
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb["入力"]
    ws["D1"] = "累計"
    for r in range(2, 7):
        ws.cell(r, 4, "=SUM(表1[[#Headers],[基準値]]:表1[[#This Row],[基準値]])")
    ws.add_table(Table(displayName="表1", ref="A1:D6"))
    wb["まとめ"]["B3"] = "=SUM(表1[数量])"
    wb.save("book.xlsx")
    b = h.Book(Path("book.xlsx"))
    assert b.refs(("入力", 4, 4)) == ([("入力", 1, 2, 4, 2)], []) and b.loops() == []
    h.main(["save", "表", "--wip"])
    p = h.Project(Path.cwd())
    p.state["versions"][-1]["kind"] = "合格"
    wb = openpyxl.load_workbook("book.xlsx")
    wb["入力"].tables["表1"].ref = "A1:D4"
    wb.save("book.xlsx")
    assert ("まとめ", 3, 2) in h.impact(p, h.Book(Path("book.xlsx")), h.read_spec(Path.cwd())[1])[1]


def test_expected_text_and_dates(proj):
    import datetime
    book = h.Book(Path("book.xlsx"))
    day = datetime.datetime(2026, 12, 25)
    vals = {("集計", 1, 1): "001", ("集計", 1, 2): day, ("集計", 1, 3): day, ("集計", 1, 4): True, ("集計", 1, 5): 100}
    for good in ("A1 = 001", 'A1 = "001"', "B1 = 集計!C1", "B1 = 2026-12-25", "D1 = TRUE", "E1 = 100"):
        assert h.run_test("集計!" + good, vals, book) is None, good
    for bad in ("A1 = 1", "E1 = 99", "B1 = 2026-12-24", 'E1 = "100.0"'):
        assert h.run_test("集計!" + bad, vals, book), bad


def test_quotes_excel_adds_to_number_formats_are_not_a_change(proj):
    old = h.Book(Path("book.xlsx"))
    for fmt in ("yyyy年m月d日", 'yyyy"年"m"月"d"日"'):
        wb = openpyxl.load_workbook("book.xlsx")
        wb["入力"]["B2"].number_format = fmt
        wb.save("book.xlsx")
        old, before = h.Book(Path("book.xlsx")), old
    assert h.changes(before, old) == {}


@needs_office
@pytest.mark.parametrize("formula", ["=IFERROR(_xlfn.XLOOKUP(20,入力!B:B,入力!C:C),605)", "=SUM(_xlfn._xlws.FILTER(入力!B2:B6,入力!B2:B6>10))",
                                     "=IFERROR(SUM(入力!B2:_xlfn.XLOOKUP(20,入力!B:B,入力!B:B))*0+605,605)"])
def test_wrong_value_hidden_by_iferror_is_not_a_pass(proj, capsys, formula):
    """LibreOffice が知らない関数は IFERROR が隠す。たまたま「確認」と合っても合格にしない。"""
    edit(まとめ_A9=formula, まとめ_B1="=A9")
    h.main(["confirm", "R3", "式を変えて確かめた"])
    capsys.readouterr()
    assert h.main(["check"]) == 2
    out = capsys.readouterr().out
    assert "影響先 2 個" in out and "R3 の確認「まとめ!B1 = 605 ± 0.001」: LibreOffice では計算できない" in out


@needs_office
def test_result_saved_by_libreoffice_is_not_trusted_as_excel(proj, capsys):
    import subprocess
    edit(まとめ_B1="=IFERROR(_xlfn.XLOOKUP(20,入力!B:B,入力!C:C),605)")
    office = shutil.which("soffice") or shutil.which("libreoffice")
    subprocess.run([office, f"-env:UserInstallation={(Path.cwd() / 'lo').as_uri()}", "--headless", "--convert-to", "xlsx", "--outdir", "out", "book.xlsx"],
                   check=True, capture_output=True)
    shutil.copyfile("out/book.xlsx", "book.xlsx")
    assert h.uncalculated(Path("book.xlsx")) == 0
    h.main(["check"])
    assert re.search("計算できない関数.*その影響先 1 個", capsys.readouterr().out)


def test_py_that_writes_the_book_itself_cannot_destroy_it(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    Path("make.py").write_text(SMALL_PY.replace("sys.argv[1]", '"book.xlsx"'), encoding="utf-8")
    wb = openpyxl.Workbook()
    wb.active["A1"] = 99
    wb.save("book.xlsx")
    before = Path("book.xlsx").read_bytes()
    assert h.main(["init", "book.xlsx", "--py", "make.py"]) == 1
    assert Path("book.xlsx").read_bytes() == before and "直接書いた" in capsys.readouterr().err


def test_data_in_a_subfolder_is_versioned_and_rebuilds(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    Path("data").mkdir()
    Path("data/件数.csv").write_text("10", encoding="utf-8")
    Path("make.py").write_text(SMALL_PY.replace("= 10", '= int(open("data/件数.csv").read())'), encoding="utf-8")
    assert h.main(["init", "book.xlsx", "--py", "make.py"]) == 0
    Path("data/件数.csv").write_text("12", encoding="utf-8")
    h.main(["impact"])
    assert openpyxl.load_workbook("book.xlsx").active["A1"].value == 12
    assert h.main(["restore", "1"]) == 0
    assert Path("data/件数.csv").read_text(encoding="utf-8") == "10"
    assert [x.name for x in Path(".").iterdir() if x.is_dir()] == ["data"]


def test_restore_keeps_edits_of_data_no_longer_used(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    for n in ("10月.csv", "11月.csv"):
        Path(n).write_text("1", encoding="utf-8")
    old = SMALL_PY.replace("= 10", '= int(open("10月.csv").read())')
    Path("make.py").write_text(old, encoding="utf-8")
    h.main(["init", "book.xlsx", "--py", "make.py"])
    Path("make.py").write_text(old.replace("10月", "11月"), encoding="utf-8")
    h.main(["save", "11月", "--wip"])
    Path("10月.csv").write_text("手で直した", encoding="utf-8")
    h.main(["restore", "1"])
    assert next(Path(".").glob("history_replaced_*_10月.csv")).read_text(encoding="utf-8") == "手で直した"


@pytest.mark.parametrize("formula", ["=SUM(OFFSET(B8,-6,0):B7)", "=SUM(INDEX(B:B,2):B7)", "=SUM(INDEX(B:B,2):INDEX(B:B,7))"])
def test_range_that_starts_with_a_function(proj, capsys, formula):
    edit(集計_B8=formula)
    book = h.Book(Path("book.xlsx"))
    assert book.loops() == [] and ("集計", 8, 2) in book.dependents({("集計", 4, 2)})
    h.main(["check"])
    out = capsys.readouterr().out
    assert "無い名前" not in out and "循環参照" not in out


def test_quotes_and_case_in_rules_names_and_formats_are_not_a_change(proj):
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation

    def write(sheet, fmt):
        wb = openpyxl.load_workbook("book.xlsx")
        wb["まとめ"].data_validations.dataValidation = []
        dv = DataValidation(type="list", formula1=f"{sheet}!$A$2:$A$6")
        dv.add("D1")
        wb["まとめ"].add_data_validation(dv)
        wb.defined_names["表A"] = DefinedName("表A", attr_text=f"{sheet}!$A$2:$A$6")
        wb["入力"]["B2"].number_format = fmt
        wb.save("book.xlsx")
        return h.Book(Path("book.xlsx"))
    assert write("'入力'", "YYYY-MM-DD").fingerprint() == write("入力", "yyyy\\-mm\\-dd").fingerprint()


def test_times_are_compared(proj):
    import datetime
    vals = {("集計", 1, 1): datetime.datetime(2026, 12, 25, 9), ("集計", 1, 2): datetime.datetime(2026, 12, 25, 18)}
    assert h.run_test("集計!A1 = 集計!B1", vals, h.Book(Path("book.xlsx")))


@needs_office
def test_changed_input_explains_how_to_update_the_answer(proj, capsys):
    spec("- 範囲: 入力!*", "- 範囲: 入力!*\n- 入力: 入力!B2:C6")
    h.main(["confirm", "R1", "入力の範囲を書いた"])
    assert h.main(["save", "入力の範囲を書いた"]) == 0
    edit(入力_B2=20)
    capsys.readouterr()
    assert h.main(["check"]) == 1
    assert "変わったのは「入力」の値だけ" in capsys.readouterr().out
    spec("= 550", "= 560")
    spec("= 605", "= 616")
    for i in ("R2", "R3"):
        h.main(["confirm", i, "20+40+90+160+250=560、560*1.1=616"])
    assert h.main(["save", "基準値の更新"]) == 0


@needs_office
def test_cells_not_covered_by_the_answer_are_looked_at(proj, capsys):
    edit(まとめ_C1=5, 集計_F2="=まとめ!C1*2")
    for i in ("R2", "R3"):
        h.main(["confirm", i, "式を足して確かめた"])
    assert h.main(["save", "足した"]) == 0
    edit(まとめ_C1=6)
    h.main(["confirm", "R3", "定数を変えた"])
    capsys.readouterr()
    assert h.main(["check"]) == 2
    assert "未検証  R2 集計: 式は同じだが" in capsys.readouterr().out


@needs_office
def test_answer_must_point_at_a_formula_of_the_item(proj, capsys):
    spec("- 確認: 集計!B8 = 550", "- 確認: 入力!B2 = 10")
    h.main(["confirm", "R2", "定数だけを見ている"])
    capsys.readouterr()
    assert h.main(["check"]) == 2
    assert "この項目の式を確かめていない" in capsys.readouterr().out


def test_removed_ok_needs_words(proj):
    assert h.main(["check", "--removed-ok", " "]) == 1


def test_guide_for_py_tells_how_to_take_in(pyproj):
    assert ".py に移し" in Path("AGENTS.md").read_text(encoding="utf-8")


def write_book(cells, path="book.xlsx", change=None):
    """{"計!A1": 値} からブックを作る。"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for k, v in cells.items():
        s, c = k.rsplit("!", 1)
        (wb[s] if s in wb.sheetnames else wb.create_sheet(s))[c] = v
    if change:
        change(wb)
    wb.save(path)


def begin(cells, *lines, change=None):
    """始めて、最後のシートの項目に行を足し、全部を確かめたことにする。"""
    write_book(cells, change=change)
    assert h.main(["init", "book.xlsx"]) == 0
    p = Path("spec.md")
    head, mark, tail = p.read_text(encoding="utf-8").rpartition("!*\n")
    p.write_text(head + mark + "".join(f"- {x}\n" for x in lines) + tail, encoding="utf-8")
    for i in h.read_spec(Path.cwd())[1]:
        assert h.main(["confirm", i.id, "試験で確かめた"]) == 0


@needs_office
def test_zeros_written_by_xlsxwriter_are_not_results(tmp_path, monkeypatch, capsys):
    """XlsxWriter は計算していない式に 0 を入れる。それを計算結果と信じると、エラーのある表が合格になる。"""
    import zipfile
    monkeypatch.chdir(tmp_path)
    begin({"計!A1": 5, "計!A2": "=A1-5", "計!A3": "=A1/0"}, "確認: 計!A2 = 0")
    with zipfile.ZipFile("book.xlsx") as z:
        data = {n: z.read(n) for n in z.namelist()}
    data["xl/worksheets/sheet1.xml"] = re.sub(rb"(</f>)(?:<v ?/>|<v></v>)", rb"\1<v>0</v>", data["xl/worksheets/sheet1.xml"])
    assert b'fullCalcOnLoad="1"' in data["xl/workbook.xml"]      # XlsxWriter も openpyxl も同じ印を付ける
    with zipfile.ZipFile("book.xlsx", "w") as z:
        for n, v in data.items():
            z.writestr(n, v)
    assert h.uncalculated(Path("book.xlsx")) == 0
    capsys.readouterr()
    h.main(["check"])
    assert "エラー値のままの式 1 個（#DIV/0! 1）: 計!A3" in capsys.readouterr().out      # 0 を信じていれば、エラーに気づかない


@needs_office
def test_range_across_sheets_is_traced(tmp_path, monkeypatch, capsys):
    """=SUM('1月:3月'!A1) は間のシートも見ている。LibreOffice は引用符付きを計算できないので、合格にも NG にもしない。"""
    monkeypatch.chdir(tmp_path)
    cells = {"1月!A1": 1, "2月!A1": 2, "3月!A1": 3, "ほか!A1": 9, "計!A1": "=SUM('1月:3月'!A1)", "計!A2": "=A1*2"}
    begin(cells, "確認: 計!A1 = 6")
    write_book({**cells, "2月!A1": 20})
    p = h.Project(tmp_path)
    _, dep, _, maybe, _ = h.impact(p, h.Book(p.book_path), h.read_spec(tmp_path)[1])
    assert set(dep) == {("計", 1, 1), ("計", 2, 1)} and [i.title for i in maybe] == ["計"]
    write_book({**cells, "ほか!A1": 10})
    p = h.Project(tmp_path)
    assert not h.impact(p, h.Book(p.book_path), h.read_spec(tmp_path)[1])[1]
    write_book(cells, change=lambda wb: wb.move_sheet("ほか", -1))      # 並びを変えただけで、間に入る
    p = h.Project(tmp_path)
    _, dep, _, _, named = h.impact(p, h.Book(p.book_path), h.read_spec(tmp_path)[1])
    assert ("計", 1, 1) in dep and named == ["シートの並びが変わった"]
    write_book(cells)
    capsys.readouterr()
    assert h.main(["check"]) == 2
    assert "シートをまたぐ範囲" in capsys.readouterr().out


def test_sheet_named_like_a_cell_keeps_the_same_pattern(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cells = {f"Q1!A{r}": r for r in range(1, 9)} | {f"計!A{r}": f"='Q1'!A{r}*2" for r in range(1, 9)}
    begin({**cells, "計!A5": "='Q1'!A5*3"}, "確認: なし（形だけを見る）")
    capsys.readouterr()
    h.main(["brief", "x"])
    assert "[シート 計]\nA1:A4、A6:A8: ='Q1'!A1*2（同じ形の式 7セル。左上の式を示す）\nA5: ='Q1'!A5*3" in capsys.readouterr().out
    h.main(["check"])
    assert "上下と違う式か、式の列に直接入れた数値: 計!A5" in capsys.readouterr().out


def test_far_away_formatted_cell_does_not_stall(tmp_path, monkeypatch):
    """最後の行に書式だけのセルがあると、間の空のセルを全部作って終わらなくなっていた。"""
    import time
    monkeypatch.chdir(tmp_path)

    def far(wb):
        wb["計"]["Z1048576"].number_format = "0.00"
    start = time.time()
    begin({"計!A1": 1, "計!B1": "=A1*2"}, "確認: 計!B1 = 2", change=far)
    assert time.time() - start < 10


@needs_office
def test_sheets_without_cells_and_quotes_in_sheet_names(tmp_path, monkeypatch, capsys):
    """グラフだけ・空のシートには項目を作らない（作ると始めた直後から NG になる）。シート名の ' と = も読める。"""
    monkeypatch.chdir(tmp_path)
    begin({"it's!A1": 1, "A=B!A1": 1, "A=B!B1": "=A1*2"}, "確認: 'A=B'!B1 = 2", change=lambda wb: wb.create_sheet("グラフ"))
    items = h.read_spec(tmp_path)[1]
    assert [(i.id, i.title, i.bad) for i in items] == [("R1", "it's", []), ("R2", "A=B", [])]
    capsys.readouterr()
    assert h.main(["check"]) == 0, capsys.readouterr().out


@pytest.mark.parametrize("formula,expected", [("=_xlfn.FILTER(A1:A3,A1:A3>0)", "FILTER に _xlfn._xlws. が"), ("=SORT(A1:A3)", "SORT に _xlfn._xlws. が"),
                                              ("=_xlfn._xlws.SORT(A1:A3)", None), ("=UNIQUE(A1:A3)", "UNIQUE に _xlfn. が")])
def test_filter_and_sort_need_the_longer_prefix(tmp_path, monkeypatch, capsys, formula, expected):
    monkeypatch.chdir(tmp_path)
    begin({"計!A1": 1, "計!B1": formula}, "確認: なし（書き方だけを見る）")
    capsys.readouterr()
    h.main(["check"])
    out = capsys.readouterr().out
    assert expected in out if expected else "付いていない" not in out


@needs_office
def test_loop_is_allowed_when_the_book_iterates(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cells = {"計!A1": "=B1*0.5+10", "計!B1": "=A1*0.5"}

    def on(wb):
        wb.calculation.iterate = True
    begin(cells, "確認: 計!A1 = 13.333 ± 0.05", change=on)
    capsys.readouterr()
    assert h.main(["check"]) == 0
    assert "反復計算が有効" in capsys.readouterr().out
    write_book(cells)
    assert h.main(["check"]) == 1


def test_turning_iteration_on_does_not_hide_a_new_loop(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    begin({"計!A1": 1, "計!B1": "=A1*2"}, "確認: 計!B1 = 2")

    def on(wb):
        wb.calculation.iterate = True
    write_book({"計!A1": "=B1*0.5+10", "計!B1": "=A1*0.5"}, change=on)
    capsys.readouterr()
    assert h.main(["check"]) == 1
    out = capsys.readouterr().out
    assert "循環参照: 計!A1" in out and "新しく有効にしている" in out
    h.main(["check", "--removed-ok", "本人: 収束計算にしてよい"])
    out = capsys.readouterr().out
    assert "NG  循環参照" not in out and "わざと: 本人: 収束計算にしてよい" in out
    h.main(["check", "--removed-ok", "本人: グラフは要らない"])      # 別の件の了承では通さない
    out = capsys.readouterr().out
    assert "NG  循環参照" in out and "NG  反復計算" in out
    h.main(["impact"])
    assert "反復計算（循環を許す設定）: 有効にした" in capsys.readouterr().out


@needs_office
def test_new_loop_in_an_iterating_book_needs_words(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cells = {"計!A1": "=B1*0.5+10", "計!B1": "=A1*0.5"}

    def on(wb):
        wb.calculation.iterate = True
    begin(cells, "確認: 計!A1 = 13.333 ± 0.05", change=on)
    write_book({**cells, "計!C1": "=D1*0.5+1", "計!D1": "=C1"}, change=on)
    h.main(["confirm", "R1", "足した式を確かめた"])
    capsys.readouterr()
    assert h.main(["check"]) == 1
    assert "NG  循環参照: 計!C1、計!D1" in capsys.readouterr().out
    write_book({"計!A2": "=B2*0.5+10", "計!B2": "=A2*0.5", "計!A1": "見出し"}, change=on)      # 上に1行入れただけ
    h.main(["check"])
    assert "NG  循環参照" not in capsys.readouterr().out
    write_book({**cells, "計!C1": "=D1*0.5+1", "計!D1": "=C1"}, change=on)
    assert h.main(["check", "--removed-ok", "本人: 循環のままでよい"]) == 0


def test_book_without_calc_settings(tmp_path, monkeypatch, capsys):
    """Excel 以外の道具が書いたブックには calcPr が無いことがある。"""
    import zipfile
    monkeypatch.chdir(tmp_path)
    write_book({"計!A1": 1})
    with zipfile.ZipFile("book.xlsx") as z:
        data = {n: z.read(n) for n in z.namelist()}
    data["xl/workbook.xml"] = re.sub(rb"<calcPr[^>]*>", b"", data["xl/workbook.xml"])
    with zipfile.ZipFile("book.xlsx", "w") as z:
        for n, v in data.items():
            z.writestr(n, v)
    assert openpyxl.load_workbook("book.xlsx").calculation is None
    assert h.main(["init", "book.xlsx"]) == 0
    import xlsx2py
    assert xlsx2py.main(["book.xlsx", "make.py"]) == 0


def test_values_only_book_passes_without_libreoffice(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(h.shutil, "which", lambda _: None)
    begin({"計!A1": 1}, "確認: 計!A1 = 1")
    assert h.main(["check"]) == 0


def test_name_that_spans_sheets_and_column_named_like_a_cell(tmp_path, monkeypatch):
    from openpyxl.workbook.defined_name import DefinedName
    monkeypatch.chdir(tmp_path)
    cells = {"1月!A1": 1, "3月!A1": 3, "ほか!A1": 9, "計!A1": "=合計*2"}

    def name(wb):
        wb.defined_names["合計"] = DefinedName("合計", attr_text="SUM('1月:3月'!$A$1)")
    begin(cells, change=name)
    write_book(cells, change=lambda wb: (name(wb), wb.move_sheet("ほか", -1)))
    p = h.Project(tmp_path)
    assert ("計", 1, 1) in h.impact(p, h.Book(p.book_path), h.read_spec(tmp_path)[1])[1]
    f = "=表1[[#This Row],[Q1]]*2"
    assert h.pattern(f, 2, 3) == h.pattern(f, 3, 3)
    assert h.pattern("=[1]Q1!A2*2", 2, 3) == h.pattern("=[1]Q1!A3*2", 3, 3)


@needs_office
def test_unknown_function_hidden_by_iferror_is_noted(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    begin({"計!A1": 1, "計!B1": '=IFERROR(BDP("x","PX_LAST"),0)', "計!B2": "=SUMIFS(A1:A1,A1:A1,1)", "計!B3": "=SUM(A1:INDEX(A:A,1))"}, "確認: なし（端末の値）")
    capsys.readouterr()
    assert h.main(["check"]) == 0
    out = capsys.readouterr().out
    assert "標準に無い関数 BDP" in out and out.count("標準に無い関数") == 1


def test_sheets_added_hidden_or_moved_are_shown(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cells = {"計!A1": 1, "メモ!A1": "x"}
    begin(cells)

    def change(wb):
        wb["メモ"].sheet_state = "hidden"
        wb.move_sheet("メモ", -1)
        wb.create_sheet("空")
    write_book(cells, change=change)
    capsys.readouterr()
    assert h.main(["impact"]) == 0
    out = capsys.readouterr().out
    assert "シート 空: 足した" in out and "シートの並びが変わった" in out and "シート メモ: 隠した" in out


class FakeBook:
    """結果が "" になる式があるブックの代わり。"""
    def __init__(self, book, cells):
        self.sheets, self.cells = book.sheets, {**book.cells, **dict.fromkeys(cells, '=""')}


def test_ways_to_write_the_answer(tmp_path, monkeypatch):
    import datetime
    monkeypatch.chdir(tmp_path)
    write_book({"計!A1": 1})
    book, v = h.Book(Path("book.xlsx")), {("計", 1, 1): 1200, ("計", 2, 1): datetime.datetime(2026, 1, 5)}
    for good in ("計!A1 ＝ 1200", "計!A1 = 1200（手計算）", "計!A1 = 1190 ± 10（だいたい）", "計!A1 = 1,200", "計!A1 = 1190 +/- 10", "計!A2 = 2026/1/5", "計!A2 = 2026-01-05"):
        assert h.run_test(good, v, book) is None, good
    v |= {("計", 10, 1): 46027, ("計", 3, 1): "あ", ("計", 4, 1): True, ("計", 5, 1): "#N/A", ("計", 6, 1): datetime.datetime(2026, 1, 5, 10, 30)}
    for good in ("計!A1 <> 0", "計!A1 <> #N/A", '計!A1 <> "あ"', "計!A1 <> 計!A2", "計!A2 <> 2026/1/6", "計!A2 >= 2026/1/5", '計!A3 <> "い"', "計!A3 = あ",
                 "計!A4 <> false", "計!A4 = TRUE", '計!A1 = "1200"', '計!A2 = "2026-01-05"', "計!A5 = #N/A", "計!A6 = 2026/1/5 10:30", "計!A8 = 計!A9", "計!A10 = 2026/1/5", "計!A2 = 46027", "計!A1 = 1199.99 ± 1e-1"):
        assert h.run_test(good, {**v, ("計", 8, 1): None, ("計", 9, 1): None}, FakeBook(book, {("計", 8, 1), ("計", 9, 1)})) is None, good
    # 右を読めないまま「違う」とみなすと、必ず合格になる
    for bad in ("計!A1 <> 0（空でない）", "計!A2 <> 2026/1/6（祝日）", "計!A2 <> 2026-13-45", "計!A2 <> B1", "計!A2 <> 無い!B1", "計!A2 <> 計!B1:B3",
                "計!A7 <> 0（空でない）", "計!A7 <> 0", '計!A7 <> ""', "計!A3 <> い", "計!A3 <> 0", "計!A5 <> 0", "計!A5 <> #N/A", "計!A6 <> 2026-01-05 10:30", "計!A2 = 2026/1/6",
                "計!A2 = 2026/1/50", "計!A4 <> TRUE", "計!A8 <> 計!A9", "計!A7 = 0", '計!A7 <> ""（空でない）', '計!A3 <> "あ"（祝日）', '計!A1 <> "1200"', '計!A2 <> "2026/1/5"',
                '計!A1 = "1200"（手計算）', "計!A2 <> 46027", "計!A10 <> 2026/1/5", "計!A1 = 120 ± 0..1", "計!A1 <> 5 ± -1", "計!A1 = inf", "計!A1 = 1e999", "計!A1 <> nan", "計!A1 = "):
        assert h.run_test(bad, {**v, ("計", 8, 1): None, ("計", 9, 1): None}, FakeBook(book, {("計", 8, 1), ("計", 9, 1)})), bad


def test_equal_and_not_equal_never_both_pass():
    """値と書き方の組み合わせを総当たりし、例外が出ず、「=」と「<>」が同時に合格しないことを確かめる。"""
    import datetime
    book = FakeBook(type("B", (), {"sheets": ["計"], "cells": {("計", 1, 1): 1}}), {("計", 2, 1)})
    values = [None, "", 0, 1200, 0.05, "あ", "1200", True, "#N/A", datetime.datetime(2026, 1, 5), datetime.datetime(2026, 1, 5, 9, 30), datetime.time(9, 30), 46027]
    sides = ["0", "1,200", "5%", '"あ"', '"1200"', '""', '"', '""（説明）', "TRUE", "#N/A", "2026/1/5", "2026-01-05 9:30", "2026-13-45", "あ", "0（説明）", "計!A2",
             "計!A1:A2", "無い!A1", "B1", "inf", "46027", "", "9:30"]
    for a in values:
        for b in (None, "", 0, "あ", datetime.datetime(2026, 1, 5)):
            for side in sides:
                for width in ("", " ± 1", " ± 0..1"):
                    got = [h.run_test(f"計!A1 {sign} {side}{width}", {("計", 1, 1): a, ("計", 2, 1): b}, book) for sign in ("=", "<>", "<", ">=")]
                    assert got[0] or got[1], (a, b, side + width)


# ---- 結合の下に隠れた値 ----
def merged_book(row=1):
    """A1:B1 を結合し、下に 5 が隠れている。C1 はその値も足す。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "表"
    ws[f"A{row}"], ws[f"B{row}"], ws[f"C{row}"] = 1, 5, f"=SUM(A{row}:B{row})"
    ws.merged_cells.add(f"A{row}:B{row}")
    return wb


@pytest.fixture
def merged(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    shutil.copy(h.__file__, tmp_path)
    merged_book().save("book.xlsx")
    assert h.main(["init", "book.xlsx"]) == 0
    spec("- 範囲: 表!*", "- 範囲: 表!*\n- 確認: なし（試験）")
    assert h.main(["confirm", "R1", "1+5=6 を手で計算した"]) == 0
    assert h.main(["save", "始め"]) == 0
    capsys.readouterr()


def by_ai(first="", body="wb.active['E1'] = 'メモ'"):
    """AI が書くコードと同じように、別のプロセスで直して保存する。"""
    code = first + "import openpyxl\nwb = openpyxl.load_workbook('book.xlsx')\n" + body + "\nwb.save('book.xlsx')\n"
    Path("fix.py").write_text(code, encoding="utf-8")
    subprocess.run([sys.executable, "fix.py"], check=True)


@needs_office
def test_value_lost_under_a_merge_is_ng(merged, capsys):
    by_ai()
    assert h.main(["impact"]) == 0
    assert "表!B1: 5 → （空）" in capsys.readouterr().out
    h.main(["confirm", "R1", "メモを足しただけ"])
    capsys.readouterr()
    assert h.main(["check"]) == 1
    out = capsys.readouterr().out
    assert "結合の下に隠れていた値 1 個（表!B1。" in out and "NG 1 件" in out
    assert h.main(["check", "--removed-ok", "本人: 隠れた値は要らない"]) == 0


@needs_office
def test_import_of_the_harness_keeps_values_under_a_merge(merged, capsys):
    assert "`import excel_harness`" in Path("AGENTS.md").read_text(encoding="utf-8")
    by_ai("import excel_harness\n")
    h.main(["confirm", "R1", "メモを足しただけ"])
    assert h.main(["check"]) == 0
    assert "結合の下" not in capsys.readouterr().out


@needs_office
def test_the_copy_made_for_calculation_keeps_values_under_a_merge(tmp_path, monkeypatch):
    """計算結果が一部だけ入っているブックは、値を落とした写しを LibreOffice に渡す。そこで隠れた値を落とすと合計が 1 になる。"""
    monkeypatch.chdir(tmp_path)
    wb = merged_book()
    wb.active["D1"] = "=C1+0"
    wb.save("plain.xlsx")
    with zipfile.ZipFile("plain.xlsx") as a, zipfile.ZipFile("book.xlsx", "w") as b:
        for n in a.namelist():
            x = a.read(n)
            if n == "xl/worksheets/sheet1.xml":
                x, done = re.subn(rb"(SUM\(A1:B1\)</f>)<v ?/>|(SUM\(A1:B1\)</f>)<v></v>", rb"\1\2<v>999</v>", x)
                assert done == 1
            b.writestr(n, x)
    assert h.main(["init", "book.xlsx"]) == 0
    p = h.Project(tmp_path)
    got, how = h.values(p.book_path, p.build())
    assert "LibreOffice" in how and got["表", 1, 3] == got["表", 1, 4] == 6


@needs_office
def test_moving_or_unmerging_is_not_a_loss(merged, capsys):
    merged_book(row=3).save("book.xlsx")      # 上に2行足した形
    h.main(["confirm", "R1", "行を足しただけ"])
    h.main(["check"])
    assert "結合の下" not in capsys.readouterr().out
    wb = merged_book()
    wb.active.merged_cells.ranges.clear()      # 結合を解いて、値は見えるようになった
    wb.save("book.xlsx")
    h.main(["check"])
    assert "結合の下" not in capsys.readouterr().out


def test_a_huge_merge_is_read_quickly(tmp_path):
    wb = merged_book()
    wb.active.merged_cells.add("A5:XFD1048576")
    wb.active["C9"] = 3
    wb.save(tmp_path / "book.xlsx")
    assert sorted(h.Book(tmp_path / "book.xlsx").under) == [("表", 1, 2), ("表", 9, 3)]


ADD_ROWS = "ws = wb.active; ws.unmerge_cells('A5:B5'); ws.insert_rows(3); ws.%s('A6:B6')"      # openpyxl で行を足すときの定番の書き方


@needs_office
@pytest.mark.parametrize("first, again, lost", [("", "merge_cells", True), ("import excel_harness\n", "merge_cells", True), ("import excel_harness\n", "merged_cells.add", False)])
@pytest.mark.parametrize("above", [40, 99])
def test_adding_rows_above_a_merge(tmp_path, monkeypatch, capsys, first, again, lost, above):
    """行がずれると、元の番地 B5 には元の B4 の値が入る（隠れた値と同じ 99 のこともある）。それでも、99 が消えたことに気づく。"""
    monkeypatch.chdir(tmp_path)
    shutil.copy(h.__file__, tmp_path)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "表"
    for i in range(1, 5):
        ws.append([f"品{i}", i * 10 if i < 4 else above])
    ws["A5"], ws["B5"] = "計", 99
    ws.merged_cells.add("A5:B5")
    wb.create_sheet("集計")["A1"] = "=SUM(表!B:B)"
    wb.save("book.xlsx")
    assert h.main(["init", "book.xlsx"]) == 0
    by_ai(first, ADD_ROWS % again)
    capsys.readouterr()
    h.main(["check"])
    out = capsys.readouterr().out
    assert ("結合の下に隠れていた値 1 個" in out) == lost
    if not lost:
        assert h.Book(Path("book.xlsx")).cells["表", 6, 2] == 99


@needs_office
def test_unmerge_after_import_keeps_values_and_does_not_stop(merged, capsys):
    wb = openpyxl.load_workbook("book.xlsx")
    wb.active.merge_cells("A3:C3")      # 値も書式も無い結合。左上以外のセルはファイルに書かれない
    wb.save("book.xlsx")
    by_ai("import excel_harness\n", "wb.active.unmerge_cells('A3:C3'); wb.active.unmerge_cells('A1:B1')")
    ws = openpyxl.load_workbook("book.xlsx").active
    assert not ws.merged_cells.ranges and ws["B1"].value == 5
    with pytest.raises(ValueError):
        ws.unmerge_cells("A1:B1")
    new = openpyxl.Workbook().active      # ふつうの結合と解除
    new["A1"], new["B1"] = 1, 2
    new.merge_cells("A1:B2")
    new.unmerge_cells("A1:B2")
    assert (new["A1"].value, new["B1"].value) == (1, None)
    new["B2"] = 3
    h.main(["check"])
    assert "結合の下" not in capsys.readouterr().out


@needs_office
def test_new_value_under_a_merge_is_a_warning(merged, capsys):
    by_ai("import excel_harness\n", "wb.active.merged_cells.add('A5:B5'); wb.active['B5'] = 12345")
    h.main(["check"])
    assert "結合の下に隠れた値が増えた 1→2（見えないが式からは使われる）: 表!B5" in capsys.readouterr().out


def lost(old, new, tmp_path):
    """2つのブックを比べて、消えたと言うセル。"""
    out = []
    for name, wb in (("old", old), ("new", new)):
        wb.save(tmp_path / f"{name}.xlsx")
        out.append(h.Book(tmp_path / f"{name}.xlsx"))
    return [h.a1(c) for c in h.lost_under(*out, h.moves(*out, h.changes(*out)))]


def sheet(rows, *merges):
    wb = openpyxl.Workbook()
    wb.active.title = "表"
    for r in rows:
        wb.active.append(r)
    for m in merges:
        wb.active.merged_cells.add(m)
    return wb


@pytest.mark.parametrize("old, new, want", [
    # 1つ消えて、別の1つが新しく隠れた。数は同じでも、消えたと言う
    (([[None, 5, "=SUM(B1:B9)"], [], ["x", 7]], "A1:B1"), ([[None, None, "=SUM(B1:B9)"], [], ["x", 7]], "A1:B1", "A3:B3"), ["表!B1"]),
    # 値を書き換えただけ。同じ行の見える値も変わった形を含む
    (([["計", 5]], "A1:B1"), ([["計", 6]], "A1:B1"), []),
    (([["計", 5]], "A1:B1"), ([["合計", 6]], "A1:B1"), []),
    # 新しい日を上に足して、古い日が下から抜ける表
    (([["1日", 11], ["2日", 12], ["3日", 13]], "A1:B1", "A2:B2", "A3:B3"), ([["0日", 10], ["1日", 11], ["2日", 12]], "A1:B1", "A2:B2", "A3:B3"), []),
    # 結合の真上に行を足した。値は残っている。見出しを変えた形、結合を解いた形、式の参照も直した形
    (([["計", 5]], "A1:B1"), ([[], ["計", 5]], "A2:B2"), []),
    (([["計", 5]], "A1:B1"), ([[], ["合計", 5]], "A2:B2"), []),
    (([["計", 5]], "A1:B1"), ([[], ["計", 5]],), []),
    (([[None, 5, "=SUM(B1:B9)"]], "A1:B1"), ([[], [None, 5, "=SUM(B2:B10)"]],), []),
    # 列を足した
    (([["計"], [5]], "A1:A2"), ([[None, "計"], [None, 5]],), []),
    # 行を足して、片方だけ消えた。元の番地には、もう片方の隠れた値が入っている（同じ値のこともある）
    (([["計", 99], ["計2", 98]], "A1:B1", "A2:B2"), ([[], ["計", 99], ["計2"]], "A2:B2", "A3:B3"), ["表!B2"]),
    (([["計", 99], ["計2", 99]], "A1:B1", "A2:B2"), ([[], ["計", 99], ["計2"]], "A2:B2", "A3:B3"), ["表!B2"]),
    # 見出しも変えて、値は消えた。同じ値がほかの場所に入った形も
    (([["計", 5]], "A1:B1"), ([["合計"]], "A1:B1"), ["表!B1"]),
    (([["計", 5]], "A1:B1"), ([["計"], ["別", 5]], "A1:B1"), ["表!B1"]),
    # 同じ見出しの行が別にあり、そこには隠れた値が無い。別のセルを書き換えた形と、隠れた値を書き換えた形
    (([["東京", "件数"], ["東京", "個数"], ["福岡", "件数"], [None, "個数"]], "A1:A2", "A3:A4"), ([["東京支店", "件数"], ["東京", "個数"], ["福岡", "件数"], [None, "個数"]], "A1:A2", "A3:A4"), []),
    (([["小計", 6], ["小計"]], "A1:B1", "A2:B2"), ([["小計", 8], ["小計"]], "A1:B1", "A2:B2"), []),
    # 隠れた式
    (([["計", "=C1*2", 3]], "A1:B1"), ([["計", None, 3]], "A1:B1"), ["表!B1"]),
])
def test_what_counts_as_lost_under_a_merge(tmp_path, old, new, want):
    assert lost(sheet(*old), sheet(*new), tmp_path) == want


def test_renamed_sheet_is_not_a_loss_under_a_merge(tmp_path):
    rows = ["計", 5, 1], ["計2", 6, 2]
    old, kept, dropped = sheet(rows, "A1:B1", "A2:B2"), sheet(rows, "A1:B1", "A2:B2"), sheet([["計", 5, 1], ["計2", None, 2]], "A1:B1", "A2:B2")
    kept.active.title = dropped.active.title = "新しい名前"
    assert lost(old, kept, tmp_path) == []
    assert lost(old, dropped, tmp_path) == ["表!B2"]
    # 名前を変えて、上に題の行も足した
    moved = sheet([["題"], *rows], "A2:B2", "A3:B3")
    moved.active.title = "新しい名前"
    assert lost(old, moved, tmp_path) == []
    moved.active["B3"] = None
    assert lost(old, moved, tmp_path) == ["表!B2"]


@needs_office
@pytest.mark.parametrize("first, body, rc", [("", "wb.active['H1'] = 'メモ'", 1), ("import excel_harness\n", "wb.active.unmerge_cells('A1:B1')", 0)])
def test_check_does_not_stop_with_an_old_error_value(tmp_path, monkeypatch, capsys, first, body, rc):
    """隠れた値が減ったことと、前からあるエラー値の式が重なっても、最後まで点検する。"""
    monkeypatch.chdir(tmp_path)
    shutil.copy(h.__file__, tmp_path)
    wb = merged_book()
    wb.active["E1"], wb.active["E2"] = 0, "=1/E1"
    wb.save("book.xlsx")
    assert h.main(["init", "book.xlsx"]) == 0
    spec("- 範囲: 表!*", "- 範囲: 表!*\n- 確認: なし（試験）")
    by_ai(first, body)
    h.main(["confirm", "R1", "メモか結合の解除だけ"])
    capsys.readouterr()
    assert h.main(["check"]) == rc
    out = capsys.readouterr().out
    assert "前の版から同じエラー値のままの式 1 個" in out and ("結合の下に隠れていた値 1 個" in out) == bool(rc)


@needs_office
def test_link_on_a_merge_adds_no_text(tmp_path, monkeypatch, capsys):
    """リンクの範囲が結合の範囲で書かれていると、隠れたセルにリンク先の文字が入り、COUNTA などが変わる。空のセルのリンクも同じ。"""
    from openpyxl.worksheet.hyperlink import Hyperlink
    monkeypatch.chdir(tmp_path)
    shutil.copy(h.__file__, tmp_path)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "表"
    ws["A1"], ws["B1"], ws["D1"], ws["A3"] = "会社", 5, "=COUNTA(A1:C3)", "消す"
    ws["C1"].number_format = "0.00"      # 書式だけのセル
    ws.merged_cells.add("A1:C1")
    ws["A1"].hyperlink = "https://example.com/"
    ws["A3"].hyperlink = Hyperlink(ref="A3", location="表!A1")
    wb.save("plain.xlsx")
    with zipfile.ZipFile("plain.xlsx") as a, zipfile.ZipFile("book.xlsx", "w") as b:
        for n in a.namelist():
            x = a.read(n)
            if n == "xl/worksheets/sheet1.xml":
                x, link = re.subn(rb'(<hyperlink [^>]*ref=)"A1"', rb'\1"A1:C1"', x)
                x, done = re.subn(rb'<c r="A3".*?</c>', b'<c r="A3"/>', x)
                assert (link, done) == (1, 1)
            b.writestr(n, x)
    want = {("表", 1, 1): "会社", ("表", 1, 2): 5, ("表", 1, 4): "=COUNTA(A1:C3)"}
    assert h.Book(Path("book.xlsx")).cells == want
    assert h.main(["init", "book.xlsx"]) == 0
    by_ai("import excel_harness\n", "wb.active['A5'] = 'メモ'")
    with zipfile.ZipFile("book.xlsx") as z:
        body = z.read("xl/worksheets/sheet1.xml")
    assert b"example.com" not in body and body.count(b"<hyperlink ") == 2 and b'ref="A3"' in body
    assert h.Book(Path("book.xlsx")).cells == {**want, ("表", 5, 1): "メモ"}
    by_ai()      # 普通の openpyxl だと、空のセルのリンク先が値になる。変わったセルとして見える
    capsys.readouterr()
    h.main(["impact"])
    assert "表!A3: （空） → " in capsys.readouterr().out


@needs_office
def test_changed_results_are_shown_and_kept(proj, capsys):
    """答えの分かっている値が無い項目は、間違っていても合格する。だから前後の数字を必ず出し、履歴にも残す。"""
    spec("- 確認: まとめ!B1 = 605 ± 0.001", "- 確認: なし（見本）")
    h.main(["confirm", "R3", "答えを外した"])
    assert h.main(["save", "出発点"]) == 0
    assert "結果が変わった数字: なし" not in capsys.readouterr().out      # 設計書だけの変更では、何も言わない
    edit(まとめ_B1="=-集計!B8*1.1", まとめ_A1="合計")
    h.main(["confirm", "R3", "あああああ"])
    capsys.readouterr()
    assert h.main(["check"]) == 0
    assert "まとめ!B1（合計）: 605 → -605" in capsys.readouterr().out
    assert h.main(["save", "符号を変えた"]) == 0
    out = capsys.readouterr().out
    assert "まとめ!B1（合計）: 605 → -605" in out and "R3 まとめ 1 個（答えの分かっている値なし" in out
    assert "まとめ!B1（合計）: 605 → -605" in Path("history_LOG.md").read_text(encoding="utf-8")
    assert "605 → -605" in Path("history_0003_results.txt").read_text(encoding="utf-8")


@needs_office
def test_results_are_compared_even_without_the_kept_file(proj, capsys):
    assert h.main(["save", "出発点"]) == 0
    Path("history_results.json").write_bytes(b"broken")
    edit(入力_B2=20)
    capsys.readouterr()
    h.main(["check"])
    out = capsys.readouterr().out
    assert "集計!B8: 550 → 560" in out.replace("（小計）", "") and "まとめ!B1: 605 → 616" in out


@needs_office
def test_same_results_after_rewriting_a_formula(proj, capsys):
    assert h.main(["save", "出発点"]) == 0
    edit(集計_B8="=B2+B3+B4+B5+B6")
    capsys.readouterr()
    h.main(["check"])
    assert "結果が変わった数字: なし" in capsys.readouterr().out


def test_index_points_at_numbers_written_in_formulas_and_live_settings(proj, capsys):
    """設定のセルだけを直すと残る直書きと、使われていない古い設定を、索引だけで見分けられる。"""
    big()
    wb = openpyxl.load_workbook("book.xlsx")
    for name in ("設定", "旧設定"):
        ws = wb.create_sheet(name)
        ws["A1"], ws["B1"] = "上乗せの率", 0.05
    for r in range(10, 60):
        wb["集計"].cell(r, 6, f"=C{r}*設定!$B$1")
    wb["集計"]["F33"] = "=C33*0.05"
    wb.save("book.xlsx")
    Path("spec.md").write_text(Path("spec.md").read_text(encoding="utf-8") + "\n## R4 設定\n- 範囲: 設定!*\n\n## R5 旧設定\n- 範囲: 旧設定!*\n", encoding="utf-8")
    capsys.readouterr()
    h.main(["brief", "上乗せの率を5%から8%に変える"])
    out = capsys.readouterr().out
    assert "- 0.05: 集計!F33（R2）=C33*0.05" in out and "R2 集計 1 か所: 集計!F33（R2）=C33*0.05" in out
    assert "設定!A1（R4、隣の B1 を使う式 49 個）" in out and "旧設定!A1（R5、隣の B1 はどの式も使っていない）" in out
    h.main(["brief", "上乗せの率を0.05から0.08に変える", "--files"])
    text = Path("brief_00_index.md").read_text(encoding="utf-8")
    assert "01_rules.md" in text and "brief --id" not in text and "集計!F33" in text


def test_confirm_several_items_at_once(proj, capsys):
    assert h.main(["confirm", "R2", "R3", "手計算と合う"]) == 0
    assert "記録した: R2 集計、R3 まとめ" in capsys.readouterr().out
    assert h.main(["confirm", "R2", "R3"]) == 1 and h.main(["confirm", "R2", "R9", "手計算と合う"]) == 1 and h.main(["confirm", "R2"]) == 1


@needs_office
def test_save_ends_with_the_version_and_names_the_base(proj, capsys):
    edit(入力_B2=20)
    spec("= 550", "= 560")
    spec("= 605", "= 616")
    h.main(["confirm", "R1", "R2", "R3", "20+40+90+160+250=560"])
    capsys.readouterr()
    assert h.main(["save", "値の更新"]) == 0
    out = capsys.readouterr().out
    assert any(x.startswith("保存した: 版 2") for x in out.rstrip().splitlines()[-5:]) and "残すファイル" in out and "始めたときの状態（正しさは未確認） → 今" in out
    assert out.index("R3 まとめ") < out.index("R2 集計")      # 最後に見る項目が先


@needs_office
def test_cell_shows_results_after_check_and_find_groups_same_formulas(proj, capsys):
    edit(入力_B2=20)
    h.main(["check"])
    capsys.readouterr()
    h.main(["brief", "--cell", "集計!B8"])
    assert "＝ 560（今の計算結果）" in capsys.readouterr().out
    h.main(["brief", "--find", "入力!C"])
    assert "R2 集計!B2:B6: =入力!B2*入力!C2（同じ形 5セル）" in capsys.readouterr().out
    edit(入力_B2=30)
    h.main(["brief", "--cell", "集計!B8"])
    assert "今の計算結果" not in capsys.readouterr().out


def insert_row(sheet, at, fix=True, others=True):
    """at の行に空きを作る。fix なら、そのシートの式の参照も直す（Excel の「行の挿入」と同じ）。"""
    wb = openpyxl.load_workbook("book.xlsx")

    def shift(f, home):
        def one(m):
            q, ref = m[1] or "", re.sub(r"(\$?[A-Z]+\$?)(\d+)", lambda x: x[1] + str(int(x[2]) + (int(x[2]) >= at)), m[2])
            return q + (ref if (q.rstrip("!") or home) == sheet else m[2])
        return re.sub(r"([^\W\d]\w*!)?(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)", one, f)
    for ws in wb:
        if ws.title == sheet:
            ws.insert_rows(at)
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and (fix if ws.title == sheet else others):
                    c.value = shift(c.value, ws.title)
    wb.save("book.xlsx")


@needs_office
def test_inserting_a_row_is_a_move_not_a_loss(proj, capsys):
    edit(集計_A8="合計", 集計_A9="注", 集計_B9="=B8*2", まとめ_B1="=集計!B9")
    spec("まとめ!B1 = 605 ± 0.001", "まとめ!B1 = 1100")
    h.main(["confirm", "R2", "R3", "550*2=1100"])
    assert h.main(["save", "出発点"]) == 0
    insert_row("集計", 9)
    edit(集計_A9="足した行", 集計_B9=7)      # 式のあった所に値が入る。式は1行下へ移っただけ
    h.main(["confirm", "R2", "R3", "行を足した"])
    capsys.readouterr()
    assert h.main(["check"]) == 0
    out = capsys.readouterr().out
    assert "場所が移っただけのセル: 集計" in out and "失われた" not in out and "場所が移っただけで結果は同じ式が 1 個" in out


@needs_office
def test_formula_still_looking_at_the_old_place_is_stopped(proj, capsys):
    edit(集計_A8="合計", 集計_B9="=B8*2", まとめ_B1="=集計!B9")
    spec("まとめ!B1 = 605 ± 0.001", "なし（形だけを見る）")
    h.main(["confirm", "R2", "R3", "式の形を見た"])
    assert h.main(["save", "出発点"]) == 0
    insert_row("集計", 9, others=False)
    edit(集計_B9=7)
    h.main(["confirm", "R2", "R3", "行を足した"])
    capsys.readouterr()
    assert h.main(["check"]) == 1
    assert "元の場所を見たままの式 1 個: まとめ!B1（集計!B9 は 集計!B10 へ移った）" in capsys.readouterr().out


@needs_office
def test_flattened_formula_is_not_excused_by_a_copy_below(proj, capsys):
    """式を値に変え、下に同じ形の式を足しただけでは「移った」とみなさない。"""
    edit(入力_A7="品6", 入力_B7=60, 入力_C7=6, 集計_B6=250, 集計_A7="=入力!A7", 集計_B7="=入力!B7*入力!C7")
    h.main(["confirm", "R1", "R2", "R3", "行を足した"])
    capsys.readouterr()
    assert h.main(["check"]) == 1
    assert "値に変わった式 1 個（集計!B6）" in capsys.readouterr().out


@needs_office
def test_old_errors_are_noted_and_new_errors_stop(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    make()
    edit(まとめ_C1="=1/0")
    h.main(["init", "book.xlsx"])
    spec("- 範囲: 集計!*", "- 範囲: 集計!*\n- 確認: 集計!B8 = 550")
    spec("- 範囲: まとめ!*", "- 範囲: まとめ!*\n- 確認: まとめ!B1 = 605 ± 0.001")
    h.main(["confirm", "R2", "R3", "手計算と合う"])
    capsys.readouterr()
    assert h.main(["check"]) == 0
    assert "前の版から同じエラー値のままの式 1 個（#DIV/0! 1）" in capsys.readouterr().out
    edit(まとめ_C2="=2/0")
    h.main(["confirm", "R3", "式を足した"])
    capsys.readouterr()
    assert h.main(["check"]) == 1
    assert "新しく出たエラー値の式 1 個" in capsys.readouterr().out


def test_long_texts_show_the_part_that_differs():
    a = "説明" * 60 + "H14 を見る"
    assert "H14 を見る → …" in h.two(a, a.replace("H14", "H15")) and "H15 を見る" in h.two(a, a.replace("H14", "H15"))


@needs_office
def test_errors_in_a_newly_made_book_stop_even_from_the_start(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    Path("make.py").write_text(SMALL_PY.replace("=A1*2", "=A1/0"), encoding="utf-8")
    h.main(["init", "book.xlsx", "--py", "make.py"])
    capsys.readouterr()
    assert h.main(["check"]) == 1
    assert "新しく出たエラー値の式 1 個" in capsys.readouterr().out


def with_empty_chart_text():
    """グラフの題の空の文字（Excel や LibreOffice が書く形）を作る。"""
    import zipfile
    with zipfile.ZipFile("book.xlsx") as z:
        data = {i.filename: z.read(i) for i in z.infolist()}
    n = next(x for x in data if x.startswith("xl/charts/chart"))
    title = (b'<title><tx><rich><a:bodyPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/><a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
             b"<a:r><a:t></a:t></a:r></a:p></rich></tx></title>")
    data[n] = data[n].replace(b"<chart>", b"<chart>" + title, 1)
    assert title in data[n]
    with zipfile.ZipFile("book.xlsx", "w") as z:
        for k, v in data.items():
            z.writestr(k, v)


@needs_office
def test_chart_text_turned_into_none_is_stopped_and_fixed(tmp_path, monkeypatch, capsys):
    from openpyxl.descriptors.nested import NestedText
    monkeypatch.setattr(NestedText, "from_tree", lambda self, node: node.text)      # ほかのテストが xlsx2py を読み込んで直していることがある
    monkeypatch.chdir(tmp_path)
    make()
    with_empty_chart_text()
    assert h.main(["init", "book.xlsx"]) == 0
    edit(まとめ_B2="=1+2")      # openpyxl で保存すると、空の文字が None になる
    spec("- 範囲: まとめ!*", "- 範囲: まとめ!*\n- 確認: まとめ!B2 = 3")
    h.main(["confirm", "R3", "1+2=3"])
    capsys.readouterr()
    assert h.main(["check"]) == 1
    assert "グラフの空の文字 1 か所が「None」に変わった" in capsys.readouterr().out
    before = h.changes(h.Book(Path("history_0001_book.xlsx")), h.Book(Path("book.xlsx")))
    assert h.main(["fix"]) == 0
    assert h.none_added(Path("history_0001_book.xlsx"), Path("book.xlsx")) == 0 and list(Path(".").glob("history_replaced_*_book.xlsx"))
    assert h.changes(h.Book(Path("history_0001_book.xlsx")), h.Book(Path("book.xlsx"))) == before
    assert h.main(["check"]) == 0


def test_find_a_cell_address_and_layout_of_a_range(proj, capsys):
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb["まとめ"]
    ws["A1"], ws["A2"], ws["A3"] = "集計 B8 を見る", "B80 を見る", "=集計!$B$8"
    ws.merge_cells("A5:B5")
    wb.save("book.xlsx")
    capsys.readouterr()
    h.main(["brief", "--find", "B8"])
    out = capsys.readouterr().out
    assert "まとめ!A1" in out and "まとめ!A3" in out and "まとめ!A2" not in out
    h.main(["brief", "--find", "集計!B8"])
    out = capsys.readouterr().out
    assert "「集計!B8」 3 か所" in out and "まとめ!A1" in out and "まとめ!A3" in out and "まとめ!B1" in out      # 文1つと、見ている式2つ
    h.main(["brief", "--cell", "まとめ!A1:B6"])
    assert "結合 A5:B5" in capsys.readouterr().out
    h.main(["brief", "--cell", "集計!D1:E9"])
    assert "グラフ D2" in capsys.readouterr().out


def test_first_brief_starts_the_history_but_check_does_not(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    make()
    Path("~$book.xlsx").write_bytes(b"lock")
    for cmd in (["check"], ["save", "いきなり保存"], ["impact"]):
        assert h.main(cmd) == 1
        assert "init book.xlsx を動かす" in capsys.readouterr().err
    assert not list(Path(".").glob("history_*"))
    assert h.main(["brief", "直したい"]) == 0
    out = capsys.readouterr().out
    assert "履歴がまだ無いので" in out and "history_state.json" in out and Path("history_0001_book.xlsx").exists()
    h.main(["brief", "直したい"])
    assert "履歴がまだ無いので" not in capsys.readouterr().out


def test_first_brief_does_not_guess_between_two_books(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    make()
    make("other.xlsx")
    assert h.main(["brief", "直したい"]) == 1 and not list(Path(".").glob("history_*"))
    assert "init ブック.xlsx" in capsys.readouterr().err


# ---- openpyxl の普通の読み書きで、黙って落ちるもの ----
SPILL = '<c r="D1" cm="1"><f t="array" ref="D1:D3">_xlfn.UNIQUE(A1:A3)</f></c>'
YOMI = '<c r="A1" t="inlineStr"><is><t>東京</t><rPh sb="0" eb="1"><t>トウ</t></rPh><rPh sb="1" eb="2"><t>キョウ</t></rPh><phoneticPr fontId="1" type="Hiragana"/></is></c>'
EMPTY = '<c r="B1" t="inlineStr"><is><t></t></is></c>'


def raw_book(name, *cells):
    """A1〜A3・B1・D1・E1 のうち、渡した XML のセルに置き換えたブック。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "表"
    ws["A1"], ws["A2"], ws["A3"], ws["B1"], ws["D1"], ws["E1"] = "東京", "大阪", "東京", 1, 2, 3
    wb.save("plain.xlsx")
    with zipfile.ZipFile("plain.xlsx") as a, zipfile.ZipFile(name, "w") as b:
        for n in a.namelist():
            x = a.read(n).decode("utf-8")
            if n == "xl/worksheets/sheet1.xml":
                for c in cells:
                    at = re.search(r'r="(\w+)"', c)[1]
                    x, done = re.subn(rf'<c r="{at}".*?</c>', lambda m: c, x)
                    assert done == 1
            b.writestr(n, x)


def sheet_xml(name="book.xlsx"):
    with zipfile.ZipFile(name) as z:
        return html.unescape(z.read("xl/worksheets/sheet1.xml").decode("utf-8")), z.namelist()


@needs_office
@pytest.mark.parametrize("cells, want, mark", [
    ((SPILL,), "スピルの式が、決まった範囲だけの配列の式になった", 'cm="1"'),
    ((YOMI, '<c r="E1"><f>PHONETIC(A1)</f></c>'), "ふりがなが消えた", '<rPh sb="1" eb="2"><t>キョウ</t></rPh><phoneticPr fontId="0" type="Hiragana"'),
])
def test_things_openpyxl_drops_are_ng_and_kept_by_import(tmp_path, monkeypatch, capsys, cells, want, mark):
    monkeypatch.chdir(tmp_path)
    shutil.copy(h.__file__, tmp_path)
    raw_book("book.xlsx", *cells)
    first = Path("book.xlsx").read_bytes()
    assert h.main(["init", "book.xlsx"]) == 0
    by_ai("", "wb.active['H1'] = 'メモ'")
    capsys.readouterr()
    assert h.main(["check"]) == 1
    assert want in capsys.readouterr().out
    Path("book.xlsx").write_bytes(first)
    by_ai("import excel_harness\n", "wb.active['H1'] = 'メモ'")
    by_ai("import excel_harness\n", "wb.active.insert_cols(9); wb.active['H2'] = wb.active['A1'].value")      # 自分で保存したものを、もう一度開く
    h.main(["check"])
    assert want not in capsys.readouterr().out
    assert re.search(mark, sheet_xml()[0])


def test_spill_part_is_written_only_when_needed(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    raw_book("book.xlsx", SPILL)
    wb = openpyxl.load_workbook("book.xlsx")
    wb.save("a.xlsx")
    assert openpyxl.load_workbook("a.xlsx").active["D1"].value.spill
    with zipfile.ZipFile("a.xlsx") as z:
        assert b"dynamicArrayProperties" in z.read("xl/metadata.xml")
        assert b'PartName="/xl/metadata.xml"' in z.read("[Content_Types].xml") and b"relationships/sheetMetadata" in z.read("xl/_rels/workbook.xml.rels")
    wb.active["D1"] = 5
    wb.save("b.xlsx")
    assert "xl/metadata.xml" not in sheet_xml("b.xlsx")[1]


def test_empty_text_written_by_ai_is_an_empty_cell(tmp_path, monkeypatch):
    """読んだ空の文字は残すが、AI が "" を入れて消したセルは、今までどおり空のセルにする。"""
    monkeypatch.chdir(tmp_path)
    raw_book("book.xlsx", EMPTY)
    wb = openpyxl.load_workbook("book.xlsx")
    wb.active["A2"] = ""
    wb.save("book.xlsx")
    assert h.Book(Path("book.xlsx")).blanks == [("表", 1, 2)]


@pytest.mark.parametrize("formula, want", [("SUM(A1:B3)", False), ("COUNTA(B:B)", True), ("B1", True), ("A2&amp;A3", False), ("SUM(A1:B3)+B1", True)])
def test_empty_text_matters_only_when_a_formula_sees_it(tmp_path, monkeypatch, formula, want):
    monkeypatch.chdir(tmp_path)
    raw_book("book.xlsx", EMPTY, f'<c r="E1"><f>{formula}</f></c>')
    book = h.Book(Path("book.xlsx"))
    assert h.seen_blanks(book, book.blanks) == (([("表", 1, 2)], [("表", 1, 5)]) if want else ([], []))


@needs_office
def test_lost_empty_text_is_a_warning_not_ng(tmp_path, monkeypatch, capsys):
    """わざと列ごと消したのと、普通の openpyxl で落ちたのは、後からは見分けられない。NG にすると、わざと消した人が止まる。"""
    for first, body, told in (("", "wb.active['H1'] = 'メモ'", True), ("import excel_harness\n", "wb.active.delete_cols(2)", True), ("import excel_harness\n", "wb.active['H1'] = 'メモ'", False)):
        d = tmp_path / str(len(list(tmp_path.iterdir())))
        d.mkdir()
        monkeypatch.chdir(d)
        shutil.copy(h.__file__, d)
        raw_book("book.xlsx", EMPTY, '<c r="E1"><f>COUNTA(A1:B3)</f></c>')
        assert h.main(["init", "book.xlsx"]) == 0
        by_ai(first, body)
        capsys.readouterr()
        h.main(["check"])
        out = capsys.readouterr().out
        assert ('注意  空の文字（""）が入ったセル 1 個が、1つも無くなった（表!B1' in out) == told, (first, body)
        assert "失われたもの" not in out


def spill_book(name, spills, arrays):
    from openpyxl.worksheet.formula import ArrayFormula
    wb = sheet([[1], [2], [1]])
    for at, f in [*spills, *arrays]:
        wb.active[at] = ArrayFormula(at, f)
        wb.active[at].value.spill = (at, f) in spills
    wb.save(name)
    return h.Book(Path(name))


@pytest.mark.parametrize("old, new, want", [
    (([("D3", "=UNIQUE(A1:A3)")], [("D2", "=SUM(A1:A3*2)")]), ([("D4", "=UNIQUE(A1:A3)")], [("D3", "=SUM(A1:A3*2)")]), []),      # 1行足した
    (([("D1", "=UNIQUE(A1:A3)")], [("F1", "=UNIQUE(A1:A3)")]), ([("D1", "=UNIQUE(A1:A3)")], [("F1", "=UNIQUE(A1:A3)")]), []),      # 同じ式の、昔からの配列の式
    (([("D3", "=UNIQUE(A1:A3)")], [("D2", "=SUM(A1:A3*2)")]), ([], [("D4", "=UNIQUE(A1:A3)"), ("D3", "=SUM(A1:A3*2)")]), ["表!D4"]),
    (([("D3", "=UNIQUE(A1:A3)")], []), ([], []), []),      # 式ごと消した。変わったセルとして見える
])
def test_old_array_formulas_are_not_lost_spills(tmp_path, monkeypatch, old, new, want):
    monkeypatch.chdir(tmp_path)
    assert [h.a1(c) for _, cells, _ in h.lost_marks(spill_book("old.xlsx", *old), spill_book("new.xlsx", *new)) for c in cells] == want


def test_write_only_and_rich_text_keep_the_marks(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    raw_book("book.xlsx", SPILL)
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("表")
    for row in openpyxl.load_workbook("book.xlsx").active.values:
        ws.append(row)
    wb.save("copy.xlsx")
    xml, names = sheet_xml("copy.xlsx")
    assert 'cm="1"' in xml and "xl/metadata.xml" in names
    # 共有文字列で書かれたブックを rich_text=True で開く
    raw_book("plain2.xlsx", '<c r="A1" t="s"><v>0</v></c>', '<c r="B1" t="s"><v>1</v></c>')
    with zipfile.ZipFile("plain2.xlsx") as a, zipfile.ZipFile("shared.xlsx", "w") as b:
        for n in a.namelist():
            x = a.read(n).decode("utf-8") if n.endswith((".xml", ".rels")) else a.read(n)
            if n == "[Content_Types].xml":
                x = x.replace("</Types>", '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
            b.writestr(n, x)
        b.writestr("xl/sharedStrings.xml", '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></si><si><t></t></si></sst>')
    for rich in (False, True):
        openpyxl.load_workbook("shared.xlsx", rich_text=rich).save("again.xlsx")
        got = h.Book(Path("again.xlsx"))
        assert got.blanks == [("表", 1, 2)] and dict(got.ruby) == {"東京": [("表", 1, 1)]}, rich


def test_formula_cell_marked_as_inline_text_opens(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    raw_book("book.xlsx", '<c r="E1" t="inlineStr"><f>A2&amp;"x"</f></c>')
    assert openpyxl.load_workbook("book.xlsx").active["E1"].value == '=A2&"x"'


@needs_office
def test_results_of_formulas_that_see_empty_text_are_told(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    raw_book("book.xlsx", EMPTY, '<c r="E1"><f>COUNTA(A1:B3)</f></c>')
    assert h.main(["init", "book.xlsx"]) == 0
    h.main(["check"])
    assert '空の文字（""）が入ったセルを見ている式 1 個: 表!E1。LibreOffice は空のセルとして計算する' in capsys.readouterr().out


@needs_office
def test_answer_that_differs_because_of_empty_text_is_unverified(tmp_path, monkeypatch, capsys):
    """LibreOffice は空の文字を数えない。Excel で合う「確認」を、AI に書き換えさせない。関係ない式の間違いは、今までどおり NG。"""
    monkeypatch.chdir(tmp_path)
    raw_book("book.xlsx", EMPTY, '<c r="D1"><f>E1*2</f></c>', '<c r="E1"><f>COUNTA(A1:B3)</f></c>')
    wb = openpyxl.load_workbook("book.xlsx")
    wb.active["F1"] = "=LEN(A1)"
    wb.save("book.xlsx")
    assert h.main(["init", "book.xlsx"]) == 0
    spec("- 範囲: 表!*", "- 範囲: 表!*\n- 確認: 表!E1 = 4\n- 確認: 表!D1 = 8\n- 確認: 表!F1 = 9")
    h.main(["confirm", "R1", "手で数えた"])
    capsys.readouterr()
    h.main(["check"])
    out = capsys.readouterr().out
    assert out.count("Excel では合うかもしれない") == 2 and out.count("確認が合わない") == 1 and "確認が合わない「表!F1 = 9」" in out


def test_runs_from_python_without_a_terminal(tmp_path):
    """コマンド画面が無く、Python の中から呼ぶだけの環境（SKILL.md の 0 に書いた形）でも動く。"""
    import subprocess
    tool = Path(h.__file__)
    shutil.copyfile(tool, tmp_path / tool.name)
    code = """import os, sys
class Out:
    text = ""
    def write(self, x): Out.text += x; return len(x)
    def flush(self): pass
real, sys.stdout = sys.stdout, Out()
os.chdir(sys.argv[1]); sys.path.insert(0, ".")
import excel_harness
codes = [excel_harness.main(["brief", "まず中身を知る"]), excel_harness.main(["brief", "--id", "R1"])]
sys.stdout = real
assert codes == [0, 0] and "履歴を作った" in Out.text and Out.text.count("―― 終わり（1/1 ページ）") == 2, Out.text
"""
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(tmp_path / "book.xlsx")
    r = subprocess.run([sys.executable, "-c", code, str(tmp_path)], capture_output=True, text=True, encoding="utf-8", errors="replace")
    assert r.returncode == 0, r.stderr
    assert (tmp_path / "history_state.json").exists() and (tmp_path / "spec.md").exists()


def lose_py():
    """対象の環境: 名前が .py のファイルだけが、次に使うときには消えている。"""
    for x in list(Path(".").glob("*.py")):
        x.unlink()


def test_py_that_is_not_kept_comes_back_from_its_text_copy(pyproj, capsys):
    assert Path("make.py.txt").read_bytes() == Path("make.py").read_bytes()
    assert Path("history_0001_make.py.txt").exists() and not list(Path(".").glob("history_*.py"))
    Path("make.py").write_text(SMALL_PY.replace("= 10", "= 11"), encoding="utf-8")
    assert h.main(["impact"]) == 0
    lose_py()
    capsys.readouterr()
    assert h.main(["impact"]) == 0
    got = capsys.readouterr()
    assert "make.py.txt から戻した" in got.err and "10 → 11" in got.out
    assert h.Project(Path.cwd()).tracked() == ["book.xlsx", "spec.md", "make.py"]


def test_edited_text_copy_is_used_and_a_clash_stops(pyproj, capsys):
    Path("make.py.txt").write_text(SMALL_PY.replace("= 10", "= 12"), encoding="utf-8")
    assert h.main(["impact"]) == 0
    assert openpyxl.load_workbook("book.xlsx").active["A1"].value == 12
    Path("make.py").write_text(SMALL_PY.replace("= 10", "= 13"), encoding="utf-8")
    Path("make.py.txt").write_text(SMALL_PY.replace("= 10", "= 14"), encoding="utf-8")
    capsys.readouterr()
    assert h.main(["impact"]) == 1
    assert "どちらが新しいか分からない" in capsys.readouterr().err
    assert "= 13" in Path("make.py").read_text(encoding="utf-8") and "= 14" in Path("make.py.txt").read_text(encoding="utf-8")


def test_both_copies_lost_come_back_from_the_last_version(pyproj, capsys):
    Path("make.py").write_text(SMALL_PY.replace("= 10", "= 11"), encoding="utf-8")
    h.main(["save", "途中", "--wip"])
    lose_py()
    Path("make.py.txt").unlink()
    assert h.main(["impact"]) == 0
    assert "版 2 の写しから戻した" in capsys.readouterr().err and "= 11" in Path("make.py").read_text(encoding="utf-8")


def test_restore_sets_both_copies(pyproj):
    Path("make.py").write_text(SMALL_PY.replace("= 10", "= 11"), encoding="utf-8")
    h.main(["save", "途中", "--wip"])
    lose_py()
    assert h.main(["restore", "1"]) == 0
    assert "= 10" in Path("make.py").read_text(encoding="utf-8") and Path("make.py.txt").read_bytes() == Path("make.py").read_bytes()
    assert h.main(["impact"]) == 0


def test_start_from_a_text_copy_only(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    Path("make.py.txt").write_text(SMALL_PY, encoding="utf-8")
    assert h.main(["init", "book.xlsx", "--py", "make.py.txt"]) == 0
    assert Path("make.py").exists() and h.Project(tmp_path).state["py"] == "make.py"


def test_history_kept_as_py_by_the_former_version_still_works(pyproj, capsys):
    Path("history_0001_make.py.txt").rename("history_0001_make.py")
    Path("make.py").write_text(SMALL_PY.replace("= 10", "= 11"), encoding="utf-8")
    assert h.main(["save", "途中", "--wip"]) == 0 and h.main(["restore", "1"]) == 0
    assert "= 10" in Path("make.py").read_text(encoding="utf-8")
    Path("history_0001_make.py").unlink()      # 前の版で始めたものが、環境の都合で消えていたとき
    capsys.readouterr()
    assert h.main(["impact"]) == 0 and h.main(["restore", "1"]) == 1
    assert "写しが無いので、戻せない" in capsys.readouterr().err


def test_tool_runs_as_text_and_keeps_both_names(tmp_path):
    import subprocess
    tool = Path(h.__file__)
    shutil.copyfile(tool, tmp_path / "excel_harness.py.txt")
    shutil.copyfile(tool.with_name("xlsx2py.py"), tmp_path / "xlsx2py.py.txt")
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(tmp_path / "book.xlsx")

    def run(*a):
        return subprocess.run([sys.executable, *a], cwd=tmp_path, capture_output=True, text=True, encoding="utf-8", errors="replace")
    r = run("xlsx2py.py.txt", "book.xlsx", "make.py")
    assert r.returncode == 0 and (tmp_path / "make.py.txt").read_bytes() == (tmp_path / "make.py").read_bytes(), r.stdout + r.stderr
    (tmp_path / "make.py").unlink()
    r = run("excel_harness.py.txt", "init", "book.xlsx", "--py", "make.py")
    assert r.returncode == 0, r.stderr
    assert (tmp_path / "excel_harness.py").exists() and (tmp_path / "xlsx2py.py").exists()
    guide = (tmp_path / "AGENTS.md").read_text(encoding="utf-8")
    assert "python excel_harness.py.txt brief" in guide and "import excel_harness.py" not in guide
    assert run("-c", "import excel_harness").returncode == 0
    assert run("xlsx2py.py.txt", "book.xlsx", "make.py").returncode == 1      # 既にあるものは上書きしない


def test_words_and_loose_ranges_in_the_input_line(proj, capsys):
    """「入力」に文章が書かれても止めず、使わなかったことと、書ける形を知らせる。読める書き方は読む。"""
    wb = openpyxl.load_workbook("book.xlsx")
    wb.save("book.xlsx")
    spec("- 範囲: 入力!*", "- 範囲: 入力!*\n- 入力: 基準値と数量を毎日、手で入れる")
    capsys.readouterr()
    h.main(["check"])
    out = capsys.readouterr().out
    assert "NG" not in out.replace("結果: ", "") and "セルの範囲ではないので、使っていない" in out and "「- 入力: 入力!B2:C6」" in out
    items = h.parse_spec("## R1 a\n- 範囲: 入力!*\n- 入力: 入力シートの B2:B6（毎日）、C2:C6、F列、'シート（1）'!A1\n", Path("."))[1]
    assert items[0].inputs == [("入力", 2, 2, 6, 2), ("入力", 2, 3, 6, 3), ("入力", 1, 6, h.MAX_ROW, 6), ("シート（1）", 1, 1, 1, 1)] and not items[0].words
    assert h.parse_spec("## R1 a\n- 範囲: 集計シート全体\n", Path("."))[1][0].bad == ["集計シート全体"]


@needs_office
def test_writing_the_spec_is_not_a_change_of_the_book(proj, capsys):
    assert h.main(["save", "出発点"]) == 0
    spec("（このシートが何を計算し、誰がどう使うか）", "入力の表")
    spec("（このシートが何を計算し、誰がどう使うか）", "合計を出す")
    capsys.readouterr()
    assert h.main(["check"]) == 0
    out = capsys.readouterr().out
    assert "設計書の文だけが変わった項目 2 個" in out and "confirm R1 R2" in out
    edit(集計_B8="=SUM(B2:B5)")
    capsys.readouterr()
    assert h.main(["check"]) == 1
    out = capsys.readouterr().out
    assert "NG  R2 集計: 前に確かめたあと、中身が変わった（集計!B8）" in out and "confirm R2" in out and "だけが変わった項目 1 個" in out


@needs_office
def test_narrowing_the_range_or_adding_input_does_not_hide_a_change(proj, capsys):
    edit(入力_E1=5)
    h.main(["confirm", "R1", "定数を足した"])
    assert h.main(["save", "出発点"]) == 0
    text = Path("spec.md").read_text(encoding="utf-8")
    for new in ("- 範囲: 入力!A1:C6", "- 範囲: 入力!*\n- 入力: 入力!E1"):
        edit(入力_E1=6)
        spec("- 範囲: 入力!*", new)
        capsys.readouterr()
        assert h.main(["check"]) == 1
        assert "NG  R1 入力: 前に確かめたあと、中身が変わった" in capsys.readouterr().out
        Path("spec.md").write_text(text, encoding="utf-8")


def test_start_writes_input_candidates_as_ranges(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    make()
    h.main(["init", "book.xlsx"])
    text = Path("spec.md").read_text(encoding="utf-8")
    assert "- 入力の候補: 入力!B2:C6" in text and "だめな例" in text
    items = h.read_spec(tmp_path)[1]
    assert [i.id for i in items] == ["R1", "R2", "R3"] and not items[0].inputs      # 候補は、人が決めるまで効かない
    capsys.readouterr()
    h.main(["check"])
    assert "「入力の候補」が決まっていない項目 1 個: R1" in capsys.readouterr().out
    spec("- 入力の候補:", "- 入力:")
    assert h.read_spec(tmp_path)[1][0].inputs == [("入力", 2, 2, 6, 3)]


KEEPS = {".xlsx", ".md", ".txt", ".json", ".csv"}      # 残る場所に保存できる名前（.py と .gz は断られる）


def next_talk(tmp_path, monkeypatch, n, *names):
    """会話が変わって作業場所が空になり、残したファイルだけを渡し直した状態。"""
    new = tmp_path / f"talk{n}"
    new.mkdir()
    for x in names:
        assert Path(x).suffix in KEEPS
        shutil.copyfile(x, new / x)
    monkeypatch.chdir(new)


def test_history_comes_back_from_one_file_in_the_next_talk(proj, tmp_path, monkeypatch, capsys):
    edit(入力_B2=20)
    assert h.main(["save", "控え", "--wip"]) == 0
    assert "残すファイル" in capsys.readouterr().out
    before = {x.name: x.read_bytes() for x in Path(".").glob("history_*") if x.name != "history_pack.txt"}
    next_talk(tmp_path, monkeypatch, 1, "book.xlsx", "spec.md", "history_pack.txt")
    assert h.main(["log"]) == 0
    got = capsys.readouterr()
    assert "控え" in got.out and "履歴を戻した" in got.err
    assert {x.name: x.read_bytes() for x in Path(".").glob("history_*") if x.name != "history_pack.txt"} == before and Path("AGENTS.md").exists()
    assert h.main(["impact"]) == 0 and "10 → 20" in capsys.readouterr().out
    assert h.main(["restore", "1"]) == 0


def test_py_source_survives_the_next_talk(pyproj, tmp_path, monkeypatch, capsys):
    Path("make.py").write_text(SMALL_PY.replace("= 10", "= 11"), encoding="utf-8")
    h.main(["save", "途中", "--wip"])
    assert "残す場所へ" not in capsys.readouterr().out
    next_talk(tmp_path, monkeypatch, 1, "book.xlsx", "history_pack.txt")      # 設計書とコードは、まとめに入っている
    assert h.main(["impact"]) == 0 and "10 → 11" in capsys.readouterr().out


def test_old_file_handed_over_again_is_told(proj, tmp_path, monkeypatch, capsys):
    shutil.copyfile("book.xlsx", tmp_path / "old.xlsx")
    edit(入力_B2=20)
    h.main(["save", "新しい値", "--wip"])
    shutil.copyfile(tmp_path / "old.xlsx", "book.xlsx")      # 新しいほうを保存し忘れた
    next_talk(tmp_path, monkeypatch, 1, "book.xlsx", "spec.md", "history_pack.txt")
    capsys.readouterr()
    h.main(["brief", "続き"])
    out = capsys.readouterr().out
    assert "book.xlsx は版 1 の中身のまま（最新は版 2）" in out and "restore 2" in out
    assert h.main(["restore", "2"]) == 0
    assert openpyxl.load_workbook("book.xlsx")["入力"]["B2"].value == 20


def test_broken_pack_is_refused_and_nothing_is_overwritten(proj, tmp_path, monkeypatch, capsys):
    text = Path("history_pack.txt").read_text(encoding="utf-8")
    Path("history_pack.txt").write_text(text[:3000], encoding="utf-8")
    next_talk(tmp_path, monkeypatch, 1, "book.xlsx", "spec.md", "history_pack.txt")
    assert h.main(["brief", "x"]) == 1
    assert "壊れている" in capsys.readouterr().err and not Path("history_state.json").exists()


def test_pack_leaves_out_old_versions_but_keeps_the_base(proj, tmp_path, monkeypatch, capsys):
    for n in range(9):
        edit(入力_B2=100 + n)
        h.main(["save", f"控え{n}", "--wip"])
    next_talk(tmp_path, monkeypatch, 1, "book.xlsx", "spec.md", "history_pack.txt")
    assert h.main(["impact"]) == 0 and Path("history_0001_book.xlsx").exists() and not Path("history_0003_book.xlsx").exists()
    capsys.readouterr()
    assert h.main(["restore", "3"]) == 1 and "入れていない古い版" in capsys.readouterr().err
    assert h.main(["restore", "9"]) == 0
    assert not list(Path(".").glob("*.gz"))


@needs_office
def test_done_does_the_rest_in_one_go(proj, tmp_path, monkeypatch, capsys):
    edit(入力_B2=20)
    capsys.readouterr()
    assert h.main(["done", "基準値を変えた"]) == 0
    out = capsys.readouterr().out
    assert "できた（版 2）" in out and "入力!B2（品1・基準値）: 10 → 20" in out and "605 → 616" in out and "聞かずに覚え直した" in out
    assert "残すファイル" in out and ": book.xlsx、history_pack.txt" in out
    text = Path("spec.md").read_text(encoding="utf-8")
    assert "- 確認: 集計!B8 = 560" in text and "まとめ!B1 = 616" in text
    next_talk(tmp_path, monkeypatch, 1, "book.xlsx", "history_pack.txt")
    assert h.main(["done", "何もしていない"]) == 1 and "前のブックをもう一度渡して" in capsys.readouterr().out
    assert Path("spec.md").read_text(encoding="utf-8") == text


@needs_office
def test_done_stops_when_a_formula_moves_a_known_number_until_it_is_ok(proj, capsys):
    edit(集計_B8="=SUM(B2:B5)")
    capsys.readouterr()
    assert h.main(["done", "範囲を変えた"]) == 1
    out = capsys.readouterr().out
    assert "？ 覚えている数字が変わった: 集計!B8" in out and "550 → 300" in out and "ok 集計!B8" in out
    assert h.main(["ok", "集計!B8", "まとめ!B1"]) == 0 and h.main(["done", "範囲を変えた"]) == 0
    assert "- 確認: 集計!B8 = 300" in Path("spec.md").read_text(encoding="utf-8")


@needs_office
def test_done_warns_about_the_old_number_left_in_formulas(proj, capsys):
    edit(入力_E1=0.05, 集計_D2="=B2*入力!E1", 集計_D3="=B3*0.05", 集計_D4="=B4*0.95")
    assert h.main(["done", "率を足した"]) == 0
    edit(入力_E1=0.08)
    capsys.readouterr()
    assert h.main(["done", "率を変えた"]) == 0
    assert "変える前の数が、式の中に直接残っている: 0.05（集計!D3）、0.95（集計!D4）" in capsys.readouterr().out


@needs_office
def test_done_adds_new_sheets_and_moves_known_numbers(proj, capsys):
    wb = openpyxl.load_workbook("book.xlsx")
    wb.create_sheet("新しい")["A1"] = "=集計!B8*2"
    wb.save("book.xlsx")
    assert h.main(["done", "シートを足した"]) == 0
    assert "## R4 新しい" in Path("spec.md").read_text(encoding="utf-8")
    insert_row("集計", 8)
    capsys.readouterr()
    assert h.main(["done", "行を足した"]) == 0, capsys.readouterr().out
    assert "- 確認: 集計!B9 = 550" in Path("spec.md").read_text(encoding="utf-8")
    wb = openpyxl.load_workbook("book.xlsx")
    del wb["新しい"]
    wb.save("book.xlsx")
    assert h.main(["done", "シートを消した"]) == 1
    assert h.main(["done", "シートを消した", "--removed-ok", "新しいシートはもう要らない"]) == 0
    assert "新しい" not in [i.title for i in h.read_spec(Path("."))[1]]


@needs_office
def test_ok_refuses_errors_and_plain_cells(proj, capsys):
    edit(まとめ_C1="=1/0")
    for ref in ("まとめ!C1", "入力!B2", "まとめ!B1:B2", "何か"):
        assert h.main(["ok", ref]) == 1


@needs_office
def test_split_code_is_found_by_cell_and_comes_back(tmp_path, monkeypatch, capsys):
    import xlsx2py
    monkeypatch.setattr(xlsx2py, "SPLIT", 100)
    monkeypatch.chdir(tmp_path)
    make()
    assert xlsx2py.main(["book.xlsx", "make.py"]) == 0
    assert "3 個へ分けた" in capsys.readouterr().out and Path("make_02_集計.py.txt").exists()
    assert h.main(["init", "book.xlsx", "--py", "make.py"]) == 0
    capsys.readouterr()
    assert h.main(["brief", "--code", "集計!B8", "入力!B3"]) == 0
    out = capsys.readouterr().out
    assert "[make_02_集計.py.txt" in out and "=SUM(B2:B6)" in out and "[make_01_入力.py.txt" in out
    x = Path("make_02_集計.py.txt")
    x.write_text(x.read_text(encoding="utf-8").replace("=SUM(B2:B6)", "=SUM(B2:B5)"), encoding="utf-8")
    if h.main(["done", "範囲を変えた"]):      # 範囲を狭めたので、入れ忘れでないかを聞く
        out = capsys.readouterr().out
        assert "新しい式" in out and h.main(["ok", *asked_cells(out)]) == 0
    assert openpyxl.load_workbook("book.xlsx")["集計"]["B8"].value == "=SUM(B2:B5)"
    next_talk(tmp_path, monkeypatch, 1, "book.xlsx", "history_pack.txt")
    assert h.main(["impact"]) == 0 and Path("make_02_集計.py").read_bytes() == Path("make_02_集計.py.txt").read_bytes()


def test_remembered_numbers_can_always_be_read_back():
    from types import SimpleNamespace
    book = SimpleNamespace(sheets=["集計"], cells={})
    for v in (30222192.9, 1.5e14 + 0.5, 2.5e17, 1e-7, 0.05, -1234.5678, 0.1 + 0.2, 12, "文字", "2026-01-05", True):
        t = h.answer(("集計", 1, 1), v)
        assert h.read_test(t) and h.run_test(t, {("集計", 1, 1): v}, book) is None, t
        if isinstance(v, float) and abs(v) > 1e-3:
            assert h.run_test(t, {("集計", 1, 1): v * 1.000001}, book), t


@needs_office
def test_done_asks_about_a_new_total(proj, capsys):
    edit(まとめ_A5="合計", まとめ_B5="=集計!B8+100")
    capsys.readouterr()
    assert h.main(["done", "合計を足した"]) == 0
    out = capsys.readouterr().out
    assert "■ 本人に聞く" in out and "ok まとめ!B5" in out and "まとめ!B5（合計" in out


@pytest.mark.parametrize("layout", ["別々", "1か所", "平ら"])
def test_code_in_the_skill_works_wherever_the_files_are_put(tmp_path, monkeypatch, layout):
    """SKILL.md のコードをそのまま動かす。道具とブックが別のフォルダに置かれても、同じ場所に置かれても動く。"""
    import subprocess
    skill = Path(h.__file__).with_name("SKILL.md").read_text(encoding="utf-8")
    code = re.search(r"```python\n(.*?)```", skill, re.S)[1]
    monkeypatch.chdir(tmp_path)
    make()
    top = tmp_path / "data"
    tools, work = {"別々": ("Skills/excel-work", "Works/案件"), "1か所": ("Works/案件", "Works/案件"), "平ら": ("", "")}[layout]
    (top / tools).mkdir(parents=True, exist_ok=True)
    (top / work).mkdir(parents=True, exist_ok=True)
    shutil.copyfile("book.xlsx", top / work / "表.xlsx")
    shutil.copyfile(h.__file__, top / tools / "excel_harness.py.txt")
    code = code.replace('"ブック.xlsx"', '"表.xlsx"').replace('"/mnt/data"', repr(str(top)))
    r = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, encoding="utf-8", errors="replace")
    assert r.returncode and "history_pack.txt が無い" in r.stderr      # 渡し忘れて、新しい履歴を始めない
    code = code.replace("FIRST = False", "FIRST = True ")

    def go(extra=""):
        return subprocess.run([sys.executable, "-c", code + extra], capture_output=True, text=True, encoding="utf-8", errors="replace")
    r = go()
    assert "終了コード 0" in r.stdout and (top / work / "history_pack.txt").exists(), r.stdout + r.stderr
    r = go('sys.path.insert(0, ".")\nimport excel_harness, openpyxl\nw = openpyxl.load_workbook(BOOK); w["入力"]["B2"] = 20; w.save(BOOK)\nrun("impact")\n')
    assert "10 → 20" in r.stdout, r.stdout + r.stderr      # 2回目に動かしても、直したブックを上書きしない
    r = subprocess.run([sys.executable, "-c", code.replace("表.xlsx", "無い.xlsx")], capture_output=True, text=True, encoding="utf-8", errors="replace")
    assert r.returncode and "見つからない" in r.stderr and "表.xlsx" in r.stderr


@needs_office
def test_row_put_into_the_data_does_not_teach_a_wrong_total(proj, capsys):
    """値だけのシートに行を足し、式を直し忘れたら、間違った合計を覚え直さずに止める。"""
    wb = openpyxl.load_workbook("book.xlsx")
    wb["入力"].insert_rows(3)
    for k, v in zip("ABC", ("品1b", 5, 1)):
        wb["入力"][f"{k}3"] = v
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "品目を足した"]) == 1
    assert "？ 行がずれて、どの式も見なくなった値がある" in capsys.readouterr().out
    assert "- 確認: 集計!B8 = 550" in Path("spec.md").read_text(encoding="utf-8")


@needs_office
def test_range_that_misses_a_shifted_row_is_stopped(proj, capsys):
    edit(まとめ_D1="=SUM(入力!B2:B6)")
    assert h.main(["done", "基準値の合計を足した"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["入力"].insert_rows(3)
    wb["入力"]["B3"] = 5
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "行を足した"]) == 1
    out = capsys.readouterr().out
    assert "？ 入力 の 3〜6 行が 1 行下へずれたが" in out and "まとめ!D1" in out


@needs_office
@pytest.mark.parametrize("change", [{"入力_B3": None}, {"入力_B3": "25"}])
def test_cleared_or_text_input_does_not_update_the_known_number(proj, capsys, change):
    edit(**change)
    assert h.main(["done", "値を変えた"]) == 1
    assert "550" in Path("spec.md").read_text(encoding="utf-8")


@needs_office
def test_total_that_moves_and_changes_can_be_ok_at_the_new_place(proj, capsys):
    edit(入力_A7="品6", 入力_B7=60, 入力_C7=6)
    insert_row("集計", 7)
    edit(集計_A7="=入力!A7", 集計_B7="=入力!B7*入力!C7", 集計_B9="=SUM(B2:B7)-1")      # 行を足しただけではない変更
    capsys.readouterr()
    assert h.main(["done", "行を足した"]) == 1
    out = capsys.readouterr().out
    assert "集計!B8" in out and "550 → " in out
    edit(集計_B9="=SUM(B2:B7)")
    assert h.main(["done", "行を足した"]) == 0, capsys.readouterr().out
    text = Path("spec.md").read_text(encoding="utf-8")
    assert "- 確認: 集計!B9 = 910" in text and "集計!B8 =" not in text


@needs_office
def test_functions_office_cannot_compute_block_only_when_touched(proj, capsys):
    edit(まとめ_C1="=_xlfn.XLOOKUP(20,入力!B:B,入力!C:C)")
    Path("book.xlsx").replace("other.xlsx")
    for x in Path(".").glob("history_*"):
        x.unlink()
    Path("spec.md").unlink()
    Path("other.xlsx").replace("book.xlsx")
    assert h.main(["init", "book.xlsx"]) == 0
    edit(まとめ_A9="見出し")
    capsys.readouterr()
    assert h.main(["done", "見出しを足した"]) == 0
    assert "前の版のままなので計算していない" in capsys.readouterr().out
    edit(入力_B3=21)
    assert h.main(["done", "値を変えた"]) == 2


@needs_office
def test_renamed_sheet_keeps_the_known_numbers(proj, capsys):
    wb = openpyxl.load_workbook("book.xlsx")
    wb["集計"].title = "集計 2026"
    wb["まとめ"]["B1"] = "='集計 2026'!B8*1.1"
    for c in wb["集計 2026"]._charts:
        for x in c.series:
            for part in (x.val and x.val.numRef, x.cat and (x.cat.numRef or x.cat.strRef), x.tx and x.tx.strRef):
                if part:
                    part.f = re.sub(r"^'?集計'?!", "'集計 2026'!", part.f)
    wb.save("book.xlsx")
    assert h.main(["done", "名前を変えた"]) == 0, capsys.readouterr().out
    text = Path("spec.md").read_text(encoding="utf-8")
    assert "- 確認: '集計 2026'!B8 = 550" in text and "## R2 集計 2026" in text and "集計!" not in text.split("-->")[1]


def test_newer_pack_replaces_the_history_here_and_a_fork_stops(proj, tmp_path, monkeypatch, capsys):
    here = Path.cwd()
    away = tmp_path / "away"
    shutil.copytree(here, away, ignore=shutil.ignore_patterns("away"))
    monkeypatch.chdir(away)
    edit(入力_B2=20)
    h.main(["save", "あちらで直した", "--wip"])
    monkeypatch.chdir(here)
    for x in ("book.xlsx", "history_pack.txt"):
        shutil.copyfile(away / x, here / x)
    capsys.readouterr()
    assert h.main(["log"]) == 0 and "あちらで直した" in capsys.readouterr().out
    edit(入力_B2=30)
    h.main(["save", "こちらで直した", "--wip"])
    monkeypatch.chdir(away)
    edit(入力_B2=40)
    h.main(["save", "あちらでも直した", "--wip"])
    shutil.copyfile(here / "history_pack.txt", away / "history_pack.txt")
    assert h.main(["log"]) == 1 and "別々に進んでいる" in capsys.readouterr().err


@needs_office
def test_numbers_that_change_every_day_are_not_remembered(proj, capsys):
    edit(まとめ_A3="合計", まとめ_B3="=DATE(2027,3,31)-TODAY()")
    assert h.main(["ok", "まとめ!B3"]) == 1 and "毎回変わる" in capsys.readouterr().err
    book = h.Book(Path("book.xlsx"))
    assert ("まとめ", 3, 2) not in h.key_numbers(book, h.read_spec(Path("."))[1], h.values(Path("book.xlsx"), book)[0])


@needs_office
def test_managed_book_can_go_to_code_and_back(proj, monkeypatch, capsys, tmp_path):
    """管理下に置いたあとで、コードにして大きく直し、元の形に戻る。覚えた数字と履歴は続く。"""
    import xlsx2py
    shutil.copyfile(xlsx2py.__file__, "xlsx2py.py.txt")
    Path("xlsx2py.py.txt").write_text(Path("xlsx2py.py.txt").read_text(encoding="utf-8").replace("SPLIT = 60000", "SPLIT = 100  "), encoding="utf-8")
    capsys.readouterr()
    assert h.main(["code"]) == 0, capsys.readouterr().err
    assert "正本の .py だけを直す" in Path("AGENTS.md").read_text(encoding="utf-8")
    x = Path("作成_book_02_集計.py.txt")
    old_code = x.read_text(encoding="utf-8")
    x.write_text(old_code.replace("=SUM(B2:B6)", "=SUM(B2:B5)"), encoding="utf-8")
    assert h.main(["done", "範囲を変えた"]) == 1 and "550 → 300" in capsys.readouterr().out
    assert h.main(["ok", "集計!B8", "まとめ!B1"]) == 0 and h.main(["done", "範囲を変えた"]) == 0
    here = Path.cwd()
    next_talk(tmp_path, monkeypatch, 5, "book.xlsx", "history_pack.txt")
    Path("作成_book_02_集計.py.txt").write_text(old_code, encoding="utf-8")      # 残る場所にあった、前の版のコードも渡した
    capsys.readouterr()
    assert h.main(["brief", "続き"]) == 0
    assert "前の版の中身だったので" in capsys.readouterr().err
    assert openpyxl.load_workbook("book.xlsx")["集計"]["B8"].value == "=SUM(B2:B5)"
    Path("作成_book_02_集計.py").write_text(old_code, encoding="utf-8")      # 途中で古いコードに置き換わったら、作り直す前に止める
    assert h.main(["brief", "続き"]) == 1 and "restore" in capsys.readouterr().err
    n = h.Project(Path.cwd()).state["versions"][-1]["n"]
    assert h.main(["restore", str(n)]) == 0 and h.main(["code", "--end"]) == 0, capsys.readouterr().err
    assert not list(Path(".").glob("作成_*")) and "openpyxl で開いて保存すると" in Path("AGENTS.md").read_text(encoding="utf-8")
    edit(入力_B2=20)
    assert h.main(["done", "値を変えた"]) == 0
    monkeypatch.chdir(here)


def test_code_is_not_used_when_something_would_be_lost(proj, capsys):
    import zipfile
    import xlsx2py
    shutil.copyfile(xlsx2py.__file__, "xlsx2py.py.txt")
    with zipfile.ZipFile("book.xlsx", "a") as z:
        z.writestr("xl/pivotTables/pivotTable1.xml", "<x/>")
    h.main(["save", "ピボット", "--wip"])
    capsys.readouterr()
    assert h.main(["code"]) == 1 and "Excel を直接直す" in capsys.readouterr().err
    assert not list(Path(".").glob("作成_*")) and h.Project(Path.cwd()).source is None


def test_code_of_a_wide_row_points_at_one_cell(tmp_path, monkeypatch, capsys):
    import xlsx2py
    monkeypatch.chdir(tmp_path)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "横"
    ws.append([f"見出し\u3000{k}" for k in range(1, 61)])
    ws.append([k * 7 for k in range(1, 61)])
    ws["AF1"].font = openpyxl.styles.Font(bold=True)
    wb.save("book.xlsx")
    assert xlsx2py.main(["book.xlsx", "make.py"]) == 0
    h.main(["init", "book.xlsx", "--py", "make.py"])
    capsys.readouterr()
    h.main(["brief", "--code", "横!AF2", "横!C9", "見出し\u300031"])
    out = capsys.readouterr().out
    assert "横!AF2 は、この行の 32 番目: 224" in out and "空のセル。足すなら、make.py.txt" in out and "「見出し\u300031」 1 か所" in out
    h.main(["brief", "--code", "横!AF1"])
    assert "style(" in capsys.readouterr().out


def test_nothing_is_left_when_the_conversion_stops_halfway(tmp_path, monkeypatch, capsys):
    import xlsx2py
    monkeypatch.chdir(tmp_path)
    make()
    monkeypatch.setattr(xlsx2py, "diff", lambda *a: (_ for _ in ()).throw(KeyboardInterrupt()))
    with pytest.raises(KeyboardInterrupt):
        xlsx2py.main(["book.xlsx", "make.py"])
    assert [x.name for x in Path(".").iterdir()] == ["book.xlsx"]


@needs_office
def test_row_added_at_the_end_must_be_inside_the_total(proj, capsys):
    """データの最後に1行足して、合計の範囲を直し忘れたら止める。別のシートの合計でも、同じシートの合計でも。"""
    edit(まとめ_D1="=SUM(入力!B2:B6)", 入力_E8="=SUM(C2:C6)")
    assert h.main(["done", "合計を足した"]) == 0
    edit(入力_A7="品6", 入力_B7=60, 入力_C7=6)
    capsys.readouterr()
    assert h.main(["done", "品目を足した"]) == 1
    out = capsys.readouterr().out
    assert "？ まとめ!D1 が見ているのは 入力!B2:B6 までで、続きに足された 入力!B7（60）" in out and "ok 入力!E8" in out
    edit(まとめ_D1="=SUM(入力!B2:B7)", 入力_E8="=SUM(C2:C7)")
    assert h.main(["done", "品目を足した"]) == 0, capsys.readouterr().out


@needs_office
def test_total_pushed_down_without_widening_is_stopped(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**{f"計!B{r}": r * 10 for r in range(2, 7)}, "計!A7": "合計", "計!B7": "=SUM(B2:B6)"})
    h.main(["init", "book.xlsx"])
    assert h.main(["ok", "計!B7"]) == 0
    write_book({**{f"計!B{r}": r * 10 for r in range(2, 8)}, "計!A8": "合計", "計!B8": "=SUM(B2:B6)"})
    capsys.readouterr()
    assert h.main(["done", "1行足した"]) == 1 and "？ 計!B8 が見ているのは 計!B2:B6 まで" in capsys.readouterr().out
    write_book({**{f"計!B{r}": r * 10 for r in range(2, 8)}, "計!A8": "合計", "計!B8": "=SUM(B2:B7)"})
    assert h.main(["done", "1行足した"]) == 0 and "→ 270" in capsys.readouterr().out      # 正しく広げたら聞かない


@needs_office
def test_running_totals_and_new_total_rows_are_not_mistaken(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(n):
        return {**{f"表!B{r}": r for r in range(2, n + 1)}, **{f"表!C{r}": f"=SUM(B$2:B{r})" for r in range(3, n + 1)}, **{f"平均!A{r}": f"=AVERAGE(表!B{r - 2}:B{r})" for r in range(4, n + 1)}}
    write_book(cells(8))
    h.main(["init", "book.xlsx"])
    write_book(cells(9))
    assert h.main(["done", "1日足した"]) == 0, capsys.readouterr().out
    write_book({**cells(9), "表!B10": "=SUM(B2:B9)", "計!A1": "=SUM(表!B2:B9)"})
    assert h.main(["done", "合計の行を足した"]) == 0, capsys.readouterr().out


@needs_office
def test_waiting_for_the_answer_survives_the_next_talk(proj, tmp_path, monkeypatch, capsys):
    assert h.main(["done", "出発点"]) == 0
    edit(集計_B8="=SUM(B2:B5)")
    capsys.readouterr()
    assert h.main(["done", "範囲を変えた"]) == 1
    out = capsys.readouterr().out
    assert "途中の控えとして残した" in out and "ok 集計!B8 まとめ!B1" in out and ": book.xlsx、history_pack.txt" in out
    next_talk(tmp_path, monkeypatch, 1, "book.xlsx", "history_pack.txt")
    for cmd in (["brief", "続き"], ["log"]):
        assert h.main(cmd) == 0
        out = capsys.readouterr().out
        assert "本人の答えを待っている: 範囲を変えた" in out and "550 → 300" in out and "ok 集計!B8 まとめ!B1 だけで仕上がる" in out
    assert h.main(["ok", "集計!B8", "まとめ!B1"]) == 0
    assert "できた（版" in capsys.readouterr().out
    assert h.main(["done", "範囲を変えた"]) == 0 and "もう保存してある" in capsys.readouterr().out
    h.main(["log"])
    assert "待っている:" not in capsys.readouterr().out


@needs_office
def test_known_number_can_be_moved_far_or_given_up(proj, capsys):
    assert h.main(["done", "出発点"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb.create_sheet("新表")["C50"] = "=集計!B8*1.1"
    del wb["まとめ"]._cells[(1, 2)]
    wb["まとめ"]["A1"] = "=1+1"
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "移した"]) == 1 and "ok 新しい場所 --from まとめ!B1" in capsys.readouterr().out
    assert h.main(["ok", "新表!C50", "--from", "まとめ!B1"]) == 0
    assert h.main(["done", "移した"]) == 0, capsys.readouterr().out
    text = Path("spec.md").read_text(encoding="utf-8")
    assert "- 確認: 新表!C50 = 605" in text and "まとめ!B1 =" not in text
    wb = openpyxl.load_workbook("book.xlsx")
    del wb["新表"]._cells[(50, 3)]
    wb["新表"]["A1"] = "=1+1"
    wb.save("book.xlsx")
    assert h.main(["done", "消した"]) == 1 and h.main(["done", "消した", "--removed-ok", re.search(r'--removed-ok "([^"]+)"', capsys.readouterr().out)[1]]) == 0
    assert "新表!C50 =" not in Path("spec.md").read_text(encoding="utf-8")


@needs_office
def test_going_back_is_one_restore_and_one_done(proj, capsys):
    """大きく作り直している途中でも、コードにする前の版へ戻せる。コードの直しを自分で元に戻しても止まらない。"""
    import xlsx2py
    shutil.copyfile(xlsx2py.__file__, "xlsx2py.py.txt")
    Path("分析.py.txt").write_text("print(1)\n", encoding="utf-8")
    assert h.main(["done", "出発点"]) == 0
    first = h.Project(Path.cwd()).state["versions"][-1]["n"]
    assert h.main(["code"]) == 0
    x = Path("作成_book.py.txt")
    old = x.read_text(encoding="utf-8")
    x.write_text(old.replace("=SUM(B2:B6)", "=SUM(B2:B5)"), encoding="utf-8")
    assert h.main(["done", "範囲"]) == 1 and h.main(["ok", "集計!B8", "まとめ!B1"]) == 0
    x.write_text(old, encoding="utf-8")
    assert h.main(["done", "やっぱり元に"]) == 1 and h.main(["ok", "集計!B8", "まとめ!B1"]) == 0, capsys.readouterr().err
    capsys.readouterr()
    assert h.main(["restore", str(first)]) == 0
    assert "に戻した（中身は版" in capsys.readouterr().out and not x.exists() and Path("分析.py.txt").exists()
    assert h.main(["done", "作り直す前に戻した"]) == 0
    p = h.Project(Path.cwd())
    assert p.source is None and p.version()["kind"] == "合格"
    edit(入力_B2=20)
    assert h.main(["done", "値を変えた"]) == 0, capsys.readouterr().out
    assert h.main(["code"]) == 0, capsys.readouterr().err


def test_going_back_to_the_first_version_is_not_blocked(proj, capsys):
    edit(入力_B2=20)
    h.main(["save", "途中", "--wip"])
    assert h.main(["restore", "1"]) == 0 and h.main(["done", "始めに戻した"]) == 0, capsys.readouterr().out


@needs_office
def test_new_data_without_a_formula_row_is_told(proj, capsys):
    edit(入力_A7="品6", 入力_B7=60, 入力_C7=6)
    capsys.readouterr()
    assert h.main(["done", "品目を足した"]) == 0
    assert "足した値を、どの式も見ていない: 入力!B7、入力!C7" in capsys.readouterr().out


@needs_office
def test_total_beside_the_table_and_counts_of_text_are_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(n):
        return {**{f"表!A{r}": "完了" for r in range(2, n + 1)}, **{f"表!B{r}": r for r in range(2, n + 1)}, **{f"表!C{r}": f"=B{r}*2" for r in range(2, n + 1)}}
    fixed = {"表!E3": "=SUM(C2:C8)", "計!A1": '=COUNTIF(表!A2:A8,"完了")'}
    write_book({**cells(8), **fixed})
    h.main(["init", "book.xlsx"])
    write_book({**cells(9), **fixed})
    capsys.readouterr()
    assert h.main(["done", "1行足した"]) == 1
    out = capsys.readouterr().out
    assert "？ 表!E3 が見ているのは 表!C2:C8 まで" in out and "？ 計!A1 が見ているのは 表!A2:A8 まで" in out
    assert h.main(["ok", "表!E3", "計!A1"]) == 0 and "できた" in capsys.readouterr().out      # 入れないのが正しいと言われた


@needs_office
def test_next_month_and_filled_zeros_are_not_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**{f"明細!C{r}": r for r in range(2, 32)}, "まとめ!B2": "=SUM(明細!C2:C31)", **{f"月!B{r}": 0 for r in (5, 6, 7, 9, 10, 11)}, "月!B8": "=SUM(B5:B7)", "月!B12": "=SUM(B9:B11)"})
    h.main(["init", "book.xlsx"])
    write_book({**{f"明細!C{r}": r for r in range(2, 62)}, "まとめ!B2": "=SUM(明細!C2:C31)", "まとめ!B3": "=SUM(明細!C32:C61)", "月!B5": 3, "月!B6": 4, "月!B7": 5, **{f"月!B{r}": 0 for r in (9, 10, 11)},
                "月!B8": "=SUM(B5:B7)", "月!B12": "=SUM(B9:B11)"})
    assert h.main(["done", "翌月と実績を入れた"]) == 0, capsys.readouterr().out


@needs_office
def test_ok_after_the_old_book_came_back_is_refused(proj, tmp_path, capsys):
    assert h.main(["done", "出発点"]) == 0
    shutil.copyfile("book.xlsx", tmp_path / "old.keep")
    edit(集計_B8="=SUM(B2:B5)")
    assert h.main(["done", "範囲を変えた"]) == 1
    n = h.Project(Path.cwd()).version()["n"]
    shutil.copyfile(tmp_path / "old.keep", "book.xlsx")
    capsys.readouterr()
    assert h.main(["ok", "集計!B8", "まとめ!B1"]) == 1 and f"restore {n}" in capsys.readouterr().err
    assert h.main(["code"]) == 1 and "仕上げていない" in capsys.readouterr().err
    assert h.main(["restore", str(n)]) == 0 and h.main(["ok", "集計!B8", "まとめ!B1"]) == 0
    assert "できた" in capsys.readouterr().out and openpyxl.load_workbook("book.xlsx")["集計"]["B8"].value == "=SUM(B2:B5)"


@needs_office
def test_going_back_keeps_the_rules_and_known_numbers(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    make()
    h.main(["init", "book.xlsx"])
    assert h.main(["ok", "集計!B8"]) == 0
    spec("- （本人に直されたこと・守る約束を1行ずつ）", "- 小計は整数")
    edit(まとめ_A5="メモ")
    assert h.main(["done", "メモ"]) == 0
    assert h.main(["restore", "1"]) == 0 and h.main(["done", "始めに戻した"]) == 0
    text = Path("spec.md").read_text(encoding="utf-8")
    assert "- 小計は整数" in text and "集計!B8 = 550" in text and openpyxl.load_workbook("book.xlsx")["まとめ"]["A5"].value is None


@needs_office
def test_permission_to_remove_is_kept_while_waiting(proj, capsys):
    assert h.main(["done", "出発点"]) == 0
    edit(集計_B8="=SUM(B2:B5)", まとめ_B1=1)
    assert h.main(["done", "直した", "--removed-ok", "まとめはもう要らない"]) == 1
    asked = h.Project(Path.cwd()).state["waiting"]["cells"].split()
    assert h.main(["ok", *asked]) == 0, capsys.readouterr()


# ---- 普通の使い方の場面。通る＝そのまま合格、聞く＝本人に聞く、直す＝✕ で止まる
ITEMS = [("a", 1, 10), ("b", 2, 20), ("c", 3, 30)]


def bill(items, last=None, order=None):
    """合計が下にある明細。last は合計が見る最後の行、order は各行の式が見る行。"""
    n = len(items)
    rows = {f"明細!{c}{r}": v for r, x in enumerate(items, 2) for c, v in zip("ABC", x)}
    rows |= {f"明細!D{r}": f"=B{(order or {}).get(r, r)}*C{(order or {}).get(r, r)}" for r in range(2, n + 2)}
    return {**{f"明細!{c}1": v for c, v in zip("ABCD", ("品", "数", "価", "額"))}, **rows, f"明細!A{n + 2}": "合計", f"明細!D{n + 2}": f"=SUM(D2:D{last or n + 1})"}


def months(n, seen=None, carry=False):
    out = {}
    for k in range(4, 4 + n):
        out |= {f"{k}月!A1": "品", f"{k}月!B1": "額", f"{k}月!A2": "a", f"{k}月!B2": 10 * k, f"{k}月!A3": "合計", f"{k}月!B3": "=SUM(B2:B2)"}
    seen = seen or n
    return {**out, **{f"年間!A{r}": f"{3 + r}月" for r in range(1, seen + 1)}, **{f"年間!B{r}": f"='{3 + r}月'!B3" for r in range(1, seen + 1)}, f"年間!A{seen + 1}": "合計", f"年間!B{seen + 1}": f"=SUM(B1:B{seen})"}


def book_of(n, end=None):
    end = end or n
    return {**{f"記録!A{r}": "りんご" if r % 2 else "みかん" for r in range(2, n + 1)}, **{f"記録!B{r}": r * 10 for r in range(2, n + 1)},
            "計!A1": "合計", "計!B1": f"=SUM(記録!B2:B{end})", "計!A2": "りんご", "計!B2": f"=SUMIFS(記録!B2:B{end},記録!A2:A{end},A2)", "計!A3": "みかん", "計!B3": f"=SUMIFS(記録!B2:B{end},記録!A2:A{end},A3)"}


FRUIT = {"明細!A1": "品", "明細!B1": "額", "明細!C1": "備考", "明細!A2": "なし", "明細!B2": 300, "明細!C2": "要冷蔵", "明細!A3": "もも", "明細!B3": 100, "明細!C3": "贈答用", "明細!A4": "かき", "明細!B4": 200, "明細!C4": "訳あり", "明細!A5": "計", "明細!B5": "=SUM(B2:B4)"}


def up_down(n):
    """収入が上、支出が下、いちばん下に差引。"""
    a, b = n + 2, n + 8
    return {"会計!A1": "収入", "会計!B1": "額", **{f"会計!A{r}": f"収{r}" for r in range(2, a)}, **{f"会計!B{r}": 1000 + r for r in range(2, a)}, f"会計!A{a}": "収入の計", f"会計!B{a}": f"=SUM(B2:B{a - 1})",
            f"会計!A{a + 2}": "支出", f"会計!B{a + 2}": "額", **{f"会計!A{a + 2 + k}": f"支{k}" for k in (1, 2, 3)}, **{f"会計!B{a + 2 + k}": 100 + k for k in (1, 2, 3)}, f"会計!A{b}": "支出の計", f"会計!B{b}": f"=SUM(B{a + 3}:B{b - 1})",
            f"会計!A{b + 1}": "差引", f"会計!B{b + 1}": f"=B{a}-B{b}"}


SCENES = {
    "途中に正しく足す": (bill(ITEMS), "明細!D5", bill([ITEMS[0], ("新", 5, 50), *ITEMS[1:]]), "通る"),
    "最初に正しく足す": (bill(ITEMS), "明細!D5", bill([("新", 5, 50), *ITEMS]), "通る"),
    "最後に正しく足す": (bill(ITEMS), "明細!D5", bill([*ITEMS, ("新", 5, 50)]), "通る"),
    "最後に40行足す": (bill(ITEMS), "明細!D5", bill([*ITEMS, *((f"新{k}", 1, k % 5 + 1) for k in range(40))]), "通る"),
    "最後に足して範囲を忘れる": (bill(ITEMS), "明細!D5", bill([*ITEMS, ("新", 5, 50)], last=4), "聞く"),
    "途中に足して行の式がずれる": (bill(ITEMS), "明細!D5", bill([ITEMS[0], ("新", 5, 50), *ITEMS[1:]], order={3: 4, 4: 5}), "聞く"),
    "行を消す": (bill(ITEMS), "明細!D5", bill(ITEMS[:1] + ITEMS[2:]), "聞く"),
    "式の文字のまま並べ替える": (bill(ITEMS), "明細!D5", bill(ITEMS[::-1], order={2: 4, 3: 3, 4: 2}), "聞く"),
    "正しく並べ替える": (bill(ITEMS), "明細!D5", bill(ITEMS[::-1]), "通る"),
    "毎日1行足す": (book_of(8), "計!B1", book_of(9), "通る"),
    "毎日1行足して忘れる": (book_of(8), "計!B1", book_of(9, 8), "聞く"),
    "新しい種類が一覧に無い": (book_of(8), "計!B1", {**book_of(9), "記録!A9": "なし"}, "聞く"),
    "条件の範囲だけ伸ばし忘れる": (book_of(8), "計!B1", {**book_of(9), "計!B2": "=IFERROR(SUMIFS(記録!B2:B9,記録!A2:A8,A2),0)"}, "直す"),
    "数を文字で入れる": (book_of(8), "計!B1", {**book_of(9), "記録!B9": "1,200"}, "直す"),
    "月のシートを足す": (months(2), "年間!B3", months(3), "通る"),
    "月のシートを足して年間に入れ忘れる": (months(2), "年間!B3", months(3, 2), "聞く"),
    "式の中の率を変える": ({"計!A1": 1000, "計!B1": "=A1*1.1"}, "計!B1", {"計!A1": 1000, "計!B1": "=A1*1.08"}, "聞く"),
    "分類の名前を記録だけ変える": (book_of(8), "計!B2", {**book_of(8), **{f"記録!A{r}": "林檎" for r in (3, 5, 7)}}, "聞く"),
    "新しい行の式だけ間違える": (bill(ITEMS), "明細!D5", {**bill([*ITEMS, ("新", 5, 50)]), "明細!D5": "=B5+C5"}, "聞く"),
    "新しい行に額を直接入れる": (bill(ITEMS), "明細!D5", {**bill([*ITEMS, ("新", 5, 50)]), "明細!D5": 100}, "聞く"),
    "題名の行を上に足す": ({f"{k[:-1]}{int(k[-1])}": v for k, v in bill(ITEMS).items()}, "明細!D5",
                  {"明細!A1": "請求の明細", **{f"明細!{c}2": v for c, v in zip("ABCD", ("品", "数", "価", "額"))}, **{f"明細!{c}{r}": v for r, x in enumerate(ITEMS, 3) for c, v in zip("ABC", x)},
                   **{f"明細!D{r}": f"=B{r}*C{r}" for r in (3, 4, 5)}, "明細!A6": "合計", "明細!D6": "=SUM(D3:D5)"}, "通る"),
    "設定に列を挿す": ({"表!A1": "倍率", "表!B1": "送料", "表!A2": 0.1, "表!B2": 500, "計!A1": 1000, "計!B1": "=A1*(1+表!A2)+表!B2"}, "計!B1",
                {"表!A1": "倍率", "表!B1": "値引", "表!C1": "送料", "表!A2": 0.1, "表!B2": 300, "表!C2": 500, "計!A1": 1000, "計!B1": "=A1*(1+表!A2)+表!B2"}, "聞く"),
    "状態の言葉を更新する": ({**{f"予定!A{r}": "完了" if r % 2 else "未着手" for r in range(2, 9)}, "計!B1": '=COUNTIF(予定!A2:A8,"完了")'}, "計!B1",
                   {**{f"予定!A{r}": "完了" if r % 2 or r == 2 else "未着手" for r in range(2, 9)}, "計!B1": '=COUNTIF(予定!A2:A8,"完了")'}, "通る"),
    "言葉の後ろに空白が付く": ({**{f"予定!A{r}": "完了" if r % 2 else "未着手" for r in range(2, 9)}, "計!B1": '=COUNTIF(予定!A2:A8,"完了")', "計!B2": '=COUNTIF(予定!A2:A8,"未着手")'}, "計!B1",
                    {**{f"予定!A{r}": "完了" if r % 2 else "未着手" for r in range(2, 9)}, "予定!A2": "完了 ", "計!B1": '=COUNTIF(予定!A2:A8,"完了")', "計!B2": '=COUNTIF(予定!A2:A8,"未着手")'}, "聞く"),
    "段の表の並びが崩れる": ({**{f"段!A{r}": v for r, v in enumerate((0, 5, 10, 20), 1)}, **{f"段!B{r}": v for r, v in enumerate((500, 800, 1200, 2000), 1)}, "計!A1": 25, "計!B1": "=VLOOKUP(A1,段!A:B,2)"}, "計!B1",
                   {**{f"段!A{r}": v for r, v in enumerate((0, 5, 10, 20, 15), 1)}, **{f"段!B{r}": v for r, v in enumerate((500, 800, 1200, 2000, 1500), 1)}, "計!A1": 25, "計!B1": "=VLOOKUP(A1,段!A:B,2)"}, "聞く"),
    "桁が変わる": ({"計!A1": 1000, "計!A2": 0.1, "計!B1": "=A1*(1+A2)"}, "計!B1", {"計!A1": 1000, "計!A2": 10, "計!B1": "=A1*(1+A2)"}, "聞く"),
    "合計が2列並ぶ表に足す": ({**{f"表!A{r}": f"品{r}" for r in range(2, 8)}, **{f"表!{c}{r}": r * k for r in range(2, 8) for k, c in ((3, "B"), (5, "C"))}, "表!A8": "計", "表!B8": "=SUM(B2:B7)", "表!C8": "=SUM(C2:C7)"}, "表!B8",
                    {**{f"表!A{r}": f"品{r}" for r in range(2, 9)}, **{f"表!{c}{r}": r * k for r in range(2, 9) for k, c in ((3, "B"), (5, "C"))}, "表!A9": "計", "表!B9": "=SUM(B2:B8)", "表!C9": "=SUM(C2:C8)"}, "通る"),
    "計の手前に月の列を足す": ({"表!A1": "店", "表!B1": "1月", "表!C1": "2月", "表!D1": "計", **{f"表!A{r}": f"店{r}" for r in (2, 3, 4)}, **{f"表!{c}{r}": r * 10 for r in (2, 3, 4) for c in "BC"}, **{f"表!D{r}": f"=SUM(B{r}:C{r})" for r in (2, 3, 4)},
                    "表!A5": "合計", **{f"表!{c}5": f"=SUM({c}2:{c}4)" for c in "BCD"}}, "表!D5",
                   {"表!A1": "店", "表!B1": "1月", "表!C1": "2月", "表!D1": "3月", "表!E1": "計", **{f"表!A{r}": f"店{r}" for r in (2, 3, 4)}, **{f"表!{c}{r}": r * 10 for r in (2, 3, 4) for c in "BCD"}, **{f"表!E{r}": f"=SUM(B{r}:D{r})" for r in (2, 3, 4)},
                    "表!A5": "合計", **{f"表!{c}5": f"=SUM({c}2:{c}4)" for c in "BCDE"}}, "通る"),
    "式の列を丸ごと消す": (bill(ITEMS), "明細!D5", {k: v for k, v in bill(ITEMS).items() if k not in ("明細!D2", "明細!D3", "明細!D4")}, "直す"),
    "未定の欄に数を入れる": ({"表!A1": "品", "表!B1": "額", "表!A2": "a", "表!B2": 10, "表!A3": "b", "表!B3": 20, "表!A4": "c", "表!B4": "未定", "表!A5": "合計", "表!B5": "=SUM(B2:B4)"}, "表!B5",
                   {"表!A1": "品", "表!B1": "額", "表!A2": "a", "表!B2": 10, "表!A3": "b", "表!B3": 20, "表!A4": "c", "表!B4": 30, "表!A5": "合計", "表!B5": "=SUM(B2:B4)"}, "聞く"),
    "横線の欄の片方を埋める": ({**bill(ITEMS), "明細!B3": "-", "明細!D4": "-", "明細!B5": "=SUM(B2:B4)", "明細!D3": 40}, "明細!D5",
                    {**bill(ITEMS), "明細!B3": "-", "明細!D4": 90, "明細!B5": "=SUM(B2:B4)", "明細!D3": 40}, "聞く"),
    "条件を何セルかで渡す集計": ({**{f"表!A{r}": "abcd"[r % 4] for r in range(2, 10)}, **{f"表!B{r}": r for r in range(2, 10)}, "表!E2": "a", "表!E3": "b", "計!A1": "合計", "計!B1": "=SUMPRODUCT(SUMIFS(表!B2:B9,表!A2:A9,表!E2:E3))"}, "計!B1",
                     {**{f"表!A{r}": "abcd"[r % 4] for r in range(2, 11)}, **{f"表!B{r}": r for r in range(2, 11)}, "表!E2": "a", "表!E3": "b", "計!A1": "合計", "計!B1": "=SUMPRODUCT(SUMIFS(表!B2:B10,表!A2:A10,表!E2:E3))"}, "通る"),
    "全角かっこのシート名": ({"表（込み）!A1": "数", "表（込み）!B1": 10, "表（込み）!A2": "計", "表（込み）!B2": "=B1*2"}, "表（込み）!B2", {"表（込み）!A1": "数", "表（込み）!B1": 20, "表（込み）!A2": "計", "表（込み）!B2": "=B1*2"}, "通る"),
    "並べ替えで備考を置いてくる": (FRUIT, "明細!B5", {**FRUIT, "明細!A2": "もも", "明細!B2": 100, "明細!A3": "かき", "明細!B3": 200, "明細!A4": "なし", "明細!B4": 300}, "聞く"),
    "並べ替えで全部動かす": (FRUIT, "明細!B5", {**FRUIT, "明細!A2": "もも", "明細!B2": 100, "明細!C2": "贈答用", "明細!A3": "かき", "明細!B3": 200, "明細!C3": "訳あり", "明細!A4": "なし", "明細!B4": 300, "明細!C4": "要冷蔵"}, "通る"),
    "新しい平均の範囲が足りない": (FRUIT, "明細!B5", {**FRUIT, "明細!E1": "平均", "明細!F1": "=AVERAGE(B2:B3)"}, "聞く"),
    "新しい平均の範囲が正しい": (FRUIT, "明細!B5", {**FRUIT, "明細!E1": "平均", "明細!F1": "=AVERAGE(B2:B4)", "明細!E2": "件数", "明細!F2": "=COUNTA(A2:A4)"}, "通る"),
    "四半期ごとの新しい計": ({**{f"表!A{r}": f"{r}月" for r in range(1, 13)}, **{f"表!B{r}": r for r in range(1, 13)}, "表!B13": "=SUM(B1:B12)"}, "表!B13",
                   {**{f"表!A{r}": f"{r}月" for r in range(1, 13)}, **{f"表!B{r}": r for r in range(1, 13)}, "表!B13": "=SUM(B1:B12)", **{f"表!D{q}": f"第{q}期" for q in range(1, 5)}, **{f"表!E{q}": f"=SUM(B{q * 3 - 2}:B{q * 3})" for q in range(1, 5)}}, "通る"),
    "新しい計算の列が届かない": (FRUIT, "明細!B5", {**FRUIT, "明細!D1": "込み", "明細!D2": "=ROUND(B2*1.1,0)", "明細!D3": "=ROUND(B3*1.1,0)"}, "聞く"),
    "新しい計算の列が届く": (FRUIT, "明細!B5", {**FRUIT, "明細!D1": "込み", **{f"明細!D{r}": f"=ROUND(B{r}*1.1,0)" for r in (2, 3, 4)}}, "通る"),
    "上の表に行を足す": (up_down(3), "会計!B12", up_down(4), "通る"),
    "例外の行の率をつぶす": ({**{f"計!A{r}": r * 100 for r in (2, 3, 4)}, "計!C2": "=A2*0.1", "計!C3": "=A3*0.1", "計!C4": "=A4*0.08", "計!C5": "=SUM(C2:C4)"}, "計!C5",
                 {**{f"計!A{r}": r * 100 for r in (2, 3, 4)}, "計!C2": "=A2*0.1", "計!C3": "=A3*0.1", "計!C4": "=A4*0.1", "計!C5": "=SUM(C2:C4)"}, "聞く"),
    "合計の行まで範囲を伸ばす": ({**{f"記録!B{r}": r * 10 for r in range(2, 9)}, "記録!B9": "=SUM(B2:B8)", "計!B1": "=SUM(記録!B2:B8)"}, "計!B1",
                   {**{f"記録!B{r}": r * 10 for r in range(2, 10)}, "記録!B10": "=SUM(B2:B9)", "計!B1": "=SUM(記録!B2:B10)"}, "聞く"),
    "合計の手前まで正しく伸ばす": ({**{f"記録!B{r}": r * 10 for r in range(2, 9)}, "記録!B9": "=SUM(B2:B8)", "計!B1": "=SUM(記録!B2:B8)"}, "計!B1",
                    {**{f"記録!B{r}": r * 10 for r in range(2, 10)}, "記録!B10": "=SUM(B2:B9)", "計!B1": "=SUM(記録!B2:B9)"}, "通る"),
    "円を付けて入れる": (book_of(8), "計!B1", {**book_of(9), "記録!B9": "1,200円"}, "直す"),
    "数の列に言葉を入れる": (book_of(8), "計!B1", {**book_of(9), "記録!B9": "10か20（未定）"}, "聞く"),
    "入力の値を変える": ({"計!A1": 1000, "計!B1": "=A1*1.1"}, "計!B1", {"計!A1": 1200, "計!B1": "=A1*1.1"}, "通る"),
    "INDEXの範囲だけずれる": ({**{f"表!A{r}": f"n{r}" for r in range(2, 7)}, **{f"表!B{r}": r * 10 for r in range(1, 7)}, "計!A1": "n3", "計!B1": "=INDEX(表!B2:B6,MATCH(A1,表!A2:A6,0))"}, "計!B1",
                       {**{f"表!A{r}": f"n{r}" for r in range(2, 8)}, **{f"表!B{r}": r * 10 for r in range(1, 8)}, "計!A1": "n3", "計!B1": "=INDEX(表!B1:B7,MATCH(A1,表!A2:A7,0))"}, "聞く"),
    "列を挿してVLOOKUPの番号を忘れる": ({"表!A1": "名", "表!B1": "仕入", "表!C1": "売値", **{f"表!A{r}": f"n{r}" for r in range(2, 6)}, **{f"表!B{r}": r for r in range(2, 6)}, **{f"表!C{r}": r * 100 for r in range(2, 6)},
                              "計!A1": "n3", "計!B1": "=VLOOKUP(A1,表!$A$2:$C$5,3,FALSE)"}, "計!B1",
                             {"表!A1": "名", "表!B1": "仕入", "表!C1": "在庫", "表!D1": "売値", **{f"表!A{r}": f"n{r}" for r in range(2, 6)}, **{f"表!B{r}": r for r in range(2, 6)}, **{f"表!C{r}": 7 for r in range(2, 6)},
                              **{f"表!D{r}": r * 100 for r in range(2, 6)}, "計!A1": "n3", "計!B1": "=VLOOKUP(A1,表!$A$2:$C$5,3,FALSE)"}, "聞く"),
}


@needs_office
@pytest.mark.parametrize("name", SCENES)
def test_everyday_scene(tmp_path, monkeypatch, capsys, name):
    before, known, after, want = SCENES[name]
    monkeypatch.chdir(tmp_path)
    write_book(before)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", known]) == 0
    write_book(after)
    capsys.readouterr()
    code = h.main(["done", name])
    out = capsys.readouterr().out
    got = "通る" if code == 0 else "聞く" if "本人に聞く（直した内容は" in out else "直す"
    assert got == want, out
    if got == "聞く":      # 画面に出た ok を、そのまま動かせば仕上がる
        assert h.main(["ok", *re.search(r"よいと言ったら ok (.+?)。それだけで", out)[1].split()]) == 0, capsys.readouterr().out
    if got != "直す":      # 覚えているのは、今も同じ名前の行の数字
        old, new = h.Book(next(Path(".").glob("history_0001_*.xlsx"))), h.Book(Path("book.xlsx"))
        was = h.parse_ref(known, None)[:3]
        now = [h.read_test(t)[0][:3] for i in h.read_spec(tmp_path)[1] for t in i.tests]
        assert len(now) == 1 and h.row_name(new, now[0]) == h.row_name(old, was) and (now[0][2] == was[2] or h.head_name(new, now[0]) == h.head_name(old, was)), now


@needs_office
def test_renaming_twice_after_a_stop(tmp_path, monkeypatch, capsys):
    def cells(s, ref):
        return {f"{s}!A1": "数", f"{s}!B1": 10, f"{s}!A2": "合計", f"{s}!B2": "=B1*2", "まとめ!B1": f"={ref}!B2"}
    monkeypatch.chdir(tmp_path)
    write_book(cells("明細", "明細"))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!B2"]) == 0
    write_book(cells("内訳", "明細"))
    assert h.main(["done", "名前を変えた"]) == 1
    write_book(cells("一覧", "一覧"))
    assert h.main(["done", "一覧にした"]) == 0, capsys.readouterr().out
    assert "- 確認: 一覧!B2 = 20" in Path("spec.md").read_text(encoding="utf-8")


@needs_office
def test_going_back_keeps_watching_the_known_number(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({"計!A1": 10, "計!B1": "=A1*2"})
    h.main(["brief", "x"])
    write_book({"計!A1": 20, "計!B1": "=A1*2"})
    assert h.main(["done", "20にした"]) == 0 and h.main(["ok", "計!B1"]) == 0
    assert h.main(["restore", "1"]) == 0 and h.main(["done", "戻した"]) == 0
    capsys.readouterr()
    write_book({"計!A1": 10, "計!B1": "=A1*3"})
    assert h.main(["done", "式が壊れた"]) == 1 and "計!B1" in capsys.readouterr().out


@needs_office
def test_work_on_an_old_book_is_asked(proj, tmp_path, monkeypatch, capsys):
    assert h.main(["done", "出発点"]) == 0
    old = Path("book.xlsx").read_bytes()
    edit(まとめ_A5="直した見出し")
    assert h.main(["done", "見出し"]) == 0
    Path("book.xlsx").write_bytes(old)
    next_talk(tmp_path, monkeypatch, 1, "book.xlsx", "history_pack.txt")
    h.main(["brief", "続き"])
    edit(まとめ_A6="別の見出し")
    capsys.readouterr()
    assert h.main(["done", "別の見出し"]) == 1 and "そのあとの直し 1 セルが消えている: まとめ!A5" in capsys.readouterr().out and h.main(["ok", "まとめ!A5"]) == 0


def test_lost_spec_comes_back(proj, capsys):
    h.main(["save", "控え", "--wip"])
    Path("spec.md").unlink()
    assert h.main(["impact"]) == 0 and Path("spec.md").exists()


@needs_office
def test_answer_about_a_sheet_with_a_space(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**{f"内訳 表!B{r}": r for r in range(2, 7)}, "内訳 表!D1": "=SUM(B2:B6)"})
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "'内訳 表'!D1"]) == 0
    write_book({**{f"内訳 表!B{r}": r for r in range(2, 8)}, "内訳 表!D1": "=SUM(B2:B6)"})
    assert h.main(["done", "参考の行を足した"]) == 1
    capsys.readouterr()
    assert h.main(["ok", "'内訳 表'!D1"]) == 0 and "できた" in capsys.readouterr().out


@needs_office
def test_broken_book_is_not_recommended_to_keep(proj, capsys):
    assert h.main(["done", "出発点"]) == 0
    edit(集計_B8=5)
    capsys.readouterr()
    assert h.main(["done", "壊した"]) == 1
    out = capsys.readouterr().out
    assert "まだ、残る場所へ保存しない" in out and "残すファイル（" not in out


@needs_office
def test_dates_can_be_added_every_day_without_questions(tmp_path, monkeypatch, capsys):
    import datetime
    monkeypatch.chdir(tmp_path)

    def cells(n):
        return {**{f"記録!A{r}": datetime.date(2026, 1, r) for r in range(2, n + 1)}, **{f"記録!B{r}": r * 10 for r in range(2, n + 1)},
                "計!B1": '=SUMIFS(記録!B:B,記録!A:A,">="&DATE(2026,1,1),記録!A:A,"<"&DATE(2026,2,1))'}
    write_book(cells(5))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "計!B1"]) == 0
    for n in (6, 7, 8):
        write_book(cells(n))
        capsys.readouterr()
        assert h.main(["done", f"{n}日"]) == 0, capsys.readouterr().out
        assert "■ 覚えている数字" in capsys.readouterr().out


@needs_office
def test_total_is_not_mistaken_for_a_new_subtotal(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**{f"表!A{r}": f"品{r}" for r in range(2, 6)}, **{f"表!B{r}": r for r in range(2, 6)}, "表!A6": "総計", "表!B6": "=SUM(B2:B5)"})
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!B6"]) == 0
    write_book({"表!A2": "品2", "表!B2": 2, "表!A3": "品3", "表!B3": 3, "表!A4": "小計", "表!B4": "=SUM(B2:B3)", "表!A5": "品4", "表!B5": 4, "表!A6": "品5", "表!B6": 5, "表!A7": "小計", "表!B7": "=SUM(B5:B6)",
                "表!A8": "総計", "表!B8": "=B4+B7"})
    if h.main(["done", "小計を足した"]):
        assert "ok 表!B8" in capsys.readouterr().out
        assert h.main(["ok", "表!B8"]) == 0
    assert "- 確認: 表!B8 = 14" in Path("spec.md").read_text(encoding="utf-8") and "表!B4 =" not in Path("spec.md").read_text(encoding="utf-8")


def test_renamed_book_is_told_how_to_go_on(proj, capsys):
    Path("book.xlsx").rename("book_2月.xlsx")
    assert h.main(["brief", "続き"]) == 1
    assert "book_2月.xlsx が、名前を変えた同じブックなら、book.xlsx という名前に写してから" in capsys.readouterr().err


@needs_office
def test_known_numbers_are_always_shown(proj, capsys):
    edit(まとめ_A5="メモ")
    capsys.readouterr()
    assert h.main(["done", "メモ"]) == 0
    out = capsys.readouterr().out
    assert "集計!B8（小計）: 550（変わらない）" in out or "550（変わらない）" in out


@needs_office
def test_neighbouring_known_numbers_do_not_get_mixed_up(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(items, rate):
        n = len(items) + 2
        return {**bill(items), f"明細!A{n}": "小計", f"明細!A{n + 1}": "上乗せ", f"明細!D{n + 1}": f"=D{n}*{rate}", f"明細!A{n + 2}": "合計", f"明細!D{n + 2}": f"=D{n}+D{n + 1}"}
    write_book(cells(ITEMS, 0.1))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D5", "明細!D6", "明細!D7"]) == 0
    write_book(cells([*ITEMS, ("新", 5, 50)], 0.2))
    capsys.readouterr()
    assert h.main(["done", "1行足して率も変えた"]) == 1
    asked = re.search(r"よいと言ったら ok (.+?)。それだけで", capsys.readouterr().out)[1].split()
    assert h.main(["ok", *asked]) == 0, capsys.readouterr().out
    tests = sorted(t.split(" ±")[0] for i in h.read_spec(tmp_path)[1] for t in i.tests)
    assert tests == ["明細!D6 = 390", "明細!D7 = 78", "明細!D8 = 468"]
    write_book(cells([ITEMS[0], ITEMS[2], ("新", 5, 50)], 0.2))      # 続けて、途中の行を消す
    capsys.readouterr()
    assert h.main(["done", "b をやめた"]) == 1
    asked = re.search(r"よいと言ったら ok (.+?)。それだけで", capsys.readouterr().out)[1].split()
    assert h.main(["ok", *asked]) == 0, capsys.readouterr().out
    assert sorted(t.split(" ±")[0] for i in h.read_spec(tmp_path)[1] for t in i.tests) == ["明細!D5 = 350", "明細!D6 = 70", "明細!D7 = 420"]


@needs_office
def test_typed_number_in_a_formula_column_and_names_of_changed_cells(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    write_book({**bill([*ITEMS, ("新", 5, 50)]), "明細!D5": 38})
    capsys.readouterr()
    h.main(["done", "1行足した"])
    assert "式の並ぶ列に、数が直接入っている: 明細!D5（新・額） 38" in capsys.readouterr().out
    write_book({**bill([("a", 1, 10), ("b", 2, 25), ("c", 3, 30), ("新", 5, 50)])})
    h.main(["done", "b の価を直した"])
    assert "明細!C3（b・価）: 20 → 25" in capsys.readouterr().out


def with_extras(items, rate=0.1):
    n = len(items) + 2
    return {**bill(items), f"明細!A{n}": "小計", f"明細!A{n + 1}": "上乗せ", f"明細!D{n + 1}": f"=D{n}*{rate}", f"明細!A{n + 2}": "合計", f"明細!D{n + 2}": f"=D{n}+D{n + 1}"}


def asked_cells(out):
    return re.search(r"よいと言ったら ok (.+?)。それだけで", out)[1].split()


def remembered():
    return sorted(t.split(" ±")[0] for i in h.read_spec(Path.cwd())[1] for t in i.tests)


@needs_office
def test_ok_after_an_unrecorded_save_still_follows_the_total(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    openpyxl.load_workbook("book.xlsx").save("book.xlsx")      # 中身は同じで、保存だけした
    assert h.main(["ok", "明細!D5"]) == 0
    write_book(bill([*ITEMS, ("新", 5, 50)]))
    capsys.readouterr()
    code, out = h.main(["done", "1行足した"]), capsys.readouterr().out
    assert code == 0 and remembered() == ["明細!D6 = 390"] and "明細!D6（合計・額）: 140 → 390" in out, out


@needs_office
def test_ok_for_some_and_fix_the_rest(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(with_extras(ITEMS))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D5", "明細!D6", "明細!D7"]) == 0
    more = with_extras([*ITEMS, ("新", 5, 50)], 0.2)
    write_book({**more, "明細!D8": "=D6+D7+1"})
    assert h.main(["done", "1行足して率も変えた"]) == 1
    assert h.main(["ok", "明細!D6", "明細!D7"]) == 1      # 合計は違うと言われた
    write_book(more)
    capsys.readouterr()
    code = h.main(["done", "合計の式を直した"])
    if code:
        cells = asked_cells(capsys.readouterr().out)
        assert cells == ["明細!D8"] and h.main(["ok", *cells]) == 0
    assert remembered() == ["明細!D6 = 390", "明細!D7 = 78", "明細!D8 = 468"]


@needs_office
def test_stop_after_a_question_drops_the_old_question(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(with_extras(ITEMS))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D7"]) == 0
    write_book(with_extras(ITEMS, 0.3))
    assert h.main(["done", "率を変えた"]) == 1
    moved = with_extras(ITEMS, 0.3)
    moved["まとめ!A1"], moved["まとめ!B1"] = "総額", "=明細!D5+明細!D6"
    del moved["明細!A7"], moved["明細!D7"]
    write_book(moved)
    capsys.readouterr()
    assert h.main(["done", "合計を別のシートへ移した"]) == 1
    out = capsys.readouterr().out
    assert "--from 明細!D7" in out and "まだ、残る場所へ保存しない" in out
    h.main(["log"])
    out = capsys.readouterr().out
    assert "■ 直しは終わっていて" not in out and "注意" not in out
    assert h.main(["ok", "まとめ!B1", "--from", "明細!D7"]) == 0, capsys.readouterr().err
    assert h.main(["done", "合計を別のシートへ移した"]) == 0, capsys.readouterr().out
    assert remembered() == ["まとめ!B1 = 182"]


@needs_office
@pytest.mark.parametrize("new", ["=SUM(D2:D4)+DAY(TODAY())*0+1", 999])
def test_a_shown_ok_always_works(tmp_path, monkeypatch, capsys, new):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D5"]) == 0
    write_book({**bill(ITEMS), "明細!D5": new})
    capsys.readouterr()
    extra = ["--removed-ok", "手で入れる"] if new == 999 else []
    if h.main(["done", "変えた", *extra]):
        assert h.main(["ok", *asked_cells(capsys.readouterr().out)]) == 0, capsys.readouterr()
        assert remembered() == []


@needs_office
def test_words_with_numbers_may_be_changed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cells = {"表!A1": "数", "表!B1": 1000, "表!A2": "期限", "表!B2": "60日", "表!A3": "計", "表!B3": "=B1*2"}
    write_book(cells)
    assert h.main(["brief", "x"]) == 0
    write_book({**cells, "表!B2": "30日"})
    assert h.main(["done", "期限を変えた"]) == 0, capsys.readouterr().out


@needs_office
def test_restore_is_finished_at_once_and_keeps_known_numbers(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(with_extras(ITEMS))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D5"]) == 0 and h.main(["ok", "明細!D7"]) == 0
    assert h.main(["restore", "2"]) == 0
    write_book(with_extras([*ITEMS, ("新", 1, 1)]))
    assert h.main(["done", "続けて1行足した"]) == 0, capsys.readouterr().out
    assert remembered() == ["明細!D6 = 141", "明細!D8 = 155.1"]


@needs_office
def test_going_back_finds_the_known_number_by_its_name(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(with_extras(ITEMS))
    assert h.main(["brief", "x"]) == 0
    write_book(with_extras([*ITEMS, ("新", 5, 50)]))
    assert h.main(["done", "1行足した"]) == 0 and h.main(["ok", "明細!D6"]) == 0      # 小計
    assert h.main(["restore", "1"]) == 0
    assert remembered() == ["明細!D5 = 140"]


@needs_office
def test_removed_known_number_is_not_replaced_by_its_neighbour(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(with_extras(ITEMS))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D5"]) == 0
    after = {**bill(ITEMS), "明細!A5": "上乗せ", "明細!D5": "=SUM(D2:D4)*0.1", "明細!A6": "合計", "明細!D6": "=SUM(D2:D4)+D5"}
    write_book(after)
    capsys.readouterr()
    assert h.main(["done", "小計をやめた"]) == 1
    assert "明細!D5（小計・額） が無くなった" in capsys.readouterr().out
    assert h.main(["done", "小計をやめた", "--removed-ok", "小計は要らない"]) == 0, capsys.readouterr().out
    assert remembered() == []


@needs_office
def test_column_put_before_a_formula_column_is_not_a_loss(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    write_book({**{k: v for k, v in bill(ITEMS).items() if k[3] != "D"}, "明細!D1": "引き", "明細!E1": "額", **{f"明細!D{r}": 5 for r in (2, 3, 4)}, **{f"明細!E{r}": f"=B{r}*C{r}-D{r}" for r in (2, 3, 4)}, "明細!E5": "=SUM(E2:E4)"})
    assert h.main(["done", "引きの列を足した"]) == 0, capsys.readouterr().out


@needs_office
def test_old_passed_versions_stay_in_the_pack(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    for k in range(7):
        write_book({**bill(ITEMS), "明細!C2": 20 + k})
        assert h.main(["done", f"直し{k}"]) == 0 and (k != 6 or h.main(["ok", "明細!D5"]) == 0)
    for x in Path(".").glob("history_*"):
        if x.name != "history_pack.txt":
            x.unlink()
    capsys.readouterr()
    h.main(["log"])
    rows = capsys.readouterr().out.splitlines()
    assert [("戻せない" in r) for r in rows if re.match(r" +\d", r)] == [False] * 6 + [True] * 2 + [False]
    assert h.main(["restore", "4"]) == 0, capsys.readouterr().err


@needs_office
def test_date_typed_as_text_is_stopped(tmp_path, monkeypatch, capsys):
    import datetime
    monkeypatch.chdir(tmp_path)
    cells = {"表!A1": "日", "表!B1": "数", **{f"表!A{r}": datetime.date(2026, 1, r) for r in range(2, 7)}, **{f"表!B{r}": r for r in range(2, 7)}, "計!B1": "=SUM(表!B2:B6)"}
    write_book(cells)
    assert h.main(["brief", "x"]) == 0
    write_book({**cells, "表!A4": "2026/2/5"})
    assert h.main(["done", "日付を直した"]) == 1 and "文字として入っている: 表!A4" in capsys.readouterr().out


@needs_office
def test_permission_for_one_thing_does_not_forget_a_known_number(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**with_extras(ITEMS), "控え!A1": 1})
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D7"]) == 0
    write_book({k: v for k, v in with_extras(ITEMS).items() if k not in ("明細!A7", "明細!D7")})
    capsys.readouterr()
    assert h.main(["done", "控えを消した", "--removed-ok", "控えのシートはもう要らない"]) == 1
    out = capsys.readouterr().out
    words = re.search(r'--removed-ok "([^"]*明細!D7[^"]*)"', out)[1]      # 画面の言葉を、そのまま使えば通る
    assert h.main(["done", "控えと合計を消した", "--removed-ok", f"控えのシートはもう要らない。{words}"]) == 0, capsys.readouterr().out
    out = capsys.readouterr().out
    assert out.index("忘れる") < out.index("残すファイル") and remembered() == []


@needs_office
def test_old_book_is_asked_even_when_only_the_look_was_lost(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    old = Path("book.xlsx").read_bytes()
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"].column_dimensions["A"].width = 40
    wb.save("book.xlsx")
    assert h.main(["done", "列を広げた"]) == 0
    Path("book.xlsx").write_bytes(old)
    h.main(["log"])
    edit_to = openpyxl.load_workbook("book.xlsx")
    edit_to["明細"]["C2"] = 11
    edit_to.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "価を直した"]) == 1
    out = capsys.readouterr().out
    assert "見た目" in out and h.main(["ok", *asked_cells(out)]) == 0


def two_levels(groups, total="累計", forget=0):
    """見出しが2段の表。groups は 上の段の名前と、もとの数。最後に累計の組。"""
    import openpyxl.utils as u
    out = {"表!A1": "部", "表!A18": "合計"}
    names = [*groups, total]
    for g, name in enumerate(names):
        cols = [u.get_column_letter(2 + g * 2 + k) for k in (0, 1)]
        out[f"表!{cols[0]}1"] = name
        for k, c in enumerate(cols):
            out[f"表!{c}2"] = ("予算", "実績")[k]
            for r in range(3, 18):
                out[f"表!A{r}"] = f"部{r}"
                out[f"表!{c}{r}"] = groups[name] + r + k * 7 if name in groups else "=" + "+".join(f"{u.get_column_letter(2 + x * 2 + k)}{r}" for x in range(len(groups) - forget))
            out[f"表!{c}18"] = f"=SUM({c}3:{c}17)"
    return out


@needs_office
@pytest.mark.parametrize("forget", [0, 1])
def test_total_under_two_header_rows_is_followed(tmp_path, monkeypatch, capsys, forget):
    monkeypatch.chdir(tmp_path)
    write_book(two_levels({"1月": 100, "2月": 200}))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!F18", "表!G18"]) == 0
    write_book(two_levels({"1月": 100, "2月": 200, "3月": 80}, forget=forget))
    capsys.readouterr()
    code, out = h.main(["done", "3月を足した"]), capsys.readouterr().out
    if code:
        assert "失われた" not in out and "合計・累計・予算" in out, out
        assert asked_cells(out) in (["表!H18", "表!I18"], ["表!I18", "表!H18"]) and h.main(["ok", *asked_cells(out)]) == 0
    else:
        assert not forget or "累計・予算）: 4,800（変わらない）" in out, out
    assert [t.split(" = ")[0] for t in remembered()] == ["表!H18", "表!I18"]


@needs_office
def test_same_subtotal_names_are_followed_in_order(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def blocks(names):
        out, r = {"表!A1": "部", "表!B1": "品", "表!C1": "額"}, 2
        for name in names:
            for k in range(3):
                out.update({f"表!A{r + k}": name, f"表!B{r + k}": f"{name}{k}", f"表!C{r + k}": len(name) * 10 + k})
            out.update({f"表!B{r + 3}": "小計", f"表!C{r + 3}": f"=SUM(C{r}:C{r + 2})"})
            r += 5
        return out
    write_book(blocks(["東の", "西の店", "南の大店"]))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!C10", "表!C15"]) == 0
    write_book(blocks(["東の", "北", "西の店", "南の大店"]))
    assert h.main(["done", "北を足した"]) == 0, capsys.readouterr().out
    assert remembered() == ["表!C15 = 93", "表!C20 = 123"]
    assert h.main(["ok", "表!C20", "--from", "表!C16"]) == 0 and remembered() == ["表!C15 = 93", "表!C20 = 123"]      # もう移してある


@needs_office
def test_sheet_renamed_and_row_added_at_once(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(with_extras(ITEMS))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D5", "明細!D7"]) == 0
    write_book({k.replace("明細", "内訳"): v for k, v in with_extras([*ITEMS, ("新", 1, 1)]).items()})
    capsys.readouterr()
    if h.main(["done", "名前を変えて1行足した"]):
        assert h.main(["ok", *asked_cells(capsys.readouterr().out)]) == 0
    assert remembered() == ["内訳!D6 = 141", "内訳!D8 = 155.1"]


@needs_office
def test_column_beside_another_table_does_not_ask_about_shifted_words(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def tables(more):
        k = 1 if more else 0
        left = ["品", "数", "価", *(["引"] if more else []), "額"]
        cells = {f"表!{'ABCDE'[i]}1": v for i, v in enumerate(left)}
        cells.update({f"表!{'FGH'[i + k]}1": v for i, v in enumerate(("材", "額"))})
        for r in range(2, 12):
            cells.update({f"表!A{r}": f"p{r}", f"表!B{r}": r, f"表!C{r}": 10, f"表!{'FGH'[k]}{r}": f"材{r}", f"表!{'FGH'[1 + k]}{r}": r * 5})
            if more:
                cells[f"表!D{r}"] = 1
            cells[f"表!{'DE'[k]}{r}"] = f"=B{r}*C{r}" + (f"-D{r}" if more else "")
        cells.update({"表!A12": "合計", f"表!{'DE'[k]}12": f"=SUM({'DE'[k]}2:{'DE'[k]}11)", f"表!{'GH'[k]}12": f"=SUM({'GH'[k]}2:{'GH'[k]}11)"})
        return cells
    write_book(tables(False))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!D12", "表!G12"]) == 0
    write_book(tables(True))
    capsys.readouterr()
    assert h.main(["done", "値引きの列を足した"]) == 1
    out = capsys.readouterr().out
    assert "✕ " not in out and asked_cells(out) == ["表!E12"] and h.main(["ok", "表!E12"]) == 0, out
    assert remembered() == ["表!E12 = 640", "表!H12 = 325"]


@needs_office
def test_only_one_of_two_tables_side_by_side_grows(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def tables(n, m):
        cells = {"表!A1": "品", "表!B1": "数", "表!C1": "価", "表!D1": "額", "表!F1": "材", "表!G1": "数", "表!H1": "額"}
        for r in range(2, n + 2):
            cells.update({f"表!A{r}": f"p{r}", f"表!B{r}": r, f"表!C{r}": 10, f"表!D{r}": f"=B{r}*C{r}"})
        for r in range(2, m + 2):
            cells.update({f"表!F{r}": f"材{r}", f"表!G{r}": r, f"表!H{r}": f"=G{r}*5"})
        return {**cells, f"表!A{n + 2}": "合計", f"表!D{n + 2}": f"=SUM(D2:D{n + 1})", f"表!F{m + 2}": "合計", f"表!H{m + 2}": f"=SUM(H2:H{m + 1})"}
    write_book(tables(8, 8))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!D10", "表!H10"]) == 0
    for n, m, want in ((9, 8, ["表!D11 = 540", "表!H10 = 220"]), (9, 7, ["表!D11 = 540", "表!H9 = 175"])):
        write_book(tables(n, m))
        capsys.readouterr()
        if h.main(["done", f"{n}と{m}"]):
            out = capsys.readouterr().out
            assert "✕ " not in out.replace("✕ を直したら", ""), out
            assert h.main(["ok", *asked_cells(out)]) == 0
        assert remembered() == want


def test_many_rows_are_lined_up_quickly():
    def lines(rows):
        return [h.collections.Counter()] + [h.collections.Counter({f"文{a}": 1, f"数{b}": 1}) for a, b in rows]
    rows = [(f"{k % 30}日", k % 97) for k in range(20000)]
    for new in (rows[:9000] + [("新", 1)] + rows[9000:], [(a, b + 1) for a, b in rows[:500]] + [("新", 1)] + [(a, b + 1) for a, b in rows[500:]]):
        out, weak = h.line_up(lines(rows), lines(new))
        assert len(out) == 20000 and out[20000] == 20001 and out[100] == 100


@needs_office
def test_broken_things_from_the_start_do_not_stop_other_work(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cells = {**bill(ITEMS), "明細!H1": "=#REF!+1", "明細!H2": "=無い名前*2", "明細!H3": "=H4", "明細!H4": "=H3"}
    write_book(cells)
    assert h.main(["brief", "x"]) == 0
    write_book({**cells, "明細!C2": 11})
    capsys.readouterr()
    assert h.main(["done", "価を直した"]) == 0, capsys.readouterr().out
    assert "前の版から" in capsys.readouterr().out
    write_book({**cells, "明細!C2": 11, "明細!H5": "=#REF!*3"})      # 新しく壊れたものは止める
    assert h.main(["done", "足した"]) == 1 and "明細!H5" in capsys.readouterr().out


@needs_office
def test_reordered_summary_keeps_the_same_row(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(order):
        return {"記録!A1": "店", "記録!B1": "数", **{f"記録!A{r}": "東西南"[r % 3] for r in range(2, 11)}, **{f"記録!B{r}": r * r for r in range(2, 11)}, "集計!A1": "店", "集計!B1": "計",
                **{f"集計!A{r}": x for r, x in enumerate(order, 2)}, **{f"集計!B{r}": f"=SUMIFS(記録!B:B,記録!A:A,A{r})" for r in (2, 3, 4)}}
    write_book(cells("東西南"))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "集計!B2"]) == 0
    was = remembered()[0].split(" = ")[1]
    write_book(cells("南西東"))
    assert h.main(["done", "順を変えた"]) == 0, capsys.readouterr().out
    assert remembered() == [f"集計!B4 = {was}"]


@needs_office
@pytest.mark.parametrize("gap", [False, True])
def test_row_named_by_a_formula_or_across_a_gap_is_followed(tmp_path, monkeypatch, capsys, gap):
    monkeypatch.chdir(tmp_path)
    col = "D" if gap else "B"

    def cells(items):
        out = {"入力!A1": "品", "入力!B1": "数", "集計!A1": "品", f"集計!{col}1": "額"}
        for r, (a, b) in enumerate(items, 2):
            out.update({f"入力!A{r}": a, f"入力!B{r}": b, f"集計!A{r}": a if gap else f"=入力!A{r}", f"集計!{col}{r}": f"=入力!B{r}*10"})
        n = len(items) + 2
        return {**out, f"集計!A{n}": "合計", f"集計!{col}{n}": f"=SUM({col}2:{col}{n - 1})"}
    items = [(f"品{k}", k) for k in range(1, 7)]
    write_book(cells(items))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", f"集計!{col}4"]) == 0
    write_book(cells([*items[:1], ("新", 9), *items[1:]]))
    capsys.readouterr()
    if h.main(["done", "途中に1行足した"]):
        assert h.main(["ok", *asked_cells(capsys.readouterr().out)]) == 0
    assert remembered() == [f"集計!{col}5 = 30"]


@needs_office
def test_sheet_name_in_the_words_is_not_permission(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(with_extras(ITEMS))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D7"]) == 0
    write_book({k: v for k, v in with_extras(ITEMS).items() if k not in ("明細!A7", "明細!D7")})
    assert h.main(["done", "図を消した", "--removed-ok", "明細の図の額は無くてよい"]) == 1
    assert h.main(["done", "図を消した", "--removed-ok", "明細!D70 は無くてよい"]) == 1
    assert h.main(["done", "合計を消した", "--removed-ok", "合計はもう要らない"]) == 0


@needs_office
def test_a_number_under_a_new_name_is_shown_with_both_names(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cells = {"工事!A1": "項目", "工事!B1": "額", "工事!A2": "材料", "工事!B2": 50000, "工事!A3": "人工", "工事!B3": 80000, "工事!A4": "計", "工事!B4": "=SUM(B2:B3)", "工事!A5": "上乗せ", "工事!B5": "=ROUND(B4*0.1,0)", "工事!A6": "請求", "工事!B6": "=B4+B5"}
    write_book(cells)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "工事!B6"]) == 0
    write_book({**cells, "工事!A6": "前受け", "工事!B6": "=ROUND((B4+B5)*0.3,0)", "工事!A7": "残り", "工事!B7": "=B4+B5-B6", "工事!A8": "請求の総額", "工事!B8": "=SUM(B6:B7)"})
    capsys.readouterr()
    assert h.main(["done", "請求を分けた"]) == 1
    out = capsys.readouterr().out
    assert "前は（請求・額）、今は（前受け・額）" in out and "工事!B8（請求の総額・額）" in out and "--from 工事!B6" in out, out
    Path("back").mkdir()
    for x in Path(".").iterdir():
        if x.is_file():
            shutil.copyfile(x, Path("back") / x.name)
    monkeypatch.chdir("back")
    assert h.main(["ok", "工事!B6"]) == 0 and "前に覚えていた（請求・額）は、これからは見張らない" in capsys.readouterr().out
    monkeypatch.chdir(tmp_path)
    assert h.main(["ok", "工事!B8", "--from", "工事!B6"]) == 0, capsys.readouterr()
    assert remembered() == ["工事!B8 = 143000"]


@needs_office
def test_rows_named_by_two_columns_are_followed_when_sorted(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(rows):
        out = {"記録!A1": "店", "記録!B1": "区分", "記録!C1": "額", "集計!A1": "店", "集計!B1": "区分", "集計!C1": "額"}
        for r in range(2, 14):
            out.update({f"記録!A{r}": ("本店", "駅前")[r % 2], f"記録!B{r}": ("食品", "雑貨", "本")[r % 3], f"記録!C{r}": r * r})
        for r, (a, b) in enumerate(rows, 2):
            out.update({f"集計!A{r}": a, f"集計!B{r}": b, f"集計!C{r}": f"=SUMIFS(記録!C:C,記録!A:A,A{r},記録!B:B,B{r})"})
        return out
    rows = [(a, b) for a in ("本店", "駅前") for b in ("食品", "雑貨", "本")]
    write_book(cells(rows))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "集計!C2"]) == 0
    was = remembered()[0].split(" = ")[1]
    write_book(cells(sorted(rows, key=lambda x: (x[1], x[0]), reverse=True)))
    if h.main(["done", "並べ替えた"]):
        assert h.main(["ok", *asked_cells(capsys.readouterr().out)]) == 0
    at = 2 + sorted(rows, key=lambda x: (x[1], x[0]), reverse=True).index(("本店", "食品"))
    assert remembered() == [f"集計!C{at} = {was}"]


@needs_office
def test_marks_counted_somewhere_are_not_new_kinds(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cells = {"当番!A1": "人", **{f"当番!{c}1": f"{k}日" for k, c in enumerate("BCDEF", 1)}, "当番!G1": "日", "当番!H1": "休"}
    for r in range(2, 6):
        cells.update({f"当番!A{r}": f"人{r}", **{f"当番!{c}{r}": "日" if c != "D" else "休" for c in "BCDEF"}, f"当番!G{r}": f'=COUNTIF(B{r}:F{r},"日")', f"当番!H{r}": f'=COUNTIF(B{r}:F{r},"休")'})
    cells["当番!A6"] = "日の人数"
    cells.update({f"当番!{c}6": f'=COUNTIF({c}2:{c}5,"日")' for c in "BCDEF"})
    write_book(cells)
    assert h.main(["brief", "x"]) == 0
    write_book({**cells, "当番!F2": "休"})
    capsys.readouterr()
    assert h.main(["done", "休みに変えた"]) == 0, capsys.readouterr().out


@needs_office
def test_ok_before_done_says_it_is_not_finished(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    write_book(bill([*ITEMS, ("新", 1, 1)]))
    capsys.readouterr()
    assert h.main(["ok", "明細!D6"]) == 0 and "まだ仕上がっていない" in capsys.readouterr().out


def add_shapes(path, texts, app="Microsoft Excel"):
    """1枚目のシートに、Excel が書く形のテキストボックスを足す。"""
    import zipfile
    main = "http://schemas.openxmlformats.org/drawingml/2006"
    box = "".join(f'<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{k * 4}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff>'
                  f'<xdr:row>{k * 4 + 3}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{k + 2}" name="T{k}"><a:extLst><a:ext uri="{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{{00000000-0008-0000-0000-00000{k}000000}}"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/>'
                  f'<a:ext cx="900000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>{t}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>'
                  for k, t in enumerate(texts))
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    files["docProps/app.xml"] = files["docProps/app.xml"].replace(b"Microsoft Excel Compatible / Openpyxl", app.encode())
    if "xl/drawings/drawing1.xml" in files:
        files["xl/drawings/drawing1.xml"] = re.sub(rb"</((?:\w+:)?wsDr)>", lambda m: re.sub("<xdr:twoCellAnchor>", f'<xdr:twoCellAnchor xmlns:xdr="{main}/spreadsheetDrawing" xmlns:a="{main}/main">', box).encode() + m[0], files["xl/drawings/drawing1.xml"])
    else:
        files["xl/drawings/drawing1.xml"] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="{main}/spreadsheetDrawing" xmlns:a="{main}/main">{box}</xdr:wsDr>'.encode()
        files["xl/worksheets/_rels/sheet1.xml.rels"] = f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/drawing" Target="../drawings/drawing1.xml"/></Relationships>'.encode()
        files["xl/worksheets/sheet1.xml"] = files["xl/worksheets/sheet1.xml"].replace(b"</worksheet>", f'<drawing xmlns:r="{rel}" r:id="rId1"/></worksheet>'.encode())
        files["[Content_Types].xml"] = files["[Content_Types].xml"].replace(b"</Types>", b'<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, x in files.items():
            z.writestr(n, x)


@needs_office
@pytest.mark.parametrize("chart", [False, True])
def test_shapes_come_back_after_openpyxl(tmp_path, monkeypatch, capsys, chart):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    if chart:
        from openpyxl.chart import BarChart, Reference
        c = BarChart()
        c.add_data(Reference(wb["明細"], min_col=4, min_row=1, max_row=4), titles_from_data=True)
        wb["明細"].add_chart(c, "J20")
    wb.save("book.xlsx")
    add_shapes("book.xlsx", ["注意書き", "二つ目"])
    assert h.parts(Path("book.xlsx"))["図形"] == 2 and h.main(["brief", "x"]) == 0
    for k in (11, 12):
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"]["C2"] = k
        wb.save("book.xlsx")
        assert h.parts(Path("book.xlsx"))["図形"] == 0
        capsys.readouterr()
        assert h.main(["done", "価を直した"]) == 0, capsys.readouterr().out
        assert "図形 2 個を、前のブックから戻した" in capsys.readouterr().out
        now = h.parts(Path("book.xlsx"))
        assert now["図形"] == 2 and now["グラフ"] == int(chart)
        openpyxl.load_workbook("book.xlsx")
    subprocess.run([h.find_office(), f"-env:UserInstallation=file://{tmp_path}/lo", "--headless", "--convert-to", "fods", "book.xlsx"], capture_output=True, text=True)
    text = Path("book.fods").read_text(encoding="utf-8")
    assert "注意書き" in text and "二つ目" in text
    add_shapes("book.xlsx", [])
    wb = openpyxl.load_workbook("book.xlsx")      # 本人が Excel で消したものは、戻さない
    wb["明細"]["C2"] = 13
    wb.save("book.xlsx")
    add_shapes("book.xlsx", [])
    assert h.main(["done", "本人の変更"]) == 1 and h.parts(Path("book.xlsx"))["図形"] == 0


@needs_office
def test_partly_coloured_text_is_kept(tmp_path, monkeypatch, capsys):
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["F1"] = CellRichText("必ず ", TextBlock(InlineFont(color="FFFF0000", b=True), "期限まで"), " に出す")
    wb.save("book.xlsx")
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    assert wb["明細"]["F1"].value == "必ず 期限まで に出す"
    wb["明細"]["C2"] = 11
    wb.save("book.xlsx")
    assert h.main(["done", "価を直した"]) == 0
    got = openpyxl.load_workbook("book.xlsx", rich_text=True)["明細"]["F1"].value
    assert isinstance(got, CellRichText) and got[1].font.color.rgb == "FFFF0000" and str(got) == "必ず 期限まで に出す"
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["F1"] = "必ず " + "期限まで に出す"      # 普通の文字で書き直した
    wb.save("book.xlsx")
    capsys.readouterr()
    h.main(["done", "書き直した"])
    assert "色や太字が消えた: 明細!F1" in capsys.readouterr().out


@needs_office
def test_second_book_in_the_folder_is_refused(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    shutil.copyfile("book.xlsx", "別.xlsx")
    assert h.main(["--book", "book.xlsx", "brief", "x"]) == 0 and h.main(["--book", "book.xlsx", "log"]) == 0
    assert h.main(["--book", "別.xlsx", "done", "直した"]) == 1
    assert "管理しているのは book.xlsx で、別.xlsx ではない" in capsys.readouterr().err


@needs_office
def test_emptied_sheet_passes_with_permission(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**bill(ITEMS), "貼り付け!A1": 1, "貼り付け!A2": 2})
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["貼り付け"].delete_rows(1, 5)
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "空にした"]) == 1 and "中身が全部消えた" in capsys.readouterr().out
    assert h.main(["done", "空にした", "--removed-ok", "貼り付けの中身はもう要らない"]) == 0, capsys.readouterr().out
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["C2"] = 12
    wb.save("book.xlsx")
    assert h.main(["done", "そのあとの直し"]) == 0, capsys.readouterr().out


@needs_office
@pytest.mark.parametrize("order", [(5, 6, 7), (7, 6, 5)])
@pytest.mark.parametrize("after", [False, True])
def test_moving_known_numbers_one_after_another(tmp_path, monkeypatch, capsys, order, after):
    monkeypatch.chdir(tmp_path)
    write_book(with_extras(ITEMS))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D5", "明細!D6", "明細!D7"]) == 0
    write_book(with_extras([*ITEMS, ("新", 1, 1)]))
    if after:
        assert h.main(["done", "1行足した"]) == 0
    for r in order:
        h.main(["ok", f"明細!D{r + 1}", "--from", f"明細!D{r}"])
    if not after:
        assert h.main(["done", "1行足した"]) == 0
    assert remembered() == ["明細!D6 = 141", "明細!D7 = 14.1", "明細!D8 = 155.1"]


def two_tables(side, n=3, m=5, name="計", sheet="家計"):
    """収入の表と支出の表。side なら支出は右、そうでなければ下。"""
    out = {"家計!A1": "収入", "家計!B1": "額", **{f"家計!A{r}": f"収{r}" for r in range(2, n + 2)}, **{f"家計!B{r}": r * 100 for r in range(2, n + 2)}, f"家計!A{n + 2}": name, f"家計!B{n + 2}": f"=SUM(B2:B{n + 1})"}
    a, b, top = ("D", "E", 1) if side else ("A", "B", n + 4)
    if sheet != "家計":
        a, b, top = "A", "B", 1
    out.update({f"{sheet}!{a}{top}": "支出", f"{sheet}!{b}{top}": "額", **{f"{sheet}!{a}{top + r}": f"支{r}" for r in range(1, m + 1)}, **{f"{sheet}!{b}{top + r}": r * 7 for r in range(1, m + 1)},
                f"{sheet}!{a}{top + m + 1}": name, f"{sheet}!{b}{top + m + 1}": f"=SUM({b}{top + 1}:{b}{top + m})"})
    return out


@needs_office
@pytest.mark.parametrize("m", [2, 5, 9])
@pytest.mark.parametrize("name", ["計", None])
@pytest.mark.parametrize("back", [False, True])
def test_table_moved_beside_the_other(tmp_path, monkeypatch, capsys, m, name, back):
    monkeypatch.chdir(tmp_path)

    def cells(side):
        got = two_tables(side, m=m, name=name or "計")
        if not name:
            got = {k: ("支出計" if v == "計" and k != "家計!A5" else "収入計" if v == "計" else v) for k, v in got.items()}
        return got
    below, beside = f"家計!B{7 + m + 1}", f"家計!E{m + 2}"
    was, now = (beside, below) if back else (below, beside)
    write_book(cells(back))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "家計!B5", was]) == 0
    write_book(cells(not back))
    capsys.readouterr()
    for _ in range(4):      # 画面の案内どおりに答えれば、終わる
        if h.main(["done", "支出の表を動かした"]) == 0:
            break
        out = capsys.readouterr().out
        for old_, new_ in re.findall(r"--from (\S+?)（前と同じ値の式: (\S+?)（", out):
            assert h.main(["ok", new_, "--from", old_]) == 0, out
        if "よいと言ったら ok " in out and h.main(["ok", *asked_cells(out)]) == 0:
            break
    else:
        raise AssertionError(out)
    total = sum(r * 7 for r in range(1, m + 1))
    assert remembered() == sorted(["家計!B5 = 900", f"{now} = {total}"])


@needs_office
def test_split_to_another_sheet_does_not_mix_the_totals(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(two_tables(False))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "家計!B5", "家計!B13"]) == 0
    write_book(two_tables(False, sheet="支出"))
    capsys.readouterr()
    assert h.main(["done", "支出を別のシートにした"]) == 1
    out = capsys.readouterr().out
    assert "支出!B7" in out and "--from 家計!B13" in out and "ok 家計!B5" not in out, out
    assert h.main(["ok", "支出!B7", "--from", "家計!B13"]) == 0 and h.main(["done", "支出を別のシートにした"]) == 0
    assert remembered() == ["家計!B5 = 900", "支出!B7 = 105"]


@needs_office
@pytest.mark.parametrize("day", ["2026/11/1", "11/1", "11月1日"])
def test_added_row_with_a_date_as_text_is_stopped(tmp_path, monkeypatch, capsys, day):
    import datetime
    monkeypatch.chdir(tmp_path)

    def cells(days):
        n = len(days) + 2
        return {"記録!A1": "日", "記録!B1": "数", **{f"記録!A{r}": d for r, d in enumerate(days, 2)}, **{f"記録!B{r}": r for r in range(2, n)}, f"記録!A{n}": "合計", f"記録!B{n}": f"=SUM(B2:B{n - 1})"}
    days = [datetime.date(2026, 10, k) for k in range(1, 6)]
    write_book(cells(days))
    assert h.main(["brief", "x"]) == 0
    write_book(cells([*days, day, day]))
    assert h.main(["done", "2行足した"]) == 1 and "文字として入っている: 記録!A7" in capsys.readouterr().out


def test_renamed_pack_is_explained(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    pack = Path("history_pack.txt").read_bytes()
    for x in [*Path(".").glob("history_*"), Path("spec.md")]:
        x.unlink()
    Path("history_pack (1).txt").write_bytes(pack)
    assert h.main(["brief", "続き"]) == 1 and "history_pack.txt という名前に直して" in capsys.readouterr().err


def test_long_books_are_followed_quickly():
    """範囲を見る式が1万あっても、影響先をたどるのに総当たりしない。"""
    import time
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in range(1, 10001):
        ws.append([r, r, r, f"=SUM(A{r}:C{r})"])
    path = Path(tempfile.mkdtemp()) / "x.xlsx"
    wb.save(path)
    book = h.Book(path)
    start = time.time()
    assert len(book.dependents({c for c in book.cells if c not in book.formulas})) == 10000
    assert time.time() - start < 10


def set_app(path, name):
    """どのソフトで保存したブックに見えるかを変える。"""
    import zipfile
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    files["docProps/app.xml"] = re.sub(rb"<Application>.*?</Application>", f"<Application>{name}</Application>".encode(), files["docProps/app.xml"])
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, x in files.items():
            z.writestr(n, x)


@needs_office
def test_code_in_the_skill_makes_a_new_book(tmp_path, monkeypatch):
    """SKILL.md の「新しく作るとき」を、作る → 残す → 次の会話で直す、まで動かす。"""
    skill = Path(h.__file__).with_name("SKILL.md").read_text(encoding="utf-8")
    base, make_code = re.search(r"```python\n(.*?)```", skill, re.S)[1], re.search(r"## 新しく作るとき.*?```python\n(.*?)```", skill, re.S)[1]
    top = tmp_path / "data"
    (top / "Skills/excel-work").mkdir(parents=True)
    shutil.copyfile(h.__file__, top / "Skills/excel-work/excel_harness.py.txt")

    def go(code):
        code = code.replace("/mnt/data", str(top)).replace("ブック.xlsx", "家計.xlsx")
        return subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, encoding="utf-8", errors="replace")
    fill = "ws = wb.active; ws.title = '表'\nfor r in (['品', '数'], ['a', 1], ['b', 2], ['計', '=SUM(B2:B3)']): ws.append(r)\n"
    r = go(make_code.replace("# ここで作る\n", fill) + base.replace("FIRST = False", "FIRST = True ") + '\nrun("done", "新しく作った")\n')
    assert "できた（版 2）" in r.stdout and "作ったブック: シート 1 枚、式 1 個" in r.stdout and "表!B4（計・数） = 3" in r.stdout, r.stdout + r.stderr
    keep = re.findall(r"残すファイル.*?: (.+)", r.stdout)[-1].split("、")
    assert keep == ["家計.xlsx", "history_pack.txt"]
    kept = {n: (top / "新しいフォルダ" / n).read_bytes() for n in keep}
    top = tmp_path / "次の会話"
    (top / "Works").mkdir(parents=True)
    shutil.copyfile(h.__file__, top / "excel_harness.py.txt")
    for n, x in kept.items():
        (top / "Works" / n).write_bytes(x)
    r = go(base + 'sys.path.insert(0, "."); import excel_harness, openpyxl\nw = openpyxl.load_workbook(BOOK); w["表"]["B2"] = 5; w.save(BOOK)\nrun("done", "a を直した")\n')
    assert "できた（版 3）" in r.stdout and "3 → 7" in r.stdout, r.stdout + r.stderr


@needs_office
def test_new_book_is_checked_from_the_start(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({"表!A1": 1, "表!A2": "=1/0", "表!A3": "=無い名前+1"})
    assert h.main(["brief", "作る"]) == 0 and "book.xlsx、history_pack.txt" in capsys.readouterr().out
    assert h.main(["done", "新しく作った"]) == 1
    out = capsys.readouterr().out
    assert "無い名前" in out and "エラー値" in out and "前の版からある" not in out
    write_book({"表!A1": 1, "表!A2": "=A1*2"})
    assert h.main(["done", "新しく作った"]) == 0
    assert h.main(["done", "見出しを直した"]) == 1 and "前の版から変わっていない" in capsys.readouterr().out      # 直し忘れは見逃さない


@needs_office
@pytest.mark.parametrize("change", ["足した", "書き換えた", "消した"])
def test_shapes_the_person_changed_are_not_undone(tmp_path, monkeypatch, capsys, change):
    monkeypatch.chdir(tmp_path)
    before, after = {"足した": ([], ["新しい注意"]), "書き換えた": (["10月"], ["11月"]), "消した": (["10月"], [])}[change]

    def draw(texts):
        write_book(bill(ITEMS))
        add_shapes("book.xlsx", texts) if texts else set_app("book.xlsx", "Microsoft Excel")
    draw(before)
    assert h.main(["brief", "x"]) == 0
    draw(after)
    set_app("book.xlsx", "Microsoft Excel 16")
    assert h.main(["log"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["C2"] = 11
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "価を直した"]) == 0, capsys.readouterr().out
    import zipfile
    with zipfile.ZipFile("book.xlsx") as z:
        text = "".join(z.read(n).decode() for n in z.namelist() if "drawings/drawing" in n and n.endswith(".xml"))
    assert all(t in text for t in after) and ("10月" not in text or "10月" in after)
    assert not Path("history_hand.xlsx").exists()


@needs_office
def test_shapes_follow_a_renamed_sheet_and_buttons_do_not_break_the_book(tmp_path, monkeypatch, capsys):
    import zipfile
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    add_shapes("book.xlsx", ["注意"])
    with zipfile.ZipFile("book.xlsx") as z:
        files = {n: z.read(n) for n in z.namelist()}
    x = files["xl/drawings/drawing1.xml"]
    button = re.search(rb"<xdr:twoCellAnchor>.*?</xdr:twoCellAnchor>", x, re.S)[0].replace("注意".encode(), "ボタン".encode()).replace(b"</xdr:nvSpPr>", b'<a14:compatExt spid="1"/></xdr:nvSpPr>')
    wrap = (b'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">'
            + button + b"</mc:Choice><mc:Fallback/></mc:AlternateContent>")
    files["xl/drawings/drawing1.xml"] = x.replace(b"</xdr:wsDr>", wrap + b"</xdr:wsDr>")
    with zipfile.ZipFile("book.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            z.writestr(n, d)
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"].title = "明細 2月"
    wb.save("book.xlsx")
    capsys.readouterr()
    h.main(["done", "名前を変えた"])
    out = capsys.readouterr().out
    assert "図形 1 個を、前のブックから戻した" in out, out
    openpyxl.load_workbook("book.xlsx")
    assert h.main(["done", "名前を変えた", "--removed-ok", "ボタンは無くてよい"]) == 0, capsys.readouterr().out
    assert h.parts(Path("book.xlsx"))["図形"] == 1


@needs_office
def test_numbers_office_cannot_compute_are_shown_as_before(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**bill(ITEMS), "計!A1": "引いた値", "計!B1": "=_xlfn.XLOOKUP(20,明細!C2:C4,明細!B2:B4)"})
    assert h.main(["brief", "x"]) == 0
    p = h.Project(tmp_path)
    p.keep_results(p.base_book, {**p.results(), ("計", 1, 2): 120}) if p.results() else None
    s = Path("spec.md").read_text(encoding="utf-8")
    Path("spec.md").write_text(re.sub(r"(- 範囲: 計!\*\n)", r"\1- 確認: 計!B1 = 120\n", s), encoding="utf-8")
    write_book({**bill(ITEMS), "計!A1": "引いた値", "計!B1": "=_xlfn.XLOOKUP(20,明細!C2:C4,明細!B2:B4)", "計!A5": "メモ"})
    capsys.readouterr()
    assert h.main(["done", "メモ"]) == 0, capsys.readouterr().out
    out = capsys.readouterr().out
    assert "#NAME" not in out and "120（変わらない）" in out, out


@needs_office
def test_hand_edited_book_can_become_the_source_again(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    Path("作成.py").write_text("import sys, openpyxl\nwb = openpyxl.Workbook()\nwb.active['A1'] = 1\nwb.active['A2'] = '=A1*2'\nwb.save(sys.argv[1])\n", encoding="utf-8")
    assert h.main(["init", "表.xlsx", "--py", "作成.py"]) == 0
    wb = openpyxl.load_workbook("表.xlsx")
    wb.active["A1"] = 5
    wb.save("表.xlsx")
    assert h.main(["brief", "続き"]) == 1 and "code --end --keep-book" in capsys.readouterr().err
    assert h.main(["code", "--end", "--keep-book"]) == 0 and h.main(["done", "本人の変更"]) == 0, capsys.readouterr()
    assert openpyxl.load_workbook("表.xlsx").active["A1"].value == 5 and Path("作成.py").exists()


@needs_office
def test_person_removed_from_a_table_named_by_two_columns(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(rows):
        out = {"手当!A1": "店", "手当!B1": "氏名", "手当!C1": "額", "手当!D1": "率", "手当!E1": "手当"}
        for r, (a, b, v) in enumerate(rows, 2):
            out.update({f"手当!A{r}": a, f"手当!B{r}": b, f"手当!C{r}": v, f"手当!D{r}": 0.1, f"手当!E{r}": f"=C{r}*D{r}"})
        n = len(rows) + 2
        return {**out, f"手当!A{n}": "計", f"手当!E{n}": f"=SUM(E2:E{n - 1})"}
    rows = [("本店", "佐藤", 1000), ("本店", "鈴木", 2000), ("駅前", "田中", 3000), ("駅前", "森", 4000)]
    write_book(cells(rows))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "手当!E3", "手当!E6"]) == 0
    write_book(cells([rows[0], *rows[2:]]))
    capsys.readouterr()
    assert h.main(["done", "鈴木が辞めた"]) == 1
    out = capsys.readouterr().out
    assert "手当!E3（鈴木・手当） が無くなった" in out, out
    code = h.main(["done", "鈴木が辞めた", "--removed-ok", "手当!E3 はもう要らない"])
    if code:
        assert h.main(["ok", *asked_cells(capsys.readouterr().out)]) == 0
    assert remembered() == ["手当!E5 = 800"]


def excel_list(path, target="A2:A4", source="候補!$A$1:$A$2"):
    """別シートを見るプルダウンを、Excel が書く形（拡張部分）で足す。"""
    import zipfile
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    ext = ('<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
           f'<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1"><x14:formula1><xm:f>{source}</xm:f></x14:formula1><xm:sqref>{target}</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>')
    files["xl/worksheets/sheet1.xml"] = files["xl/worksheets/sheet1.xml"].replace(b"</worksheet>", ext.encode() + b"</worksheet>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            z.writestr(n, d)
    set_app(path, "Microsoft Excel")


@needs_office
def test_list_from_another_sheet_can_be_seen_and_changed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**bill(ITEMS), "候補!A1": "a", "候補!A2": "b"})
    excel_list("book.xlsx")
    assert h.main(["brief", "x"]) == 0

    def rules():
        ws = openpyxl.load_workbook("book.xlsx")["明細"]
        return [(str(v.sqref), v.formula1) for v in ws.data_validations.dataValidation]
    assert rules() == [("A2:A4", "候補!$A$1:$A$2")]

    def change(f):
        wb = openpyxl.load_workbook("book.xlsx")
        f(wb)
        wb.save("book.xlsx")
    change(lambda wb: wb["明細"].__setitem__("C2", 11))
    assert h.main(["done", "価を直した"]) == 0 and rules() == [("A2:A4", "候補!$A$1:$A$2")], capsys.readouterr().out

    def more(wb):
        wb["候補"]["A3"] = "c"
        wb["明細"].data_validations.dataValidation[0].formula1 = "候補!$A$1:$A$3"
    change(more)
    capsys.readouterr()
    assert h.main(["done", "選択肢を足した"]) == 0 and rules() == [("A2:A4", "候補!$A$1:$A$3")]
    assert "入力規則" in capsys.readouterr().out

    def rename(wb):
        wb["候補"].title = "一覧"
        wb["明細"].data_validations.dataValidation[0].formula1 = "一覧!$A$1:$A$3"
    change(rename)
    assert h.main(["done", "名前を変えた"]) == 0 and rules() == [("A2:A4", "一覧!$A$1:$A$3")], capsys.readouterr().out


@needs_office
def test_old_copy_edited_by_the_person_is_noticed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    many = [(f"p{r}", r, 10) for r in range(1, 9)]
    write_book(bill(many))
    assert h.main(["brief", "x"]) == 0
    write_book({**bill(many), **{f"明細!D{r}": f"=B{r}*C{r}+1" for r in range(2, 10)}})
    assert h.main(["done", "1ずつ足した"]) == 0
    write_book({**bill(many), "明細!B2": 7})      # 本人が、前の写しに数を入れた
    set_app("book.xlsx", "Microsoft Excel")
    capsys.readouterr()
    assert h.main(["brief", "続き"]) == 0 and "古い版 1 の写しに手を入れたらしい" in capsys.readouterr().out
    assert h.main(["done", "本人の変更"]) == 1
    assert "そのあとの直し 8 セルが消えている" in capsys.readouterr().out
    assert h.main(["restore", "2"]) == 0
    write_book({**bill(many), **{f"明細!D{r}": f"=B{r}*C{r}+1" for r in range(2, 10)}, "明細!B2": 7})      # 最新の写しなら、聞かない
    set_app("book.xlsx", "Microsoft Excel")
    capsys.readouterr()
    assert h.main(["brief", "続き"]) == 0 and "古い版" not in capsys.readouterr().out
    assert h.main(["done", "本人の変更"]) == 0, capsys.readouterr().out


@needs_office
def test_new_book_stays_new_until_it_passes(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({"表!A1": 1, "表!A2": "=1/0", "表!A3": "=無い名前+1", "表!A4": "=A1+1", "表!A5": "=A1+2", "表!A6": "=A1+3"})
    assert h.main(["brief", "作る"]) == 0 and h.main(["done", "新しく作った"]) == 1
    write_book({"表!A1": 1, "表!A2": "=A1/2", "表!A3": "=無い名前+1", "表!A4": "=A1+1", "表!A5": "=A1+2", "表!A6": "=A1+3"})
    capsys.readouterr()
    assert h.main(["done", "直した"]) == 1 and "無い名前" in capsys.readouterr().out
    write_book({"別!A1": 1, "別!A2": "=A1*2"})      # 組み直しても、本人の了承は要らない
    capsys.readouterr()
    code, out = h.main(["done", "直した"]), capsys.readouterr().out
    assert "失われた" not in out and (code == 0 or "シート「表」が無い" not in out), out


def with_things(more=0, col=False, fix=False):
    """グラフ・条件付き書式・入力規則・印刷範囲の付いた表を book.xlsx に作る。more は途中に足す行、col は2列目の前に足す列。fix なら範囲も直す。"""
    from openpyxl.chart import BarChart, Reference
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "見積"
    rows = [(f"品{k}", 100 + k, k) for k in range(1, 6)]
    for k in range(more):
        rows.insert(3, (f"新{k}", 50, 7))
    ws.append(["品", *(["会社"] if col else []), "価", "数", "額"])
    b, c, d = "CDE" if col else "BCD"
    for r, x in enumerate(rows, 2):
        ws.append([x[0], *(["社"] if col else []), x[1], x[2], f"={b}{r}*{c}{r}"])
    n = len(rows) + 2
    ws[f"A{n}"], ws[f"{d}{n}"] = "合計", f"=SUM({d}2:{d}{n - 1})"
    last, k = (n, 5 if col else 4) if fix else (7, 4)
    e = "ABCDE"[k - 1]
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=k, min_row=2, max_row=last - 1))
    ws.add_chart(chart, "H2")
    ws.conditional_formatting.add(f"{e}2:{e}{last - 1}", CellIsRule(operator="greaterThan", formula=["300"], fill=PatternFill(bgColor="FF0000")))
    dv = DataValidation(type="whole", operator="greaterThan", formula1="0")
    dv.add(f"{'ABCDE'[k - 2]}2:{'ABCDE'[k - 2]}{last - 1}")
    ws.add_data_validation(dv)
    ws.print_area = f"A1:{e}{last}"
    wb.save("book.xlsx")


@needs_office
@pytest.mark.parametrize("change", [{"more": 1}, {"more": 3}, {"col": True}])
def test_things_attached_to_ranges_must_follow(tmp_path, monkeypatch, capsys, change):
    monkeypatch.chdir(tmp_path)
    with_things()
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "見積!D7"]) == 0
    with_things(**change)
    capsys.readouterr()
    assert h.main(["done", "足した"]) == 1
    out = capsys.readouterr().out
    assert all(f"、{x}範囲は" in out for x in ("グラフの", "条件付き書式の", "入力規則の", "印刷")), out
    with_things(**change, fix=True)
    code = h.main(["done", "範囲も直した"])
    out = capsys.readouterr().out
    assert "のまま。直さなくてよいか" not in out and (code == 0 or h.main(["ok", *asked_cells(out)]) == 0), out


@needs_office
def test_total_of_an_added_column_is_not_forgotten(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(months, total=True):
        cols = "BCDEFGH"[:len(months)]
        end = "BCDEFGH"[len(months)]
        out = {"表!A1": "店", f"表!{end}1": "計", "表!A5": "計", f"表!{end}5": f"=SUM({end}2:{end}4)"}
        for k, (c, m) in enumerate(zip(cols, months)):
            out.update({f"表!{c}1": m, **{f"表!{c}{r}": r * 10 + k for r in (2, 3, 4)}})
            if total or k < len(months) - 1:
                out[f"表!{c}5"] = f"=SUM({c}2:{c}4)"
        return {**out, **{f"表!A{r}": f"店{r}" for r in (2, 3, 4)}, **{f"表!{end}{r}": f"=SUM(B{r}:{cols[-1]}{r})" for r in (2, 3, 4)}}
    write_book(cells(["4月", "5月", "6月"]))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!E5"]) == 0
    write_book(cells(["4月", "5月", "6月", "7月"], total=False))
    capsys.readouterr()
    assert h.main(["done", "7月を足した"]) == 1 and "足した列の 表!E5（計・7月） が空" in capsys.readouterr().out
    write_book(cells(["4月", "5月", "6月", "7月"]))
    assert h.main(["done", "7月を足した"]) == 0, capsys.readouterr().out


@needs_office
def test_going_back_keeps_what_the_person_typed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    write_book({**bill(ITEMS), "明細!A9": "メモ"})
    assert h.main(["done", "メモ"]) == 0
    write_book({**bill(ITEMS), "明細!A9": "メモ", "明細!B2": 9, "明細!B3": 8})
    set_app("book.xlsx", "Microsoft Excel")
    capsys.readouterr()
    assert h.main(["restore", "1"]) == 0
    out = capsys.readouterr().out
    assert "まだ版になっていなかった直し 2 セルは、版 3 に控えた" in out and "明細!B2（a・数）: 1 → 9" in out, out
    pack = Path("history_pack.txt").read_bytes()
    (tmp_path / "次").mkdir()
    monkeypatch.chdir(tmp_path / "次")
    shutil.copyfile("../book.xlsx", "book.xlsx")
    Path("history_pack.txt").write_bytes(pack)
    assert h.main(["log"]) == 0 and openpyxl.load_workbook("history_0003_book.xlsx")["明細"]["B2"].value == 9


@needs_office
def test_one_bad_number_does_not_lose_the_others(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**bill(ITEMS), "明細!A6": "日の数", "明細!D6": "=DAY(TODAY())+D5"})
    assert h.main(["brief", "x"]) == 0
    capsys.readouterr()
    assert h.main(["ok", "明細!D5", "明細!D6", "明細!A2", "明細!D2"]) == 0
    out = capsys.readouterr().out
    assert "覚えられなかったもの" in out and "明細!D6 は、今日の日付か乱数" in out and "明細!A2" in out
    assert remembered() == ["明細!D2 = 10", "明細!D5 = 140"] and h.Project(tmp_path).version()["n"] == 2
    assert h.main(["ok", "明細!D6"]) == 1 and "覚えられない" in capsys.readouterr().err


def table_file(path="book.xlsx"):
    """ブックの中のテーブルの (範囲, 絞り込みの範囲, 列名)。"""
    import zipfile
    with zipfile.ZipFile(path) as z:
        x = z.read(next(n for n in z.namelist() if n.startswith("xl/tables/"))).decode()
    return re.search(r'<table [^>]*?ref="([^"]+)"', x)[1], re.search(r'<autoFilter [^>]*?ref="([^"]+)"', x)[1], re.findall(r'<tableColumn [^>]*?name="([^"]+)"', x)


@needs_office
def test_table_headings_and_columns_stay_in_step(tmp_path, monkeypatch, capsys):
    from openpyxl.worksheet.table import Table
    monkeypatch.chdir(tmp_path)
    write_book({"表!A1": "品", "表!B1": "数", "表!C1": "額", **{f"表!A{r}": f"p{r}" for r in (2, 3, 4)}, **{f"表!B{r}": r for r in (2, 3, 4)}, **{f"表!C{r}": f"=B{r}*2" for r in (2, 3, 4)}, "計!A1": "計", "計!B1": "=SUM(表!C2:C4)"})
    wb = openpyxl.load_workbook("book.xlsx")
    t = Table(displayName="一覧", ref="A1:C4")
    wb["表"].add_table(t)
    wb.save("book.xlsx")
    assert table_file() == ("A1:C4", "A1:C4", ["品", "数", "額"])
    assert h.main(["brief", "x"]) == 0

    def change(f):
        wb = openpyxl.load_workbook("book.xlsx")
        f(wb["表"])
        wb.save("book.xlsx")
    change(lambda ws: ws.__setitem__("C1", "合計額"))
    assert table_file()[2] == ["品", "数", "合計額"] and h.main(["done", "見出しを変えた"]) == 0, capsys.readouterr().out

    def insert(ws, fix):
        ws.insert_cols(2)
        ws["B1"] = "色"
        for r in (2, 3, 4):
            ws[f"B{r}"], ws[f"D{r}"] = "赤", f"=C{r}*2"
        if fix:
            ws.tables["一覧"].ref = "A1:D4"
        ws.parent["計"]["B1"] = "=SUM(表!D2:D4)"
    before = Path("book.xlsx").read_bytes()
    change(lambda ws: insert(ws, False))
    capsys.readouterr()
    assert h.main(["done", "色の列を足した"]) == 1 and "テーブル" in capsys.readouterr().out
    Path("book.xlsx").write_bytes(before)
    change(lambda ws: insert(ws, True))
    assert table_file() == ("A1:D4", "A1:D4", ["品", "色", "数", "合計額"]) and h.main(["done", "色の列を足した"]) == 0, capsys.readouterr().out
    change(lambda ws: ws.__setitem__("B1", None))
    assert h.main(["done", "見出しを消した"]) == 1 and "見出しと列名が合っていない" in capsys.readouterr().out


@needs_office
def test_one_shape_can_be_removed_by_name(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    add_shapes("book.xlsx", ["注意書き", "二つ目"])
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb.save("book.xlsx")
    h.main(["done", "注意書きを消した"])
    words = re.search(r'--removed-ok "(図形「注意書き」は要らない)"', capsys.readouterr().out)[1]
    openpyxl.load_workbook("book.xlsx").save("book.xlsx")
    assert h.main(["done", "注意書きを消した", "--removed-ok", words]) == 0, capsys.readouterr().out
    import zipfile
    with zipfile.ZipFile("book.xlsx") as z:
        text = "".join(z.read(n).decode() for n in z.namelist() if "drawings/drawing" in n)
    assert "二つ目" in text and "注意書き" not in text


@needs_office
def test_roomy_ranges_are_not_asked_about(tmp_path, monkeypatch, capsys):
    from openpyxl.worksheet.datavalidation import DataValidation
    monkeypatch.chdir(tmp_path)

    def make_(items):
        write_book(bill(items))
        wb = openpyxl.load_workbook("book.xlsx")
        dv = DataValidation(type="whole", operator="greaterThan", formula1="0")
        dv.add("B2:B200")
        wb["明細"].add_data_validation(dv)
        wb.save("book.xlsx")
    make_(ITEMS)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D5"]) == 0
    make_([ITEMS[0], ("新", 1, 1), *ITEMS[1:]])
    assert h.main(["done", "途中に1行足した"]) == 0, capsys.readouterr().out


def customers(n=30):
    return {"顧客!A1": "名", "顧客!B1": "町", "顧客!C1": "数", **{f"顧客!A{r}": f"客{r}" for r in range(2, n + 2)}, **{f"顧客!B{r}": f"{r % 4}町" for r in range(2, n + 2)}, **{f"顧客!C{r}": r for r in range(2, n + 2)}}


@needs_office
def test_overwritten_note_and_missing_rows_are_shown(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**customers(), "顧客!D17": "7月に移転"})
    assert h.main(["brief", "x"]) == 0
    write_book({**customers(), "顧客!D1": "ランク", **{f"顧客!D{r}": "ABC"[r % 3] + "ランク" for r in range(2, 32) if r not in (9, 22)}})
    capsys.readouterr()
    assert h.main(["done", "ランクを足した"]) == 0
    out = capsys.readouterr().out
    assert "もとの中身を書きつぶした: 顧客!D17「7月に移転」" in out and "空のままの行が 2 ある: 顧客!D9（" in out and "顧客!D22" in out, out
    assert "顧客!D31" in out      # 最後に変えた所も見せる


@needs_office
def test_sorting_does_not_look_like_a_moved_range(tmp_path, monkeypatch, capsys):
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
    monkeypatch.chdir(tmp_path)

    def make_(order):
        cells = {k: v for k, v in customers(10).items() if k.endswith("1") and len(k) == 5}
        for r, x in enumerate(order, 2):
            cells.update({f"顧客!A{r}": f"客{x}", f"顧客!B{r}": f"{x % 4}町", f"顧客!C{r}": x * 7 % 11})
        write_book(cells)
        wb = openpyxl.load_workbook("book.xlsx")
        wb["顧客"].conditional_formatting.add("C2:C11", CellIsRule(operator="greaterThan", formula=["5"], fill=PatternFill(bgColor="FF0000")))
        wb.save("book.xlsx")
    make_(range(1, 11))
    assert h.main(["brief", "x"]) == 0
    for order in (sorted(range(1, 11), key=lambda x: x * 7 % 11), range(10, 0, -1), [10, *range(1, 10)]):
        make_(order)
        capsys.readouterr()
        assert h.main(["done", f"並べ替えた {order}"]) == 0, capsys.readouterr().out


@needs_office
def test_time_below_a_number_is_not_text(tmp_path, monkeypatch, capsys):
    import datetime
    monkeypatch.chdir(tmp_path)
    cells = {"設定!A1": "時給", "設定!B1": 1500, "計!A1": "計", "計!B1": "=設定!B1*2"}
    write_book(cells)
    assert h.main(["brief", "x"]) == 0
    write_book({**cells, "設定!A2": "所定", "設定!B2": datetime.time(8, 0)})
    assert h.main(["done", "時刻を足した"]) == 0, capsys.readouterr().out


def dress_chart(path="book.xlsx"):
    """グラフに、Excel が書く見た目の設定（openpyxl が落とすもの）を付ける。"""
    import xml.etree.ElementTree as ET
    import zipfile
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    for n in [x for x in files if x.startswith("xl/charts/chart")]:
        ET.register_namespace("c", "http://schemas.openxmlformats.org/drawingml/2006/chart")
        ET.register_namespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
        x = ET.tostring(ET.fromstring(files[n]), encoding="unicode")
        x = re.sub(r"<c:roundedCorners[^>]*/>|<c:autoTitleDeleted[^>]*/>", "", x)
        x = x.replace("<c:chart>", '<c:roundedCorners val="0"/><c:chart>', 1)
        x = re.sub(r"<c:plotArea>", '<c:autoTitleDeleted val="1"/><c:plotArea>', x, count=1)
        x = x.replace("</c:plotArea>", '<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable><c:spPr><a:solidFill><a:srgbClr val="FFEECC"/></a:solidFill></c:spPr></c:plotArea>')
        x = x.replace("</c:chartSpace>", '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1800" b="1"/></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr></c:chartSpace>')
        files[n] = x.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            z.writestr(n, d)
    set_app(path, "Microsoft Excel")


def chart_xml(path="book.xlsx"):
    import zipfile
    with zipfile.ZipFile(path) as z:
        return "".join(z.read(n).decode() for n in sorted(z.namelist()) if n.startswith("xl/charts/chart"))


LOOKS = ('roundedCorners val="0"', 'autoTitleDeleted val="1"', "dTable>", 'sz="1800"', "FFEECC")


@needs_office
def test_look_of_charts_survives(tmp_path, monkeypatch, capsys):
    from openpyxl.chart import BarChart, Reference
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    for at, col in (("J2", 4), ("J20", 2)):
        c = BarChart()
        c.add_data(Reference(wb["明細"], min_col=col, min_row=1, max_row=4), titles_from_data=True)
        wb["明細"].add_chart(c, at)
    wb.save("book.xlsx")
    dress_chart()
    first = chart_xml()
    assert all(x in first for x in LOOKS)

    def change(f, message):
        wb = openpyxl.load_workbook("book.xlsx")
        f(wb)
        wb.save("book.xlsx")
        lost = chart_xml()
        capsys.readouterr()
        assert h.main(["done", message]) == 0, capsys.readouterr().out
        openpyxl.load_workbook("book.xlsx")
        return lost
    assert h.main(["brief", "x"]) == 0
    lost = change(lambda wb: wb["明細"].__setitem__("C2", 11), "価を直した")
    assert not any(x in lost for x in LOOKS[1:]) and chart_xml() == first      # 触っていないグラフは、1文字も変わらない

    def widen(wb):
        for s in wb["明細"]._charts[0].series:
            s.val.numRef.f = "'明細'!$D$2:$D$3"
    change(widen, "グラフの範囲を直した")
    x = chart_xml()
    assert "$D$2:$D$3" in x and all(x.count(k) == first.count(k) for k in LOOKS)

    def rename(wb):
        wb["明細"]._charts[1].style = 5
        wb["明細"].title = "明細2"
        for c in wb["明細2"]._charts:
            for s in c.series:
                s.val.numRef.f = s.val.numRef.f.replace("明細", "明細2")
                s.tx.strRef.f = s.tx.strRef.f.replace("明細", "明細2")
    change(rename, "名前と、グラフの形を変えた")
    x = chart_xml()
    assert "'明細'!" not in x and all(x.count(k) == first.count(k) for k in LOOKS), x[:3000]
    assert h.main(["code"]) == 0, capsys.readouterr().err
    made = next(Path(".").glob("作成_*.py.txt"))
    made.write_text(made.read_text(encoding="utf-8").replace("=SUM(D2:D4)", "=SUM(D2:D4)+0"), encoding="utf-8")
    h.main(["done", "コードで直した"])
    assert h.main(["code", "--end"]) == 0 and all(chart_xml().count(k) == first.count(k) for k in LOOKS), capsys.readouterr()


@needs_office
def test_chart_removed_by_request_stays_removed(tmp_path, monkeypatch, capsys):
    from openpyxl.chart import BarChart, LineChart, Reference
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    for kind, at, col in ((BarChart, "J2", 4), (LineChart, "J20", 2)):
        c = kind()
        c.add_data(Reference(wb["明細"], min_col=col, min_row=1, max_row=4), titles_from_data=True)
        wb["明細"].add_chart(c, at)
    wb.save("book.xlsx")
    dress_chart()
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    del wb["明細"]._charts[0]
    wb.save("book.xlsx")
    assert h.main(["done", "棒グラフを消した", "--removed-ok", "棒グラフはもう要らない"]) == 0, capsys.readouterr().out
    x = chart_xml()
    assert "lineChart" in x and "barChart" not in x and all(x.count(k) >= 1 for k in LOOKS)


def follow_screen(capsys, message, tries=4):
    """画面の案内だけに従って、仕上がるまで進める。使った了承の言葉を返す。"""
    words = []
    for _ in range(tries):
        capsys.readouterr()
        code = h.main(["done", message, *(["--removed-ok", "。".join(words)] if words else [])])
        out = capsys.readouterr().out
        if not code:
            return words
        if "よいと言ったら ok " in out:
            assert h.main(["ok", *asked_cells(out)]) == 0, capsys.readouterr().out
            return words
        words += re.findall(r'--removed-ok "([^"]*はもう要らない)"', out)
    raise AssertionError(out)


@needs_office
@pytest.mark.parametrize("drop", [1, 2, 3])
def test_one_column_removed_while_all_totals_are_known(tmp_path, monkeypatch, capsys, drop):
    monkeypatch.chdir(tmp_path)

    def cells(cols):
        out = {"予算!A1": "項目", **{f"予算!A{r}": x for r, x in enumerate(("会場", "料理", "花", "計"), 2)}}
        for c, (name, v) in zip("BCD", cols):
            out.update({f"予算!{c}1": name, **{f"予算!{c}{r}": x for r, x in enumerate(v, 2)}, f"予算!{c}5": f"=SUM({c}2:{c}4)"})
        return out
    cols = [("見積", (100, 200, 50)), ("実績", (120, 210, 40)), ("前年", (90, 180, 45))]
    write_book(cells(cols))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "予算!B5", "予算!C5", "予算!D5"]) == 0
    left = [c for k, c in enumerate(cols, 1) if k != drop]
    write_book(cells(left))
    words = follow_screen(capsys, "列を1つ消した")
    assert len(words) == 1 and "BCD"[drop - 1] in words[0]
    assert remembered() == [f"予算!{c}5 = {sum(v)}" for c, (_, v) in zip("BC", left)]


@needs_office
@pytest.mark.parametrize("drop", [0, 1, 2])
def test_one_row_removed_while_all_rows_are_known(tmp_path, monkeypatch, capsys, drop):
    monkeypatch.chdir(tmp_path)
    data = {"記録!A1": "店", "記録!B1": "数", **{f"記録!A{r}": ("東", "西", "南")[r % 3] for r in range(2, 11)}, **{f"記録!B{r}": r * r for r in range(2, 11)}}

    def cells(names):
        return {**data, "集計!A1": "店", "集計!B1": "計", **{f"集計!A{r}": x for r, x in enumerate(names, 2)}, **{f"集計!B{r}": f"=SUMIF(記録!A:A,A{r},記録!B:B)" for r in range(2, len(names) + 2)}}
    names = ["東", "西", "南"]
    write_book(cells(names))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "集計!B2", "集計!B3", "集計!B4"]) == 0
    was = dict(zip(names, (t.split(" = ")[1] for t in remembered())))
    left = [x for k, x in enumerate(names) if k != drop]
    write_book(cells(left))
    follow_screen(capsys, "店を1つ消した")
    assert remembered() == [f"集計!B{r} = {was[x]}" for r, x in enumerate(left, 2)]


@needs_office
def test_sections_with_the_same_subtotal_name_reversed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(sections):
        out, r = {"予算!A1": "区分", "予算!B1": "項目", "予算!C1": "額"}, 2
        for name, v in sections:
            for k, x in enumerate(v):
                out.update({f"予算!A{r + k}": name if not k else None, f"予算!B{r + k}": f"{name}{k}", f"予算!C{r + k}": x})
            out.update({f"予算!B{r + len(v)}": "小計", f"予算!C{r + len(v)}": f"=SUM(C{r}:C{r + len(v) - 1})"})
            r += len(v) + 1
        return {k: v for k, v in out.items() if v is not None}
    sections = [("会場", (900, 400, 90)), ("衣装", (300, 200)), ("他", (30, 40))]
    write_book(cells(sections))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "予算!C5"]) == 0
    write_book(cells(sections[::-1]))
    capsys.readouterr()
    code, out = h.main(["done", "逆順にした"]), capsys.readouterr().out
    assert code or remembered() == ["予算!C11 = 1390"], out
    if code:
        assert "予算!C11" in out and "--from 予算!C5" in out, out
        assert h.main(["ok", "予算!C11", "--from", "予算!C5"]) == 0


@needs_office
def test_small_everyday_edits_do_not_ask(tmp_path, monkeypatch, capsys):
    from openpyxl import load_workbook
    monkeypatch.chdir(tmp_path)
    write_book(FRUIT)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!B5"]) == 0
    write_book({**FRUIT, "明細!B3": 150, "明細!C3": "まとめ買い"})      # 額と、同じ行の備考
    assert h.main(["done", "1行直した"]) == 0, capsys.readouterr().out

    def merged(n):
        write_book({**bill([(f"p{k}", k, 10) for k in range(1, n + 1)]), f"明細!A{n + 3}": "込み", f"明細!D{n + 3}": f"=D{n + 2}*2"})
        wb = load_workbook("book.xlsx")
        for r in (n + 2, n + 3):
            wb["明細"].merge_cells(f"A{r}:C{r}")
        wb.save("book.xlsx")
    for x in [*Path(".").glob("history_*"), Path("spec.md"), Path("AGENTS.md")]:
        x.unlink(missing_ok=True)
    merged(4)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D6"]) == 0
    merged(5)
    assert h.main(["done", "1行足した"]) == 0, capsys.readouterr().out


@needs_office
def test_new_kind_added_with_its_first_entry(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(kinds, rows):
        n = len(rows) + 1
        out = {"記録!A1": "分類", "記録!B1": "数", **{f"記録!A{r}": a for r, (a, _) in enumerate(rows, 2)}, **{f"記録!B{r}": b for r, (_, b) in enumerate(rows, 2)}, "年間!A1": "分類", "年間!B1": "計"}
        m = len(kinds) + 2
        return {**out, **{f"年間!A{r}": k for r, k in enumerate(kinds, 2)}, **{f"年間!B{r}": f"=SUMIF(記録!A$2:A${n},A{r},記録!B$2:B${n})" for r in range(2, m)}, f"年間!A{m}": "計", f"年間!B{m}": f"=SUM(B2:B{m - 1})"}
    rows = [("食費", 100), ("光熱", 200), ("食費", 300)]
    write_book(cells(["食費", "光熱"], rows))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "年間!B4"]) == 0
    write_book(cells(["食費", "光熱", "医療"], [*rows, ("医療", 50)]))
    assert h.main(["done", "医療を足した"]) == 0, capsys.readouterr().out
    assert remembered() == ["年間!B5 = 650"]


def excel_chart(path="book.xlsx"):
    """グラフを、Excel が書く形（値の控えと、別の版のための中身つき）にする。"""
    import zipfile
    dress_chart(path)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    for n in [x for x in files if x.startswith("xl/charts/chart")]:
        x = files[n].decode()
        x = re.sub(r"(<c:numRef><c:f>[^<]*</c:f>)(?!<c:numCache)", r'\1<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache>', x)
        alt = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="c14" xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart">'
               '<c14:style val="102"/></mc:Choice><mc:Fallback><c:style val="2"/></mc:Fallback></mc:AlternateContent>')
        files[n] = x.replace("<c:chart>", alt + "<c:chart>", 1).encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            z.writestr(n, d)


@needs_office
@pytest.mark.parametrize("change", ["範囲を延ばす", "題名を変える", "系列を足す"])
def test_going_back_with_an_excel_chart(tmp_path, monkeypatch, capsys, change):
    from openpyxl.chart import BarChart, Reference, Series
    monkeypatch.chdir(tmp_path)

    def cells(n):
        return {"集計!A1": "月", "集計!B1": "額", **{f"集計!A{r}": f"{r}月" for r in range(2, n + 2)}, **{f"集計!B{r}": r * 10 for r in range(2, n + 2)}, f"集計!A{n + 2}": "計", f"集計!B{n + 2}": f"=SUM(B2:B{n + 1})"}
    write_book(cells(5))
    wb = openpyxl.load_workbook("book.xlsx")
    c = BarChart()
    c.add_data(Reference(wb["集計"], min_col=2, min_row=1, max_row=6), titles_from_data=True)
    c.set_categories(Reference(wb["集計"], min_col=1, min_row=2, max_row=6))
    wb["集計"].add_chart(c, "J2")
    wb.save("book.xlsx")
    excel_chart()
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "集計!B7"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["集計"]["B2"] = 25
    wb.save("book.xlsx")
    assert h.main(["done", "2月を直した"]) == 0
    n, good, x = h.Project(tmp_path).version()["n"], Path("book.xlsx").read_bytes(), chart_xml()
    assert "numCache" in x and 'Requires="c14"' in x and "xmlns:c14" in x
    wb = openpyxl.load_workbook("book.xlsx")
    ws, chart = wb["集計"], wb["集計"]._charts[0]
    if change == "範囲を延ばす":
        ws["A7"], ws["B7"], ws["A8"], ws["B8"] = "7月", 70, "計", "=SUM(B2:B7)"
        for s_ in chart.series:
            s_.val.numRef.f = s_.val.numRef.f.replace("$6", "$7")
            s_.cat.numRef.f = s_.cat.numRef.f.replace("$6", "$7")
    elif change == "題名を変える":
        chart.title = "新しい題"
    else:
        ws["C1"], ws["C2"] = "前年", 5
        chart.series.append(Series(Reference(ws, min_col=3, min_row=2, max_row=6), title="前年"))
    wb.save("book.xlsx")
    if h.main(["done", change]):
        assert h.main(["ok", *asked_cells(capsys.readouterr().out)]) == 0
    capsys.readouterr()
    assert h.main(["restore", str(n)]) == 0, capsys.readouterr().out
    assert Path("book.xlsx").read_bytes() == good and remembered() == ["集計!B7 = 205"]
    assert h.main(["done", "続き"]) in (0, 1) and Path("book.xlsx").read_bytes() == good


@needs_office
def test_looks_go_to_the_right_chart(tmp_path, monkeypatch, capsys):
    from openpyxl.chart import BarChart, Reference
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    for k in range(3):
        c = BarChart()
        c.add_data(Reference(wb["明細"], min_col=2 + k, min_row=1, max_row=4), titles_from_data=True)
        wb["明細"].add_chart(c, f"J{2 + k * 18}")
    wb.save("book.xlsx")
    dress_chart()
    import zipfile
    with zipfile.ZipFile("book.xlsx") as z:
        files = {n: z.read(n) for n in z.namelist()}
    for k in (1, 2, 3):
        files[f"xl/charts/chart{k}.xml"] = files[f"xl/charts/chart{k}.xml"].replace(b'sz="1800"', f'sz="{k}100"'.encode())
    with zipfile.ZipFile("book.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            z.writestr(n, d)
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    for c in wb["明細"]._charts[1:]:
        c.style = 7
    wb.save("book.xlsx")
    assert h.main(["done", "2つの形を変えた"]) == 0, capsys.readouterr().out
    with zipfile.ZipFile("book.xlsx") as z:
        assert [re.search(rb'sz="(\d)100"', z.read(f"xl/charts/chart{k}.xml"))[1] for k in (1, 2, 3)] == [b"1", b"2", b"3"]


def test_table_formula_follows_a_renamed_heading(tmp_path, monkeypatch):
    import zipfile
    from openpyxl.worksheet.table import Table, TableFormula
    monkeypatch.chdir(tmp_path)
    write_book({"表!A1": "数", "表!B1": "価", "表!C1": "額", "表!A2": 2, "表!B2": 3, "表!C2": "=A2*B2", "表!A3": 4, "表!B3": 5, "表!C3": "=A3*B3"})
    wb = openpyxl.load_workbook("book.xlsx")
    t = Table(displayName="一覧", ref="A1:C3")
    t._initialise_columns()
    for col, name in zip(t.tableColumns, ("数", "価", "額")):
        col.name = name
    t.tableColumns[2].calculatedColumnFormula = TableFormula(attr_text="一覧[[#This Row],[数]]*一覧[[#This Row],[価]]")
    wb["表"].add_table(t)
    wb.save("book.xlsx")
    wb = openpyxl.load_workbook("book.xlsx")
    wb["表"]["A1"] = "個数"
    wb.save("book.xlsx")
    with zipfile.ZipFile("book.xlsx") as z:
        x = z.read("xl/tables/table1.xml").decode()
    assert "[個数]]*" in x and "[数]" not in x and "[価]" in x


@needs_office
@pytest.mark.parametrize("n", [1, 5])
def test_ranges_that_do_not_reach_rows_added_at_the_end(tmp_path, monkeypatch, capsys, n):
    from openpyxl.chart import LineChart, Reference
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.table import Table
    monkeypatch.chdir(tmp_path)

    def make_(k, reach):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "月別"
        ws.append(["月", "額", "数"])
        for r in range(1, k + 1):
            ws.append([f"{r}月", 1000 + r * 10, 30 + r])
        wb.create_sheet("計")["B1"] = f"=SUM(月別!B2:B{k + 1})"
        chart = LineChart()
        chart.add_data(Reference(ws, min_col=2, min_row=2, max_row=reach + 1))
        ws.add_chart(chart, "H2")
        ws.conditional_formatting.add(f"B2:B{reach + 1}", CellIsRule(operator="greaterThan", formula=["1030"], fill=PatternFill(bgColor="FF0000")))
        dv = DataValidation(type="whole", operator="greaterThan", formula1="0")
        dv.add(f"C2:C{reach + 1}")
        ws.add_data_validation(dv)
        ws.print_area = f"A1:C{reach + 1}"
        ws.add_table(Table(displayName="一覧", ref=f"A1:C{reach + 1}"))
        wb.save("book.xlsx")
    make_(6, 6)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "計!B1"]) == 0
    make_(6 + n, 6)
    capsys.readouterr()
    h.main(["done", "月を足した"])
    out = capsys.readouterr().out
    line = next(x for x in out.splitlines() if "足した行や列に、範囲が届いていない" in x)
    assert all(k in line for k in ("グラフ", "条件付き書式", "入力規則", "印刷範囲", "テーブル")), out
    make_(6 + n, 6 + n)
    capsys.readouterr()
    assert h.main(["done", "範囲も広げた"]) == 0 and "届いていない" not in capsys.readouterr().out


@needs_office
def test_total_below_the_details_is_updated_quietly(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def cells(rows):
        n = len(rows) + 2
        out = {"精算!A1": "日付", "精算!B1": "区間", "精算!C1": "額"}
        for r, (a, b, c) in enumerate(rows, 2):
            out.update({f"精算!A{r}": a, f"精算!B{r}": b, f"精算!C{r}": c})
        return {**out, f"精算!A{n}": "小計", f"精算!C{n}": f"=SUM(C2:C{n - 1})", f"精算!A{n + 2}": "まとめ", f"精算!A{n + 3}": "交通費", f"精算!B{n + 3}": f"=C{n}", f"精算!A{n + 4}": "日当", f"精算!B{n + 4}": 3000,
                f"精算!A{n + 5}": "合計", f"精算!B{n + 5}": f"=SUM(B{n + 3}:B{n + 4})"}
    rows = [("1日", "東京-名古屋", 11000), ("2日", "名古屋-岐阜", 470)]
    write_book(cells(rows))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "精算!B9"]) == 0
    write_book(cells([*rows, ("3日", "横浜-鎌倉", 350)]))
    capsys.readouterr()
    code, out = h.main(["done", "1行足した"]), capsys.readouterr().out
    assert code == 0 and remembered() == ["精算!B10 = 14820"], out


@needs_office
def test_old_history_with_a_newer_book_is_noticed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    old = Path("history_pack.txt").read_bytes()
    for k in (11, 12):
        write_book({**bill(ITEMS), "明細!C2": k})
        assert h.main(["done", f"{k} にした"]) == 0
    new, book = Path("history_pack.txt").read_bytes(), Path("book.xlsx").read_bytes()
    for name, pack in (("古い", old), ("新しい", new)):
        (tmp_path / name).mkdir()
        monkeypatch.chdir(tmp_path / name)
        Path("book.xlsx").write_bytes(book)
        Path("history_pack.txt").write_bytes(pack)
        capsys.readouterr()
        assert h.main(["log"]) == 0
        assert ("このブックより古いかもしれない" in capsys.readouterr().out) == (name == "古い")


@needs_office
@pytest.mark.parametrize("cells", [["明細!D6"], ["明細!D6", "明細!D7"], ["明細!D7", "明細!D6"], ["明細!D8", "明細!D6", "明細!D7"]])
def test_ok_in_any_order_keeps_all_known_numbers(tmp_path, monkeypatch, capsys, cells):
    monkeypatch.chdir(tmp_path)
    write_book(with_extras(ITEMS))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D5", "明細!D6", "明細!D7"]) == 0
    write_book(with_extras([*ITEMS, ("新", 5, 50)], 0.2))
    assert h.main(["done", "1行足して率も変えた"]) == 1
    h.main(["ok", *cells])
    if h.Project(tmp_path).state.get("waiting"):
        assert h.main(["ok", *h.Project(tmp_path).state["waiting"]["cells"].split()]) == 0, capsys.readouterr().out
    assert remembered() == ["明細!D6 = 390", "明細!D7 = 78", "明細!D8 = 468"]


@needs_office
def test_words_like_newly_made_do_not_hide_losses(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    set_app("book.xlsx", "Microsoft Excel")
    for words in ("新しく作った", "月別集計シートを新規作成", "集計シートを新しく作った"):
        for x in [*Path(".").glob("history_*"), Path("spec.md"), Path("AGENTS.md")]:
            x.unlink(missing_ok=True)
        write_book(bill(ITEMS))
        set_app("book.xlsx", "Microsoft Excel")
        assert h.main(["brief", "x"]) == 0
        write_book({**bill(ITEMS), "明細!D3": 40, "集計!A1": "計", "集計!B1": "=明細!D5"})
        capsys.readouterr()
        assert h.main(["done", words]) == 1 and "失われた" in capsys.readouterr().out


def excel_colour_rule(path, formula="COUNTIF(祝日!$A$1:$A$2,A2)>0", target="A2:A4"):
    """別シートを見る条件付き書式を、Excel が書く形（拡張部分）で足す。"""
    import zipfile
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    ext = ('<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>'
           '<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="1" id="{0B3E6C1E-0000-4000-8000-000000000001}">'
           f'<xm:f>{formula.replace(">", "&gt;")}</xm:f><x14:dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></x14:dxf></x14:cfRule>'
           f'<xm:sqref>{target}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>')
    files["xl/worksheets/sheet1.xml"] = files["xl/worksheets/sheet1.xml"].replace(b"</worksheet>", ext.encode() + b"</worksheet>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            z.writestr(n, d)
    set_app(path, "Microsoft Excel")


@needs_office
def test_colour_rule_that_looks_at_another_sheet_is_kept(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**bill(ITEMS), "祝日!A1": "b", "祝日!A2": "z"})
    excel_colour_rule("book.xlsx")
    assert h.main(["brief", "x"]) == 0
    for k in (11, 12):
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"]["C2"] = k
        wb.save("book.xlsx")
        capsys.readouterr()
        assert h.main(["done", f"{k} にした"]) == 0, capsys.readouterr().out
        rules = [(str(x.sqref), r.formula, r.dxf.font.b, r.dxf.font.color.rgb, r.dxf.fill.bgColor.rgb) for x in openpyxl.load_workbook("book.xlsx")["明細"].conditional_formatting for r in x.rules]
        assert rules == [("A2:A4", ["COUNTIF(祝日!$A$1:$A$2,A2)>0"], True, "FF9C0006", "FFFFC7CE")]


def cached(path, results):
    """Excel が計算して保存したブックに見せる（式に計算結果を付ける）。"""
    import zipfile
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    names = openpyxl.load_workbook(path).sheetnames
    for ref, v in results.items():
        s, _, at = ref.partition("!")
        n = f"xl/worksheets/sheet{names.index(s) + 1}.xml"
        files[n], k = re.subn(rf'(<c r="{at}"[^>]*>.*?)<v ?/>|(<c r="{at}"[^>]*>.*?)<v></v>'.encode(), lambda m: (m[1] or m[2]) + f"<v>{v}</v>".encode(), files[n], count=1, flags=re.S)
        assert k == 1, ref
    files["xl/workbook.xml"] = re.sub(rb"<calcPr[^>]*/>", b'<calcPr calcId="191029"/>', files["xl/workbook.xml"])
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            z.writestr(n, d)
    set_app(path, "Microsoft Excel")


@needs_office
@pytest.mark.parametrize("note", [False, True])
def test_results_from_excel_survive_a_plain_save(tmp_path, monkeypatch, capsys, note):
    monkeypatch.chdir(tmp_path)

    def cells(code):
        return {"表!A1": "x", "表!B1": 100, "表!A2": "y", "表!B2": 200, "表!A3": "z", "表!B3": 300, "見積!A1": code, "見積!B1": "=_xlfn.XLOOKUP(A1,表!A1:A3,表!B1:B3)", "見積!B2": "=B1*2"}
    write_book(cells("x"))
    cached("book.xlsx", {"見積!B1": 100, "見積!B2": 200})
    assert h.main(["brief", "x"]) == 0
    openpyxl.load_workbook("book.xlsx").save("book.xlsx")      # 手順書のコードは、読んで保存してから ok や done を動かす
    assert h.main(["log"]) == 0 and h.main(["ok", "見積!B2"]) == 0, capsys.readouterr().err
    write_book({**cells("y"), **({"表!B4": "別途相談（3件）"} if note else {})})
    capsys.readouterr()
    assert h.main(["done", "品番を変えた"]) == 2
    assert "①" in capsys.readouterr().out and h.Project(tmp_path).version()["kind"] == h.WIP
    cached("book.xlsx", {"見積!B1": 200, "見積!B2": 400})      # 本人が Excel で上書き保存した
    assert h.main(["log"]) == 0
    openpyxl.load_workbook("book.xlsx").save("book.xlsx")
    capsys.readouterr()
    code = h.main(["done", "品番を変えた"])
    out = capsys.readouterr().out
    if code:
        assert code == 1 and h.main(["ok", *asked_cells(out)]) == 0, out
    assert remembered() == ["見積!B2 = 400"]


@needs_office
def test_new_book_with_numeric_table_headings_is_stopped(tmp_path, monkeypatch, capsys):
    from openpyxl.worksheet.table import Table
    monkeypatch.chdir(tmp_path)
    write_book({"表!A1": "店", "表!B1": 2024, "表!A2": "a", "表!B2": 1, "計!A1": "=SUM(表!B2:B2)"})
    wb = openpyxl.load_workbook("book.xlsx")
    wb["表"].add_table(Table(displayName="一覧", ref="A1:B2"))
    wb.save("book.xlsx")
    assert h.main(["brief", "作る"]) == 0 and h.main(["done", "新しく作った"]) == 1
    assert "見出しと列名が合っていない" in capsys.readouterr().out


@needs_office
def test_the_few_that_changed_differently_are_shown(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    kinds = ["食費", "日用", "交通"]
    base = {"表!A1": "名", "表!B1": "住所", "表!C1": "分類", **{f"表!A{r}": f"n{r}" for r in range(2, 62)}, **{f"表!B{r}": f"東京都{r}番" if r in (9, 33) else f"東京{r}番" for r in range(2, 62)}, "表!C2": "食費", "表!C12": "食費", "表!C40": "日用"}
    write_book(base)
    assert h.main(["brief", "x"]) == 0

    def lines(cells, message):
        write_book(cells)
        capsys.readouterr()
        assert h.main(["done", message]) == 0, capsys.readouterr().out
        return capsys.readouterr().out
    now = {**base, **{f"表!C{r}": kinds[(r - 2) % 3] for r in range(2, 62)}}
    out = lines(now, "分類の空きを埋めた")
    assert "もとの中身を書きつぶした: 表!C12「食費」→「日用」、表!C40「日用」→「交通」" in out and "diff 1 --all" in out, out
    now.update({f"表!B{r}": base[f"表!B{r}"].replace("東京", "東京都") for r in range(2, 62)})
    out = lines(now, "東京都に直した")
    assert "（2回かかった）: 表!B9「東京都9番」→「東京都都9番」、表!B33" in out, out
    rows = sorted(range(2, 62), key=lambda r: -r)
    out = lines({**{k: v for k, v in now.items() if k.endswith("1") and len(k) == 4}, **{f"表!{c}{r}": now[f"表!{c}{x}"] for r, x in enumerate(rows, 2) for c in "ABC"}}, "逆に並べた")
    assert "書きつぶした" not in out and "無くなった行" not in out and "ほとんどは" not in out, out


@needs_office
def test_row_lost_while_sorting_and_marks_left_behind(tmp_path, monkeypatch, capsys):
    from openpyxl.comments import Comment
    from openpyxl.styles import PatternFill
    monkeypatch.chdir(tmp_path)
    people = [(f"会員{k:02}", f"{k * 7 % 5}区", f"090-{k:04}") for k in range(1, 21)]

    def make_(rows, marks):
        write_book({"名簿!A1": "名", "名簿!B1": "地区", "名簿!C1": "電話", **{f"名簿!{c}{r}": v for r, x in enumerate(rows, 2) for c, v in zip("ABC", x)}})
        wb = openpyxl.load_workbook("book.xlsx")
        for r in marks:
            wb["名簿"][f"A{r}"].fill = PatternFill("solid", fgColor="FFFF00")
        if marks:
            wb["名簿"][f"A{marks[0]}"].comment = Comment("要連絡", "x")
        wb.save("book.xlsx")
    make_(people, [3, 8])
    assert h.main(["brief", "x"]) == 0
    order = sorted(people, key=lambda x: (x[1], x[0]))
    make_(order, [3, 8])
    capsys.readouterr()
    assert h.main(["done", "地区の順にした"]) == 0 and "色かメモが元の行の番地に残っている: 3 行" in capsys.readouterr().out
    assert h.main(["restore", "1"]) == 0
    make_(order, [order.index(people[1]) + 2, order.index(people[6]) + 2])
    capsys.readouterr()
    assert h.main(["done", "色も動かした"]) == 0 and "残っている" not in capsys.readouterr().out
    make_([*order[:18], order[19], order[19]], [])
    capsys.readouterr()
    assert h.main(["done", "写し間違えた", "--removed-ok", "メモは要らない"]) == 0
    out = capsys.readouterr().out
    assert f"無くなった行（もとの 20 行「{order[18][0]}・" in out and f"2つになった行（「{order[19][0]}・" in out, out


@needs_office
def test_look_lost_by_rebuilding_a_sheet(tmp_path, monkeypatch, capsys):
    from openpyxl.styles import PatternFill
    monkeypatch.chdir(tmp_path)

    def make_(hidden, dress=True):
        write_book({"表!A1": "名", "表!B1": "会費", "表!C1": "内情", "表!A2": "a", "表!B2": 1, "表!C2": 2})
        wb = openpyxl.load_workbook("book.xlsx")
        ws = wb["表"]
        if dress:
            for c in "ABC":
                ws[f"{c}1"].fill = PatternFill("solid", fgColor="DDDDDD")
                ws.column_dimensions[c].width = 20
            ws.freeze_panes = "A2"
        if hidden:
            ws.column_dimensions[hidden].hidden = True
        wb.save("book.xlsx")
    make_("C")
    assert h.main(["brief", "x"]) == 0
    make_("B")
    capsys.readouterr()
    assert h.main(["done", "直した"]) == 0 and "隠した列が、内情 から 会費 に変わった" in capsys.readouterr().out
    make_(None, dress=False)
    capsys.readouterr()
    assert h.main(["done", "作り直した"]) == 0
    out = capsys.readouterr().out
    assert all(x in out for x in ("色やメモ 3 セルが全部消えた", "枠の固定（A2）が消えた", "列の幅が全部もとに戻った")), out


@needs_office
def test_named_range_widened_with_the_rows_is_not_asked(tmp_path, monkeypatch, capsys):
    from openpyxl.workbook.defined_name import DefinedName
    monkeypatch.chdir(tmp_path)

    def make_(items):
        write_book({**bill(items), "控え!A1": "最大", "控え!B1": "=MAX(数量一覧)"})
        wb = openpyxl.load_workbook("book.xlsx")
        wb.defined_names["数量一覧"] = DefinedName("数量一覧", attr_text=f"明細!$D$2:$D${len(items) + 1}")
        wb.save("book.xlsx")
    items = [(f"p{k}", k, 10) for k in range(1, 8)]
    make_(items)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "明細!D9"]) == 0
    make_([*items, ("新", 1, 1)])
    capsys.readouterr()
    assert h.main(["done", "1行足した"]) == 0, capsys.readouterr().out


@needs_office
@pytest.mark.parametrize("charts", [0, 1, 2])
def test_shapes_survive_many_edits_in_a_row(tmp_path, monkeypatch, capsys, charts):
    from openpyxl.chart import BarChart, Reference
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    for k in range(charts):
        c = BarChart()
        c.add_data(Reference(wb["明細"], min_col=2 + k, min_row=1, max_row=4), titles_from_data=True)
        wb["明細"].add_chart(c, f"J{2 + k * 18}")
    wb.save("book.xlsx")
    add_shapes("book.xlsx", ["注意", "矢印", "印"])
    assert h.main(["brief", "x"]) == 0
    for k in range(11, 15):
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"]["C2"] = k
        wb.save("book.xlsx")
        capsys.readouterr()
        assert h.main(["done", f"{k} にした"]) == 0, capsys.readouterr().out
        assert h.parts(Path("book.xlsx"))["図形"] == 3
    import zipfile
    with zipfile.ZipFile("book.xlsx") as z:
        x = next(z.read(n).decode() for n in z.namelist() if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n))
    assert len(re.findall("a16:creationId", x)) == 3 and len(x) < 12000      # 直すたびに名前空間の宣言が増えない


@needs_office
def test_book_too_heavy_to_compute_here_has_a_way_out(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    write_book({**bill(ITEMS), "明細!C2": 11})
    monkeypatch.setattr(h, "values", lambda *a: (None, "LibreOffice の計算が 90 秒で終わらない。"))
    capsys.readouterr()
    assert h.main(["done", "価を直した"]) == 2
    out = capsys.readouterr().out
    assert "①" in out and "残すファイル" in out and "まだ、残る場所へ保存しない" not in out, out
    assert h.Project(tmp_path).version()["kind"] == h.WIP


@needs_office
def test_history_of_another_book_is_not_mixed(tmp_path, monkeypatch, capsys):
    packs = {}
    for name in ("甲", "乙"):
        (tmp_path / name).mkdir()
        monkeypatch.chdir(tmp_path / name)
        write_book(bill(ITEMS))
        Path("book.xlsx").rename(f"{name}.xlsx")
        assert h.main(["--book", f"{name}.xlsx", "brief", "x"]) == 0
        packs[name] = Path("history_pack.txt").read_bytes()
    monkeypatch.chdir(tmp_path / "甲")
    Path("乙.xlsx").write_bytes((tmp_path / "乙" / "乙.xlsx").read_bytes())
    Path("history_pack.txt").write_bytes(packs["乙"])
    capsys.readouterr()
    assert h.main(["--book", "乙.xlsx", "brief", "続き"]) == 1
    err = capsys.readouterr().err
    assert "別のブック" in err and "甲.xlsx" in err and "乙.xlsx" in err and "別のフォルダ" in err, err


@needs_office
def test_sparklines_follow_a_renamed_sheet(tmp_path, monkeypatch, capsys):
    import zipfile
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    with zipfile.ZipFile("book.xlsx") as z:
        files = {n: z.read(n) for n in z.namelist()}
    ext = ('<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
           "<x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>明細!B2:B4</xm:f><xm:sqref>F2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>")
    files["xl/worksheets/sheet1.xml"] = files["xl/worksheets/sheet1.xml"].replace(b"</worksheet>", ext.encode() + b"</worksheet>")
    with zipfile.ZipFile("book.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            z.writestr(n, d)
    set_app("book.xlsx", "Microsoft Excel")
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"].title = "明細 2月"
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "名前を変えた"]) == 0, capsys.readouterr().out
    with zipfile.ZipFile("book.xlsx") as z:
        assert "<xm:f>'明細 2月'!B2:B4</xm:f>" in z.read("xl/worksheets/sheet1.xml").decode()


@needs_office
def test_copied_month_sheet_without_its_lists_is_noticed(tmp_path, monkeypatch, capsys):
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    monkeypatch.chdir(tmp_path)

    def month(wb, name):
        ws = wb[name] if name in wb.sheetnames else wb.create_sheet(name)
        for r, x in enumerate((["品", "数"], ["a", 1], ["b", 2], ["c", 3]), 1):
            for k, v in enumerate(x, 1):
                ws.cell(r, k).value = v
        ws["A5"], ws["B5"] = "計", "=SUM(B2:B4)"
        return ws

    def dress(ws):
        dv = DataValidation(type="list", formula1='"a,b,c"')
        dv.add("A2:A4")
        ws.add_data_validation(dv)
        ws.conditional_formatting.add("B2:B4", CellIsRule(operator="greaterThan", formula=["2"], fill=PatternFill(bgColor="FF0000")))
    wb = openpyxl.Workbook()
    wb.active.title = "1月"
    dress(month(wb, "1月"))
    wb["1月"].freeze_panes, wb["1月"].print_area = "A2", "A1:B5"
    wb.save("book.xlsx")
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb.copy_worksheet(wb["1月"]).title = "2月"
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "2月を足した"]) == 0
    out = capsys.readouterr().out
    assert "足したシート「2月」に、同じ作りの「1月」にある入力規則・条件付き書式・枠の固定・印刷範囲が無い" in out, out
    dress(openpyxl.load_workbook("book.xlsx")["2月"])
    wb = openpyxl.load_workbook("book.xlsx")
    dress(wb["2月"])
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "付けた"]) == 0


@needs_office
def test_reason_is_true_when_only_the_sign_changed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cells = {"表!A1": "部", "表!B1": "予算", "表!C1": "実績", "表!D1": "差", **{f"表!A{r}": f"部{r}" for r in (2, 3, 4)}, **{f"表!B{r}": 100 for r in (2, 3, 4)}, "表!C2": 95, "表!C3": 98, "表!C4": 95,
             **{f"表!D{r}": f"=C{r}-B{r}" for r in (2, 3, 4)}, "表!A5": "合計", **{f"表!{c}5": f"=SUM({c}2:{c}4)" for c in "BCD"}}
    write_book(cells)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!C5", "表!D5"]) == 0
    write_book({**cells, "表!C2": 110})
    capsys.readouterr()
    assert h.main(["done", "実績を直した"]) == 1
    out = capsys.readouterr().out
    assert "表!D5（合計・差） -12 → 3。式は変えていないが、もとの値が変わって、符号か桁が変わった" in out and asked_cells(out) == ["表!D5"], out


@needs_office
@pytest.mark.parametrize("formula", ['=IF(C{r}>=B{r},"達成","未達")', "=RANK(C{r},C$2:C$4)"])
def test_judgement_column_needs_no_total(tmp_path, monkeypatch, capsys, formula):
    monkeypatch.chdir(tmp_path)
    cells = {"表!A1": "部", "表!B1": "予算", "表!C1": "実績", **{f"表!A{r}": f"部{r}" for r in (2, 3, 4)}, **{f"表!B{r}": 100 for r in (2, 3, 4)}, **{f"表!C{r}": 90 + r * 3 for r in (2, 3, 4)}, "表!A5": "合計", "表!B5": "=SUM(B2:B4)", "表!C5": "=SUM(C2:C4)"}
    write_book(cells)
    assert h.main(["brief", "x"]) == 0
    write_book({**cells, "表!D1": "判定", **{f"表!D{r}": formula.format(r=r) for r in (2, 3, 4)}})
    assert h.main(["done", "判定の列を足した"]) == 0, capsys.readouterr().out


def repack(path, change):
    """ブックの中の部品を直接書き換える。"""
    import zipfile
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    change(files)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, x in files.items():
            z.writestr(n, x)


def read_part(path, start):
    import zipfile
    with zipfile.ZipFile(path) as z:
        return z.read(next(n for n in z.namelist() if n.startswith(start))).decode()


@needs_office
def test_notes_keep_their_look(tmp_path, monkeypatch, capsys):
    from openpyxl.comments import Comment
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["A2"].comment = Comment("長い & 大事なメモ", "x")
    wb["明細"]["B3"].comment = Comment("小さいメモ", "x")
    wb.save("book.xlsx")

    def excel(files):      # Excel が書く形の、広げて常に出してあるメモ
        shape = lambda row, col, look, seen, id_: (f"<v:shape id=\"_x0000_s{id_}\" type=\"#_x0000_t202\" style='position:absolute;\n  margin-left:100pt;margin-top:20pt;{look};z-index:1'\n fillcolor=\"#ccffcc [42]\" o:insetmode=\"auto\">"
            f"<v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox><x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>\n    {col + 1}, 15, {row}, 10, {col + 5}, 15, {row + 9}, 4</x:Anchor>"
            f"<x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{col}</x:Column>{'<x:Visible/>' if seen else ''}</x:ClientData></v:shape>")
        files["xl/drawings/commentsDrawing1.vml"] = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shapetype id="_x0000_t202"/>'
            + shape(1, 0, "width:300pt;height:180.5pt", True, 1) + shape(2, 1, "width:108pt;height:59.25pt;visibility:hidden", False, 2) + "</xml>").encode()
        n = next(k for k in files if k.startswith("xl/comments/"))
        files[n] = files[n].replace("<text><t>長い &amp; 大事なメモ</t></text>".encode(), '<text><r><rPr><b/><sz val="9"/></rPr><t>長い &amp; </t></r><r><rPr><sz val="9"/></rPr><t>大事なメモ</t></r></text>'.encode())
    repack("book.xlsx", excel)
    set_app("book.xlsx", "Microsoft Excel")
    assert h.main(["brief", "x"]) == 0
    for k in (11, 12):      # 続けて直しても残る
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"]["C2"] = k
        wb.save("book.xlsx")
        capsys.readouterr()
        assert h.main(["done", f"{k} にした"]) == 0, capsys.readouterr().out
        assert "戻せなかった" not in capsys.readouterr().err
        box, text = read_part("book.xlsx", "xl/drawings/commentsDrawing"), read_part("book.xlsx", "xl/comments/")
        assert "width:300pt;height:180.5pt" in box and "visibility:visible" in box and box.count("Visible") == 1 and "1, 15, 1, 10, 5, 15, 10, 4" in box and box.count("#ccffcc") == 2, box
        assert "<b/>" in text and "<t>大事なメモ</t>" in text and "<t>小さいメモ</t>" in text, text
    wb = openpyxl.load_workbook("book.xlsx")      # メモを1行下のセルへ移す
    wb["明細"]["A2"].comment, wb["明細"]["A3"].comment = None, Comment("長い & 大事なメモ", "x")
    wb.save("book.xlsx")
    assert h.main(["done", "メモを移した"]) == 0, capsys.readouterr().out
    assert "1, 15, 2, 10, 5, 15, 11, 4" in (box := read_part("book.xlsx", "xl/drawings/commentsDrawing")) and "width:300pt" in box
    assert {c.coordinate: c.comment.text for r in openpyxl.load_workbook("book.xlsx")["明細"] for c in r if c.comment} == {"A3": "長い & 大事なメモ", "B3": "小さいメモ"}


@needs_office
def test_links_of_pictures_and_shapes_keep_their_target(tmp_path, monkeypatch, capsys):
    import struct
    import zlib
    Image = pytest.importorskip("PIL") and __import__("openpyxl.drawing.image", fromlist=["Image"]).Image
    monkeypatch.chdir(tmp_path)
    chunk = lambda t, d: struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d))
    Path("a.png").write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(b"\0\xff\0\0")) + chunk(b"IEND", b""))
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"].add_image(Image("a.png"), "J2")
    wb.save("book.xlsx")
    add_shapes("book.xlsx", ["目次へ"])
    rel, kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", b"xl/drawings/_rels/drawing1.xml.rels".decode()

    def link(files):
        x = files["xl/drawings/drawing1.xml"].decode()
        tag = lambda id_: f'<a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{rel}" r:id="{id_}"/>'
        x = re.sub(r'(<cNvPr [^>]*?) ?/>', lambda m: f"{m[1]}>{tag('rId8')}</cNvPr>", x, count=1)
        x = re.sub(r'(<xdr:cNvPr [^>]*>)', lambda m: m[1] + tag("rId9"), x, count=1)
        files["xl/drawings/drawing1.xml"] = x.encode()
        files[kind] = files[kind].replace(b"</Relationships>", f'<Relationship Id="rId8" Type="{rel}/hyperlink" Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/><Relationship Id="rId9" Type="{rel}/hyperlink" Target="#明細!A1"/></Relationships>'.encode())
    repack("book.xlsx", link)
    assert h.main(["brief", "x"]) == 0
    for k in (11, 12, 13):
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"]["C2"] = k
        wb.save("book.xlsx")
        capsys.readouterr()
        assert h.main(["done", f"{k} にした"]) == 0, capsys.readouterr().out
        x, r = read_part("book.xlsx", "xl/drawings/drawing1.xml"), read_part("book.xlsx", kind)
        to = dict(re.findall(r'Id="(link\d+)"[^>]*Target="([^"]*)"', r))
        assert sorted(to.values()) == ["#明細!A1", "https://example.com/?a=1&amp;b=2"] and sorted(re.findall(r'hlinkClick[^>]*r:id="([^"]*)"', x)) == sorted(to), (x, r)


@needs_office
def test_threaded_comments_and_smartart_are_asked_about(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    repack("book.xlsx", lambda f: f.update({"xl/threadedComments/threadedComment1.xml": b"<x/>", "xl/diagrams/data1.xml": b"<x/>"}))
    set_app("book.xlsx", "Microsoft Excel")
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["C2"] = 11
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "直した"]) == 1
    out = capsys.readouterr().out
    assert "会話型のコメント 1→0（返信のつながりは、ここでは残せない" in out and "SmartArt 1→0（" in out, out
    assert h.main(["done", "直した", "--removed-ok", "無くなってよい"]) == 0


@needs_office
def test_every_note_can_be_read_after_saving(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    cols = "BCDEF"
    base = {"表!A1": "名", **{f"表!{c}1": f"欄{c}" for c in cols}, **{f"表!A{r}": f"n{r}" for r in range(2, 42)}, **{f"表!{c}{r}": f"{c}社{r}" for c in cols for r in range(2, 42)}}
    write_book(base)
    assert h.main(["brief", "x"]) == 0
    now = {**base, **{f"表!{c}{r}": f"{c}会社{r}" for c in cols for r in range(2, 42)}}
    for c in cols:      # どの列にも、大勢と違う変わり方が4種類
        now |= {f"表!{c}5": "×", f"表!{c}6": f"{c}社6様", f"表!{c}7": f"新{c}社7", f"表!{c}8": 8}
    write_book(now)
    capsys.readouterr()
    assert h.main(["done", "そろえた"]) == 0
    out = capsys.readouterr().out
    name = re.search(r"全文は (\S+results\.txt)", out)[1]
    text = Path(name).read_text(encoding="utf-8")
    assert all(f"表!{c}{r}「" in text for c in cols for r in (5, 6, 7, 8)), text
    assert "check で" not in out


def spend(values, total=None, at=None):
    n = len(values) + 2
    return {"経費!A1": "日", "経費!B1": "科目", "経費!C1": "数量", **{f"経費!A{r}": f"4月{r}日" for r in range(2, n)}, **{f"経費!B{r}": ["交通", "通信", "食費"][r % 3] for r in range(2, n)}, **{f"経費!C{r}": v for r, v in enumerate(values, 2)},
            f"経費!A{at or n}": "計", f"経費!C{at or n}": total or f"=SUM(C2:C{n - 1})"}


SPENT = [1200, 540, 3300, 800, 1500, 960, 2100, 430, 700, 1250]


@needs_office
@pytest.mark.parametrize("known", [True, False])
@pytest.mark.parametrize("more", [1, 3])
def test_total_slid_past_the_first_rows_is_asked(tmp_path, monkeypatch, capsys, more, known):
    monkeypatch.chdir(tmp_path)
    write_book(spend(SPENT))
    assert h.main(["brief", "x"]) == 0 and (not known or h.main(["ok", "経費!C12"]) == 0)
    now = SPENT + [880] * more
    write_book(spend(now, f"=SUM(C{2 + more}:C{11 + more})"))
    capsys.readouterr()
    assert h.main(["done", "足した"]) == 1
    assert f"経費!C2:C11 から 経費!C{2 + more}:C{11 + more} にずれて、前から入っていた 経費!C2" in (out := capsys.readouterr().out) and "「1200」が外れた" in out, out
    write_book(spend(now))
    assert h.main(["done", "足した"]) == 0, capsys.readouterr().out


@needs_office
def test_total_slid_sideways_is_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def wide(months, first):
        last = openpyxl.utils.get_column_letter(len(months) + 1)
        total = openpyxl.utils.get_column_letter(len(months) + 2)
        return {"表!A1": "科目", f"表!{total}1": "計", **{f"表!{openpyxl.utils.get_column_letter(k)}1": f"{m}月" for k, m in enumerate(months, 2)},
                **{f"表!A{r}": n for r, n in enumerate(["家", "電気", "通信"], 2)}, **{f"表!{openpyxl.utils.get_column_letter(k)}{r}": r * 1000 + m * 10 for k, m in enumerate(months, 2) for r in (2, 3, 4)},
                **{f"表!{total}{r}": f"=SUM({first}{r}:{last}{r})" for r in (2, 3, 4)}}
    write_book(wide(range(4, 10), "B"))
    assert h.main(["brief", "x"]) == 0
    write_book(wide(range(4, 11), "C"))
    capsys.readouterr()
    assert h.main(["done", "10月を足した"]) == 1 and "表!I2、表!I3、表!I4" in (out := capsys.readouterr().out) and out.count("前から入っていた 表!B2") == 1 and asked_cells(out) == ["表!I2"], out
    write_book(wide(range(4, 11), "B"))
    assert h.main(["done", "10月を足した"]) == 0, capsys.readouterr().out


@needs_office
def test_total_sorted_away_from_its_rows_is_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    people = [("鈴木", 90), ("青木", 82), ("田中", 77), ("伊藤", 95), ("山本", 68)]

    def make_(rows):
        write_book({"表!A1": "名", "表!B1": "点", **{f"表!A{r}": n for r, (n, _) in enumerate(rows, 2)}, **{f"表!B{r}": v if v != "計" else f"=SUM(B{r - 5}:B{r - 1})" if r >= 7 else f"=SUM(B{r + 1}:B{r + 5})" for r, (_, v) in enumerate(rows, 2)}})
    make_([*people, ("合計", "計")])
    assert h.main(["brief", "x"]) == 0
    write_book({"表!A1": "名", "表!B1": "点", **{f"表!A{r}": n for r, (n, _) in enumerate([*people, ("予備", 0), ("予備2", 0)], 2)}, **{f"表!B{r}": v for r, (_, v) in enumerate([*people, ("予備", 0), ("予備2", 0)], 2)}, "表!A9": "合計", "表!B9": "=SUM(B4:B8)"})
    capsys.readouterr()
    assert h.main(["done", "予備を足した"]) == 1 and "前から入っていた 表!B2" in (out := capsys.readouterr().out), out


@needs_office
def test_rows_moved_with_the_total_and_rolling_window_are_not_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {**spend(SPENT), "経費!A14": "直近3件", "経費!C14": "=SUM(C9:C11)"}
    write_book(base)
    assert h.main(["brief", "x"]) == 0
    now = {**spend(SPENT + [880]), "経費!A15": "直近3件", "経費!C15": "=SUM(C10:C12)"}      # 直近は、わざとずらす
    write_book(now)
    capsys.readouterr()
    assert h.main(["done", "足した"]) == 0, capsys.readouterr().out
    shift = {(k if int(re.search(r"\d+$", k)[0]) < 1 else re.sub(r"\d+$", lambda m: str(int(m[0]) + 2), k)): (re.sub(r"(C)(\d+)", lambda m: f"C{int(m[2]) + 2}", v) if isinstance(v, str) and v.startswith("=") else v) for k, v in now.items()}
    write_book({**shift, "経費!A1": "4月の経費"})      # 表ごと2行下へ
    assert h.main(["done", "題を足した"]) == 0, capsys.readouterr().out


@needs_office
def test_copied_sheet_with_an_empty_first_cell_is_not_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    month = lambda s: {f"{s}!A1": "月", f"{s}!B1": "数", f"{s}!C1": "前月差", **{f"{s}!A{r}": f"{r}月" for r in range(2, 8)}, **{f"{s}!B{r}": r * 7 for r in range(2, 8)}, **{f"{s}!C{r}": f"=B{r}-B{r - 1}" for r in range(3, 8)}}
    write_book(month("月別"))
    assert h.main(["brief", "x"]) == 0
    write_book({**month("月別"), **month("控え")})
    assert h.main(["done", "写した"]) == 0, capsys.readouterr().out


@needs_office
def test_totals_side_by_side_are_not_mixed_up_when_columns_are_added(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def stock(gap):      # 品目の表。gap: 発注点の前に足した列の数
        c = dict(zip("PDEFGH", "CDEFGH" if not gap else "DEFGHI"))
        out = {"表!A1": "番号", "表!B1": "品", f"表!{c['P']}1": "発注点", f"表!{c['D']}1": "初期", f"表!{c['E']}1": "入庫", f"表!{c['F']}1": "出庫", f"表!{c['G']}1": "在庫", f"表!{c['H']}1": "判定", "表!A7": "計",
               **{f"表!{c[k]}7": f"=SUM({c[k]}2:{c[k]}6)" for k in "DEFG"}, f"表!{c['H']}7": f'=COUNTIF({c["H"]}2:{c["H"]}6,"発注")'}
        for r in range(2, 7):
            out |= {f"表!A{r}": f"T-{r}", f"表!B{r}": f"品{r}", f"表!{c['P']}{r}": 30 + r, f"表!{c['D']}{r}": r * 100, f"表!{c['E']}{r}": f"=SUMIF(動き!A2:A9,A{r},動き!B2:B9)", f"表!{c['F']}{r}": f"=SUMIF(動き!A2:A9,A{r},動き!C2:C9)",
                    f"表!{c['G']}{r}": f"={c['D']}{r}+{c['E']}{r}-{c['F']}{r}", f"表!{c['H']}{r}": f'=IF({c["G"]}{r}<{c["P"]}{r},"発注","")'}
        if gap:
            out |= {"表!C1": "棚", **{f"表!C{r}": f"棚{r}" for r in range(2, 7)}}
        return out | {"動き!A1": "番号", "動き!B1": "入", "動き!C1": "出", **{f"動き!A{r}": f"T-{r % 5 + 2}" for r in range(2, 10)}, **{f"動き!B{r}": r for r in range(2, 10)}, **{f"動き!C{r}": r % 3 for r in range(2, 10)}}
    write_book(stock(0))
    assert h.main(["brief", "x"]) == 0
    write_book(stock(1))
    capsys.readouterr()
    assert h.main(["done", "棚の列を足した"]) == 0, capsys.readouterr().out


PEOPLE = [("青木", "aoki@example.com"), ("石田", "ishida@example.com"), ("上野", "ueno@example.com"), ("江口", "eguchi@example.com")]


def members(rows=PEOPLE, links=True):
    write_book({"名簿!A1": "名", "名簿!B1": "メール", **{f"名簿!A{r}": n for r, (n, _) in enumerate(rows, 2)}, **{f"名簿!B{r}": m for r, (_, m) in enumerate(rows, 2)}})
    if links:
        wb = openpyxl.load_workbook("book.xlsx")
        for r, (_, m) in enumerate(rows, 2):
            wb["名簿"][f"B{r}"].hyperlink = f"mailto:{m}"
        wb.save("book.xlsx")


def link_map():
    return {c.value: c.hyperlink.target for r in openpyxl.load_workbook("book.xlsx")["名簿"] for c in r if c.hyperlink}


@needs_office
def test_links_move_with_inserted_and_deleted_rows(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    members()
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["名簿"].insert_rows(3)
    wb["名簿"]["A3"], wb["名簿"]["B3"] = "新井", "arai@example.com"
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "1人足した"]) == 0 and "リンクが" not in (out := capsys.readouterr().out), out
    assert link_map() == {m: f"mailto:{m}" for _, m in PEOPLE}
    wb = openpyxl.load_workbook("book.xlsx")
    wb["名簿"].delete_rows(2)
    wb.save("book.xlsx")
    h.main(["done", "1人消した"])
    assert link_map() == {m: f"mailto:{m}" for _, m in PEOPLE[1:]}


@needs_office
def test_links_left_behind_are_noticed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    members()
    assert h.main(["brief", "x"]) == 0

    def edit(message, change):
        wb = openpyxl.load_workbook("book.xlsx")
        change(wb["名簿"])
        wb.save("book.xlsx")
        capsys.readouterr()
        h.main(["done", message])
        return capsys.readouterr().out

    def rows(ws, people):
        for r, (n, m) in enumerate(people, 2):
            ws[f"A{r}"], ws[f"B{r}"] = n, m
    out = edit("逆に並べた", lambda ws: rows(ws, PEOPLE[::-1]))
    assert "リンクが、別の行の行き先になっている: 名簿!B2" in out and "→ mailto:aoki@example.com" in out, out
    assert h.main(["restore", "1"]) == 0
    out = edit("石田の宛先を直した", lambda ws: ws.__setitem__("B3", "ishida2@example.com"))
    assert "文字は変えたのに、リンクの行き先が前のまま: 名簿!B3" in out, out
    members(links=False)
    capsys.readouterr()
    h.main(["done", "作り直した"])
    assert "リンクが無くなった: 名簿!B2" in (out := capsys.readouterr().out), out


@needs_office
def test_hidden_row_that_became_visible_is_noticed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def make_(items, hide):
        write_book(bill(items))
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"].row_dimensions[hide].hidden = True
        wb.save("book.xlsx")
    items = [(f"品{k}", k, 10) for k in range(1, 6)]
    make_(items, 5)
    assert h.main(["brief", "x"]) == 0
    make_([items[0], ("新", 1, 1), *items[1:]], 5)
    capsys.readouterr()
    assert h.main(["done", "足した"]) == 0
    assert "隠していた行「品4」が、見えるようになった（代わりに「品3」が隠れた）" in (out := capsys.readouterr().out), out
    make_([items[0], ("新", 1, 1), *items[1:]], 6)
    capsys.readouterr()
    assert h.main(["done", "隠し直した"]) == 0


@needs_office
def test_untouched_formula_that_only_fails_here_does_not_stop_other_edits(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**bill(ITEMS), "控え!A1": "端末の値", "控え!B1": "=MYADDIN(1)", "控え!A2": "倍", "控え!B2": "=B1*2"})
    real = h.values
    monkeypatch.setattr(h, "values", lambda *a, **k: ((lambda v, how: ({**v, ("控え", 1, 2): 7, ("控え", 2, 2): 14}, how) if v else (v, how))(*real(*a, **k))))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "控え!B2"]) == 0
    monkeypatch.setattr(h, "values", real)
    write_book({**bill(ITEMS), "控え!A1": "端末の値", "控え!B1": "=MYADDIN(1)", "控え!A2": "倍", "控え!B2": "=B1*2", "明細!A1": "品名"})
    capsys.readouterr()
    assert h.main(["done", "見出しを直した"]) == 0, capsys.readouterr().out
    assert "ここではエラーになるが、直しの影響を受けない式 2 個" in capsys.readouterr().out


@needs_office
def test_merging_cells_with_borders_can_be_saved(tmp_path, monkeypatch, capsys):
    from openpyxl.styles import Border, Side
    monkeypatch.chdir(tmp_path)
    members()
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb["名簿"]
    ws["D1"] = "題"
    for c in "DEF":
        ws[f"{c}1"].border = Border(bottom=Side(style="thin"))
    ws.merge_cells("D1:F1")
    wb.save("book.xlsx")
    assert h.main(["done", "題を足して結合した"]) == 0, capsys.readouterr().out
    assert link_map() == {m: f"mailto:{m}" for _, m in PEOPLE}


@needs_office
def test_column_left_out_of_a_sort_is_asked_even_when_names_repeat(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    shops, who = ["東", "西", "南"], ["佐藤", "鈴木", "高橋", "田中"]
    lines = [(f"2026-04-{k:02}", shops[k * 2 % 3], k * 3 % 11 + 1, 100 + k % 4 * 10, who[k * 5 % 4 if k % 3 else k % 2]) for k in range(1, 13)]

    def make_(rows, people):
        write_book({**{f"表!{c}1": v for c, v in zip("ABCDEF", ["日付", "店", "数量", "値", "計", "担当"])}, **{f"表!{c}{r}": v for r, x in enumerate(rows, 2) for c, v in zip("ABCD", x)},
                    **{f"表!E{r}": f"=C{r}*D{r}" for r in range(2, 14)}, **{f"表!F{r}": x for r, x in enumerate(people, 2)}, "表!A14": "計", "表!E14": "=SUM(E2:E13)"})
    make_(lines, [x[4] for x in lines])
    assert h.main(["brief", "x"]) == 0
    order = sorted(lines, key=lambda x: x[1])
    make_(order, [x[4] for x in lines])
    capsys.readouterr()
    assert h.main(["done", "店の順にした"]) == 1 and "F 列（担当）は元の順のまま" in (out := capsys.readouterr().out), out
    make_(order, [x[4] for x in order])
    assert h.main(["done", "店の順にした"]) == 0, capsys.readouterr().out


@needs_office
@pytest.mark.parametrize("kind", ["印刷範囲", "テーブル"])
def test_new_column_outside_the_print_area_or_table_is_noticed(tmp_path, monkeypatch, capsys, kind):
    from openpyxl.worksheet.table import Table
    monkeypatch.chdir(tmp_path)

    def make_(wide, last):
        write_book({**{f"表!{c}{r}": v for r, x in enumerate([["品", "数", "値"], ["a", 1, 10], ["b", 2, 20], ["c", 3, 30]], 1) for c, v in zip("ABC", x)}, **({"表!D1": "割増", **{f"表!D{r}": f"=C{r}*0.1" for r in (2, 3, 4)}} if wide else {})})
        wb = openpyxl.load_workbook("book.xlsx")
        if kind == "印刷範囲":
            wb["表"].print_area = f"A1:{last}4"
        else:
            wb["表"].add_table(Table(displayName="一覧", ref=f"A1:{last}4"))
        wb.save("book.xlsx")
    make_(False, "C")
    assert h.main(["brief", "x"]) == 0
    make_(True, "C")
    capsys.readouterr()
    assert h.main(["done", "割増の列を足した"]) == 0
    assert f"足した行や列に、範囲が届いていない: {kind} 表!A1:C4" in (out := capsys.readouterr().out), out
    make_(True, "D")
    capsys.readouterr()
    assert h.main(["done", "範囲も広げた"]) == 0 and "届いていない" not in capsys.readouterr().out


@needs_office
def test_source_column_removed_is_not_taken_for_a_move(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def make_(cut):
        c = dict(zip("DE", "CD" if cut else "DE"))
        rows = [(f"r{k}", "東西"[k % 2], k, k * 7) for k in range(2, 10)]
        write_book({"明細!A1": "番", "明細!B1": "店", **({} if cut else {"明細!C1": "メモ", **{f"明細!C{r}": f"m{r}" for r in range(2, 10)}}), f"明細!{c['D']}1": "数", f"明細!{c['E']}1": "額",
                    **{f"明細!{k}{r}": v for r, x in enumerate(rows, 2) for k, v in zip(("A", "B", c["D"], c["E"]), x)},
                    "集計!A1": "店", "集計!B1": "数", "集計!C1": "額", "集計!D1": "平均", "集計!A2": "東", "集計!A3": "西",
                    **{f"集計!{to}{r}": f"=SUMIF(明細!B2:B9,A{r},明細!{c[k]}2:{c[k]}9)" for r in (2, 3) for to, k in (("B", "D"), ("C", "E"))}, **{f"集計!D{r}": f"=C{r}/B{r}" for r in (2, 3)}})
    make_(False)
    assert h.main(["brief", "x"]) == 0
    make_(True)
    capsys.readouterr()
    assert h.main(["done", "メモの列を消した"]) == 0, capsys.readouterr().out


@needs_office
@pytest.mark.parametrize("unit", [1, datetime.timedelta(seconds=1)])
def test_count_of_text_results_is_updated_without_asking(tmp_path, monkeypatch, capsys, unit):
    monkeypatch.chdir(tmp_path)
    base = {"表!A1": "名", "表!B1": "記録", "表!C1": "目標", "表!D1": "判定", **{f"表!A{r}": f"n{r}" for r in range(2, 12)}, **{f"表!B{r}": r * 10 * unit for r in range(2, 12)}, **{f"表!C{r}": 75 * unit for r in range(2, 12)},
            **{f"表!D{r}": f'=IF(B{r}<=C{r},"達成","まだ")' for r in range(2, 12)}, "表!A12": "達成の数", "表!D12": '=COUNTIF(D2:D11,"達成")'}
    write_book(base)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!D12"]) == 0
    write_book({**base, **{f"表!C{r}": 55 * unit for r in range(2, 12)}})
    capsys.readouterr()
    assert h.main(["done", "目標を変えた"]) == 0, capsys.readouterr().out


@needs_office
def test_known_number_behind_a_new_function_stays_true_with_today(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {**bill(ITEMS), "計!A1": "引いた値", "計!B1": "=IFERROR(_xlfn.XLOOKUP(20,明細!C2:C4,明細!B2:B4),0)", "計!A2": "今日", "計!B2": "=TODAY()"}
    real = h.values
    monkeypatch.setattr(h, "values", lambda *a, **k: ((lambda v, how: ({**v, ("計", 1, 2): 605}, how) if v else (v, how))(*real(*a, **k))))      # Excel が計算して保存したブックの代わり
    write_book(base)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "計!B1"]) == 0
    monkeypatch.setattr(h, "values", real)
    for k in (1, 2, 3):
        write_book({**base, "計!A5": f"メモ{k}"})
        capsys.readouterr()
        assert h.main(["done", f"メモ{k}"]) == 0, capsys.readouterr().out
        out = capsys.readouterr().out
        assert "605（変わらない）" in out, out
    assert h.main(["restore", "3"]) == 0      # 戻しても、そのあとも、値は同じ
    book = openpyxl.load_workbook("book.xlsx")
    book["計"]["A6"] = "メモ"
    book.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "戻したあとの直し"]) == 0 and "605（変わらない）" in (out := capsys.readouterr().out), out


def by_month(kind, order=None):
    """月（日付・年・番号）ごとの表。合計の行は無い。"""
    a, b = [812, 455, 690, 530, 775, 610, 890, 480, 720, 655, 840, 500], [540, 330, 410, 380, 470, 450, 560, 350, 430, 480, 520, 390]
    key = {"日付": lambda k: datetime.datetime(2025 + (k > 8), (k + 3) % 12 + 1, 1), "年": lambda k: 2010 + k, "番号": lambda k: k + 1}[kind]
    rows = [(key(k), a[k], b[k]) for k in range(12)]
    return {"表!A1": kind, "表!B1": "入", "表!C1": "出", "表!D1": "差", **{f"表!{c}{r}": v for r, x in enumerate([rows[k] for k in order or range(12)], 2) for c, v in zip("ABC", x)}, **{f"表!D{r}": f"=B{r}-C{r}" for r in range(2, 14)}}


@needs_office
@pytest.mark.parametrize("kind", ["日付", "年", "番号"])
def test_rows_named_by_date_or_year_are_followed(tmp_path, monkeypatch, capsys, kind):
    monkeypatch.chdir(tmp_path)
    write_book(by_month(kind))
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!D2", "表!D3", "表!D4", "表!D5", "表!D6"]) == 0
    known = lambda: {t.split(" = ")[0]: float(t.split(" = ")[1]) for i in h.read_spec(Path("."))[1] for t in i.tests}
    assert known() == {"表!D2": 272, "表!D3": 125, "表!D4": 280, "表!D5": 150, "表!D6": 305}
    write_book(by_month(kind, range(11, -1, -1)))      # 新しいものを上に
    capsys.readouterr()
    assert h.main(["done", "新しい順にした"]) == 0, capsys.readouterr().out
    out = capsys.readouterr().out
    assert known() == {"表!D13": 272, "表!D12": 125, "表!D11": 280, "表!D10": 150, "表!D9": 305} and out.count("（変わらない）") == 5 and {"日付": "2025-04", "年": "2010", "番号": "（1・差）"}[kind] in out, out
    order = sorted(range(12), key=lambda k: k * 7 % 12)      # 順がばらばら
    write_book(by_month(kind, order))
    capsys.readouterr()
    assert h.main(["done", "別の順にした"]) == 0, capsys.readouterr().out
    assert known() == {f"表!D{order.index(k) + 2}": v for k, v in enumerate((272, 125, 280, 150, 305))}


@needs_office
def test_amounts_at_the_left_edge_are_not_names(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {"表!A1": "数", "表!B1": "値", "表!C1": "計", **{f"表!A{r}": v for r, v in enumerate((120, 45, 300, 81), 2)}, **{f"表!B{r}": r * 3 for r in range(2, 6)}, **{f"表!C{r}": f"=A{r}*B{r}" for r in range(2, 6)}}
    write_book(base)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "表!C3"]) == 0
    write_book({**base, "表!A3": 50})
    assert h.main(["done", "数を直した"]) == 0, capsys.readouterr().out


@needs_office
def test_month_sheet_swapped_for_a_new_one_is_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    month = lambda m: {f"{m}月!A1": "日", f"{m}月!B1": "数", **{f"{m}月!A{r}": datetime.date(2026, m, r) for r in range(2, 10)}, **{f"{m}月!B{r}": m * 100 + r * r for r in range(2, 10)}, f"{m}月!A10": "計", f"{m}月!B10": "=SUM(B2:B9)"}
    write_book({**month(9), **month(10), **month(11)})
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "9月!B10", "11月!B10"]) == 0
    write_book({**month(10), **month(11), **month(12)})
    capsys.readouterr()
    assert h.main(["done", "9月を消して12月を足した"]) == 1
    out = capsys.readouterr().out
    assert "シート「9月」が無くなり「12月」が増えた" in out and "12月!B10" in out and "聞かずに覚え直した" not in out, out


@needs_office
def test_changed_known_numbers_come_first(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {"表!A1": "名", "表!B1": "数", "表!C1": "倍", **{f"表!A{r}": f"n{r}" for r in range(2, 18)}, **{f"表!B{r}": r * 5 for r in range(2, 18)}, **{f"表!C{r}": f"=B{r}*2" for r in range(2, 18)}}
    write_book(base)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", *(f"表!C{r}" for r in range(2, 18))]) == 0
    write_book({**base, "表!B17": 90})
    capsys.readouterr()
    assert h.main(["done", "直した"]) == 0
    assert "表!C17（n17・倍）: 170 → 180（" in (out := capsys.readouterr().out) and "ほか 4 個" in out, out


def grouped_columns(path):
    """Excel が書く形の、まとめた列の定義を付ける。"""
    cols = b'<cols><col min="2" max="5" width="20" customWidth="1"/><col min="6" max="7" width="9" hidden="1" customWidth="1"/><col min="8" max="16384" width="5" customWidth="1"/></cols><sheetData>'
    repack(path, lambda f: f.update({"xl/worksheets/sheet1.xml": re.sub(rb"<cols>.*?</cols>", b"", f["xl/worksheets/sheet1.xml"]).replace(b"<sheetData>", cols)}))


def column_map(path):
    """列 → (幅, 隠すか)。重なっていれば落ちる。"""
    out = {}
    for m in re.findall(r"<col [^>]*>", read_part(path, "xl/worksheets/sheet1.xml")):
        x = dict(re.findall(r'(\w+)="([^"]*)"', m))
        for k in range(int(x["min"]), int(x["max"]) + 1):
            assert k not in out, m
            out[k] = (float(x["width"]), x.get("hidden") == "1")
    return out


@needs_office
def test_column_widths_do_not_overlap_after_an_edit(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    grouped_columns("book.xlsx")
    set_app("book.xlsx", "Microsoft Excel")
    assert h.main(["brief", "x"]) == 0
    want = {**{k: (20, False) for k in range(2, 6)}, 6: (9, True), 7: (9, True), **{k: (5, False) for k in range(8, 16385)}}
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb["明細"]
    assert [ws.column_dimensions[c].width for c in "BDEH"] == [20, 20, 20, 5]
    ws["A6"] = "メモ"
    wb.save("book.xlsx")
    assert column_map("book.xlsx") == want
    ws.column_dimensions["D"].width, ws.column_dimensions["G"].hidden, ws.column_dimensions["Z"].width = 15, False, 30
    assert ws.column_dimensions["AB"].width      # 読んだだけ
    wb.save("book.xlsx")
    assert column_map("book.xlsx") == {**want, 4: (15, False), 7: (9, False), 26: (30, False)}
    capsys.readouterr()
    assert h.main(["done", "幅を直した"]) == 0, capsys.readouterr().out


@needs_office
def test_locked_book_is_not_called_broken(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    Path("book.xlsx").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"0" * 5000)
    for a in (["brief", "x"], ["done", "x"], ["restore", "1"]):
        capsys.readouterr()
        assert h.main(a) == 1
        assert "保護を外して" in (err := capsys.readouterr().err) and "restore はしない" in err, err
    assert Path("book.xlsx").stat().st_size == 5008


@needs_office
def test_copy_made_before_restore_stays_in_the_pack(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    write_book({**bill(ITEMS), "明細!A9": "本人の入力"})
    assert h.main(["restore", "1"]) == 0
    n = next(v["n"] for v in h.Project(tmp_path).state["versions"] if "戻す前の控え" in v["message"])
    for k in range(4):
        write_book({**bill(ITEMS), "明細!A8": f"直し{k}"})
        assert h.main(["done", f"直し{k}"]) == 0
    new = tmp_path / "新"
    new.mkdir()
    for x in ("book.xlsx", "history_pack.txt"):
        shutil.copy(x, new)
    monkeypatch.chdir(new)
    assert h.main(["restore", str(n)]) == 0 and openpyxl.load_workbook("book.xlsx")["明細"]["A9"].value == "本人の入力"


@needs_office
@pytest.mark.parametrize("hit", ["得意先", "日付", "空"])
def test_cells_changed_by_accident_in_another_column_are_shown(tmp_path, monkeypatch, capsys, hit):
    monkeypatch.chdir(tmp_path)
    shops = ["東京", "大阪", "福岡"]
    base = {**{f"受注!{c}1": v for c, v in zip("ABCDE", ["日付", "得意先", "支店", "数量", "備考"])}, **{f"受注!A{r}": datetime.date(2026, 4, r % 28 + 1) for r in range(2, 30)}, **{f"受注!B{r}": f"{'東京' if r == 21 else '第' + str(r)}商事" for r in range(2, 30)},
            **{f"受注!C{r}": shops[r % 3] for r in range(2, 30)}, **{f"受注!D{r}": r for r in range(2, 30)}, "受注!A30": "計", "受注!D30": "=SUM(D2:D29)"}
    write_book(base)
    assert h.main(["brief", "x"]) == 0
    if hit == "得意先":
        now = {k: v.replace("東京", "関東") if isinstance(v, str) else v for k, v in base.items()}
        want = "受注!B21"
    else:
        now = {**base, **{f"受注!E{r}": f"確認{r}" for r in range(2, 30)}, **({"受注!A17": datetime.date(2026, 5, 9)} if hit == "日付" else {"受注!C17": None})}
        want = "受注!A17" if hit == "日付" else "受注!C17"
    write_book({k: v for k, v in now.items() if v is not None})
    capsys.readouterr()
    assert h.main(["done", "まとめて直した"]) == 0, capsys.readouterr().out
    out = capsys.readouterr().out
    assert f"  {want}" in out and "同じ列に、同じ変わり方がほか" in out and "diff 1 --all" in out, out


@needs_office
def test_look_lost_all_at_once_is_noticed(tmp_path, monkeypatch, capsys):
    from openpyxl.styles import Border, Font, Side
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb["明細"]
    for c in "ABCD":
        ws[f"{c}1"].font = Font(bold=True)
        ws[f"{c}2"].font = Font(color="FFFF0000")
        ws[f"{c}3"].border = Border(bottom=Side(style="thin"))
    ws.page_setup.orientation = "landscape"
    ws.column_dimensions["B"].width, ws.column_dimensions["D"].width = 30, 4
    wb.save("book.xlsx")
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb["明細"]
    for r in ws.iter_rows():
        for c in r:
            c.font, c.border = Font(name="メイリオ", size=10), Border()
    ws.page_setup.orientation = None
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "字体をそろえた"]) == 0
    out = capsys.readouterr().out
    assert all(x in out for x in ("太字のセルが 4→0", "色の付いた文字のセルが 4→0", "罫線のセルが 4→0", "印刷の設定")), out


@needs_office
def test_column_widths_left_at_the_old_place_are_noticed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def make_(gap, widths):
        cols = list("ABCDE") if not gap else list("ABDEF")
        write_book({**{f"表!{c}1": v for c, v in zip(cols, ["名", "住所", "電話", "数", "備考"])}, **{f"表!{c}{r}": v for r in range(2, 6) for c, v in zip(cols, [f"n{r}", f"住所{r}", f"0{r}-1", r * 9, f"b{r}"])}, **({"表!C1": "区分", **{f"表!C{r}": f"k{r}" for r in range(2, 6)}} if gap else {})})
        wb = openpyxl.load_workbook("book.xlsx")
        for c, w in widths.items():
            wb["表"].column_dimensions[c].width = w
        wb.save("book.xlsx")
    make_(False, {"B": 30, "C": 14, "E": 40})
    assert h.main(["brief", "x"]) == 0
    make_(True, {"B": 30, "C": 14, "E": 40})
    capsys.readouterr()
    assert h.main(["done", "区分の列を足した"]) == 0 and "幅が元の番地に残っている（" in (out := capsys.readouterr().out), out
    assert h.main(["restore", "1"]) == 0
    make_(True, {"B": 30, "C": 9, "D": 14, "F": 40})
    capsys.readouterr()
    assert h.main(["done", "区分の列を足した"]) == 0 and "幅が" not in (out := capsys.readouterr().out), out


@needs_office
def test_name_and_number_edited_together_are_not_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {"見積!A1": "見積書", "見積!A2": "あさひ 御中", **{f"見積!{c}3": v for c, v in zip("ABCD", ["品", "数", "値", "計"])}, **{f"見積!A{r}": f"品{r}" for r in (4, 5)}, "見積!B4": 6, "見積!B5": 2, "見積!C4": 100, "見積!C5": 50, "見積!D4": "=B4*C4", "見積!D5": "=B5*C5", "見積!A6": "合計", "見積!D6": "=SUM(D4:D5)"}
    write_book(base)
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", "見積!D6"]) == 0
    write_book({**base, "見積!A2": "あおい 御中", "見積!B4": 7})
    assert h.main(["done", "宛名と数を直した"]) == 0, capsys.readouterr().out
    write_book({**base, "見積!A2": "あおい 御中", "見積!B4": 7, "見積!A5": "別の品", "見積!C5": 60})
    assert h.main(["done", "品と値を直した"]) == 0, capsys.readouterr().out


@needs_office
def test_ratio_and_difference_columns_are_not_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {"表!A1": "月", "表!B1": "数", "表!C1": "額", **{f"表!A{r}": f"{r}月" for r in range(2, 8)}, **{f"表!B{r}": r * 3 for r in range(2, 8)}, **{f"表!C{r}": r * r * 10 for r in range(2, 8)}, "表!A8": "計", "表!B8": "=SUM(B2:B7)", "表!C8": "=SUM(C2:C7)"}
    write_book(base)
    assert h.main(["brief", "x"]) == 0
    now = {**base, "表!D1": "平均", **{f"表!D{r}": f"=C{r}/B{r}" for r in range(2, 8)}}
    write_book(now)
    assert h.main(["done", "平均の列を足した"]) == 0, capsys.readouterr().out
    write_book({**now, "表!E1": "前月差", **{f"表!E{r}": f"=C{r}-C{r - 1}" for r in range(3, 8)}})
    assert h.main(["done", "前月差の列を足した"]) == 0, capsys.readouterr().out


@needs_office
def test_column_widths_do_not_overlap_after_code(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    grouped_columns("book.xlsx")
    set_app("book.xlsx", "Microsoft Excel")
    assert h.main(["brief", "x"]) == 0 and h.main(["code"]) == 0, capsys.readouterr().out
    part = next(x for x in Path(".").glob("作成_*.py.txt") if "ws.column_dimensions['B']" in x.read_text(encoding="utf-8") or 'ws.column_dimensions["B"]' in x.read_text(encoding="utf-8"))
    text = part.read_text(encoding="utf-8")
    line = next(x for x in text.splitlines()[::-1] if "ws.column_dimensions" in x)
    part.write_text(text.replace(line, line + "\n" + line[:len(line) - len(line.lstrip())] + "ws.column_dimensions['D'].width = 15"), encoding="utf-8")
    capsys.readouterr()
    assert h.main(["done", "幅を直した"]) == 0, capsys.readouterr().out
    got = column_map("book.xlsx")
    assert got[4][0] == 15 and got[2][0] == got[3][0] == got[5][0] == 20 and got[6][1] and got[7][1]


@needs_office
def test_overlap_saved_without_the_tool_is_fixed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    grouped_columns("book.xlsx")
    assert h.main(["brief", "x"]) == 0
    repack("book.xlsx", lambda f: f.update({"xl/worksheets/sheet1.xml": f["xl/worksheets/sheet1.xml"].replace(b"</cols>", b'<col min="4" max="4" width="15" customWidth="1"/></cols>')}))
    assert h.main(["done", "幅を直した"]) == 0, capsys.readouterr().out
    assert column_map("book.xlsx")[4][0] == 15 and column_map("book.xlsx")[5][0] == 20


@needs_office
def test_row_heights_stay_automatic_and_left_ones_are_noticed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    items = [(f"品{k}", k, 10) for k in range(1, 8)]

    def make_(rows, tall):
        write_book(bill(rows))
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"].row_dimensions[tall].height = 60
        wb.save("book.xlsx")
    make_(items, 6)
    repack("book.xlsx", lambda f: f.update({"xl/worksheets/sheet1.xml": re.sub(rb'<row r="3"', b'<row r="3" ht="37.5"', f["xl/worksheets/sheet1.xml"])}))      # Excel が自動で広げた行
    set_app("book.xlsx", "Microsoft Excel")
    assert h.main(["brief", "x"]) == 0
    for k in (1, 2):
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"]["C2"] = 10 + k
        wb.save("book.xlsx")
        assert h.main(["done", f"{k}"]) == 0
        rows = {int(re.search(r'\br="(\d+)"', x)[1]): x for x in re.findall(r"<row [^>]*>", read_part("book.xlsx", "xl/worksheets/sheet1.xml"))}
        assert 'ht="37.5"' in rows[3] and 'customHeight="1"' not in rows[3] and 'customHeight="1"' in rows[6], rows
    make_([items[0], ("新", 1, 1), *items[1:]], 6)
    capsys.readouterr()
    h.main(["done", "1行足した"])
    assert "高さが元の番地に残っている（" in (out := capsys.readouterr().out), out
    assert h.main(["restore", "1"]) == 0
    make_([items[0], ("新", 1, 1), *items[1:]], 7)
    capsys.readouterr()
    h.main(["done", "1行足した"])
    assert "7" not in "".join(re.findall(r"高さが[^）]*", capsys.readouterr().out))


@needs_office
def test_filter_range_left_behind_is_noticed(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def make_(cols, ref):
        write_book({f"表!{c}{r}": v for c, (head, f_) in zip("ABCDE", cols) for r, v in enumerate([head, *(f_(k) for k in range(1, 7))], 1)})
        wb = openpyxl.load_workbook("book.xlsx")
        wb["表"].auto_filter.ref = ref
        wb.save("book.xlsx")
    cols = [("名", lambda k: f"n{k}"), ("区", lambda k: f"{k}区"), ("数", lambda k: k * 9), ("備考", lambda k: f"b{k}")]
    make_(cols, "A1:D7")
    assert h.main(["brief", "x"]) == 0
    more = [*cols[:2], ("印", lambda k: f"m{k}"), *cols[2:]]
    make_(more, "A1:D7")
    capsys.readouterr()
    code = h.main(["done", "列を足した"])
    assert "絞り込み" in (out := capsys.readouterr().out) and "表!A1:D7" in out, out
    make_(more, "A1:E7")
    capsys.readouterr()
    assert h.main(["done", "列を足した"]) == 0 and "絞り込み" not in capsys.readouterr().out, code


@needs_office
def test_chart_with_a_broken_reference_does_not_stop_the_tool(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    c = BarChart()
    c.add_data(Reference(wb["明細"], range_string="明細!C1:C4"), titles_from_data=True)
    c.set_categories(Reference(wb["明細"], range_string="明細!A2:A4"))
    c.series[0].val.numRef.f = "明細!#REF!"
    wb["明細"].add_chart(c, "H2")
    wb.save("book.xlsx")
    assert h.main(["brief", "x"]) == 0, capsys.readouterr()
    for k in (11, 12):
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"]["C2"] = k
        wb.save("book.xlsx")
        assert h.main(["done", f"{k}"]) == 0, capsys.readouterr()
    assert h.parts(Path("book.xlsx"))["グラフ"] == 1


@needs_office
def test_chart_left_on_the_old_sheet_name_is_stopped(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def make_(name, ref):
        write_book({f"{name}!A1": "月", f"{name}!B1": "数", **{f"{name}!A{r}": f"{r}月" for r in range(2, 6)}, **{f"{name}!B{r}": r for r in range(2, 6)}, "集計!A1": "計", "集計!B1": f"=SUM({name}!B2:B5)"})
        wb = openpyxl.load_workbook("book.xlsx")
        c = BarChart()
        c.add_data(Reference(wb[name], range_string=f"{ref}!B1:B5"), titles_from_data=True)
        wb["集計"].add_chart(c, "D2")
        wb.save("book.xlsx")
    make_("明細", "明細")
    assert h.main(["brief", "x"]) == 0
    make_("四月", "明細")
    capsys.readouterr()
    assert h.main(["done", "名前を変えた"]) == 1 and "集計 のグラフが、もう無いシート「明細」を見ている" in (out := capsys.readouterr().out), out
    make_("四月", "四月")
    assert h.main(["done", "名前を変えた"]) == 0, capsys.readouterr().out


@needs_office
def test_filter_not_extended_over_new_rows_is_only_told(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def make_(items, last):
        write_book({"表!A1": "品", "表!B1": "数", **{f"表!A{r}": n for r, n in enumerate(items, 2)}, **{f"表!B{r}": r for r in range(2, len(items) + 2)}})
        wb = openpyxl.load_workbook("book.xlsx")
        wb["表"].auto_filter.ref = f"A1:B{last}"
        wb.save("book.xlsx")
    make_("abcde", 6)
    assert h.main(["brief", "x"]) == 0
    make_("abcdefg", 6)
    capsys.readouterr()
    assert h.main(["done", "足した"]) == 0 and "届いていない: 絞り込み 表!A1:B6" in (out := capsys.readouterr().out), out


@needs_office
def test_log_names_only_the_numbers_really_learned(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({**bill(ITEMS), "控え!A1": "日", "控え!B1": "=TODAY()-40000"})
    assert h.main(["brief", "x"]) == 0
    total = f"明細!D{len(ITEMS) + 2}"
    assert h.main(["ok", total, "控え!B1"]) == 0
    capsys.readouterr()
    assert h.main(["log"]) == 0
    line = next(x for x in capsys.readouterr().out.splitlines() if "数字を覚えた" in x)
    assert total in line and "控え" not in line, line


@needs_office
def test_overlapping_merges_are_stopped(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    def make_(rows, merges):
        write_book({"表!A1": "分類", "表!B1": "品", "表!C1": "数", **{f"表!A{r}": g for r, (g, _, _) in enumerate(rows, 2) if g}, **{f"表!B{r}": n for r, (_, n, _) in enumerate(rows, 2)}, **{f"表!C{r}": v for r, (_, _, v) in enumerate(rows, 2)}, f"表!A{len(rows) + 2}": "計", f"表!C{len(rows) + 2}": f"=SUM(C2:C{len(rows) + 1})"})
        wb = openpyxl.load_workbook("book.xlsx")
        for m in merges:
            wb["表"].merged_cells.add(m)
        wb.save("book.xlsx")
    rows = [("食費", "a", 1), (None, "b", 2), (None, "c", 3), ("日用", "d", 4), (None, "e", 5), (None, "f", 6)]
    make_(rows, ["A2:A4", "A5:A7"])
    assert h.main(["brief", "x"]) == 0
    more = [*rows[:3], (None, "新", 9), *rows[3:]]
    make_(more, ["A2:A4", "A5:A7", "A2:A5", "A6:A8"])
    capsys.readouterr()
    assert h.main(["done", "食費に足した"]) == 1
    out = capsys.readouterr().out
    assert "結合 表!A2:A4 と 結合 表!A2:A5 が重なっている（古いほうを ws.unmerge_cells('A2:A4')" in out and "修復を求める" in out, out
    make_(more, ["A2:A5", "A6:A8"])
    assert h.main(["done", "食費に足した"]) == 0, capsys.readouterr().out


@needs_office
@pytest.mark.parametrize("kind", ["テーブル", "選択肢", "シート名"])
def test_other_forms_that_excel_repairs_are_stopped(tmp_path, monkeypatch, capsys, kind):
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.table import Table
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    if kind == "テーブル":
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"].add_table(Table(displayName="一覧", ref="A1:D4"))
        wb.save("book.xlsx")
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb["明細"]
    if kind == "テーブル":
        ws.merged_cells.add("A2:A3")
        want = "テーブルの中では結合できない"
    elif kind == "選択肢":
        dv = DataValidation(type="list", formula1='"' + ",".join(["選択肢"] * 100) + '"')
        dv.add("F2")
        ws.add_data_validation(dv)
        want = "255文字"
    else:
        wb.create_sheet("控え")["A1"] = 1
        wb["控え"].title = "あ" * 33
        want = "31文字"
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "直した"]) == 1 and want in (out := capsys.readouterr().out), out


@needs_office
def test_new_addin_formula_waits_for_excel(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    assert h.main(["brief", "x"]) == 0
    write_book({**bill(ITEMS), "明細!F2": "=MYADDIN(1)", "明細!F3": "=F2*2"})
    capsys.readouterr()
    assert h.main(["done", "端末の値を足した"]) == 2
    out = capsys.readouterr().out
    assert "①" in out and "まだ、残る場所へ保存しない" not in out and "追加機能" in out, out


@needs_office
def test_chart_filled_with_a_picture_leaves_no_lost_reference(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    c = BarChart()
    c.add_data(Reference(wb["明細"], min_col=2, min_row=1, max_row=4), titles_from_data=True)
    wb["明細"].add_chart(c, "H2")
    wb.save("book.xlsx")

    def excel(files):
        x = files["xl/charts/chart1.xml"].decode()
        fill = ('<c:spPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<a:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></c:spPr>')
        files["xl/charts/chart1.xml"] = re.sub(r"</(\w+:)?plotArea>", lambda m: fill + m[0], x).encode()
        files["xl/charts/_rels/chart1.xml.rels"] = b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>'
        files["xl/media/image1.png"] = b"x"
    repack("book.xlsx", excel)
    set_app("book.xlsx", "Microsoft Excel")
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["C2"] = 11
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "直した"]) == 1 and "画像 1→0" in (out := capsys.readouterr().out) and "行き先の無い" not in out, out
    assert h.main(["done", "直した", "--removed-ok", "画像は無くてよい"]) == 0, capsys.readouterr().out
    assert "embed=" not in read_part("book.xlsx", "xl/charts/chart1.xml")


@needs_office
def test_filled_column_shows_its_rows_not_only_the_heading(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {"名簿!A1": "名", "名簿!B1": "住所", "名簿!C1": "数", **{f"名簿!A{r}": f"人{r}" for r in range(2, 22)}, **{f"名簿!B{r}": f"{r}区" for r in range(2, 22)}, **{f"名簿!C{r}": r for r in range(2, 22)}, "名簿!A22": "計", "名簿!C22": "=SUM(C2:C21)"}
    write_book(base)
    assert h.main(["brief", "x"]) == 0
    write_book({**base, "名簿!D1": "番号", **{f"名簿!D{r}": f"〒{r}" for r in range(2, 22)}})
    capsys.readouterr()
    assert h.main(["done", "番号を足した"]) == 0
    out = capsys.readouterr().out
    assert "番号" in out and "名簿!D2（2区・番号）: （空） → 〒2" in out and len(re.findall(r"  名簿!D\d+", out)) >= 4, out


@needs_office
def test_one_formula_left_on_the_old_pair_of_sheets_is_asked(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    items = lambda m: {f"{m}明細!A1": "店", f"{m}明細!B1": "数", **{f"{m}明細!A{r}": "東西南"[r % 3] for r in range(2, 12)}, **{f"{m}明細!B{r}": r * 7 for r in range(2, 12)}}
    total = lambda m, last: {f"{m}集計!A1": "店", f"{m}集計!B1": "計", **{f"{m}集計!A{r}": x for r, x in zip((2, 3, 4), "東西南")}, **{f"{m}集計!B{r}": f"=SUMIF('{m}明細'!A2:A11,A{r},'{m}明細'!B2:B11)" for r in (2, 3, 4)}, f"{m}集計!A5": "合計", f"{m}集計!B5": "=SUM(B2:B4)", f"{m}集計!A6": "最大", f"{m}集計!B6": f"=MAX('{last}明細'!B2:B11)"}
    write_book({**items("11月"), **total("11月", "11月")})
    assert h.main(["brief", "x"]) == 0
    new = {**items("12月"), **{f"12月明細!B{r}": r * 9 for r in range(2, 12)}}
    write_book({**items("11月"), **total("11月", "11月"), **new, **total("12月", "11月")})
    capsys.readouterr()
    assert h.main(["done", "12月を足した"]) == 1 and "12月集計!B6 は、写した元と同じ「11月明細」を見ている" in (out := capsys.readouterr().out), out
    write_book({**items("11月"), **total("11月", "11月"), **new, **total("12月", "12月")})
    capsys.readouterr()
    h.main(["done", "12月を足した"])
    assert "直し忘れでないか" not in capsys.readouterr().out


@needs_office
def test_rows_of_last_month_left_below_are_told(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    month = lambda m, rows: {f"{m}!A1": "日", f"{m}!B1": "品", f"{m}!C1": "数", **{f"{m}!{c}{r}": v for r, x in enumerate(rows, 2) for c, v in zip("ABC", x)}, f"{m}!A20": "合計", f"{m}!C20": "=SUM(C2:C19)"}
    nov, dec = [(f"11/{k}", f"品{k % 4}", k * 10) for k in range(1, 16)], [(f"12/{k}", f"品{k % 3}", k * 11) for k in range(1, 11)]
    write_book(month("11月", nov))
    assert h.main(["brief", "x"]) == 0
    write_book({**month("11月", nov), **month("12月", dec + nov[10:])})
    capsys.readouterr()
    h.main(["done", "12月を足した"])
    assert "足したシート「12月」の 12〜16 行が、写した元の「11月」と同じ中身のまま" in (out := capsys.readouterr().out), out


@needs_office
def test_rows_missed_by_a_price_rise_are_told(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {"表!A1": "品", "表!B1": "値", **{f"表!A{r}": f"品{r}" for r in range(2, 22)}, **{f"表!B{r}": r * 100 for r in range(2, 22)}, "表!A22": "計", "表!B22": "=SUM(B2:B21)"}
    write_book(base)
    assert h.main(["brief", "x"]) == 0
    up = {f"表!B{r}": round(r * 105) for r in range(2, 22)}
    write_book({**base, **up, "表!B9": 900, "表!B14": 14700})
    capsys.readouterr()
    assert h.main(["done", "5%上げた"]) == 0
    out = capsys.readouterr().out
    assert "約 1.05 倍にしたのに、変わっていない行: 表!B9（品9・値） 900" in out and "違う倍率: 表!B14（品14・値） 1,400 → 14,700" in out, out
    assert h.main(["restore", "1"]) == 0
    write_book({**base, **up})
    capsys.readouterr()
    assert h.main(["done", "5%上げた"]) == 0 and "倍" not in (out := capsys.readouterr().out), out


@needs_office
def test_renaming_a_sheet_does_not_ask_about_its_own_formulas(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    make_ = lambda n: {f"{n}!A1": "項目", f"{n}!B1": "額", **{f"{n}!A{r}": x for r, x in enumerate(["入り", "材料", "人", "家", "残り"], 2)}, **{f"{n}!B{r}": v for r, v in enumerate([900, 100, 200, 300], 2)}, f"{n}!B6": "=B2-SUM(B3:B5)"}
    write_book(make_("表"))
    assert h.main(["brief", "x"]) == 0
    write_book(make_("月の表"))
    assert h.main(["done", "名前を変えた"]) == 0, capsys.readouterr().out
    write_book({**make_("月の表"), **make_("次の月")})
    capsys.readouterr()
    h.main(["done", "写した"])
    assert "続きの" not in (out := capsys.readouterr().out), out


@needs_office
def test_adding_the_same_points_to_all_is_not_a_rate(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {"表!A1": "名", "表!B1": "点", **{f"表!A{r}": f"人{r}" for r in range(2, 22)}, **{f"表!B{r}": 40 + r * 2 for r in range(2, 22)}}
    write_book(base)
    assert h.main(["brief", "x"]) == 0
    up = {f"表!B{r}": 45 + r * 2 for r in range(2, 22)}
    write_book({**base, **up})
    capsys.readouterr()
    assert h.main(["done", "5点足した"]) == 0 and "倍" not in (out := capsys.readouterr().out) and "違う増え方" not in out, out
    assert h.main(["restore", "1"]) == 0
    write_book({**base, **up, "表!B9": 108})
    capsys.readouterr()
    code = h.main(["done", "5点ずつ足した"])
    assert "違う増え方: 表!B9（人9・点） 58 → 108" in (out := capsys.readouterr().out) and code == 0, out


@needs_office
def test_column_filled_one_row_off_looks_different(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    kind = {"りんご": "果物", "みかん": "果物", "なす": "野菜", "米": "穀物"}
    names = [list(kind)[k * 7 % 4 if k % 3 else k % 4] for k in range(24)]
    base = {"表!A1": "日", "表!B1": "品", **{f"表!A{r}": f"{r}日" for r in range(2, 26)}, **{f"表!B{r}": n for r, n in enumerate(names, 2)}}
    seen = []
    for off in (0, 1):
        Path(f"d{off}").mkdir()
        monkeypatch.chdir(tmp_path / f"d{off}")
        write_book(base)
        assert h.main(["brief", "x"]) == 0
        write_book({**base, "表!C1": "分類", **{f"表!C{r}": kind[names[max(0, r - 2 - off)]] for r in range(2, 26)}})
        capsys.readouterr()
        assert h.main(["done", "分類を足した"]) == 0
        seen.append([x for x in capsys.readouterr().out.splitlines() if x.startswith("  表!C")])
        monkeypatch.chdir(tmp_path)
    assert seen[0] != seen[1] and all(f"（{n}・分類）: （空） → {kind[n]}" in "".join(seen[0]) for n in {re.search(r"（(\S+)・分類）", x)[1] for x in seen[0] if "・分類" in x}), seen


def chart_with_notes():
    """グラフの中に、テキストボックスと矢印を描いたブック（Excel が書く形）。"""
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    c = BarChart()
    c.add_data(Reference(wb["明細"], min_col=2, min_row=1, max_row=4), titles_from_data=True)
    wb["明細"].add_chart(c, "H2")
    wb.save("book.xlsx")

    def excel(files):
        main, rel = "http://schemas.openxmlformats.org/drawingml/2006", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        x = files["xl/charts/chart1.xml"].decode()
        files["xl/charts/chart1.xml"] = re.sub(r"</((?:\w+:)?)chartSpace>", lambda m: f'<c:userShapes xmlns:c="{main}/chart" xmlns:r="{rel}" r:id="rId3"/>' + m[0], x).encode()
        files["xl/charts/_rels/chart1.xml.rels"] = f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="{rel}/chartUserShapes" Target="../drawings/drawing9.xml"/></Relationships>'.encode()
        at = lambda a, b: f"<cdr:from><cdr:x>{a}</cdr:x><cdr:y>{a}</cdr:y></cdr:from><cdr:to><cdr:x>{b}</cdr:x><cdr:y>{b}</cdr:y></cdr:to>"
        files["xl/drawings/drawing9.xml"] = (f'<c:userShapes xmlns:c="{main}/chart" xmlns:a="{main}/main" xmlns:cdr="{main}/chartDrawing"><cdr:relSizeAnchor>{at(0.1, 0.3)}<cdr:sp macro="" textlink=""><cdr:nvSpPr><cdr:cNvPr id="2" name="T"/><cdr:cNvSpPr txBox="1"/></cdr:nvSpPr><cdr:spPr/>'
            f'<cdr:txBody><a:bodyPr/><a:p><a:r><a:t>単位: 千</a:t></a:r></a:p></cdr:txBody></cdr:sp></cdr:relSizeAnchor><cdr:relSizeAnchor>{at(0.5, 0.6)}<cdr:cxnSp macro=""><cdr:nvCxnSpPr><cdr:cNvPr id="3" name="A"/><cdr:cNvCxnSpPr/></cdr:nvCxnSpPr><cdr:spPr/></cdr:cxnSp></cdr:relSizeAnchor></c:userShapes>').encode()
        files["[Content_Types].xml"] = files["[Content_Types].xml"].replace(b"</Types>", b'<Override PartName="/xl/drawings/drawing9.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/></Types>')
    repack("book.xlsx", excel)
    set_app("book.xlsx", "Microsoft Excel")


@needs_office
def test_shapes_drawn_inside_a_chart_come_back(tmp_path, monkeypatch, capsys):
    import zipfile
    monkeypatch.chdir(tmp_path)
    chart_with_notes()
    assert h.parts(Path("book.xlsx"))["グラフの中の図形"] == 2
    assert h.main(["brief", "x"]) == 0
    for k in (11, 12, 13):
        wb = openpyxl.load_workbook("book.xlsx")
        wb["明細"]["C2"] = k
        if k == 13:      # グラフの範囲も直す
            wb["明細"]._charts[0].series[0].val.numRef.f = "'明細'!$B$2:$B$3"
        wb.save("book.xlsx")
        capsys.readouterr()
        assert h.main(["done", f"{k}"]) == 0, capsys.readouterr().out
        assert h.parts(Path("book.xlsx"))["グラフの中の図形"] == 2
        with zipfile.ZipFile("book.xlsx") as z:
            names = z.namelist()
            assert len(names) == len(set(names)) and "単位: 千" in "".join(z.read(n).decode() for n in names if "chartshapes" in n) and z.read("[Content_Types].xml").count(b"chartshapes+xml") == 1
            assert not h.repair_forms(h.Book(Path("book.xlsx")))


@needs_office
def test_any_lost_part_is_stopped_even_if_unknown(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    repack("book.xlsx", lambda f: f.update({"xl/embeddings/oleObject1.bin": b"x", "xl/somethingNew/thing1.xml": b"<x/>", "xl/calcChain.xml": b"<x/>", "customXml/item1.xml": b"<x/>",
                                            "xl/worksheets/sheet1.xml": f["xl/worksheets/sheet1.xml"].replace(b"</sheetData>", b'</sheetData><protectedRanges><protectedRange sqref="B2" name="r"/></protectedRanges>')}))
    set_app("book.xlsx", "Microsoft Excel")
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["C2"] = 11
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "直した"]) == 1
    out = capsys.readouterr().out
    assert all(x in out for x in ("埋め込んだ書類 1→0（ここでは残せない", "そのほかの部品（xl/somethingNew） 1→0", "編集を許可する範囲 1→0")) and "calcChain" not in out and "customXml" not in out, out
    assert h.main(["done", "直した", "--removed-ok", "無くてよい"]) == 0


@needs_office
def test_number_too_big_for_a_date_is_kept(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["F2"] = 20260401
    wb["明細"]["F2"].number_format = "yyyy/m/d"
    wb.save("book.xlsx")
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    assert wb["明細"]["F2"].value == 20260401
    wb["明細"]["C2"] = 11
    wb.save("book.xlsx")
    assert h.main(["done", "直した"]) == 0, capsys.readouterr().out
    assert ">20260401<" in read_part("book.xlsx", "xl/worksheets/sheet1.xml")


@needs_office
def test_code_keeps_automatic_row_heights(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"].row_dimensions[2].height = 60
    wb.save("book.xlsx")
    repack("book.xlsx", lambda f: f.update({"xl/worksheets/sheet1.xml": re.sub(rb'<row r="3"', b'<row r="3" ht="37.5"', f["xl/worksheets/sheet1.xml"])}))
    set_app("book.xlsx", "Microsoft Excel")
    assert h.main(["brief", "x"]) == 0 and h.main(["code"]) == 0
    part = next(x for x in Path(".").glob("作成_*.py.txt") if "'C2'" in x.read_text(encoding="utf-8") or "C2" in x.read_text(encoding="utf-8"))
    text = part.read_text(encoding="utf-8")
    line = next(x for x in text.splitlines()[::-1] if ".row_dimensions" in x)
    part.write_text(text.replace(line, line + "\n" + line[:len(line) - len(line.lstrip())] + "ws['G9'] = 'メモ'"), encoding="utf-8")
    assert h.main(["done", "メモを足した"]) == 0 and h.main(["code", "--end"]) == 0, capsys.readouterr().out
    rows = {int(re.search(r'\br="(\d+)"', x)[1]): x for x in re.findall(r"<row [^>]*>", read_part("book.xlsx", "xl/worksheets/sheet1.xml"))}
    assert 'ht="37.5"' in rows[3] and "customHeight" not in rows[3] and 'customHeight="1"' in rows[2], rows


@needs_office
def test_blanks_in_an_inserted_column_are_told(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    names = ["鉛筆", "ノート", "電池"]

    def make_(gap, skip=""):
        c = "D" if gap else "C"
        write_book({"表!A1": "日", "表!B1": "品", f"表!{c}1": "数", **{f"表!A{r}": f"{r}日" for r in range(2, 32)}, **{f"表!B{r}": names[r % 3] for r in range(2, 32)}, **{f"表!{c}{r}": r * 5 for r in range(2, 32)}, "表!A32": "計", f"表!{c}32": f"=SUM({c}2:{c}31)",
                    **({"表!C1": "分類", **{f"表!C{r}": "文具" for r in range(2, 32) if names[r % 3] != skip}} if gap else {})})
    make_(False)
    assert h.main(["brief", "x"]) == 0
    make_(True, "電池")
    capsys.readouterr()
    h.main(["done", "分類を足した"])
    assert "まとめて入れた C 列（表!C3〜31）に、空のままの行が 9 ある" in (out := capsys.readouterr().out) and out.count("空のままの行") == 1, out
    assert h.main(["restore", "1"]) == 0
    make_(True)
    capsys.readouterr()
    assert h.main(["done", "分類を足した"]) == 0 and "空のままの行" not in capsys.readouterr().out


@needs_office
def test_month_swap_does_not_carry_the_old_sheets_shapes(tmp_path, monkeypatch, capsys):
    from openpyxl.worksheet.datavalidation import DataValidation
    monkeypatch.chdir(tmp_path)
    month = lambda m: {f"{m}月!A1": "日", f"{m}月!B1": "数", **{f"{m}月!A{r}": datetime.date(2026, m, r) for r in range(2, 10)}, **{f"{m}月!B{r}": m * 100 + r * r for r in range(2, 10)}, f"{m}月!A10": "計", f"{m}月!B10": "=SUM(B2:B9)"}
    write_book({**month(9), **month(10), **month(11)})
    wb = openpyxl.load_workbook("book.xlsx")
    for ws in wb:
        dv = DataValidation(type="whole", operator="greaterThan", formula1="0")
        dv.add("B2:B9")
        ws.add_data_validation(dv)
    wb.save("book.xlsx")
    add_shapes("book.xlsx", ["9月は棚卸し"])
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    ws = wb.copy_worksheet(wb["11月"])
    ws.title = "12月"
    for r in range(2, 10):
        ws[f"A{r}"], ws[f"B{r}"] = datetime.date(2026, 12, r), 1200 + r * r
    del wb["9月"]
    wb.save("book.xlsx")
    capsys.readouterr()
    code = h.main(["done", "9月を消して12月を足した"])
    out = capsys.readouterr().out
    assert code == 1 and "図形 1→0" in out and h.parts(Path("book.xlsx"))["図形"] == 0, out
    capsys.readouterr()
    code = h.main(["done", "9月を消して12月を足した", "--removed-ok", "9月は要らない"])
    out = capsys.readouterr().out
    assert "足したシート「12月」に、同じ作りの「11月」にある入力規則が無い" in out, out


@needs_office
def test_renamed_sheet_with_new_numbers_keeps_its_shapes(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    month = lambda m: {f"{m}月!A1": "日", f"{m}月!B1": "数", **{f"{m}月!A{r}": datetime.date(2026, m, r) for r in range(2, 10)}, **{f"{m}月!B{r}": m * 100 + r * r for r in range(2, 10)}}
    write_book(month(9))
    add_shapes("book.xlsx", ["注意"])
    assert h.main(["brief", "x"]) == 0
    write_book(month(10))
    assert h.main(["done", "10月分にした"]) == 0, capsys.readouterr().out
    assert h.parts(Path("book.xlsx"))["図形"] == 1


@needs_office
def test_shape_is_removed_as_the_screen_says(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    add_shapes("book.xlsx", ["注意", "矢印"])
    assert h.main(["brief", "x"]) == 0
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["C2"] = 11
    wb.save("book.xlsx")
    capsys.readouterr()
    assert h.main(["done", "注意書きを消した"]) == 0
    assert '--removed-ok "図形「注意」は要らない"' in capsys.readouterr().out
    assert h.main(["done", "注意書きを消した", "--removed-ok", "図形「注意」は要らない"]) == 0, capsys.readouterr().out
    assert h.parts(Path("book.xlsx"))["図形"] == 1 and "矢印" in read_part("book.xlsx", "xl/drawings/drawing")
    wb = openpyxl.load_workbook("book.xlsx")
    wb["明細"]["C2"] = 12
    wb.save("book.xlsx")
    assert h.main(["done", "直した"]) == 0 and h.parts(Path("book.xlsx"))["図形"] == 1


@needs_office
def test_pivot_source_edit_is_told(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    new = h.Book(Path("book.xlsx"))
    repack("book.xlsx", lambda f: f.update({"xl/pivotCache/pivotCacheDefinition1.xml": '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource ref="A1:D4" sheet="明細"/></cacheSource></pivotCacheDefinition>'.encode()}))
    new = h.Book(Path("book.xlsx"))
    out = h.pivots_behind(new, {("明細", 2, 3): (10, 11), ("明細", 5, 1): (None, "x")})
    assert len(out) == 1 and "すべて更新" in out[0] and "足した 5 行目" in out[0]
    assert h.pivots_behind(new, {("ほか", 2, 3): (1, 2)}) == []


@needs_office
def test_clock_typed_as_text_is_stopped_and_days_name_the_rows(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    base = {"勤務!A1": "日", "勤務!B1": "出", "勤務!C1": "退", "勤務!D1": "実働", **{f"勤務!A{r}": datetime.date(2026, 4, r) for r in range(2, 9)}, **{f"勤務!B{r}": datetime.time(9, r) for r in range(2, 9)}, **{f"勤務!C{r}": datetime.time(18, r) for r in range(2, 9)}, **{f"勤務!D{r}": f"=C{r}-B{r}" for r in range(2, 9)}}
    write_book(base)
    assert h.main(["brief", "x"]) == 0
    row = {"勤務!A9": datetime.date(2026, 4, 9), "勤務!C9": datetime.time(18, 0), "勤務!D9": "=C9-B9"}
    write_book({**base, **row, "勤務!B9": "9:30"})
    capsys.readouterr()
    assert h.main(["done", "1日足した"]) == 1 and "勤務!B9" in (out := capsys.readouterr().out) and "✕" in out, out
    write_book({**base, **row, "勤務!B9": datetime.time(9, 30)})
    capsys.readouterr()
    assert h.main(["done", "1日足した"]) == 0 and "勤務!D9（2026-04-09・実働）" in (out := capsys.readouterr().out) and "編集を有効にする" in out, out


@needs_office
def test_settings_beside_the_table_are_not_part_of_the_sort(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    rows = [("x", 9, 3), ("y", 4, 8), ("x", 7, 1), ("y", 2, 6), ("x", 5, 5), ("y", 1, 9)]
    make_ = lambda order: write_book({**{f"表!{c}1": v for c, v in zip("ABC", ["組", "数", "番"])}, **{f"表!{c}{r}": v for r, x in enumerate(order, 2) for c, v in zip("ABC", x)}, "表!E1": "値", "表!F1": 50, "表!E2": "率", "表!F2": 0.1, "表!E3": "枠", "表!F3": 7})
    make_(rows)
    assert h.main(["brief", "x"]) == 0
    make_(sorted(rows, key=lambda x: x[1]))
    assert h.main(["done", "数の順にした"]) == 0, capsys.readouterr().out


@needs_office
def test_moving_a_known_number_shows_what_it_was(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(bill(ITEMS))
    total = f"明細!D{len(ITEMS) + 2}"
    assert h.main(["brief", "x"]) == 0 and h.main(["ok", total]) == 0
    capsys.readouterr()
    assert h.main(["ok", "明細!D2", "--from", total]) == 0
    assert f"前は {total}（" in (out := capsys.readouterr().out) and "を覚えていた" in out, out


@needs_office
@pytest.mark.parametrize("unit", [lambda h_, m: datetime.time(h_, m), lambda h_, m: datetime.timedelta(hours=h_, minutes=m)])
def test_real_times_are_not_taken_for_text(tmp_path, monkeypatch, capsys, unit):
    monkeypatch.chdir(tmp_path)
    make_ = lambda n: write_book({"勤務!A1": "名", "勤務!B1": "出", "勤務!C1": "退", "勤務!D1": "実働", **{f"勤務!A{r}": f"人{r}" for r in range(2, n)}, **{f"勤務!B{r}": unit(9, 0) for r in range(2, n)}, **{f"勤務!C{r}": unit(18, r) for r in range(2, n)}, **{f"勤務!D{r}": f"=C{r}-B{r}" for r in range(2, n)}})
    make_(9)
    assert h.main(["brief", "x"]) == 0
    make_(12)
    assert h.main(["done", "3人足した"]) == 0, capsys.readouterr().out


def long_chain(**edits):
    """品目 → 月の明細 → 店別 → まとめ と、4段つながるブック。"""
    shops, goods = ["北店", "南店", "東店", "西店"], ["釘", "板", "塗料", "金具"]
    cells = {"設定!A1": "項目", "設定!B1": "値", "設定!A2": "手数料率", "設定!B2": 0.08, "設定!A3": "送料の基準", "設定!B3": 3000, "品目!A1": "品", "品目!B1": "値", **{f"品目!A{r}": g for r, g in enumerate(goods, 2)}, **{f"品目!B{r}": r * 60 for r in range(2, 6)}}
    for q in (1, 2, 3):
        cells |= {f"{q}月!{c}1": v for c, v in zip("ABCDEFG", ["日", "店", "品", "数", "値", "額", "手数料"])}
        for r in range(2, 22):
            cells |= {f"{q}月!A{r}": datetime.date(2026, q, r), f"{q}月!B{r}": shops[(r * 7 + q) % 4], f"{q}月!C{r}": goods[(r * 5 + q) % 4], f"{q}月!D{r}": 5 + r * 3 % 11, f"{q}月!E{r}": f"=VLOOKUP(C{r},品目!$A$2:$B$5,2,FALSE)", f"{q}月!F{r}": f"=D{r}*E{r}", f"{q}月!G{r}": f"=ROUND(F{r}*設定!$B$2,0)"}
    cells |= {"店別!A1": "店", "店別!E1": "計", **{f"店別!{c}1": f"{q}月" for q, c in enumerate("BCD", 1)}, "店別!A6": "計", **{f"店別!{c}6": f"=SUM({c}2:{c}5)" for c in "BCDE"}}
    for r, x in enumerate(shops, 2):
        cells |= {f"店別!A{r}": x, f"店別!E{r}": f"=SUM(B{r}:D{r})", **{f"店別!{c}{r}": f"=SUMIF('{q}月'!$B$2:$B$21,$A{r},'{q}月'!$G$2:$G$21)" for q, c in enumerate("BCD", 1)}}
    return {**cells, "まとめ!A1": "手数料の計", "まとめ!B1": "=店別!E6", "まとめ!A3": "手数料は8%で計算", **edits}


@needs_office
@pytest.mark.parametrize("fault, at, why", [
    ({"2月!G9": "=ROUND(F9*0.05,0)"}, "2月!G9", "上下と式の形が違う"),
    ({"2月!F9": 77}, "2月!F9", "直接入っている"),
    ({"3月!D8": "１２"}, "3月!D8", "文字の「１２」"),
    ({"3月!B8": "南店　"}, "3月!B8", "少し違う"),
    ({"1月!B8": "中央店"}, "1月!B8", "どの条件にも無い"),
    ({"店別!C3": "=SUMIF('3月'!$B$2:$B$21,$A3,'3月'!$G$2:$G$21)"}, "店別!C3", "式の形が違う"),
    ({"店別!E6": "=SUM(E2:E4)"}, "店別!E6", "入っていない行"),
    ({"1月!D8": 9000}, "1月!D8", "桁が違う"),
    ({"品目!A3": "紐"}, "", "#N/A"),
    ({f"2月!{c}22": v for c, v in zip("ABCDEFG", [datetime.date(2026, 2, 21), "北店", "釘", 7, "=VLOOKUP(C22,品目!$A$2:$B$5,2,FALSE)", "=D22*E22"])} | {"店別!C2": "=SUMIF('2月'!$B$2:$B$22,$A2,'2月'!$G$2:$G$22)", "店別!C3": "=SUMIF('2月'!$B$2:$B$22,$A3,'2月'!$G$2:$G$22)", "店別!C4": "=SUMIF('2月'!$B$2:$B$22,$A4,'2月'!$G$2:$G$22)", "店別!C5": "=SUMIF('2月'!$B$2:$B$22,$A5,'2月'!$G$2:$G$22)"}, "2月!G22", "この列の式が無い"),
    ({"店別!C1": "1月", "店別!B1": "2月"}, "店別!B2", "「2月」の所なのに"),
    ({f"1月!{c}21": v for c, v in zip("ABCD", [datetime.date(2026, 1, 20), "西店", "板", 5 + 20 * 3 % 11])} | {f"1月!{c}20": v for c, v in zip("ABCD", [datetime.date(2026, 1, 20), "西店", "板", 5 + 20 * 3 % 11])}, "1月!B21", "まったく同じ中身"),
    ({"まとめ!B1": "='店別'!B6+'店別'!C6+'店別'!D6", "店別!B6": "=SUM('1月'!G2:G21)+SUM('2月'!G2:G21)+SUM('2月'!G2:G21)"}, "店別!B6", "2回見ていて"),
    ({f"2月!G{r}": f"=ROUND(F{r}*0.05,0)" for r in range(11, 22)}, "2月!G11", "列の途中から式の形が変わる"),
    ({"まとめ!B1": """=SUMIF('1月'!B2:B21,"北",'1月'!G2:G21)"""}, "まとめ!B1", "1つも無い（近いのは「北店」）"),
])
def test_trace_points_at_the_origin(tmp_path, monkeypatch, capsys, fault, at, why):
    monkeypatch.chdir(tmp_path)
    write_book(long_chain(**fault))
    assert h.main(["brief", "x"]) == 0
    capsys.readouterr()
    assert h.main(["trace", "まとめ!B1"]) == 0
    first = next(x for x in capsys.readouterr().out.splitlines() if x.startswith("  1. "))
    assert first.startswith(f"  1. {at}") and why in first, first


@needs_office
def test_trace_is_quiet_on_a_sound_book_and_lists_what_must_follow(tmp_path, monkeypatch, capsys):
    from openpyxl.worksheet.datavalidation import DataValidation
    monkeypatch.chdir(tmp_path)
    write_book(long_chain())
    wb = openpyxl.load_workbook("book.xlsx")
    dv = DataValidation(type="list", formula1='"北店,南店,東店,西店"')
    dv.add("B2:B21")
    wb["1月"].add_data_validation(dv)
    wb.save("book.xlsx")
    assert h.main(["brief", "x"]) == 0
    capsys.readouterr()
    assert h.main(["trace", "まとめ!B1"]) == 0
    assert "形のおかしい所は見つからない" in (out := capsys.readouterr().out) and "設定!B2（手数料率・値） = 0.08" in out, out
    assert h.main(["trace", "設定!B2"]) == 0
    assert "まとめ!A3「手数料は8%で計算」" in (out := capsys.readouterr().out) and "行き着く先: まとめ!B1" in out, out
    assert h.main(["trace", "店別!A3"]) == 0
    assert "入力規則 '1月'!B2:B21" in (out := capsys.readouterr().out) and "2月!B 列" in out, out


@needs_office
def test_trace_tells_which_edit_touched_the_number(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book(long_chain())
    assert h.main(["brief", "x"]) == 0
    write_book(long_chain(**{"2月!G9": "=ROUND(F9*0.05,0)"}))
    h.main(["done", "一部の率を下げた"])
    capsys.readouterr()
    assert h.main(["trace", "まとめ!B1"]) == 0
    assert "版 2「一部の率を下げた」で変わった所" in (out := capsys.readouterr().out) and "最近この数字に関わる所が変わった版: 版 2" in out, out


@needs_office
def test_trace_checks_names_and_sorted_tables(tmp_path, monkeypatch, capsys):
    from openpyxl.workbook.defined_name import DefinedName
    monkeypatch.chdir(tmp_path)
    write_book({"設定!A1": "項目", "設定!B1": "値", "設定!A2": "手数料率", "設定!B2": 0.1, "設定!A3": "不良率の上限", "設定!B3": 0.03, "表!A1": "点", "表!B1": "段", **{f"表!A{r}": v for r, v in enumerate((0, 50, 35, 80), 2)}, **{f"表!B{r}": r for r in range(2, 6)},
                **{f"計算!A{r}": f"品{r}" for r in range(2, 12)}, **{f"計算!B{r}": r * 9 for r in range(2, 12)}, "計算!A1": "品", "計算!B1": "点", "計算!C1": "段", "計算!D1": "手数料", **{f"計算!C{r}": f"=VLOOKUP(B{r},表!$A$2:$B$5,2)" for r in range(2, 12)}, **{f"計算!D{r}": f"=B{r}*C{r}*手数料率" for r in range(2, 12)}, "計算!F1": "=SUM(D2:D11)", "計算!F3": "手数料は、点と段に率を掛けて計算します。"})
    wb = openpyxl.load_workbook("book.xlsx")
    wb.defined_names["手数料率"] = DefinedName("手数料率", attr_text="設定!$B$3")
    wb.save("book.xlsx")
    assert h.main(["brief", "x"]) == 0
    capsys.readouterr()
    assert h.main(["trace", "計算!F1"]) == 0
    out = capsys.readouterr().out
    assert "名前「手数料率」が、「不良率の上限」を指している" in out and "小さい順に並んでいない" in out, out
    assert "計算!D2 など 10（手数料） =B2*C2*手数料率" in out and "計算!F3: 手数料は、点と段に率を掛けて計算します。" in out, out


@needs_office
def test_trace_finds_other_ways_of_writing_the_same_value(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    write_book({"設定!A1": "項目", "設定!B1": "値", "設定!A2": "大口の境目", "設定!B2": 10000000, "設定!A3": "期首", "設定!B3": datetime.date(2026, 4, 1), "設定!A4": "待ち", "設定!B4": 30,
                **{f"明細!A{r}": f"件{r}" for r in range(2, 8)}, **{f"明細!B{r}": r * 3000000 for r in range(2, 8)}, **{f"明細!C{r}": datetime.date(2026, 4, r) for r in range(2, 8)}, "明細!A1": "件", "明細!B1": "額", "明細!C1": "日",
                "まとめ!A1": "1,000万円以上の件数", "まとめ!B1": '=COUNTIF(明細!B2:B7,">=10000000")', "まとめ!A2": "2026年4月からの件数", "まとめ!B2": '=COUNTIF(明細!C2:C7,">="&DATE(2026,4,1))', "まとめ!A3": "長い", "まとめ!B3": '=COUNTIF(明細!B2:B7,">30")'})
    assert h.main(["brief", "x"]) == 0
    for at, wants in (("設定!B2", ["まとめ!B1", "まとめ!A1「1,000万円以上"]), ("設定!B3", ["まとめ!B2", "まとめ!A2「2026年4月から"]), ("設定!B4", ["まとめ!B3"])):
        capsys.readouterr()
        assert h.main(["trace", at]) == 0
        out = capsys.readouterr().out.split("■ ここを変えるとき")[1]
        assert all(w in out for w in wants), out
