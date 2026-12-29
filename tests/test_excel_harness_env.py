"""想定環境（git・LibreOffice なし、書けるのは作業フォルダだけ、VBA は保存も実行もできない）のテスト。

excel_harness.py を作業フォルダへ写し、コマンドとして外側から動かす。
"""
import os
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

HARNESS = Path(__file__).parents[1] / "excel-work" / "excel_harness.py"

# 子の Python すべて（--py の 作成.py も）に読み込ませ、作業フォルダの外への書き込みを記録する
HOOK = r'''
import os, sys
_work, _log = os.environ["T_WORK"], os.environ["T_LOG"]
_out = open(_log, "a", encoding="utf-8")
_out.write("loaded\n")
_out.flush()

def _hook(event, args):
    if event == "open":
        path, mode, flags = args
        writing = (mode and set(mode) & set("wax+")) or (flags or 0) & (os.O_WRONLY | os.O_RDWR | os.O_CREAT)
        paths = [path] if writing else []
    elif event == "os.mkdir":
        paths = [args[0]] if args[2] in (-1, None) else []
    elif event in ("os.remove", "os.rmdir"):
        paths = [args[0]] if args[1] in (-1, None) else []
    elif event == "os.rename":
        paths = [p for p, fd in ((args[0], args[2]), (args[1], args[3])) if fd in (-1, None)]
    else:
        return
    for p in paths:
        if isinstance(p, int):
            continue
        full = os.path.abspath(os.fsdecode(p))
        if full != _work and not full.startswith((_work + os.sep, "/dev/")) and full != os.devnull:
            _out.write(f"{event} {full}\n")
            _out.flush()

sys.addaudithook(_hook)
'''

FILL = r'''
import re, zipfile
def fill(path, results):
    with zipfile.ZipFile(path) as z:
        data = {n: z.read(n) for n in z.namelist()}
    for n, vals in results.items():
        def put(m, vals=vals):
            v = vals[m[1]]
            t = ' t="str"' if isinstance(v, str) else ""
            return f'<c r="{m[1]}"{t}>{m[2]}<v>{v}</v></c>'
        data[n] = re.sub(r'<c r="([A-Z]+\d+)"[^>]*>(<f>[^<]*</f>)<v ?/?>(?:</v>)?</c>', put, data[n].decode()).encode()
    data["xl/workbook.xml"] = re.sub(rb"<calcPr[^>]*>", b'<calcPr calcId="191029"/>', data["xl/workbook.xml"])      # Excel が保存した印
    with zipfile.ZipFile(path, "w") as z:
        for n, v in data.items():
            z.writestr(n, v)
'''

BUILD = r'''
import openpyxl
def build(path):
    wb = openpyxl.Workbook()
    a = wb.active
    a.title = "入力"
    a.append(["品目", "基準値", "数量"])
    for i in range(1, 6):
        a.append([f"品{i}", i * 10, i])
    b = wb.create_sheet("集計")
    b.append(["品目", "小計"])
    for i in range(2, 7):
        b.append([f"=入力!A{i}", f"=入力!B{i}*入力!C{i}"])
    b["B8"] = "=SUM(B2:B6)"
    wb.create_sheet("まとめ")["B1"] = "=集計!B8*1.1"
    wb.save(path)
'''

RESULTS = {
    "xl/worksheets/sheet2.xml": {**{f"A{i}": f"品{i - 1}" for i in range(2, 7)},
                                 "B2": 10, "B3": 40, "B4": 90, "B5": 160, "B6": 250, "B8": 550},
    "xl/worksheets/sheet3.xml": {"B1": 605},
}

_ns: dict = {}
exec(BUILD + FILL, _ns)
build, fill = _ns["build"], _ns["fill"]


class Work:
    """作業フォルダ1つと、その中でハーネスを動かす手段。"""

    def __init__(self, tmp: Path):
        self.tmp, self.dir = tmp, tmp / "work"
        self.log = tmp / "writes.log"
        for d in ("work", "hook", "emptybin", "home"):
            (tmp / d).mkdir()
        (tmp / "hook" / "sitecustomize.py").write_text(HOOK, encoding="utf-8")
        shutil.copyfile(HARNESS, self.dir / HARNESS.name)
        missing = str(tmp / "no_such_tmp")
        self.env = {"PATH": str(tmp / "emptybin"), "TMPDIR": missing, "TEMP": missing, "TMP": missing,
                    "HOME": str(tmp / "home"), "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8",
                    "PYTHONPATH": str(tmp / "hook"), "T_WORK": str(self.dir), "T_LOG": str(self.log)}
        self.log.write_text("", encoding="utf-8")
        self.before = self.outside()

    def outside(self):
        return sorted(p.relative_to(self.tmp).as_posix() for p in self.tmp.rglob("*")
                      if p != self.dir and self.dir not in p.parents)

    def run(self, *args, code=None):
        r = subprocess.run([sys.executable, HARNESS.name, *args], cwd=self.dir, env=self.env, capture_output=True,
                           text=True, encoding="utf-8", errors="replace", timeout=120)
        r.all = r.stdout + r.stderr
        assert "Traceback" not in r.all, r.all
        assert r.returncode in (0, 1, 2), r.all
        if code is not None:
            assert r.returncode == code, f"{args} → {r.returncode}\n{r.all}"
        return r

    def history(self) -> dict:
        """履歴のファイル。名前（history_ を除いたもの）→ 場所。"""
        return {p.name[len("history_"):]: p for p in self.dir.glob("history_*")}

    def assert_contained(self):
        writes = self.log.read_text(encoding="utf-8").splitlines()
        assert "loaded" in writes, "書き込みの監視が読み込まれていない"
        assert [w for w in writes if w != "loaded"] == []
        assert self.outside() == self.before
        assert [p.relative_to(self.dir).as_posix() for p in self.dir.rglob("*") if p.is_dir()] == []
        assert list(self.dir.rglob("*tmp_*")) == []

    @property
    def book(self):
        return self.dir / "book.xlsx"

    def add_line(self, item, line):
        p = self.dir / "spec.md"
        s, n = re.subn(rf"(## {item} [^\n]*\n- 範囲: [^\n]*\n)", lambda m: m[1] + line + "\n", p.read_text(encoding="utf-8"))
        assert n == 1, f"{item} が spec.md に無い"
        p.write_text(s, encoding="utf-8")

    def expect_values(self):
        self.add_line("R2", "- 確認: 集計!B8 = 550")
        self.add_line("R3", "- 確認: まとめ!B1 = 605 ± 0.001")
        for i in ("R2", "R3"):
            self.run("confirm", i, "手計算で確かめた", code=0)

    def edit(self, change):
        wb = openpyxl.load_workbook(self.book)
        change(wb)
        wb.save(self.book)


@pytest.fixture
def work(tmp_path):
    return Work(tmp_path)


def lines(text, start):
    return [x for x in text.splitlines() if x.startswith(start)]


def must_review(out):
    return re.findall(r"R\d+", out.split("見直す設計項目")[1].split("結果が変わりうる設計項目")[0])


def started(work, prepare=None):
    """（必要ならブックを足してから）init し、確認の値を書いて confirm したところまで。"""
    build(work.book)
    if prepare:
        work.edit(prepare)
    work.run("init", "book.xlsx", code=0)
    work.expect_values()
    return work


# ---- 1. 制約の再現 ------------------------------------------------------------
@pytest.mark.parametrize("use_py", [False, True], ids=["xlsx", "py"])
def test_all_commands_stay_inside_work_folder(work, use_py):
    assert all(shutil.which(x, path=work.env["PATH"]) is None for x in ("git", "soffice", "libreoffice"))
    assert not Path(work.env["TMPDIR"]).exists()
    if use_py:
        src = f"import sys\n{BUILD}{FILL}\nbuild(sys.argv[1])\nfill(sys.argv[1], {RESULTS!r})\n"
        (work.dir / "make.py").write_text(src, encoding="utf-8")
        work.run("init", "book.xlsx", "--py", "make.py", code=0)
    else:
        build(work.book)
        fill(work.book, RESULTS)
        work.run("init", "book.xlsx", code=0)
    first = {"0001_book.xlsx", "0001_spec.md", "state.json", "LOG.md", "pack.txt", "results.json"} | ({"0001_make.py.txt"} if use_py else set())
    assert set(work.history()) == first
    work.run("brief", "基準値を見直す", code=0)
    work.run("impact", code=0)
    work.expect_values()
    work.run("check", code=0)
    work.run("save", "確認の値を足した", code=0)
    assert (work.dir / "history_0002_book.xlsx").read_bytes() == work.book.read_bytes()
    spec = work.dir / "spec.md"
    spec.write_text(spec.read_text(encoding="utf-8") + "\n控えのメモ\n", encoding="utf-8")
    work.run("save", "途中の控え", "--wip", code=0)
    assert (work.dir / "history_0003_spec.md").read_bytes() == spec.read_bytes()
    work.run("diff", "1", "3", code=0)
    assert "途中の控え" in work.run("log", code=0).stdout
    spec.write_text("未保存の書きかけ\n", encoding="utf-8")
    work.run("restore", "1", code=0)
    text = spec.read_text(encoding="utf-8")      # 覚えた数字だけは、戻しても引き継ぐ
    assert "書きかけ" not in text and "控えのメモ" not in text and [x for x in text.splitlines() if "確認:" not in x] == [
        x for x in (work.dir / "history_0001_spec.md").read_text(encoding="utf-8").splitlines() if "確認:" not in x]
    kept = [p for n, p in work.history().items() if re.fullmatch(r"replaced_\d.*_spec\.md", n)]
    assert [p.read_text(encoding="utf-8") for p in kept] == ["未保存の書きかけ\n"]
    assert all(p.is_file() for p in work.dir.iterdir())
    work.assert_contained()


# ---- 2. 計算結果 --------------------------------------------------------------
def test_book_without_results_is_unverified(work):
    started(work)
    r = work.run("check", code=2)
    assert "Excel で開いて上書き保存" in r.stdout
    work.assert_contained()


def test_book_with_saved_results_passes(work):
    started(work)
    fill(work.book, RESULTS)
    work.run("check", code=0)
    work.assert_contained()


# ---- 3. 入力規則 ---------------------------------------------------------------
def add_dv(wb, sheet="入力", ref="B2:B6", **kw):
    kw = kw or {"type": "whole", "operator": "between", "formula1": "0", "formula2": "1000"}
    dv = DataValidation(**kw)
    dv.add(ref)
    wb[sheet].add_data_validation(dv)


def clear_dv(wb):
    wb["入力"].data_validations.dataValidation = []


@pytest.mark.parametrize("kwargs, where", [
    ({"type": "whole", "operator": "between", "formula1": "0", "formula2": "500"}, "入力!B2:B6"),
    ({"type": "decimal", "operator": "between", "formula1": "0", "formula2": "1000"}, "入力!B2:B6"),
    ({"ref": "B2:B4", "type": "whole", "operator": "between", "formula1": "0", "formula2": "1000"}, "入力!B(2:B4|2:B6|5:B6)"),
    (None, "入力!B2:B6"),
], ids=["condition", "type", "range", "removed"])
def test_validation_change_is_shown_and_needs_review(work, kwargs, where):
    started(work, add_dv)

    def change(wb):
        clear_dv(wb)
        if kwargs:
            add_dv(wb, **kwargs)
    work.edit(change)
    out = work.run("impact", code=0).stdout
    assert re.search(rf"^入力規則 {where}: .+ → .+$", out, re.M), out
    assert must_review(out) == ["R1"]
    r = work.run("check", code=1)
    assert any("R1" in x for x in lines(r.stdout, "NG")), r.stdout


def test_validation_moved_to_another_sheet_is_shown(work):
    started(work, add_dv)

    def change(wb):
        clear_dv(wb)
        add_dv(wb, sheet="集計")
    work.edit(change)
    out = work.run("impact", code=0).stdout
    assert re.search(r"^入力規則 (入力|集計)!B2:B6: .+ → .+$", out, re.M), out
    assert {"R1", "R2"} <= set(must_review(out))


@pytest.mark.parametrize("formula, reason", [("無い!$A$1:$A$3", "無いシート"), ("nashi", "無い名前")])
def test_validation_with_missing_reference_is_ng(work, formula, reason):
    started(work)
    work.edit(lambda wb: add_dv(wb, type="list", formula1=formula))
    r = work.run("check", code=1)
    assert any("入力規則" in x and reason in x for x in lines(r.stdout, "NG")), r.stdout


def test_valid_validation_is_not_ng(work):
    started(work, lambda wb: add_dv(wb, type="list", formula1='"a,b,c"'))
    fill(work.book, RESULTS)
    work.run("check", code=0)


# ---- 3. 定義名 -----------------------------------------------------------------
def test_changed_defined_name_is_shown(work):
    def define(text):
        def change(wb):
            wb.defined_names["倍率"] = DefinedName("倍率", attr_text=text)
            wb["まとめ"]["B1"] = "=集計!B8*倍率"
        return change
    started(work, define("1.1"))
    work.edit(define("1.08"))
    out = work.run("impact", code=0).stdout
    assert re.search(r"^名前 倍率: 1\.1 → 1\.08$", out, re.M), out
    assert "R3" in must_review(out)


def test_added_defined_name_is_shown(work):
    started(work)

    def change(wb):
        wb.defined_names["予備"] = DefinedName("予備", attr_text="入力!$B$2")
    work.edit(change)
    out = work.run("impact", code=0).stdout
    assert re.search(r"^名前 予備: .+ → 入力!\$B\$2$", out, re.M), out


# ---- 3. マクロ -----------------------------------------------------------------
def vba(work, name="vba_x.txt", body='Sub A()\n  Worksheets("入力").Range("A1").Value = 1\nEnd Sub\n'):
    (work.dir / name).write_text(body, encoding="utf-8")


def with_macro(work, **kw):
    build(work.book)
    vba(work, **kw)
    work.run("init", "book.xlsx", code=0)
    work.expect_values()
    work.add_line("R1", "- マクロ: vba_x.txt")
    work.run("confirm", "R1", "VBA を読んで確かめた", code=0)
    fill(work.book, RESULTS)
    return work


def test_xlsm_init_is_refused(work):
    build(work.dir / "book.xlsm")
    r = work.run("init", "book.xlsm", code=1)
    assert "マクロ" in r.all
    assert not work.history()
    work.assert_contained()


def test_macro_inside_book_is_ng(work):
    started(work)
    with zipfile.ZipFile(work.book, "a") as z:
        z.writestr("xl/vbaProject.bin", b"dummy")
    r = work.run("check", code=1)
    assert any("マクロ" in x for x in lines(r.stdout, "NG")), r.stdout


def test_vba_source_is_versioned_and_restored(work):
    with_macro(work)
    original = (work.dir / "vba_x.txt").read_bytes()
    assert (work.dir / "history_0001_vba_x.txt").read_bytes() == original
    work.run("save", "マクロを項目に書いた", code=0)
    assert (work.dir / "history_0002_vba_x.txt").read_bytes() == original
    vba(work, body="Sub B()\nEnd Sub\n")
    work.run("restore", "2", code=0)
    assert (work.dir / "vba_x.txt").read_bytes() == original
    work.assert_contained()


def test_macro_is_always_noted_as_not_run(work):
    with_macro(work)
    r = work.run("check", code=0)
    assert any("マクロ" in x and "本人" in x for x in lines(r.stdout, "注意")), r.stdout


def test_vba_not_written_in_spec_is_ng(work):
    started(work)
    vba(work)
    r = work.run("check", code=1)
    assert any("vba_x.txt" in x for x in lines(r.stdout, "NG")), r.stdout


def test_vba_written_but_missing_is_ng(work):
    started(work)
    work.add_line("R1", "- マクロ: vba_y.txt")
    work.run("confirm", "R1", "マクロの行を足した")
    r = work.run("check", code=1)
    assert any("vba_y.txt" in x for x in lines(r.stdout, "NG")), r.stdout


@pytest.mark.parametrize("call", ["Worksheets", "Sheets"])
def test_vba_referring_to_missing_sheet_is_ng(work, call):
    with_macro(work, body=f'Sub A()\n  {call}("幻の表").Range("A1").Value = 1\nEnd Sub\n')
    r = work.run("check", code=1)
    assert any("幻の表" in x for x in lines(r.stdout, "NG")), r.stdout


def test_changed_vba_needs_review(work):
    with_macro(work)
    work.run("save", "マクロを項目に書いた", code=0)
    vba(work, body='Sub A()\n  Worksheets("入力").Range("A1").Value = 2\nEnd Sub\n')
    assert must_review(work.run("impact", code=0).stdout) == ["R1"]
    r = work.run("check", code=1)
    assert any("R1" in x for x in lines(r.stdout, "NG")), r.stdout
