"""乱数で作ったブックと変更で、影響の見つけ方と関門を確かめる。正解は random_books.py が別の計算で出す。

回数を増やす: RANDOM_TRIALS=20 python -m pytest tests/test_random.py（1つの種類につき20回）
"""
import os
import re
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).parents[1] / "excel-work"))
sys.path.insert(0, str(Path(__file__).parent))
import excel_harness as h  # noqa: E402
import random_books as rb  # noqa: E402
from test_excel_harness import needs_office  # noqa: E402

TRIALS = int(os.environ.get("RANDOM_TRIALS", 1))
START = int(os.environ.get("RANDOM_START", 0))
CASES = [(kind, START + n * 100 + i) for i, kind in enumerate(rb.KINDS) for n in range(TRIALS)]


def pair(seed, kind):
    """(前のブック, 変えたブック)。その種類の変更を作れないブックなら、別のブックにする。"""
    for k in range(5):
        old = rb.Model(seed + k * 1_000_003)
        for _ in range(50):
            if new := old.change(kind):
                return old, new
    raise AssertionError("変更を作れない")


@pytest.mark.parametrize("kind,seed", [(k, s * 7 + j) for k, s in CASES for j in range(5)])
def test_every_change_and_every_moved_result_is_found(tmp_path, monkeypatch, kind, seed):
    monkeypatch.chdir(tmp_path)
    old, new = pair(seed, kind)
    old.save("book.xlsx")
    assert h.main(["init", "book.xlsx"]) == 0
    new.save("book.xlsx")
    ch, dep, _, _, others = h.impact(h.Project(tmp_path), h.Book(Path("book.xlsx")), h.read_spec(tmp_path)[1])
    wrote, moved = old.answer(new)
    assert set(ch) == wrote
    assert moved <= set(dep), "計算結果が変わったのに影響先に無い"
    word = {"名前": "名前 ", "入力規則": "入力規則 ", "グラフ": "グラフの数"}.get(kind)
    assert (len(others) == 1 and others[0].startswith(word)) if word else not others


@needs_office
@pytest.mark.parametrize("kind,seed", CASES)
def test_gate_stops_the_bad_and_passes_the_good(tmp_path, monkeypatch, capsys, kind, seed):
    monkeypatch.chdir(tmp_path)
    old, new = pair(seed, kind)
    old.save("book.xlsx")
    assert h.main(["init", "book.xlsx"]) == 0
    # 式のあるシートごとに、答えの分かっている値を1つ書く
    answers, watched = old.values(), set()
    text = Path("spec.md").read_text(encoding="utf-8")
    for s in old.sheets:
        forms = sorted(c for c, v in old.cells.items() if c[0] == s and isinstance(v, tuple))
        if forms:
            c = old.rnd.choice(forms)
            watched.add(c)
            text = re.sub(rf"(## R\d+ {re.escape(s)}\n- 範囲: .*\n)", lambda m: m[1] + f"- 確認: {rb.q(s)}!{h.a1(c).split('!')[-1]} = {answers[c]} ± 0.001\n", text)
    Path("spec.md").write_text(text, encoding="utf-8")

    def confirm_all():
        for i in h.read_spec(tmp_path)[1]:
            assert h.main(["confirm", i.id, "乱数の試験で確かめた"]) == 0

    def same_as_office(model):
        got = h.values(Path("book.xlsx"), h.Book(Path("book.xlsx")))[0]
        for c, v in model.values().items():
            g = got.get(c, 0)
            assert g == v or (not isinstance(v, str) and abs(g - v) < 1e-6), (c, model.text(c), g, v)
    confirm_all()
    capsys.readouterr()
    assert h.main(["save", "出発点"]) == 0, capsys.readouterr().out
    same_as_office(old)
    first = Path("book.xlsx").read_bytes()

    new.save("book.xlsx")
    same_as_office(new)
    used = kind != "名前" or any(n in str(old.text(c)) for c, v in old.cells.items() if isinstance(v, tuple)
                               for n in old.names if old.names[n] != new.names[n])
    p = h.Project(tmp_path)      # 前後の数字は、別に計算した正解と一致する
    book, items = h.Book(Path("book.xlsx")), h.read_spec(tmp_path)[1]
    lines = h.result_changes(p, book, items, h.values(Path("book.xlsx"), book)[0])[1]
    was, now = old.values(), new.values()
    forms = {c for m in (old, new) for c, v in m.cells.items() if isinstance(v, tuple)}
    assert len(lines) == len({c for c in forms if was.get(c) != now.get(c)}), lines
    harmless = kind in ("見た目", "何もしない") or not used
    assert (h.main(["save", "見直さずに通そうとする"]) == 0) == harmless, capsys.readouterr().out
    if not harmless:
        confirm_all()
        now = new.values()
        wrong = any(now[c] != answers[c] for c in watched)
        capsys.readouterr()
        assert (h.main(["save", "見直した"]) == 0) == (not wrong and kind not in ("式を値に", "グラフ", "割り算")), capsys.readouterr().out
    assert h.main(["restore", "2"]) == 0
    assert Path("book.xlsx").read_bytes() == first


@pytest.mark.parametrize("seed", range(START, START + 5 * TRIALS))
def test_converted_book_can_be_the_source(tmp_path, monkeypatch, capsys, seed):
    """xlsx2py で .py にしたものを、そのままハーネスの正本にできる。"""
    import xlsx2py
    monkeypatch.chdir(tmp_path)
    rb.Model(seed).save("book.xlsx")
    assert not xlsx2py.main(["book.xlsx", "make.py"]), capsys.readouterr().out
    assert h.main(["init", "book.xlsx", "--py", "make.py"]) == 0, capsys.readouterr().err
    Path("make.py").write_text(Path("make.py").read_text(encoding="utf-8") + "\n# 直した\n", encoding="utf-8")
    capsys.readouterr()
    assert h.main(["impact"]) == 0
    assert "変わったセル 0" in capsys.readouterr().out


@pytest.mark.parametrize("seed", range(START, START + 10 * TRIALS))
def test_changed_text_reaches_the_items_that_depend_on_it(tmp_path, monkeypatch, seed):
    """もとになる項目の文章だけが変わったとき、それを直接見ている項目だけを知らせ、確かめたら消える。"""
    monkeypatch.chdir(tmp_path)
    m = rb.Model(seed)
    m.save("book.xlsx")
    assert h.main(["init", "book.xlsx"]) == 0
    top = m.rnd.choice(m.sheets)
    text = Path("spec.md").read_text(encoding="utf-8")
    Path("spec.md").write_text(re.sub(rf"(## R\d+ {re.escape(top)}\n)", lambda x: x[1] + "- 決まりを変えた\n", text), encoding="utf-8")

    def below():
        items = h.read_spec(tmp_path)[1]
        return {i.title for i in h.below_changed_text(h.Project(tmp_path), items, h.Book(Path("book.xlsx")))}
    assert below() == {s for s in m.sheets if top in m.seen_by(s)}
    for i in h.read_spec(tmp_path)[1]:
        assert h.main(["confirm", i.id, "説明が合うのを確かめた"]) == 0
    assert below() == set()


@pytest.mark.parametrize("seed", range(START, START + 10 * TRIALS))
def test_every_cell_is_on_some_page(tmp_path, monkeypatch, seed):
    """小さく分けても、どのセルも、どこかのページに載るか「省いた」と書いてある。"""
    monkeypatch.chdir(tmp_path)
    m = rb.Model(seed)
    m.save("book.xlsx")
    assert h.main(["init", "book.xlsx"]) == 0
    p, book, items = h.Project(tmp_path), h.Book(Path("book.xlsx")), h.read_spec(tmp_path)[1]
    seen = set()
    for i in items:
        for page in h.item_pages(p, book, i, 700, h.item_head(book, items, i, h.links(book, items))):
            assert sum(len(x) + 1 for x in page) <= 700
            for x in page:
                for part in re.findall(r"(?:^|、)([A-Z]+\d+(?::[A-Z]+\d+)?)(?=、|: )", x) + re.findall(r"!([A-Z]+\d+:[A-Z]+\d+)\"）$", x):
                    seen |= set(book.pick([h.parse_ref(part, i.title)]))
    assert seen == set(book.cells)


@needs_office
@pytest.mark.parametrize("kind,seed", [(k, s + 40) for k, s in CASES])
def test_done_stops_the_bad_and_passes_the_good(tmp_path, monkeypatch, capsys, kind, seed):
    """done だけで進めたとき、壊れたものと、式の変更で動いた覚えた数字を止め、それ以外は通す。"""
    monkeypatch.chdir(tmp_path)
    old, new = pair(seed, kind)
    old.save("book.xlsx")
    assert h.main(["brief", "試す"]) == 0
    was, now = old.values(), new.values()
    c = old.rnd.choice(sorted(c for c, v in old.cells.items() if isinstance(v, tuple)))
    assert h.main(["ok", h.cell_name(c)]) == 0
    new.save("book.xlsx")
    capsys.readouterr()
    code = h.main(["done", "変えた"])
    out = capsys.readouterr().out
    if "前の版から変わっていない" in out:
        assert code == 1 and was == now, out
    elif kind in ("式を値に", "グラフ", "割り算"):
        assert code == 1, out
    elif kind in ("式", "名前", "消す") and was[c] != now[c]:      # 使っている入力が消えたときも、必ず聞く
        assert code == 1 and "覚えている数字が変わった" in out, out
    elif code and "が見ているのは" in out:      # 範囲を狭めた式は、入れ忘れかもしれないので聞く
        assert kind == "式" and "新しい式" in out, out
    else:
        assert code == 0, out
        assert h.read_test(next(t for i in h.read_spec(tmp_path)[1] for t in i.tests))[0][:3] == c
