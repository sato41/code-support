"""Excel（.xlsx）を、それを作り直す Python コード（.py）に変換する。

  python xlsx2py.py 元.xlsx [出力.py]      既定の出力は 元_build.py

出てくる .py は標準ライブラリと openpyxl だけで動く。最後に .py を実際に動かし、できた Excel を元と全セル比べて違いを出す。
違いか、変換できないもの（マクロなど）があれば終了コード 1。出力の名前の .py が既にあれば、上書きせずに止まる。
.py が保存されない環境のために、同じ中身の .py.txt も並べて残す（この道具も xlsx2py.py.txt のまま動く）。
"""
import datetime as dt
import inspect
import os
import re
import subprocess
import sys
import tempfile
import warnings
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.cell.cell import ERROR_CODES
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.descriptors import Alias
from openpyxl.descriptors.nested import NestedText
from openpyxl.descriptors.serialisable import Serialisable
from openpyxl.formula.translate import Translator
from openpyxl.styles.proxy import StyleProxy
from openpyxl.utils import get_column_letter as CL
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet._reader import WorksheetReader, WorkSheetParser
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.dimensions import RowDimension
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
from openpyxl.xml.functions import tostring

# openpyxl は、グラフの空の文字を読むと None という文字に変える。空のまま読む
NestedText.from_tree = lambda self, node: node.text or ("" if self.expected_type is str else None)

HEAD = '''"""{name} を作り直すコード（xlsx2py.py が変換した）。Python 3.9 以上と openpyxl だけで動く。

使い方: python {py} [出力先.xlsx]      既定は今いるフォルダの {name}
シートごとに関数が1つ。put＝値と式、fill＝1つ目の式を下へコピー、style＝書式（番号は STYLES）、look＝行や列まるごとの書式。
"""
import datetime
import sys

import openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart.chartspace import ChartSpace
from openpyxl.chart.reader import read_chart
from openpyxl.comments import Comment
from openpyxl.descriptors.nested import NestedText
from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor, OneCellAnchor, TwoCellAnchor
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Color, Font, GradientFill, PatternFill, Protection, Side
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.xml.functions import fromstring

# openpyxl は、グラフの空の文字を読むと None という文字に変える。空のまま読む
NestedText.from_tree = lambda self, node: node.text or ("" if self.expected_type is str else None)


def put(ws, start, rows):
    """start を左上にして値と式を入れる。None は飛ばす。"""
    col, row = coordinate_from_string(start)
    col = column_index_from_string(col)
    for i, line in enumerate(rows):
        for j, v in enumerate(line):
            if v is not None:
                ws.cell(row + i, col + j).value = v


def fill(ws, start, last_row, formula):
    """start の式を last_row まで下へコピーする（Excel のコピーと同じく参照がずれる）。"""
    col, row = coordinate_from_string(start)
    for r in range(row, last_row + 1):
        ws[f"{{col}}{{r}}"] = Translator(formula, origin=start).translate_formula(f"{{col}}{{r}}")


def text(ws, cell, s, kind="s"):
    """= で始まる文字や #N/A などの文字を、式やエラー値でなく文字として入れる（kind が "e" ならエラー値として）。"""
    ws[cell].value = s
    ws[cell].data_type = kind


def style(ws, n, ranges):
    font, fill_, border, alignment, number_format, protection = STYLES[n]
    for rng in ranges.split():
        cells = ws[rng]
        for line in cells if isinstance(cells, tuple) else ((cells,),):
            for c in line:
                c.font, c.fill, c.border, c.alignment, c.number_format, c.protection = font, fill_, border, alignment, number_format, protection


def look(dims, n, keys):
    """行（"3:5 8"）や列（"B D"）まるごとの書式。値の無いセルの色など。"""
    for k in keys.split():
        a, _, b = k.partition(":")
        for i in range(int(a), int(b or a) + 1) if a.isdigit() else [a]:
            d = dims[i]
            d.font, d.fill, d.border, d.alignment, d.number_format, d.protection = STYLES[n]


def chart(ws, anchor, xml):
    ch = read_chart(ChartSpace.from_tree(fromstring(xml)))
    ch.anchor = anchor
    ws.add_chart(ch)

'''

TAIL = '''

def build(out):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
{book}
    wb.save(out)


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else {name!r}
    build(out)
    try:
        sys.stdout.reconfigure(errors="replace")
    except AttributeError:
        pass
    print("作った:", out)
'''


def parse_row(self, row, inner=WorkSheetParser.parse_row):
    """customFormat の無い行の書式番号は、Excel では効かない。openpyxl は区別せずに読むので、読む前に外す。"""
    if row.get("customFormat") not in ("1", "true"):
        row.attrib.pop("s", None)
    elif row.get("s") is None:                                                              # 標準の書式（0番）が効いている行
        row.set("s", "0")
    return inner(self, row)


def bind_hyperlinks(self, inner=WorksheetReader.bind_hyperlinks):
    """openpyxl は、空のセルのリンクを読むとリンク先を値に入れる。元に無い文字なので消す。"""
    full = {k for k, c in self.ws._cells.items() if c.value is not None}
    inner(self)
    for k, c in self.ws._cells.items():
        if k not in full and c.hyperlink:
            c.value = None


def bind_merged_cells(self):
    """openpyxl は、結合の左上以外の値と書式を読むときに捨てる。Excel では隠れて見えないだけで、式からは使われるので残す。"""
    if self.parser.merged_cells:
        self.ws.merged_cells = MultiCellRange([CellRange(m.ref) for m in self.parser.merged_cells.mergeCell])


WorkSheetParser.parse_row, WorksheetReader.bind_hyperlinks, WorksheetReader.bind_merged_cells = parse_row, bind_hyperlinks, bind_merged_cells


class Code:
    def __init__(self):
        self.imports = set()

    def obj(self, v):
        """値を Python の式にする。openpyxl の部品はコンストラクタの形で書く。"""
        if isinstance(v, StyleProxy):
            v = v._StyleProxy__target
        if isinstance(v, CellRichText):
            return "CellRichText([" + ", ".join(self.obj(x) for x in v) + "])"
        if isinstance(v, TextBlock):
            return f"TextBlock({self.obj(v.font)}, {v.text!r})"
        if isinstance(v, ArrayFormula):
            return f"ArrayFormula({v.ref!r}, {v.text!r})"
        if isinstance(v, (list, tuple)):
            return "[" + ", ".join(self.obj(x) for x in v) + "]"
        if isinstance(v, Serialisable):
            cls = type(v)
            if cls.__name__ not in HEAD:
                self.imports.add(f"from {cls.__module__} import {cls.__name__}")
            args = []
            for n, p in list(inspect.signature(cls.__init__).parameters.items())[1:]:
                if p.kind in (p.VAR_KEYWORD, p.VAR_POSITIONAL) or n == "extLst" or isinstance(inspect.getattr_static(cls, n, None), Alias):
                    continue
                x = getattr(v, n, None)
                if cls.__name__ == "Color" and n not in ("type", "tint") and n != v.type:
                    continue                                       # 色は rgb・theme・indexed のどれか1つだけ
                if cls.__name__ == "Color" and n == "type":
                    continue
                default = None if p.default is p.empty else p.default
                if x is None and default is None or type(x) is type(default) and x == default:
                    continue
                args.append(f"{n}={self.obj(x)}")
            return f"{cls.__name__}({', '.join(args)})"
        if hasattr(v, "ranges") and hasattr(v, "sorted"):         # MultiCellRange
            return repr(str(v))
        if isinstance(v, (str, int, float, bool, type(None), dt.date, dt.time, dt.timedelta)):
            return repr(v)
        raise TypeError(f"書き方が分からない: {type(v)}")


def xml(tree):
    return tostring(tree).decode() if isinstance(tostring(tree), bytes) else tostring(tree)


def rects(cells):
    """(行, 列) の集まりを、できるだけ大きい四角の並びにする。"""
    runs, out = {}, []
    for r, c in sorted(cells):
        runs.setdefault(r, []).append(c)
    live = {}
    for r in sorted(runs):
        cs, spans = runs[r], []
        for c in cs:
            if spans and spans[-1][1] == c - 1:
                spans[-1][1] = c
            else:
                spans.append([c, c])
        now = {}
        for a, b in spans:
            top = live.pop((a, b), None)
            now[(a, b)] = [top[0], r] if top and top[1] == r - 1 else [r, r]
            if top and top[1] != r - 1:
                out.append((top[0], a, top[1], b))
        out += [(t0, a, t1, b) for (a, b), (t0, t1) in live.items()]
        live = now
    out += [(t0, a, t1, b) for (a, b), (t0, t1) in live.items()]
    return " ".join(f"{CL(a)}{r0}" if (r0, a) == (r1, b) else f"{CL(a)}{r0}:{CL(b)}{r1}" for r0, a, r1, b in sorted(out))


def attrs(code, target, obj, names):
    """既定と違う属性だけを代入文にする。"""
    base = type(obj)()
    return [f"{target}.{n} = {code.obj(getattr(obj, n))}" for n in names if getattr(obj, n, None) != getattr(base, n, None)]


LOOK = ("font", "fill", "border", "alignment", "number_format", "protection")


def number(code, styles, x):
    """セル・行・列の書式が、STYLES の何番か。"""
    if x._style not in styles["seen"]:
        t = [code.obj(getattr(x, n)) for n in LOOK]
        if look(code, x) == look(code, RowDimension(x.parent)):                             # 標準と同じ中身は openpyxl が書かず、下の行や列の色が出てしまう
            t[3] = "Alignment(horizontal='general')"
        styles["seen"][x._style] = "(" + ", ".join(t) + ")"
    return styles["ids"].setdefault(styles["seen"][x._style], len(styles["ids"]))


def look(code, x):
    """書式を比べられる形にする。"""
    return [norm(code.obj(getattr(x, n))).replace(", )", ")") for n in LOOK]


def sheet(ws, code, styles, lost):
    L, cells = [], dict(ws._cells)
    done, puts, fills, special, empty = set(), {}, [], [], 0
    formula = lambda x: x is not None and x.data_type == "f" and isinstance(x.value, str)      # noqa: E731
    for r, c in sorted(cells, key=lambda k: (k[1], k[0])):                                  # 同じ式が下へ続く所をまとめる
        cell = cells[r, c]
        if (r, c) in done or not formula(cell):
            continue
        e, col, tr = r, CL(c), Translator(cell.value, origin=cell.coordinate)
        while formula(cells.get((e + 1, c))) and tr.translate_formula(f"{col}{e + 1}") == cells[e + 1, c].value:
            e += 1
        if e - r >= 2:
            fills.append((r, c, f"fill(ws, {cell.coordinate!r}, {e}, {cell.value!r})"))
            done.update((q, c) for q in range(r, e + 1))
    for (r, c), cell in sorted(cells.items()):
        v = cell.value
        if v is None or (r, c) in done:
            continue
        if v == "":
            empty += 1                                                                      # openpyxl は空文字のセルを書けない
            continue
        if isinstance(v, DataTableFormula):
            lost.append(f"{ws.title}!{cell.coordinate}: データテーブル（What-If）の式")
        elif isinstance(v, str) and cell.data_type in ("s", "e") and (v.startswith("=") or (v in ERROR_CODES) != (cell.data_type == "e")):
            special.append(f"text(ws, {cell.coordinate!r}, {v!r})" if cell.data_type == "s" else f"text(ws, {cell.coordinate!r}, {v!r}, 'e')")
        else:
            puts.setdefault(r, []).append((c, code.obj(v)))
    blocks = []                                                                             # 横に続く値を1行に、同じ幅で下に続けば1つに
    for r, vs in sorted(puts.items()):
        run = []
        for c, t in vs + [(None, None)]:
            if run and c != run[-1][0] + 1:
                a, b, line = run[0][0], run[-1][0], "[" + ", ".join(t_ for _, t_ in run) + "]"
                hit = next((x for x in reversed(blocks[-60:]) if x[1] == a and x[2] == b and x[3] == r - 1), None)
                if hit:
                    hit[3] = r
                    hit[4].append(line)
                else:
                    blocks.append([r, a, b, r, [line]])
                run = []
            if c is not None:
                run.append((c, t))
    for r, a, b, e, lines in blocks:
        L.append(f"put(ws, '{CL(a)}{r}', [{lines[0]}])" if len(lines) == 1 else
                 f"put(ws, '{CL(a)}{r}', [\n        " + ",\n        ".join(lines) + "])")
    L += [t for _, _, t in sorted(fills)] + special
    by = {}                                                                                 # under＝書式のある列。その上や、書式のある行の上では、標準の書式のセルや行も書く
    under = {c: d for d in ws.column_dimensions.values() if d.has_style for c in range(d.min, d.max + 1)}
    for k, cell in cells.items():
        row = ws.row_dimensions[k[0]] if k[0] in ws.row_dimensions else None
        base = row if row is not None and row._style is not None else under.get(k[1])
        if cell._style is None and base is not None:                                        # メモやリンクだけで、セルとしては書かれていない所
            by.setdefault(number(code, styles, base), []).append(k)
        elif cell.has_style or base is not None or cell.value is None and cell.hyperlink:   # 書かれないセルのリンクは消える
            by.setdefault(number(code, styles, cell), []).append(k)
    L += [f"style(ws, {n}, {rects(ks)!r})" for n, ks in sorted(by.items())]
    for (r, c), cell in sorted(cells.items()):
        if cell.hyperlink:
            h = cell.hyperlink
            L.append(f"ws[{cell.coordinate!r}].hyperlink = {code.obj(h)}" if h.location else f"ws[{cell.coordinate!r}].hyperlink = {h.target!r}")
            L += [f"ws[{cell.coordinate!r}].value = None      # 上の行がリンク先を値に入れるので戻す"] * (cell.value is None)
        if cell.comment:
            m = cell.comment
            L.append(f"ws[{cell.coordinate!r}].comment = Comment({m.text!r}, {m.author!r}, height={m.height}, width={m.width})")
    for k, d in sorted(ws.column_dimensions.items(), key=lambda kv: kv[1].min or 0):
        t = f"ws.column_dimensions[{k!r}]"
        if d.min and d.max and d.max > d.min:
            L.append(f"{t}.min, {t}.max = {d.min}, {d.max}")
        L += [f"{t}.width = {d.width!r}"] * bool(d.customWidth or d.width != 13) + [f"{t}.hidden = True"] * bool(d.hidden) + [f"{t}.outlineLevel = {d.outlineLevel}"] * bool(d.outlineLevel)
    for k, d in sorted(ws.row_dimensions.items()):
        t = f"ws.row_dimensions[{k}]"
        L += [f"{t}.height = {d.height!r}"] * (d.height is not None) + [f"{t}.hidden = True"] * bool(d.hidden) + [f"{t}.outlineLevel = {d.outlineLevel}"] * bool(d.outlineLevel)
    for n, dims in (("column", ws.column_dimensions), ("row", ws.row_dimensions)):
        by = {}
        for k, d in sorted(dims.items(), key=lambda kv: kv[0] if n == "row" else kv[1].min or 0):
            if d.has_style or n == "row" and d._style is not None and under:
                ks = by.setdefault(number(code, styles, d), [])
                if n == "row" and ks and ks[-1][1] == k - 1:
                    ks[-1][1] = k
                else:
                    ks.append([k, k])
        L += [f"look(ws.{n}_dimensions, {i}, {' '.join(str(a) if a == b else f'{a}:{b}' for a, b in ks)!r})" for i, ks in sorted(by.items())]
    full = {k for k, c in cells.items() if c.value not in (None, "")}
    for m in sorted(ws.merged_cells.ranges, key=str):                                       # merge_cells は結合の下の値を消すので使わない
        small = (m.max_row - m.min_row + 1) * (m.max_col - m.min_col + 1) < len(full)
        hid = sorted(k for k in (m.cells if small else full) if k in full and k != (m.min_row, m.min_col) and m.min_row <= k[0] <= m.max_row and m.min_col <= k[1] <= m.max_col)
        note = "      # 下に隠れた値がある: " + " ".join(f"{CL(c)}{r}" for r, c in hid[:5]) + " ほか" * (len(hid) > 5)
        L.append(f"ws.merged_cells.add({str(m)!r})" + note * bool(hid))
    for dv in ws.data_validations.dataValidation:
        L.append(f"ws.add_data_validation({code.obj(dv)})")
    for rng in ws.conditional_formatting:
        L += [f"ws.conditional_formatting.add({str(rng.sqref)!r}, {code.obj(rule)})" for rule in rng.rules]
    L += [f"ws.add_table({code.obj(t)})" for t in ws.tables.values()]
    for n, d in ws.defined_names.items():
        L.append(f"ws.defined_names[{n!r}] = {code.obj(d)}")
    if ws.freeze_panes:
        L.append(f"ws.freeze_panes = {ws.freeze_panes!r}")
    if ws.auto_filter.ref:
        L.append(f"ws.auto_filter = {code.obj(ws.auto_filter)}" if ws.auto_filter.filterColumn else f"ws.auto_filter.ref = {ws.auto_filter.ref!r}")
    if ws.sheet_state != "visible":
        L.append(f"ws.sheet_state = {ws.sheet_state!r}")
    L += attrs(code, "ws.sheet_view", ws.sheet_view, ["showGridLines", "zoomScale", "zoomScaleNormal", "showZeros", "rightToLeft", "view", "tabSelected"])
    L += attrs(code, "ws.sheet_format", ws.sheet_format, ["defaultRowHeight", "defaultColWidth", "customHeight", "baseColWidth"])
    if ws.sheet_properties.tabColor:
        L.append(f"ws.sheet_properties.tabColor = {code.obj(ws.sheet_properties.tabColor)}")
    if ws.sheet_properties.pageSetUpPr:
        L.append(f"ws.sheet_properties.pageSetUpPr = {code.obj(ws.sheet_properties.pageSetUpPr)}")
    for n in ("orientation", "paperSize", "scale", "fitToWidth", "fitToHeight"):
        if getattr(ws.page_setup, n) is not None:
            L.append(f"ws.page_setup.{n} = {getattr(ws.page_setup, n)!r}")
    L += [f"ws.page_margins = {code.obj(ws.page_margins)}"]
    L += [f"ws.{n} = {getattr(ws, n)!r}" for n in ("print_title_rows", "print_title_cols") if getattr(ws, n)]
    if ws.print_area:
        area = re.sub(r"(^|,)[^,]*!", r"\1", str(ws.print_area)).replace("$", "")
        L.append(f"ws.print_area = {area!r}")
    for n in ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"):
        for side in ("left", "center", "right"):
            t = getattr(getattr(ws, n), side)
            L += [f"ws.{n}.{side}.{k} = {getattr(t, k)!r}" for k in ("text", "size", "font", "color") if getattr(t, k) is not None]
    L += [f"ws.HeaderFooter.{n} = {getattr(ws.HeaderFooter, n)!r}" for n in ("differentOddEven", "differentFirst") if getattr(ws.HeaderFooter, n)]
    L += attrs(code, "ws.print_options", ws.print_options, ["horizontalCentered", "verticalCentered", "gridLines", "headings"])
    for n, brk in (("row_breaks", ws.row_breaks), ("col_breaks", ws.col_breaks)):
        L += [f"ws.{n}.append({code.obj(b)})" for b in brk.brk]
    if ws.protection.sheet:
        L.append(f"ws.protection = {re.sub(r'password=[^,)]*(, )?', '', code.obj(ws.protection))}")
        if ws.protection.password:
            L.append(f"ws.protection.set_password({ws.protection.password!r}, already_hashed=True)")
    for ch in ws._charts:
        L.append(f"chart(ws, {code.obj(ch.anchor)},\n          {xml(ch._write())!r})")
    if empty:
        lost.append(f"{ws.title}: 空文字だけのセル {empty} 個（空のセルになる。見た目は同じ）")
    if ws._images:
        lost.append(f"{ws.title}: 画像 {len(ws._images)} 個")
    return L


def lost_parts(path):
    """openpyxl が読まない（＝変換で消える）もの。"""
    out = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        for word, label in (("vbaproject", "マクロ（VBA）"), ("pivottables/", "ピボットテーブル"), ("slicer", "スライサー"), ("externallinks/", "ほかのブックへのリンク"),
                            ("connections.xml", "外部データの接続"), ("activex", "ActiveX の部品"), ("ctrlprops/", "フォームの部品（ボタンなど）"), ("chartex", "新しい種類のグラフ"), ("diagrams/data", "SmartArt"), ("threadedcomments/", "会話型のコメント")):
            n = sum(word in x.lower() and not x.endswith(".rels") for x in names)
            if n:
                out.append(f"{label} {n} 個")
        cells = [z.read(x) for x in names if x == "xl/sharedStrings.xml" or x.startswith("xl/worksheets/sheet")]
        if any(b"PHONETIC(" in x for x in cells) and any(re.search(rb"<(?:\w+:)?rPh[ >]", x) for x in cells):      # ふりがなは多くのブックにあるので、使う式があるときだけ
            out.append("ふりがな（PHONETIC の結果が変わる）")
        sp = ext = 0
        for x in names:
            if x.startswith("xl/drawings/drawing"):
                sp += len(re.findall(rb"<(?:xdr|cdr):(?:sp|cxnSp|grpSp)[ >]", z.read(x)))
            elif x.startswith("xl/worksheets/sheet"):
                ext += bool(re.search(rb"<x14:(conditionalFormatting|dataValidation|sparkline)", z.read(x)))
        out += [f"図形・テキストボックス {sp} 個"] * bool(sp) + [f"新しい形の条件付き書式・入力規則・スパークライン（{ext} シート）"] * bool(ext)
        out += ["動的配列（スピル）の式"] * ("xl/metadata.xml" in names)
    return out


SPLIT = 60000                                                                               # これより長いコードは分ける
PARTS = '''
# シートごとのコード。同じ場所の .py か .py.txt を読み込む
for _name in {names!r}:
    _path = os.path.join(os.path.dirname(os.path.abspath(__file__)), _name)
    _path = _path if os.path.exists(_path) else _path + ".txt"
    with open(_path, encoding="utf-8") as _f:
        exec(compile(_f.read(), _path, "exec"), globals())
'''


def convert(src, dst):
    with warnings.catch_warnings(record=True) as warned:                                    # openpyxl が読めずに捨てたもの
        warnings.simplefilter("always")
        wb = openpyxl.load_workbook(src, rich_text=True)
    code, styles, lost = Code(), {"ids": {}, "seen": {}}, lost_parts(src)
    for m in dict.fromkeys(str(w.message).strip() for w in warned):
        lost.append("ヘッダー・フッターの一部" if "header or footer" in m else f"openpyxl の警告「{m}」")
    funcs, book = [], []
    if wb.epoch == CALENDAR_MAC_1904:
        code.imports.add("from openpyxl.utils.datetime import CALENDAR_MAC_1904")
        book.append("wb.epoch = CALENDAR_MAC_1904      # 日付を1904年から数えるブック")
    base = code.obj(wb._fonts[0])                                                           # 列幅の単位は標準の字で決まる
    book.append(f"wb._fonts = IndexedList([{base}])")
    book.append(f"wb._named_styles['Normal'].font = {base}")
    for i, name in enumerate(wb.sheetnames, 1):
        ws = wb[name]
        if ws not in wb.worksheets:
            lost.append(f"{name}: グラフだけのシート")
            continue
        body = sheet(ws, code, styles, lost)
        funcs.append(f"\ndef sheet_{i}(ws):\n    \"\"\"{name.replace(chr(34), '')}\"\"\"\n    " + "\n    ".join(body) + "\n")
        book.append(f"sheet_{i}(wb.create_sheet({name!r}))")
    book += [f"wb.defined_names[{n!r}] = {code.obj(d)}" for n, d in wb.defined_names.items()]
    book.append(f"wb.active = {wb.sheetnames.index(wb.active.title) if wb.active else 0}")
    if wb.loaded_theme:
        t = wb.loaded_theme
        book.insert(0, f"wb.loaded_theme = {t if isinstance(t, bytes) else t.encode()!r}")
    if wb.calculation and (wb.calculation.iterate or wb.calculation.calcMode != "auto"):
        book.append(f"wb.calculation = {code.obj(wb.calculation)}")
    name = Path(src).with_suffix(".xlsx").name
    table = "\nSTYLES = [      # (字, 塗り, 罫線, 配置, 表示形式, 保護)\n" + "".join(f"    {x},\n" for x in styles["ids"]) + "]\n"
    head = HEAD.format(name=name, py=Path(dst).name)
    if code.imports:
        head = head.replace("\n\n\ndef put(", "\n" + "\n".join(sorted(code.imports)) + "\n\n\ndef put(", 1)
    dst, parts = Path(dst), []
    if len(funcs) > 1 and sum(map(len, funcs)) > SPLIT:                                     # 大きいときは、シートごとのファイルに分ける
        stem, ext = dst.name.split(".py")[0], ".py" + dst.name.partition(".py")[2]
        for n, fn in enumerate(funcs, 1):
            title = re.sub(r"[^\w]", "", fn.split('"""')[1])[:20]
            part = dst.with_name(f"{stem}_{n:02d}_{title}{ext}")
            if part.exists():
                raise FileExistsError(part)
            part.write_text(f"# {name} の一部。{dst.name} が読み込む。put＝値と式、fill＝下へコピー、style＝書式\n" + fn, encoding="utf-8")
            parts.append(part)
        funcs = [PARTS.format(names=[x.name.split(".py")[0] + ".py" for x in parts])]
        head = head.replace("import datetime\nimport sys\n", "import datetime\nimport os\nimport sys\n", 1)
    dst.write_text(head + table + "\n".join(funcs) + TAIL.format(book="    " + "\n    ".join(book), name=name), encoding="utf-8")
    return lost, parts


def norm(t):
    """見た目に関係ない書き方の差（小数の最後の桁、配置の False と空）をそろえる。"""
    t = re.sub(r"\d+\.\d{8,}", lambda m: f"{float(m[0]):.10g}", str(t))
    return re.sub(r"\w+=(False|0\.0|0|'general')(, |(?=\)))", "", t) if t.startswith("Alignment(") else t


def diff(a, b):
    """元とできた Excel の違い。"""
    A, B, out = openpyxl.load_workbook(a, rich_text=True), openpyxl.load_workbook(b, rich_text=True), []
    if [w.title for w in A.worksheets] != [w.title for w in B.worksheets]:
        return [f"シートの並び: {A.sheetnames} → {B.sheetnames}"]
    if A.epoch != B.epoch:
        out.append("日付の数え始め（1900年か1904年か）")
    code = Code()
    std = B._named_styles["Normal"].font if "Normal" in B._named_styles.names else None
    if not code.obj(A._fonts[0]) == code.obj(B._fonts[0]) == code.obj(std):
        out.append("標準の字（列幅の単位が変わる）")
    looks, kinds = {}, {}

    def extra(c):                                                                           # セルに付いたメモとリンク
        return c and c.comment and c.comment.text, c and c.hyperlink and (c.hyperlink.target, c.hyperlink.location)

    def seen(o):                                                                            # 書式に番号を付ける。見た目が同じなら同じ番号
        k = (id(o.parent.parent), tuple(o._style or ()))
        if k not in looks:
            looks[k] = kinds.setdefault(tuple(look(code, o)), f"書式{len(kinds) + 1}")
        return looks[k]

    for x, y in zip(A.worksheets, B.worksheets):
        n = {}
        cols = [{c: d for d in s.column_dimensions.values() if d.has_style for c in range(d.min, d.max + 1)} for s in (x, y)]

        def shown(i, k):                                                                    # そこに見えている書式。セル、行、列、標準の順
            s = (x, y)[i]
            for d in (s._cells.get(k), s.row_dimensions[k[0]] if k[0] in s.row_dimensions else None, cols[i].get(k[1])):
                if d is not None and d._style is not None:
                    return seen(d)
            return seen(RowDimension(s))
        for k in set(x._cells) | set(y._cells):
            p, q = x._cells.get(k), y._cells.get(k)
            u, v = (None if c is None or c.value == "" else c.value for c in (p, q))
            if code.obj(u) != code.obj(v) or isinstance(u, str) and p.data_type != q.data_type if not isinstance(u, DataTableFormula) else True:
                n.setdefault("値・式", []).append(k)
            if shown(0, k) != shown(1, k):
                n.setdefault("書式", []).append(k)
            if extra(p) != extra(q):
                n.setdefault("リンク・メモ", []).append(k)
        out += [f"{x.title}: {t} {len(ks)} か所（{', '.join(CL(c) + str(r) for r, c in sorted(ks)[:5])}）" for t, ks in n.items()]

        def dims(s):
            plain = seen(RowDimension(s))
            rows = {k: (d.height, d.hidden, None if d._style is None or seen(d) == plain and not any(cols) else seen(d)) for k, d in s.row_dimensions.items()}      # 標準の書式の行は、下に列の書式があるときだけ意味がある
            return {k: (d.width, d.hidden, d.min, d.max, seen(d)) for k, d in s.column_dimensions.items()}, {k: v for k, v in rows.items() if any(v)}
        for label, f in (("列幅・行の高さ・非表示・列や行まるごとの書式", dims), ("結合", lambda s: sorted(map(str, s.merged_cells.ranges))),
                         ("入力規則", lambda s: [code.obj(d) for d in s.data_validations.dataValidation]),
                         ("条件付き書式", lambda s: [(str(r.sqref), code.obj(q)) for r in s.conditional_formatting for q in r.rules]),
                         ("グラフ", lambda s: [(code.obj(c.anchor), xml(c._write())) for c in s._charts]), ("画像", lambda s: len(s._images)),
                         ("テーブル", lambda s: [code.obj(t) for t in s.tables.values()]), ("ウィンドウ枠・表示", lambda s: (s.freeze_panes, s.sheet_state, s.sheet_view.showGridLines, s.sheet_view.zoomScale)),
                         ("フィルター", lambda s: code.obj(s.auto_filter)), ("保護", lambda s: s.protection.sheet and code.obj(s.protection)),
                         ("印刷設定", lambda s: (str(s.print_area), s.print_title_rows, s.print_title_cols, code.obj(s.page_margins), s.HeaderFooter.to_tree() is not None and re.sub(r' different(First|OddEven)="(0|False|false)"', "", xml(s.HeaderFooter.to_tree())), [bool(getattr(s.print_options, n)) for n in ("horizontalCentered", "verticalCentered", "gridLines", "headings")] + [s.print_options.gridLinesSet is False],
                                             len(s.row_breaks.brk), len(s.col_breaks.brk), [getattr(s.page_setup, n) for n in ("orientation", "paperSize", "scale", "fitToWidth", "fitToHeight")]))):
            if norm(f(x)) != norm(f(y)):
                out.append(f"{x.title}: {label}")
    if {n: d.attr_text for n, d in A.defined_names.items()} != {n: d.attr_text for n, d in B.defined_names.items()}:
        out.append("名前の定義")
    texts = []
    for f in (a, b):      # openpyxl を通さずに、グラフの文字と参照を比べる
        with zipfile.ZipFile(f) as z:
            texts.append(sorted(t for n in z.namelist() if re.fullmatch(r"xl/(?:charts/chart|drawings/drawing)\d+\.xml", n)
                                for t in re.findall(rb"<(?:\w+:)?(?:t|f)(?: [^>]*)?>([^<]+)</", z.read(n))))
    if texts[0] != texts[1]:
        out.append(f"グラフの文字か参照（{len(set(texts[0]) ^ set(texts[1]))} 種類）")
    return out


def main(argv):
    warnings.simplefilter("ignore")                                                         # 警告は「変換できないもの」に出す
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):                                                       # 端末以外（AI やファイル）へは UTF-8 で出す。出せない文字があっても止まらない
            s.reconfigure(errors="replace") if s.isatty() else s.reconfigure(encoding="utf-8", errors="replace")
    if not 1 <= len(argv) <= 2 or argv[0] in ("-h", "--help"):
        print(__doc__)
        return 2
    src = Path(argv[0])
    dst = Path(argv[1]) if len(argv) == 2 else src.with_name(src.stem + "_build.py")
    text = dst.with_name(dst.name + ".txt") if dst.suffix == ".py" else None                 # .py を保存できない環境でも残るよう、同じ中身を並べる
    if text and text.exists():
        print(f"止めた: {text} は既にある。別の名前にするか、別の場所へ移してからやり直す", file=sys.stderr)
        return 1
    if dst.exists():                                                                        # 直したあとの .py を、元の Excel の中身で消さない
        print(f"止めた: {dst} は既にある。別の名前にするか、別の場所へ移してからやり直す", file=sys.stderr)
        return 1
    if not dst.parent.is_dir():
        print(f"止めた: {dst.parent} というフォルダが無い", file=sys.stderr)
        return 1
    try:
        openpyxl.load_workbook(src, read_only=True).close()
    except (OSError, KeyError, zipfile.BadZipFile, InvalidFileException) as e:
        print(f"止めた: {src} を開けない（.xls は先に Excel で .xlsx に保存する）: {str(e).splitlines()[0]}", file=sys.stderr)
        return 1
    with tempfile.TemporaryDirectory() as tmp:                                              # 途中で切られても、確かめていないコードを残さない
        draft = Path(tmp) / "code" / dst.name
        draft.parent.mkdir()
        lost, parts = convert(src, draft)
        made = [x for y in (draft, *parts) for x in ([dst.with_name(y.name)] + ([dst.with_name(y.name + ".txt")] if text else []))]
        if there := [x for x in made if x.exists()]:
            print(f"止めた: {there[0]} は既にある。別の名前にするか、別の場所へ移してからやり直す", file=sys.stderr)
            return 1
        out = os.path.join(tmp, "out.xlsx")
        # -I はユーザー単位で入れた openpyxl（pip install --user）を見ないので、いま使っている場所だけ足す
        boot = "import runpy, sys; sys.path.append(sys.argv.pop(1)); sys.argv.pop(0); runpy.run_path(sys.argv[0], run_name='__main__')"
        run = subprocess.run([sys.executable, "-I", "-c", boot, str(Path(openpyxl.__file__).parents[1]), str(draft), out], cwd=tmp, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if run.returncode:
            print(run.stderr[-2000:])
            print("出てきたコードが動かなかった（作った .py は残していない）")
            return 1
        bad = diff(src, out)
        for x in (draft, *parts):
            for name in [x.name] + ([x.name + ".txt"] if text else []):
                dst.with_name(name).write_bytes(x.read_bytes())
    print(f"作った: {dst}（{len(dst.read_text(encoding='utf-8').splitlines())} 行・{dst.stat().st_size // 1024} KB）")
    if parts:
        print(f"大きいので、シートごとに {len(parts)} 個へ分けた: {parts[0].name} など")
    print("変換できないもの: " + ("、".join(lost) if lost else "なし"))
    print("元との違い: " + ("\n  " + "\n  ".join(bad) if bad else "なし（全セルの値・式・書式を比べた）"))
    return 1 if lost or bad else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
