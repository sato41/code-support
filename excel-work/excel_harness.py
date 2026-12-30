#!/usr/bin/env python3
"""AI に Excel を作らせる・直させるときのハーネス。このファイル1つ（Python 3.9 以上と openpyxl だけ）で動く。
git は要らない。1つのフォルダで1つのブックを扱い、そのフォルダの外には書かない。新しいフォルダも作らない。
履歴は、ブックと同じ場所に history_ で始まる名前で並べる（前の版の道具が作った history フォルダがあれば、そのまま使う）
（LibreOffice に計算させるときだけ、システムの一時フォルダを使い、終わったら消す）。
名前が .py のファイルを保存できない環境のために、.py には同じ中身の .py.txt を並べて残し、.py が消えていたらそこから戻す。
この道具も excel_harness.py.txt のまま動く（python excel_harness.py.txt brief …）。
マクロはブックに入れない。VBA のソースを vba_名前.txt に置いて版に残し、Excel への組み込みと実行は本人がする。

  python excel_harness.py init ブック.xlsx         今ある Excel を直していく
  python excel_harness.py init ブック.xlsx --py 作成.py   Excel を作る .py を正本にする（作成.py は出力先を1つ目の引数に取る）
  python excel_harness.py brief "頼みたいこと"       AI に渡す材料。小さいブックは全部、大きいブックは索引
  python excel_harness.py brief --id R2 [--page 2] | --cell 集計!B2:D9 | --find 言葉   索引から、要る所だけを読む
  python excel_harness.py brief "頼みたいこと" --files   同じ場所に、索引と項目ごとのファイル（brief_…md）を書く
  python excel_harness.py done "何をなぜ変えたか"   直したあとの仕上げ（点検・記録・保存・報告）を1回で済ませる
  python excel_harness.py ok まとめ!C9             本人が合っていると言った数字を覚える（式が壊れてこの数字が動くと done が止める）
  python excel_harness.py code ／ code --end      大きく作り直すとき、ブックをコードにして直す ／ 終わって Excel を直接直す形に戻す
  python excel_harness.py brief --code 集計!B8     .py を正本にしたとき、コードのどこを直せばよいかを引く（言葉でもよい）
  python excel_harness.py fix                     openpyxl が保存のときに「None」へ変えたグラフの空の文字を戻す
  python excel_harness.py trace 集計!C5           その数字がおかしいときの原因の候補と、変えたいときに直す所
  python excel_harness.py impact                  最後に合格した版から変わったセルと、式をたどった影響先・見直す設計項目
  python excel_harness.py confirm R2 "何を確かめたか"  設計項目と今の中身が合っていると記録する
  python excel_harness.py check                   点検（NG・未検証・注意）
  python excel_harness.py save "何をなぜ変えたか"   点検に通ったら版として残す（途中の控えは --wip）
  python excel_harness.py log ／ diff [版] [版] ／ restore 版

終了コード: 0＝合格、1＝NG がある、2＝未検証が残る（合格ではない）
Excel を書き換えるのは --py の作り直しと restore（今のファイルは history_replaced_日時_名前 に控えを残す）と、done・fix（openpyxl の保存で落ちた部品を戻す）だけ。
"""
from __future__ import annotations

import argparse
import ast
import base64
import bisect
import collections
import copy
import datetime
import difflib
import functools
import getpass
import gzip
import hashlib
import html
import io
import json
import math
import os
import posixpath
import itertools
import unicodedata
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import warnings
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

try:
    import openpyxl
    import openpyxl.cell._writer as cell_writer
    import openpyxl.reader.excel
    import openpyxl.worksheet._writer as sheet_writer
    from openpyxl.cell.cell import Cell as XlCell
    from openpyxl.cell.cell import MergedCell
    from openpyxl.cell.rich_text import CellRichText
    from openpyxl.cell.text import Text
    from openpyxl.formula import Tokenizer
    from openpyxl.utils import range_boundaries, FORMULAE, column_index_from_string, get_column_letter
    from openpyxl.utils.datetime import to_excel
    from openpyxl.packaging.relationship import Relationship
    from openpyxl.workbook._writer import WorkbookWriter
    from openpyxl.worksheet._reader import WorksheetReader, WorkSheetParser
    from openpyxl.worksheet.dimensions import ColumnDimension, DimensionHolder, RowDimension
    from openpyxl.worksheet.datavalidation import DataValidation, DataValidationList
    from openpyxl.worksheet.table import TableColumn
    from openpyxl.formatting.formatting import ConditionalFormatting
    from openpyxl.formatting.rule import Rule
    from openpyxl.styles.differential import DifferentialStyle
    from openpyxl.chart.chartspace import ChartSpace
    from openpyxl.chart.reader import read_chart
    from openpyxl.xml.functions import fromstring as xml_fromstring, tostring as xml_tostring
    from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
    from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
    from openpyxl.worksheet.worksheet import Worksheet
    from openpyxl.writer.excel import ExcelWriter
    from openpyxl.xml.functions import Element, SubElement, iterparse, whitespace
except ImportError:
    sys.exit("openpyxl 3.1 以上が要る。pip install -U openpyxl を実行する")

SPEC, HISTORY = "spec.md", "history"
MAX_ROW, MAX_COL = 1048576, 16384
Cell = tuple      # (シート, 行, 列)
Box = tuple       # (シート, 上, 左, 下, 右)
ERRORS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!")
# ファイルの中では _xlfn. を付けないと Excel が #NAME? にする関数（openpyxl は付けてくれない）
NEEDS_PREFIX = set("""XLOOKUP XMATCH LET LAMBDA FILTER SORT SORTBY UNIQUE SEQUENCE RANDARRAY TEXTJOIN CONCAT IFS SWITCH MAXIFS MINIFS
TEXTSPLIT TEXTBEFORE TEXTAFTER VSTACK HSTACK TOCOL TOROW WRAPROWS WRAPCOLS TAKE DROP CHOOSECOLS CHOOSEROWS EXPAND BYROW BYCOL MAP
REDUCE SCAN MAKEARRAY IFNA XOR DAYS ISOWEEKNUM NUMBERVALUE FORMULATEXT ISFORMULA SHEET SHEETS NORM.DIST NORM.S.DIST NORM.INV
NORM.S.INV STDEV.S STDEV.P VAR.S VAR.P PERCENTILE.INC PERCENTILE.EXC QUARTILE.INC RANK.EQ RANK.AVG FORECAST.LINEAR
AGGREGATE CEILING.MATH FLOOR.MATH CEILING.PRECISE FLOOR.PRECISE BASE DECIMAL ARABIC COMBINA PERMUTATIONA MUNIT SEC CSC COT ACOT SECH CSCH
COTH ACOTH BITAND BITOR BITXOR BITLSHIFT BITRSHIFT GAMMA GAUSS PHI SKEW.P MODE.SNGL MODE.MULT COVARIANCE.P COVARIANCE.S CONFIDENCE.NORM
CONFIDENCE.T T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST CHISQ.DIST CHISQ.DIST.RT CHISQ.INV
CHISQ.INV.RT CHISQ.TEST BINOM.DIST BINOM.INV NEGBINOM.DIST POISSON.DIST EXPON.DIST GAMMA.DIST GAMMA.INV GAMMALN.PRECISE BETA.DIST BETA.INV
LOGNORM.DIST LOGNORM.INV WEIBULL.DIST HYPGEOM.DIST Z.TEST ERF.PRECISE ERFC.PRECISE QUARTILE.EXC PERCENTRANK.INC PERCENTRANK.EXC PDURATION
RRI UNICHAR UNICODE ENCODEURL FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT BINOM.DIST.RANGE ARRAYTOTEXT
VALUETOTEXT IMAGE FILTERXML WEBSERVICE ISOMITTED IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN""".split())
NEEDS_XLWS = {"FILTER", "SORT"}      # _xlfn. に続けて _xlws. も要る関数
# LibreOffice 24.2.7.2 で実際に計算させて、できなかった関数。IFERROR で包むとエラーも出ず、違う値になる
OFFICE_CANNOT = set("""XLOOKUP XMATCH LET LAMBDA FILTER SORT SORTBY UNIQUE SEQUENCE RANDARRAY TEXTSPLIT TEXTBEFORE TEXTAFTER VSTACK HSTACK
TOCOL TOROW WRAPROWS WRAPCOLS TAKE DROP CHOOSECOLS CHOOSEROWS EXPAND BYROW BYCOL MAP REDUCE SCAN MAKEARRAY
ARRAYTOTEXT VALUETOTEXT GROUPBY PIVOTBY IMAGE PHONETIC REGEXTEST REGEXEXTRACT REGEXREPLACE TRIMRANGE PERCENTOF STOCKHISTORY
BINOM.DIST.RANGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN RTD CUBEVALUE CUBEMEMBER CUBESET CUBERANKEDMEMBER CUBESETCOUNT
CUBEMEMBERPROPERTY CUBEKPIMEMBER DATESTRING NUMBERSTRING DBCS YEN BAHTTEXT SINGLE ANCHORARRAY""".split())
ACROSS = re.compile(r"'[^'\[\]]*:[^'\[\]]*'!|[^\W\d]\w*:\w+!")      # シートをまたぐ範囲（'1月:3月'!A1）
KNOWN = FORMULAE | NEEDS_PREFIX | OFFICE_CANNOT | set("""IFERROR SUMIFS COUNTIFS AVERAGEIF AVERAGEIFS NETWORKDAYS.INTL WORKDAY.INTL DATEDIF ASC JIS DOLLAR
ERROR.TYPE ISO.CEILING LENB LEFTB MIDB RIGHTB FINDB SEARCHB REPLACEB GETPIVOTDATA""".split())
UNTRACEABLE = {"INDIRECT", "OFFSET"}
PARTIAL = {"INDEX", "OFFSET"}      # 書いてある範囲の一部か、よそだけを見る関数
POSITION_ONLY = {"ROW", "COLUMN", "ROWS", "COLUMNS"}      # 場所だけを使い、中身は見ない関数
WIP = "【途中・点検前】"
MODULE = Path(__file__).name.split(".py")[0]
TOOLS = {f"{MODULE}.py", f"{MODULE}.py.txt", "xlsx2py.py", "xlsx2py.py.txt"}      # 版に入れない道具
BRIEF = "brief_"      # brief --files が書くファイルの名前の頭
PACK = "pack.txt"      # 履歴を全部まとめた1つのファイル。作業場所が毎回空になる環境では、これだけを残せばよい
PACK_LAST = 5      # まとめに入れる、中身の違う合格版の数（ほかに、最初の版と、新しい2つの版を必ず入れる）
OWN = (HISTORY + "_", BRIEF)      # 道具が作るファイル。版には入れない
RESULTS = "results.json"      # 最後の合格版の計算結果
LATEST = "latest.json"      # 最後に check したときの計算結果
MADE = ("py_print", "built", "built_file")      # いまのブックを、どの .py から作ったか

AGENTS = """# AI への決まり（excel_harness.py が作った。直してよい）
このフォルダのブックは、必ず「読む → 直す → done → 見せる」の順で直す。飛ばしたら終わったと言わない。
0. vba_*.txt があれば、直す前に本人に「.xlsm を使っていますか」と聞く。使っていれば、下の「取り込み」を先にする。
1. 読む: `python {me} brief "頼まれたこと"`。大きいブックでは索引だけが出るので、関係する所を `brief --id R2 [--page 2]`・`brief --cell 集計!B2:D9`・
   `brief --find 言葉` で読む。索引に「式に直接書かれている数」「形が違う式」があれば、直す所に含めるかを必ず決める。同じ形のシートが並ぶときも、
   1枚だけ見て決めない。出力の最後に「―― 終わり」の行が無ければ途中で切れている（`--max 2000` にする）。読んでいない所を推測で直さない。
   「本人に聞く」数字が出たら本人に見せ、合っていると言われたものを `python {me} ok まとめ!C9` で覚える。聞く前に ok しない。
2. 直す: {how}
3. 仕上げる: `python {me} done "何をなぜ変えたか"`。点検・記録・保存まで済む。「できた（版 N）」が出るまでは終わりではない。
   ✕ が出たら直して、もう一度 done。？ が出たら、そのまま本人に見せて聞く（途中の控えは残っている）。よいと言われたら ok だけで仕上がる。足した行を範囲に入れ忘れたと分かったら、聞かずに直して done。
4. 見せる: done が出した「変えた所」「変わった数字」「覚えている数字」「気をつけること」を、省かずに本人へ伝える。
{spec} は道具が書く。説明や「決まり」を足したいときだけ、先頭の表に従って直す（「範囲」「入力」「エラー可」にはセルの範囲だけ）。
どこから直すかを調べるとき: `trace シート!セル`（数字がおかしいときの原因の候補と、変えたいときに式では付いて来ない所）。
細かく確かめたいとき: `impact`（影響先）・`check`（点検だけ）・`confirm`・`save`。戻すとき: `log`・`diff`・`restore 版`。
- LibreOffice 24.2 が計算できない関数は使わない: XLOOKUP・XMATCH・FILTER・SORT・UNIQUE・SEQUENCE・LET・LAMBDA・TEXTSPLIT・VSTACK など。
  代わりに INDEX+MATCH・SUMIFS・COUNTIFS・SUMPRODUCT・AGGREGATE や、途中の計算を置く列を使う。
- 行や列を足す・抜くときは、まず表の外か空いた行で済まないかを考える。openpyxl の insert_rows・delete_rows は、式の参照・結合・条件付き書式・
  入力規則・グラフの位置・行の高さと非表示を直さない。セルの値だけを写すと、リンク（cell.hyperlink）・色・メモは付いて来ない。使うなら全部を自分で直し、ほかのシートの式と、説明文の中のセル番地も `brief --find 集計!H14`（シートつきなら、そのセルを見ている式と文だけ）で探して直す。
  結合・条件付き書式・グラフの場所は `brief --cell` の最後に出る。横に別の表が並んでいるときは、行全体でなく、その表の列だけを移す。
- 名前が .py のファイルは保存されない環境がある。自分で書いたコードを残すときは、名前の最後に .txt を付ける（例: 直す.py.txt。python 直す.py.txt でそのまま動く）。
- NG を消すために「確認」の値・設計書・点検を緩めない。直せないときは、そのまま本人に伝える。
- 入力の値が変わって「確認」が合わなくなったときだけは、「確認」を新しい値に書き換えてよい。ブックの計算結果を写さず、新しい入力から
  自分で計算し直し、計算の過程を confirm に書く。式も変えたときは、先に元の式のまま、新しい入力で合うことを確かめる。
- 新しめの関数（XLOOKUP・IFS・TEXTJOIN・AGGREGATE・STDEV.S など）は、.py や openpyxl で書くとき `_xlfn.` を前に付ける（check が見つける）。
- `--removed-ok`・「確認: なし」・「エラー可」は、本人がよいと言ったときだけ使い、理由に本人の言葉を書く（履歴に残る）。
  反復計算を有効にするときと、循環を足すときも同じ。その言葉には「反復計算」か「循環」を入れる。
- 終了コードは 0＝合格、1＝直す所がある、2＝計算で確かめられていない（合格ではない）。2 のときは、LibreOffice が計算できる古い関数に変えるか、
  本人に「{book} を Excel で開き、上書き保存して閉じてください」と頼んでから、もう一度 done。
- 本人に直されたことは、{spec} の「決まり」に本人の言葉で1行足す（次の AI に渡る）。
- マクロが要るときは VBA を vba_名前.txt に書き、{spec} の項目に「- マクロ: vba_名前.txt」と書く。実行できないので「動いた」と書かない。
  1行目に「' 貼る場所: 標準モジュール」（または シート「名前」／ThisWorkbook）と書く。
- 取り込み: 本人が .xlsm を使い始めたら、本人の最新の値は .xlsm にある。本人に頼む:
  「.xlsm を開き、名前を付けて保存で『Excel ブック（.xlsx）』を選んで {book} に上書きしてください。元の .xlsm は消さないでください」。
  {intake}
  openpyxl で直すとボタンは落ちる。最初の取り込みで本人に一度だけ了承を取り、その言葉を「決まり」に残して --removed-ok に使う。
- 名前が history_ で始まるファイル（履歴）は、書き換えない・消さない・名前を変えない。
"""
IN_XLSX = "済んだら done \"本人の変更\" で取り込み、変わった所を見てから直す。"
IN_PY = "済んだら impact が止まって本人の変更を出すので、それを .py に移し、{book} を別の場所へ移してから impact をやり直す。"
KEEP = "openpyxl の普通の読み書きで消える。直すコードの先頭に `import {stem}` と書くと残る"
KEEP_UNDER = KEEP + "。結合し直すときは、先に ws.unmerge_cells で古い結合を解き、merge_cells でなく ws.merged_cells.add('A1:B1') を使う"
KEEP_SPILL = KEEP + "。式を変えるときは ws['A1'].value.text を書き換える"
HOW_XLSX = "Excel を直す。openpyxl で開いて保存すると、ピボット・一部の入力規則などが落ちることがある（check が見つける）。図形は done が戻す。グラフの文字が「None」に変わる不具合は、done が直す（save だけを使うときは、先に python " + Path(__file__).name + " fix を動かす）。\n   結合したセルの下に隠れた値は、" + KEEP_UNDER + "。\n   " + "スピルの式の印は、" + KEEP_SPILL + "。\n   " + '空の文字（""）が入ったセルとふりがなも、' + KEEP + "。"
SPEC_HELP = """<!-- この設計書は道具が書く。空のままでよい。「内容」や「入力の候補」を、本人に聞いて埋めない。
書き足したいとき（守る約束は「決まり」へ）の書き方（この枠は消さない）
| 行 | 書くもの | よい例 | だめな例 |
|---|---|---|---|
| 範囲 | セルの範囲だけ | 集計!A1:F40、明細!* | 集計シート全体 |
| 内容 | 説明の文。ここだけ文章でよい | 地域ごとの合計を出す | |
| 入力 | セルの範囲だけ。人が日々打ち替える数のセル | 設定!B2:B8、明細!C2:C50 | 単位と個数を毎日入れる |
| 確認 | シート!セル = 値（本人が合っていると言った値） | 集計!B5 = 120 ± 0.01 | 合計が正しいこと |
| エラー可 | セルの範囲だけ。#N/A などが出てよい所 | 集計!E3:E14 | 材料が無い所 |
「入力の候補」は、道具が調べた「式が使う、直接打ち込まれた数」の範囲。その中で、
  人が日々打ち替えるセル → 行の頭を「- 入力:」に変え、打ち替えない所を範囲から外す。範囲の書き方は変えない。
  率や基準など、めったに変えないセル → 「入力」にしない（変わったときに見直しを求めたいので）。
  どちらか分からない → 「入力の候補」のままでよい。
説明は全部「内容」に書く。確かめようが無い項目は「- 確認: なし（理由）」。1つのシートを複数の項目に分けてもよい。
-->
"""
HOW_PY = "正本の .py だけを直す（同じ中身の .py.txt は道具がそろえる。.py が保存されない環境では .py.txt のほうを直してもよい。両方は直さない）。{book} は .py から作り直されるので直接直さない。"


class Stop(Exception):
    """人か AI が直すまで進めない状態。"""


# ---- Excel を読む -----------------------------------------------------------
def within(cells: dict, m) -> list[tuple]:
    """範囲 m の中にある (行, 列)。範囲とセルの、少ないほうを回る。"""
    if (m.max_row - m.min_row + 1) * (m.max_col - m.min_col + 1) < len(cells):
        return [k for k in m.cells if k in cells]
    return [k for k in cells if m.min_row <= k[0] <= m.max_row and m.min_col <= k[1] <= m.max_col]


def bind_merged_cells(self):
    """openpyxl は、結合の左上以外の値を読むときに捨てる。Excel では隠れて見えないだけで、式からは使われるので残す。"""
    if self.parser.merged_cells:
        self.ws.merged_cells = MultiCellRange([CellRange(m.ref) for m in self.parser.merged_cells.mergeCell])


def bind_hyperlinks(self, inner=WorksheetReader.bind_hyperlinks):
    """openpyxl は、空のセルのリンクを読むとリンク先の文字を値に入れる。結合の範囲に付いたリンクで、隠れたセルに文字が増えないようにする。"""
    cells = self.ws._cells
    full = {k for k, c in cells.items() if c.value is not None}
    inner(self)
    for m in self.ws.merged_cells.ranges:
        for k in within(cells, m):
            if k != (m.min_row, m.min_col) and cells[k]._hyperlink:      # リンクは左上のセルにだけ付ける（元の openpyxl と同じ）
                top = self.ws.cell(m.min_row, m.min_col)
                top.hyperlink = top._hyperlink or cells[k]._hyperlink
                cells[k]._hyperlink = None
                if k not in full:
                    cells[k]._value, cells[k].data_type = None, "n"
    for k, c in cells.items():
        if k not in full and c._hyperlink:
            c._value, c.data_type = "", "n"      # None だと、保存するときリンクごと落ちる


def unmerge_cells(self, range_string=None, start_row=None, start_column=None, end_row=None, end_column=None):
    """結合を解く。元の unmerge_cells は下のセルを全部消すので、隠れた値まで消え、セルが無い所では KeyError になる。"""
    cr = CellRange(range_string=range_string, min_col=start_column, min_row=start_row, max_col=end_column, max_row=end_row)
    if cr.coord not in self.merged_cells:
        raise ValueError(f"Cell range {cr.coord} is not merged")
    self.merged_cells.remove(cr)
    for k in within(self._cells, cr):
        if isinstance(self._cells[k], MergedCell):
            del self._cells[k]


class Kept(str):
    """ブックから読んだ文字のうち、普通の openpyxl が書き戻さないもの。空の文字、ふりがなの付いた文字、一部だけ色や太字の付いた文字。"""
    raw: tuple = ()      # 一部だけ書式の付いた文字の、もとの中身
    ruby: tuple = ()      # (初め, 終わり, 読み) の並び
    ruby_look: dict = {}      # 種類（ひらがな・カタカナ）とそろえ方


def plain_tags(node) -> Element:
    """名前空間を外した写し。"""
    el = Element(node.tag.rpartition("}")[2], {k: v for k, v in node.attrib.items()})
    el.text = node.text
    for x in node:
        el.append(plain_tags(x))
    return el


def kept_text(node, s: str | None = None) -> str:
    looks = any(y.tag.endswith("}rPr") for x in node if x.tag.endswith("}r") for y in x)
    if s and not looks and not any(x.tag.endswith("}rPh") for x in node):
        return s
    x = Text.from_tree(node)
    s = x.content.replace("x005F_", "") if s is None else s      # 置き換えは元の openpyxl と同じ
    if s and not x.phonetic and not looks:
        return s
    k = Kept(s)
    k.raw = tuple(plain_tags(y) for y in node) if looks else ()
    k.ruby = tuple((p.sb, p.eb, p.t or "") for p in x.phonetic)
    if x.phoneticPr:
        k.ruby_look = {n: v for n in ("type", "alignment") if (v := getattr(x.phoneticPr, n))}
    return k


def read_string_table(source) -> list[str]:
    out = []
    for _, node in iterparse(source):
        if node.tag.endswith("}si"):
            out.append(kept_text(node))
            node.clear()
    return out


def read_rich_text(source) -> list:
    """rich_text=True で開いたとき。中身は元の openpyxl と同じ。"""
    out = []
    for _, node in iterparse(source):
        if node.tag.endswith("}si"):
            x = CellRichText.from_tree(node)
            x = "" if len(x) == 0 else x[0] if len(x) == 1 and isinstance(x[0], str) else x
            out.append(kept_text(node, x) if isinstance(x, str) else x)
            node.clear()
    return out


def parse_cell(self, element, inner=WorkSheetParser.parse_cell):
    got = inner(self, element)
    v = got["value"]
    if got["data_type"] == "e" and element.get("t", "n") == "n" and (raw := next((x.text for x in element if x.tag.endswith("}v")), None)):      # 日付の書式のセルに入った、日付にならない数（20260401 など）。openpyxl はエラーに変えてしまう
        got["value"], got["data_type"] = (float(raw) if re.search(r"[.eE]", raw) else int(raw)), "n"
        v = got["value"]
    if isinstance(v, ArrayFormula) and element.get("cm", "0") != "0":
        v.spill = True
    elif type(v) is str and got["data_type"] == "s" and (node := next((x for x in element if x.tag.endswith("}is")), None)) is not None:
        got["value"] = kept_text(node, v)
    return got


def parse_extensions(self, element, inner=WorkSheetParser.parse_extensions):
    """別のシートを見る入力規則を、Excel は openpyxl が読まない場所（拡張部分）に書くことがある。普通の形にして読み、AI が見て直せるようにする。"""
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="(?:Data Validation|Conditional Formatting|Sparkline Group) extension")      # 残せないものは done が伝える
        inner(self, element)
    for x in element.iter():
        if not x.tag.endswith("}dataValidation") or "2009/9/main" not in x.tag:
            continue
        text = {y.tag.rpartition("}")[2]: next((z.text for z in y.iter() if z.text and z.text.strip()), None) for y in x}
        flag = lambda k: x.get(k) in ("1", "true")
        dv = DataValidation(type=x.get("type"), operator=x.get("operator"), formula1=text.get("formula1"), formula2=text.get("formula2"), allow_blank=flag("allowBlank"), showErrorMessage=flag("showErrorMessage"),
                            showInputMessage=flag("showInputMessage"), showDropDown=flag("showDropDown"), errorStyle=x.get("errorStyle"), error=x.get("error"), errorTitle=x.get("errorTitle"),
                            prompt=x.get("prompt"), promptTitle=x.get("promptTitle"), sqref=text.get("sqref") or "")
        if getattr(self, "data_validations", None) is None:
            self.data_validations = DataValidationList()
        self.data_validations.dataValidation.append(dv)
    for x in element.iter():      # 別のシートを見る条件付き書式も、同じ所に書かれる
        if not x.tag.endswith("}conditionalFormatting") or "2009/9/main" not in x.tag:
            continue
        where = next((y.text for y in x if y.tag.endswith("}sqref")), "")
        rules = []
        for r in x:
            if not r.tag.endswith("}cfRule") or r.get("type") in EXTRA_RULES:
                continue
            look = next((y for y in r if y.tag.endswith("}dxf")), None)
            dxf = DifferentialStyle.from_tree(main_tags(look)) if look is not None else None
            rules.append(Rule(type=r.get("type"), operator=r.get("operator"), text=r.get("text"), timePeriod=r.get("timePeriod"), priority=int(r.get("priority") or 1), stopIfTrue=r.get("stopIfTrue") in ("1", "true") or None,
                              formula=[y.text for y in r if y.tag.endswith("}f") and y.text], dxf=dxf))
        if rules and where:
            self.formatting.append(ConditionalFormatting(where, cfRule=rules))


EXTRA_RULES = {"dataBar": "データバー", "iconSet": "アイコン", "colorScale": "色の濃淡"}      # 普通の形にできない規則


def main_tags(node) -> Element:
    """拡張部分の書式を、普通の書式と同じ名前空間にした写し。"""
    el = Element("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}" + node.tag.rpartition("}")[2], dict(node.attrib))
    el.text = node.text
    for y in node:
        el.append(main_tags(y))
    return el


def sheets_of(path: Path) -> list[bytes]:
    with zipfile.ZipFile(path) as z:
        return [z.read(n) for n in z.namelist() if re.fullmatch(r"xl/worksheets/[^/]+\.xml", n)]


def extra_rules(path: Path) -> list[str]:
    """openpyxl では残せない条件付き書式（場所と種類）。"""
    out = []
    with zipfile.ZipFile(path) as z:
        for sheet, (part, _) in drawings(z).items():
            for block in re.findall(rb"<x14:conditionalFormatting[ >].*?</x14:conditionalFormatting>", z.read(part), re.S):
                where = re.search(rb"<xm:sqref>([^<]*)<", block)
                out += [f"{sheet}!{where[1].decode() if where else '?'} の{EXTRA_RULES[k.decode()]}" for k in re.findall(rb'<x14:cfRule [^>]*type="(\w+)"', block) if k.decode() in EXTRA_RULES]
    return out


def head_text(v) -> str:
    """テーブルの列名として比べるための、見出しの文字（改行の書き方の違いをそろえる）。"""
    return re.sub(r"_x000[aAdD]_|\r?\n", "\n", "" if v is None else str(v))


def write_tables(self, inner=sheet_writer.WorksheetWriter.write_tables):
    """テーブル（Ctrl+T の表）の列名と絞り込みの範囲を、見出しのセルと表の範囲にそろえてから書く。ずれたまま書くと、Excel が開くときに修復を求める。"""
    for t in self.ws.tables.values():
        if not t.tableColumns or t.headerRowCount == 0:
            continue
        c1, r1, c2, r2 = range_boundaries(t.ref)
        names = [head_text(self.ws.cell(r1, c).value) for c in range(c1, c2 + 1)]
        if all(names) and len({x.lower() for x in names}) == len(names) and names != [head_text(x.name) for x in t.tableColumns]:
            had = {head_text(x.name): x for x in t.tableColumns}
            same_width = len(names) == len(t.tableColumns)
            new = [had.get(x) or (t.tableColumns[k] if same_width and head_text(t.tableColumns[k].name) not in names else TableColumn(id=0, name=x)) for k, x in enumerate(names)]
            to = {}
            for k, (x, col) in enumerate(zip(names, new), 1):
                col.id = k
                if head_text(col.name) != x:
                    to[col.name] = x
                    col.name = x.replace("\n", "_x000a_")
            t.tableColumns = new
            for col in new:      # 列の式の控えに残る、前の列名も直す
                for f in (col.calculatedColumnFormula, col.totalsRowFormula):
                    if f is not None and f.attr_text and to:
                        f.attr_text = re.sub(r"\[(@?)([^\[\]#@]+)\]", lambda m: f"[{m[1]}{to.get(m[2], m[2])}]", f.attr_text)
        if t.autoFilter:
            t.autoFilter.ref = f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2 - (t.totalsRowCount or 0)}"
    inner(self)


def check_string(self, value, inner=XlCell.check_string):
    return value if isinstance(value, Kept) else inner(self, value)


def set_attributes(cell, styled=None, inner=cell_writer._set_attributes):
    link = getattr(cell, "_hyperlink", None)      # 結合したばかりのセルには無い
    if link and (link.ref or "").split(":")[0] != cell.coordinate:      # insert_rows などは、リンクの番地を直さない。そのままだと別の行のリンクになる
        cell._hyperlink = copy.copy(link)
        cell._hyperlink.ref = cell.coordinate
    value, attrs = inner(cell, styled)
    if getattr(value, "spill", False):
        attrs["cm"] = "1"
        cell.parent.parent.has_spill = True
    return value, attrs


def write_cell(xf, worksheet, cell, styled=None, inner=cell_writer.write_cell):
    v = cell._value
    if not isinstance(v, Kept) or cell.data_type != "s":
        return inner(xf, worksheet, cell, styled)
    el = Element("c", cell_writer._set_attributes(cell, styled)[1])
    body = SubElement(el, "is")
    if v.raw:
        for x in v.raw:
            body.append(copy.deepcopy(x))
        return xf.write(el)
    t = SubElement(body, "t")
    t.text = str(v)
    whitespace(t)
    for sb, eb, s in v.ruby:
        t = SubElement(SubElement(body, "rPh", {"sb": str(sb), "eb": str(eb)}), "t")
        t.text = s
        whitespace(t)
    if v.ruby_look:
        SubElement(body, "phoneticPr", {"fontId": "0", **v.ruby_look})
    xf.write(el)


class SpillPart:
    """「この配列の式はスピルする」という印の説明。Excel が書くものと同じ形。"""
    path, mime_type = "/xl/metadata.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
    data = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
            '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" '
            'rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'
            '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>'
            '</ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>')


def write_worksheets(self, inner=ExcelWriter._write_worksheets):
    if not self.workbook.write_only:      # write_only のブックは、値を足したときにもうセルを書いている
        self.workbook.has_spill = False
    inner(self)
    if getattr(self.workbook, "has_spill", False):
        self._archive.writestr(SpillPart.path[1:], SpillPart.data)
        self.manifest.append(SpillPart)


def write_rels(self, inner=WorkbookWriter.write_rels):
    if getattr(self.wb, "has_spill", False):
        self.rels.append(Relationship(type="sheetMetadata", Target="metadata.xml"))
    return inner(self)


def bind_columns(self, inner=WorksheetReader.bind_col_dimensions):
    """Excel は同じ幅の隣り合う列を1つにまとめて書く。まとめたままだと、中の1列だけ直したときに定義が重なるので、1列ずつに分けて読む。"""
    inner(self)
    dims, last = self.ws.column_dimensions, min(max((k for _, k in self.ws._cells), default=1), 500) + 5
    for d in [d for d in dims.values() if d.min and d.max and d.max > d.min]:
        for k in range(d.min, max(d.min, min(d.max, last)) + 1):
            to = d.max if k == max(d.min, last) else k      # 使っていない先の列は、まとめたまま
            new = ColumnDimension(self.ws, index=get_column_letter(k), width=d.width, bestFit=d.bestFit, hidden=d.hidden, outlineLevel=d.outlineLevel, collapsed=d.collapsed, min=k, max=to)
            new._style = copy.copy(d._style)
            dims[new.index] = new


def bind_rows(self, inner=WorksheetReader.bind_row_dimensions):
    auto = {int(r): float(x["ht"]) for r, x in self.parser.row_dimensions.items() if "ht" in x and str(x.get("customHeight")).lower() not in ("1", "true")}
    inner(self)
    self.ws.auto_heights = auto


def custom_height(self) -> bool:
    """手で決めた高さか。openpyxl は高さのある行を全部そう書くので、Excel が自動で広げた行が固定されてしまう。"""
    return self.ht is not None and getattr(self.parent, "auto_heights", {}).get(self.index) != self.ht


def write_columns(self, inner=DimensionHolder.to_tree):
    """列の定義が重なっていれば、狭いほう（あとから直した1列）を残して、重ならないように書く。"""
    for d in self.values():
        d.reindex()
    dims = sorted(self.values(), key=lambda d: (d.min, d.max))
    if all(a.max < b.min for a, b in zip(dims, dims[1:])):
        return inner(self)
    owner: dict[int, object] = {}
    for d in sorted(dims, key=lambda d: d.min - d.max):      # 広いものから置き、狭いもので上書きする
        plain_one = d.width == 13 and not d.hidden and not d.outlineLevel and not d.has_style      # 読んだだけで作られた、既定の列
        owner.update({k: d for k in range(d.min, d.max + 1) if not (plain_one and k in owner)})
    el, cols = Element("cols"), sorted(owner)
    start = 0
    for x in range(1, len(cols) + 1):
        if x == len(cols) or cols[x] != cols[x - 1] + 1 or owner[cols[x]] is not owner[cols[start]]:
            el.append(Element("col", **{**dict(owner[cols[start]]), "min": str(cols[start]), "max": str(cols[x - 1])}))
            start = x
    self.max_outline = max(d.outlineLevel for d in dims)
    return el


CELLS_ONLY = threading.local()      # load_cells の間だけ、その処理の中だけで立つ印


def find_images(archive, part, inner=openpyxl.reader.excel.find_images):
    return ([], []) if getattr(CELLS_ONLY, "on", False) else inner(archive, part)


# このファイルを import したコードでも効く
openpyxl.reader.excel.find_images = find_images
WorksheetReader.bind_col_dimensions, DimensionHolder.to_tree = bind_columns, write_columns
WorksheetReader.bind_row_dimensions, RowDimension.customHeight = bind_rows, property(custom_height)
WorksheetReader.bind_merged_cells, WorksheetReader.bind_hyperlinks, Worksheet.unmerge_cells = bind_merged_cells, bind_hyperlinks, unmerge_cells
openpyxl.reader.excel.read_rich_text = read_rich_text
WorkSheetParser.parse_extensions = parse_extensions
sheet_writer.WorksheetWriter.write_tables = write_tables
openpyxl.reader.excel.read_string_table, WorkSheetParser.parse_cell, XlCell.check_string = read_string_table, parse_cell, check_string
cell_writer._set_attributes, sheet_writer.write_cell = set_attributes, write_cell
ExcelWriter._write_worksheets, WorkbookWriter.write_rels = write_worksheets, write_rels


def plain(v):
    """セルの中身を、比べられる形にそろえる。"""
    if isinstance(v, ArrayFormula):
        return "{" + canonical("=" + str(v.text).lstrip("=")) + "}@" + str(v.ref)
    if isinstance(v, DataTableFormula):
        return "{データテーブル}@" + str(v.ref)
    if isinstance(v, (datetime.datetime, datetime.date, datetime.time, datetime.timedelta)):
        return v.isoformat() if hasattr(v, "isoformat") else str(v)
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return int(v)
    if isinstance(v, str) and v.startswith("=") and len(v) > 1:
        return canonical(v)
    return v if isinstance(v, (int, float, bool)) else str(v)


@functools.lru_cache(maxsize=None)
def canonical(formula: str) -> str:
    """Excel が保存し直すと変わりうる書き方の違い（大文字小文字・要らない引用符）をそろえる。"""
    try:
        items = tokens(formula)
    except Exception:
        return formula
    out = ["="]
    for kind, sub_, v in items:
        if kind == "FUNC":
            v = v.upper().replace("_XLFN.", "_xlfn.").replace("_XLWS.", "_xlws.")
        elif (kind, sub_) == ("OPERAND", "RANGE") and "[" not in v:
            sheet, bang, ref = v.rpartition("!")
            name = sheet[1:-1] if sheet.startswith("'") else sheet
            if re.fullmatch(r"[^\W\d]\w*", name) and not re.fullmatch(r"[A-Za-z]{1,3}\d+", name):
                sheet = name
            v = sheet + bang + (ref.upper() if parse_ref(ref.lstrip(":"), "x") else ref)
        out.append(v)
    return "".join(out)


def same(text: str | None) -> str:
    """名前の定義や入力規則の式（= が無い形）をそろえる。"""
    return canonical("=" + text.lstrip("="))[1:] if text else ""


def formula_of(v) -> str | None:
    if isinstance(v, str) and v.startswith("{=") and "}@" in v:
        return v[1:v.rindex("}@")]
    return v if isinstance(v, str) and v.startswith("=") and len(v) > 1 else None


def a1(cell: Cell) -> str:
    return f"{cell[0]}!{get_column_letter(cell[2])}{cell[1]}"


def box_text(b: Box) -> str:
    s, r1, c1, r2, c2 = b
    if (r1, r2) == (1, MAX_ROW) and (c1, c2) == (1, MAX_COL):
        return f"{s}!*"
    one = f"{get_column_letter(c1)}{r1}"
    return f"{s}!{one}" + ("" if (r1, c1) == (r2, c2) else f":{get_column_letter(c2)}{r2}")


def overlap(a: Box, b: Box) -> bool:
    return a[0] == b[0] and a[1] <= b[3] and b[1] <= a[3] and a[2] <= b[4] and b[2] <= a[4]


def around(boxes: list[Box]) -> Box:
    return (boxes[0][0], min(b[1] for b in boxes), min(b[2] for b in boxes), max(b[3] for b in boxes), max(b[4] for b in boxes))


def inside(cell: Cell, b: Box) -> bool:
    return cell[0] == b[0] and b[1] <= cell[1] <= b[3] and b[2] <= cell[2] <= b[4]


REF = re.compile(r"^(?:(?:(?P<q>'(?:[^']|'')+')|(?P<s>[^'!]+))!)?(?P<a>\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+)"
                 r"(?::(?P<b>\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+))?#?$")


def parse_ref(text: str, home: str | None) -> Box | None:
    """「シート!A1:B2」「A:C」「3:5」「シート!*」を範囲にする。範囲でなければ None。"""
    text = text.strip()
    if text.endswith("!*"):
        name = text[:-2]
        return (name[1:-1].replace("''", "'") if name[:1] == name[-1:] == "'" else name, 1, 1, MAX_ROW, MAX_COL)
    m = REF.match(text)
    if not m:
        return None
    sheet = m["q"][1:-1].replace("''", "'") if m["q"] else m["s"] or home
    ends = []
    for part in (m["a"], m["b"] or m["a"]):
        col, row = re.fullmatch(r"([A-Za-z]*)(\d*)", part.replace("$", "")).groups()
        ends.append((int(row) if row else None, column_index_from_string(col.upper()) if col else None))
    (r1, c1), (r2, c2) = ends
    if m["b"] is None and (r1 is None or c1 is None):
        return None      # 「A」だけ・「3」だけは名前か数値
    if (r1 is None) != (r2 is None) or (c1 is None) != (c2 is None):
        return None
    r1, r2 = (1, MAX_ROW) if r1 is None else sorted((r1, r2))
    c1, c2 = (1, MAX_COL) if c1 is None else sorted((c1, c2))
    return (sheet, r1, c1, r2, c2) if c2 <= MAX_COL and 1 <= r1 and r2 <= MAX_ROW else None


@functools.lru_cache(maxsize=None)
def tokens(formula: str):
    return [(t.type, t.subtype, t.value) for t in Tokenizer(formula).items]


@functools.lru_cache(maxsize=None)
def pattern(formula: str, row: int, col: int) -> str:
    """相対参照を「何行下・何列右」に直した形。同じ式を下へコピーしたセルどうしで一致する。"""
    def rel(m):
        dc, c, dr, r = m.groups()
        cc = f"C{column_index_from_string(c.upper())}" if dc else f"C[{column_index_from_string(c.upper()) - col}]"
        return cc + (f"R{r}" if dr else f"R[{int(r) - row}]")
    try:
        out = []
        for t, s, v in tokens(formula):
            if (t, s) == ("OPERAND", "RANGE"):
                sheet, bang, ref = v.rpartition("!")      # シート名の「Q1」は番地ではない
                if "[" not in ref:      # 表の列名の「Q1」も
                    v = sheet + bang + re.sub(r"(\$?)\b([A-Za-z]{1,3})(\$?)(\d+)\b", rel, ref)
            out.append(v)
        return "".join(out)
    except Exception:
        return formula


class Book:
    """ブックの中身（値と式）と、式のつながり。"""

    def __init__(self, path: Path):
        self.path = path
        try:
            wb = openpyxl.load_workbook(path)
        except Exception as e:
            raise Stop(locked(path) or f"{path.name} を開けない: {e}") from e
        self.sheets = wb.sheetnames
        self.hidden = [ws.title for ws in wb._sheets if ws.sheet_state != "visible"]
        self.layout: list[tuple[Box, str]] = []      # 結合・条件付き書式・グラフの場所
        for ws in wb.worksheets:
            self.layout += [(b, f"結合 {r}") for r in ws.merged_cells.ranges if (b := parse_ref(str(r), ws.title))]
            for cf in ws.conditional_formatting:
                self.layout += [(b, f"条件付き書式 {r}（{len(cf.rules)} 件）") for r in str(cf.sqref).split() if (b := parse_ref(r, ws.title))]
            self.layout += [((ws.title, r, 1, r, MAX_COL), f"非表示の行 {r}") for r, d in ws.row_dimensions.items() if d.hidden]
            for ch in ws._charts:
                m, n = getattr(ch.anchor, "_from", None), getattr(ch.anchor, "to", None)
                if m:
                    b = (ws.title, m.row + 1, m.col + 1, (n or m).row + 1, (n or m).col + 1)
                    self.layout.append((b, f"グラフ {box_text(b).rpartition('!')[2]}"))
        self.filters = [b for ws in wb.worksheets if ws.auto_filter.ref and (b := parse_ref(ws.auto_filter.ref, ws.title))]
        self.iterate = bool(wb.calculation and wb.calculation.iterate)      # 反復計算（循環をわざと使う設定）
        self.cells: dict[Cell, object] = {}
        self.formats: dict[Cell, str] = {}
        self.under: list[Cell] = []      # 結合の下に隠れた値
        self.spills: set[Cell] = set()      # スピルする式
        self.marks: dict[Cell, str] = {}      # 手で付けた色とメモ
        self.links: dict[Cell, str] = {}      # セルのリンクの行き先
        self.views: dict[str, dict] = {}      # 枠の固定・列の幅・隠した列の見出し
        self.rich: set[Cell] = set()      # 文字の一部だけに色や太字の付いたセル
        self.blanks: list[Cell] = []      # 空の文字（""）が入ったセル。空のセルとは違い、COUNTA などで数えられる
        self.ruby: dict[str, list[Cell]] = collections.defaultdict(list)      # ふりがなの付いた文字 → 場所
        self.bad_tables: list[str] = []      # 見出しのセルと列名がずれた表
        self.tables: dict[str, tuple] = {}      # 名前 → (範囲, 列名, 見出しの行数, 集計の行数)
        self.rules: dict[tuple, str] = {}      # (シート, 範囲) → 入力規則の中身
        self.rule_formulas: dict[tuple, list[str]] = {}
        self.names: dict[tuple, str] = {(None, k.lower()): same(v.attr_text) for k, v in wb.defined_names.items()}
        looks_of: dict[tuple, list[str]] = {}
        for ws in wb.worksheets:
            fills = {k: x.fgColor.rgb if isinstance(x.fgColor.rgb, str) else f"{x.fgColor.type}{x.fgColor.theme}" for k, x in enumerate(wb._fills) if getattr(x, "fill_type", None) == "solid"}
            for (r, col), c in ws._cells.items():
                note = c._comment.text if c._comment else ""
                if c._style.fillId in fills or note:
                    self.marks[(ws.title, r, col)] = f"{fills.get(c._style.fillId, '')}/{note}"
                if c._hyperlink:
                    self.links[(ws.title, r, col)] = c._hyperlink.target or f"#{c._hyperlink.location}"
            looks: collections.Counter = collections.Counter()
            for c in ws._cells.values():
                key = (c._style.fontId, c._style.borderId, c._style.alignmentId)
                if key not in looks_of:
                    font, edge = c.font, c.border
                    color = font.color.rgb if font.color is not None and font.color.type == "rgb" else font.color.theme if font.color is not None and font.color.type == "theme" else None
                    looks_of[key] = [n for n, on in (("太字", font.b), ("色の付いた文字", color not in (None, 1, "FF000000", "00000000")), ("罫線", any(x is not None and x.style for x in (edge.left, edge.right, edge.top, edge.bottom))),
                                                     ("折り返し", c.alignment.wrap_text)) if on]
                looks.update(looks_of[key])
            paper = [x for x in (ws.page_setup.orientation if ws.page_setup.orientation == "landscape" else "", *(p_.text for h_ in (ws.oddHeader, ws.oddFooter) for p_ in (h_.left, h_.center, h_.right))) if x]
            hidden = {k for x in ws.column_dimensions.values() if x.hidden for k in range(x.min or column_index_from_string(x.index), (x.max or column_index_from_string(x.index)) + 1) if k < 200}
            unseen = {r for r, d in ws.row_dimensions.items() if d.hidden}
            named: dict[int, tuple[int, str]] = {}      # 隠した行 → いちばん左の文字
            for (r, k), c in ws._cells.items():
                if r in unseen and isinstance(c.value, str) and not c.value.startswith("=") and (r not in named or k < named[r][0]):
                    named[r] = (k, c.value)
            self.views[ws.title] = {"rows": sorted(short(x, 20) for _, x in named.values()), "freeze": ws.freeze_panes, "widths": {k: x.width for k, x in ws.column_dimensions.items() if x.width != 13}, "heights": {r: d.ht for r, d in ws.row_dimensions.items() if d.ht}, "looks": looks, "size": len(ws._cells), "paper": paper,
                                    "hidden": {str(ws._cells[next(r for r in range(1, 6) if (r, k) in ws._cells and ws._cells[r, k].value is not None), k].value) for k in hidden if any((r, k) in ws._cells and ws._cells[r, k].value is not None for r in range(1, 6))}}
            for (r, col), c in ws._cells.items():      # iter_rows は、離れた所に書式だけのセルがあると、間の空のセルを全部作って止まる
                if isinstance(c.value, Kept):
                    if c.value.raw:
                        self.rich.add((ws.title, r, col))
                    (self.ruby[str(c.value)] if c.value.ruby else self.blanks if c.value == "" else []).append((ws.title, r, col))
                elif getattr(c.value, "spill", False):
                    self.spills.add((ws.title, r, col))
                if c.value not in (None, ""):
                    self.cells[(ws.title, r, col)] = plain(c.value)
                    self.formats[(ws.title, r, col)] = re.sub(r'[\\"]', "", c.number_format).lower()      # Excel は保存時に \\ や " を足すことがある
            for m in ws.merged_cells.ranges:
                self.under += [c for k in within(ws._cells, m) if k != (m.min_row, m.min_col) and (c := (ws.title, *k)) in self.cells]
            for t in ws.tables.values():
                if t.headerRowCount != 0 and t.tableColumns:
                    c1, r1, c2, _ = range_boundaries(t.ref)
                    heads = [ws._cells[r1, c].value if (r1, c) in ws._cells else None for c in range(c1, c2 + 1)]
                    if [head_text(x) for x in heads] != [head_text(x.name) for x in t.tableColumns] or not all(isinstance(x, str) and x for x in heads) or len({str(x).lower() for x in heads}) < len(heads):
                        self.bad_tables.append(f"{t.displayName}（{ws.title}!{t.ref}）: 見出しのセルは {'・'.join(short(x, 12) for x in heads[:8])}、テーブルの列名は {'・'.join(short(x.name, 12) for x in t.tableColumns[:8])}")
                cols = [x.name.lower() for x in t.tableColumns] or [str(x.value).lower() for x in ws[t.ref][0]]
                self.tables[t.displayName.lower()] = (parse_ref(t.ref, ws.title), cols, 1 if t.headerRowCount is None else t.headerRowCount,
                                                      t.totalsRowCount or 0)
            for v in ws.data_validations.dataValidation if ws.data_validations else ():
                self._rule(ws.title, str(v.sqref), v.type, v.operator, v.formula1, v.formula2, v.allow_blank, v.showErrorMessage, v.errorStyle,
                           v.showDropDown, v.prompt, v.error)
            for k, v in (("印刷範囲", ws.print_area), ("印刷タイトル行", ws.print_title_rows), ("印刷タイトル列", ws.print_title_cols)):
                if v:
                    self.names[(ws.title, k)] = str(v)
            for k, v in ws.defined_names.items():
                self.names[(ws.title, k.lower())] = same(v.attr_text)
        wb.close()
        self.formulas = {c: f for c, v in self.cells.items() if (f := formula_of(v))}
        self._graph = self._columns = None
        self._on: dict[str, list[Cell]] = collections.defaultdict(list)
        for c in self.cells:
            self._on[c[0]].append(c)

    def fingerprint(self) -> str:
        return digest((sorted((c, repr(v), self.formats[c]) for c, v in self.cells.items()), sorted(map(repr, self.names.items())),
                       sorted(self.rules.items())))

    def _rule(self, sheet, where, kind, op, f1, f2, blank, stop, style, hide, prompt, error) -> None:
        key = (sheet, " ".join(sorted(where.split())))
        fs = [same(str(f)) for f in (f1, f2) if f not in (None, "")]
        words = [kind or "指定なし"] + ([op or "between"] if kind not in (None, "list", "custom") else []) + fs
        self.rules[key] = " ".join(words) + f"（空欄{'可' if blank else '不可'}・違反は{ {'warning': '警告', 'information': '情報'}.get(style, '入力させない') if stop else '通す'}）"
        self.rules[key] += "・▼なし" * bool(hide) + (f"・案内「{prompt}」" if prompt else "") + (f"・違反時「{error}」" if error else "")
        self.rule_formulas[key] = ["=" + f.lstrip("=") for f in fs if not f.startswith('"')]

    def rule_boxes(self, key: tuple) -> list[Box]:
        return [b for part in key[1].split() if (b := parse_ref(part, key[0]))]

    def rule_refs(self, key: tuple) -> tuple[list[Box], list[str]]:
        """入力規則の候補や条件が見ている範囲と、見つからないもの。"""
        got = [self._refs(f, key[0], 0, 0) for f in self.rule_formulas[key]]
        return [b for g in got for b in g[0]], [o for g in got for o in g[1]]

    def refs(self, cell: Cell, sure: bool = False) -> tuple[list[Box], list[str]]:
        """(式が見ている範囲, 読み取れない・見つからないもの)"""
        f = self.formulas[cell]
        return self._refs(f, cell[0], cell[1] if "[" in f else 0, 0, sure)

    def _table_ref(self, text: str, row: int) -> Box | str:
        """「表1[小計]」「表1[[#This Row],[基準値]]」を範囲にする。読めなければ理由。"""
        name, _, inner = text.partition("[")
        if name.lower() not in self.tables:
            return f"追えない（別のブックか、無い表）: {text}"
        (sheet, r1, c1, r2, c2), cols, head, total = self.tables[name.lower()]
        inner = inner[:-1]
        this = inner.startswith("@")
        inner = inner.lstrip("@")
        words = re.findall(r"\[((?:[^\[\]']|'.)*)\]", inner) if "[" in inner else [inner] if inner else []
        words = [re.sub(r"'(.)", r"\1", w).lower() for w in words]
        marks, names = {w for w in words if w.startswith("#")}, [w for w in words if not w.startswith("#")]
        if any(n not in cols for n in names) or len(names) > 2 or (len(names) == 2 and "]:[" not in inner):
            return f"無い表の列: {text}"
        left, right = (c1 + cols.index(names[0]), c1 + cols.index(names[-1])) if names else (c1, c2)
        body = (r1 + head, r2 - total)
        if this or "#this row" in marks:
            return (sheet, row, left, row, right)
        spans = {"#all": (r1, r2), "#data": body, "#headers": (r1, r1), "#totals": (r2, r2)}
        rows = [spans[m] for m in marks if m in spans] or [body]
        return (sheet, min(r[0] for r in rows), left, max(r[1] for r in rows), right)

    @functools.lru_cache(maxsize=None)
    def _refs(self, formula: str, home: str, row: int, depth: int, sure: bool = False) -> tuple[list[Box], list[str]]:
        """sure のときは、OFFSET・INDEX の中の範囲（実際に見るのはその一部か、よそ）を除く。"""
        boxes, odd = [], []

        def soft():
            return sure and any(n in PARTIAL for n in inside_of)
        try:
            items = tokens(formula)
        except Exception:
            return [], ["式を読み取れない"]
        inside_of: list[str] = []
        shift = {m[1].strip(): (int(m[2]), int(m[3])) for m in re.finditer(r"OFFSET\(([^,()]+),\s*(-?\d+)\s*,\s*(-?\d+)\s*[,)]", formula, re.I)}
        firsts: list[Box | None] = []      # 関数ごとに、最初に書いてある範囲
        closed: Box | None = None      # 「OFFSET(B8,-6,0):B7」の B8
        starts: list[Box | None] = []      # 「B2:OFFSET(」の B2
        for kind, sub, v in items:
            if kind == "FUNC" and sub == "OPEN":
                start, _, name = v[:-1].rpartition(":")
                start = parse_ref(start, home) if start else None
                start = next(((s, *start[1:]) for s in self.sheets if s.lower() == start[0].lower()), None) if start else None
                if start and not soft():
                    boxes.append(start)
                inside_of.append(name.upper())
                starts.append(start)
                firsts.append(None)
                if inside_of[-1] in UNTRACEABLE:
                    odd.append(f"追えない: {inside_of[-1]}")
            elif kind == "FUNC" and inside_of:
                partial = inside_of.pop() in PARTIAL
                starts.pop()
                first = firsts.pop()
                closed = first if partial else None
            if kind == "OPERAND" and sub in ("RANGE", "ERROR") and "#REF!" in v:
                odd.append("壊れた参照: #REF!")
                continue
            if (kind, sub) != ("OPERAND", "RANGE"):
                continue
            if "[" in v:
                got = [self._table_ref(x, row) for x in re.split(r"(?<=\]):(?=[^\[\]]+\[)", v)]
                odd += [g for g in got if isinstance(g, str)]
                got = [g for g in got if not isinstance(g, str)]
                if got and not soft():
                    boxes.append(around(got))
                continue
            box = parse_ref(v.lstrip(":"), home)
            if box:
                hit = next((s for s in self.sheets if s.lower() == box[0].lower()), None)
                if hit and inside_of[-1:] and inside_of[-1] in POSITION_ONLY:
                    pass
                elif hit:
                    if not soft():
                        boxes.append((hit, *box[1:]))
                    if inside_of and starts[-1] and inside_of[-1] in PARTIAL and not sure and starts[-1][0] == hit:
                        boxes.append(around([starts[-1], (hit, *box[1:])]))      # 間のセルも見ているとみなす
                    if v.startswith(":") and closed and closed[0] == hit and not sure:
                        boxes.append(around([closed, (hit, *box[1:])]))
                    if starts:
                        starts[-1] = None
                        dr, dc = shift.get(v, (0, 0)) if inside_of[-1] == "OFFSET" else (0, 0)
                        firsts[-1] = firsts[-1] or (hit, max(1, box[1] + dr), max(1, box[2] + dc), max(1, box[3] + dr), max(1, box[4] + dc))
                        if (dr or dc) and not sure:
                            boxes.append(firsts[-1])
                elif between := self._between(box[0]):
                    if not soft():
                        boxes += [(s, *box[1:]) for s in between]
                else:
                    odd.append(f"無いシート: {box[0]}")
                continue
            scope, _, name = v.rpartition("!")
            text = self.names.get((scope.strip("'") or home, name.lower()), self.names.get((None, name.lower())))
            if text is None:
                if name.lower() in self.tables:
                    boxes.append(self._table_ref(name + "[]", row))
                elif not any(t == "FUNC" and x[:-1].upper().split(".")[-1] in ("LET", "LAMBDA") for t, _, x in items):
                    odd.append(f"無い名前: {v}")
            elif depth < 5:
                b, o = self._refs("=" + text.lstrip("="), home, row, depth + 1, soft() or sure)
                boxes += b
                odd += o
        return boxes, odd

    def _between(self, ends: str) -> list[str]:
        """「1月:3月」の間にあるシート（両端も含む）。どちらかが無ければ空。"""
        lower = [s.lower() for s in self.sheets]
        a, _, b = ends.lower().partition(":")
        if a not in lower or b not in lower:
            return []
        i, j = sorted((lower.index(a), lower.index(b)))
        return self.sheets[i:j + 1]

    def names_used(self, formula: str, home: str) -> dict[tuple, str]:
        """式が使う名前の定義（名前の中で使う名前も）。"""
        out, queue = {}, [formula]
        while queue:
            try:
                items = tokens(queue.pop())
            except Exception:
                continue
            for kind, sub, v in items:
                if (kind, sub) == ("OPERAND", "RANGE"):
                    scope, _, n = v.rpartition("!")
                    for key in ((scope.strip("'") or home, n.lower()), (None, n.lower())):
                        if key in self.names and key not in out:
                            out[key] = self.names[key]
                            queue.append("=" + self.names[key].lstrip("="))
                            break
        return out

    def graph(self):
        """範囲 → それを見ている式。範囲の数は式の数よりずっと少ないので、範囲を中継点にする。"""
        if self._graph is None:
            users: dict[Box, list[Cell]] = collections.defaultdict(list)
            for c in self.formulas:
                for b in set(self.refs(c)[0]):
                    users[b].append(c)
            by_sheet: dict = collections.defaultdict(list)      # シート → 縦に長い範囲、(シート, 行) → 短い範囲
            for b in users:
                if b[1:3] != b[3:5]:
                    for key in [(b[0], r) for r in range(b[1], b[3] + 1)] if b[3] - b[1] < 20 else [b[0]]:
                        by_sheet[key].append(b)
            self._graph = users, by_sheet
        return self._graph

    def dependents(self, start: set[Cell]) -> dict[Cell, Cell]:
        """start のどれかが変わると値が変わりうる式 → 直前のセル（start 自身は含まない）。"""
        users, by_sheet = self.graph()
        done, out, queue = set(), {}, collections.deque(start)
        while queue:
            c = queue.popleft()
            hits = [b for key in (c[0], c[:2]) for b in by_sheet.get(key, ()) if b not in done and inside(c, b)]
            one = (c[0], c[1], c[2], c[1], c[2])
            if one in users and one not in done:
                hits.append(one)
            for b in hits:
                done.add(b)
                for u in users[b]:
                    if u not in out and u not in start:
                        out[u] = c
                        queue.append(u)
        return out

    def loops(self, sure: bool = True) -> list[Cell]:
        """自分の結果を自分で見ている式（循環参照）。sure でなければ、OFFSET・INDEX 越しの疑いも含める。"""
        rows: dict[tuple, list[int]] = collections.defaultdict(list)
        for s, r, c in self.formulas:
            rows[(s, c)].append(r)
        cols: dict[str, list[int]] = collections.defaultdict(list)
        for s, c in rows:
            cols[s].append(c)
            rows[(s, c)].sort()

        def members(b: Box):
            for c in cols.get(b[0], ()):
                if b[2] <= c <= b[4]:
                    rr = rows[(b[0], c)]
                    for r in rr[bisect.bisect_left(rr, b[1]):bisect.bisect_right(rr, b[3])]:
                        yield (b[0], r, c)
        # 入ってくる線が無いものから順に外していき、残ったものから、出ていく線が無いものも外す
        fwd = {("cell", c): [("box", b) for b in set(self.refs(c, sure)[0])] for c in self.formulas}
        fwd.update({b: [("cell", m) for m in members(b[1])] for b in {b for bs in fwd.values() for b in bs}})
        back = collections.defaultdict(list)
        for a, bs in fwd.items():
            for b in bs:
                back[b].append(a)
        alive = set(fwd)
        for out_, in_ in ((fwd, back), (back, fwd)):
            count = {n: sum(m in alive for m in out_.get(n, ())) for n in alive}
            queue = [n for n in alive if count[n] == 0]
            while queue:
                n = queue.pop()
                alive.discard(n)
                for m in in_.get(n, ()):
                    if m in alive:
                        count[m] -= 1
                        if count[m] == 0:
                            queue.append(m)
        return sorted(n[1] for n in alive if n[0] == "cell")

    def upstream(self, start: list[Cell]) -> list[Cell]:
        """start の式の結果を左右するセル（何段でもさかのぼる）。"""
        if self._columns is None:
            self._columns = collections.defaultdict(lambda: collections.defaultdict(list))
            for s, r, c in sorted(self.cells):
                self._columns[s][c].append(r)
        seen, boxes, queue = set(), set(), [c for c in start if c in self.formulas]
        while queue:
            for b in set(self.refs(queue.pop())[0]) - boxes:
                boxes.add(b)
                for c, rows in self._columns[b[0]].items():
                    if b[2] <= c <= b[4]:
                        for r in rows[bisect.bisect_left(rows, b[1]):bisect.bisect_right(rows, b[3])]:
                            if (b[0], r, c) not in seen:
                                seen.add((b[0], r, c))
                                if (b[0], r, c) in self.formulas:
                                    queue.append((b[0], r, c))
        return sorted(seen)

    @functools.cached_property
    def used(self) -> set[Cell]:
        """どれかの式が見ているセル。"""
        return set(self.upstream(list(self.formulas)))

    def pick_some(self, boxes: list[Box], n: int) -> list[Cell]:
        """範囲の中の、値の入ったセルを n 個まで。"""
        out = []
        for b in boxes:
            for r in range(b[1], min(b[3], b[1] + n) + 1):
                for k in range(b[2], min(b[4], b[2] + 50) + 1):
                    if (b[0], r, k) in self.cells:
                        out.append((b[0], r, k))
                        if len(out) >= n:
                            return out
        return out

    def pick(self, boxes: list[Box]) -> list[Cell]:
        out = []
        for s in dict.fromkeys(b[0] for b in boxes):
            here = [b for b in boxes if b[0] == s]
            whole = any(b[1:] == (1, 1, MAX_ROW, MAX_COL) for b in here)
            out += self._on.get(s, ()) if whole else [c for c in self._on.get(s, ()) if any(inside(c, b) for b in here)]
        return out


def digest(x) -> str:
    return hashlib.sha256((x if isinstance(x, bytes) else repr(x).encode())).hexdigest()


def groups(cells, key=lambda c: None) -> list[tuple[Box, list[Cell]]]:
    """縦に続くセルを1つの範囲にまとめる（key が同じものだけ）。続いて横もまとめる。"""
    runs = []
    for c in sorted(cells, key=lambda c: (c[0], c[2], c[1])):
        last = runs[-1] if runs else None
        if last and last[-1] == (c[0], c[1] - 1, c[2]) and key(last[-1]) == key(c):
            last.append(c)
        else:
            runs.append([c])
    out: list[tuple[list, list[Cell]]] = []
    for run in sorted(runs, key=lambda r: (r[0][0], r[0][1], r[-1][1], r[0][2])):
        s, r1, c1 = run[0]
        r2 = run[-1][1]
        b = out[-1][0] if out else None
        if b and b[0] == s and (b[1], b[3]) == (r1, r2) and b[4] == c1 - 1 and key(out[-1][1][0]) == key(run[0]):
            b[4] = c1
            out[-1][1].extend(run)
        else:
            out.append(([s, r1, c1, r2, c1], list(run)))
    return [(tuple(b), m) for b, m in out]


CANNOT_KEEP = {"会話型のコメント": "（返信のつながりは、ここでは残せない。文字は普通のメモとして残る。それでよいかを本人に聞く。困るなら、このブックは本人が Excel で直す）",
               "SmartArt": "（組織図などの SmartArt は、ここでは残せない。無くなってよいかを本人に聞く。困るなら、このブックは本人が Excel で直す）"}
CANNOT_KEEP |= {k: "（ここでは残せない。無くなってよいかを本人に聞く。困るなら、このブックは本人が Excel で直す）" for k in (
    "フォーム部品", "スライサー", "タイムライン", "外部接続", "新しい形のグラフ（ウォーターフォールなど）", "セルの中のチェックボックスなど", "埋め込んだ書類", "セルの中の画像や、株価などのデータ型", "編集を許可する範囲")}
# openpyxl が書き直すか、無くても中身も見た目も変わらない部品。ここに無い種類が減ったら、知らない部品でも止める
HARMLESS = re.compile(r"\[Content_Types\]\.xml|.*\.rels|docProps/.+|customXml/.+|docMetadata/.+|xl/(?:workbook|styles|sharedStrings|calcChain|metadata)\.xml|xl/theme/.+|xl/persons/.+|xl/printerSettings/.+|xl/externalLinks/.+"
                      r"|xl/charts/(?:style|colors)\d*\.xml|xl/charts/chart\d+\.xml|xl/drawings/.+|xl/(?:worksheets|chartsheets)/[^/]+\.xml|xl/pivotCache/.+|xl/slicerCaches/.+|xl/timelineCaches/.+|xl/richData/.+|xl/activeX/.+\.bin")


def parts(path: Path) -> collections.Counter:
    """openpyxl などで保存し直すと黙って落ちやすい部品の数。"""
    kinds = {"グラフ": r"xl/charts/chart\d+\.xml", "画像": r"xl/media/.+", "ピボット": r"xl/pivotTables/.+\.xml",
             "マクロ": r"xl/vbaProject\.bin", "スライサー": r"xl/slicers/.+\.xml", "表": r"xl/tables/.+\.xml",
             "コメント": r"xl/comments.*\.xml", "会話型のコメント": r"xl/threadedComments/.*\.xml", "SmartArt": r"xl/diagrams/data\d+\.xml", "フォーム部品": r"xl/ctrlProps/.+", "外部接続": r"xl/connections\.xml", "新しい形のグラフ（ウォーターフォールなど）": r"xl/charts/chartEx\d+\.xml", "セルの中のチェックボックスなど": r"xl/featurePropertyBag/.+",
             "タイムライン": r"xl/timelines/.+\.xml", "埋め込んだ書類": r"xl/embeddings/.+", "セルの中の画像や、株価などのデータ型": r"xl/richData/(?:rdrichvalue|richValueRel)\.xml"}
    tags = {"入力規則": rb"<(?:x14:)?dataValidation[ >]", "条件付き書式": rb"<(?:x14:)?cfRule[ >]", "シート保護": rb"<sheetProtection[ >]",
            "図形": rb"<xdr:(?:sp|cxnSp|grpSp)[ >]", "スパークライン": rb"<x14:sparkline>", "グラフの中の図形": rb"<cdr:(?:sp|cxnSp|grpSp|pic)[ >]",
            "編集を許可する範囲": rb"<protectedRange[ >]", "手で入れた改ページ": rb"<brk[ >]"}
    out: collections.Counter = collections.Counter()
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            known = False
            for k, rx in kinds.items():
                if re.fullmatch(rx, n):
                    out[k], known = out[k] + 1, True
            if not known and not n.endswith("/") and not HARMLESS.fullmatch(n):
                out[f"そのほかの部品（{posixpath.dirname(n) or n}）"] += 1
            if re.match(r"xl/(worksheets|drawings)/[^/]+\.xml$", n):
                data = z.read(n)
                for k, rx in tags.items():
                    out[k] += len(re.findall(rx, data))
    return out


def repair_forms(book: Book) -> list[str]:
    """openpyxl はそのまま保存するが、Excel が開くときに修復を求める（結合や規則が消える）形。"""
    out, boxes = [], collections.defaultdict(list)
    for b, t in book.layout:
        if t.startswith("結合 "):
            boxes[b[0]].append((b, "結合"))
    for t in book.tables.values():
        boxes[t[0][0]].append((t[0], "テーブル"))
    for s, had in boxes.items():
        seen: dict[tuple[int, int], tuple] = {}
        told = set()
        for b, kind in sorted(had, key=lambda x: (x[1] == "結合", x[0])):
            for r in range(b[1], min(b[3], b[1] + 5000) + 1):
                for k in (range(b[2], b[4] + 1) if r in (b[1], b[3]) or b[4] - b[2] < 60 else (b[2], b[4])):
                    other = seen.setdefault((r, k), (b, kind))
                    if other[0] != b and (other, b) not in told:
                        told.add((other, b))
                        fix = f"古いほうを ws.unmerge_cells('{box_text(other[0]).rpartition('!')[2]}') などで解く" if other[1] == kind == "結合" else "テーブルの中では結合できない。結合を解くか、テーブルの範囲を直す" if "結合" in (other[1], kind) else "テーブルの範囲を直す"
                        out.append(f"{other[1]} {box_text(other[0])} と {kind} {box_text(b)} が重なっている（{fix}）")
    out += [f"シート名「{short(s, 40)}」が31文字を超えている" for s in book.sheets if len(s) > 31]
    for k, v in book.rules.items():
        if (m := re.match(r'list "([^"]*)"', v)) and len(m[1]) > 255:
            out.append(f"入力規則 {k[0]}!{k[1]} の選択肢が、合わせて255文字を超えている（選択肢をセルに並べて、その範囲を見る）")
    with zipfile.ZipFile(book.path) as z:
        for n in z.namelist():
            if not re.match(r"xl/(?:worksheets|drawings|charts)/[^/]+\.xml$", n):
                continue
            ids = set(re.findall(rb'\br:(?:id|embed|link|pict)="([^"]+)"', z.read(n)))
            if ids and (lost := {x.decode("utf-8", "replace") for x in ids} - set(rels_of(z, n))):
                out.append(f"{n} の中に、行き先の無い参照 {'・'.join(sorted(lost)[:3])} がある（画像・グラフ・リンクのどれかが欠けている）")
    return out


CHART = re.compile(r"xl/(?:charts/chart|drawings/drawing)[^/]*\.xml")
NONE_TEXT = re.compile(rb"<((?:\w+:)?t)((?: [^>]*)?)>None</(?:\w+:)?t>")


def chart_texts(path: Path) -> collections.Counter:
    """グラフと図形の中の、文字と参照。空の文字は "" として数える。"""
    out: collections.Counter = collections.Counter()
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if CHART.fullmatch(n):
                data = z.read(n)
                for kind, t in re.findall(rb"<(?:\w+:)?(t|f)(?: [^>/]*)?>([^<]*)</", data):
                    text = html.unescape(t.decode("utf-8", "replace"))
                    out["参照 " + canonical("=" + text)[1:] if kind == b"f" and text else text] += 1
                out[""] += len(re.findall(rb"<(?:\w+:)?t(?: [^>]*)?/>", data))
    return out


def none_added(old: Path, new: Path) -> int:
    """openpyxl が、グラフの空の文字を None に変えた数。"""
    a, b = chart_texts(old), chart_texts(new)
    return max(0, min(b["None"] - a["None"], a[""] - b[""]))


ANCHOR = re.compile(rb"<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[^>]*>.*?</xdr:\1>", re.S)
SHAPE = re.compile(rb"<xdr:(?:sp|cxnSp|grpSp)[ >]")
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
AFTER_DRAWING = re.compile(rb"<(?:\w+:)?(?:legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|</(?:\w+:)?worksheet>")


def rels_name(part: str) -> str:
    return f"{posixpath.dirname(part)}/_rels/{posixpath.basename(part)}.rels"


def rels_of(z: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str]]:
    """部品がつながっている先。番号 → (種類, 部品)。"""
    if rels_name(part) not in z.namelist():
        return {}
    return {r.get("Id"): (r.get("Type", ""), posixpath.normpath(posixpath.join("/" + posixpath.dirname(part), r.get("Target", ""))).lstrip("/")) for r in ET.fromstring(z.read(rels_name(part)))}


def drawings(z: zipfile.ZipFile) -> dict[str, tuple[str, str | None]]:
    """シート名 → (シートの部品, 図の部品)。"""
    rels = functools.partial(rels_of, z)
    book, out = rels("xl/workbook.xml"), {}
    for x in ET.fromstring(z.read("xl/workbook.xml")).iter():
        if x.tag.endswith("}sheet") and (part := book.get(x.get(f"{{{R_NS}}}id"), ("", ""))[1]) in z.namelist():
            out[x.get("name")] = part, next((t for k, t in rels(part).values() if k.endswith("/drawing") and t in z.namelist()), None)
    return out


def locked(path: Path) -> str:
    """パスワードや社内の保護で暗号化されたブックなら、その案内。"""
    try:
        with open(path, "rb") as f_:
            if f_.read(8) != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
                return ""
    except OSError:
        return ""
    return f"{path.name} は、パスワードか社内の保護が付いているか、古い形式（.xls）なので、ここでは開けない。壊れてはいない。本人に、Excel で保護を外して .xlsx で保存してもらい、渡し直す（restore はしない。本人が入れた分が消える）"


def by_openpyxl(path: Path) -> bool:
    """openpyxl（AI の直し）で保存したブックか。"""
    try:
        with zipfile.ZipFile(path) as z:
            return "docProps/app.xml" in z.namelist() and b"penpyxl" in z.read("docProps/app.xml")
    except zipfile.BadZipFile:
        raise Stop(locked(path) or f"{path.name} が壊れていて開けない。前の版に戻すなら restore") from None


EXTRA = re.compile(rb'<ext\b[^>]*uri="\{05C60535-1F16-4FD2-B633-F4F36F0B64E0\}"[^>]*>.*?</ext>', re.S | re.I)


def put_back_extras(old: Path, new: Path) -> int:
    """openpyxl で保存すると落ちるスパークライン（セルの中の小さなグラフ）を、前のブックから戻す。"""
    if not by_openpyxl(new):
        return 0
    count, files = 0, {}
    with zipfile.ZipFile(old) as a, zipfile.ZipFile(new) as b:
        now, was = drawings(b), drawings(a)
        names = {v: k for k, v in true_renames(Book(old), Book(new)).items()} if any(x not in now and EXTRA.search(a.read(src)) for x, (src, _) in was.items()) else {}
        for sheet, (src, _) in was.items():
            got = EXTRA.findall(data := a.read(src))
            sheet = names.get(sheet, sheet)
            if not got or sheet not in now or b"<extLst" in (to := b.read(now[sheet][0])):
                continue
            spaces = re.findall(rb'xmlns:(\w+)="[^"]*"', head := data[:data.find(b">", data.find(b"<worksheet"))])
            body = b""
            for x in got:
                for n, m_ in names.items():
                    x = re.sub(rb"(<xm:f>)(?:'" + re.escape(html.escape(n.replace("'", "''"), quote=False).encode()) + rb"'|" + re.escape(html.escape(n, quote=False).encode()) + rb")!", lambda k: k[1] + html.escape(q_sheet(m_), quote=False).encode() + b"!", x)
                tag = x[:x.find(b">")]
                more = b" ".join(m[0] for m in re.finditer(rb'xmlns:(\w+)="[^"]*"', head) if m[1] in spaces and b"xmlns:" + m[1] + b"=" not in tag)
                body += re.sub(rb"^<ext", b"<ext " + more, x, count=1)
            files[now[sheet][0]] = to.replace(b"</worksheet>", b"<extLst>" + body + b"</extLst></worksheet>")
            count += len(got)
        if count:
            tmp = new.with_name(new.name + ".tmp")
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as c:
                for i in b.infolist():
                    c.writestr(i, files.get(i.filename) or b.read(i))
    if not count:
        return 0
    try:
        for x in files.values():
            ET.fromstring(x)
        openpyxl.load_workbook(io.BytesIO(tmp.read_bytes())).close()
    except Exception:
        tmp.unlink()
        return 0
    tmp.replace(new)
    return count


def by_office(path: Path) -> bool:
    """LibreOffice で保存したブックか（AI が変換したもの。本人の手直しとはみなさない）。"""
    with zipfile.ZipFile(path) as z:
        return "docProps/app.xml" in z.namelist() and b"LibreOffice" in z.read("docProps/app.xml")


def shape_text(x: bytes) -> str:
    """図形の中の文字（無ければ名前）。"""
    got = "".join(html.unescape(t.decode("utf-8", "replace")) for t in re.findall(rb"<a:t>([^<]*)</a:t>", x))
    return short(got, 20) or next((html.unescape(t.decode("utf-8", "replace")) for t in re.findall(rb'<xdr:cNvPr [^>]*name="([^"]*)"', x)), "図形")


def drop_named(path: Path, words: str) -> int:
    """「図形「…」は要らない」と了承されたものを、今のブックから消す（前の done が戻したあとでも消えるように）。"""
    every = bool(re.search("図形|吹き出し|矢印|テキストボックス", words)) and bool(re.search("全部|すべて|全て", words)) and "「" not in words
    lines = "スパークライン" in words
    if not (every or lines or "「" in words) or not path.exists() or not by_openpyxl(path):
        return 0
    files, count = {}, 0
    with zipfile.ZipFile(path) as z:
        for part, pic in drawings(z).values():
            if pic and (every or "「" in words):
                data = z.read(pic)
                gone = [m[0] for m in ANCHOR.finditer(data) if SHAPE.search(m[0]) and (every or (t := shape_text(m[0])) and f"「{t}」" in words)]
                for x in gone:
                    data = data.replace(x, b"", 1)
                if gone:
                    files[pic], count = data, count + len(gone)
            if lines and EXTRA.search(data := z.read(part)):
                files[part], count = re.sub(rb"<extLst>\s*</extLst>", b"", EXTRA.sub(b"", data)), count + 1
        if not files:
            return 0
        tmp = path.with_name(path.name + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as c:
            for i in z.infolist():
                c.writestr(i, files.get(i.filename) or z.read(i))
    for x in files.values():
        ET.fromstring(x)
    openpyxl.load_workbook(io.BytesIO(tmp.read_bytes())).close()
    tmp.replace(path)
    return count


def put_back_shapes(old: Path, new: Path, words: str = "") -> list[str]:
    """openpyxl で保存すると落ちる図形（テキストボックス・矢印など）を、前のブックから戻す。openpyxl で保存したのでなければ、本人が消したものなので戻さない。"""
    if not by_openpyxl(new):
        return []
    gone_all = bool(re.search("図形|吹き出し|矢印|テキストボックス", words)) and bool(re.search("全部|すべて|全て", words)) and "「" not in words
    with zipfile.ZipFile(old) as a, zipfile.ZipFile(new) as b:
        was, now, files, count = drawings(a), drawings(b), {}, []
        names = {v: k for k, v in true_renames(Book(old), Book(new)).items()} if any(src and x not in now for x, (_, src) in was.items()) else {}
        for sheet, (_, src) in was.items():
            sheet = names.get(sheet, sheet)
            if not src or sheet not in now:
                continue
            part, to = now[sheet]
            if to and re.search(rb"<(?:xdr:)?(?:sp|cxnSp|grpSp)[ >]", b.read(to)):
                continue
            data = a.read(src)
            root_ = re.search(rb"<(?:\w+:)?wsDr\b[^>]*>", data)
            spaces = b" ".join(dict.fromkeys(m[0] for m in re.finditer(rb'xmlns:\w+="[^"]*"', root_[0] if root_ else b"")))
            data = re.sub(rb"<mc:AlternateContent\b.*?</mc:AlternateContent>", lambda m: b"" if ANCHOR.search(m[0]) else m[0], data, flags=re.S)      # ボタンやチェックボックスは、ほかの部品も要るので戻せない
            keep = []
            for m in ANCHOR.finditer(data):
                x = m[0]
                if SHAPE.search(x) and not re.search(rb"\br:(?:id|embed|link)=|compatExt|drawing/20\d\d/(?:time)?slicer", HLINK.sub(b"", x)) and not gone_all and f"「{shape_text(x)}」" not in words:      # 画像を含む図形は、画像の部品も要るので戻せない
                    had = set(re.findall(rb"xmlns:\w+(?==)", x[:x.find(b">")]))
                    more = b" ".join(y for y in spaces.split(b" ") if y.split(b"=")[0] not in had)
                    keep.append(re.sub(rb"^<xdr:\w+", lambda k: k[0] + b" " + more, x, count=1))
            if not keep:
                continue
            count += [shape_text(x) for x in keep]
            body = b"".join(keep)
            if to:
                files[to] = re.sub(rb"</((?:\w+:)?wsDr)>\s*$", lambda k: body + k[0], b.read(to))
                if files[to] == b.read(to):      # 中身の無い <wsDr/>
                    files[to] = b'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">' + body + b"</xdr:wsDr>"
                continue
            n = next(k for k in range(1, 9999) if f"xl/drawings/drawing{k}.xml" not in b.namelist() and f"xl/drawings/drawing{k}.xml" not in files)
            files[f"xl/drawings/drawing{n}.xml"] = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">' + body + b"</xdr:wsDr>"
            rel = f"{posixpath.dirname(part)}/_rels/{posixpath.basename(part)}.rels"
            line = f'<Relationship Id="rIdShape" Type="{R_NS}/drawing" Target="/xl/drawings/drawing{n}.xml"/>'.encode()
            text = b.read(rel) if rel in b.namelist() else b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
            files[rel] = text.replace(b"</Relationships>", line + b"</Relationships>")
            sheet_xml = b.read(part)
            at = min(m.start() for m in AFTER_DRAWING.finditer(sheet_xml))
            files[part] = sheet_xml[:at] + f'<drawing xmlns:r="{R_NS}" r:id="rIdShape"/>'.encode() + sheet_xml[at:]
            types = files.get("[Content_Types].xml", b.read("[Content_Types].xml"))
            files["[Content_Types].xml"] = types.replace(b"</Types>", f'<Override PartName="/xl/drawings/drawing{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'.encode())
        if not count:
            return []
        tmp = new.with_name(new.name + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as c:
            for i in b.infolist():
                c.writestr(i, files.pop(i.filename, None) or b.read(i))
            for k, v in files.items():
                c.writestr(k, v)
    try:      # 読めるものができたときだけ、置き換える
        with zipfile.ZipFile(tmp) as z:
            for n in z.namelist():
                if re.match(r"xl/(?:drawings|worksheets)/[^/]+\.xml$|\[Content", n) or n.endswith(".rels"):
                    ET.fromstring(z.read(n))
        openpyxl.load_workbook(io.BytesIO(tmp.read_bytes())).close()
    except Exception as e:
        tmp.unlink()
        print(f"注意: 図形を戻せなかった（{type(e).__name__}: {short(e, 80)}）", file=sys.stderr)
        return []
    tmp.replace(new)
    return count


HLINK = re.compile(rb"<a:hlink(?:Click|Hover)\b[^>]*?(?:/>|>.*?</a:hlink(?:Click|Hover)>)", re.S)
NOTE = re.compile(rb'<comment\b[^>]*?\bref="([A-Z]+\d+)"[^>]*>.*?(<text\b.*?</text>|<text\s*/>).*?</comment>', re.S)
NOTE_BOX = re.compile(rb"<((?:\w+:)?)shape\s[^>]*>.*?</\1shape>", re.S)


def notes_of(z: zipfile.ZipFile, part: str) -> dict[str, dict]:
    """シートのメモ。番地 → 文字と、箱（大きさ・いつも表示するか・色）。"""
    out: dict[str, dict] = {}
    to = [(k, t) for k, t in rels_of(z, part).values() if t in z.namelist()]
    for k, t in to:
        for m in NOTE.finditer(z.read(t)) if k.endswith("/comments") else ():
            out[m[1].decode()] = {"part": t, "raw": m[2], "text": html.unescape(b"".join(re.findall(rb"<t\b[^>]*>([^<]*)</t>", re.sub(rb"<rPh\b.*?</rPh>", b"", m[2], flags=re.S))).decode("utf-8", "replace")).replace("\r", "").strip()}
    for k, t in to:
        for m in NOTE_BOX.finditer(z.read(t)) if k.endswith("/vmlDrawing") else ():
            box = m[0]
            row, col = (re.search(rb"<(?:\w+:)?" + x + rb">\s*(\d+)", box) for x in (b"Row", b"Column"))
            if not row or not col or (ref := f"{get_column_letter(int(col[1]) + 1)}{int(row[1]) + 1}") not in out:
                continue
            head = box[:box.find(b">")]
            size = [re.search(rb"[;'\"\s]" + x + rb":\s*([\d.]+(?:pt|px|in|cm|mm))", head) for x in (b"width", b"height")]
            place_, color = re.search(rb"<(?:\w+:)?Anchor>([^<]*)<", box), re.search(rb"\bfillcolor=[\"']([^\"'<>]*)", head)
            out[ref] |= {"box": box, "vml": t, "at": (int(row[1]), int(col[1])), "size": [x[1] for x in size] if all(size) else None, "seen": bool(re.search(rb"<(?:\w+:)?Visible\s*/?>", box)),
                         "anchor": [int(x) for x in place_[1].split(b",")] if place_ and re.fullmatch(rb"\s*\d+\s*(?:,\s*\d+\s*){7}", place_[1]) else None, "color": color[1] if color else None}
    return out


def same_look(note: dict, was: dict) -> bytes:
    """openpyxl が既定の大きさ・非表示で書いたメモの箱に、前の見た目を付ける。"""
    box, size = note["box"], was["size"] or [b"144px", b"79px"]
    box = re.sub(rb"width:144px;\s*height:79px", b"width:" + size[0] + b";height:" + size[1], box, count=1)
    if was["color"]:
        box = re.sub(rb'fillcolor="[^"]*"', b'fillcolor="' + was["color"] + b'"', box, count=1)
    if was["seen"]:
        box = box.replace(b"visibility:hidden", b"visibility:visible", 1)
    more, (p, end) = b"", (lambda m: (m[1], m.start()))(re.search(rb"</((?:\w+:)?)ClientData>", box))
    if was["anchor"]:
        a, dr, dc = list(was["anchor"]), note["at"][0] - was["at"][0], note["at"][1] - was["at"][1]
        for k, d in ((0, dc), (4, dc), (2, dr), (6, dr)):
            a[k] = max(0, a[k] + d)
        more += b"<" + p + b"Anchor>" + ", ".join(map(str, a)).encode() + b"</" + p + b"Anchor>"
    if was["seen"]:
        more += b"<" + p + b"Visible/>"
    return box[:end] + more + box[end:]


def auto_rows(old: Path, new: Path) -> None:
    """作成用のコードは、行の高さを全部「手で決めた高さ」にする。前のブックで Excel が自動で決めていた高さの行は、自動に戻す。"""
    row = re.compile(rb"<row\b[^>]*>")
    ht = lambda x: float(m[1]) if (m := re.search(rb'\bht="([\d.]+)"', x)) else None
    files = {}
    with zipfile.ZipFile(old) as a, zipfile.ZipFile(new) as b:
        was, now = drawings(a), drawings(b)
        for s, (part, _) in now.items():
            if s not in was:
                continue
            lines = [x for x in row.findall(a.read(was[s][0])) if b"ht=" in x]
            fixed = {ht(x) for x in lines if re.search(rb'customHeight="(?:1|true)"', x)}
            auto = {ht(x) for x in lines} - fixed
            if not auto:
                continue
            data = b.read(part)
            to = row.sub(lambda m: re.sub(rb'\s*customHeight="(?:1|true)"', b"", m[0]) if ht(m[0]) in auto else m[0], data)
            if to != data:
                files[part] = to
        if not files:
            return
        tmp = new.with_name(new.name + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as c:
            for i in b.infolist():
                c.writestr(i, files.get(i.filename) or b.read(i))
    tmp.replace(new)


def even_columns(path: Path) -> int:
    """列の幅の定義が重なったシートを直す。道具を読み込まずに保存したブックや、作成用のコードが作ったブックのため。"""
    files = {}
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if not re.match(r"xl/worksheets/[^/]+\.xml$", n):
                continue
            with z.open(n) as f_:
                if b"<cols" not in f_.read(200000):
                    continue
            data = z.read(n)
            if not (m := re.search(rb"<cols>.*?</cols>", data, re.S)):
                continue
            cols = [{k.decode(): v for k, v in re.findall(rb'([\w:]+)="([^"]*)"', x)} for x in re.findall(rb"<col\s[^>]*>", m[0])]
            spans = sorted((int(x["min"]), int(x["max"])) for x in cols)
            if all(a[1] < b[0] for a, b in zip(spans, spans[1:])):
                continue
            owner: dict[int, dict] = {}
            for x in sorted(cols, key=lambda x: int(x["min"]) - int(x["max"])):      # 広いものから置き、狭いもので上書きする
                owner.update(dict.fromkeys(range(int(x["min"]), int(x["max"]) + 1), x))
            out, keys, start = b"", sorted(owner), 0
            for k in range(1, len(keys) + 1):
                if k == len(keys) or keys[k] != keys[k - 1] + 1 or owner[keys[k]] is not owner[keys[start]]:
                    x = {**owner[keys[start]], "min": str(keys[start]).encode(), "max": str(keys[k - 1]).encode()}
                    out += b"<col " + b" ".join(a.encode() + b'="' + v + b'"' for a, v in x.items()) + b"/>"
                    start = k
            files[n] = data[:m.start()] + b"<cols>" + out + b"</cols>" + data[m.end():]
        if not files:
            return 0
        tmp = path.with_name(path.name + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as c:
            for i in z.infolist():
                c.writestr(i, files.get(i.filename) or z.read(i))
    openpyxl.load_workbook(io.BytesIO(tmp.read_bytes())).close()
    tmp.replace(path)
    return len(files)


def put_back_details(old: Path, new: Path) -> bool:
    """openpyxl で保存すると、メモの箱の大きさ・表示・文字の書式が既定に戻り、画像や図形のリンクが行き先を失う。前のブックから戻す。"""
    if not by_openpyxl(new):
        return False
    files: dict[str, bytes] = {}
    with zipfile.ZipFile(old) as a, zipfile.ZipFile(new) as b:
        was, now = drawings(a), drawings(b)
        back = true_renames(Book(old), Book(new)) if any(x not in was for x in now) else {}
        for sheet, (part, pic) in now.items():
            src, src_pic = was.get(back.get(sheet, sheet), (None, None))
            mine, left = notes_of(b, part), notes_of(a, src) if src else {}
            pairs = [(r, r) for r, x in mine.items() if r in left and left[r]["text"] == x["text"]]
            for r, x in mine.items():
                if r not in {q for q, _ in pairs} and (hit := next((k for k, y in left.items() if y["text"] == x["text"] and k not in {q for _, q in pairs}), None)):
                    pairs.append((r, hit))      # 行や列ごと動いたメモ
            pairs += [(r, r) for r in mine if r in left and r not in {q for q, _ in pairs} and r not in {q for _, q in pairs}]      # 文字だけ直したメモ
            for r, k in pairs:
                x, y = mine[r], left[k]
                if x["text"] == y["text"] and b"<r>" in y["raw"] and b"<r>" not in x["raw"]:
                    data = files.get(x["part"], b.read(x["part"]))
                    files[x["part"]] = NOTE.sub(lambda m: m[0].replace(m[2], y["raw"], 1) if m[1].decode() == r else m[0], data)
                if "box" in x and "box" in y and not x["anchor"] and re.search(rb"width:144px;\s*height:79px", x["box"]) and (y["anchor"] or y["seen"] or y["size"] not in (None, [b"144px", b"79px"])):
                    files[x["vml"]] = files.get(x["vml"], b.read(x["vml"])).replace(x["box"], same_look(x, y), 1)
            if pic and HLINK.search(data := b.read(pic)):
                have, lines = rels_of(b, pic), []
                source = {r.get("Id"): r for r in ET.fromstring(a.read(rels_name(src_pic)))} if src_pic and rels_name(src_pic) in a.namelist() else {}

                def link(m: re.Match) -> bytes:
                    id_ = re.search(rb'\br:id="([^"]*)"', m[0])
                    if not id_ or have.get(id_[1].decode(), ("",))[0].endswith("/hyperlink"):
                        return m[0]
                    if (to := source.get(id_[1].decode())) is None or not to.get("Type", "").endswith("/hyperlink"):      # 行き先の無いリンクが残ると、Excel が開くときに修復を求める
                        return b""
                    name = next(f"link{k}" for k in range(1, 9999) if f"link{k}" not in have)
                    have[name] = ("/hyperlink", "")
                    mode = ' TargetMode="External"' if to.get("TargetMode") == "External" else ""
                    lines.append(f'<Relationship Id="{name}" Type="{R_NS}/hyperlink" Target="{html.escape(to.get("Target", ""))}"{mode}/>'.encode())
                    return m[0].replace(id_[0], b'r:id="' + name.encode() + b'"')
                if (to := HLINK.sub(link, data)) != data or lines:      # 番号が前と同じでも、行き先は書き足す
                    files[pic] = to
                    rel = b.read(rels_name(pic)) if rels_name(pic) in b.namelist() else b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
                    files[rels_name(pic)] = rel.replace(b"</Relationships>", b"".join(lines) + b"</Relationships>")
        if not files:
            return False
        tmp = new.with_name(new.name + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as c:
            for i in b.infolist():
                c.writestr(i, files.get(i.filename) or b.read(i))
            for k in files.keys() - set(b.namelist()):
                c.writestr(k, files[k])
    try:
        for x in files.values():
            ET.fromstring(x)
        openpyxl.load_workbook(io.BytesIO(tmp.read_bytes())).close()
    except Exception as e:
        tmp.unlink()
        print(f"注意: メモの見た目か、画像・図形のリンクを戻せなかった（{type(e).__name__}: {short(e, 80)}）", file=sys.stderr)
        return False
    tmp.replace(new)
    return True


C_NS = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
CHART_F = re.compile(rb"(<(?:\w+:)?f>)([^<]*)(</(?:\w+:)?f>)")
for k_, v_ in (("c", C_NS[1:-1]), ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"), ("r", R_NS)):
    ET.register_namespace(k_, v_)


def charts_of(z: zipfile.ZipFile) -> dict[str, list[str]]:
    """シート名 → グラフの部品（図の中の並び順）。"""
    out = {}
    for sheet, (_, part) in drawings(z).items():
        rel = f"{posixpath.dirname(part)}/_rels/{posixpath.basename(part)}.rels" if part else ""
        if rel not in z.namelist():
            continue
        to = {r.get("Id"): posixpath.normpath(posixpath.join("/" + posixpath.dirname(part), r.get("Target", ""))).lstrip("/") for r in ET.fromstring(z.read(rel))}
        out[sheet] = [to[i] for x in ET.fromstring(z.read(part)).iter(f"{C_NS}chart") if (i := x.get(f"{{{R_NS}}}id")) in to and to[i] in z.namelist()]
    return out


def chart_core(raw: bytes) -> tuple[str, list[str]]:
    """openpyxl が読み書きするグラフの中身（参照と、控えの値を除く）と、参照の並び。"""
    tree = read_chart(ChartSpace.from_tree(xml_fromstring(raw)))._write()
    x = ET.fromstring(xml_tostring(tree))
    refs = []
    for e in x.iter():
        for k in list(e):
            if k.tag in (f"{C_NS}numCache", f"{C_NS}strCache", f"{C_NS}multiLvlStrCache"):
                e.remove(k)
        if e.tag == f"{C_NS}f":
            refs.append(e.text or "")
            e.text = ""
        elif e.text == "None" or e.text and not e.text.strip():
            e.text = ""
    return ET.tostring(x, encoding="unicode"), refs


def keep_looks(raw: bytes, now: bytes) -> bytes:
    """AI が直したグラフに、openpyxl が落とした見た目（文字の大きさ、タイトルなしの印、データテーブルなど）だけを戻す。"""
    if b"AlternateContent" in now:      # Excel が書いたままの中身。書き直すと、名前空間の宣言が落ちる
        return now
    a, b, added = ET.fromstring(raw), ET.fromstring(now), 0
    order = {"": ("date1904", "lang", "roundedCorners", "style", "clrMapOvr", "pivotSource", "protection", "chart", "spPr", "txPr", "externalData", "printSettings", "userShapes", "extLst"),
             "chart": ("title", "autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea", "legend", "plotVisOnly", "dispBlanksAs", "extLst"),
             "chart/plotArea": ("dTable", "spPr", "extLst")}
    for at, names in (("", ("roundedCorners", "txPr")), ("chart", ("autoTitleDeleted", "view3D")), ("chart/plotArea", ("dTable", "spPr"))):
        path = "/".join(C_NS + x for x in at.split("/")) if at else "."
        p, q = a.find(path), b.find(path)
        for n in names:
            if p is None or q is None or (x := p.find(C_NS + n)) is None or b"embed=" in ET.tostring(x) or q.find(C_NS + n) is not None or n == "autoTitleDeleted" and q.find(f"{C_NS}title") is not None:
                continue
            after = set(order[at][order[at].index(n) + 1:])
            q.insert(next((k for k, y in enumerate(q) if y.tag.replace(C_NS, "") in after), len(q)), copy.deepcopy(x))
            added += 1
    if not added:
        return now
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(b)


def add_note(chart: bytes, id_: str) -> bytes:
    """グラフの中身に、中に描いた図形へのつながりを書く。"""
    tree = ET.fromstring(chart)
    if tree.find(f"{C_NS}userShapes") is not None:
        return chart
    line = f'<c:userShapes xmlns:c="{C_NS[1:-1]}" xmlns:r="{R_NS}" r:id="{id_}"/>'.encode()
    end = re.search(rb"</(?:\w+:)?chartSpace>\s*$", chart)
    at = end.start() if end else -1
    if len(tree) and tree[-1].tag == f"{C_NS}extLst":      # 拡張は、いつも最後
        at = max(m.start() for m in re.finditer(rb"<(?:\w+:)?extLst\b", chart))
    return chart[:at] + line + chart[at:] if at > 0 else chart


def put_back_charts(old: Path, new: Path) -> int:
    """openpyxl で保存すると、グラフの見た目の一部が黙って落ちる。AI が触っていないグラフは、前のブックの中身をそのまま戻す。参照だけ直したものは、参照だけを差し替える。"""
    if not by_openpyxl(new):
        return 0
    files = {}
    with zipfile.ZipFile(old) as a, zipfile.ZipFile(new) as b:
        was, now = charts_of(a), charts_of(b)
        if not any(was.values()) or not any(now.values()):
            return 0
        back = true_renames(Book(old), Book(new)) if any(x not in was for x in now) else {}
        more: dict[str, bytes] = {}      # グラフの中に描いた図形の部品
        for sheet, parts_ in now.items():
            left, first, from_ = [], {}, {}      # first: 元の並び順 → グラフ、from_: 中身 → 元の部品
            for n in was.get(back.get(sheet, sheet), []):
                try:
                    left.append((a.read(n), *chart_core(a.read(n))))
                    from_[left[-1][0]] = n
                    first[len(left) - 1] = left[-1]
                except Exception:      # openpyxl が読めない形のグラフ
                    pass
            same_count = len(left) == len(parts_)
            for k, n in enumerate(parts_):
                raw = b.read(n)
                try:
                    core, refs = chart_core(raw)
                except Exception:
                    continue
                hit = next((x for x in left if x[1:] == (core, refs)), None) or next((x for x in left if x[1] == core), None)
                if hit:
                    left.remove(hit)
                    data = re.sub(rb"<c:userShapes\b[^>]*/>|<c:externalData\b.*?</c:externalData>|<c:externalData\b[^>]*/>", b"", hit[0], flags=re.S)
                    if re.search(rb'\br:(?:id|embed|link)="', data):      # 画像で塗った所など。画像の部品は落ちているので、そのままは戻せない
                        data = keep_looks(hit[0], raw)
                    elif hit[2] != refs:
                        old_refs = [html.unescape(m[2].decode("utf-8")) for m in CHART_F.finditer(data)]
                        if old_refs != hit[2] or len(refs) != len(old_refs):
                            data = keep_looks(hit[0], raw)
                        else:
                            to = iter(refs)
                            data = CHART_F.sub(lambda m: m[1] + html.escape(next(to), quote=False).encode("utf-8") + m[3], data)
                            data = re.sub(rb"<c:(numCache|strCache|multiLvlStrCache)>.*?</c:\1>", b"", data, flags=re.S)      # 前の範囲の値の控え
                elif same_count and first[k] in left:
                    hit = first[k]
                    data = keep_looks(hit[0], raw)
                else:
                    continue
                if note := next((t for kind, t in rels_of(a, from_[hit[0]]).values() if kind.endswith("/chartUserShapes") and t in a.namelist() and not rels_of(a, t)), None):      # 画像を含むものは、画像の部品も要るので戻せない
                    part = next(f"xl/drawings/chartshapes{x}.xml" for x in range(1, 9999) if f"xl/drawings/chartshapes{x}.xml" not in more and f"xl/drawings/chartshapes{x}.xml" not in b.namelist())
                    if (with_note := add_note(data, "rIdShapes")) != data and rels_name(n) not in b.namelist():
                        data = with_note
                        more[part] = a.read(note)
                        more[rels_name(n)] = f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdShapes" Type="{R_NS}/chartUserShapes" Target="/{part}"/></Relationships>'.encode()
                if data != raw:
                    ET.fromstring(data)
                    chart_core(data)
                    files[n] = data
        if not files:
            return 0
        tmp = new.with_name(new.name + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as c:
            if more:
                files["[Content_Types].xml"] = b.read("[Content_Types].xml").replace(b"</Types>", "".join(
                    f'<Override PartName="/{x}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/>' for x in more if x.startswith("xl/drawings/chartshapes")).encode() + b"</Types>")
            for i in b.infolist():
                c.writestr(i, files.get(i.filename) or b.read(i))
            for x, v in more.items():
                c.writestr(x, v)
    try:
        for x in files.values():
            ET.fromstring(x)
        openpyxl.load_workbook(io.BytesIO(tmp.read_bytes())).close()
    except Exception:
        tmp.unlink()
        return 0
    tmp.replace(new)
    return len(files)


def fix_none(path: Path) -> int:
    """グラフの中の None を空の文字に戻す。ほかの部品は1文字も変えない。"""
    tmp, count = path.with_name(path.name + ".tmp"), 0
    with zipfile.ZipFile(path) as a, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as b:
        for i in a.infolist():
            data = a.read(i)
            if CHART.fullmatch(i.filename):
                data, n = NONE_TEXT.subn(lambda m: b"<" + m[1] + m[2] + b"></" + m[1] + b">", data)
                count += n
            b.writestr(i, data)
    tmp.replace(path)
    return count


# ---- 設計書 -----------------------------------------------------------------
class Item:
    def __init__(self, id_: str, title: str):
        self.id, self.title, self.text = id_, title, ""
        self.boxes: list[Box] = []
        self.inputs: list[Box] = []
        self.errors_ok: list[Box] = []
        self.macros: list[str] = []
        self.macro_print = ""
        self.macro_names: set[str] = set()      # VBA の Range("名前") が指す名前
        self.tests: list[str] = []
        self.bad: list[str] = []      # 「範囲」の読めない所
        self.words: list[tuple[str, str]] = []      # 「入力」「エラー可」に書かれた、範囲ではない文


def split_ranges(text: str) -> list[str]:
    return [x.strip().strip("`") for x in re.findall(r"(?:'(?:[^']|'')*'|[^,、'])+", text) if x.strip()]


def plain_range(text: str) -> str:
    """「設定シートの B2:B8」「F列」を、範囲の書き方にする。"""
    text = re.sub(r"(?<![A-Za-z0-9$])([A-Za-z]{1,3})\s*列", r"\1:\1", text.strip())
    m = re.fullmatch(r"(.+?)\s*シートの?\s*(\$?[A-Za-z]{1,3}(?:\$?\d+)?(?::\$?[A-Za-z]{1,3}(?:\$?\d+)?)?)", text)
    if m and "!" not in text:
        name = m[1].strip("「」『』\"' ")
        return f"'{name}'!{m[2]}"
    return text


def drop_notes(text: str) -> str:
    """引用符の外にある（…）の注を除く。「表（込み）!*」のような、シート名の中のかっこは残す。"""
    return re.sub(r"('(?:[^']|'')*')|[（(][^（）()]*[）)](?![^、,\s（）()'!]*!)", lambda m: m[1] or "", text)


RANGE_CALL = re.compile(r'\bRange\(\s*"([^"]+)"\s*\)', re.I)


def vba_text(path: Path) -> str:
    data = path.read_bytes()
    for code in ("utf-8-sig", "cp932"):
        try:
            return data.decode(code).replace("\r\n", "\n")
        except UnicodeDecodeError:
            pass
    raise Stop(f"{path.name} の文字コードを読めない（UTF-8 で保存する）")


def read_spec(root: Path) -> tuple[str, list[Item]]:
    """(決まり, 設計項目)。項目は「## R1 題名」から次の見出しまで。"""
    path = root / SPEC
    if not path.exists():
        raise Stop(f"{SPEC} が無い。先に init する")
    return parse_spec(path.read_text(encoding="utf-8-sig"), root)


def parse_spec(text: str, root: Path) -> tuple[str, list[Item]]:
    rules, items, where = [], [], None
    for line in text.splitlines():
        head = re.match(r"^##\s+(.*)$", line)
        if head:
            m = re.match(r"(R\d+)\s*(.*)", head[1].strip())
            where = Item(m[1], m[2]) if m else "rules" if head[1].strip().startswith("決まり") else None
            if m:
                items.append(where)
            continue
        if where == "rules":
            rules.append(line)
        elif where is not None:
            where.text += line.rstrip() + "\n"
            m = re.match(r"^\s*[-*]\s*(範囲|入力|確認|エラー可|マクロ)\s*[:：]\s*(.*)$", line)
            if m and m[1] == "確認" and m[2].strip():
                where.tests.append(m[2].strip().strip("`"))
            elif m and m[1] == "マクロ":
                where.macros += re.findall(r"vba_[^\s、,（(`]+\.txt", m[2])
                codes = [(n, vba_text(root / n)) for n in where.macros if (root / n).exists()]
                where.macro_print = digest(codes)
                where.macro_names = {x.lower() for _, code in codes for x in RANGE_CALL.findall(code)}
            elif m and m[1] != "確認":
                sheets = {b[0] for b in where.boxes}
                home = sheets.pop() if len(sheets) == 1 else None      # シート名を省いたときは、同じ行の前の範囲か、項目のシート
                for ref in split_ranges(drop_notes(m[2])):
                    box = parse_ref(plain_range(ref), home)
                    if box and box[0]:
                        {"範囲": where.boxes, "入力": where.inputs, "エラー可": where.errors_ok}[m[1]].append(box)
                        home = box[0]
                    elif m[1] == "範囲":
                        where.bad.append(ref)
                    else:      # 読めなければ、特別扱いしないだけ（見直しを求める側に倒れる）なので、止めない
                        where.words.append((m[1], ref))
    return "\n".join(rules).strip(), items


def item_owns(item: Item, book: Book) -> tuple[list[Cell], dict, dict]:
    """項目が受け持つ (セル, 使っている名前, 入力規則)。"""
    cells, names = book.pick(item.boxes), {}
    rules = {k: v for k, v in book.rules.items() if any(overlap(a, b) for a in book.rule_boxes(k) for b in item.boxes)}
    for f, home in [(book.formulas[c], c[0]) for c in cells if c in book.formulas] + [(f, k[0]) for k in rules for f in book.rule_formulas[k]]:
        names.update(book.names_used(f, home))
    names.update({k: v for k, v in book.names.items() if k[1] in item.macro_names
                  or (k[1].startswith("印刷") and any(b[0] == k[0] for b in item.boxes))})
    return cells, names, rules


def item_print(item: Item, book: Book) -> str:
    """設計項目の文章と、受け持つ中身の指紋。「入力」の範囲の値は変わってよいので含めない（式は含める）。"""
    cells, names, rules = item_owns(item, book)
    skip = {c for c in book.pick(item.inputs) if c not in book.formulas} if item.inputs else set()
    return digest((item.title, item.text.strip(), sorted((c, repr(book.cells[c])) for c in cells if c not in skip),
                   sorted(map(repr, names.items())), sorted(rules.items()), item.macro_print))


TEST = re.compile(r"((?:'(?:[^']|'')*'|[^'<>=])+?)\s*(<=|>=|<>|=|<|>)\s*(.+?)(?:\s*(?:±|\+/?-)\s*(\d+(?:\.\d+)?(?:[eE]-?\d+)?))?")


def read_test(text: str) -> tuple[Box, str, str, str | None] | None:
    """「集計!B5 = 120 ± 0.01」を (左のセル, 記号, 右, 幅) にする。読めなければ None。"""
    text = text if re.search("[<>=]", text) else text.replace("＝", "=", 1)
    note = re.fullmatch(r"(.+?)\s*[（(][^（）()]*[）)]", text)      # 「= 120 ± 0.01（全体の合計）」の注。右が数・日付・セルと読めるときだけ除く
    if note and (m := TEST.fullmatch(note[1])) and m[2] == "=" and (as_value(m[3].strip()) is not None or parse_ref(m[3], None)):
        text = note[1]
    m = TEST.fullmatch(text)
    left = parse_ref(m[1], None) if m else None
    return (left, m[2], m[3].strip(), m[4]) if left and left[0] and left[1:3] == left[3:5] else None


def test_cells(item: Item) -> list[Cell]:
    """「確認」の左側のセル。"""
    return [t[0][:3] for t in map(read_test, item.tests) if t]


def source_print(item: Item, items: list[Item], book: Book) -> str:
    """結果を左右する、よその式と定数の指紋。答えの分かっている値で確かめられない式は、これが変わったら人が数字を見る。"""
    free = [b for i in items for b in i.inputs]
    tested = test_cells(item)
    sure = {*tested, *book.upstream(tested)}
    return digest([(c, repr(book.cells[c])) for c in book.upstream([c for c in book.pick(item.boxes) if c not in sure])
                   if c in book.formulas or not any(inside(c, b) for b in free)])


def above_print(item: Item, items: list[Item], book: Book) -> str:
    """この項目の式が直接見ている、ほかの項目の文章の指紋（式は同じでも、もとの決まりや意味が変わったことに気づくため）。"""
    seen = {b for c in book.pick(item.boxes) if c in book.formulas for b in book.refs(c)[0]}
    return digest([(x.title, x.text.strip()) for x in items if x is not item and any(overlap(a, b) for a in x.boxes for b in seen)])


def confirmation(item: Item, items: list[Item], book: Book, note: str, time: str) -> dict:
    return {"print": item_print(item, book), "source": source_print(item, items, book), "above": above_print(item, items, book), "note": note, "time": time}


def below_changed_text(p: "Project", items: list[Item], book: Book) -> list[Item]:
    """自分は変わっていないが、もとになる項目の文章が、最後に確かめたあとで変わった項目。"""
    out = []
    for i in items:
        now = item_print(i, book)
        seen = [x["above"] for x in p.state["confirmed"].get(i.id, []) if x["print"] == now and "above" in x]
        if seen and above_print(i, items, book) != seen[-1]:
            out.append(i)
    return out


def books_in(root: Path) -> list[Path]:
    """ここにあるブック（Excel の一時ファイルと、道具の控えを除く）。"""
    return sorted(x for x in root.glob("*.xlsx") if not x.name.startswith(("~$", *OWN)))


# ---- 版と状態 ----------------------------------------------------------------
class Project:
    def __init__(self, root: Path):
        self.root = root
        self.old_style = (root / HISTORY / "state.json").exists()      # 前の版の道具は、history フォルダに入れていた
        self.shown = HISTORY + ("/" if self.old_style else "_")
        try:
            self.state = json.loads((self.at("state.json")).read_text(encoding="utf-8"))
        except FileNotFoundError:
            books = [x.name for x in books_in(root)]
            raise Stop(f"履歴（{HISTORY}_state.json）がここ（{root}）に無い。ブックのある場所で動かしているかを確かめる。まだ始めていないなら、直す前のブックで "
                       f"python {Path(__file__).name} init {books[0] if len(books) == 1 else 'ブック.xlsx'} を動かす"
                       "（もう直してしまったときは、直す前のブックを戻してから。もとの状態が無いと、何が変わったかを調べられない）") from None
        self.book_path = root / self.state["book"]
        self.source = root / self.state["py"] if self.state.get("py") else None
        self._before: tuple | None = None
        self.moved: dict[Cell, tuple] | None = None      # 前の版と結果が違う式
        self.newborn = False      # AI が作ったばかりのブックの、最初の点検か
        self.still = 0      # 移っただけで結果は同じ式の数
        self.vals: dict[Cell, object] | None = None      # check が計算した結果
        self.rewrite: list[tuple[str, str, str]] = []      # 覚えた数字の書き換え（項目, 前, 後）
        self.asked: list[dict] = []      # 本人に聞くこと（番地・何について・画面の文）。about が空なら、覚えた数字の変化

    def at(self, name: str) -> Path:
        """履歴のファイルの場所。"""
        return self.root / f"{self.shown}{name}"

    def sync_py(self) -> None:
        """正本の .py と、並べて残す .py.txt をそろえる。片方だけならもう片方を作り、片方だけ直されていれば写す。"""
        if not self.source:
            return
        seen, back = self.state.setdefault("txt", {}), []
        names = {x.name[:-4] for x in self.root.glob("*.py.txt")} | {x.name for x in self.root.glob("*.py")} | {self.source.name}
        for n in sorted(x for x in names if x not in TOOLS and not x.startswith(OWN)):
            py, txt = self.root / n, self.root / f"{n}.txt"
            if not py.exists() and not txt.exists():
                last = next((v for v in reversed(self.state["versions"]) if n in v["files"] and self.stored(v["n"], n).exists()), None)
                if last is None:
                    raise Stop(f"正本の {n} も {n}.txt も無い。元のファイルを、ブックと同じ場所に置く")
                shutil.copyfile(self.stored(last["n"], n), py)
                print(f"注意: {n} が無くなっていたので、版 {last['n']} の写しから戻した。それより後の直しは残っていない", file=sys.stderr)
            if not py.exists():
                shutil.copyfile(txt, py)
                back.append(txt.name)
            elif txt.exists() and py.read_bytes() != txt.read_bytes():
                if digest(py.read_bytes()) == seen.get(n):
                    shutil.copyfile(txt, py)
                    print(f"{txt.name} が直されていたので、{n} に写した", file=sys.stderr)
                elif digest(txt.read_bytes()) == seen.get(n):
                    shutil.copyfile(py, txt)
                else:
                    raise Stop(f"{n} と {txt.name} の中身が違い、どちらが新しいか分からない。残すほうを決めて、もう片方を別の場所へ移してからやり直す")
            elif not txt.exists():
                shutil.copyfile(py, txt)
            seen[n] = digest(py.read_bytes())
        if back:
            print(f".py が無くなっていたので、{back[0]}{f' など {len(back)} 個' if len(back) > 1 else ''} から戻した", file=sys.stderr)
        self.write_state()

    def write_state(self) -> None:
        tmp = self.at("state.tmp")
        tmp.write_text(json.dumps(self.state, ensure_ascii=False, indent=1), encoding="utf-8")
        tmp.replace(self.at("state.json"))

    def tracked(self) -> list[str]:
        """版に入れるファイル。--py のときは同じフォルダの .py（分けて書いた部品）と、.py に名前が書いてあるデータも入れる。"""
        names = [self.state["book"], SPEC, *sorted(p.name for p in self.root.glob("vba_*.txt"))]
        if self.source:
            codes = sorted(p.name for p in self.root.glob("*.py") if p.name not in TOOLS and not p.name.startswith(OWN))
            text = "\n".join((self.root / n).read_bytes().decode("utf-8", "replace") for n in codes)
            known = {*names, *codes, *TOOLS, self.state["guide"]}
            folders = [d for d in self.root.iterdir() if d.is_dir() and d.name != HISTORY and d.name[0] not in "._"]
            near = [*(x for x in self.root.iterdir() if not x.name.startswith(OWN)), *(x for d in folders for x in d.iterdir() if x.name in text or (x.suffix == ".py" and d.name in text))]
            names += codes + sorted(n for x in near if x.is_file() and not x.name.endswith(".py.txt") and (n := x.relative_to(self.root).as_posix()) not in known and (x.name in text or x.suffix == ".py"))
        return [n for n in names if (self.root / n).exists()]

    def stored(self, n: int, name: str) -> Path:
        """版 n の写し。フォルダを作れない環境でも使えるよう、同じ場所に並べる。"""
        path = self.at(f"{n:04d}_{name.replace('/', '__')}")
        if name.endswith(".py"):      # .py は .py.txt で残す。前の版の道具が .py のまま残したものは、そのまま使う
            text = path.with_name(path.name + ".txt")
            return path if path.exists() and not text.exists() else text
        return path

    def book_at(self, n: int | None) -> Path:
        return self.stored(self.version(n)["n"], self.state["book"])

    def version(self, n: int | None = None) -> dict:
        n = self.state["versions"][-1]["n"] if n is None else n
        v = next((v for v in self.state["versions"] if v["n"] == n), None)
        if v is None:
            raise Stop(f"版 {n} は無い")
        for name, sha in v["files"].items():
            f = self.stored(n, name)
            if name.endswith(".py") and not f.exists():      # .py を保存できない環境で消えたもの。ブックの点検には要らないので、戻すときだけ止める
                continue
            if not f.exists() and self.at(PACK).exists() and v not in self.state["versions"][-2:]:
                raise Stop(f"版 {v['n']} の写しは、まとめ（{self.shown}{PACK}）に入れていない古い版なので、ここには無い")
            if not f.exists() or digest(f.read_bytes()) != sha:
                raise Stop(f"{f.relative_to(self.root).as_posix()} が保存したときと違う（書き換えられたか消えた）")
        return v

    def dirty(self) -> list[str]:
        old = self.state["versions"][-1]["files"]
        now = {n: digest((self.root / n).read_bytes()) for n in self.tracked()}
        return sorted(n for n in old.keys() | now.keys() if old.get(n) != now.get(n))

    def py_print(self) -> str:
        return digest([(n, digest((self.root / n).read_bytes())) for n in self.tracked() if n not in (self.state["book"], SPEC) and not n.startswith("vba_")])

    def built(self, book: Book, file: Path) -> None:
        """今のブックは今の .py から作ったものだ、と記録する。file は .py が出したままのファイル。"""
        self.state.update(py_print=self.py_print(), built=book.fingerprint(), built_file=digest(file.read_bytes()))
        self.write_state()

    def keep(self, names: list[str]) -> str:
        """置き換える前のファイルを、中身を読まずにそのまま控える。"""
        head = "replaced_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        for n in names:
            if (self.root / n).exists():
                shutil.copyfile(self.root / n, self.at(f"{head}_{n.replace('/', '__')}" + ".txt" * n.endswith(".py")))
        return f"{self.shown}{head}_*"

    def build(self) -> Book:
        """今のブック。--py のときは、.py が変わったら作り直す。手で直された値や式があれば、消さずに止まる。"""
        if self.source is None:
            if not self.book_path.exists():
                others = [x.name for x in books_in(self.root)]
                raise Stop(f"{self.state['book']} が無い。" + (f"{others[0]} が、名前を変えた同じブックなら、{self.state['book']} という名前に写してから続ける（残す場所の名前は、そのあとで本人の好きな名前にしてよい）。"
                           if len(others) == 1 else "") + "前の版に戻してよいときだけ restore")
            return Book(self.book_path)
        now = Book(self.book_path) if self.book_path.exists() else None
        old = self.state.get("built")
        if now and old and now.fingerprint() != old:
            base = self.base_book
            hand = name_changes(base, now)[:5] + show_changes(changes(base, now), 5)
            raise Stop(f"{self.state['book']} が .py を通さずに直されている。作り直すと消えるので止めた。\n  最後の合格版との違い: "
                       + "\n  ".join(hand or ["名前の定義など"]) + f"\nその変更を {self.source.name} に移し、{self.state['book']} を別の場所へ移してからやり直す。手で直した今のブックのほうを残すなら code --end --keep-book"
                       f'（全部を見るには save "手直し" --wip のあと、diff {self.state["versions"][-1]["n"]} {self.state["versions"][-1]["n"] + 1} --all）')
        if now and old and self.state["py_print"] == self.py_print():
            return now
        out = self.at("tmp_" + self.state["book"])
        out.unlink(missing_ok=True)
        before = self.book_path.read_bytes() if self.book_path.exists() else None
        try:
            try:
                r = subprocess.run([sys.executable, str(self.source), str(out)], cwd=self.root, capture_output=True, text=True,
                                   encoding="utf-8", errors="replace", env={**os.environ, **dict.fromkeys(("TMPDIR", "TEMP", "TMP"), str(self.root)),
                                        "PYTHONIOENCODING": "utf-8"})      # openpyxl の一時ファイルも自分のフォルダの中に置かせる
            except OSError as e:
                raise Stop(f"この環境では {self.source.name} を動かせない（{e}）。--py を使わず、.xlsx を直す方式で始める") from e
            if before != (self.book_path.read_bytes() if self.book_path.exists() else None):
                self.book_path.unlink(missing_ok=True) if before is None else self.book_path.write_bytes(before)
                raise Stop(f"{self.source.name} が {self.state['book']} を直接書いたので、元に戻した。保存先を決め打ちにせず、1つ目の引数に取る形にする"
                           "（例: wb.save(sys.argv[1])）")
            if r.returncode or not out.exists():
                raise Stop(f"{self.source.name} が動かない（出力先を1つ目の引数に取る形にする）:\n" + (r.stdout + r.stderr)[-1500:])
            if self.state["versions"]:
                put_back_charts(self.base(), out)
                put_back_details(self.base(), out)
                auto_rows(self.base(), out)
            even_columns(out)
            new = Book(out)
            if now and not old:
                if now.fingerprint() != new.fingerprint():
                    raise Stop(f"今ある {self.state['book']} と {self.source.name} の出力が違う: "
                               + "、".join(name_changes(now, new)[:5] + show_changes(changes(now, new), 5)) + "。.py を直してそろえる")
                self.built(now, out)      # 今のブックの見た目は .py の出力と違うかもしれない。次に作り直すとき、注意と控えが出る
                a, b = parts(self.book_path), parts(out)
                if less := [f"{k} {a[k]}→{b[k]}" for k in a if b[k] < a[k]]:
                    print(f"注意: {self.source.name} の出力には足りないものがある: {'、'.join(less)}。.py に足す", file=sys.stderr)
                return now
            if now and digest(self.book_path.read_bytes()) != self.state["built_file"]:
                print(f"注意: {self.state['book']} は作ったあとに保存し直されている。.py から作り直すので、色・幅・グラフなどを手で直していたら "
                      f"{self.source.name} に移す（前のブックの控え: {self.keep([self.state['book']])}）", file=sys.stderr)
            shutil.copyfile(out, self.book_path)
        finally:
            out.unlink(missing_ok=True)
        book = Book(self.book_path)
        self.built(book, self.book_path)
        return book

    def base(self) -> Path:
        """最後に点検を通った版のブック（途中の控えとは比べない。控えを挟んで変更や落ちた部品を隠せないように）。"""
        n = next(v["n"] for v in reversed(self.state["versions"]) if v["kind"] != WIP)
        return self.book_at(n)

    @functools.cached_property
    def base_book(self) -> Book:
        return Book(self.base())

    def read_cells(self, name: str) -> dict:
        path = self.at(name)
        if path.exists():
            return json.loads(path.read_text(encoding="utf-8"))
        return json.loads(gzip.decompress(self.at(name + ".gz").read_bytes()))      # 前の版の道具が残したもの

    def results(self) -> dict[Cell, object] | None:
        """最後の合格版の計算結果（保存したときに残したもの）。無ければ None。"""
        try:
            got = self.read_cells(RESULTS)
            return {(c[0], c[1], c[2]): v for c, v in got["cells"]} if got["book"] == digest(self.base().read_bytes()) else None
        except (OSError, ValueError, KeyError, EOFError):
            return None

    def before(self) -> tuple[dict[Cell, object] | None, str]:
        """前の合格版の計算結果。残したものが使えなければ計算し直す。今日の日付や乱数を使うブックは、いつも計算し直す。"""
        if self._before is None:
            old = self.base_book
            got = None if any(VOLATILE.search(f) for f in old.formulas.values()) else self.results()
            how = ""
            if got is None:
                vals, how = values(self.base(), old)
                got = None if vals is None else {c: plain_result(vals.get(c)) for c in old.formulas}
                if got and "LibreOffice" in how and (kept := self.results()):      # ここでは計算できない式は、残してある結果のまま
                    got.update({c: kept[c] for c in unknown_to_office(old) if c in kept})
            self._before = got, how
        return self._before

    def last_results(self) -> tuple[dict[Cell, object], str]:
        """今のブックを最後に check したときの計算結果。ブックがそのあと変わっていたら、最後の合格版の結果。"""
        try:
            got = self.read_cells(LATEST)
            if got["book"] == digest(self.book_path.read_bytes()):
                return {(c[0], c[1], c[2]): v for c, v in got["cells"]}, "今の計算結果"
        except (OSError, ValueError, KeyError, EOFError):
            pass
        return self.results() or {}, "最後の合格版の結果"

    def keep_latest(self, book: Book, vals: dict[Cell, object]) -> None:
        got = {"book": digest(self.book_path.read_bytes()), "cells": [(c, plain_result(vals.get(c))) for c in book.formulas]}
        self.at(LATEST).write_text(json.dumps(got, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    def keep_results(self, book: Book, vals: dict[Cell, object]) -> None:
        got = {"book": digest(self.base().read_bytes()), "cells": [(c, plain_result(vals.get(c))) for c in book.formulas]}
        self.at(RESULTS).write_text(json.dumps(got, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    def values(self, book: Book) -> tuple[dict[Cell, object] | None, str]:
        """計算結果。ここで計算できない式があり、値も式も同じブックを Excel が計算して保存したものが残っていれば、その結果を使う。"""
        got, how = values(self.book_path, book)
        if (got is None or "LibreOffice" in how) and unknown_to_office(book):
            mine, seen = book.fingerprint(), set()
            hand = [self.at("hand.xlsx")] if self.state.get("hand") else []
            for f in [*hand, *(self.stored(v["n"], self.state["book"]) for v in reversed(self.state["versions"]))]:
                if not f.exists() or (sha := digest(f.read_bytes())) in seen:
                    continue
                seen.add(sha)
                if len(seen) > 6:
                    break
                if not by_openpyxl(f) and not uncalculated(f) and not not_yet_calculated(f) and (x := Book(f)).fingerprint() == mine and "LibreOffice" not in (y := values(f, x))[1]:
                    return y
        return got, how

    def note_hand(self) -> bool:
        """前の版のあとで本人が Excel で保存し直したブックを控える。次の AI の直しで落ちた図形などを、ここから戻すため。"""
        if self.source or not self.book_path.exists():
            return False
        sha = digest(self.book_path.read_bytes())
        try:
            if any(v["files"].get(self.state["book"]) == sha for v in self.state["versions"]) or by_openpyxl(self.book_path) or by_office(self.book_path):
                return False
        except Stop:      # 壊れていても、log で版を見て戻せるように
            return False
        self.find_old()
        shutil.copyfile(self.book_path, self.at("hand.xlsx"))
        self.state["hand"] = sha
        self.write_state()
        return True

    def find_old(self) -> None:
        """本人が手を入れたブックが、最新の版より、それより前の版に近ければ、古い写しに手を入れたものとみなす。"""
        last = next(v for v in reversed(self.state["versions"]) if v["kind"] != WIP)
        name, now, seen, best = self.state["book"], Book(self.book_path), {last["files"].get(self.state["book"])}, None
        far = len(changes(self.base_book, now))
        for v in reversed(self.state["versions"]):
            f = self.stored(v["n"], name)
            if far and v["kind"] != WIP and v["files"].get(name) not in seen and f.exists() and len(seen) < 6:
                seen.add(v["files"].get(name))
                if (n := len(changes(Book(f), now))) < far:
                    far, best = n, v["n"]
        if best or self.state.get("old_book"):
            self.state["old_book"] = best
            if not best:
                self.state.pop("old_book")
            self.write_state()

    def look_base(self) -> Path:
        """図形やグラフなどを比べる相手: 本人が保存し直したブックがあればそれ、無ければ前の合格版。"""
        x = self.at("hand.xlsx")
        return x if self.state.get("hand") and x.exists() and digest(x.read_bytes()) == self.state["hand"] else self.base()

    def save(self, message: str, kind: str, summary: list[str]) -> int:
        n = self.state["versions"][-1]["n"] + 1 if self.state["versions"] else 1
        files = {}
        for name in self.tracked():      # 版の一覧（state.json）に載せるのは全部写し終えてから。途中で落ちた写しは次の save が上書きする
            shutil.copyfile(self.root / name, self.stored(n, name))
            files[name] = digest(self.stored(n, name).read_bytes())
        try:
            who = getpass.getuser()
        except (OSError, KeyError, ImportError):
            who = "?"
        when = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
        self.state.pop("restored", None)
        if kind != WIP and self.state.pop("hand", None):
            self.at("hand.xlsx").unlink(missing_ok=True)
        self.state["versions"].append({"n": n, "time": when, "who": who, "kind": kind, "message": message, "files": files, "py": self.state.get("py"),
                                       "made": {k: self.state.get(k) for k in MADE} if self.source else None})
        with open(self.at("LOG.md"), "a", encoding="utf-8") as f:
            f.write(f"## 版 {n}（{when} {who}）{kind}\n{message}\n" + "".join(f"- {s}\n" for s in summary) + "\n")
        self.write_state()
        return n


def changes(old: Book, new: Book) -> dict[Cell, tuple]:
    """変わったセル → (前, 後)。値・式が同じで表示形式だけ違うものも含む。"""
    out = {}
    for c in old.cells.keys() | new.cells.keys():
        a, b = old.cells.get(c), new.cells.get(c)
        if type(a) is not type(b) or a != b:
            out[c] = (a, b)
        elif old.formats[c] != new.formats[c]:
            out[c] = (f"表示形式 {old.formats[c]}", f"表示形式 {new.formats[c]}")
    return dict(sorted(out.items()))


def name_changes(old: Book, new: Book) -> list[str]:
    def text(k):
        return f"名前 {k[1]}" + (f"（{k[0]}）" if k[0] else "")
    return ([f"{text(k)}: {short(old.names.get(k))} → {short(new.names.get(k))}" for k in
             sorted(old.names.keys() | new.names.keys(), key=repr) if old.names.get(k) != new.names.get(k)]
            + [f"入力規則 {k[0]}!{k[1]}: {short(old.rules.get(k), 120)} → {short(new.rules.get(k), 120)}" for k in
               sorted(old.rules.keys() | new.rules.keys()) if old.rules.get(k) != new.rules.get(k)]
            + [f"表 {k}: 範囲か列が変わった" for k in sorted(old.tables.keys() | new.tables.keys()) if old.tables.get(k) != new.tables.get(k)]
            + [f"シート {s}: {'足した' if s in new.sheets else '消えた'}" for s in [*new.sheets, *old.sheets] if (s in new.sheets) != (s in old.sheets)]
            + [f"反復計算（循環を許す設定）: {'有効にした' if new.iterate else '無効にした'}"] * (old.iterate != new.iterate)
            + ["シートの並びが変わった"] * ([s for s in old.sheets if s in new.sheets] != [s for s in new.sheets if s in old.sheets])
            + [f"シート {s}: {'隠した' if s in new.hidden else '表示した'}" for s in new.sheets if s in old.sheets and (s in new.hidden) != (s in old.hidden)]
            + [f"{k}の数: {a[k]} → {b[k]}" for a, b in [(parts(old.path), parts(new.path))] for k in a if a[k] != b[k] and k not in ("入力規則", "表")])


def same_after_move(old: Book, new: Book, c: Cell, d: Cell) -> bool:
    """old の c の式が、new の d へ移ったものか。参照は、そのままか、同じだけずれていて、見ている中身が変わっていないこと。"""
    dr, dc = d[1] - c[1], d[2] - c[2]
    try:
        a, b = tokens(old.formulas[c]), tokens(new.formulas[d])
    except Exception:
        return False
    if len(a) != len(b):
        return False

    def kept(x: Cell, y: Cell) -> bool:
        p, q = old.cells.get(x), new.cells.get(y)
        return p == q or (x in old.formulas and y in new.formulas)
    for (k1, s1, v1), (k2, s2, v2) in zip(a, b):
        if (k1, s1) != (k2, s2):
            return False
        if (k1, s1) != ("OPERAND", "RANGE"):
            if v1 != v2:
                return False
            continue
        x, y = parse_ref(v1, c[0]), parse_ref(v2, d[0])
        if not x or not y:
            if v1 != v2:
                return False
            continue
        if x[0].lower() != y[0].lower():
            return False
        ends = [((x[1], x[2]), (y[1], y[2])), ((x[3], x[4]), (y[3], y[4]))]
        if any(q not in (p, (p[0] + dr, p[1] + dc)) for p, q in ends):
            return False
        if x[1:3] == x[3:5] and y[1:3] == y[3:5] and not kept((x[0], x[1], x[2]), (x[0], y[1], y[2])):
            return False
    return True


def row_steps(old: Book, new: Book, ch: dict[Cell, tuple]) -> dict[str, list[int]]:
    """シートごとに、1つしか無い値がまとめて何行動いたか（多い順に3つまで）。"""
    out = {}
    for s in {c[0] for c in ch}:
        at = []
        for b in (old, new):
            seen: dict = {}
            for c in b.pick([(s, 1, 1, MAX_ROW, MAX_COL)]):
                if c not in b.formulas:
                    k = (c[2], repr(b.cells[c]))
                    seen[k] = None if k in seen else c[1]
            at.append(seen)
        n = collections.Counter(at[1][k] - r for k, r in at[0].items() if r and at[1].get(k) and at[1][k] != r)
        out[s] = [k for k, m in n.most_common(3)]
    return out


def moves(old: Book, new: Book, ch: dict[Cell, tuple]) -> dict[Cell, Cell]:
    """行や列を足したり抜いたりして移っただけのセル。元 → 先。"""
    out: dict[Cell, Cell] = {}
    good: dict[str, collections.Counter] = collections.defaultdict(collections.Counter)
    steps = [(k * s, 0) for k in range(1, 31) for s in (1, -1)] + [(0, k * s) for k in range(1, 11) for s in (1, -1)]
    guess = row_steps(old, new, ch)
    for c in sorted(c for c in ch if c in old.formulas):
        tried = list(dict.fromkeys([k for k, _ in good[c[0]].most_common(3)] + [(k, 0) for k in guess[c[0]]]))
        for dr, dc in [*tried, *(x for x in steps if x not in tried)] if len(good[c[0]]) or len(out) < 1 or c in new.cells else tried:
            d = (c[0], c[1] + dr, c[2] + dc)
            if d in ch and d in new.formulas and same_after_move(old, new, c, d):
                out[c] = d
                good[c[0]][(dr, dc)] += 1
                break
    for sheet, count in good.items():      # 同じだけずれた、値と文字
        for dr, dc in count:
            for c in ch:
                d = (c[0], c[1] + dr, c[2] + dc)
                if c[0] == sheet and c not in out and c in old.cells and c not in old.formulas and d in ch and old.cells[c] == new.cells.get(d):
                    out[c] = d
    return out


def left_behind(old: Book, new: Book, ch: dict[Cell, tuple], gone: dict[Cell, Cell]) -> dict[Cell, Cell]:
    """中身が移ったのに、元の場所を見たままの式 → 元の場所。"""
    out = {}

    @functools.lru_cache(maxsize=None)
    def stayed(x: Cell) -> bool:
        """見ている表の列がずれて、隣の式と同じ形になっただけ。見出しも行の名前も、元の番地のまま。"""
        return (x in new.formulas and x[0] in old.sheets and gone[x] in old.formulas and head_name(old, x) == head_name(new, x) and row_name(old, x) == row_name(new, x)
                and (head_name(old, x), row_name(old, x)) != (head_name(old, gone[x]), row_name(old, gone[x])))
    if gone:
        for c, f in new.formulas.items():
            if c not in ch and c in old.formulas:
                for b in new.refs(c)[0]:
                    x = b[:3]
                    if b[1:3] == b[3:5] and x in gone and not stayed(x):
                        if x[0] == c[0]:
                            to = (c[0], c[1] + gone[x][1] - x[1], c[2] + gone[x][2] - x[2])      # 同じ行（列）ごと移っていれば、同じ形の式が移った先にもある
                            if to in new.formulas and pattern(new.formulas[to], to[1], to[2]) == pattern(f, c[1], c[2]):
                                continue
                        out[c] = x
    return out


def renamed_sheets(old: Book, new: Book) -> dict[str, str]:
    """名前を変えたシート: 今の名前 → 前の名前（中身の半分より多くが同じものか、入れ替わったのが1枚だけのとき）。"""
    back: dict[str, str] = {}
    one = len(set(old.sheets) - set(new.sheets)) == len(set(new.sheets) - set(old.sheets)) == 1
    for s in (x for x in old.sheets if x not in new.sheets):
        mine = [(c, v) for c, v in old.cells.items() if c[0] == s]
        same = {t: sum(new.cells.get((t, *c[1:])) == v for c, v in mine) for t in new.sheets if t not in old.sheets and t not in back}
        if same and (one or max(same.values()) * 2 > len(mine)):
            back[max(same, key=same.get)] = s
    return back


def replaced_sheet(old: Book, new: Book, sheet: str) -> bool:
    """今のシートが、1枚消えて1枚増えたので改名とみなしたもので、中身は半分も同じでない（月のシートの入れ替わりなど）。"""
    was = renamed_sheets(old, new).get(sheet)
    if not was:
        return False
    mine = [(c, v) for c, v in old.cells.items() if c[0] == was]
    return sum(new.cells.get((sheet, *c[1:])) == v for c, v in mine) * 2 <= len(mine) or len(rest := [(c, v) for c, v in mine if countable(v) and c not in old.formulas]) > 3 and sum(new.cells.get((sheet, *c[1:])) == v for c, v in rest) * 4 < len(rest)


def true_renames(old: Book, new: Book) -> dict[str, str]:
    """名前だけを変えたシート。古い月を消して新しい月を足したもの（中身が違い、同じ作りのシートがほかにもある）は入れない。"""
    return {s: was for s, was in renamed_sheets(old, new).items() if not (replaced_sheet(old, new, s) and any(t in old.sheets and same_heads(new, s, t) for t in new.sheets if t != s))}


PLAIN_TOTAL = re.compile(r"=(?:SUM|AVERAGE|MAX|MIN|COUNT|MEDIAN|LARGE|SMALL|PRODUCT)\([^()]*\)", re.I)


def shifted_values(old: Book, new: Book, ch: dict[Cell, tuple]) -> dict[str, tuple[int, int, int]]:
    """値だけの行が、行の追加・削除でまとめてずれているシート → (初めの行, 終わりの行, ずれた行数)。"""
    out, guess = {}, row_steps(old, new, ch)
    for s in sorted({c[0] for c in ch}):
        mine = [c for c in ch if c[0] == s and c in old.cells and c not in old.formulas]
        if len({c[1] for c in mine}) < 3:
            continue
        for k in dict.fromkeys([*guess[s], *(x * y for x in range(1, 31) for y in (1, -1))]):
            hit = [c for c in mine if new.cells.get((s, c[1] + k, c[2])) == old.cells[c]]
            if len(hit) * 10 >= len(mine) * 9 and sum((s, c[1] + k, c[2]) in ch for c in hit) * 2 >= len(hit):
                out[s] = (min(c[1] for c in hit), max(c[1] for c in hit), k)
                break
    return out


def cut_off(old: Book, new: Book, ch: dict[Cell, tuple], shift: dict[str, tuple[int, int, int]]) -> list[Cell]:
    """行がずれて、見ていた行の一部が範囲の外に出たのに、直していない式。"""
    out = []
    if shift:
        for c in new.formulas:
            if c in ch or c not in old.formulas:
                continue
            for s, r1, c1, r2, c2 in new.refs(c)[0]:
                if s in shift and r2 > r1:
                    a, b, k = shift[s]
                    edge = range(max(r1, a), min(r2, b) + 1)
                    if edge and (edge[-1] + k > r2 or edge[0] + k < r1):
                        out.append(c)
                        break
    return out


def slid_off(old: Book, new: Book, gone: dict[Cell, Cell]) -> list[tuple[list[Cell], str]]:
    """計などの式だけが移り、範囲も一緒にずれたので、前から入っていた明細が範囲の外に出たもの。式の形は同じなので、見ただけでは気づけない。"""
    hit: dict[tuple, list[tuple[Cell, Box, Box]]] = collections.defaultdict(list)
    memo: dict[tuple, Cell | None] = {}
    number = lambda c: c in old.cells and is_number(old.cells[c]) and c not in old.formulas

    def left_out(b: Box, d: Box) -> Cell | None:
        """前の範囲 b に入っていて、今もあるのに、今の範囲 d に入っていない最初の数。"""
        dr, dc = (b[3] > b[1], 0) if d[1] != b[1] else (0, 1)
        if all(number((b[0], b[1] - dr * k, b[2] - dc * k)) for k in (1, 2)):      # 「直近3か月」のように、わざと途中から見ている
            return None
        _, cols, _, tables = lined_up(old, new, b[0])
        if b[2] == b[4] and cols.get(b[2], b[2]) != d[2]:      # 列を足して、隣の列の計が来た。ずれたのではない
            return None
        for t in tables:
            if b[1] == b[3] and t[2].get(b[1], b[1]) != d[1]:
                continue
            for r in range(b[1], min(b[3], b[1] + 5000) + 1):
                if to := t[2].get(r):
                    for k in range(max(b[2], t[0]), min(b[4], t[1]) + 1):
                        x, y = (b[0], r, k), (b[0], to, cols.get(k, 0))
                        if x in old.cells and is_number(old.cells[x]) and old.cells[x] == new.cells.get(y) and not inside(y, d):
                            return y
        return None
    for c, d in gone.items():
        if c not in old.formulas or d not in new.formulas or c[0] not in old.sheets:
            continue
        for x, y in zip(old.refs(c)[0], new.refs(d)[0]):
            if x == y or x[1:3] == x[3:5] or x[0] != y[0] or x[0] not in old.sheets or (x[3] - x[1], x[4] - x[2]) != (y[3] - y[1], y[4] - y[2]):
                continue
            if (x, y) not in memo:
                memo[x, y] = left_out(x, y)
            if memo[x, y]:
                hit[d[0], pattern(new.formulas[d], d[1], d[2])].append((d, x, y))
                break
    out = []
    for m in list(hit.values())[:6]:      # 行ごとの計など、同じ形の式はまとめて聞く
        cells, (d, x, y) = sorted(c for c, _, _ in m), min(m)
        out.append((cells, f"{'、'.join(a1(c) for c in cells[:3])}{f' ほか {len(cells) - 3}' if len(cells) > 3 else ''}{label(new, d)} が見る範囲が {box_text(x)} から {box_text(y)} にずれて、"
                           f"前から入っていた {a1(memo[x, y])}{label(new, memo[x, y])}「{short(new.cells[memo[x, y]], 20)}」が外れた。範囲を直さなくてよいか"))
    return out


def just_outside(old: Book, new: Book, ch: dict[Cell, tuple], gone: dict[Cell, Cell], shift: dict[str, tuple[int, int, int]]) -> dict[Cell, tuple[Box, Cell]]:
    """見ている範囲のすぐ外に、続きらしい行（列）が足されたのに、範囲が元のままの式 → (範囲, 足されたセル)。続きかどうかは決められないので、本人に聞く。"""
    back = {d: c for c, d in gone.items()}

    def kind(c: Cell) -> str:
        v = new.cells.get(c)
        return "" if v in (None, "") else "式" if c in new.formulas else "文字" if isinstance(v, str) and not re.match(r"\d{4}-\d\d-\d\d", v) else "数"
    fresh = {c for c in ch if kind(c) and (c not in old.cells or c in gone or c[0] in shift)}
    out: dict[Cell, tuple[Box, Cell]] = {}
    if not fresh:
        return out
    sheets = {c[0] for c in fresh}
    added = {c for c in ch if c in new.cells and c not in old.cells}
    rows_ = {(c[0], c[1]) for c in added} | {(c[0], None, c[2]) for c in added}

    def last(s: str, r1: int, r2: int, c: int) -> Cell:
        """範囲の中で、いちばん下の空でないセル（5行上まで）。"""
        return next(((s, r, c) for r in range(r2, max(r1, r2 - 5) - 1, -1) if kind((s, r, c))), (s, r2, c))
    others = [(f, b) for f in new.formulas if f in ch for b in new.refs(f)[0] if b[0] in sheets and b[1:3] != b[3:5]]      # 今回足した・直した式が見ている範囲
    for f, text in new.formulas.items():
        was = back.get(f, f)
        if was not in old.formulas:
            continue
        before = None
        for b in new.refs(f)[0]:
            s, r1, c1, r2, c2 = b
            if s in sheets and (r1, c1) == (r2, c2) and s != f[0] and not filled(new, f):      # 残高など、表の最後の行だけを見ている式
                x, y = (s, r1 + 1, c1), (s, r1, c1)
                if x in fresh and y in old.formulas and kind(x) == kind(y) == "式" and pattern(new.formulas[x], x[1], x[2]) == pattern(new.formulas[y], y[1], y[2]) and (s, r1 + 1, c1) not in old.cells:
                    out[f] = (b, x)
                    break
                continue
            if s not in sheets or r2 >= MAX_ROW or c2 >= MAX_COL or (r1, c1) == (r2, c2) or s == f[0] and (r2 == f[1] if r2 > r1 else c2 == f[2]):      # その行までの累計は除く
                continue
            if r2 > r1:
                down = r2 + 1
                while down < r2 + 6 and (s, down) in rows_ and not any(kind((s, down, c)) for c in range(c1, min(c2, c1 + 60) + 1)):      # 足した行のうち、この列が空の行（休みの日など）は飛ばす
                    down += 1
                near = [((s, down, c), last(s, r1, r2, c)) for c in range(c1, min(c2, c1 + 60) + 1)]
                a, _, k = shift.get(s, (0, 0, 0))
                if k > 0 and r1 == a + k:      # いちばん上に足されて、範囲だけが下へずれた
                    near += [((s, r1 - 1, c), (s, r1, c)) for c in range(c1, min(c2, c1 + 60) + 1)]
            else:
                right = c2 + 1
                while right < c2 + 6 and (s, None, right) in rows_ and not kind((s, r1, right)):
                    right += 1
                near = [((s, r1, right), next(((s, r1, c) for c in range(c2, max(c1, c2 - 5) - 1, -1) if kind((s, r1, c))), (s, r1, c2)))]
            hit = [x for x, y in near if x in fresh and x != f and (kind(x) == "文字") == (kind(y) == "文字") and kind(y) and not (kind(x) == "文字" and PLAIN_TOTAL.fullmatch(text))
                   and (kind(x) != "式" or y in new.formulas and pattern(new.formulas[x], x[1], x[2]) == pattern(new.formulas[y], y[1], y[2]) or not any(overlap(q, b) for q in new.refs(x)[0]))]      # 合計など、別の形の式は続きではない
            if not hit:
                continue
            before = before if before is not None else set(old.refs(was)[0])
            top = shift.get(s, (0, 0, 0))[2]
            if b not in before and (s, r1 - top, c1, r2 - top, c2) not in before:
                continue
            if any(g != f and inside(hit[0], q) and not overlap(q, b) and (q[2::2] == b[2::2] if r2 > r1 else q[1::2] == b[1::2]) for g, q in others):      # 翌月の合計など、続きを見る別の式も足してある
                continue
            beside = [(f[0], f[1] + dr, f[2] + dc) for dr, dc in ((1, 0), (-1, 0), (0, 1), (0, -1))]
            if any(x in new.formulas and pattern(new.formulas[x], x[1], x[2]) == pattern(text, f[1], f[2])
                   and any(q != b and inside(hit[0], q) for q in new.refs(x)[0]) for x in beside):      # 下へコピーした移動平均などで、隣の式が見ている
                continue
            out[f] = (b, hit[0])
            break
    return out


def filled(b: Book, c: Cell) -> bool:
    """上下か左右の隣に、同じ形の式がある（コピーして並べた式）。"""
    mine = pattern(b.formulas[c], c[1], c[2])
    return any(x in b.formulas and pattern(b.formulas[x], x[1], x[2]) == mine for x in ((c[0], c[1] + 1, c[2]), (c[0], c[1] - 1, c[2]), (c[0], c[1], c[2] + 1), (c[0], c[1], c[2] - 1)))


def in_column(b: Book, c: Cell) -> bool:
    """すぐ上か下に、同じ形の式が縦に2つ以上続いている。"""
    for k in (1, -1):
        x, y = (c[0], c[1] + k, c[2]), (c[0], c[1] + 2 * k, c[2])
        if x in b.formulas and y in b.formulas and pattern(b.formulas[x], x[1], x[2]) == pattern(b.formulas[y], y[1], y[2]):
            return True
    return False


ONE_CELL = re.compile(r"=\$?[A-Z]{1,3}\$?\d+|=(?:'[^']+'|[^'!()+\-*/&,\"]+)!\$?[A-Z]{1,3}\$?\d+")


CLOCK = re.compile(r"(?:\d+ days?, )?\d{1,3}:\d\d:\d\d(?:\.\d+)?")      # 時刻や経過時間として入っている値


def text_at(b: Book, c: Cell) -> str:
    """セルの文字。=入力!A3 のように、ほかのセルの文字を写しているだけの式も読む。"""
    for _ in range(5):
        if c in b.formulas:
            if not ONE_CELL.fullmatch(b.formulas[c]) or not (at := parse_ref(b.formulas[c][1:].replace("$", ""), c[0])):
                return ""
            c = at[:3]
            continue
        v = b.cells.get(c)
        return v if isinstance(v, str) and not countable(v) and not CLOCK.fullmatch(v) else ""
    return ""


def text_rows(b: Book, sheet: str, col: int) -> list[int]:
    """その列で、文字の入っている行。"""
    if not hasattr(b, "_texts"):
        b._texts = collections.defaultdict(list)
        for c in b.cells:
            if text_at(b, c):
                b._texts[c[0], c[2]].append(c[1])
        for rows in b._texts.values():
            rows.sort()
    return b._texts.get((sheet, col), [])


def head_name(b: Book, c: Cell, title: bool = False) -> str:
    """その列の、すぐ上にある見出しの文字。title なら、文字ばかりの列では、続いている文字のいちばん上。"""
    rows = text_rows(b, c[0], c[2])
    k = bisect.bisect_left(rows, c[1]) - 1
    if k < 0:
        return ""
    if title:
        t = k
        while t and rows[t - 1] == rows[t] - 1:
            t -= 1
        if text_at(b, c) and rows[k] == c[1] - 1 or k - t >= 3:
            k = t
    return text_at(b, (c[0], rows[k], c[2]))


def row_keys(b: Book) -> dict[Cell, str]:
    """行の名前の代わりになる、表の左端の日付・年・通し番号。文字の名前が無い表（月ごとの推移など）で、どの行の数字かを見分ける。"""
    if not hasattr(b, "_keys"):
        b._keys = {}
        cols = collections.defaultdict(list)
        for c, v in b.cells.items():
            if countable(v) and c not in b.formulas and (c[0], c[1], c[2] - 1) not in b.cells:
                cols[c[0], c[2]].append(c[1])
        for (s, k), rows in cols.items():
            rows.sort()
            start = 0
            for x in range(1, len(rows) + 1):
                if x < len(rows) and rows[x] == rows[x - 1] + 1:
                    continue
                run, start = rows[start:x], x
                got = [b.cells[s, r, k] for r in run]
                if len(run) < 3 or len(set(got)) < len(got) or sum(any(text_at(b, (s, r, q)) for q in range(k + 1, k + 4)) for r in run) * 2 > len(run):
                    continue
                if not all(isinstance(v, str) for v in got):      # 日付でなければ、年か、ほぼ続いた番号だけ。数量や値は名前ではない
                    if not all(isinstance(v, (int, float)) and v == int(v) for v in got) or not (all(1900 <= v <= 2200 for v in got) or min(got) >= 1 and len(got) > 3 and max(got) - min(got) < len(got) * 1.5):
                        continue
                b._keys.update({(s, r, k): str(v if isinstance(v, str) else int(v)) for r, v in zip(run, got)})
    return b._keys


def key_at(b: Book, c: Cell) -> str:
    """その行の、左にある日付・年・通し番号。"""
    keys = row_keys(b)
    return next((v for k in range(c[2] - 1, 0, -1) if (v := keys.get((c[0], c[1], k)))), "") if keys else ""


def row_name(b: Book, c: Cell) -> str:
    """その行の、いちばん左の文字。無ければ、日付・年・番号。"""
    return next((v for k in range(1, c[2]) if (v := text_at(b, (c[0], c[1], k)))), "") or key_at(b, c)


def other_row(old: Book, new: Book, ch: dict[Cell, tuple]) -> list[tuple[list[Cell], str]]:
    """並べ替えや移動で、違う行・消えた合計を見るようになった式。"""
    slipped, renamed, emptied = [], [], []
    for c, f in new.formulas.items():
        refs = [b[:3] for b in new.refs(c)[0] if b[1:3] == b[3:5]]
        if c in ch and c in old.formulas and (own := [b[:3] for b in old.refs(c)[0] if b[1:3] == b[3:5]]):
            if all(x[0] == c[0] and x[1] == c[1] for x in own) and refs and all(x[0] == c[0] for x in refs) and [x[2] for x in own] == [x[2] for x in refs] and any(x[1] != c[1] for x in refs):
                slipped.append(c)
        if c in ch or c not in old.formulas:
            continue
        for x in refs:
            if x in old.formulas and x not in new.cells:
                emptied.append((c, x))
            elif x[0] != c[0] and x in ch and (a := row_name(old, x)) and (b := row_name(new, x)) and a != b and (
                    not filled(new, c) or (me := row_name(new, c)) and (a in me or me in a)) and any(
                    v == a and k[0] == x[0] and k[1] != x[1] for k, v in new.cells.items()):
                renamed.append((c, x, a, b))
    out = []
    if slipped:
        out.append((sorted(slipped), f"自分の行を計算していた式 {len(slipped)} 個が、別の行を見ている（例: {a1(min(slipped))} {short(new.formulas[min(slipped)], 40)}）。並べ替えで、式の行番号がずれていないか"))
    for c, x, a, b in renamed[:5]:
        out.append(([c], f"{a1(c)} が見ている {a1(x)} は「{short(a, 20)}」の行だったが、今は「{short(b, 20)}」の行。見る場所を直さなくてよいか"))
    for c, x in emptied[:5]:
        out.append(([c], f"{a1(c)} が見ている {a1(x)} の式が無くなって、空になった。見る場所を直さなくてよいか"))
    return out


def alike(b: Book, s: str, t: str) -> bool:
    """2枚のシートが、同じ作りの表か（文字の半分以上が同じ場所にある）。"""
    mine = [(c[1:], v) for c, v in b.cells.items() if c[0] == t and isinstance(v, str) and c not in b.formulas and not countable(v) and not CLOCK.fullmatch(v)]
    return len(mine) >= 2 and sum(b.cells.get((s, *k)) == v for k, v in mine) * 2 >= len(mine)


def same_heads(b: Book, s: str, t: str) -> bool:
    """2枚のシートの見出しの行（文字が2つ以上並ぶ、いちばん上の行）が同じか。明細の中身が月ごとに違っても、写したシートだと分かる。"""
    def heads(x: str) -> tuple:
        lines = collections.defaultdict(dict)
        for c in b.pick([(x, 1, 1, 15, MAX_COL)]):
            if text_at(b, c):
                lines[c[1]][c[2]] = text_at(b, c)
        return next(((r, tuple(sorted(v.items()))) for r, v in sorted(lines.items()) if len(v) > 1), ())
    return alike(b, s, t) or heads(s) == heads(t) != ()


def new_sheets(old: Book, new: Book) -> list[tuple[list[Cell], str]]:
    """足したシートのうち、同じ作りのシートは使われているのに、どこからも使われていないものと、写した元の参照が残っているもの。"""
    back, out = true_renames(old, new), []
    seen_from = collections.defaultdict(set)      # シート → それを見ている、ほかのシート
    for c in new.formulas:
        for b in new.refs(c)[0]:
            if b[0] != c[0]:
                seen_from[b[0]].add(c[0])
    for s in new.sheets:
        if s in old.sheets or s in back or not (cells := sorted(c for c in new.cells if c[0] == s)):
            continue
        same = [t for t in new.sheets if t in old.sheets and alike(new, s, t)]
        used = [t for t in same if seen_from[t] - {s, *same}]
        key = next((c for c in cells if c in new.formulas), cells[0])
        if used and not seen_from[s] - {s, *same}:
            out.append(([key], f"足したシート「{s}」を、どの式も見ていない（同じ作りの「{used[-1]}」は {'・'.join(sorted(seen_from[used[-1]] - {s, *same})[:2])} が使っている）。合計などに入れなくてよいか"))
        for c in cells:
            if c in new.formulas and (hit := next((b[0] for b in new.refs(c)[0] if b[0] in same), None)) and any(
                    new.formulas.get((t, *c[1:])) == new.formulas[c] for t in same):
                out.append(([c], f"{a1(c)} は、写した元と同じ「{hit}」を見ている（{short(new.formulas[c], 40)}）。見るシートを直さなくてよいか"))
                break
        added = [y for y in new.sheets if y not in old.sheets and y not in back and y != s]      # 明細と集計のように、2枚以上を一緒に写したとき
        mate = {o: y for y in added for o in old.sheets if o in new.sheets and o not in same and same_heads(new, y, o)}
        looked = {b[0] for c in cells if c in new.formulas for b in new.refs(c)[0]}
        stale = [c for c in cells if c in new.formulas and any(b[0] in mate and mate[b[0]] in looked for b in new.refs(c)[0]) and any(new.formulas.get((t, *c[1:])) == new.formulas[c] for t in same)]
        if stale:
            hit = next(b[0] for b in new.refs(stale[0])[0] if b[0] in mate)
            out.append((stale, f"{'、'.join(map(a1, stale[:3]))} は、写した元と同じ「{hit}」を見ている（ほかの式は「{mate[hit]}」を見ている）。直し忘れでないか"))
    return out


def old_rows_left(old: Book, new: Book) -> list[str]:
    """先月のシートを写して今月分を入れたとき、下に残った先月の行。"""
    out, back = [], true_renames(old, new)

    def inputs(s: str) -> dict[int, dict[int, object]]:
        got: dict[int, dict[int, object]] = collections.defaultdict(dict)
        for c in new.pick([(s, 1, 1, MAX_ROW, MAX_COL)]):
            if c not in new.formulas:
                got[c[1]][c[2]] = new.cells[c]
        return {r: x for r, x in got.items() if any(countable(v) for v in x.values())}
    for s in new.sheets:
        if s in old.sheets or s in back:
            continue
        mine = inputs(s)
        for t in [t for t in new.sheets if t in old.sheets and same_heads(new, s, t)][-3:]:
            was = inputs(t)
            fresh = [r for r in sorted(mine) if mine[r] != was.get(r)]
            if len(fresh) < 3:
                continue
            r, left = fresh[-1] + 1, []
            while r in mine and mine[r] == was.get(r) and mine[r].keys() == mine[fresh[-1]].keys():
                left.append(r)
                r += 1
            if left:
                out.append(f"足したシート「{s}」の {left[0]}{f'〜{left[-1]}' if len(left) > 1 else ''} 行が、写した元の「{t}」と同じ中身のまま。前の行が残っていないかを見る")
                break
    return out[:3]


def pivots_behind(new: Book, ch: dict[Cell, tuple]) -> list[str]:
    """ピボットの元のデータを直した。ピボットの表は、本人が更新するまで前の数字のまま。"""
    out = []
    with zipfile.ZipFile(new.path) as z:
        for n in z.namelist():
            if not re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n):
                continue
            x = next((x for x in ET.fromstring(z.read(n)).iter() if x.tag.endswith("}worksheetSource")), None)
            if x is None:
                continue
            table = new.tables.get((x.get("name") or "").lower())
            b = table[0] if table else parse_ref(x.get("ref") or "", x.get("sheet"))
            hit = [c for c in ch if b and c[0] == b[0] and b[2] <= c[2] <= b[4]]
            if not hit:
                continue
            more = [c for c in hit if c[1] == b[3] + 1 and c in new.cells and (c[0], b[3], c[2]) in new.cells]
            out.append(f"ピボットの元のデータ（{box_text(b)}）を直した。ピボットの表は、本人が Excel で「データ → すべて更新」を押すまで前の数字のまま" + (f"。足した {more[0][1]} 行目は、元の範囲に入っていない（本人が「データソースの変更」で広げる）" if more else ""))
    return list(dict.fromkeys(out))[:3]


def bare_copies(old: Book, new: Book) -> list[str]:
    """足したシートに、同じ作りの前からあるシートの入力規則・条件付き書式・グラフが無い（copy_worksheet は写さない）。"""
    out, back, things = [], true_renames(old, new), collections.defaultdict(set)
    for kind, b in attached(new):
        things[b[0]].add(kind)
    with zipfile.ZipFile(new.path) as z:
        for s, parts_ in charts_of(z).items():      # グラフは、置いてあるシートで数える
            things[s].discard("グラフ")
            if parts_:
                things[s].add("グラフ")
        for s, (part, pic) in drawings(z).items():
            if pic and re.search(rb"<(?:xdr:)?(?:pic|sp|cxnSp|grpSp)[ >]", z.read(pic)):
                things[s].add("画像や図形")
            if b"<sheetProtection" in z.read(part):
                things[s].add("シートの保護")
    for s in new.sheets:
        things[s] |= {k for k in ("印刷範囲", "印刷タイトル行") if (s, k) in new.names} | ({"枠の固定"} if new.views.get(s, {}).get("freeze") else set())
    for s in new.sheets:
        if s in old.sheets or s in back:
            continue
        same = [t for t in new.sheets if t in old.sheets and alike(new, s, t)]
        if same and (less := [k for k in ("入力規則", "条件付き書式", "グラフ", "画像や図形", "枠の固定", "印刷範囲", "印刷タイトル行", "シートの保護") if k in things[same[-1]] and k not in things[s]]):
            out.append(f"足したシート「{s}」に、同じ作りの「{same[-1]}」にある{'・'.join(less)}が無い。写し忘れでないかを見る")
    return out[:3]


def moved_columns(old: Book, new: Book, ch: dict[Cell, tuple]) -> list[tuple[list[Cell], str]]:
    """列を挿して中身が横へずれた表を、列の番号（VLOOKUP の 3 など）や元の範囲のまま見ている式。"""
    out = []
    look = [(f, new.refs(f)[0]) for f in new.formulas if f not in ch and f in old.formulas and re.search(r"(?:LOOKUP|INDEX|OFFSET)\(", new.formulas[f], re.I)]
    seen: dict[tuple, dict[int, int]] = {}      # (シート, 列) → 文字がずれた先の列と、その数
    for c, (a, b) in ch.items():
        if isinstance(a, str) and c not in old.formulas and b != a:
            for k in range(max(1, c[2] - 10), c[2] + 11):
                if new.cells.get((c[0], c[1], k)) == a and old.cells.get((c[0], c[1], k)) != a:
                    here = seen.setdefault((c[0], c[2]), collections.Counter())
                    here[k] += 1
    done = set()
    for (s, col), to in sorted(seen.items()):
        if s in done:
            continue
        hit = [f for f, boxes in look if f[0] != s and any(q[0] == s and q[2] <= col <= q[4] and q[4] > q[2] for q in boxes)]
        if not hit:
            continue
        k = max(to, key=to.get)
        mine = [x for x in old.pick([(s, 1, col, MAX_ROW, col)]) if x not in old.formulas]
        if len(mine) < 2 or sum(new.cells.get((s, x[1], k)) == old.cells[x] for x in mine) * 2 < len(mine):
            continue
        done.add(s)
        name = head_name(old, (s, max(x[1] for x in mine) + 1, col), title=True)
        out.append((sorted(hit), f"「{short(name, 16)}」の列が {get_column_letter(col)} から {get_column_letter(k)} へずれたが、{a1(min(hit))} などの式（{short(new.formulas[min(hit)], 50)}）は元のまま。列の番号や範囲を直さなくてよいか"))
    return out


NEAREST = re.compile(r"[VH]LOOKUP\([^(),]*,[^(),]*,[^(),]*(?:,\s*(?:TRUE|1)?\s*)?\)|(?<![A-Z])LOOKUP\(|(?<!X)MATCH\([^(),]*,[^(),]*(?:,\s*1?\s*)?\)", re.I)


def out_of_order(old: Book, new: Book, ch: dict[Cell, tuple]) -> list[tuple[list[Cell], str]]:
    """「いちばん近い段」を引く表（送料や倍率の段など）が、小さい順でなくなった。"""
    for f, text in new.formulas.items():
        if NEAREST.search(text):
            for b in new.refs(f)[0]:
                if b[3] > b[1] and any(c[0] == b[0] and c[2] == b[2] and inside(c, b) for c in ch):
                    rows, was = ([v for c, v in sorted((c, v) for c, v in k.cells.items() if c[0] == b[0] and c[2] == b[2] and inside(c, b)) if isinstance(v, (int, float)) and not isinstance(v, bool)] for k in (new, old))
                    if len(rows) > 2 and rows != sorted(rows) and was == sorted(was):
                        return [([f], f"{a1(f)} は {box_text((b[0], b[1], b[2], b[3], b[2]))} から近い段を引くが、そこが小さい順に並んでいない。違う段を引くので、並べ直さなくてよいか")]
    return []


def attached(b: Book) -> set[tuple[str, Box]]:
    """式のほかに、範囲に付いているもの: グラフ・条件付き書式・入力規則・印刷範囲。行や列を足しても、openpyxl では付いて来ない。"""
    out = {("グラフ", x) for t in chart_texts(b.path) if t.startswith("参照 ") and (x := parse_ref(t[3:], None))}
    out |= {("条件付き書式", x) for x, t in b.layout if t.startswith("条件付き書式")}
    out |= {("結合", x) for x, t in b.layout if t.startswith("結合 ")} | {("テーブル", t[0]) for t in b.tables.values()} | {("絞り込み", x) for x in b.filters}
    for k in b.rules:
        out |= {("入力規則", x) for x in b.rule_boxes(k)} | {("入力規則の候補", x) for x in b.rule_refs(k)[0]}
    for (s, k), v in b.names.items():
        if k == "印刷範囲":
            out |= {("印刷範囲", x) for t in str(v).split(",") if (x := parse_ref(t if "!" in t else f"{q_sheet(s)}!{t}", s))}
    return {(k, x) for k, x in out if x[0] in b.sheets and x[3] < MAX_ROW and x[4] < MAX_COL}


def not_followed(old: Book, new: Book, ch: dict[Cell, tuple]) -> tuple[list[tuple[list[Cell], str]], list[str]]:
    """行や列を足したのに、元の範囲のままのグラフ・書式など。(中身がずれたもの, 続きに行が足されただけのもの)"""
    moved, grown = [], []
    touched = {c[0] for c in ch}

    @functools.lru_cache(maxsize=None)
    def same_rows(s: str, r1: int, r2: int, k1: int, k2: int) -> bool:
        """範囲の行の集まりが、前も今も同じ（並べ替えただけ）か。"""
        def rows(b: Book) -> collections.Counter:
            got = collections.defaultdict(list)
            for c in b.pick([(s, r1, k1, r2, k2)]):
                got[c[1]].append((c[2], pattern(b.formulas[c], c[1], c[2]) if c in b.formulas else repr(b.cells[c])))
            return collections.Counter(tuple(sorted(x)) for x in got.values())
        return rows(old) == rows(new)
    now_ = attached(new)
    for kind, b in sorted(attached(old) & now_):
        s = b[0]
        if s not in touched or s not in old.sheets:
            continue
        _, cols, weak_c, tables = lined_up(old, new, s)
        table = next((t for t in tables if t[0] <= b[2] <= t[1]), None)
        if not table:
            continue
        same = same_rows(s, b[1], b[3], table[0], table[1])      # 中身は前のままか、並べ替えただけ
        rows, weak_r = table[2], table[3]
        r = [x for x in range(b[1], min(b[3], b[1] + 5000) + 1) if x in rows and x not in weak_r]
        k = [x for x in range(b[2], b[4] + 1) if x in cols and x not in weak_c]
        to = b
        if r and k:
            y, x = [rows[n] for n in r], [cols[n] for n in k]
            to = (s, min(y) - (r[0] - b[1]), min(x) - (k[0] - b[2]), max(y) + b[3] - r[-1], max(x) + b[4] - k[-1])
            if min(to[1:]) < 1 or y != sorted(y) and max(y) <= b[3]:
                to = b
        if to[1:3] == b[1:3] and to[4] == b[4] and to[3] != b[3] and kind != "結合" and not new.pick_some([(s, b[3] + 1, b[2], max(to[3], b[3]), b[4])], 1) and not old.pick_some([(s, b[3], b[2], b[3], b[4])], 1):
            continue      # 余裕を持たせた範囲で、今も全部入っている
        if same:
            to = b
        if to != b and (kind, to) in now_:      # 移った先に、もう付いている
            continue
        if kind == "絞り込み" and to != b and to[2::2] == b[2::2]:      # 行が続きに増えただけなら、知らせるだけにする
            grown.append(f"{kind} {box_text(b)}")
            continue
        if to != b and (kind != "印刷範囲" or to[3] > b[3] or to[4] > b[4]):
            moved.append(([(s, b[1], b[2])], f"行や列を足して中身が {box_text(to)} へ移ったのに、{'印刷' if kind == '印刷範囲' else kind + 'の'}範囲は {box_text(b)} のまま。直さなくてよいか"))
            continue
        came = set(rows.values())
        x, y = [(s, n, b[2]) for n in (b[3] + 1, b[3])]
        if kind not in ("印刷範囲", "結合") and b[3] > b[1] and b[3] + 1 not in came and x in new.cells and y in new.cells and (is_number(new.cells[x]) or x in new.formulas) == (is_number(new.cells[y]) or y in new.formulas):
            grown.append(f"{kind} {box_text(b)}")
        elif kind == "印刷範囲" and b[3] + 1 not in came and old.pick_some([(s, b[3], b[2], b[3], b[4])], 1) and new.pick_some([(s, b[3] + 1, b[2], b[3] + 1, b[4])], 1):
            grown.append(f"{kind} {box_text(b)}")
        right = b[4] + 1
        if kind in ("印刷範囲", "テーブル", "絞り込み") and right not in set(cols.values()) and not old.pick_some([(s, b[1], right, b[3], right)], 1) and old.pick_some([(s, b[1], b[4], b[3], b[4])], 1) and len(new.pick([(s, b[1], right, b[3], right)])) > 1:
            grown.append(f"{kind} {box_text(b)}")
    return moved[:6], list(dict.fromkeys(grown))


def way(a, b) -> str:
    """値の変わり方の種類。文字を足した・取った・置き換えたものは、どこがどう変わったかまで見る。"""
    if a is None:
        return "空の所に入れた"
    if b is None:
        return "消した"
    if isinstance(a, str) and isinstance(b, str) and not countable(a) and not countable(b):
        h_ = next((k for k, (x, y) in enumerate(zip(a, b)) if x != y), min(len(a), len(b)))
        t_ = next((k for k, (x, y) in enumerate(zip(a[h_:][::-1], b[h_:][::-1])) if x != y), min(len(a), len(b)) - h_)
        cut, put = a[h_:len(a) - t_], b[h_:len(b) - t_]
        if h_ + t_ and (len(cut) < len(a) or not cut):
            twice = bool(put) and not cut and (b[max(0, h_ - len(put)):h_] == put or b[h_ + len(put):h_ + 2 * len(put)] == put)      # 「東京都」が「東京都都」になった
            return f"「{cut}」→「{put}」" + ("（2回かかった）" if twice else "")
        return "別の文字にした"
    if is_number(a) and is_number(b):
        return "別の数にした"
    return "別の種類の値にした"


def blanks_left(new: Book, s: str, k: int, put: list[int]) -> list[str]:
    """列をまとめて埋めたのに、空のまま残った行。"""
    put = sorted(put)
    if len(put) < 3 or k < 2:
        return []
    top, end = put[0], put[-1]
    beside = [r for r in range(top, end + 60) if (s, r, k) not in new.cells and (s, r, k - 1) in new.cells and (s, r, 1 if k > 2 else k - 1) in new.cells and not TOTAL.search(row_name(new, (s, r, k)))]
    beside = [r for r in beside if r < end or all((s, x, k - 1) in new.cells for x in range(end, r))]
    if not beside or len(beside) >= len(put):
        return []
    return [f"まとめて入れた {get_column_letter(k)} 列（{s}!{get_column_letter(k)}{top}〜{end}）に、空のままの行が {len(beside)} ある: " + "、".join(a1((s, r, k)) + label(new, (s, r, k)) for r in beside[:4]) + "。入れ忘れでないかを見る"]


def odd_changes(old: Book, new: Book, ch: dict[Cell, tuple], gone: dict[Cell, Cell]) -> list[str]:
    """列をまとめて変えたとき、大勢と違う変わり方をした少数のセルと、空のまま残った行。画面の見本に入らないので、必ず出す。"""
    out, came, cols = [], set(gone.values()), collections.defaultdict(list)
    slid = came_from(old, new, {c[0] for c in ch})
    for c in ch:
        if c not in came and c not in slid and c not in gone and c not in old.formulas and c[0] in old.sheets and c[0] in new.sheets:
            cols[c[0], c[2]].append(c)
    for (s, k), cells in sorted(cols.items()):
        if len(cells) < 4:
            continue
        box = (s, 1, k, MAX_ROW, k)
        if collections.Counter(repr(old.cells[c]) for c in old.pick([box])) == collections.Counter(repr(new.cells[c]) for c in new.pick([box])):      # 並べ替え
            continue
        pairs = [(c, new.cells[c] / old.cells[c]) for c in cells if is_number(old.cells.get(c)) and is_number(new.cells.get(c)) and old.cells[c]]
        added_ = collections.Counter(round(new.cells[c] - old.cells[c], 9) for c, _ in pairs)
        plus = len(pairs) >= 5 and added_.most_common(1)[0][1] * 5 >= len(pairs) * 4      # 全員に5点足した、など
        if plus and len(added_) > 1:
            step = added_.most_common(1)[0][0]
            far = [c for c, _ in pairs if round(new.cells[c] - old.cells[c], 9) != step]
            out.append(f"ほとんどは {step:+g} なのに、違う増え方: " + "、".join(f"{a1(c)}{label(new, c)} {result_text(old.cells[c])} → {result_text(new.cells[c])}" for c in far[:4]) + (f" ほか {len(far) - 4}" if len(far) > 4 else "") + "。よいかを見る")
        if len(pairs) >= 5 and not plus and abs((rate := sorted(x for _, x in pairs)[len(pairs) // 2]) - 1) > 0.001:
            far = [c for c, _ in pairs if abs(new.cells[c] - old.cells[c] * rate) > max(1 if abs(old.cells[c]) >= 20 else 0.5, abs(old.cells[c] * rate) * 0.03)]
            if len(far) * 5 <= len(pairs):      # 大半が同じ倍率
                if far:
                    out.append(f"ほとんどは約 {rate:.4g} 倍なのに、違う倍率: " + "、".join(f"{a1(c)}{label(new, c)} {result_text(old.cells[c])} → {result_text(new.cells[c])}" for c in far[:4]) + (f" ほか {len(far) - 4}" if len(far) > 4 else "") + "。桁や数を見る")
                top, end = min(c[1] for c, _ in pairs), max(c[1] for c, _ in pairs)
                while (s, end + 1, k) in new.cells and (s, end + 1, k) not in new.formulas:
                    end += 1
                same_ = [c for c in new.pick([(s, top, k, end, k)]) if c not in new.formulas and new.cells[c] == old.cells.get(c) and (is_number(new.cells[c]) and new.cells[c] or isinstance(new.cells[c], str) and re.fullmatch(r"[¥￥]?\d[\d,]*(?:\.\d+)?円?", new.cells[c].strip()))]
                if same_ and len(same_) * 2 <= len(pairs):
                    out.append(f"{get_column_letter(k)} 列をまとめて約 {rate:.4g} 倍にしたのに、変わっていない行: " + "、".join(f"{a1(c)}{label(new, c)} {short(new.cells[c], 20)}" for c in same_[:4]) + (f" ほか {len(same_) - 4}" if len(same_) > 4 else "") + "。抜けていないかを見る")
        kinds = collections.defaultdict(list)
        for c in cells:
            kinds["式にした" if c in new.formulas and c in old.cells else way(old.cells.get(c), new.cells.get(c))].append(c)
        most = max(kinds, key=lambda x: len(kinds[x]))
        few = [(w, m) for w, m in kinds.items() if w != most and len(m) * 3 <= len(cells) and not (w == "空の所に入れた" and all(c[1] <= min(x[1] for x in cells) for c in m))]
        if len(kinds[most]) * 2 > len(cells):
            few.sort(key=lambda x: ("2回" not in x[0], len(x[1])))
            if len(few) > 3:
                few[3:] = [(f"ほかの変わり方 {len(few) - 3} 種類", [c for _, m in few[3:] for c in m])]
            for w, m in few:
                what = "もとの中身を書きつぶした" if most == "空の所に入れた" and w != "消した" else f"ほとんどは{most}のに、{w}"
                out.append(f"{what}: " + "、".join(f"{a1(c)}「{short(old.cells.get(c, '（空）'), 30)}」→「{short(new.cells.get(c, '（空）'), 30)}」" for c in m[:4]) + (f" ほか {len(m) - 4}" if len(m) > 4 else "") + "。よいかを見る")
        out += blanks_left(new, s, k, sorted(c[1] for c in kinds.get("空の所に入れた", [])))
    for s in sorted({c[0] for c in ch if c[0] in old.sheets and c[0] in new.sheets}):      # 途中に差し込んだ列。前の同じ番地には、別の列の値があった
        for k in sorted({c[2] for c in ch if c[0] == s and c in new.cells} - set(lined_up(old, new, s)[1].values())):
            if (s, k) not in cols or not any(m.startswith("まとめて入れた") and f"（{s}!{get_column_letter(k)}" in m for m in out):
                out += blanks_left(new, s, k, [c[1] for c in new.pick([(s, 2, k, MAX_ROW, k)]) if c not in new.formulas and head_name(new, c)])
    return out


def lost_rows(old: Book, new: Book, ch: dict[Cell, tuple]) -> list[str]:
    """並べ替えなどで、行が無くなり、代わりに同じ行が2つになった。並べ替えた行に、色やメモが付いて来ていない。"""
    out = []
    for s in sorted({c[0] for c in ch}):
        if s not in old.sheets or s not in new.sheets:
            continue
        rows = []
        for b in (old, new):
            got = collections.defaultdict(list)
            for c in b.pick([(s, 1, 1, MAX_ROW, MAX_COL)]):
                if c not in b.formulas:
                    got[c[1]].append((c[2], repr(b.cells[c])))
            rows.append({r: tuple(sorted(x)) for r, x in got.items() if len(x) > 1 and any(v.startswith("'") for _, v in x)})
        a, b = (collections.Counter(x.values()) for x in rows)
        twice, none = [x for x in b if b[x] > max(1, a[x]) and x in a], [x for x in a if x not in b]
        if twice and none and len(none) <= 5:
            where = lambda x, k: next(r for r, v in rows[k].items() if v == x)
            name = lambda x: "・".join(v.strip("'") for _, v in x[:3])
            out.append(f"{s} で、無くなった行（{'、'.join(f'もとの {where(x, 0)} 行「{short(name(x), 30)}」' for x in none[:3])}）と、2つになった行（{'、'.join(f'「{short(name(x), 30)}」' for x in twice[:3])}）がある。並べ替えや写し間違いでないかを見る")
        at = {x: r for r, x in rows[0].items() if a[x] == 1}
        moved = {r: at[x] for r, x in rows[1].items() if b[x] == 1 and x in at and at[x] != r}
        if len(moved) > 1:
            marks = [collections.defaultdict(set) for _ in range(2)]
            for k, book_ in enumerate((old, new)):
                for c, v in book_.marks.items():
                    if c[0] == s:
                        marks[k][c[1]].add((c[2], v))
            painted = [r for r in rows[0] if marks[0].get(r)]
            left = [r for r in moved if marks[0].get(moved[r], set()) != marks[1].get(r, set()) and marks[0].get(r, set()) == marks[1].get(r, set())]
            if left and len(painted) * 2 < len(rows[0]):      # 1行おきの色などは、番地に付いているもの
                bad = [r for r in left if marks[1].get(r)] or left
                out.append(f"{s} の行を並べ替えたのに、色かメモが元の行の番地に残っている: {'、'.join(f'{r} 行{label(new, (s, r, 2))}' for r in sorted(bad)[:4])}。別の行のものになっていないかを見る")
    return out


def looks_changed(old: Book, new: Book, ch: dict[Cell, tuple]) -> list[str]:
    """シートを作り直したときなどに、見た目がまとめて消えたもの。"""
    out = []
    for s in old.sheets:
        if s not in new.sheets:
            continue
        a, b = ({c for c in x.marks if c[0] == s} for x in (old, new))
        if len(a) >= 3 and not b:
            out.append(f"{s}: 色やメモ {len(a)} セルが全部消えた")
        p, q = old.views.get(s, {}), new.views.get(s, {})
        if p.get("freeze") and not q.get("freeze"):
            out.append(f"{s}: 枠の固定（{p['freeze']}）が消えた")
        w, v = p.get("widths") or {}, q.get("widths") or {}
        if w and not v:
            out.append(f"{s}: 列の幅が全部もとに戻った")
        elif w and s in {c[0] for c in ch}:
            at = lambda x, k: x.get(get_column_letter(k), 9)
            left = [to for k, to in lined_up(old, new, s)[1].items() if to != k and at(v, to) == at(w, to) and abs(at(v, to) - at(w, k)) >= 3]
            if left:
                out.append(f"{s}: 列を動かしたのに、幅が元の番地に残っている（{'・'.join(get_column_letter(k) for k in sorted(left)[:5])} 列）")
        w, v = p.get("heights") or {}, q.get("heights") or {}
        if w and s in {c[0] for c in ch}:
            left = {to for t in lined_up(old, new, s)[3] for r, to in t[2].items() if to != r and v.get(to, 15) == w.get(to, 15) and abs(v.get(to, 15) - w.get(r, 15)) >= 5}
            if left:
                out.append(f"{s}: 行を動かしたのに、高さが元の番地に残っている（{'・'.join(map(str, sorted(left)[:5]))} 行）")
        share = min(1, q.get("size", 0) / max(1, p.get("size", 0)))
        for k, n in (p.get("looks") or {}).items():
            if n >= 3 and (m := (q.get("looks") or {}).get(k, 0)) * 2 < n * share:
                out.append(f"{s}: {k}のセルが {n}→{m} に減った")
        if p.get("paper") and not q.get("paper"):
            out.append(f"{s}: 印刷の設定（横向き・ヘッダー・フッター）が消えた")
        if p.get("hidden") and p["hidden"] != q.get("hidden"):
            out.append(f"{s}: 隠した列が、{'・'.join(sorted(p['hidden']))} から {'・'.join(sorted(q.get('hidden') or [])) or 'なし'} に変わった")
        if p.get("rows") and p["rows"] != q.get("rows"):
            a, b = (collections.Counter(x.get("rows") or []) for x in (p, q))
            show = lambda x: "・".join(list(x.elements())[:4]) + (" ほか" if sum(x.values()) > 4 else "")
            if gone_ := a - b:
                out.append(f"{s}: 隠していた行「{show(gone_)}」が、見えるようになった" + (f"（代わりに「{show(b - a)}」が隠れた）" if b - a else ""))
    return [f"見た目が変わった: {'、'.join(out[:5])}。わざとでなければ直す"] if out else []


def links_off(old: Book, new: Book) -> list[str]:
    """セルのリンク（URL・メール）が、行と一緒に動いていない・文字だけ直して行き先が前のまま・消えた。"""
    out = []
    if not old.links:
        return out
    here = came_from(old, new, {c[0] for c in old.links if c[0] in new.sheets})      # 今のセル → 前のセル
    back = {a: b for b, a in here.items()}
    wrong, stale, none = [], [], []
    for c, to in old.links.items():
        if c[0] not in new.sheets or c not in old.cells:
            continue
        d = back.get(c, c)
        text = lambda b, x: str(b.cells.get(x, "")).strip().lower()
        if text(old, c) != text(new, d):
            if text(new, d) and new.links.get(d) == to and re.sub(r"^mailto:|/$", "", to.lower()) == text(old, c).rstrip("/"):
                stale.append(d)
        elif d not in new.links:
            none.append(d)
        elif new.links[d] != to and new.links[d] in old.links.values():
            wrong.append(d)
    say = lambda cells: "、".join(f"{a1(c)}{label(new, c)}" for c in sorted(cells)[:4]) + (f" ほか {len(cells) - 4}" if len(cells) > 4 else "")
    if wrong:
        out.append(f"リンクが、別の行の行き先になっている: {say(wrong)}（{a1(min(wrong))}「{short(new.cells[min(wrong)], 30)}」→ {short(new.links[min(wrong)], 50)}）。行と一緒に、リンクも動かす")
    if stale:
        out.append(f"文字は変えたのに、リンクの行き先が前のまま: {say(stale)}（{a1(min(stale))}「{short(new.cells[min(stale)], 30)}」→ {short(new.links[min(stale)], 50)}）。cell.hyperlink も直す")
    if none:
        out.append(f"リンクが無くなった: {say(none)}。わざとでなければ付け直す")
    return out


def left_empty(old: Book, new: Book, ch: dict[Cell, tuple]) -> list[tuple[list[Cell], str]]:
    """足した列（行）で、両隣には同じ形の式があるのに、空のままのセル（7月の列の計など）。"""
    out = []
    for s in sorted({c[0] for c in ch}):
        if s not in old.sheets:
            continue
        _, cols, _, tables = lined_up(old, new, s)
        added = {c[2] for c in ch if c[0] == s and c in new.cells} - set(cols.values())
        for k in sorted(added)[:20]:
            for r in sorted({c[1] for c in new.pick([(s, 1, max(1, k - 1), MAX_ROW, max(1, k - 1))]) if c in new.formulas}):
                here, near = (s, r, k), [(s, r, k - 1), (s, r, k + 1) if (s, r, k + 1) in new.formulas else (s, r, k - 2)]
                if here in new.cells or not all(x in new.formulas for x in near):
                    continue
                shape = {pattern(new.formulas[x], x[1], x[2]) for x in near}
                if len(shape) > 1 and pattern(new.formulas[near[0]], r, k - 1) != pattern(new.formulas.get((s, r, k - 2), ""), r, k - 2):
                    continue
                own = [(q[0], q[1], q[2] + 1, q[3], q[4] + 1) for q in new.refs(near[0])[0] if q[0] == s and q[2] == q[4] == k - 1]
                mine = [new.formulas[x] for x in new.pick([(s, max(1, r - 60), k, r, k)]) if x in new.formulas]
                if mine and (all(re.search(r'"[^"]+"|RANK', f, re.I) for f in mine) or all("/" in f for f in mine)):      # 判定・順位・割合の列には、合計は要らない
                    continue
                if own and any(is_number(new.cells.get(c)) or c in new.formulas for c in new.pick_some(own, 5)):
                    out.append(([near[0]], f"足した列の {a1(here)}{label(new, here)} が空。左の {a1(near[0])} には {short(new.formulas[near[0]], 40)} がある。入れ忘れでないか"))
    return out[:4]


def is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def left_by_rows(old: Book, new: Book, ch: dict[Cell, tuple], s: str) -> list[tuple[list[Cell], str]]:
    """行ごとに違う文字の列が無い表で、並べ替えた列と、元の順のまま残った列を、行の中身の組で見分ける。"""
    out = []
    for t in lined_up(old, new, s)[3]:
        mine = [c for c in ch if c[0] == s and t[0] <= c[2] <= t[1] and c not in old.formulas and c not in new.formulas]
        cols, rows = sorted({c[2] for c in mine}), sorted({c[1] for c in mine})
        line = lambda b, r: tuple(repr(b.cells.get((s, r, k))) for k in cols)
        at = collections.defaultdict(list)
        for r in rows:
            at[line(old, r)].append(r)
        if len(rows) < 4 or collections.Counter({x: len(v) for x, v in at.items()}) != collections.Counter(line(new, r) for r in rows):      # 中身の組が同じで、順だけが違うものだけ
            continue
        moved = {r: at[x][0] for r in rows if len(at[x := line(new, r)]) == 1 and at[x][0] != r}
        if len(moved) < 4 or len(moved) * 2 < len(rows):
            continue
        stay = []
        used = lambda q: any((s, r, q) in old.cells for r in range(max(1, rows[0] - 1), rows[-1] + 1))
        lo, hi = cols[0], cols[-1]
        while lo > t[0] and used(lo - 1):
            lo -= 1
        while hi < t[1] and used(hi + 1):
            hi += 1

        def top(q: int) -> str:      # 列のいちばん上の文字（見出し）
            r = rows[0]
            while (s, r - 1, q) in old.cells:
                r -= 1
            return text_at(old, (s, r, q))
        for q in range(lo, hi + 1):      # 空の列の向こうにある設定の表などは、並べ替える相手ではない
            a = {r: old.cells.get((s, r, q)) for r in rows}
            if q in cols or any((s, r, q) in old.formulas for r in rows) or any(new.cells.get((s, r, q)) != a[r] for r in rows) or all(a[r] == a[moved[r]] for r in moved):
                continue
            got = [a[r] for r in rows]
            if not (all(map(is_number, got)) and all(y > x for x, y in zip(got, got[1:]))):      # 連番は、並べ替えても元のままでよい
                stay.append(q)
        if stay:
            out.append(([(s, min(moved), stay[0])], f"{s} の {min(moved)}〜{max(moved)} 行は並べ替わったのに、{'、'.join(get_column_letter(q) + ' 列' + (f'（{short(h, 12)}）' if (h := top(q)) else '') for q in stay[:4])}は元の順のまま。一緒に並べ替えなくてよいか"))
    return out


def left_column(old: Book, new: Book, ch: dict[Cell, tuple]) -> list[tuple[list[Cell], str]]:
    """行を並べ替えたのに、元の順のまま残った列（備考など）。"""
    out = []
    for s in sorted({c[0] for c in ch}):
        had = len(out)
        cols: dict[int, list[int]] = collections.defaultdict(list)
        for c in ch:
            if c[0] == s and c in old.cells and c in new.cells and c not in old.formulas and c not in new.formulas:
                cols[c[2]].append(c[1])
        for k in sorted(cols):
            was = {text_at(old, (s, r, k)): r for r in text_rows(old, s, k)}
            moved = {r: was[t] for r in cols[k] if (t := text_at(new, (s, r, k))) in was and was[t] != r}
            if len(moved) < 2 or set(moved) != set(moved.values()) or len(was) < len(text_rows(old, s, k)) and any(len(named_at(old, s, text_at(old, (s, r, k)))) > 1 for r in moved):
                continue
            stay, follow = [], []
            wide = next(((t[0], t[1]) for t in lined_up(old, new, s)[3][::-1] if t[0] <= k <= t[1]), (1, MAX_COL)) if s in new.sheets else (1, MAX_COL)
            blank = next((x for x in range(k + 1, wide[1] + 1) if not any((s, r, x) in old.cells for r in range(max(1, min(moved) - 3), max(moved) + 1))), wide[1])
            for q in sorted({c[2] for c in old.pick([(s, r, 1, r, blank) for r in list(moved)[:20]])} - {k}):
                a = {r: old.cells.get((s, r, q)) for r in moved}
                if any((s, r, q) in old.formulas for r in moved) or all(a[r] == a[moved[r]] for r in moved):
                    continue
                if all(new.cells.get((s, r, q)) == a[moved[r]] for r in moved):
                    follow.append(q)
                elif all(new.cells.get((s, r, q)) == a[r] for r in moved):
                    line = [a[r] for r in sorted(moved)]
                    if not (all(map(is_number, line)) and all(y > x for x, y in zip(line, line[1:]))):      # 連番は、並べ替えても元のままでよい
                        stay.append(q)
            if stay and (follow or len(moved) > 3):
                out.append(([(s, min(moved), stay[0])], f"{s} の {min(moved)}〜{max(moved)} 行は並べ替わったのに、{'、'.join(get_column_letter(q) + ' 列' + (f'（{short(h, 12)}）' if (h := head_name(old, (s, min(moved), q))) else '') for q in stay[:4])}は元の順のまま。別の行の中身になっていないか"))
            break
        if len(out) == had and s in old.sheets and s in new.sheets and len(ch) <= 50000:
            out += left_by_rows(old, new, ch, s)
    return out


def stops_short(old: Book, new: Book, ch: dict[Cell, tuple], gone: dict[Cell, Cell]) -> list[tuple[list[Cell], str]]:
    """新しく書いた式の範囲が表の途中で切れているものと、新しい計算の列が表の最後まで届いていないもの。"""
    came, out = set(gone.values()), []
    fresh = [c for c in ch if c in new.formulas and c not in came and (c not in old.formulas or set(new.refs(c)[0]) != set(old.refs(c)[0]))]
    back = renamed_sheets(old, new)
    like = {s: [back[s]] if s in back else [t for t in new.sheets if t in old.sheets and alike(new, s, t)] for s in {c[0] for c in fresh} if s not in old.sheets}
    fresh = [c for c in fresh if not any((t, *c[1:]) in old.formulas and bare(old, (t, *c[1:])) & bare(new, c) for t in like.get(c[0], []))]
    if not fresh or len(fresh) > 5000:
        return []
    starts, ends = set(), set()
    for f in new.formulas:
        for b in new.refs(f)[0]:
            if b[3] > b[1]:
                starts.add((b[0], b[1], b[2]))
                ends.add((b[0], b[3], b[2]))

    def kind(c: Cell) -> str:
        v = new.cells.get(c)
        return "" if v in (None, "") else pattern(new.formulas[c], c[1], c[2]) if c in new.formulas else "数" if countable(v) or not isinstance(v, str) else "文字"

    def looks(s: str, r: int, k: int) -> tuple:
        return tuple(kind((s, r, x)) for x in range(max(1, k - 6), k + 7))
    seen: dict[tuple, list[Cell]] = collections.defaultdict(list)
    for c in fresh:
        if re.search(r"\$\d+:\$?[A-Z]{1,3}\d", new.formulas[c]) or c in old.formulas and set(new.refs(c)[0]) >= set(old.refs(c)[0]):      # その行までの累計
            continue
        for b in new.refs(c)[0]:
            s, r1, k, r2, k2 = b
            if r2 <= r1 or r2 >= MAX_ROW or k2 - k > 30:
                continue
            beside = [x for x in ((c[0], c[1] + 1, c[2]), (c[0], c[1] - 1, c[2]), (c[0], c[1], c[2] + 1), (c[0], c[1], c[2] - 1)) if x in new.formulas]
            for x, y, edge in (((s, r2 + 1, k), (s, r2, k), starts), ((s, r1 - 1, k), (s, r1, k), ends)):
                if x[1] < 1 or x == c or any(q[1:3] == q[3:5] and inside(x, q) for q in new.refs(c)[0]) or not kind(x) or kind(x) != kind(y) or x in edge or any(inside(x, q) and q[2::2] == (k, k2) and not (q[1] <= r1 and q[3] >= r2) for g in beside for q in new.refs(g)[0]):
                    continue
                if TOTAL.search(row_name(new, x)) or kind(x) == "文字" and (edge is ends or TOTAL.search(new.cells[x]) or "数" not in looks(*x)) or edge is ends and looks(*x) != looks(*y):
                    continue
                if edge is ends and c in old.formulas and not any(inside(x, q) for q in old.refs(c)[0]):      # 前から入っていなかった所
                    continue
                if edge is ends and is_number(new.cells[x]) and new.cells[x] in range(1900, 2101):      # 年の見出し
                    continue
                seen[b, x].append(c)
                break
    for (b, x), cells in list(seen.items())[:4]:
        out.append((sorted(cells), f"新しい式 {a1(cells[0])}{label(new, cells[0])} が見ているのは {box_text(b)} までで、続きの {a1(x)}{label(new, x)} は入っていない。入れなくてよいか"))
    runs: dict[tuple, list[int]] = collections.defaultdict(list)
    for c in fresh:
        if c not in old.formulas:
            runs[c[0], c[2], pattern(new.formulas[c], c[1], c[2])].append(c[1])
    for (s, k, shape), rows in runs.items():
        if len(rows) < 2:
            continue
        miss = []
        for r, to in ((max(rows), 1), (min(rows), -1)):
            own = [b[:3] for b in new.refs((s, r, k))[0] if b[1:3] == b[3:5] and b[0] == s and b[1] == r]
            n = r + to
            if to < 0 and any(b[1:3] == b[3:5] and b[0] == s and b[1] == r - 1 and not is_number(new.cells.get((s, n - 1, b[2]))) and (s, n - 1, b[2]) not in new.formulas for b in new.refs((s, r, k))[0]):      # 前日差など。初めの行には、前の行が無い
                continue
            while own and n > 0 and (s, n, k) not in new.cells and all(kind((s, n, q[2])) == kind(q) and kind(q) for q in own) and "文字" not in {kind(q) for q in own} and not TOTAL.search(row_name(new, (s, n, k))):
                miss.append((s, n, k))
                n += to
        if miss and s not in old.sheets and any(t in old.sheets and alike(new, s, t) and (t, rows[0], k) in new.formulas and all((t, *x[1:]) not in new.cells for x in miss) for t in new.sheets):      # 写した元と同じ形
            continue
        if miss:
            out.append(([(s, max(rows), k)], f"新しい計算の列 {box_text((s, min(rows), k, max(rows), k))}{label(new, (s, max(rows), k))} が、{'、'.join(a1(x) for x in sorted(miss)[:3])}{' ほか' if len(miss) > 3 else ''} には入っていない。表の最後まで入れなくてよいか"))
    return out[:6]


def new_kinds(old: Book, new: Book, ch: dict[Cell, tuple]) -> list[tuple[list[Cell], str]]:
    """SUMIFS などで分けている列に、集計の一覧に無い種類（4月、新しい品目、書き換えた名前など）が入った。"""
    put = [c for c in ch if c in new.cells and c not in new.formulas and new.cells[c] != old.cells.get(c)]
    if not put or len(put) > 5000:
        return []

    def same(v) -> str:
        return f"{float(v):g}" if isinstance(v, (int, float)) and not isinstance(v, bool) else str(v).lower()
    asked: dict[tuple, set[str]] = collections.defaultdict(set)      # (シート, 列) → 集計が条件にしている言葉
    boxes: dict[tuple, list[Box]] = collections.defaultdict(list)
    for c, f in new.formulas.items():
        if re.search(r"(?:SUM|COUNT|AVERAGE)IFS?\(", f, re.I):
            refs = new.refs(c)[0]
            words = {same(new.cells[b[:3]]) for b in refs if b[1:3] == b[3:5] and b[:3] in new.cells and b[:3] not in new.formulas} | {same(x) for x in re.findall(r'"([^"]+)"', f)}
            for b in refs:
                if b[3] > b[1] and b[4] - b[2] < 30:
                    for k in range(b[2], b[4] + 1):
                        asked[b[0], k] |= words
                        boxes[b[0], k].append(b)
    counted = [(new.refs(c)[0], {same(x) for x in re.findall(r'"([^"]+)"', f)}) for c, f in new.formulas.items() if '"' in f]

    def is_counted(c: Cell) -> bool:
        return any(same(new.cells[c]) in words and any(inside(c, b) for b in boxes_) for boxes_, words in counted)
    hit = []
    for (s, k), words in asked.items():
        mine = [c for c in put if c[0] == s and c[2] == k and any(inside(c, b) for b in boxes[s, k])]
        if not mine or any(re.search(r"[*?<>]", w) for w in words):
            continue
        had = {same(v) for c, v in old.cells.items() if c[0] == s and c[2] == k and c not in old.formulas and any(inside(c, b) for b in boxes[s, k])}
        if had and len(had & words) * 2 >= len(had):      # 半分以上が一覧にある列だけ（数量や日付の列は数えない）
            hit += [c for c in mine if same(new.cells[c]) not in had | words and not is_counted(c)]
    return [(sorted(hit), f"集計の一覧に無い種類「{'」「'.join(dict.fromkeys(short(new.cells[c], 16) for c in sorted(hit)[:4]))}」が入った（{a1(min(hit))}）。集計から漏れるので、一覧や条件を直さなくてよいか")] if hit else []


def bare(b: Book, c: Cell) -> set[str]:
    """シート名を除いた、式の形（番地のずれで見た形と、番地そのもの）。月ごとのシートを見る式どうしを比べるため。"""
    name = r"(?:'[^']+'|[^\s'!=+*/(),&<>^-]+)!"
    return {re.sub(name, "!", pattern(b.formulas[c], c[1], c[2])), "番地 " + re.sub(name, "!", b.formulas[c])}


def grew(old: Book, new: Book, a: Cell, c: Cell, gone: dict[Cell, Cell], ch: dict[Cell, tuple]) -> bool:
    """old の a の式と new の c の式の違いが、足した行（列）の分だけ範囲が伸びたことだけか。"""
    try:
        p, q = tokens(old.formulas[a]), tokens(new.formulas[c])
    except Exception:
        return False
    if len(p) != len(q):
        return False
    dr, dc = c[1] - a[1], c[2] - a[2]
    def same_kind(x: Cell, last: Cell) -> bool:
        """x は、範囲の最後の last の続きか（数どうし、同じ形の式どうし）。下へずれた合計などは続きではない。"""
        if x not in new.cells or last not in new.cells:
            return x not in new.formulas
        if x in new.formulas or last in new.formulas:
            if x not in new.formulas or last not in new.formulas:
                return False
            return pattern(new.formulas[x], x[1], x[2]) == pattern(new.formulas[last], last[1], last[2]) or bare(new, x) & bare(new, last) and any(b[0] not in old.sheets for b in new.refs(x)[0])
        return isinstance(new.cells[x], str) == isinstance(new.cells[last], str)
    grown = set()      # 伸ばした量。INDEX と MATCH のように、そろっていないといけないものがずれていないか
    for (k1, s1, v1), (k2, s2, v2) in zip(p, q):
        if (k1, s1) != (k2, s2):
            return False
        if v1 == v2:
            continue
        x, y = parse_ref(v1, a[0]), parse_ref(v2, c[0])
        if not x or not y or x[0] != y[0]:
            return False
        if y[1:3] == y[3:5]:
            if gone.get(x[:3]) != y[:3] and y[1:3] != (x[1] + dr, x[2] + dc):
                return False
        elif y[1] <= x[1] and y[3] >= x[3] and y[2::2] == x[2::2]:
            if any(not any((y[0], r, k) in ch and (y[0], r, k) in new.cells for k in range(1, y[4] + 6)) for r in (*range(y[1], x[1]), *range(x[3] + 1, y[3] + 1))):      # 足した行ではない所（見出しや空の行）まで伸ばした
                return False
            if not all(same_kind((y[0], r, k), (y[0], x[3] if r > x[3] else x[1], k)) for r in (*range(y[1], x[1]), *range(x[3] + 1, y[3] + 1)) for k in range(y[2], min(y[4], y[2] + 60) + 1)):
                return False
            grown.add((y[0], x[1] - y[1], y[3] - x[3]))
        elif y[2] <= x[2] and y[4] >= x[4] and y[1::2] == x[1::2]:
            if any(not any((y[0], r, k) in ch and (y[0], r, k) in new.cells for r in range(1, y[3] + 6)) for k in (*range(y[2], x[2]), *range(x[4] + 1, y[4] + 1))):
                return False
            if not all(same_kind((y[0], r, k), (y[0], r, x[4] if k > x[4] else x[2])) for k in (*range(y[2], x[2]), *range(x[4] + 1, y[4] + 1)) for r in range(y[1], min(y[3], y[1] + 60) + 1)):
                return False
        elif y[1:] != (x[1] + dr, x[2] + dc, x[3] + dr, x[4] + dc):
            return False
    return len(grown) == len({g[0] for g in grown})


def routine(old: Book, new: Book, near: set[Cell], gone: dict[Cell, Cell], ch: dict[Cell, tuple]) -> bool:
    """数字が変わった理由が、行（列）を足して、同じ形の式を続け、範囲を伸ばしたことだけか。毎日の追加を、いちいち聞かないため。少しでもほかの変更が混ざれば聞く。"""
    back, steps, sheets = {d: c for c, d in gone.items()}, row_steps(old, new, ch), {c[0] for c in near}
    shapes = {(c[0], pattern(f, c[1], c[2])) for c, f in old.formulas.items() if c[0] in sheets}
    fresh = {s for s in new.sheets if s not in old.sheets}
    plain_shapes = {x for c in old.formulas for x in bare(old, c)} if fresh else set()      # 足したシートの中と、それを見る式は、シート名を除いて比べる
    for c in ch:      # 見出しや分類の文字が書き換わっていれば、足しただけではない（行ごと下へずれたものは別）
        a = old.cells.get(c)
        if c[0] in sheets and isinstance(a, str) and c not in old.formulas and a != new.cells.get(c) and c not in gone and not any(new.cells.get((c[0], c[1] + k, c[2])) == a for k in steps.get(c[0], [])):
            return False
    for c in near:
        a, b = old.cells.get(c), new.cells.get(c)
        if b is None:
            if c in gone:      # 移って空いた所
                continue
            return False
        if c in new.formulas:
            was = back.get(c, c)
            shape = pattern(new.formulas[c], c[1], c[2])
            if was in old.formulas and (pattern(old.formulas[was], was[1], was[2]) == shape or grew(old, new, was, c, gone, ch)):
                continue
            again = (c not in old.formulas or c in gone) and (c[0], shape) in shapes and filled(new, c)      # 足した行に、隣と同じ形の式を続けた。前からある式が変わったものは入れない
            if not again and c not in old.formulas or c in gone:      # 隣の、範囲を伸ばした式と同じ形
                again = again or any(x in new.formulas and pattern(new.formulas[x], x[1], x[2]) == shape and (y := back.get(x, x)) in old.formulas and grew(old, new, y, x, gone, ch)
                                     for x in ((c[0], c[1] - 1, c[2]), (c[0], c[1] + 1, c[2]), (c[0], c[1], c[2] - 1), (c[0], c[1], c[2] + 1)))
            if not again and not (fresh and (c[0] in fresh or any(b[0] in fresh for b in new.refs(c)[0])) and bare(new, c) & plain_shapes and (c not in old.formulas or c in gone)):
                return False
        elif in_column(new, c):      # 式の並ぶ列に、数を直接入れた
            return False
        elif c in back and old.cells.get(back[c]) == b:      # 中身ごとずれて来ただけ
            continue
        elif c in old.formulas and c not in gone and ((to := went_to(old, new, c)[0]) in (None, c) or to not in new.formulas) or a is not None and c not in old.formulas and isinstance(a, str) != isinstance(b, str):
            return False
    return True


def uneven(b: Book, c: Cell) -> bool:
    """SUMIFS などの、範囲の大きさがそろっていない。"""
    stack: list[list] = []      # [関数名, 範囲, 何番目の引数か]
    try:
        for kind, sub_, v in tokens(b.formulas[c]):
            if kind == "FUNC" and sub_ == "OPEN":
                stack.append([v[:-1].upper().replace("_XLFN.", ""), [], 0])
            elif kind == "SEP" and sub_ == "ARG" and stack:
                stack[-1][2] += 1
            elif kind == "FUNC" and sub_ == "CLOSE" and stack:
                name, boxes, _ = stack.pop()
                if name in ("SUMIFS", "COUNTIFS", "AVERAGEIFS", "MAXIFS", "MINIFS") and len({(x[3] - x[1], x[4] - x[2]) for x in boxes if x[1:3] != x[3:5]}) > 1:
                    return True
            elif (kind, sub_) == ("OPERAND", "RANGE") and stack and (box := parse_ref(v, c[0])):
                if stack[-1][0] == "COUNTIFS" and stack[-1][2] % 2 == 0 or stack[-1][0] != "COUNTIFS" and (stack[-1][2] == 0 or stack[-1][2] % 2):      # 条件の側は、何セルでもよい
                    stack[-1][1].append(box)
    except Exception:
        pass
    return False


def lost_under(old: Book, new: Book, gone: dict[Cell, Cell]) -> list[Cell]:
    """結合の下に隠れていて、消えた値。書き換えた値、行や列と一緒に移った値、結合を解いて見えるようになった値は入れない。"""
    if not old.under:
        return []
    back = renamed_sheets(old, new)

    def named(c: Cell) -> Cell:
        return back.get(c[0], c[0]), c[1], c[2]
    now, still = {named(c): v for c, v in new.cells.items()}, {named(c) for c in new.under}

    def shape(b: Book, c: Cell) -> tuple:
        return named(c)[0], pattern(b.formulas[c], c[1], c[2]) if c in b.formulas else repr(b.cells[c])

    def fewer(a, b) -> collections.Counter:
        return collections.Counter(shape(old, c) for c in a) - collections.Counter(shape(new, c) for c in b)
    fewer_hidden, fewer_all = fewer(old.under, new.under), fewer(old.cells, new.cells)
    doubt = [c for c in old.under if c not in gone and (shape(old, c) in fewer_hidden or shape(old, c) in fewer_all)]
    if not doubt:
        return []
    hidden = set(old.under)
    lines: dict[tuple, list[Cell]] = collections.defaultdict(list)      # 同じ行と同じ列の、見えている値
    for c in old.cells:
        if c not in hidden and c not in old.formulas:
            lines[c[0], c[1], None].append(c)
            lines[c[0], None, c[2]].append(c)
    steps = [(0, 0), *((k * s, 0) for k in range(1, 31) for s in (1, -1)), *((0, k * s) for k in range(1, 11) for s in (1, -1))]
    out = []
    for c in doubt:
        at = []      # 同じ行（列）の見えている値がそろっている所。行を足したなら、隠れた値もそこにあるはず
        for dr, dc in steps:
            line = lines.get((c[0], None, c[2]) if dc else (c[0], c[1], None), [])
            if line and all(now.get((x[0], x[1] + dr, x[2] + dc)) == old.cells[x] for x in line):
                at.append((c[0], c[1] + dr, c[2] + dc))
                if at == [c] and c in still:      # 行は元の場所のままで、今も値が隠れている
                    break
        if at:      # そこに何か入っていれば、残っているか、書き換えただけ
            bad = not all(d in now for d in at) and (shape(old, c) in fewer_all or all(now.get(d) != old.cells[c] for d in at))
        else:
            bad = shape(old, c) in fewer_hidden if c not in now else c not in still and shape(old, c) in fewer_all
        if bad:
            out.append(c)
    return out




def seen_blanks(book: Book, blanks: list[Cell]) -> tuple[list[Cell], list[Cell]]:
    """空の文字（""）が入ったセルのうち式が見ているもの（範囲ごとに1つ）と、その式。文字を飛ばす合計などは、結果が変わらないので数えない。"""
    rows: dict[tuple, list[int]] = collections.defaultdict(list)
    for s, r, c in sorted(blanks):
        rows[s, c].append(r)
    hit, users = set(), []
    for f in book.formulas if rows else ():
        if PLAIN_TOTAL.fullmatch(book.formulas[f]):
            continue
        n = len(users)
        for s, r1, c1, r2, c2 in book.refs(f)[0]:
            for col in [c1] if c1 == c2 else [k[1] for k in rows if k[0] == s and c1 <= k[1] <= c2]:
                at = rows.get((s, col), [])
                i = bisect.bisect_left(at, r1)
                if i < len(at) and at[i] <= r2:
                    hit.add((s, at[i], col))
                    users[n:] = [f]
    return sorted(hit), users


def lost_marks(old: Book, new: Book) -> list[tuple[str, list[Cell], str]]:
    """openpyxl の普通の読み書きで落ちて、式の結果が変わるもの。（何が、場所、残し方）"""
    def body(b: Book, c: Cell) -> tuple:
        return c[0], b.cells[c].rpartition("}@")[0]
    out = []
    if len(new.spills) < len(old.spills):
        a, b = ({c for c, v in x.cells.items() if isinstance(v, str) and v.startswith("{=")} - x.spills for x in (old, new))
        spill, plain_array = {body(old, c) for c in old.spills}, {body(old, c) for c in a}
        if gone := [c for c in b if body(new, c) in spill or c in old.spills and body(new, c) not in plain_array]:
            out.append(("スピルの式が、決まった範囲だけの配列の式になった", gone, KEEP_SPILL))
    if any("PHONETIC(" in f.upper() for f in new.formulas.values()):
        now = {v for v in new.cells.values() if isinstance(v, str)}
        if gone := [c for t, cells in old.ruby.items() if t in now and t not in new.ruby for c in cells]:
            out.append(("ふりがなが消えた。PHONETIC の結果が変わる", gone, KEEP))
    return out


def plain_day(v):
    """2026-12-01T00:00:00 → 2026-12-01"""
    return re.sub(r"(\d{4}-\d\d-\d\d)T00:00:00", r"\1", v) if isinstance(v, str) else v


def two(a, b) -> str:
    """前 → 後。長くて初めが同じなら、違う所の前後だけを出す。"""
    a, b = plain_day(a), plain_day(b)
    p, q = str(a), str(b)
    if min(len(p), len(q)) > 60 and p[:60] == q[:60]:
        k = next((n for n, (x, y) in enumerate(zip(p, q)) if x != y), min(len(p), len(q)))
        return f"…{short(p[max(0, k - 25):], 90)} → …{short(q[max(0, k - 25):], 90)}"
    return f"{short(a)} → {short(b)}"


def short(v, n: int = 90) -> str:
    s = "（空）" if v is None else str(v).replace("\n", "⏎")
    return s if len(s) <= n else s[:n] + "…"


def show_changes(ch: dict[Cell, tuple], limit: int, book: Book | None = None, since: str = "") -> list[str]:
    def kind(c):
        a, b = ch[c]
        fa, fb = formula_of(a), formula_of(b)
        return (pattern(fa, c[1], c[2]) if fa else a if a is None else "値",
                pattern(fb, c[1], c[2]) if fb else b if b is None else "値", bool(fa or fb) or c)
    found = [(m, f"{box_text(b)}{f'（{len(m)}セル）' if len(m) > 1 else label(book, m[0]) if book else ''}: {two(*ch[m[0]])}") for b, m in groups(ch, kind)]
    if len(found) <= limit + 2:
        return [x for _, x in found]
    lots: dict[tuple, list[tuple[Cell, str]]] = collections.defaultdict(list)      # 省くときも、どの列がどう変わったかは、必ず見せる（巻き添えで変わったセルを隠さない）
    shapes: dict[tuple, set] = collections.defaultdict(set)
    fx = lambda c: formula_of(ch[c][1]) or formula_of(ch[c][0])
    for m, _ in found:
        if fx(m[0]):
            shapes[m[0][0], m[0][2]].add(pattern(fx(m[0]), m[0][1], m[0][2]))

    def how(c: Cell) -> str:      # 式は、形の違うものを「同じ変わり方」にまとめない。1つずつ形が違う列では、見ているシートと関数で分ける
        if not fx(c):
            return way(*ch[c])
        return pattern(fx(c), c[1], c[2]) if len(shapes[c[0], c[2]]) <= 4 else re.sub(r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", "#", fx(c))
    for m, x in found:
        lots[m[0][0], m[0][2], how(m[0])].append((m[0], x))
    room = max(limit + 6, 14)
    few = set(sorted(lots, key=lambda k: len(lots[k]))[:room] if len(lots) > room else lots)      # 多すぎるときは、数の少ないものを先に残す
    n, rows = 4 if len(few) <= 3 else 3 if len(few) <= 5 else 2 if len(few) <= 8 else 1, []
    for k in (k for k in lots if k in few):
        had = lots[k]
        first = 1 if book and len(had) > n and n < 4 and text_at(book, had[0][0]) and not head_name(book, had[0][0]) else 0      # 見出しより、中身の行を見本にする
        turn = [x for x in range(first + 1, len(had)) if ch[had[x][0]][1] != ch[had[x - 1][0]][1]] if len(had) > n > 1 else []      # 値が変わる所。1行ずれて埋めたときに、違いが出る
        pick = [turn[len(turn) * x // (n - 1)] for x in range(n - 1)] if len(turn) >= n else []
        at = list(range(len(had))) if len(had) <= n else sorted({first, *pick}) if pick else sorted({first, *((1, len(had) // 2, len(had) - 1) if n == 4 else (len(had) // 2, len(had) - 1) if n == 3 else (len(had) - 1,) if n == 2 else ())})
        rows += [had[x][1] for x in at]
        if len(had) > len(at):
            rows[-1] += f"  …同じ列に、同じ変わり方がほか {len(had) - len(at)} か所" + (f"（{a1(had[-1][0])} まで）" if at[-1] < len(had) - 1 else "")
    left = sum(len(lots[k]) for k in lots.keys() - few)
    return [*rows, (f"…ほか {left} か所。" if left else "") + f"全部は diff {since}--all"]


# ---- 影響と点検 ---------------------------------------------------------------
def input_line(book: Book, item: Item) -> str:
    """式が使っている、直接入れた数の範囲。spec.md にそのまま書ける形。多すぎるか無ければ空。"""
    cells = [c for c in book.pick(item.boxes) if c not in book.formulas and isinstance(book.cells[c], (int, float)) and not isinstance(book.cells[c], bool) and c in book.used]
    got = [b for b, _ in groups(cells)]
    return "- 入力: " + "、".join(f"{q_sheet(b[0])}!{spot(b)}" for b in got) if 0 < len(got) <= 12 else ""


def text_only(p: Project, book: Book, items: list[Item], ch: dict[Cell, tuple]) -> list[Item]:
    """確かめたあとで設計書の文だけが変わり、Excel の中身は前の版のままの項目。"""
    old, n = p.base_book, next(v["n"] for v in reversed(p.state["versions"]) if v["kind"] != WIP)
    try:
        before = {i.id: i for i in parse_spec(p.stored(n, SPEC).read_text(encoding="utf-8-sig"), p.root)[1]}
    except OSError:
        return []
    names = {k for k in old.names.keys() | book.names.keys() if old.names.get(k) != book.names.get(k)}
    rules = {k for k in old.rules.keys() | book.rules.keys() if old.rules.get(k) != book.rules.get(k)}

    def same_macro(name):
        a, b = p.stored(n, name), p.root / name
        return a.exists() and b.exists() and a.read_bytes() == b.read_bytes()
    out = []
    for i in review_items(p, items, book):
        was = before.get(i.id)
        if was is None or i.bad:      # 新しい項目は、一度は見る
            continue
        boxes = i.boxes + was.boxes      # 範囲を狭めて、変わったセルを外しただけのときも気づくように
        if any(inside(c, b) for c in ch for b in boxes) or not all(map(same_macro, {*i.macros, *was.macros})):
            continue
        if any(names & o[1].keys() or rules & o[2].keys() for o in (item_owns(was, old), item_owns(i, book), item_owns(was, book))):
            continue
        out.append(i)
    return out


def review_items(p: Project, items: list[Item], book: Book) -> list[Item]:
    ok = p.state["confirmed"]
    return [i for i in items if item_print(i, book) not in [x["print"] for x in ok.get(i.id, [])]]


def impact(p: Project, book: Book, items: list[Item]) -> tuple[dict, dict, list[Item], list[Item], list[str]]:
    """(変わったセル, 影響を受ける式, 見直す項目, 結果が変わりうる項目, 変わった名前・入力規則・表・部品の数)"""
    old = p.base_book
    ch = changes(old, book)
    named = {k for k in old.names.keys() | book.names.keys() if old.names.get(k) != book.names.get(k)}
    users = {c for b in (old, book) for c, f in b.formulas.items() if named and named & b.names_used(f, c[0]).keys()}
    grown = [t for t in old.tables.keys() | book.tables.keys() if old.tables.get(t) != book.tables.get(t)]
    if grown:
        rx = re.compile(r"(?<!\w)(?:" + "|".join(map(re.escape, grown)) + r")(?!\w)", re.I)
        users |= {c for b in (old, book) for c, f in b.formulas.items() if rx.search(f) or any(rx.search(v) for v in b.names_used(f, c[0]).values())}
    if old.sheets != book.sheets:      # 並びが変わると、またぐ範囲に入るシートが変わる
        users |= {c for b in (old, book) for c, f in b.formulas.items() if ACROSS.search(f) or any(map(ACROSS.search, b.names_used(f, c[0]).values()))}
    dep = {**old.dependents(set(ch) | users), **book.dependents(set(ch) | users), **dict.fromkeys(users)}
    dep = {c: v for c, v in dep.items() if c in book.formulas and c not in ch}
    must = review_items(p, items, book)
    maybe = [i for i in items if i not in must and any(inside(c, b) for c in dep for b in i.boxes)]
    return ch, dep, must, maybe, name_changes(old, book)


def uncalculated(path: Path) -> int:
    """計算結果が入っていない式の数（openpyxl で書いた式は必ずこれ。Excel は空文字の結果に t="str" を付ける）。"""
    with zipfile.ZipFile(path) as z:
        return sum(b't="str"' not in m[1] for n in z.namelist() if re.match(r"xl/worksheets/[^/]+\.xml$", n)
                   for m in re.finditer(rb"<c ([^>]*)><f(?:[^>]*/>|[^>]*>[^<]*</f>)(?:<v ?/>|<v></v>)?</c>", z.read(n)))


def not_yet_calculated(path: Path) -> bool:
    """XlsxWriter が書いたままか。計算していない式に 0 を入れ、「開いたら全部計算し直す」の印を付ける（Excel が保存すると印も calcId も変わる）。"""
    with zipfile.ZipFile(path) as z:
        got = re.search(rb"<calcPr[^>]*>", z.read("xl/workbook.xml")) if "xl/workbook.xml" in z.namelist() else None
    return bool(got and b'calcId="124519"' in got[0] and re.search(rb'fullCalcOnLoad="(?:1|true)"', got[0]))


def find_office() -> str | None:
    usual = [Path(os.environ.get(k, "")) / "LibreOffice/program/soffice.exe" for k in ("ProgramFiles", "ProgramFiles(x86)") if os.environ.get(k)]
    usual.append(Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
    return shutil.which("soffice") or shutil.which("libreoffice") or next((str(x) for x in usual if x.exists()), None)


def load_cells(path: Path, **how):
    """グラフと画像を読まずに開く（計算だけに使う写し用）。参照の切れたグラフを LibreOffice が書き出すと、openpyxl が開けなくなるため。"""
    CELLS_ONLY.on = True
    try:
        return openpyxl.load_workbook(path, **how)
    finally:
        CELLS_ONLY.on = False


def values(path: Path, book: Book) -> tuple[dict[Cell, object] | None, str]:
    """計算結果。Excel が保存した値があればそれを、無ければ LibreOffice で計算する。どちらも無ければ None。"""
    def read(file: Path):
        wb = load_cells(file, data_only=True)
        got = {(ws.title, r, col): c.value for ws in wb.worksheets for (r, col), c in ws._cells.items() if c.value is not None}
        wb.close()
        return got
    missing = uncalculated(path)
    if not missing and not (book.formulas and not_yet_calculated(path)):
        with zipfile.ZipFile(path) as z:
            by = b"LibreOffice" in z.read("docProps/app.xml") if "docProps/app.xml" in z.namelist() else False
        return read(path), "ブックに保存されていた" + ("LibreOffice の" if by else "") + "計算結果"
    office = find_office()
    if not office:
        return None, "計算結果が無い。本人が Excel で開いて上書き保存してから、もう一度 done（check）を動かす"
    try:
        with tempfile.TemporaryDirectory() as tmp:
            source = path
            if missing < len(book.formulas):      # 入っている値を LibreOffice が信じて計算を飛ばすので、値を落とした写しを渡す
                source = Path(tmp) / path.name
                wb = load_cells(path)
                wb.save(source)
                wb.close()
            subprocess.run([office, f"-env:UserInstallation={(Path(tmp) / 'lo').as_uri()}", "--headless", "--convert-to", "xlsx",
                            "--outdir", str(Path(tmp) / "out"), str(source)], capture_output=True, timeout=OFFICE_SECONDS)
            out = Path(tmp) / "out" / (path.stem + ".xlsx")
            if uncalculated(out):
                return None, "LibreOffice が計算しなかった式がある。Excel で開いて上書き保存してから、もう一度 check する"
            return read(out), "LibreOffice の計算結果"
    except (OSError, subprocess.TimeoutExpired, zipfile.BadZipFile) as e:
        return None, (f"LibreOffice の計算が {OFFICE_SECONDS} 秒で終わらない（長く待てる環境なら、環境変数 EXCEL_HARNESS_OFFICE_SECONDS を増やす）。" if isinstance(e, subprocess.TimeoutExpired)
                      else f"LibreOffice で計算できない（{type(e).__name__}）。") + f"Excel で開いて上書き保存してから、もう一度 check する"


VOLATILE = re.compile(r"\b(?:TODAY|NOW|RAND|RANDBETWEEN|_xlfn\.RANDARRAY)\(", re.I)


def plain_result(v):
    """計算結果を、残して比べられる形にする。"""
    v = comparable(v)
    return str(v).removesuffix(" 00:00:00") if isinstance(v, datetime.datetime) else v


def result_text(v) -> str:
    if isinstance(v, (int, float)):
        return f"{v:,}" if isinstance(v, int) else f"{v:,.10g}" if abs(v) < 1e10 else f"{v:,.2f}"
    return short(v, 30) if v != "" else "（空）"


def upper_name(book: Book, c: Cell) -> str:
    """見出しが2段のときの、上の段の文字（「累計」の下の「予算」なら 累計）。"""
    rows = text_rows(book, c[0], c[2])
    k = bisect.bisect_left(rows, c[1]) - 1
    row = rows[k] if k >= 0 else 0
    line = [x for x in range(1, c[2] + 12) if text_at(book, (c[0], row - 1, x))] if row > 1 else []
    here = [x for x in line if x <= c[2]]
    return short(text_at(book, (c[0], row - 1, here[-1])), 24) if len(line) > 2 and here and c[2] - here[-1] < 6 and not text_at(book, c) else ""


def label(book: Book, c: Cell) -> str:
    """そのセルが何の数字かの手がかり（同じ行の左と、同じ列の上にある文字）。表の切れ目は越えない。"""
    if text_at(book, c) and not head_name(book, c):      # 見出しそのもの。左の見出しは、この列の名前ではない
        return ""
    found, empty = [], 0
    for k in range(c[2] - 1, max(0, c[2] - 13), -1):
        x = (c[0], c[1], k)
        empty = 0 if x in book.cells else empty if head_name(book, x) else empty + 1      # 合計の行の空きは、上に見出しがあれば同じ表
        if empty > 1:      # 空きが続いたら、別の表
            break
        if v := text_at(book, x):
            found.append(short(plain_day(v), 24))
            break
    if not found and (v := key_at(book, c)):
        found.append(plain_day(v))
    rows, r = text_rows(book, c[0], c[2]), c[1] - 1
    top = rows[k_ - 1] if (k_ := bisect.bisect_left(rows, c[1])) else 0
    while r > max(top, c[1] - 401) and ((c[0], r, c[2]) in book.cells or (c[0], r - 1, c[2]) in book.cells or r - 1 == top):
        r -= 1
    if top and r <= max(top, c[1] - 401) and (v := head_name(book, c, title=True)):
        if up := upper_name(book, c):
            found.append(up)
        found.append(short(plain_day(v), 24))
    return f"（{'・'.join(dict.fromkeys(found))}）" if found else ""


def moved_results(p: Project, book: Book, vals: dict[Cell, object]) -> dict[Cell, tuple]:
    """前の版と結果が違う式 → (前, 今)。"""
    if p.moved is not None:
        return p.moved
    old, before = p.base_book, None
    if not any(VOLATILE.search(f) for f in book.formulas.values()) and old.fingerprint() == book.fingerprint():
        p.moved = {}
        return p.moved
    before = p.before()[0]
    if before is None:
        return {}
    blind = unknown_to_office(book) | unknown_to_office(old)
    gone = moves(old, book, changes(old, book))
    back, still = {d: c for c, d in gone.items()}, 0
    moved: dict[Cell, tuple] = {}
    for c in sorted((book.formulas.keys() | old.formulas.keys()) - blind):
        a, b = before[c] if c in before else plain_result(old.cells.get(c)), plain_result(vals.get(c))
        same_number = isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= 1e-9 * max(1, abs(a), abs(b))
        if a != b and not same_number:
            if c in back and before.get(back[c]) == b or c in gone and c not in book.formulas:      # 移っただけで、結果は同じ
                still += c in back
                continue
            moved[c] = (a, b)
    p.moved, p.still = moved, still
    return moved


def result_changes(p: Project, book: Book, items: list[Item], vals: dict[Cell, object]) -> tuple[list[str], list[str]]:
    """前の合格版と比べて結果が変わった式。(画面と LOG に出す行, 全部の行)"""
    old = p.base_book
    since = "前の合格版" if any(v["kind"] == "合格" for v in p.state["versions"]) else "始めたときの状態（正しさは未確認）"
    if not any(VOLATILE.search(f) for f in book.formulas.values()) and old.fingerprint() == book.fingerprint():
        return [], []
    before, how = p.before()
    if before is None:
        return [f"結果が変わった数字: {since}と比べられない（前の版の{how}）"], []
    moved = moved_results(p, book, vals)
    still = p.still
    if not moved:
        return [f"結果が変わった数字: なし（式や値は変わったが、計算結果は{since}と同じ）" + (f"。場所が移っただけで結果は同じ式が {still} 個" if still else "")], []

    def line(c):
        return f"{a1(c)}{label(book, c)}: {result_text(moved[c][0])} → {result_text(moved[c][1])}"

    def order(c):      # ほかの式が使わない数字（最後に人が見るもの）と、数が大きく変わったものを先に
        a, b = moved[c]
        size = abs(b - a) / max(abs(a), abs(b)) if isinstance(a, (int, float)) and isinstance(b, (int, float)) else 1
        return bool(book.dependents({c})), -size, c
    rows, left = [f"結果が変わった数字 {len(moved)} 個（{since} → 今。狙いどおりかを見る）" + (f"。ほかに、場所が移っただけで結果は同じ式が {still} 個" if still else "")], set(moved)
    to = links(book, items)
    for i in sorted(items, key=lambda i: any(i.id in x for x in to.values())):      # ほかの項目が使わない項目（まとめなど、最後に見るもの）を先に
        mine = [c for c in moved if c in left and any(inside(c, b) for b in i.boxes)]
        left -= set(mine)
        if mine:
            shown = sorted(mine if len(mine) <= 300 else [c for c in mine if c in book.formulas][:300], key=order)[:5]
            rows.append(f"{i.id} {i.title} {len(mine)} 個" + ("（答えの分かっている値なし。間違っていても点検では分からない）" if not test_cells(i) else ""))
            rows += [f"　{line(c)}" for c in shown] + ([f"　…ほか {len(mine) - len(shown)} 個"] if len(mine) > len(shown) else [])
    rows += [f"どの項目にも無い {line(c)}" for c in sorted(left)[:5]]
    return rows, [line(c) for c in moved]


def unknown_to_office(book: Book) -> set[Cell]:
    """LibreOffice が知らない関数を使う式と、その結果を見ている式。"""
    rx = re.compile(r"(?<![\w.])(?:_xlfn\.)?(?:_xlws\.)?(?:" + "|".join(OFFICE_CANNOT) + r")\(", re.I)

    def uses(f):
        return any(t == "FUNC" and rx.match(v.rpartition(":")[2]) or (t, s) == ("OPERAND", "RANGE") and ACROSS.match(v) and v[0] == "'" for t, s, v in tokens(f))
    start = set()
    for c, f in book.formulas.items():
        try:
            if uses(f) or any(rx.search(v) or uses("=" + v) for v in book.names_used(f, c[0]).values()):
                start.add(c)
        except Exception:      # 読み取れない式は check が別に知らせる
            pass
    return start | set(book.dependents(start))


def as_time(text: str) -> datetime.datetime | None:
    """「2026/1/5」「2026-01-05 9:30」を日時にする。無い日付や、後ろに説明が付いたものは None。"""
    m = re.fullmatch(r"(\d{4})([/-])(\d{1,2})\2(\d{1,2})(?:[ T](\d{1,2}):(\d\d)(?::(\d\d))?)?", text)
    try:
        return datetime.datetime(*(int(x or 0) for x in m.group(1, 3, 4, 5, 6, 7))) if m else None
    except ValueError:
        return None


def as_value(text: str) -> datetime.datetime | float | None:
    """「1,200」「5%」「2026/1/5」を数か日時にする。読めなければ None。"""
    try:
        v = as_time(text) or float(text.rstrip("%").replace(",", "")) / (100 if text.endswith("%") else 1)
    except ValueError:
        return None
    return v if isinstance(v, datetime.datetime) or math.isfinite(v) else None


def comparable(v):
    """計算結果を、数・日時・文字のどれかにそろえる。空と "" は同じ。"""
    if v is None or isinstance(v, bool):
        return "" if v is None else str(v).upper()
    if isinstance(v, datetime.timedelta):
        return round(v.total_seconds() / 86400, 9)
    if isinstance(v, datetime.time):
        return round((v.hour * 3600 + v.minute * 60 + v.second) / 86400, 9)
    if isinstance(v, datetime.date):
        v = v if isinstance(v, datetime.datetime) else datetime.datetime.combine(v, datetime.time())
        return (v + datetime.timedelta(milliseconds=500)).replace(microsecond=0)      # 計算の端数で1秒ずれるのを防ぐ
    return v if isinstance(v, (int, float)) else str(v)


def run_test(text: str, vals: dict[Cell, object], book: Book) -> str | None:
    """「集計!B5 = 120 ± 0.01」。合えば None、違えば理由。読めないものを「違う」とみなすと「<>」が必ず合格になるので、読めなければ NG。"""
    if not (got := read_test(text)):
        return "書き方が違う（例: 集計!B5 = 120 ± 0.01）"
    left, sign, side, width = got
    if left[0] not in book.sheets:
        return f"シート {left[0]} が無い"
    a, right = comparable(vals.get(left[:3])), parse_ref(side, None)
    now = f"今の値は {short(a) or '（空）'}"
    unread = f"「{short(side)}」を数や日付として読めない（説明は「- 内容:」に書く。文字は \"…\" で囲む）。{now}"
    if right and right[0] in book.sheets and right[1:3] == right[3:5]:
        b = comparable(vals.get(right[:3], 0 if right[:3] not in book.cells else None))
    elif side.startswith('"'):
        b = side[1:-1]
        if not re.fullmatch(r'"[^"]*"', side):      # 閉じたあとに説明が付いている
            return unread
        if not isinstance(a, str):
            if sign == "<>" and as_value(b) is not None:
                return f"数や日付と比べるときは「\"」で囲まない。{now}"
            if sign == "=":      # 囲まれていれば、数や日付も文字として比べる
                a = str(a).removesuffix(" 00:00:00") if isinstance(a, datetime.datetime) else str(a)
    elif side in ERRORS or side.upper() in ("TRUE", "FALSE"):
        b = side.upper()
    elif isinstance(a, str) and sign == "=":
        b = side      # 文字どうしは文字のまま比べる（001 と 1 は違う）
    elif (b := as_value(side)) is None:
        return unread
    if {type(a), type(b)} <= {int, float, datetime.datetime} and isinstance(a, datetime.datetime) != isinstance(b, datetime.datetime):
        a, b = (to_excel(x) if isinstance(x, datetime.datetime) else x for x in (a, b))      # 書式だけの違いなので、日付の通し番号で比べる
    num, day = (all(isinstance(x, t) for x in (a, b)) for t in ((int, float), datetime.datetime))
    if num:
        tol = float(width) if width else 1e-9 * max(1, abs(b))
        ok = {"=": abs(a - b) <= tol, "<>": abs(a - b) > tol, "<": a < b, ">": a > b, "<=": a <= b + tol, ">=": a >= b - tol}[sign]
    elif sign in ("=", "<>") and type(a) is type(b):
        ok = (a == b) == (sign == "=")
    elif day:
        ok = {"<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[sign]
    elif sign in ("<", ">", "<=", ">="):
        return f"大小を比べられない。{now}"
    else:      # 種類が違う。空のセルは 0 とも同じとみなし、文字やエラーの値は数や日付と比べない
        ok = sign == "<>" and not isinstance(a, str)
        if sign == "<>" and a and not ok:
            return f"数や日付と比べられない。{now}"
    return None if ok else now


def macro_steps(p: Project, n: int) -> None:
    root = p.root
    macros = sorted(x.name for x in root.glob("vba_*.txt"))
    if macros:
        places = "、".join(f"{n}（{vba_text(root / n).lstrip().splitlines()[0].lstrip(chr(39) + ' ')[:40]}）" for n in macros)
        stem = f"{Path(p.state['book']).stem}_v{n}.xlsm"
        print(f"本人が Excel でする作業（マクロ）:\n  1. {p.state['book']} を開き、名前を付けて保存で「マクロ有効ブック」を選び、新しい名前（例 {stem}）にする。"
              f"前の .xlsm には上書きしない\n  2. Alt+F11 を開き、次をそれぞれの場所に貼る: {places}\n"
              f"  3. ボタンがあれば、マクロを登録し直す\n  4. 動かして {SPEC} に書いた動きになるかを見る。違ったら、その言葉のまま AI に伝える\n"
              f"  5. 前の .xlsm は、入れた値が新しいほうに入っていると確かめるまで消さない")


def cell_name(c: Cell) -> str:
    return f"{q_sheet(c[0])}!{get_column_letter(c[2])}{c[1]}"


def answer(c: Cell, v) -> str:
    """「まとめ!C9 = 120 ± 0.0001」の形。"""
    v = plain_result(v)
    if isinstance(v, float):
        width = f"{max(abs(v) * 1e-9, 1e-9):.12f}".rstrip("0").rstrip(".") if abs(v) < 1e15 else str(int(abs(v) * 1e-9))      # 3e+01 のような書き方にしない
        return f"{cell_name(c)} = {v if abs(v) >= 1e15 or 0 < abs(v) < 1e-4 else format(v, '.15g')} ± {width}"
    if isinstance(v, int) or v in ("TRUE", "FALSE"):
        return f"{cell_name(c)} = {v}"
    return f'{cell_name(c)} = "{v}"'


def set_answer(root: Path, id_: str, old: str | None, new: str) -> None:
    """spec.md の項目 id_ の「- 確認: old」を new にする。old が無ければ「- 範囲:」の下に足す。new が空なら消す。"""
    path = root / SPEC
    lines, inside_, at = path.read_text(encoding="utf-8-sig").splitlines(), False, None
    for n, x in enumerate(lines):
        if x.startswith("## "):
            inside_ = bool(re.match(rf"##\s+{re.escape(id_)}(?!\d)", x))
            at = n if inside_ else at
        elif inside_ and re.match(r"\s*[-*]\s*範囲\s*[:：]", x):
            at = n
        elif inside_ and old and (m := re.match(r"\s*[-*]\s*確認\s*[:：]\s*(.*)$", x)) and m[1].strip().strip("`") == old:
            lines[n:n + 1] = [f"- 確認: {new}"] if new else []
            break
    else:
        if new:
            lines.insert(at + 1, f"- 確認: {new}")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def fill_spec(p: Project, book: Book, removed_ok: str | None) -> None:
    """新しいシートの項目を足す。なくしてよいと言われたシートの項目は消す。"""
    path = p.root / SPEC
    text = path.read_text(encoding="utf-8-sig")
    for now, was in renamed_sheets(p.base_book, book).items():
        print(f"シート名の変更に合わせて、設計書を直した: {was} → {now}")
        lines = []
        for x in text.splitlines():
            if re.match(r"\s*[-*]\s*(?:範囲|入力|入力の候補|確認|エラー可)\s*[:：]", x):
                x = re.sub(rf"(?<![\w'])(?:{re.escape(was)}|'{re.escape(was.replace(chr(39), chr(39) * 2))}')!", lambda m: f"{q_sheet(now)}!", x)
            elif re.match(rf"##\s+R\d+\s+{re.escape(was)}\s*$", x):
                x = x.replace(was, now)
            lines.append(x)
        text = "\n".join(lines) + "\n"
    items = parse_spec(text, p.root)[1]
    if removed_ok:
        for i in items:
            if i.boxes and all(b[0] not in book.sheets for b in i.boxes):
                text = re.sub(rf"^##\s+{re.escape(i.id)}(?!\d).*?(?=^##\s|\Z)", "", text, flags=re.M | re.S)
    n = max([int(m) for m in re.findall(r"^##\s+R(\d+)", text, re.M)] or [0])
    for s in book.sheets:
        if any(c[0] == s and not any(inside(c, b) for i in items for b in i.boxes) for c in book.formulas):
            n += 1
            text = text.rstrip("\n") + f"\n\n## R{n} {s}\n- 範囲: {q_sheet(s)}!*\n- 内容: （このシートが何を計算し、誰がどう使うか）\n"
    path.write_text(text, encoding="utf-8")


TOTAL = re.compile("合計|総計|総額|総数|全体|^計$|の計$|計（|小計")


def key_numbers(book: Book, items: list[Item], vals: dict[Cell, object], limit: int = 5) -> list[Cell]:
    """本人が見れば合っているか分かりそうな数字。「合計」「全体」などの行か列にある式を先に、無ければ、ほかの式が使わない数字。"""
    to = links(book, items)
    used = {x for v in to.values() for x in v}
    order = {b[0]: (i.id in used, n) for n, i in enumerate(items) for b in reversed(i.boxes)}

    def number(c):
        v = vals.get(c)
        return c in book.formulas and isinstance(v, (int, float)) and not isinstance(v, bool) and v and c not in daily
    today = {c for c, f in book.formulas.items() if VOLATILE.search(f)}
    daily = today | set(book.dependents(today)) if today else set()      # 日付で毎日変わる数字は、覚えても役に立たない
    found = []
    for c, v in book.cells.items():
        if isinstance(v, str) and c not in book.formulas and len(v) <= 20 and TOTAL.search(v):
            row = [(c[0], c[1], k) for k in range(c[2] + 1, c[2] + 13)]      # 見出しの右
            down = [(c[0], k, c[2]) for k in range(c[1] + 1, c[1] + 401)]      # 見出しの下は、いちばん下の1つだけ
            for line, last in ((row, False), (down, True)):
                got, gap = [], 0
                for x in line:
                    gap = gap + 1 if x not in book.cells else 0
                    if gap > 1:
                        break
                    if number(x):
                        got.append(x)
                found += [(1, x) for x in got[-1:]] if last else [(0, x) for x in got]
    if any(k == 0 for k, _ in found):      # 合計の行があれば、見出しに「合計」とある列の、いちばん下の1行までは聞かない
        found = [t for t in found if t[0] == 0]
    out = [x for _, x in sorted(set(found), key=lambda t: (order.get(t[1][0], (True, 0))[0], t[0], order.get(t[1][0], (True, 0))[1], t[1]))]
    if not out:
        for i in sorted(items, key=lambda i: i.id in used):
            out += [c for c in sorted(book.pick(i.boxes)) if number(c) and c not in book.used][:limit]
            if len(out) >= limit:
                break
    return list(dict.fromkeys(out))[:limit]


def drop_code(p: Project) -> None:
    """コードを正本にするのをやめる。消すのは code で道具が作ったものだけ（中身は版の写しに残っている）。"""
    names = p.state.get("code", [])
    now = [n for n in names if (p.root / n).exists()]
    if any(digest((p.root / n).read_bytes()) not in {v["files"].get(n) for v in p.state["versions"]} for n in now):
        p.keep(now)
    for n in names:
        (p.root / n).unlink(missing_ok=True)
        (p.root / f"{n}.txt").unlink(missing_ok=True)
    p.state.update(py=None, txt={}, **dict.fromkeys(MADE))


def set_guide(p: Project) -> None:
    """AI への決まりの「直す」と「取り込み」を、いまの形（Excel かコードか）に合わせる。"""
    guide, name = p.root / p.state["guide"], p.state["book"]
    if guide.exists():
        text = guide.read_text(encoding="utf-8")
        for code, book in ((HOW_PY.format(book=name), HOW_XLSX.format(stem=MODULE)), (IN_PY.format(book=name), IN_XLSX.format(book=name))):
            text = text.replace(book, code) if p.source else text.replace(code, book)
        guide.write_text(text, encoding="utf-8")


def to_code(p: Project, end: bool, keep_book: bool = False) -> int:
    """大きく作り直すときの切り替え。始める: ブックをコードにして正本にする。終える: Excel を直接直す形に戻す。覚えた数字と履歴はそのまま。"""
    root, name = p.root, p.state["book"]
    if p.state.get("waiting") or p.version()["kind"] == WIP and p.book_path.exists() and Book(p.book_path).fingerprint() != p.base_book.fingerprint():
        raise Stop("まだ仕上げていない直しがある。本人の答えを待っているなら ok、そうでなければ done を先に動かす")
    if end:
        if not p.source:
            raise Stop("いまは Excel を直接直す形になっている")
        if keep_book:
            drop_code(p)
            p.source = None
            set_guide(p)
            p.write_state()
            print("今のブックを正本にして、Excel を直接直す形に戻した。続けて done \"本人の変更\" で残す")
            return 0
        p.build()
        if set(p.dirty()) - {SPEC}:
            raise Stop("まだ done していない直しがある。先に done する")
        drop_code(p)
        message = "Excel を直接直す形に戻した"
    else:
        if p.source:
            raise Stop("もうコードを正本にしている（終えるときは code --end）")
        if set(p.dirty()) - {SPEC}:
            raise Stop("まだ done していない変更がある。先に done する")
        tool = next((x for x in (root / "xlsx2py.py", root / "xlsx2py.py.txt", *(Path(__file__).with_name(y) for y in ("xlsx2py.py", "xlsx2py.py.txt"))) if x.exists()), None)
        if tool is None:
            raise Stop("xlsx2py.py.txt が無い。excel_harness.py.txt と同じ場所から、一緒に渡す")
        main = f"作成_{re.sub(chr(92) + 'W', '', Path(name).stem)}.py"
        before = set(root.iterdir())
        r = subprocess.run([sys.executable, str(tool), name, main], cwd=root, capture_output=True, text=True, encoding="utf-8", errors="replace")
        made = [x for x in root.iterdir() if x not in before and x.name.startswith(main[:-3])]
        if r.returncode:
            for x in made:      # いま作ったばかりのもの
                x.unlink()
            raise Stop("このブックは、コードにすると元と違ってしまう。この方法は使わず、Excel を直接直す:\n" + (r.stdout + r.stderr)[-1500:])
        print(r.stdout.strip())
        keep = json.loads(json.dumps(p.state))
        try:
            p.state["py"], p.source = main, root / main
            p.state["code"] = sorted(x.name for x in made if x.suffix == ".py")
            p.state.pop("built", None)
            p.sync_py()
            p.build()
            p.state["built_file"] = digest(p.book_path.read_bytes())      # 変換のときに、書式まで元と同じだと確かめてある
        except BaseException:
            p.state = keep
            p.write_state()
            for x in made:
                x.unlink(missing_ok=True)
            raise
        message = "コードを正本にした（大きく作り直すため）"
    p.source = None if end else p.source
    set_guide(p)
    kind, old = next(v["kind"] for v in reversed(p.state["versions"]) if v["kind"] != WIP), p.results()
    n = p.save(message, kind, [])
    if old is not None:
        p.keep_results(Book(p.book_path), old)
    print(f"{message}（版 {n}）。覚えた数字と履歴は、そのまま使える")
    if not end:
        print("直すのは 作成_….py.txt だけ。直す行は brief --code 集計!B8 か brief --code 言葉 で引く。1つ変えるごとに done。終わったら code --end")
    return 0


def base_of(p: Project, t: str) -> tuple[Cell | None, bool, str]:
    """覚えた数字の、前の版での場所・そこから今の場所をたどれるか・もとの文。

    設計書の番地は、前の版での番地。直している途中に書き直したものだけ、state の placed に前の版での番地を控える。
    """
    at, follow, first = p.state.get("placed", {}).get(t) or (None, True, t)
    return (parse_ref(at, None)[:3] if at else read_test(t)[0][:3] if read_test(t) else None), follow, first


def place(p: Project, new: str, cell: Cell, follow: bool, first: str) -> None:
    p.state.setdefault("placed", {})[new] = [cell_name(cell), follow, first]


def now_at(old: Book, new: Book, gone: dict[Cell, Cell], at: Cell) -> Cell:
    return went_to(old, new, at)[0] or gone.get(at) or at


def where_now(p: Project, book: Book, gone: dict[Cell, Cell], t: str) -> Cell | None:
    """覚えた数字の、今の場所。"""
    at, follow, _ = base_of(p, t)
    if not follow or at is None:
        return read_test(t)[0][:3] if read_test(t) else None
    return now_at(p.base_book, book, gone, at)


def ok(p: Project, book: Book, refs: list[str], was: str | None = None) -> int:
    """本人が合っていると言った数字を覚える。"""
    if any(parse_ref(r, None) and not any(inside(parse_ref(r, None)[:3], b) for i in read_spec(p.root)[1] for b in i.boxes) for r in refs):
        fill_spec(p, book, None)      # 足したばかりのシートや、名前を変えたシート
    _, items = read_spec(p.root)
    known, when = p.last_results()
    if when != "今の計算結果" and p.book_path.read_bytes() != p.base().read_bytes():
        known = None
    if not known:
        got, how = p.values(book)
        if got is None:
            raise Stop(how)
        known = {c: plain_result(got.get(c)) for c in book.formulas}
    if (w := p.state.get("waiting")) and w.get("print") not in (None, book.fingerprint()):
        raise Stop(f"本人に見せたときのブックと、中身が違うので、まだ覚えない。前のブックを渡し直して戻ってしまったのなら restore {w.get('n')} で、見せたときのブックに戻してから ok。"
                   "見せたあとで直したのなら、先に done を動かして、新しい数字を見せる")
    if w:
        named = {r: cell_name(b[:3]) for r in refs if (b := parse_ref(r, None))}
        about = [x for x in w["asked"] if x["about"] and x["cell"] in named.values()]
        for x in about:
            p.state.setdefault("fine", []).append([x["cell"], x["about"]])
            print(f"このままでよいと記録した: {x['cell']}")
        p.write_state()
        numbers = {x["cell"] for x in w["asked"] if not x["about"]}
        refs = [r for r in refs if named.get(r) in numbers or named.get(r) not in {x["cell"] for x in about}]
        if not refs:
            return 0
    gone = moves(p.base_book, book, changes(p.base_book, book))
    if was:
        b = parse_ref(was, None)
        tests_ = [(i, t) for i in items for t in i.tests if b and read_test(t)]
        hits = [(i, t) for i, t in tests_ if base_of(p, t)[0] == b[:3]] or [(i, t) for i, t in tests_ if read_test(t)[0][:3] == b[:3]]
        to = parse_ref(refs[0], None)
        if len(refs) == 1 and to and any(where_now(p, book, gone, t) == to[:3] and read_test(t)[0][:3] == to[:3] and (i, t) not in hits and not (base_of(p, t)[1] and went_to(p.base_book, book, base_of(p, t)[0])[1])
                                         for i, t in tests_):
            print(f"{refs[0]} は、もう覚えている（場所が移ったのに合わせて、覚え直してある）")
            return 0
        if len(refs) != 1 or not hits:
            raise Stop(f"「{was}」は覚えていない。ok 新しい場所 --from 元の場所 の形で、1つずつ書く")
    learned, bad = False, []      # 1つ覚えられなくても、ほかは覚える
    for r in refs:
        b = parse_ref(r, None)
        c = b[:3] if b else None
        items = read_spec(p.root)[1]      # 1つ書くたびに読み直す
        mine = [(i, t) for i in items for t in i.tests if read_test(t)]
        asked = next((parse_ref(x["was"], None)[:3] for x in (w or {}).get("asked", []) if x.get("was") and x["cell"] == cell_name(c)), None) if c else None
        olds = hits if was else [(i, t) for i, t in mine if asked and base_of(p, t)[0] == asked] or [(i, t) for i, t in mine if where_now(p, book, gone, t) == c]
        moving = [x for x in [c, *book.upstream([c])] if x in book.formulas and VOLATILE.search(book.formulas[x])] if c in book.formulas else []
        if asked and olds and (moving or c not in book.formulas):      # 聞いた数字が、覚えておけないものに変わっていた
            set_answer(p.root, olds[0][0].id, olds[0][1], "")
            p.state.setdefault("moved_tests", []).append(base_of(p, olds[0][1])[2])
            p.write_state()
            print(f"このままでよいと記録した: {cell_name(c)}。{'今日の日付か乱数で毎回変わる' if moving else '式でなくなった'}ので、覚えている数字からは外した")
            continue
        if not b or c not in book.formulas or b[1:3] != b[3:5]:
            bad.append(f"「{r}」は、計算式の入ったセルではない（例: ok 集計!B8 まとめ!C9）")
            continue
        if known.get(c) in ERRORS or known.get(c) in (None, ""):
            bad.append(f"{r} は、いまエラーか空なので覚えられない")
            continue
        item = next((i for i in items if any(inside(c, x) for x in i.boxes)), None)
        if item is None:
            bad.append(f"{r} を受け持つ項目が {SPEC} に無い")
            continue
        if moving:
            bad.append(f"{r} は、今日の日付か乱数で毎回変わる（{a1(moving[0])}）ので覚えられない。別の数字を選ぶ")
            continue
        new = answer(c, known[c])
        old = olds[0][1] if olds else None
        if old:
            at, _, first = base_of(p, old)
        else:
            at, first = next((x for x in [c, *(x for x, y in gone.items() if y == c)] if x in p.base_book.formulas and now_at(p.base_book, book, gone, x) == c), None), new
        follow = at is not None and at in p.base_book.formulas and now_at(p.base_book, book, gone, at) == c and not went_to(p.base_book, book, at)[1]
        for i, t in olds[1:] if was or asked else [x for x in olds[1:] if read_test(x[1])[0][:3] == c]:      # 同じ数字を二重に残さない
            set_answer(p.root, i.id, t, "")
            p.state.setdefault("moved_tests", []).append(base_of(p, t)[2])
        if old and olds[0][0].id != item.id:      # 別の項目へ移った
            set_answer(p.root, olds[0][0].id, old, "")
            p.state.setdefault("moved_tests", []).append(first)
            old = None
        set_answer(p.root, item.id, old, new)
        place(p, new, at or c, follow, first)
        p.write_state()
        learned = True
        p.learned = [*getattr(p, "learned", []), r]
        print(f"覚えた: {cell_name(c)}{label(book, c)} = {result_text(known[c])}")
        if old and was and at:
            print(f"  前は {a1(at)}{label(p.base_book, at)} の {read_test(old)[2]} を覚えていた。別の数字を指していれば、ok 正しい場所 --from {cell_name(c)} で直す")
        if old and not was and at and renamed(p.base_book, book, at, c):
            print(f"  前に覚えていた{label(p.base_book, at)}は、これからは見張らない。続けて見張るなら ok 今の場所 で覚える")
    if bad and not learned:
        raise Stop("\n  ".join(bad))
    if bad:
        print("■ 覚えられなかったもの（ほかは覚えた）:\n  " + "\n  ".join(bad))
    if not learned:
        return 0
    print("次からは、式を変えてこの数字が動いたら done が止める")
    return 0


RULES = re.compile(r"^##\s+決まり.*?(?=^##\s|\Z)", re.M | re.S)


def known_rows(p: Project, book: Book, tests: list[str]) -> list[str]:
    before, gone = p.before()[0] or {}, {d: c for c, d in moves(p.base_book, book, changes(p.base_book, book)).items()}
    auto = {new.split(" = ")[0]: old for _, old, new in p.rewrite if new}
    out = []
    for t in tests:
        c = read_test(t)[0][:3] if read_test(t) else None
        if c in book.formulas:
            t_ = auto.get(cell_name(c)) or t
            was = base_of(p, t_)[0] if read_test(t_) else gone.get(c, c)
            if was and was not in before:      # シートの名前を変えたとき
                was = (renamed_sheets(p.base_book, book).get(was[0], was[0]), *was[1:])
            a, b = before.get(was), plain_result(p.vals.get(c))
            same = a == b or isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= 1e-9 * max(1, abs(a), abs(b))
            out.append((same, f"  {a1(c)}{label(book, c)}: " + (f"{result_text(b)}（変わらない）" if same else f"{result_text(a) if a is not None else '（空）'} → {result_text(b)}"
                       + ("（入力の値か、行を足した分だけなので、聞かずに覚え直した）" if cell_name(c) in auto else ""))))
    out = [x for _, x in sorted(out, key=lambda x: x[0])] if len(out) > 12 else [x for _, x in out]      # 多いときは、動いた数字を先に
    return out[:12] + ([f"  ほか {len(out) - 12} 個"] if len(out) > 12 else [])


def finish_restored(p: Project, book: Book, back: dict, message: str) -> int:
    """前の版に戻したものを、そのまま新しい版にする（その版のときに点検を通っているので、点検はくり返さない）。"""
    _, items = read_spec(p.root)
    p.vals = p.values(book)[0] if book.formulas else None
    if p.vals is not None and (kept := p.results()):      # ここでは計算できない式は、戻しても変わらない所なら、残してある結果のまま
        cannot = unknown_to_office(book) | {c for c in book.formulas if isinstance(p.vals.get(c), str) and p.vals[c] in ERRORS}
        if cannot:
            ch_ = set(changes(p.base_book, book))
            p.vals.update({c: kept[c] for c in cannot - ch_ - set(book.dependents(ch_)) if c in kept})
    last = next(v["n"] for v in reversed(p.state["versions"]) if v["kind"] != WIP)
    have = {read_test(t)[0][:3] for i in items for t in i.tests if read_test(t)}
    lost = []      # 戻す前に覚えていた数字は、戻した中身でも合っていれば引き継ぐ
    then = Book(p.book_at(last))
    for t in (t for i in parse_spec(p.stored(last, SPEC).read_text(encoding="utf-8-sig"), p.root)[1] for t in i.tests):
        if not (got := read_test(t)):
            continue
        at = got[0][:3]
        to = went_to(then, book, at)[0]
        if to in have:
            continue
        item = next((i for i in items if to and any(inside(to, b) for b in i.boxes)), None)
        value = plain_result(p.vals.get(to)) if to and p.vals is not None else None
        if item and to in book.formulas and value not in (None, "") and value not in ERRORS:
            set_answer(p.root, item.id, None, answer(to, value) if got[1] == "=" and to != at or run_test(t, p.vals, book) else t)
            have.add(to)
            print(f"覚えている数字 {a1(to)}{label(book, to)} は、戻した中身の値 {result_text(value)} で覚えた")
        else:
            lost.append(f"{a1(at)}{label(then, at)}")
    _, items = read_spec(p.root)
    if lost:
        print(f"戻した中身には無いので、覚えていた数字を忘れた: {'、'.join(lost[:12])}{f' ほか {len(lost) - 12} 個' if len(lost) > 12 else ''}")
    rows = result_changes(p, book, items, p.vals)[0] if p.vals is not None else []
    for i in review_items(p, items, book):
        p.state["confirmed"].setdefault(i.id, []).append(confirmation(i, items, book, message, datetime.datetime.now().strftime("%Y-%m-%d %H:%M")))
    if not p.dirty():
        print(f"もう最新の版と同じ（版 {p.version()['n']}）")
        return 0
    for k in ("waiting", "moved_tests", "fine", "old_book", "placed"):
        p.state.pop(k, None)
    n = p.save(message, back["kind"], [f"版 {back['n']} に戻した", *rows])
    if p.vals is not None:
        p.keep_results(book, p.vals)
    print(f"できた（版 {n}）: {message}（中身は版 {back['n']} と同じ）\n")
    print("\n".join(rows))
    return 0


def finish(p: Project, message: str, removed_ok: str | None) -> int:
    """直したあとの仕上げを1回で済ませる: グラフの修復・点検・記録・保存・報告。"""
    if p.book_path.exists():
        by_openpyxl(p.book_path)      # 壊れたファイルなら、ここで止まる
    if removed_ok and p.source is None and (n_ := drop_named(p.book_path, removed_ok)):
        print(f"了承された図形やスパークラインを消した（{n_} 個）")
    kept_ = {v["files"].get(p.state["book"]) for v in p.state["versions"]}
    touched = p.source is None and p.book_path.exists() and digest(p.book_path.read_bytes()) not in kept_      # 版の中身そのまま（戻したものなど）なら、落ちた部品は無いので触らない
    if touched and none_added(p.look_base(), p.book_path) and not chart_texts(p.look_base())["None"]:
        fix_none(p.book_path)
    if touched:
        put_back_charts(p.look_base(), p.book_path)
    if touched and (back_ := put_back_shapes(p.look_base(), p.book_path, removed_ok or "")):
        print(f"保存で落ちた図形 {len(back_)} 個を、前のブックから戻した（{'、'.join(f'「{x}」' for x in back_[:5])}。位置は前のまま。行や列を足したなら、本人が Excel で見て動かす）。"
              f"消すよう頼まれたものなら done に --removed-ok \"図形「{back_[0]}」は要らない\"（全部なら \"図形は全部要らない\"）を付ける")
    if touched and "スパークライン" not in (removed_ok or "") and put_back_extras(p.look_base(), p.book_path):
        print("保存で落ちたスパークラインを、前のブックから戻した（場所は前のまま。行や列を動かしたなら、本人が Excel で見る。消すよう頼まれたものなら done に --removed-ok \"スパークラインは要らない\" を付ける）")
    if touched:
        put_back_details(p.look_base(), p.book_path)
        even_columns(p.book_path)
    book = p.build()
    back = next((v for v in p.state["versions"] if v["n"] == p.state.get("restored") and v["kind"] != WIP), None)
    if back and all((p.root / n).exists() and digest((p.root / n).read_bytes()) == x for n, x in back["files"].items() if n != SPEC):
        return finish_restored(p, book, back, message)
    spec, w = p.root / SPEC, p.state.get("waiting") or {}
    if w.get("spec") and digest(spec.read_bytes()) == p.version()["files"].get(SPEC):      # 答えを待つために書き換えた設計書は、元に戻してから見直す
        spec.write_text(w["spec"], encoding="utf-8")
        p.state["placed"] = w.get("placed", {})
    before_spec, before_placed = spec.read_text(encoding="utf-8-sig"), dict(p.state.get("placed", {}))
    p.newborn = p.source is None and (bool(p.state.get("newborn")) or message.strip().startswith("新しく作った") and by_openpyxl(p.book_path) and by_openpyxl(p.book_at(p.state["versions"][0]["n"]))
                                      and len({v["files"].get(p.state["book"]) for v in p.state["versions"]}) == 1 and not any("新しく作った" in v["message"] for v in p.state["versions"]))
    if p.newborn:      # 最初に合格するまで、AI が作ったばかりのブックとして見る
        p.state["newborn"] = True
        p.write_state()
    fill_spec(p, book, removed_ok or ("作り直した" if p.newborn else None))
    rules, items = read_spec(p.root)
    if not p.newborn and not p.dirty() and p.version()["kind"] != WIP:
        if p.version()["message"] == message:
            print(f"もう保存してある（版 {p.version()['n']}）")
            return 0
        if re.fullmatch(r"版 \d+ に戻した", p.version()["message"]):
            print(f"戻したあとの中身は、もう残してある（版 {p.version()['n']}）")
            return 0
        print("前の版から変わっていない。直したはずなら、直したあとで前のブックをもう一度渡して、上書きした可能性がある。直す・done・残すファイルの保存を、1回の実行で続けてやり直す")
        return 1
    ch, _, _, _, named = impact(p, book, items)
    gone = moves(p.base_book, book, ch)
    ng, un, warn = check(p, book, items, removed_ok, easy=True)
    if p.vals is not None:
        p.keep_latest(book, p.vals)
    was = {float(v) for a, b in ch.values() for v in (a,) if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool)} if len(ch) <= 200 else set()
    if len(ch) <= 5000:
        lit = [collections.Counter(), collections.Counter()]
        for k, b in enumerate((old_book := p.base_book, book)):
            for n, cs in written_numbers(b).items():
                lit[k][n] = sum(c in ch for c in cs)
        was |= {n for n in lit[0] if lit[0][n] > lit[1][n] and not lit[1][n]}
    was |= {round(k, 12) for x in was if 0 < x < 1 for k in (1 - x, 1 + x)}
    left_in = [f"{n:g}（{'、'.join(f'{box_text(b)}' for b, _ in groups(cs)[:4])}）" for n, cs in sorted(written_numbers(book).items()) if n in was]
    if left_in:
        warn.insert(0, f"変える前の数が、式の中に直接残っている: {'、'.join(left_in[:4])}。ここは変わっていない。直し忘れでないかを本人に聞く")
    if ng or un:
        if p.asked and len(p.asked) == len(ng) and not un:      # 壊れた所は無く、本人に数字を聞くだけ
            for id_, a, b in p.rewrite:
                set_answer(p.root, id_, a, b)
                if b:
                    place(p, b, *base_of(p, a))
            cells = " ".join(dict.fromkeys(x["cell"] for x in p.asked))
            p.state["waiting"] = {"message": message, "cells": cells, "asked": p.asked, "removed_ok": removed_ok, "print": book.fingerprint(), "spec": before_spec, "placed": before_placed}
            if p.dirty():
                p.save(message + "（本人の答えを待っている）", WIP, [])
            p.write_state()
            p.state["waiting"]["n"] = p.version()["n"]
            p.write_state()
            print("間違いとは決められないことがある。直し忘れなら直して、もう一度 done。そうでなければ本人に聞く（直した内容は、途中の控えとして残した）:")
            print("\n".join(f"  ？ {x}" for x in ng))
            print(f"本人がよいと言ったら ok {cells}。それだけで仕上げまで終わる（会話が変わってからでもよい）。本人に聞かずに ok しない")
            if (rows := known_rows(p, book, [t for i in read_spec(p.root)[1] for t in i.tests if read_test(t) and cell_name(base_of(p, t)[0]) not in {x.get("was") for x in p.asked}])):
                print("ほかの覚えている数字:\n" + "\n".join(rows))
            print("答えを待つ間に消えないように、下の「残すファイル」を今すぐ保存する")
            return 1
        spec.write_text(before_spec, encoding="utf-8")
        if len(p.asked) == len(ng):      # 壊れてはいない。本人の Excel で計算し直してもらうだけ
            p.state.pop("waiting", None)
            if p.dirty():
                p.save(message + "（本人が Excel で計算し直すのを待っている）", WIP, [])
            p.write_state()
            print("ここでは計算できない式があるので、まだ仕上がっていない（直した内容は、途中の控えとして残した）:")
            print("\n".join(f"  ・ {x}" for x in un))
            if ng:
                print("ほかに、本人に聞くことがある（計算し直したあとの done で、もう一度出る）:\n" + "\n".join(f"  ？ {x}" for x in ng))
            print("すること: ①下の「残すファイル」を今すぐ保存する ②本人に、残る場所のブックを Excel で開いて、そのまま上書き保存してもらう ③そのブックと history_pack.txt を渡し直して、もう一度 done。"
                  "その式を、ここで計算できる式に書き換えてもよい")
            return 2
        p.state.pop("waiting", None)      # 前に聞いたことは、もう今のブックの話ではない
        p.write_state()
        print(f"まだ保存していない。直す所が {len(ng) + len(un)} 件ある:")
        print("\n".join(f"  {'？' if any(x == q['text'] for q in p.asked) else '✕'} {x}" for x in ng + un))
        print("✕ を直したら、もう一度 done を動かす（？ は、そのとき残っていれば本人に聞く）。直し方が分からなければ、この文をそのまま本人に見せる")
        return 1 if ng else 2
    for id_, a, b in p.rewrite:
        set_answer(p.root, id_, a, b)
    rules, items = read_spec(p.root)
    when = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    for i in review_items(p, items, book) + [i for i in items if (x := p.state["confirmed"].get(i.id)) and x[-1].get("source") != source_print(i, items, book)]:
        p.state["confirmed"].setdefault(i.id, []).append(confirmation(i, items, book, message, when))
    came = set(gone.values())
    left = {c: v for c, v in ch.items() if not (c in gone and (c not in book.cells or c in came) or c in came and c not in p.base_book.cells)}
    rows, every = result_changes(p, book, items, p.vals) if p.vals is not None else ([], [])
    said = [f"作ったブック: シート {len(book.sheets)} 枚、式 {len(book.formulas)} 個"] if p.newborn else [f"変えた所 {len(left)} セル", *named[:5], *show_changes(left, 6, book, f"{next(v['n'] for v in reversed(p.state['versions']) if v['kind'] != WIP)} ")]
    if gone:
        said.append(f"行や列がずれて場所が移っただけのセル {len(gone)} 個")
    shown = known_rows(p, book, [t for i in items for t in i.tests if not t.startswith("なし")]) if p.vals is not None else []
    try:
        last_spec = p.stored(next(v["n"] for v in reversed(p.state["versions"]) if v["kind"] != WIP), SPEC).read_text(encoding="utf-8-sig")
        less = len({t for i in parse_spec(last_spec, p.root)[1] for t in i.tests if read_test(t)}) - len({t for i in items for t in i.tests if read_test(t)})
    except OSError:
        less = 0
    if less > 0:
        warn.insert(0, f"覚えている数字が {less} 個減った。わざとでなければ、下の「覚えている数字」に無いものを ok で覚え直す")
    for k in ("waiting", "moved_tests", "fine", "old_book", "placed", "newborn"):
        p.state.pop(k, None)
    n = p.save(message, "合格", said + rows + [f"注意: {w}" for w in warn])
    if p.vals is not None:
        p.keep_results(book, p.vals)
    if len(warn) > 12 or any(len(w) > 220 for w in warn):
        every += ["", "気をつけること", *warn]
    if every:
        p.at(f"{n:04d}_results.txt").write_text("\n".join(every) + "\n", encoding="utf-8")
    moved = p.moved or {}
    print(f"できた（版 {n}）: {message}\n")
    print("■ " + "\n  ".join(said))
    if moved:
        to = links(book, items)
        used = {x for v in to.values() for x in v}
        mine = {i.id: [c for c in moved if any(inside(c, b) for b in i.boxes)] for i in items}
        last = [i for i in items if mine[i.id] and i.id not in used] or [i for i in items if mine[i.id]]      # 本人が最後に見る表
        top = sorted((c for i in last for c in mine[i.id]), key=lambda c: (c in book.used, c))[:8]
        print(f"\n■ 変わった数字 {len(moved)} 個（本人に見せる。前 → 今）")
        print("\n".join(f"  {a1(c)}{label(book, c)}: {result_text(moved[c][0])} → {result_text(moved[c][1])}" for c in top))
        rest = {i.title: k_ for i in items if (k_ := len(set(mine[i.id]) - set(top)))}
        if rest:
            print(f"  ほか {'、'.join(f'{k} {m} 個' for k, m in list(rest.items())[:8])}{' など' if len(rest) > 8 else ''}（全部は {p.shown}{n:04d}_results.txt）")
    elif p.vals is not None:
        print("\n■ 変わった数字: なし（計算結果は前と同じ）")
    tests = [t for i in items for t in i.tests if not t.startswith("なし")]
    if tests and p.vals is not None:
        print("\n■ 覚えている数字（前 → 今。本人に必ず見せる。変わるはずなのに同じなら、範囲や集計への入れ忘れ）")
        print("\n".join(shown))
    known = {c for i in items for c in test_cells(i)}
    keys = [c for c in key_numbers(book, items, p.vals, 40) if c not in known and (not tests or c in moved and formula_of(ch.get(c, (None, None))[1]))][:3] if p.vals is not None else []
    if keys:      # まだ何も覚えていないか、新しく作った・式を変えた合計
        print("\n■ 本人に聞く: 次の数字は合っていますか（合っていると言われたら ok " + " ".join(map(cell_name, keys)) + "）")
        print("\n".join(f"  {a1(c)}{label(book, c)} = {result_text(plain_result(p.vals[c]))}" for c in keys))
    if warn:
        print("\n■ 気をつけること\n" + "\n".join(f"  {short(w, 220)}" for w in warn[:12]) + (f"\n  {f'ほか {len(warn) - 12} 件。' if len(warn) > 12 else ''}全文は {p.shown}{n:04d}_results.txt" if len(warn) > 12 or any(len(w) > 220 for w in warn) else ""))
    macro_steps(p, n)
    return 0


def Book_cells(p: Project, n: int) -> dict[Cell, object]:
    try:
        return Book(p.book_at(n)).cells
    except (OSError, Stop):
        return {}


def longer(a: str | None, b: str | None, ch: dict[Cell, tuple]) -> bool:
    """定義名の範囲が、足した行の分だけ下へ伸びたか。"""
    x, y = parse_ref((a or "").lstrip("="), None), parse_ref((b or "").lstrip("="), None)
    return bool(x and y and x[:3] == y[:3] and x[4] == y[4] and y[3] > x[3] and all(any((y[0], r, k) in ch for k in range(y[2], y[4] + 1)) for r in range(x[3] + 1, y[3] + 1)))


def named_at(b: Book, sheet: str, word: str) -> list[Cell]:
    """その文字が入ったセル。"""
    if not hasattr(b, "words"):
        b.words = collections.defaultdict(list)
        for c in b.cells:
            if v := text_at(b, c):
                b.words[c[0], v].append(c)
        for c, v in row_keys(b).items():
            b.words[c[0], v].append(c)
    return b.words.get((sheet, word), [])


def line_words(b: Book, sheet: str, side: int, first: int = 1, last: int = MAX_COL) -> list[collections.Counter]:
    """各行（side=1）・各列（side=2）に入っている文字・数・式の形。見るのは first〜last 列。0番は使わない。"""
    out: list[collections.Counter] = []
    for c in b.pick([(sheet, 1, 1, MAX_ROW, MAX_COL)]):
        if not first <= c[2] <= last:
            continue
        v = text_at(b, c) or b.cells[c]
        if side == 1 and (key := row_keys(b).get(c)):
            v = f"行 {key}"
        if side == 2 and c[1] > 400:      # 列は、初めの400行で見分ける
            v = "…"
        while len(out) <= c[side]:
            out.append(collections.Counter())
        if v == "…":
            out[c[side]]["…"] = 1
        elif c in b.formulas and not text_at(b, c):
            out[c[side]]["=" + re.sub(r"\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", "#", b.formulas[c])] += 1
        elif isinstance(v, str) and not countable(v):
            out[c[side]]["文" + v] += 1
        else:
            out[c[side]][f"数{v}"] += 1
    return out


def line_up(a: list[collections.Counter], b: list[collections.Counter]) -> tuple[dict[int, int], set[int]]:
    """前と今の行どうし（列どうし）を、中身の似かたと並び順で組にする。戻り値は 前 → 今 と、場所の前後だけで組にしたもの。"""
    keys = [[frozenset(x.items()) for x in k] for k in (a, b)]
    out, weak = {}, set()
    lo, ea, eb = 1, len(a), len(b)
    while lo < min(ea, eb) and keys[0][lo] == keys[1][lo]:
        out[lo] = lo
        lo += 1
    while ea > lo and eb > lo and keys[0][ea - 1] == keys[1][eb - 1]:
        ea, eb = ea - 1, eb - 1
        out[ea] = eb
    seen = collections.Counter(w for x in (*a[lo:ea], *b[lo:eb]) for w in x)
    has = [{w for x in k for w in x if w[0] == "文"} for k in (a, b)]

    def alike_(x: collections.Counter, y: collections.Counter) -> float:
        got = []
        if not x.keys() & y.keys():
            return 0.3 if not x and not y else 0.0
        t, u = ({w for w in k if w[0] == "文"} for k in (x, y))
        if t and u and not t & u and (t & has[1] or u & has[0]):      # 名前が違い、その名前がほかの行（列）にある
            return 0.0
        for text, part in ((True, 0.6), (False, 0.4)):      # 文字は、ほかの行に無いものほど重く見る
            p, q = ({w: n * (seen[w] ** -0.5 if text else 1) for w, n in k.items() if (w[0] == "文") == text} for k in (x, y))
            if p or q:
                got.append((part, 2 * sum(min(p[w], q[w]) for w in p.keys() & q.keys()) / (sum(p.values()) + sum(q.values()))))
        return sum(k * v for k, v in got) / sum(k for k, _ in got) if got else 0.3

    def pair(a0: int, a1_: int, b0: int, b1_: int) -> None:
        n, m = a1_ - a0, b1_ - b0
        if not n or not m:
            return
        if n * m > 160000:      # 大きいときは、文字が同じ行を前と後ろから、次に、まったく同じ行を組にする
            text = lambda k: {w for w in k if w[0] == "文"}
            x = y = 0
            while x < min(n, m) and (t := text(a[a0 + x])) and t == text(b[b0 + x]):
                out[a0 + x] = b0 + x
                x += 1
            while y < min(n, m) - x and (t := text(a[a1_ - 1 - y])) and t == text(b[b1_ - 1 - y]):
                y += 1
                out[a1_ - y] = b1_ - y
            if x or y:
                return pair(a0 + x, a1_ - y, b0 + x, b1_ - y)
            same = [x for x in difflib.SequenceMatcher(None, keys[0][a0:a1_], keys[1][b0:b1_], autojunk=False).get_matching_blocks() if x.size]
            if same:
                pa, pb = a0, b0
                for x in same:
                    pair(pa, a0 + x.a, pb, b0 + x.b)
                    out.update({a0 + x.a + k: b0 + x.b + k for k in range(x.size)})
                    pa, pb = a0 + x.a + x.size, b0 + x.b + x.size
                pair(pa, a1_, pb, b1_)
            elif n == m:
                out.update(zip(range(a0, a1_), range(b0, b1_)))
                weak.update(range(a0, a1_))
            return
        like = [[alike_(a[a0 + r], b[b0 + c]) for c in range(m)] for r in range(n)]
        best = [[0.0] * (m + 1) for _ in range(n + 1)]
        for r in range(n - 1, -1, -1):
            for c in range(m - 1, -1, -1):
                best[r][c] = max(best[r + 1][c], best[r][c + 1], best[r + 1][c + 1] + like[r][c] if like[r][c] >= 0.25 else 0)
        r = c = gr = gc = 0
        while r < n and c < m:
            if like[r][c] >= 0.25 and best[r][c] == best[r + 1][c + 1] + like[r][c]:
                if r - gr == c - gc:      # 間に同じ数だけ残ったものは、場所の順に組にする
                    out.update({a0 + gr + k: b0 + gc + k for k in range(r - gr)})
                    weak.update(range(a0 + gr, a0 + r))
                out[a0 + r] = b0 + c
                r, c = r + 1, c + 1
                gr, gc = r, c
            elif best[r][c] == best[r + 1][c]:
                r += 1
            else:
                c += 1
        if n - gr == m - gc:
            out.update({a0 + gr + k: b0 + gc + k for k in range(n - gr)})
            weak.update(range(a0 + gr, a1_))
    pair(lo, ea, lo, eb)
    count = [collections.Counter(k[1:]) for k in keys]
    weak |= {x for x in out if keys[0][x] and count[0][keys[0][x]] != count[1][keys[0][x]] and max(count[0][keys[0][x]], count[1][keys[0][x]]) > 1}
    return out, weak


def lined_up(old: Book, new: Book, sheet: str) -> tuple:
    """今のシート名 → (前のシート名, 列の組, 場所だけで組にした列, 表ごとの [前の初めの列, 前の終わりの列, 行の組, 場所だけで組にした行, 今の初めの列, 今の終わりの列])。

    横に並んだ表は、片方だけ行が動くことがあるので、空の列で区切って、表ごとに行を組にする。
    """
    memo = new.__dict__.setdefault("lined", {})
    if (id(old), sheet) not in memo:
        was = sheet if sheet in old.sheets else renamed_sheets(old, new).get(sheet, sheet)
        words = line_words(old, was, 2)
        cols, weak = line_up(words, line_words(new, sheet, 2))
        tables, k = [], 1
        while k < len(words):
            if words[k]:
                end = next((x for x in range(k, len(words)) if not words[x]), len(words)) - 1
                first = k
                if tables and sum(1 for x in line_words(old, was, 1, k, end) if any(w[0] == "文" for w in x)) < 4:      # 見出しのほかに名前が無い
                    first = tables[-1][0]
                to = [cols[x] for x in range(first, end + 1) if x in cols]
                if to:
                    tables.append([first, end, *line_up(line_words(old, was, 1, first, end), line_words(new, sheet, 1, min(to), max(to))), min(to), max(to)])
                k = end
            k += 1
        memo[id(old), sheet] = (was, cols, weak, tables)
    return memo[id(old), sheet]


def same_place(old: Book, new: Book, c: Cell) -> bool:
    """番地・式・名前が前と同じで、見ているセルの半分より多くも前のまま。隣の表だけが動いたときなど。"""
    if c not in old.formulas or old.formulas[c] != new.formulas.get(c) or names_left(old, c) != names_left(new, c) or (head_name(old, c), upper_name(old, c)) != (head_name(new, c), upper_name(new, c)):
        return False
    seen = old.pick_some(old.refs(c)[0], 300)
    return bool(seen) and sum(old.cells[x] == new.cells.get(x) for x in seen) * 2 > len(seen)


def went_to(old: Book, new: Book, c: Cell) -> tuple[Cell | None, bool]:
    """前のブックのセル（シート名は今のもの）が、今どこにあるか。True は、行か列が無くなって、元の番地に別の行か列が来ている。"""
    if c[0] not in new.sheets:
        return None, False
    if same_place(old, new, c):
        return c, False
    _, cols, weak_c, tables = lined_up(old, new, c[0])
    rows, weak_r = next(((t[2], t[3]) for t in reversed(tables) if t[0] <= c[2] <= t[1]), ({}, set()))
    r, k = rows.get(c[1]), cols.get(c[2])
    to = (c[0], r, k) if r and k else None
    if to and to not in new.formulas and c in new.formulas:
        to = None
    if to and c[1] not in weak_r and c[2] not in weak_c and (names_left(old, c) == names_left(new, to) or not by_name(old, new, c)):
        return to, False
    if by := by_name(old, new, c):      # 並び順まで変わったものは、名前で探す
        return by, False
    if to:
        return to, False
    other = (not r and any(b == c[1] and a not in weak_r for a, b in rows.items())) or (not k and any(b == c[2] and a not in weak_c for a, b in cols.items()))
    return None, other


def unsure(old: Book, new: Book, c: Cell) -> bool:
    """名前でも中身でも、どの行かを決められない（同じ中身の行が並び、その数が変わった）。"""
    if c[0] not in new.sheets:
        return False
    _, _, _, tables = lined_up(old, new, c[0])
    rows, weak = next(((t[2], t[3]) for t in reversed(tables) if t[0] <= c[2] <= t[1]), ({}, set()))
    return c[1] in weak and not row_name(old, c)


def slid_name(old: Book, new: Book, key: tuple) -> bool:
    """名前の定義が指すセルが、行や列と一緒にずれただけか。"""
    a, b = (parse_ref(str(x.names.get(key) or "").lstrip("=").replace("$", ""), None) for x in (old, new))
    return bool(a and b and a[1:3] == a[3:5] and b[1:3] == b[3:5] and old.cells.get(a[:3]) == new.cells.get(b[:3]) and went_to(old, new, a[:3])[0] == b[:3])


def moved_away(old: Book, new: Book, vals: dict, a: Cell, b: Cell, prior) -> str:
    """名前が変わった数字について、前と今の名前と、移り先の候補を伝える文。"""
    at = a if a[0] in old.sheets else (renamed_sheets(old, new).get(a[0], a[0]), *a[1:])
    same = [c for c in sorted(new.formulas) if c != b and isinstance(v := plain_result(vals.get(c)), (int, float)) and isinstance(prior, (int, float)) and prior and abs(v - prior) <= 1e-9 * abs(prior)]
    same.sort(key=lambda c: (c[0] != b[0], c[2] != b[2], abs(c[1] - b[1])))
    head = (f"**名前が変わっている: 前は{label(old, at) or '（名前なし）'}、今は{label(new, b) or '（名前なし）'}。**" if renamed(old, new, a, b) else
            f"**同じ名前の行がほかにもあり、前と同じ値はそちらにある。並べ替えで、別の行{label(new, b)}になっていないか。**")
    return (f"{head} 別の数字に替わったのなら、ok {cell_name(b)} とせず、移った先を ok 新しい場所 --from {cell_name(a)} で覚える"
            + (f"（前と同じ値の式: {'、'.join(a1(c) + label(new, c) for c in same[:3])}）" if same else "") + "。")


def came_from(old: Book, new: Book, sheets: set[str]) -> dict[Cell, Cell]:
    """今のセル → 前のセル（行や列ごとずれたものだけ）。"""
    out = {}
    for s in sheets & set(new.sheets):
        was, cols, _, tables = lined_up(old, new, s)
        bc = {b: a for a, b in cols.items()}
        for _, _, rows, _, first, last in tables:
            if any(a != b for a, b in rows.items()) or any(a != b for a, b in cols.items()):
                br = {b: a for a, b in rows.items()}
                out.update({c: (was, br[c[1]], bc[c[2]]) for c in new.pick([(s, 1, 1, MAX_ROW, MAX_COL)]) if first <= c[2] <= last and c[1] in br and c[2] in bc})
    return out


def covers(words: str | None, old: Book, new: Book, c: Cell) -> bool:
    """本人の了承の言葉が、この数字のことを言っているか（番地か行の名前。シートごと無くなったときは、シートの名前でもよい）。"""
    if not words:
        return False
    name = row_name(old, c)
    return any(re.search(re.escape(x) + r"(?!\d)", words) for x in (a1(c), cell_name(c))) or len(name) > 1 and name in words or c[0] not in new.sheets and c[0] in words


def names_left(b: Book, c: Cell) -> tuple[str, ...]:
    """その行の、左にある文字すべて（店・区分など）。"""
    return tuple(v for k in range(1, c[2]) if (v := text_at(b, (c[0], c[1], k)))) or ((v,) if (v := key_at(b, c)) else ())


def renamed(old: Book, new: Book, a: Cell, b: Cell) -> bool:
    """前の場所 a と今の場所 b で、行か列の名前が違う（「未定」の欄を埋めただけのように、同じ行・列に前からあった文字なら違うとしない）。"""
    if a[0] not in old.sheets:
        a = (renamed_sheets(old, new).get(a[0], a[0]), *a[1:])
    if len(named_at(old, a[0], row_name(old, a))) > 1 and row_name(old, a) == row_name(new, b) and (full := names_left(old, a)) != (now := names_left(new, b)) and full[:2] != now[:2]:
        return True
    if label(old, a) == label(new, b) != "":
        return False
    for name, k in ((row_name, 1), (head_name, 2)):
        x, y = name(old, a), name(new, b)
        if x and x != y and not any(at[k] == a[k] for at in named_at(old, a[0], y)):
            return True
    return False


def by_name(old: Book, new: Book, c: Cell) -> Cell | None:
    """「総計」の行や「計」の列が、同じシートの別の行や列へ移っていれば、その場所の式。小計や月の列を足したときに、取り違えないため。"""
    row, col = c[1], c[2]
    if (name := row_name(old, c)) and row_name(new, c) != name:
        if len(named_at(new, c[0], name)) > 200:      # 明細の店名のように、何度も出る名前では決められない
            return None
        rows = {k[1] for k in named_at(new, c[0], name) if row_name(new, (c[0], k[1], c[2])) == name}
        if len(rows) != 1 or len(named_at(old, c[0], name)) > 1:
            full = names_left(old, c)
            rows = {r for r in rows if names_left(new, (c[0], r, c[2])) == full}
        if len(rows) != 1:
            return None
        row = rows.pop()
    elif name and (full := names_left(old, c)) != names_left(new, c) and len(named_at(new, c[0], name)) <= 200 and len(rows := {k[1] for k in named_at(new, c[0], name) if names_left(new, (c[0], k[1], c[2])) == full}) == 1:
        row = rows.pop()
    if (head := head_name(old, c)) and (now := head_name(new, (c[0], row, col))) != head and len(named_at(old, c[0], now)) <= 200 and len(named_at(new, c[0], head)) <= 200 and not any(k[2] == col for k in named_at(old, c[0], now)):
        cols = {k[2] for k in named_at(new, c[0], head) if k[1] < row and head_name(new, (c[0], row, k[2])) == head}
        if len(cols) == 1:
            col = cols.pop()
    to = (c[0], row, col)
    return to if to != c and to in new.formulas else None


def countable(v) -> bool:
    """数か日付か。"""
    return isinstance(v, (int, float)) and not isinstance(v, bool) or isinstance(v, str) and bool(re.match(r"\d{4}-\d\d-\d\d", v))


def odd_ones(book: Book) -> list[Cell]:
    """上下のセルは同じ形の式なのに、そこだけ形が違うか、数が直接入っているセル。"""
    out = []
    for (s, r, c), f in book.formulas.items():
        up, down = book.formulas.get((s, r - 1, c)), book.formulas.get((s, r + 1, c))
        if up and down and pattern(up, r - 1, c) == pattern(down, r + 1, c) != pattern(f, r, c):
            out.append((s, r, c))
    return out + [c for c, v in book.cells.items() if c not in book.formulas and isinstance(v, (int, float))
                  and (u := book.formulas.get((c[0], c[1] - 1, c[2]))) and (d := book.formulas.get((c[0], c[1] + 1, c[2])))
                  and pattern(u, c[1] - 1, c[2]) == pattern(d, c[1] + 1, c[2])]


def written_numbers(book: Book, common: float | None = None) -> dict[float, list[Cell]]:
    """式に直接書いてある数 → その式。0・1・2・10・100 のような、どこにでも出る数は除く（common に挙げた数は入れる）。"""
    out = collections.defaultdict(list)
    for c, f in book.formulas.items():
        try:
            for kind, sub_, v in tokens(f):
                if (kind, sub_) == ("OPERAND", "NUMBER") and (float(v) not in (0, 1, 2, 10, 100) or float(v) == common):
                    out[float(v)].append(c)
        except Exception:
            pass
    return out


# ---- どこから直すか -----------------------------------------------------------
def sources(book: Book, start: Cell) -> dict[Cell, Cell | None]:
    """start の結果を左右するセル → それを見ている、start に近い側のセル（道筋）。"""
    book.upstream([start])      # 列ごとの行の一覧を作らせる
    way_, boxes, queue = {start: None}, set(), collections.deque([start])
    while queue:
        c = queue.popleft()
        for b in dict.fromkeys(book.refs(c)[0]) if c in book.formulas else ():
            if b in boxes:
                continue
            boxes.add(b)
            for k, rows in book._columns[b[0]].items():
                if b[2] <= k <= b[4]:
                    for r in rows[bisect.bisect_left(rows, b[1]):bisect.bisect_right(rows, b[3])]:
                        if (x := (b[0], r, k)) not in way_:
                            way_[x] = c
                            queue.append(x)
    return way_


def squash(t: str) -> str:
    """見た目が同じ文字をそろえる（全角・半角、空白、大文字・小文字）。"""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", t)).lower()


def suspects(book: Book, vals: dict[Cell, object], scope: set[Cell]) -> list[tuple[int, Cell, str]]:
    """scope の中で、原因らしいセル。(疑わしさ, セル, 理由)。"""
    out: list[tuple[int, Cell, str]] = []
    put = lambda n, c, why: out.append((n, c, why))
    val = lambda c: vals.get(c, book.cells.get(c)) if c in book.formulas else book.cells.get(c)
    fx = lambda c: short(book.formulas[c], 60)
    shape = functools.lru_cache(maxsize=None)(lambda c: pattern(book.formulas[c], c[1], c[2]))
    # 1. エラーの出どころ
    for c in scope:
        if c in book.formulas and isinstance(v := val(c), str) and v in ERRORS:
            if not any(isinstance(val(x), str) and val(x) in ERRORS for b in book.refs(c)[0] for x in book.pick_some([b], 3000) if x != c):
                put(100, c, f"ここで {v} が出ている（{fx(c)}）")
    lines: dict[tuple, list[Cell]] = collections.defaultdict(list)      # 列・行のまとまり
    for c in scope:
        lines["列", c[0], c[2]].append(c)
        if c in book.formulas:
            lines["行", c[0], c[1]].append(c)
    for (kind, s, k), cells in lines.items():
        full = [x for x in (book.pick([(s, 1, k, MAX_ROW, k)]) if kind == "列" else book.pick([(s, k, 1, k, MAX_COL)]))]      # 比べる相手は、たどれない所も含める
        forms = [c for c in full if c in book.formulas]
        if kind == "行":      # 月ごとの列のように、見るシートだけが違うものは、同じ形とみなす
            shape_ = lambda c: re.sub(r"(?:'[^']+'|[^\s'!=+*/(),&<>^-]+)!", "!", shape(c))
        else:
            shape_ = shape
        shapes = collections.Counter(map(shape_, forms))
        if len(forms) >= 4 and shapes.most_common(1)[0][1] >= 3:
            top, n = shapes.most_common(1)[0]
            like = next(c for c in forms if shape_(c) == top)
            body = [c for c in forms if shape_(c) == top]
            lo, hi = min(body), max(body)
            for c in cells:
                if c in book.formulas and shape_(c) != top and shapes[shape_(c)] <= max(2, n // 8) and n * 2 > len(forms) - 3:
                    total = PLAIN_TOTAL.fullmatch(book.formulas[c]) or TOTAL.search(row_name(book, c)) or TOTAL.search(head_name(book, c))
                    if not total or lo < c < hi and not TOTAL.search(row_name(book, c)):
                        put((92 if kind == "列" else 84) - (0 if lo < c < hi else 30), c, f"{'上下' if kind == '列' else '左右'}と式の形が違う。ここは {fx(c)}、ほかは {short(book.formulas[like], 60)}（{a1(like)} など {n} か所）")
        if kind == "行":
            continue
        run = [(k_, list(m)) for k_, m in itertools.groupby(forms, key=shape_)]
        big = [(k_, m) for k_, m in run if len(m) >= 4]
        if len(big) >= 2 and len({k_ for k_, _ in big}) == 2 and sum(len(m) for _, m in big) * 10 >= len(forms) * 9 and head_name(book, big[0][1][0]) == head_name(book, big[-1][1][0]):      # 上と下で、式が変わる列
            size = collections.Counter()
            for k_, m in big:
                size[k_] += len(m)
            digits = lambda k_: len(re.findall(r"(?<![A-Z$\d.])\d+\.\d+", k_))      # 片方だけに小数が直接書いてあれば、そちら
            less = max(size, key=digits) if len({digits(k_) for k_ in size}) > 1 else min(size, key=lambda k_: (size[k_], -min(i for i, (x, _) in enumerate(big) if x == k_)))
            like = next(m[0] for k_, m in big if k_ != less)
            for k_, m in big:
                for c in m if k_ == less else ():
                    if c in scope:
                        put(91, c, f"列の途中から式の形が変わる。ここは {fx(c)}、ほかは {short(book.formulas[like], 60)}（{a1(like)} など {len(forms) - size[less]} か所）")
        elif len(forms) == 3 and forms[2][1] - forms[0][1] == 2 and sorted(shapes.values()) == [1, 2]:
            c = next(c for c in forms if shapes[shape(c)] == 1)
            if c in scope and not PLAIN_TOTAL.fullmatch(book.formulas[c]) and not TOTAL.search(row_name(book, c)):
                put(78, c, f"上下の2つと式の形が違う。ここは {fx(c)}、ほかは {short(book.formulas[next(x for x in forms if x != c)], 60)}")
        consts = [c for c in full if c not in book.formulas]
        body = [c for c in forms if shapes[shape(c)] >= 3]
        if len(body) >= 4:
            lo, hi = min(body), max(body)
            for c in consts:
                if c in scope and lo < c < hi and is_number(book.cells[c]) and len([x for x in consts if lo < x < hi and is_number(book.cells[x])]) * 4 <= len(body):
                    put(95, c, f"式の並ぶ列に、数 {result_text(book.cells[c])} が直接入っている（隣は {short(book.formulas[body[0]], 60)}）")
        nums = [c for c in consts if is_number(book.cells[c])]
        days = [c for c in consts if isinstance(book.cells[c], str) and re.match(r"\d{4}-\d\d-\d\d", book.cells[c])]
        for c in consts:
            v = book.cells[c]
            if c not in scope or not isinstance(v, str) or c in days:
                continue
            t = unicodedata.normalize("NFKC", v).strip()
            if len(nums) >= 3 and head_name(book, c) and is_number(as_value(re.sub(r"[¥\\,円個件人台本回%\s]", "", t).replace("△", "-"))) and not re.fullmatch(r"0\d+", t):
                put(96, c, f"数の列に、文字の「{short(v, 20)}」が入っている（合計や計算に入らない）")
            elif len(days) >= 3 and re.fullmatch(r"\d{2,4}[-/.年]\d{1,2}[-/.月]\d{1,2}日?|\d{1,2}[/月]\d{1,2}日?", t):
                put(94, c, f"日付の列に、文字の「{short(v, 20)}」が入っている（日付として数えられない）")
        if len(days) >= 8:
            month = collections.Counter(book.cells[c][:4] for c in days)
            for c in days:
                if c in scope and month[book.cells[c][:4]] <= max(1, len(days) // 25):
                    put(82, c, f"日付の年が、ほかと違う（{book.cells[c][:10]}。ほかは {month.most_common(1)[0][0]} 年）")
        if len(nums) >= 6:
            logs = sorted(math.log10(abs(book.cells[c])) for c in nums if book.cells[c])
            mid = logs[len(logs) // 2] if logs else 0
            wide = logs[len(logs) * 9 // 10] - logs[len(logs) // 10] if logs else 0
            minus = [c for c in nums if book.cells[c] < 0]

            def alone(x: float) -> bool:
                """中央から見て、手前の値との間が大きく空いている（なだらかに続く小さい数や大きい数は、桁違いではない）。"""
                near_ = [y for y in logs if (y < x - 1e-9 if x > mid else y > x + 1e-9)]
                return bool(near_) and abs(x - (max(near_) if x > mid else min(near_))) > 0.4 and sum(1 for y in logs if (y >= x if x > mid else y <= x)) * 20 <= max(20, len(logs))
            for c in nums:
                if c not in scope or not book.cells[c]:
                    continue
                gap = abs((at := math.log10(abs(book.cells[c]))) - mid)
                rest = [y for y in logs if abs(y - at) > 1e-9]
                spread = rest[len(rest) * 9 // 10] - rest[len(rest) // 10] if len(rest) > 4 else wide
                if gap > max(0.7, spread * 0.9) and alone(at):
                    put(80 if gap > 1.5 else 72, c, f"ほかの行と桁が違う（{result_text(book.cells[c])}。真ん中の値は {result_text(round(10 ** mid, 2))}）")
                elif book.cells[c] < 0 and len(minus) * 12 <= len(nums):
                    put(74, c, f"ここだけマイナス（{result_text(book.cells[c])}）")
            if len({c[1] for c in nums}) >= 8:
                have = {c[1] for c in full}
                lo, hi = min(nums)[1], max(nums)[1]
                gaps = [r for r in range(lo, hi) if r not in have and (s, r, max(1, k - 1)) in book.cells and row_name(book, (s, r, k)) and not TOTAL.search(row_name(book, (s, r, k)))]
                if gaps and len(gaps) * 10 <= len(nums):
                    for r in gaps[:5]:
                        put(66, (s, r, k), f"この列は、ほかの行には数があるのに、ここだけ空（{row_name(book, (s, r, k))}）")
            for left in range(k - 1, max(0, k - 6), -1):      # 同じ名前なのに、数が違う（一個の値段など）
                names = collections.defaultdict(list)
                for c in nums:
                    if t := text_at(book, (s, c[1], left)):
                        names[t].append(c)
                many = [m for m in names.values() if len(m) >= 3]
                same_ = [m for m in many if collections.Counter(book.cells[c] for c in m).most_common(1)[0][1] * 5 >= len(m) * 4 - 1]
                if len(many) >= 2 and len(same_) * 10 >= len(many) * 9:
                    for m in same_:
                        usual = collections.Counter(book.cells[c] for c in m).most_common(1)[0][0]
                        for c in m:
                            if book.cells[c] != usual and c in scope:
                                put(85, c, f"同じ「{text_at(book, (s, c[1], left))}」の行は {result_text(usual)} なのに、ここは {result_text(book.cells[c])}")
                    break
        words = collections.defaultdict(collections.Counter)      # 表記のゆれ
        for c in consts:
            if isinstance(book.cells[c], str) and c not in days:
                words[squash(book.cells[c])][book.cells[c]] += 1
        for c in consts:
            if c in scope and isinstance(v := book.cells[c], str) and c not in days and len(w := words[squash(v)]) > 1 and w[v] < max(w.values()):
                put(94, c, f"「{v}」が、ほかの「{w.most_common(1)[0][0]}」と少し違う（空白や全角・半角）。同じものとして数えられない")
        blank_formulas(book, s, k, body, put)
        order = [c for c in days if c[1] > 1]      # 日付の並び。1つだけ順番から外れているもの
        if len(order) >= 10:
            v = [book.cells[c][:10] for c in order]
            if sum(a <= b for a, b in zip(v, v[1:])) >= (len(v) - 1) * 0.93:
                for i in range(1, len(v) - 1):
                    if v[i - 1] <= v[i + 1] and not v[i - 1] <= v[i] <= v[i + 1] and order[i] in scope:
                        put(86, order[i], f"日付の並びから外れている（{v[i]}。前後は {v[i - 1]} と {v[i + 1]}）" + ("。月と日が逆かもしれない" if v[i - 1] <= f"{v[i][:4]}-{v[i][8:]}-{v[i][5:7]}" <= v[i + 1] else ""))
    twins(book, scope, put)
    # 同じ作りのシートどうし（月別・部門別）
    kin: dict[tuple, list[str]] = {}
    for s in {c[0] for c in scope}:
        kin.setdefault(tuple(t for t in book.sheets if t == s or same_heads(book, t, s)), []).append(s)
    for group in kin:
        if len(group) < 3 and not (len(group) >= 2 and any(len([t for t in book.sheets if t in group or same_heads(book, t, s)]) >= 3 for s in group)):
            continue
        family = {t for t in book.sheets if t in group or any(same_heads(book, t, g) for g in group)}
        for c in (c for c in scope if c in book.formulas and c[0] not in family):      # 3つのうち1つを2回見て、1つを見ていない
            seen = [m for m in re.findall(r"(?:'((?:[^']|'')+)'|([^\s'!=+*/(),&<>^\"-]+))!", book.formulas[c])]
            seen = [t for t in ((a or b).replace("''", "'") for a, b in seen) if t in family]
            if len(seen) == len(family) and len(set(seen)) == len(family) - 1:
                twice = next(t for t in seen if seen.count(t) > 1)
                put(91, c, f"シート「{twice}」を2回見ていて、「{'・'.join(sorted(family - set(seen)))}」を見ていない（{fx(c)}）")
        for at in {c[1:] for c in scope if c[0] in group and c in book.formulas}:
            looks = {t: frozenset(re.sub("|".join(re.escape(x) for x in sorted({squash_sheet(y) for y in (t,)}, key=len)), "", z) if t else z for z in bare(book, (t, *at))) for t in group if (t, *at) in book.formulas}
            if len(looks) < 3:
                continue
            top, n = collections.Counter(looks.values()).most_common(1)[0]
            for t, x in looks.items():
                if x != top and not x & top and n * 3 >= len(looks) * 2 and (t, *at) in scope:
                    other = next(u for u in looks if looks[u] == top)
                    put(90, (t, *at), f"同じ作りの「{other}」などと式が違う。ここは {fx((t, *at))}、{other} は {short(book.formulas[(other, *at)], 60)}")
    # 範囲と参照先
    heads = {squash(t): t for t in book.sheets}
    kinds_in: dict[Box, set[str]] = {}
    total_of = {c: b for c in book.formulas if (m := re.fullmatch(r"=SUM\(([^(),]+)\)", book.formulas[c], re.I)) and (b := parse_ref(m[1], c[0]))}
    for c in (c for c in scope if c in book.formulas):
        f, boxes = book.formulas[c], list(dict.fromkeys(book.refs(c)[0]))
        if uneven(book, c):
            put(93, c, f"範囲の大きさがそろっていない（{fx(c)}）")
        for b in boxes:
            s, r1, k1, r2, k2 = b
            if r2 > r1 and r2 < MAX_ROW - 1:
                ends = lambda r: next((x for q in range(k1, min(k2, k1 + 6) + 1) if (x := (s, r, q)) in book.cells), None)
                kind_ = lambda x: None if x is None else shape(x) if x in book.formulas else "数" if is_number(book.cells[x]) else "日" if countable(book.cells[x]) else "文"
                low, below, above, first = ends(r2), ends(r2 + 1), ends(r1 - 1) if r1 > 1 else None, ends(r1)
                if below and low and kind_(below) == kind_(low) and below != c and not TOTAL.search(row_name(book, (s, r2 + 1, k2 + 1))) and not TOTAL.search(str(book.cells[below])) and not (below in total_of and not (low in total_of and shape(low) == shape(below))):
                    more = 1
                    while kind_(ends(r2 + 1 + more)) == kind_(low) and more < 5000:
                        more += 1
                    put(88, c, f"見ている範囲 {box_text(b)} の続きに、入っていない行が {more} ある（{a1(below)}「{short(book.cells[below], 16)}」から）")
                if above and first and kind_(above) == kind_(first) != "文" and above != c and above not in total_of and not (is_number(book.cells[above]) and 1900 <= book.cells[above] <= 2200) and "$" not in f:
                    put(76, c, f"見ている範囲 {box_text(b)} の前の行が入っていない（{a1(above)}「{short(book.cells[above], 16)}」）")
                if c in total_of:
                    inner_ = [x for x in total_of if x != c and inside(x, b) and total_of[x][0] == b[0] and total_of[x][2] <= x[2] <= total_of[x][4] and b[1] <= total_of[x][1] and total_of[x][3] <= b[3] and total_of[x][3] > total_of[x][1]]
                    part_ = [x for x in total_of if x != c and inside(x, b) and total_of[x][0] == b[0] and total_of[x][2] <= x[2] <= total_of[x][4] and total_of[x][3] > total_of[x][1]]
                    if part_ and not inner_ and len(part_) * 2 < len(book.pick([(b[0], b[1], c[2], b[3], c[2])])):
                        put(91, c, f"合計の範囲 {box_text(b)} に、ほかの合計 {'・'.join(a1(x) + label(book, x) for x in sorted(part_)[:3])} が入っている")
                    if inner_:
                        put(86, c, f"合計の範囲 {box_text(b)} に、小計 {'・'.join(a1(x) for x in sorted(inner_)[:3])} も入っていて、2重に足している")
            if b[1:3] == b[3:5] and s != c[0] and len(boxes) <= 3:      # 1つのセルを写している式。名前が合っているか
                here, there = row_name(book, c), row_name(book, b[:3])
                if here and there and here != there and named_at(book, s, here) and named_at(book, c[0], there):
                    put(87, c, f"「{here}」の行なのに、別のシートの「{there}」（{a1(b[:3])}）を見ている")
            for word in {over_name(book, c), upper_name(book, c), head_name(book, c), row_name(book, c)} - {""} if s != c[0] else ():      # シート名の一部が合うもの（「5月」と「配車_5月」）
                if word not in s and len(word) >= 2 and (hit := [t for t in book.sheets if word in t and t != c[0]]) and len(hit) == 1 and same_heads(book, hit[0], s) and hit[0] not in {q[0] for q in boxes}:
                    put(89, c, f"「{word}」の所なのに、シート「{s}」を見ている（{fx(c)}）")
            for word in {head_name(book, c), row_name(book, c)} - {""}:      # 「7月」の列が、シート「8月」を見ている
                if s != c[0] and (t := heads.get(squash(word))) and t != s and same_heads(book, t, s) and t not in {q[0] for q in boxes}:
                    put(89, c, f"「{word}」の所なのに、シート「{s}」を見ている（{fx(c)}）")
        for rng, op, word in re.findall(r"((?:'[^']+'!|[^\s'!=+*/(),&<>^\"-]+!)?\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+),\s*\"(<>|=)?([^\"<>=*?&]+)\"", f) if re.search(r"IFS?\(", f, re.I) else ():      # 条件の言葉が、見ている列に無い
            if (b := parse_ref(rng, c[0])) and not is_number(as_value(word)):
                if b not in kinds_in:
                    kinds_in[b] = {str(v) for x in book.pick([b]) if isinstance(v := val(x), str)}
                if kinds_in[b] and word not in kinds_in[b] and len(kinds_in[b]) <= 60:
                    near_ = max(kinds_in[b], key=lambda t: likeness(t, word))
                    put(88 if likeness(near_, word) >= 0.4 else 64, c, f"条件の「{word}」が、見ている列 {box_text(b)} に1つも無い" + (f"（近いのは「{short(near_, 16)}」）" if likeness(near_, word) >= 0.4 else ""))
        if re.search(r"(?:VLOOKUP|HLOOKUP|MATCH)\(", f, re.I):
            if re.search(r"(?:V|H)LOOKUP\((?:[^(),]|\([^()]*\))+,(?:[^(),]|\([^()]*\))+,(?:[^(),]|\([^()]*\))+(?:,\s*(?:TRUE|1)?\s*)?\)", f, re.I):
                put(58, c, f"検索が「近い値でもよい」形になっている（{fx(c)}）。ぴったり合うものを探すなら FALSE を付ける")
        if "IFERROR" in f.upper() and val(c) in (0, "", None):
            put(70, c, f"IFERROR でエラーが隠れているかもしれない（結果が {result_text(val(c)) if val(c) is not None else '空'}。{fx(c)}）")
    # 引く表・集計の一覧
    looked: dict[Box, Cell] = {}
    for c in scope:
        if c in book.formulas and re.search(r"(?:VLOOKUP|MATCH|SUMIFS?|COUNTIFS?|AVERAGEIFS?)\(", book.formulas[c], re.I):
            for b in book.refs(c)[0]:
                if b[3] > b[1] and b[3] - b[1] < 5000:
                    looked.setdefault((b[0], b[1], b[2], b[3], b[2]), c)
    for b, c in looked.items():
        keys = [x for x in book.pick([b]) if x not in book.formulas and text_at(book, x)]
        if re.search(r"(?:VLOOKUP|MATCH)\(", book.formulas[c], re.I):
            first: dict[str, Cell] = {}
            for x in keys:
                if (t := squash(text_at(book, x))) in first and row_values(book, x) != row_values(book, first[t]):
                    put(83, x, f"引く表に「{text_at(book, x)}」が2回あり、中身が違う（使われるのは {a1(first[t])} だけ）")
                first.setdefault(t, x)
    tables: set[Box] = set()
    near = re.compile(r"(?:V|H)LOOKUP\((?:[^(),]|\([^()]*\))+,((?:[^(),]|\([^()]*\))+),(?:[^(),]|\([^()]*\))+(?:,\s*(?:TRUE|1)?\s*)?\)", re.I)
    for t, c in {m[1].strip(): c for c in sorted(scope) if c in book.formulas for m in near.finditer(book.formulas[c])}.items():
        t = next((v for (_, n), v in book.names.items() if n == t), t)      # 近い値でさがす表は、小さい順でないと違う行を返す
        if (b := parse_ref(t, c[0])) and b[3] > b[1]:
            keys = [x for x in book.pick([(b[0], b[1], b[2], b[3], b[2])]) if is_number(book.cells[x])]
            for x, y in zip(keys, keys[1:]):
                if book.cells[x] > book.cells[y]:
                    put(93, y, f"近い値でさがす表が、小さい順に並んでいない（{a1(x)} が {result_text(book.cells[x])}、次が {result_text(book.cells[y])}）。使っているのは {a1(c)}")
    for c in sorted(c for c in scope if c in book.formulas and re.search(r"MATCH\(", book.formulas[c], re.I))[:4000]:
        for t in re.findall(r"MATCH\((?:[^(),]|\([^()]*\))+,((?:[^(),]|\([^()]*\))+)(?:,\s*1)?\s*\)", book.formulas[c], re.I):
            t = next((v for (_, n), v in book.names.items() if n == t.strip()), t.strip())
            if (b := parse_ref(t, c[0])) and b[2] == b[4] and b[3] > b[1] and b not in tables:
                tables.add(b)
                keys = [x for x in book.pick([b]) if is_number(book.cells[x])]
                for x, y in zip(keys, keys[1:]):
                    if book.cells[x] > book.cells[y]:
                        put(93, y, f"近い値でさがす表が、小さい順に並んでいない（{a1(x)} が {result_text(book.cells[x])}、次が {result_text(book.cells[y])}）。使っているのは {a1(c)}")
    used = " ".join({book.formulas[c] for c in scope if c in book.formulas})
    for (_, name), t in book.names.items():      # 名前の定義が、別の項目を指している
        if (b := parse_ref(t, None)) and b[:3] in book.cells and b[1:3] == b[3:5] and re.search(rf"(?<![\w.]){re.escape(name)}(?![\w.])", used):
            says = squash(row_name(book, b[:3]))
            other = [x for x in book.pick([(b[0], max(1, b[1] - 30), b[2], b[1] + 30, b[2])]) if x != b[:3] and likeness(name, row_name(book, x)) > likeness(name, says) + 0.25]
            if says and other:
                best_ = max(other, key=lambda x: likeness(name, row_name(book, x)))
                put(95, b[:3], f"名前「{name}」が、「{row_name(book, b[:3])}」を指している。「{row_name(book, best_)}」（{a1(best_)}）の間違いかもしれない")
    out += [(n, c, why) for n, c, why in ((78, *x) for x in missing_kinds(book, scope))]
    broke = {b for n, c, _ in out if n == 100 for b in book.refs(c)[0]}      # エラーの出た式が見ている、おかしいセル。そちらが大もと
    out = [(103 if 100 != n and n >= 83 and any(inside(c, b) for b in broke if b[1:3] == b[3:5] or c not in book.formulas) else n, c, why) for n, c, why in out]
    said = collections.Counter(c[0::2] for c, t in book.cells.items() if isinstance(t, str) and c not in book.formulas and len(t) >= 8)
    for i, (n, c, why) in enumerate(out):      # わけが同じ行に書いてあるもの。疑いを下げて、文も見せる
        note = next((book.cells[x] for x in book.pick([(c[0], c[1], c[2] + 1, c[1], c[2] + 20)]) if isinstance(book.cells[x], str) and x not in book.formulas and len(book.cells[x]) >= 8 and said[x[0::2]] <= 12), "")
        if note and n in (92, 95, 84, 90, 85, 74, 72, 66):
            out[i] = (n - 14, c, f"{why}。同じ行の説明「{short(note, 50)}」（わざとかもしれない）")
    best: dict[Cell, tuple[int, Cell, str]] = {}
    for x in out:
        if x[1] not in best or best[x[1]][0] < x[0]:
            best[x[1]] = x
    return sorted(best.values(), key=lambda x: (-x[0], x[1]))


def over_name(book: Book, c: Cell) -> str:
    """見出しの上の段（結合した「5月」など）の文字。左へ6列までさがす。"""
    rows = text_rows(book, c[0], c[2])
    top = rows[i - 1] if (i := bisect.bisect_left(rows, c[1])) else 0
    return next((t for r in range(top - 1, max(0, top - 3), -1) for k in range(c[2], max(0, c[2] - 6), -1) if (t := text_at(book, (c[0], r, k))) and len(t) <= 12), "")


def likeness(a: str, b: str) -> float:
    a, b = squash(a), squash(b)
    return len(set(a) & set(b)) / len(set(a) | set(b)) if a and b else 0


def blank_formulas(book: Book, s: str, k: int, body: list[Cell], put) -> None:
    """式の並ぶ列で、行に中身があるのに式の無い所（入れ忘れ）。"""
    if len(body) < 8:
        return
    lo, hi = min(body)[1], max(body)[1]
    rows = {c[1] for c in book.pick([(s, lo, k, hi + 12, k)])}
    like = {c[2] for c in book.pick([(s, hi, 1, hi, MAX_COL)])}
    gaps = []
    for r in range(lo, hi + 13):
        if r not in rows:
            have = {c[2] for c in book.pick([(s, r, 1, r, MAX_COL)])}
            if len(have & like) * 10 >= len(like) * 6 and len(have) >= 3 and not any(PLAIN_TOTAL.fullmatch(book.formulas.get((s, r, x), "")) for x in have) and not TOTAL.search(" ".join(str(book.cells[s, r, x]) for x in have if isinstance(book.cells[s, r, x], str) and (s, r, x) not in book.formulas)):
                gaps.append(r)
    if gaps and len(gaps) * 8 <= len(body):
        for r in gaps:
            put(90, (s, r, k), f"行に中身があるのに、この列の式が無い（ほかは {short(book.formulas[body[0]], 60)}）")


def twins(book: Book, scope: set[Cell], put) -> None:
    """同じ中身の行が2回ある（二重に入れた明細）。"""
    per = collections.defaultdict(lambda: collections.defaultdict(list))
    for c in book.cells:
        if c not in book.formulas:
            per[c[0]][c[1]].append(c)
    inputs = collections.Counter((c[0], c[1]) for c in scope if c not in book.formulas)
    for s, rows in per.items():
        seen: dict[tuple, list[int]] = collections.defaultdict(list)
        for r, cs in rows.items():
            if len(cs) >= 4 and sum(is_number(book.cells[c]) or countable(book.cells[c]) for c in cs) >= 2:
                seen[tuple(sorted((c[2], str(book.cells[c])) for c in cs))].append(r)
        many = [m for m in seen.values() if len(m) > 1]
        if sum(len(m) - 1 for m in many) * 12 <= sum(map(len, seen.values())):
            for m in many:
                for r in sorted(m)[1:]:
                    if inputs[s, r]:
                        c = min(c for c in rows[r] if c in scope)
                        put(94, c, f"{min(m)} 行目とまったく同じ中身の行がある（二重に入れたかもしれない）")


def reading(book: Book, way_: dict[Cell, Cell | None], vals: dict[Cell, object]) -> list[str]:
    """通り道の式を、入口に近い順に、同じ形ごとに1行で。見出しと中身が合っているかを読むため。"""
    order = {c: i for i, c in enumerate(way_) if c in book.formulas}
    kinds: dict[tuple, list[Cell]] = collections.defaultdict(list)
    for c in order:
        kinds[c[0], c[2], pattern(book.formulas[c], c[1], c[2])].append(c)
    wide: dict[tuple, list[list[Cell]]] = collections.defaultdict(list)      # 横にも同じ形なら1つに
    for (s, k, p_), m in kinds.items():
        wide[s, p_, min(m)[1], len(m)].append(sorted(m))
    out = []
    for m in sorted(wide.values(), key=lambda m: min(order[c] for x in m for c in x)):
        c, n = m[0][0], sum(map(len, m))
        heads_ = "・".join(dict.fromkeys(t for x in m[:4] if (t := head_name(book, x[0])))) if len(m[0]) > 1 or len(m) > 1 else ""
        out.append(f"  {a1(c)}{f' など {n}' if n > 1 else ''}（{heads_ or row_name(book, c) or head_name(book, c)}） {short(book.formulas[c], 190)}")
    return out


def rules_written(book: Book) -> list[str]:
    """ブックの中に書いてある、計算の決まりらしい文。"""
    out = [(c, t) for c, t in sorted(book.cells.items()) if isinstance(t, str) and c not in book.formulas and len(t) >= 12 and re.search(r"[。、=＝×÷%％]|以上|以下|未満|超え|切り捨て|切り上げ|四捨五入|含|除|ごと|する|ます", t)]
    few = collections.Counter((c[0], c[2]) for c, _ in out)
    return [f"  {a1(c)}: {short(t, 130)}" for c, t in out if few[c[0], c[2]] <= 25][:50]


def alike_suspects(found: list[tuple[int, Cell, str]]) -> dict[tuple, list]:
    """同じ列の、同じ理由のものを1つにまとめる。"""
    merged: dict[tuple, list] = {}
    for n, x, why in found:
        merged.setdefault((n, x[0], x[2], re.sub(r"\$?[A-Z]{1,3}\$?\d+|[\d,.]+", "#", why)), []).append((x, why))
    out: dict[tuple, list] = {}      # 横に並ぶ列で、同じ行が同じ種類なら、それも1つに
    for (n, s, k, why), m in merged.items():
        out.setdefault((n, s, tuple(x[1] for x, _ in m), why[:9]), []).extend(m)
    return out


def squash_sheet(t: str) -> str:
    return q_sheet(t) + "!"


def row_values(b: Book, c: Cell) -> list:
    return [b.cells.get((c[0], c[1], k)) for k in range(c[2] + 1, c[2] + 12)]


def missing_kinds(book: Book, scope: set[Cell]) -> list[tuple[Cell, str]]:
    """明細にある種類が、集計の一覧（SUMIF の条件）に無い。"""
    asked, boxes = collections.defaultdict(set), collections.defaultdict(set)
    for c in book.formulas:
        if re.search(r"(?:SUM|COUNT|AVERAGE)IFS?\(", book.formulas[c], re.I):
            refs = book.refs(c)[0]
            words = {squash(str(book.cells[b[:3]])) for b in refs if b[1:3] == b[3:5] and text_at(book, b[:3])} | {squash(x) for x in re.findall(r'"([^"<>=*?]+)"', book.formulas[c])}
            for b in refs:
                if b[3] > b[1] and b[2] == b[4]:
                    asked[b[0], b[2]] |= words
                    boxes[b[0], b[2]].add(b)
    out = []
    for (s, k), words in asked.items():
        cells = [c for c in book.pick([(s, 1, k, MAX_ROW, k)]) if c in scope and any(inside(c, b) for b in boxes[s, k])]
        have = collections.defaultdict(list)
        for c in cells:
            if t := (str(book.cells[c]) if c not in book.formulas else ""):
                have[squash(t)].append(c)
        if len(words & have.keys()) >= 2 and len(words & have.keys()) * 2 >= len(have):
            for t in have.keys() - words:
                if t and not re.match(r"\d{4}-\d\d", t):
                    out.append((have[t][0], f"「{book.cells[have[t][0]]}」は、集計のどの条件にも無い（{len(have[t])} 行が集計から漏れる）"))
    return out


def by_hand(p: Project, book: Book, cell: Cell) -> list[str]:
    """cell を変えたとき、式では付いて来ない所（直接書いた同じ数、同じ名前、規則・色付け・グラフ・名前の定義・説明の文）。"""
    out, v = [], book.cells.get(cell)
    copies: set[Cell] = set()      # 同じ文字・同じ一覧の写し。そこを見ているグラフも挙げる
    shown: set[str] = set()
    say = lambda cells, n=6: "、".join(a1(c) + label(book, c) for c in cells[:n]) + (f" ほか {len(cells) - n}" if len(cells) > n else "")
    text = v if isinstance(v, str) and cell not in book.formulas and not countable(v) else ""
    if is_number(v) and cell not in book.formulas:
        near_ = {round(x, 12): how for x, how in ((v, "同じ数"), (1 - v, "1 から引いた数"), (1 + v, "1 に足した数"), (v * 100, "% で書いた数")) if x == v or not (float(x).is_integer() and abs(x) <= 12) and x not in (0, 1, 2, 10, 100)}
        found = [(near_[round(n, 12)], n, cs) for n, cs in written_numbers(book, v if v not in (0, 1) else None).items() if round(n, 12) in near_]
        for how, n, cs in found:
            for b, m in groups(sorted(cs), lambda c: pattern(book.formulas[c], c[1], c[2])):
                out.append(f"式に直接書いた {n:g}（{how}）: {box_text(b)}{label(book, m[0])}  {short(book.formulas[m[0]], 70)}")
        quoted = re.compile(rf'"[<>=]*{re.escape(f"{v:g}" if abs(v) < 1e6 else f"{v:.0f}")}"')      # ">30" のように、文字の中に書いた条件
        for b, m in groups(sorted(c for c, x in book.formulas.items() if quoted.search(x)), lambda c: pattern(book.formulas[c], c[1], c[2])):
            out.append(f"式の条件に直接書いた数: {box_text(b)}{label(book, m[0])}  {short(book.formulas[m[0]], 110)}")
        twin = sorted(c for c, x in book.cells.items() if c != cell and c not in book.formulas and is_number(x) and x == v and (v not in (0, 1, 2, 3, 4, 5, 10, 100) or squash(row_name(book, c)) == squash(row_name(book, cell)) != ""))
        close = [c for c in twin if len(set(squash(row_name(book, c) + head_name(book, c))) & set(squash(row_name(book, cell)))) >= 2] or (twin if len(twin) <= 3 else [])
        if close:
            out.append(f"同じ数が直接入っているセル: {say(close)}")
        shown = {f"{v:g}", f"{v:,}", *({f"{(v - 1) * 100:.6g}%", f"{(v - 1) * 100:.6g}％"} if 1 < v < 2 else set()), *( {f"{v * 100:g}%", f"{v * 100:g}％", f"{v * 10:g}割"} if 0 < abs(v) < 1 else set())}
        for unit, name in ((10 ** 4, "万"), (10 ** 8, "億"), (1000, "千")):
            if abs(v) >= unit and float(v / unit * 100).is_integer():
                shown |= {f"{v / unit:,g}{name}", f"{v / unit:g}{name}"}
        shown = {t for t in shown if len(t) > 1}
        note = sorted(c for c, x in book.cells.items() if isinstance(x, str) and c not in book.formulas and not countable(x) and not re.match(r"\d\d:\d\d", x) and any(re.search(rf"(?<![\d.,]){re.escape(t)}(?![\d])", unicodedata.normalize("NFKC", x)) for t in shown))
        if note:
            out.append(f"説明の文に、その数が書いてある: {'、'.join(f'{a1(c)}「{short(book.cells[c], 30)}」' for c in note[:6])}")
    if isinstance(v, str) and cell not in book.formulas and (d := re.match(r"(\d{4})-(\d\d)-(\d\d)", v)):      # 日付。式の DATE(…) と、文の「2026年4月」
        y, m_, d_ = map(int, d.groups())
        for b, m in groups(sorted(c for c, x in book.formulas.items() if re.search(rf"DATE\({y},\s*0?{m_},\s*0?{d_}\)|\"[<>=]*{y}[/-]0?{m_}[/-]0?{d_}\"", x, re.I)), lambda c: pattern(book.formulas[c], c[1], c[2])):
            out.append(f"式に直接書いた同じ日付: {box_text(b)}{label(book, m[0])}  {short(book.formulas[m[0]], 110)}")
        shown = {f"{y}年{m_}月", f"{y}/{m_}/{d_}", f"{y}/{m_:02}", f"{y}年度"}
        if note := sorted(c for c, x in book.cells.items() if isinstance(x, str) and c not in book.formulas and any(t in unicodedata.normalize("NFKC", x) for t in shown)):
            out.append(f"説明の文に、その年月が書いてある: {'、'.join(f'{a1(c)}「{short(book.cells[c], 30)}」' for c in note[:8])}")
        same_ = sorted(c for c, x in book.cells.items() if c != cell and c not in book.formulas and x == v)
        if same_ and len(same_) <= 6:
            out.append(f"同じ日付が直接入っているセル: {say(same_)}")
    tied: dict[str, list[Cell]] = collections.defaultdict(list)      # 表の範囲を、番地で決めて見ている式。行や列を足すと、届かないことがある
    if text:
        for c, x in book.formulas.items():
            for b in book.refs(c)[0]:
                if inside(cell, b) and (b[3] - b[1] or b[4] - b[2]) and b[3] - b[1] <= 60 and b[3] < MAX_ROW - 1:
                    tied[box_text(b)].append(c)
        for t, cs in sorted(tied.items(), key=lambda x: -len(x[1]))[:6]:
            per = "、".join(f"{box_text(b)}" for b, _ in groups(cs, lambda c: None)[:4])
            out.append(f"ここを含む範囲 {t} を見ている式 {len(cs)} 個（種類を足すなら、範囲が届くかを見る）: {per}{' ほか' if len(groups(cs, lambda c: None)) > 4 else ''}")
    words = [text] if len(text) > 1 else []
    if text:
        same_ = sorted(c for c, x in book.cells.items() if c != cell and c not in book.formulas and x == text)
        copies |= set(same_)
        for (s, k), m in itertools.groupby(sorted(same_, key=lambda c: (c[0], c[2], c[1])), key=lambda c: (c[0], c[2])):
            m = list(m)
            out.append(f"同じ文字のセル: {s}!{get_column_letter(k)} 列に {len(m)} か所（{a1(m[0])}{' から ' + a1(m[-1]) if len(m) > 1 else ''}）")
        whole = re.compile(rf"(?<![A-Za-z0-9Ａ-Ｚａ-ｚ]){re.escape(text)}(?![A-Za-z0-9Ａ-Ｚａ-ｚ])") if len(text) == 1 and text.isascii() else re.compile(re.escape(text)) if words else re.compile(r"(?!)")
        part = sorted(c for c, x in book.cells.items() if isinstance(x, str) and c not in book.formulas and x != text and whole.search(x))
        if part:
            out.append(f"その文字を含む文: {'、'.join(f'{a1(c)}「{short(book.cells[c], 30)}」' for c in part[:6])}" + (f" ほか {len(part) - 6}" if len(part) > 6 else ""))
        forms = sorted(c for c, x in book.formulas.items() if f'"{text}"' in x or words and re.search(rf'"[^"]*{re.escape(text)}[^"]*"', x))
        for b, m in groups(forms, lambda c: pattern(book.formulas[c], c[1], c[2])):
            out.append(f"式に直接書いた「{text}」: {box_text(b)}{label(book, m[0])}  {short(book.formulas[m[0]], 70)}")
        if hit := [t for t in book.sheets if text in t]:
            out.append(f"シートの名前: {'、'.join(hit)}（変えるなら、見ている式・グラフも直す）")
        friends = {text_at(book, c) for c in book.pick([(cell[0], max(1, cell[1] - 40), cell[2], cell[1] + 40, cell[2])]) if c not in book.formulas} - {"", head_name(book, cell)}      # 同じ一覧の写し
        lists = collections.defaultdict(set)
        for c, x in book.cells.items():
            if isinstance(x, str) and c not in book.formulas and x in friends and (c[0], c[2]) != (cell[0], cell[2]):
                lists[c[0], "列", c[2]].add(c)
                lists[c[0], "行", c[1]].add(c)
        for (s, kind, k), m in sorted(lists.items(), key=str):
            if len(friends) >= 3 and len({book.cells[c] for c in m}) >= max(3, len(friends) * 0.6) and len(m) <= len(friends) * 1.5:
                copies |= m
                out.append(f"同じ一覧の写し: {a1(min(m))}〜{a1(max(m))}（種類を足す・消すなら、ここと隣の式も）")
    wb = openpyxl.load_workbook(book.path)      # 規則・色付け・メモの中身
    literal = {f"{x:g}" for x in ((v, 1 - v, 1 + v, v * 100) if is_number(v) else ()) if x not in (0, 1)} | ({text} if text else set())
    sees = lambda t, s: any(inside(cell, b) for x in re.findall(r"(?:'[^']+'!|[^\s'!=+*/(),&<>^\"-]+!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", t or "") if (b := parse_ref(x, s)))
    has = lambda t: any(re.search(rf"(?<![\w.]){re.escape(x)}(?![\w.])", t or "") for x in literal)
    for ws in wb.worksheets:
        for d in ws.data_validations.dataValidation if ws.data_validations else ():
            fs = [str(x) for x in (d.formula1, d.formula2) if x]
            if any(has(x) or text and text in x for x in fs):
                out.append(f"入力規則 {q_sheet(ws.title)}!{d.sqref} に直接書いてある: {short(' '.join(fs), 60)}")
            elif any(sees(x, ws.title) for x in fs):
                out.append(f"入力規則 {q_sheet(ws.title)}!{d.sqref} の候補が、ここを見ている（行を足すなら範囲も広げる）: {short(' '.join(fs), 60)}")
        for cf in ws.conditional_formatting:
            for r in cf.rules:
                fs = [str(x) for x in r.formula]
                if any(has(x) for x in fs) or text and text in (r.text or ""):
                    out.append(f"条件付き書式 {q_sheet(ws.title)}!{cf.sqref} に直接書いてある: {short(' '.join(fs), 60)}")
                elif any(sees(x, ws.title) for x in fs):
                    out.append(f"条件付き書式 {q_sheet(ws.title)}!{cf.sqref} が、ここを見ている: {short(' '.join(fs), 60)}")
        for row in ws._cells.values():
            if row._comment and literal and any(x in row._comment.text for x in literal | ({f"{v * 100:g}%"} if is_number(v) and 0 < abs(v) < 1 else set()) if len(x) > 1):
                out.append(f"メモ {q_sheet(ws.title)}!{row.coordinate}: {short(row._comment.text, 40)}")
    wb.close()
    for (s, k), t in book.names.items():
        if has(t) and "!" not in t or sees(t, s or cell[0]) and k not in ("印刷範囲", "印刷タイトル行", "印刷タイトル列"):
            out.append(f"名前の定義「{k}」: {short(t, 60)}")
    for t in chart_texts(book.path):
        if t.startswith("参照 ") and sees(t[3:], cell[0]):
            out.append(f"グラフが、ここを含む範囲を見ている: {t[3:]}")
        elif t.startswith("参照 ") and (b := parse_ref(t[3:], cell[0])) and sum(inside(c, b) for c in copies) >= 2:
            out.append(f"グラフが、同じ一覧の写しを見ている: {t[3:]}")
        elif not t.startswith("参照 ") and (text and len(text) > 1 and text in t or any(re.search(rf"(?<![\d.,]){re.escape(x)}(?![\d])", unicodedata.normalize("NFKC", t)) for x in shown)):
            out.append(f"グラフか図形の文字: 「{short(t, 40)}」")
    return list(dict.fromkeys(out))


def trace(p: Project, book: Book, refs: list[str], page: int, limit: int) -> str:
    """セルを1つ指すと、おかしいときの原因の候補と、変えたいときに直す所を出す。"""
    out: list[str] = []
    vals = p.values(book)[0] or {}
    old_changes: list[tuple[int, str, set[Cell]]] = []      # 版ごとの、変わったセル
    kept = [v for v in p.state["versions"] if v["kind"] != WIP and p.stored(v["n"], p.state["book"]).exists()][-6:]
    for a, b in zip(kept, kept[1:]):
        if a["files"].get(p.state["book"]) != b["files"].get(p.state["book"]):
            old_changes.append((b["n"], b["message"], set(changes(Book(p.book_at(a["n"])), Book(p.book_at(b["n"]))))))
    for ref in refs:
        b = parse_ref(ref, None)
        if not b or b[0] not in book.sheets:
            raise Stop(f"「{ref}」が分からない。シート!セル の形で書く（例: trace 集計!C5）")
        c = b[:3]
        head = f"# {a1(c)}{label(book, c)} = {result_text(plain_result(vals.get(c)) if c in book.formulas else book.cells.get(c, ''))}"
        out.append(head + (f"  （{short(book.formulas[c], 80)}）" if c in book.formulas else ""))
        if c in book.formulas:
            way_ = sources(book, c)
            deep = lambda x: 1 + deep(way_[x]) if way_[x] else 0
            path_ = lambda x: [x, *path_(way_[x])] if way_[x] else [x]
            when = {x: (n, m) for n, m, cs in old_changes for x in cs if x in way_}
            found = suspects(book, vals, set(way_))
            found = sorted(((n + (12 if x in when else 0), x, why + (f"。版 {when[x][0]}「{short(when[x][1], 20)}」で変わった所" if x in when else "")) for n, x, why in found), key=lambda t: (-t[0], t[1]))
            out.append(f"\n■ この数字がおかしいとき: 見る順（たどったセル {len(way_) - 1} 個、シート {len({x[0] for x in way_})} 枚の中から）")
            shown = 0
            merged = alike_suspects(found)
            for (n, *_), m in list(merged.items())[:12]:
                x, why = m[0]
                line = path_(x) if x in way_ else [x]
                shown += 1
                out.append(f"  {shown}. {a1(x)}{f' ほか {len(m) - 1} か所（{a1(m[-1][0])} まで）' if len(m) > 1 else ''}{label(book, x)}: {why}")
                if len(line) > 1:
                    out.append(f"     つながり: {' → '.join(a1(y) for y in (line if len(line) <= 6 else [*line[:3], line[-2], line[-1]]))}")
            if len(merged) > 12:
                out.append(f"  ほか {len(merged) - 12} 件（疑わしさは低い）")
            if not merged:
                out.append("  形のおかしい所は見つからない。下の「もとの数」が正しいかを見る")
            roots = [x for x in way_ if x not in book.formulas]
            by = collections.defaultdict(list)
            for x in roots:
                by[x[0], x[2]].append(x)
            few_ = [x for (sh, k), m in sorted(by.items()) for x in m if len(m) <= 6 and is_number(book.cells[x])]
            if few_:
                out.append("  設定などの値（これが正しいかは、道具には分からない）: " + "、".join(f"{a1(x)}{label(book, x)} = {result_text(book.cells[x])}" for x in few_[:12]) + (f" ほか {len(few_) - 12}" if len(few_) > 12 else ""))
            out.append("  もとの数（直接入れたもの）: " + "、".join(box_text((s, min(m)[1], k, max(m)[1], k)) + (f"（{h}）" if (h := head_name(book, m[0])) else "") for (s, k), m in sorted(by.items())[:10]) + (f" ほか {len(by) - 10} 列" if len(by) > 10 else ""))
            read_, said = reading(book, way_, vals), rules_written(book)
            if when:
                out.append("  最近この数字に関わる所が変わった版: " + "、".join(f"版 {n}「{short(m, 24)}」（{len(cs & way_.keys())} セル）" for n, m, cs in old_changes if cs & way_.keys()))
            out.append(f"\n■ 通り道の式 {len(read_)} 種類（入口に近い順）。上の候補が違うときは、見出し・下の決まりの文と、式の中身が合っているかを1つずつ読む（引く列、足し引き、割る数、以上と超える、端数のけた、範囲、見るシート）")
            out += read_[:150] + ([f"  ほか {len(read_) - 150} 種類"] if len(read_) > 150 else [])
            if said:
                out += ["\n■ ブックに書いてある決まり", *said]
        dep = book.dependents({c})
        out.append(f"\n■ ここを変えるとき")
        if dep:
            per = collections.Counter(x[0] for x in dep)
            last = sorted(x for x in dep if x not in book.used)[:6]
            out.append(f"  自動で変わる所（直さなくてよい）: 式 {len(dep)} 個（{'、'.join(f'{s} {n}' for s, n in per.most_common(8))}）" + (f"。行き着く先: {'、'.join(a1(x) + label(book, x) for x in last)}" if last else ""))
        else:
            out.append("  ここを見ている式は無い")
        hand = by_hand(p, book, c)
        out.append("  式では付いて来ない所（自分で直すか、そのままでよいかを決める）:" if hand else "  式では付いて来ない所: 見つからない")
        out += [f"  ・{x}" for x in hand[:40]] + ([f"  ・ほか {len(hand) - 40} 件"] if len(hand) > 40 else [])
        out.append("")
    got = pages("\n".join(out).split("\n"), limit)
    if not 1 <= page <= len(got):
        raise Stop(f"{len(got)} ページまで")
    return "\n".join(got[page - 1]) + end(page, len(got), f"同じ命令に --page {page + 1}")



def check(p: Project, book: Book, items: list[Item], removed_ok: str | None = None, easy: bool = False) -> tuple[list[str], list[str], list[str]]:
    """(NG, 未検証, 注意)。easy（done）では、項目ごとの見直しの記録を求めず、壊れたことと、覚えている数字の違いだけで止める。"""
    ng, un, warn = [], [], []
    old = p.base_book

    def some(cells, n=5):
        cells = sorted(cells)
        return "、".join(a1(c) for c in cells[:n]) + (f" ほか{len(cells) - n}" if len(cells) > n else "")
    # 設計書とブックのつながり
    if not items:
        ng.append(f"{SPEC} に設計項目（## R1 題名）が無い")
    for i, n in collections.Counter(i.id for i in items).items():
        if n > 1:
            ng.append(f"{i} が {SPEC} に {n} 回ある")
    for i in items:
        ng += [f"{i.id}: 「- 範囲:」にはセルの範囲だけを書く。読めない「{short(b, 40)}」（例: 集計!B2:B10、'シート 1'!*。説明は「- 内容:」へ）" for b in i.bad]
        if i.words:
            line = input_line(book, i) if any(k == "入力" for k, _ in i.words) else ""
            warn.append(f"{i.id} {i.title}: " + "、".join(f"「- {k}:」の「{short(w, 30)}」" for k, w in i.words[:3]) + " はセルの範囲ではないので、使っていない。説明は「- 内容:」へ移す"
                        + (f"。手入力の数らしい所: 「{line}」" if line else ""))
        if not i.boxes and not i.bad:
            ng.append(f"{i.id}: 「- 範囲:」が無い")
        for b in i.boxes + i.inputs + i.errors_ok:
            if b[0] not in book.sheets:
                ng.append(f"{i.id}: シート「{b[0]}」が無い" + ("。本人が要らないと言ったなら done に --removed-ok \"その言葉\" を付ける" if easy else ""))
            elif b in i.boxes and not book.pick([b]):
                if easy and old.pick([b]) and removed_ok:
                    warn.append(f"{box_text(b)} の中身を全部消した（わざと: {removed_ok}）")
                elif easy and old.pick([b]):
                    ng.append(f"{box_text(b)} の中身が全部消えた。間違いなら戻す。本人が消してよいと言ったなら done に --removed-ok \"その言葉\" を付ける")
                elif not easy or old.pick([b]) or b[0] not in old.sheets:
                    ng.append(f"{i.id}: {box_text(b)} は空（作り忘れか、場所が動いた）")
    free = [c for c in book.formulas if not any(inside(c, b) for i in items for b in i.boxes)]
    for s, n in collections.Counter(c[0] for c in free).items():
        ng.append(f"設計書に無い式: {s} に {n} 個（{some([c for c in free if c[0] == s], 3)}）。項目を足すか範囲を広げる")
    wait = [i for i in items if not i.inputs and re.search(r"^\s*[-*]\s*入力の候補\s*[:：]", i.text, re.M)]
    if wait and not easy:
        warn.append(f"「入力の候補」が決まっていない項目 {len(wait)} 個: {'、'.join(i.id for i in wait)}。日々打ち替えるセルかを本人に聞き、「- 入力:」に変えるか、行を消す")
    ch = changes(p.base_book, book)
    only = text_only(p, book, items, ch)
    for i in review_items(p, items, book):
        if i not in only:
            mine = [c for c in ch if any(inside(c, b) for b in i.boxes)]
            [] if easy else ng.append(f"{i.id} {i.title}: 前に確かめたあと、中身が変わった" + (f"（{some(mine)}）" if mine else "（名前・入力規則・マクロか、受け持つ範囲）")
                      + f"。見てから confirm {i.id} \"何をどう確かめたか\"")
    if only and not easy:
        warn.append(f"設計書の文だけが変わった項目 {len(only)} 個（Excel の中身は前の版のまま）: {'、'.join(i.id for i in only)}。説明が合っていれば、まとめて "
                    f"confirm {' '.join(i.id for i in only)} \"説明が中身と合うのを見た\"")
    for i in items:
        now = item_print(i, book)
        seen = [x.get("source") for x in p.state["confirmed"].get(i.id, []) if x["print"] == now]
        if not easy and seen and source_print(i, items, book) not in seen:
            un.append(f"{i.id} {i.title}: 式は同じだが、もとになる値か式が変わった。「確認」では確かめられない式があるので、数字を見て confirm する")
    if not easy and (below := below_changed_text(p, items, book)):
        warn.append(f"もとになる項目の文章が変わった: {'、'.join(f'{i.id} {i.title}' for i in below)}。説明や決まりが今も合うかを見て confirm する")
    # 前の版にあった「確認」が消えたら止める（消せば点検を通せてしまう）
    try:
        spec = p.stored(next(v["n"] for v in reversed(p.state["versions"]) if v["kind"] != WIP), SPEC).read_text(encoding="utf-8")
    except OSError:
        spec = ""
    now = {t for i in items for t in i.tests}
    for part in re.split(r"^##\s+", spec, flags=re.M)[1:]:
        gone_tests = [t.strip() for t in re.findall(r"^-\s*確認\s*[:：]\s*(.+)$", re.sub(r"<!--.*?-->", "", part, flags=re.S), re.M) if not t.startswith("なし") and t.strip() not in now]
        id_ = part.split()[0]
        item = next((i for i in items if i.id == id_), None)
        if gone_tests and (item is None or not any(not t.startswith("なし") for t in item.tests)):
            text = f"{id_}: 前の版にあった「確認」が無くなり、答えの分かっている値が1つも無い（{short(gone_tests[0], 60)}）"
            if removed_ok:
                warn.insert(0, f"{text}（わざと: {removed_ok}）")
            elif not all(t in p.state.get("moved_tests", []) for t in gone_tests):      # ok --from で場所を移したものは別
                ng.append(f"{text}。戻すか、計算し直した値を書く")
    # 式
    odd: dict[str, list[Cell]] = collections.defaultdict(list)
    strange: dict[str, list[Cell]] = collections.defaultdict(list)
    for c, f in book.formulas.items():
        for o in book.refs(c)[1]:
            odd[o].append(c)
        try:
            used = {v[:-1].rpartition(":")[2].upper() for t, s, v in tokens(f) if (t, s) == ("FUNC", "OPEN")}
        except Exception:
            used = set()
        for name in used & (NEEDS_PREFIX | {"_XLFN." + n for n in NEEDS_XLWS}):
            bare = name.replace("_XLFN.", "")
            odd[f"{bare} に _xlfn.{'_xlws.' if bare in NEEDS_XLWS else ''} が付いていない（Excel で #NAME? になる）"].append(c)
        for name in {n.replace("_XLFN.", "").replace("_XLWS.", "") for n in used} - KNOWN:
            if not re.search(r"\b(?:LET|LAMBDA)\(", f, re.I) and (None, name.lower()) not in book.names:
                strange[name].append(c)
        if f.count("(") != f.count(")") and '"' not in f:
            odd["かっこの数が合わない"].append(c)
        if len(f) > 8192:
            odd["式が長すぎる（8192文字まで）"].append(c)
    started = p.source is None and not p.newborn or any(v["kind"] == "合格" for v in p.state["versions"])      # .py で作り始めたばかりのブックの壊れは、AI が作ったもの

    def had_before(cells: list[Cell], had) -> list[Cell]:
        """前の版にも同じ形の式で同じ壊れがあったものを除く（行を足して番地がずれたものも）。"""
        left = collections.Counter((c[0], pattern(f, c[1], c[2])) for c, f in old.formulas.items() if had(c)) if started else collections.Counter()
        out = []
        for c in cells:
            k = (c[0], pattern(book.formulas[c], c[1], c[2]))
            left[k] -= 1
            if left[k] < 0:
                out.append(c)
        return out

    for o, cells in sorted(odd.items()):
        if o.startswith("追えない"):
            warn.append(f"{o}: {some(cells)}")
            continue
        fresh_ = had_before(cells, lambda c: o in old.refs(c)[1])
        if fresh_:
            ng.append(f"{o}: {some(fresh_)}")
        if len(fresh_) < len(cells):
            warn.append(f"前の版からあるので止めない: {o}: {some([c for c in cells if c not in set(fresh_)])}")
    for name, cells in sorted(strange.items()):
        warn.append(f"Excel の標準に無い関数 {name}（追加機能か、つづりの間違い）。ここでは計算できず、IFERROR で包むと代わりの値になる: {some(cells)}")
    for k in book.rules:
        boxes, bad = book.rule_refs(k)
        was_bad = started and k in old.rules and old.rules[k] == book.rules[k]
        for o in bad:
            (warn if o.startswith("追えない") or was_bad and o in old.rule_refs(k)[1] else ng).append(f"入力規則 {k[0]}!{k[1]}: {o}")
        if book.rules[k].startswith("list") and boxes and not book.pick(boxes):
            (warn if was_bad and not old.pick(old.rule_refs(k)[0]) else ng).append(f"入力規則 {k[0]}!{k[1]}: 候補の範囲 {'、'.join(map(box_text, boxes))} が空")
    if easy and (torn := [x for x in book.bad_tables if p.newborn or x not in old.bad_tables]):
        ng.append(f"テーブル（Ctrl+T の表）の見出しと列名が合っていない: {'、'.join(torn[:3])}。Excel が開くときに修復を求める。見出しは、重ならない文字にする（空や数は使えない）。"
                  f"列を足したなら表の範囲（ws.tables[名前].ref）も直し、先頭に import {MODULE} と書いたコードで保存し直すと、列名がそろう")
    if easy and (torn := repair_forms(book)) and (torn := [x for x in torn if p.newborn or x not in set(repair_forms(old))]):
        ng.append(f"このまま渡すと、Excel が開くときに修復を求める: {'、'.join(torn[:4])}")
    if broken := [k[1] for k, v in book.names.items() if "#REF!" in v]:
        warn.append(f"壊れた名前の定義: {'、'.join(broken[:5])}")
    loops = book.loops()
    fresh = loops
    if loops and (old.iterate or not book.iterate):      # 前からある循環は、見直し済み。行を足して番地がずれても、式の形が同じなら前からあるとみなす
        in_loop = set(old.loops())
        fresh = had_before(loops, in_loop.__contains__)
        if len(fresh) < len(loops) and not book.iterate:
            warn.append(f"前の版からある循環参照なので止めない: {some([c for c in loops if c not in set(fresh)])}")
    new_loop = [f"循環参照: {some(fresh)}"] if fresh else []
    if book.iterate and not old.iterate:      # AI が NG を消すために付けると、うっかり作った循環が隠れる
        new_loop.append("反復計算（循環を許す設定）を新しく有効にしている")
    if new_loop and book.iterate and re.search("反復|循環|収束", removed_ok or ""):
        warn += [f"{x}（わざと: {removed_ok}）" for x in new_loop]
    elif new_loop:
        ng += [x + ('。戻す（本人がよいと言ったときだけ、「反復計算」か「循環」の入ったその言葉を --removed-ok に書く）' if book.iterate else "") for x in new_loop]
    if loops and book.iterate:
        warn.append(f"循環参照がある（反復計算が有効）。値が落ち着くかを Excel で確かめる: {some(loops)}")
    if not loops and any("OFFSET(" in f or "INDEX(" in f for f in book.formulas.values()) and (maybe := book.loops(sure=False)):
        warn.append(f"OFFSET・INDEX が自分を含む範囲を指している（循環でないかを Excel で確かめる）: {some(maybe)}")
    odd_one = odd_ones(book)
    if odd_one:
        warn.append(f"上下と違う式か、式の列に直接入れた数値: {some(odd_one)}")
    # 前の合格版と比べて失われたもの
    ch = changes(old, book)
    if gone_s := {s for s in old.sheets if s not in book.sheets}:      # シート名を変えたか消したのに、グラフが前の名前のまま
        with zipfile.ZipFile(p.book_path) as z:
            for s, names_ in charts_of(z).items():
                hit = sorted({x[0] for n in names_ for m in CHART_F.finditer(z.read(n)) if (x := parse_ref(html.unescape(m[2].decode("utf-8", "replace")), None)) and x[0] in gone_s})
                if hit:
                    ng.append(f"{s} のグラフが、もう無いシート「{'」「'.join(hit)}」を見ている。シート名を変えたなら、グラフの参照も新しい名前に直す")
    before, after = parts(p.look_base()), parts(p.book_path)
    gone_rules = [x for x in extra_rules(p.look_base()) if x not in extra_rules(p.book_path)] if after["条件付き書式"] < before["条件付き書式"] or b"x14:cfRule" in b"".join(sheets_of(p.look_base())) else []
    if gone_rules and after["条件付き書式"] >= before["条件付き書式"]:      # ほかの規則を足したので、数では分からない
        after["条件付き書式"] = before["条件付き書式"] - len(gone_rules)
    lost = [f"{k} {before[k]}→{after[k]}" + (f"（{'、'.join(gone_rules[:5])}。ここでは残せない。無くなるか、見た目が変わってよいかを本人に聞く）" if k == "条件付き書式" and gone_rules else CANNOT_KEEP.get(k, "") or (CANNOT_KEEP["埋め込んだ書類"] if k.startswith("そのほかの部品") else "")) for k in before if after[k] < before[k]]
    gone = moves(old, book, ch)
    if gone:
        steps = collections.Counter((c[0], d[1] - c[1], d[2] - c[2]) for c, d in gone.items())
        warn.append("場所が移っただけのセル: " + "、".join(f"{s} {n} 個（{f'{abs(r)} 行{chr(19979) if r > 0 else chr(19978)}' if r else f'{abs(k)} 列{chr(21491) if k > 0 else chr(24038)}'}へ）"
                                              for (s, r, k), n in steps.most_common(4)))
    shift = shifted_values(old, book, ch)
    doubts: list[tuple[list[Cell], str]] = []      # 間違いとは決められないので、本人に聞くこと（セル, 文）
    def fresh(c: Cell) -> bool:
        """前の版で同じ番地にあった式は、範囲を直して別の所へ移っている（ここにあるのは、足した行や列の式）。"""
        d = went_to(old, book, c)[0]
        return c in old.formulas and d not in (None, c) and d in book.formulas and book.formulas[d] != old.formulas[c]

    if cut := [c for c in cut_off(old, book, ch, shift) if not fresh(c) and (c not in old.formulas or set(book.refs(c)[0]) == set(old.refs(c)[0]))]:
        for box, m in groups(cut):
            seen_ = next((q[0] for q in book.refs(m[0])[0] if q[0] in shift), next(iter(shift)))
            a, b, k = shift[seen_]
            doubts.append((m, f"{seen_} の {a}〜{b} 行が {abs(k)} 行{'下' if k > 0 else '上'}へずれたが、{box_text(box)} の式が見る範囲は元のまま。行が外れていないか"))
    if easy:
        unseen = [d for c in old.used for t in [shift.get(c[0])] if t and t[0] <= c[1] <= t[1] and (d := (c[0], c[1] + t[2], c[2])) in book.cells and d not in book.used]
        if unseen:
            doubts.append((sorted(unseen), f"行がずれて、どの式も見なくなった値がある: {some(unseen)}。計算から漏れていないか"))
        new_only = [c for c, (a, b) in ch.items() if a is None and isinstance(b, (int, float)) and not isinstance(b, bool) and c not in book.used and (c[0], c[1] - 1, c[2]) in book.used and c not in unseen]
        if new_only:
            warn.append(f"足した値を、どの式も見ていない: {some(new_only)}。計算の行を足し忘れていないかを見る")
    here_ = came_from(old, book, {c[0] for c in gone})
    if behind := {c: x for c, x in left_behind(old, book, ch, gone).items() if here_.get(c, c) == c}:
        text = f"中身が移ったのに、元の場所を見たままの式 {len(behind)} 個: " + "、".join(f"{a1(c)}（{a1(x)} は {a1(gone[x])} へ移った）" for c, x in sorted(behind.items())[:4])
        if easy:
            doubts.append((sorted(behind), text + "。見る場所を直さなくてよいか"))
        else:
            (warn if removed_ok else ng).append(text + (f"（わざと: {removed_ok}）" if removed_ok else "。参照を移った先へ直す"))
    if easy:
        doubts += [(m, t) for m, t in other_row(old, book, ch) if m[0] not in behind] + new_sheets(old, book)
        slid_from = came_from(old, book, {c[0] for c in ch})
        slid_sheets = {c[0] for c in slid_from}

        def before_(c: Cell):
            """そのセルの前の中身（行や列がずれたときは、ずれる前の場所のもの。足した行なら無い）。"""
            return old.cells.get(slid_from[c]) if c in slid_from else None if c[0] in slid_sheets else old.cells.get(c)

        def over(c: Cell):
            """すぐ上の、今回は変えていない値。"""
            for r in range(c[1] - 1, max(0, c[1] - 60), -1):
                x = (c[0], r, c[2])
                if x not in book.cells and not any((c[0], r, k) in book.cells for k in range(max(1, c[2] - 8), c[2] + 9)):
                    return None
                if x in book.cells and (before_(x) == book.cells[x] or not isinstance(book.cells[x], str)):
                    return book.cells[x]
            return None
        above = {c: over(c) for c in ch if isinstance(book.cells.get(c), str) and c not in book.formulas}
        number = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
        plain = lambda t: number(as_value(t)) and not re.fullmatch(r"0\d+", t)
        unit = lambda t: number(as_value(re.sub(r"[¥￥$\\円個枚件人台本回日時間分名点歳kKgG\s]", "", t).replace("△", "-").replace("▲", "-").replace("−", "-"))) and not re.fullmatch(r"0\d+", t)
        wrong = []
        for c, v in above.items():
            if c in slid_from and old.cells.get(slid_from[c]) == book.cells[c]:
                continue      # 行や列ごとずれて来ただけ
            text, was_ = str(book.cells[c]).strip(), before_(c)
            if re.fullmatch(r"\d\d:\d\d:\d\d(?:\.\d+)?|\d{4}-\d\d-\d\dT[\d:.]+", text):      # 時刻や日付として入っている
                continue
            if isinstance(v, str) and CLOCK.fullmatch(v) and re.fullmatch(r"\d{1,2}[:：]\d\d", text):      # 上は時刻なのに、文字で入れた（時刻や経過時間の値なら、秒まで付く）
                wrong.append(c)
                continue
            if isinstance(was_, str) and not formula_of(was_) and not re.match(r"\d{4}-\d\d-\d\d|\d\d:\d\d:\d\d", was_) and (unit(was_.strip()) or not unit(text)):
                continue      # 前から文字の欄（「60日」→「30日」など）
            if isinstance(v, str) and re.match(r"\d{4}-\d\d-\d\d", v) and (as_time(text) and "/" in text or re.fullmatch(r"\d{1,2}/\d{1,2}|(?:\d{4}年)?\d{1,2}月\d{1,2}日", text)) or number(v) and plain(text):
                wrong.append(c)
            elif any(before_(x) is None or old.cells.get(x) != book.cells.get(x) for x in named_at(old, c[0], str(book.cells[c]))):
                continue      # 見出しなどが、表ごと動いて来ただけ
            elif number(v) and re.search(r"\d", text) and not re.fullmatch(r"0\d+", text):
                if unit(text) and (number(was_) or number(book.cells.get((c[0], c[1] - 2, c[2])))):      # 数だった所か、数が2つ以上続く列
                    wrong.append(c)
                else:
                    doubts.append(([c], f"数の並ぶ列に、文字 {a1(c)}「{short(text, 20)}」が入っている。合計などには入らない。このままでよいか"))
        if plain_now := [c for c in sorted(old.rich - book.rich) if old.cells.get(c) == book.cells.get(c)]:
            warn.append(f"文字の一部だけに付いた色や太字が消えた: {some(plain_now)}。{KEEP.format(stem=MODULE)}")
        if wrong:
            ng.append(f"数や日付が、文字として入っている: {some(wrong)}（例: {short(book.cells[wrong[0]], 20)}）。合計などに入らないので、数か日付で入れ直す（「円」などは表示形式で付ける）")
        if bad_size := [c for c in book.formulas if c in ch and uneven(book, c)]:
            ng.append(f"SUMIFS などで、範囲の大きさがそろっていない: {some(bad_size)}。Excel ではエラーになる（IFERROR で隠れる）。同じ行数にそろえる")
        for text in reversed(links_off(old, book) + lost_rows(old, book, ch) + odd_changes(old, book, ch, gone) + looks_changed(old, book, ch) + old_rows_left(old, book) + bare_copies(old, book) + pivots_behind(book, ch)):
            warn.insert(0, text)
        slipped, grown = not_followed(old, book, ch)
        doubts += slipped
        if grown:
            warn.insert(0, f"足した行や列に、範囲が届いていない: {'、'.join(grown[:5])}。広げて、もう一度 done（わざとなら、そのままでよい）")
    by: dict[tuple, list[Cell]] = collections.defaultdict(list)
    for c, (b, x) in just_outside(old, book, ch, gone, shift).items():
        if c not in cut and not any(c in m for m, _ in doubts):
            by[b, x, c[0]].append(c)
    for (b, x, _), m in by.items():
        doubts.append((sorted(m), f"{some(m, 3)} が見ているのは {box_text(b)} までで、続きに足された {a1(x)}（{short(book.cells[x], 20)}）は入っていない。入れなくてよいか"))
    fine = p.state.get("fine", [])

    def ask(m: list[Cell], text: str) -> None:
        key = cell_name(m[0])
        if easy and [key, text] not in fine:
            ng.append(f"{text}。直し忘れなら直して、もう一度 done。このままで正しければ ok {key}")
            p.asked.append({"cell": key, "about": text, "text": ng[-1]})
        else:
            warn.append(text + ("（このままでよいと確かめた）" if [key, text] in fine else ""))
    if easy:
        doubts += slid_off(old, book, gone) + new_kinds(old, book, ch) + left_column(old, book, ch) + stops_short(old, book, ch, gone) + left_empty(old, book, ch) + moved_columns(old, book, ch) + (out_of_order(old, book, ch) if len(ch) <= 5000 else [])
        if big := [c for c, (a, b) in ch.items() if "%" in book.formats.get(c, "") and isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(b) > 1 >= abs(a)]:
            doubts.append((big, f"{a1(big[0])} は % の書式で、{book.cells[big[0]]:g} は {book.cells[big[0]] * 100:g}% の意味になる。{book.cells[big[0]]:g}% のつもりなら {book.cells[big[0]] / 100:g} にする"))
        if (n := p.state.get("old_book")) and ch:
            stale = [c for c, (_, b) in ch.items() if Book_cells(p, n).get(c) == b]
            what = f"そのあとの直し {len(stale)} セルが消えている: {some(stale)}" if stale else "そのあとに直した見た目（色・列幅・表示形式など）が消えているかもしれない"
            doubts.append((stale or [min(ch)], f"直し始める前のブックが版 {n} のものだったので、{what}。消えてよいか（消えてはいけないなら restore {next(v['n'] for v in reversed(p.state['versions']) if v['kind'] != WIP)} で最新に戻してから直す）"))
    for m, text in doubts:
        ask(m, text)
    bad_text = none_added(p.base(), p.book_path)
    if bad_text:
        ng.append(f"グラフの空の文字 {bad_text} か所が「None」に変わった（openpyxl で保存すると起きる）。python {Path(__file__).name} fix で直す")
    texts = [chart_texts(x) for x in (p.base(), p.book_path)]
    less, more = [(texts[k] - texts[1 - k]) for k in (0, 1)]
    if not bad_text and (less or more):
        warn.append("グラフ・図形の文字か参照が変わった: " + "、".join([f"無くなった「{short(t, 40)}」" for t in list(less)[:4]] + [f"増えた「{short(t, 40)}」" for t in list(more)[:4]]))
    typed = [c for c, (_, b) in ch.items() if isinstance(b, (int, float)) and not isinstance(b, bool) and c not in book.formulas and c not in old.cells or c in old.formulas and c in book.cells and c not in book.formulas]
    if easy and (typed := [c for c in typed if in_column(book, c) and isinstance(book.cells[c], (int, float))]):
        warn.insert(0, "式の並ぶ列に、数が直接入っている: " + "、".join(f"{a1(c)}{label(book, c)} {result_text(book.cells[c])}" for c in typed[:4]) + (f" ほか {len(typed) - 4}" if len(typed) > 4 else "") + "。わざとかを見る")
    slid = row_steps(old, book, ch)
    touched_ = {x[0] for x in ch}
    shape_now = collections.Counter((c[0], pattern(f, c[1], c[2])) for c, f in book.formulas.items() if c[0] in touched_)
    in_row: dict[tuple, list[Cell]] = collections.defaultdict(list)
    for c in old.cells:
        if c[0] in touched_:
            in_row[c[:2]].append(c)

    @functools.lru_cache(maxsize=None)
    def rest(sheet: str, row: int) -> tuple[int, int]:
        mine = in_row[sheet, row]
        return sum(old.cells[c] == book.cells.get(c) for c in mine), len(mine)

    def stays(c: Cell) -> bool:
        """同じ行のほかのセルの半分より多くが、前のまま。行は動いていない。"""
        same, n = rest(c[0], c[1])
        return same * 2 > n - 1

    went = {c for c in ch if c in old.formulas and c not in book.formulas and (d := went_to(old, book, c)[0]) and d != c and d in book.formulas and (d[1] == c[1] or not stays(c))}      # 行や列ごと移った
    by_shape: dict[tuple, list[Cell]] = collections.defaultdict(list)
    for c, f in old.formulas.items():
        if c in ch and c not in book.cells and c[0] in book.sheets and c not in went:
            by_shape[c[0], pattern(f, c[1], c[2])].append(c)
    elsewhere = {pattern(f, c[1], c[2]) for c, f in book.formulas.items() if c[0] not in old.sheets}      # 足したシートへ移したもの
    if wiped := [c for k, m in by_shape.items() if len(m) >= 3 and not shape_now[k] and k[1] not in elsewhere for c in m]:
        lost.append(f"丸ごと消えた式 {len(wiped)} 個（{some(wiped, 3)}）")
    flat = [c for c in ch if c in old.formulas and c in book.cells and c not in book.formulas and c not in gone and c not in went
            and not any((d := (c[0], c[1] + k, c[2])) in book.formulas and pattern(book.formulas[d], d[1], d[2]) == pattern(old.formulas[c], c[1], c[2]) for k in slid.get(c[0], []))]
    if flat:
        lost.append(f"値に変わった式 {len(flat)} 個（{some(flat, 3)}）")
    if dropped := lost_under(old, book, gone):
        lost.append(f"結合の下に隠れていた値 {len(dropped)} 個（{some(dropped, 3)}。見えないが式からは使われる。{KEEP_UNDER.format(stem=MODULE)}）")
    lost += [f"{what}（{some(cells, 3)}。{how.format(stem=MODULE)}）" for what, cells, how in lost_marks(old, book)]
    # 消えたのか、わざと消したのかは、後から見ても分からない。NG にはせず知らせる
    if old.blanks and not book.blanks and (seen := seen_blanks(book, old.blanks)[0]):
        warn.append(f'空の文字（""）が入ったセル {len(old.blanks)} 個が、1つも無くなった（{some(seen, 3)}。COUNTA や = で見ている式の結果が変わる）。わざとでなければ戻す。{KEEP.format(stem=MODULE)}')
    if len(book.under) > len(old.under):
        warn.append(f"結合の下に隠れた値が増えた {len(old.under)}→{len(book.under)}（見えないが式からは使われる）: {some([c for c in book.under if c not in old.under] or book.under, 3)}")
    if lost and not p.newborn:
        text = "前の合格版から失われたもの: " + "、".join(lost)
        if removed_ok:
            warn.insert(0, f"{text}（わざと: {removed_ok}）")
        else:
            ng.append(f'{text}。戻す（本人がよいと言ったときだけ --removed-ok "その言葉"）')
    if stray := [c for c in ch if not any(inside(c, b) for i in items for b in i.boxes)]:
        warn.append(f"設計書のどの項目にも入っていないセルが変わった: {some(stray)}")
    owned = [item_owns(i, b) for i in items for b in (old, book)]
    left = [f"名前 {k[1]}" for k in old.names.keys() | book.names.keys()
            if old.names.get(k) != book.names.get(k) and not any(k in o[1] for o in owned)]
    left += [f"入力規則 {k[0]}!{k[1]}" for k in old.rules.keys() | book.rules.keys()
             if old.rules.get(k) != book.rules.get(k) and not any(k in o[2] for o in owned)]
    if left:
        warn.append(f"設計書のどの項目にも関わらない名前・入力規則が変わった: {'、'.join(sorted(left)[:8])}")
    # マクロ（読んで照合するだけ。実行はできない）
    files, told = {x.name for x in p.root.glob("vba_*.txt")}, {n for i in items for n in i.macros}
    ng += [f"{n} が {SPEC} のどの項目にも無い（「- マクロ: {n}」を書く）" for n in sorted(files - told)]
    ng += [f"{SPEC} にある {n} がフォルダに無い" for n in sorted(told - files)]
    if after["マクロ"]:
        ng.append(f"{p.state['book']} にマクロが入っている。この環境では残せないので、vba_名前.txt に書き出して .xlsx にする")
    for n in sorted(files):
        if "貼る場所" not in vba_text(p.root / n).lstrip().split("\n")[0]:
            warn.append(f"{n}: 1行目に「' 貼る場所: 標準モジュール」などが無い（本人がどこへ貼るか分からない）")
        code = "\n".join(line for line in vba_text(p.root / n).splitlines() if not line.lstrip().startswith("'"))
        made = {x.lower() for x in re.findall(r'\.Name\s*=\s*"([^"]+)"', code)}      # マクロが自分で作るシート
        have = {x.lower() for x in book.sheets} | made
        for x in sorted(set(re.findall(r'\b(?:Work)?sheets\(\s*"([^"]+)"\s*\)', code, re.I))):
            if x.lower() not in have:
                ng.append(f"{n}: 無いシート: {x}")
        known = {k[1] for k in book.names} | set(book.tables)
        for x in sorted(set(RANGE_CALL.findall(code))):
            if not all(parse_ref(y, "x") for y in x.split(",")) and x.lower() not in known:
                warn.append(f"{n}: Range(\"{x}\") の名前がブックに無い")
    if files:
        warn.append(f"マクロ {len(files)} 本はここでは実行していない。動くかどうかは本人が Excel で確かめる")
    # 計算結果
    tests, vals = [(i, t) for i in items for t in i.tests if not t.startswith("なし")], None
    if book.formulas or tests:
        vals, how = p.values(book)
        p.vals = vals
        if vals is None:
            un.append(f"計算結果と「確認」{len(tests)} 件: {how}")
        else:
            blind = unknown_to_office(book) if "LibreOffice" in how else set()
            if easy and "LibreOffice" in how and any(isinstance(vals.get(c), str) and vals[c] in ERRORS for c in book.formulas) and (prior_ := p.before()[0]):
                near_ = {*ch, *book.dependents(set(ch))}      # 直しの影響を受けない式は、前にエラーでなければ、前の値のまま（Excel の追加機能の関数など、ここでだけエラーになる）
                odd_ = [c for c in book.formulas if c not in near_ and c in old.formulas and isinstance(vals.get(c), str) and vals[c] in ERRORS and c in prior_ and prior_[c] not in ERRORS and prior_[c] is not None]
                if odd_:
                    vals.update({c: prior_[c] for c in odd_})
                    warn.append(f"ここではエラーになるが、直しの影響を受けない式 {len(odd_)} 個は、前の値のままとした: {some(odd_)}")
            hot = blind & {*ch, *book.dependents(set(ch))} if easy else blind
            if blind and not hot:
                if easy and (prior_ := p.before()[0]):      # ここでは計算できない式は、前の版の値のまま
                    vals.update({c: prior_[c] for c in blind if c in prior_})
                warn.append(f"LibreOffice が計算できない関数を使う式と、その影響先 {len(blind)} 個は、前の版のままなので計算していない: {some(blind)}")
            if hot:
                un.append(f"LibreOffice が計算できない関数か、引用符の付いたシートをまたぐ範囲（'1月:3月'!A1）を使う式と、その影響先 {len(blind)} 個: {some(blind)}。INDEX+MATCH や SUMIFS、シートごとの足し算などに書き換えるか、"
                          "本人が Excel で開いて上書き保存してから、もう一度 done（check）を動かす")
            users = seen_blanks(book, book.blanks)[1] if "LibreOffice" in how else []
            if users:
                warn.append(f'空の文字（""）が入ったセルを見ている式 {len(users)} 個: {some(users, 3)}。LibreOffice は空のセルとして計算するので、COUNTA などは Excel と違うことがある。'
                            "違っても式や「確認」を直さず、本人が Excel で見る")
            touched = {*ch, *book.dependents(set(ch))} if easy else set()
            words = collections.Counter(c[0] for c, (a, b) in ch.items() if isinstance(a, str) and isinstance(b, str) and c not in book.formulas)

            used_ = old.used | book.used

            def note(c: Cell) -> bool:
                """どの式も見ていない、名前でも見出しでもない説明の文字か。"""
                a, b = old.cells.get(c), book.cells.get(c)
                return (c not in used_ and c not in old.formulas and c not in book.formulas and all(x is None or isinstance(x, str) and not countable(x) for x in (a, b))
                        and bool(head_name(book, c)) and bool(row_name(book, c)) and not any(text_at(b_, c) and head_name(b_, (c[0], c[1] + 1, c[2])) and is_number(b_.cells.get((c[0], c[1] + 1, c[2]))) for b_ in (old, book)))

            def edited(c: Cell) -> bool:
                """直接入れたセルが、同じ番地で、同じ種類の別の値になっただけか（数→数、時刻→時刻、「未着手」→「完了」のように列にもうある言葉）。"""
                a, b = old.cells.get(c), book.cells.get(c)
                if formula_of(a) or formula_of(b) or a == b:
                    return True
                if isinstance(a, str) and isinstance(b, str) and a and b and not countable(a) and not countable(b) and c not in used_:      # 宛名や品名を書き換えただけ
                    return True
                if countable(a) and countable(b) or all(isinstance(x, str) and re.match(r"(?:\d+ days?, )?\d+:\d\d:\d\d", x) for x in (a, b)):
                    return isinstance(a, str) == isinstance(b, str)
                return isinstance(a, str) and isinstance(b, str) and words[c[0]] <= 3 and any(v == b and k[0] == c[0] and k[2] == c[2] for k, v in old.cells.items())
            plain_only = {x for x in {c[0] for c in ch} if all(edited(c) or note(c) for c in ch if c[0] == x)}
            at_now = {t: where_now(p, book, gone, t) for _, t in tests if read_test(t)} if easy else {}

            def taken(t: str) -> bool:
                """今の場所とみなした所に、動いていない別の覚えた数字がある。"""
                at = base_of(p, t)[0]
                return at_now[t] != at and any(u != t and at_now[u] == at_now[t] and base_of(p, u)[0] == at_now[u] and not went_to(old, book, at_now[u])[1] for u in at_now)

            def same_value(parsed) -> str:
                """移り先の候補。"""
                prior = as_value(parsed[2])
                hit = [c for c in sorted(book.formulas) if isinstance(v := plain_result(vals.get(c)), (int, float)) and isinstance(prior, (int, float)) and prior and abs(v - prior) <= 1e-9 * abs(prior) and c not in at_now.values()]
                return f"（前と同じ値の式: {'、'.join(cell_name(c) + label(book, c) for c in hit[:3])}）" if hit else ""
            for i, t in tests:
                parsed = read_test(t)
                if easy and parsed and base_of(p, t)[1] and (went_to(old, book, base_of(p, t)[0])[1] or taken(t)):
                    was_at = base_of(p, t)[0]
                    if covers(removed_ok, old, book, was_at):
                        p.rewrite.append((i.id, t, ""))
                        warn.insert(0, f"覚えている数字 {a1(was_at)}{label(old, was_at)} は無くなったので、忘れる（わざと: {removed_ok}）")
                    else:
                        ng.append(f"覚えている数字 {a1(was_at)}{label(old, was_at)} が無くなった（同じ番地には、いま別の数字{label(book, was_at)}がある）。間違いなら直す。"
                                  f"別の場所へ移したなら ok 新しい場所 --from {cell_name(was_at)}"
                                  + same_value(parsed) + f"。もう要らないと本人が言ったなら done に --removed-ok \"{a1(was_at)} はもう要らない\" を付ける（ほかの了承と一緒のときも、この番地を入れる）")
                    continue
                if easy and parsed and (to := where_now(p, book, gone, t)) and to != parsed[0][:3]:      # 行を足して場所が移ったときは、移った先の数字で比べる
                    new = t.replace(re.split(r"\s*(?:<=|>=|<>|[=<>])", t)[0], cell_name(to), 1)
                    parsed = read_test(new)
                    if run_test(new, vals, book) is None:
                        p.rewrite.append((i.id, t, new))
                        continue
                else:
                    new = t
                if easy and parsed and parsed[0][:3] in blind and parsed[0][:3] not in touched:
                    continue      # 前の版のままで、LibreOffice が計算できないだけ
                if parsed and any(b and b[:3] in blind for b in (parsed[0], parse_ref(parsed[2], None))):
                    un.append(f"{i.id} の確認「{t}」: LibreOffice では計算できない")
                elif why := run_test(new, vals, book):
                    cell = parsed and parsed[0]
                    if cell and users and not set(users).isdisjoint([cell[:3], *book.upstream([cell[:3]])]):
                        un.append(f"{i.id} の確認「{t}」: {why}（{how}）。空の文字が入ったセルを見ているので、Excel では合うかもしれない。式や「確認」を直さず、"
                                  "本人が Excel で開いて上書き保存してから、もう一度 done（check）を動かす")
                        continue
                    if easy and parsed and parsed[1] == "=":
                        mine, was_at = cell[:3], base_of(p, t)[0]
                        near = {c for c in {mine, *book.upstream([mine]), *old.upstream([was_at])} if c in ch}
                        names_ = {k for k in old.names.keys() | book.names.keys() if old.names.get(k) != book.names.get(k) and not longer(old.names.get(k), book.names.get(k), ch) and not slid_name(old, book, k)}
                        result = plain_result(vals.get(mine))
                        other = renamed(old, book, was_at, mine)
                        prior = as_value(parsed[2]) if countable(result) else None
                        twins = len(named_at(book, mine[0], row_name(book, mine))) > 1 and result != prior and [
                            c for c in book.formulas if c != mine and c[0] == mine[0] and c[2] == mine[2] and row_name(book, c) == row_name(book, mine)
                            and isinstance(v := plain_result(vals.get(c)), (int, float)) and isinstance(prior, (int, float)) and prior and abs(v - prior) <= 1e-9 * abs(prior)]
                        other = other or bool(twins)
                        swapped = mine[0] not in old.sheets and replaced_sheet(old, book, mine[0])
                        calm = not swapped and (isinstance(result, str) or not isinstance(prior, (int, float)) or not prior or 0.1001 < result / prior < 9.99) and not any(
                            x in book.formulas and book.refs(x)[1] for x in [mine, *book.upstream([mine])])      # 桁が変わった、INDIRECT などで追えないときは、必ず聞く
                        if (calm and near and not names_ and not other and not unsure(old, book, was_at) and new == t and not any(formula_of(ch[c][0]) or formula_of(ch[c][1]) for c in near) and {c[0] for c in near} <= plain_only
                                and not {c[0] for c in near} & shift.keys() and countable(result)):
                            p.rewrite.append((i.id, t, answer(mine, result)))      # 式は同じで、もとの数だけが変わった
                            continue
                        why = (f"シート「{renamed_sheets(old, book)[mine[0]]}」が無くなり「{mine[0]}」が増えた。前の数字は「{renamed_sheets(old, book)[mine[0]]}」のもので、ok と答えると「{mine[0]}」の数字として覚え直す" if swapped else "式を変えた影響" if any(formula_of(ch[c][0]) or formula_of(ch[c][1]) for c in near) or names_ else
                               "式は変えていないが、もとの値が変わって、符号か桁が変わった" if near and not calm and new == t and {c[0] for c in near} <= plain_only else
                               "行や値が増えた・消えた・文字になった影響。式の範囲から外れた行が無いかも見る" if near else "式は変わっていない。日付か、たどれない参照（INDIRECT など）の影響")
                        at = a1(was_at) + (f"（今は {a1(mine)}）" if mine != was_at else "")
                        if not countable(result) and not (parsed[2].startswith('"') and not countable(parsed[2].strip('"')) and result not in ERRORS and result != ""):
                            if covers(removed_ok, old, book, was_at):
                                p.rewrite.append((i.id, t, ""))
                                warn.insert(0, f"覚えている数字 {at} は無くなったので、忘れる（わざと: {removed_ok}）")
                            else:
                                ng.append(f"覚えている数字 {at}{label(book, mine)} が無くなったか、数字でなくなった（{short(parsed[2], 30)} → {result_text(result)}）。間違いなら直す。"
                                          f"別の場所へ移したなら ok 新しい場所 --from {cell_name(was_at)}{same_value(parsed)}。もう要らないと本人が言ったなら done に --removed-ok \"{a1(was_at)} はもう要らない\" を付ける（ほかの了承と一緒のときも、この番地を入れる）")
                            continue
                        if calm and len(ng) == len(p.asked) and not any(x["about"] for x in p.asked) and not names_ and not other and not unsure(old, book, was_at) and routine(old, book, (near if was_at in book.cells else near - {was_at}) | {mine}, gone, ch):
                            p.rewrite.append((i.id, t, answer(mine, result)))      # 行を足して範囲を伸ばしただけ
                            continue
                        ng.append(f"覚えている数字が変わった: {at}{label(book, mine)} {short(parsed[2], 30)} → {result_text(result)}。{why}。"
                                  + (moved_away(old, book, vals, was_at, mine, prior) if other else "") +
                                  f"狙いどおりなら、この前後を本人に見せて「合っている」と言われてから ok {cell_name(mine)}。違えば直す")
                        p.asked.append({"cell": cell_name(mine), "about": "", "text": ng[-1], "was": cell_name(was_at)})
                        continue
                    up = {c for c in book.upstream([cell[:3]]) if c in ch} if cell else set()
                    only = up and cell[:3] not in ch and all(any(inside(c, b) for x in items for b in x.inputs) for c in up)
                    ng.append(f"{i.id} の確認が合わない「{t}」: {why}（{how}）" + ("。前の合格版から変わったのは「入力」の値だけ。"
                              "ブックの結果を写さず、新しい入力から計算し直した値に書き換え、過程を confirm に書く" if only else ""))
            bad = [c for c in book.formulas if c not in blind and isinstance(vals.get(c), str) and vals[c] in ERRORS]
            if "LibreOffice" in how and (days := [c for c, f in book.formulas.items() if re.search(r'TEXT\(.*"[^"]*(aaa|ddd)', f, re.I)]):
                warn.append(f"曜日の文字は LibreOffice と Excel で違うことがある（日本語の曜日が英語になる）: {some(days)}")
            fine = [c for c in bad if any(inside(c, b) for i in items for b in i.errors_ok)]
            mine = p.source is None and not p.newborn or any(v["kind"] == "合格" for v in p.state["versions"])      # .py で作り始めたばかりのブックのエラーは、AI が作ったもの
            if mine and set(bad) - set(fine) and (before := p.before()[0]):
                back = {d: c for c, d in gone.items()}
                was = [c for c in set(bad) - set(fine) if before.get(back.get(c, c)) == vals[c]]
                if was:
                    kinds = "、".join(f"{k} {n}" for k, n in collections.Counter(vals[c] for c in was).items())
                    warn.append(f"前の版から同じエラー値のままの式 {len(was)} 個（{kinds}）: {some(was)}。新しく出たものではないので止めない")
                    bad = [c for c in bad if c not in set(was)]
            odd_names = {c for cells in strange.values() for c in cells}
            if len(bad) > len(fine) and "LibreOffice" in how and odd_names and set(bad) - set(fine) <= odd_names | set(book.dependents(odd_names)):
                un.append(f"Excel の追加機能と見える関数の式と、その影響先 {len(bad) - len(fine)} 個: {some(set(bad) - set(fine))}")
            elif len(bad) > len(fine):
                ng.append(f"新しく出たエラー値の式 {len(bad) - len(fine)} 個（{how}）: {some(set(bad) - set(fine))}。"
                          f"出てよい場所なら {SPEC} に「- エラー可: 範囲」を書く。Excel の追加機能の関数など、ここでだけ出るエラーなら、本人に Excel で開いて上書き保存してもらい、そのブックでもう一度 done")
            if fine:
                warn.append(f"「エラー可」の範囲のエラー値 {len(fine)} 個")
    if easy and vals is not None and p.before()[0]:
        was_ = p.before()[0]
        zero = [c for c in ch if c in book.formulas and "IFERROR(" in book.formulas[c].upper() and isinstance(was_.get(c), (int, float)) and was_[c] and vals.get(c) in (0, "", None)]
        if zero:
            ask(zero, f"式を変えたら、値が 0 か空になった: {some(zero)}（前は {result_text(was_[zero[0]])}）。IFERROR がエラーを隠していないか")
    lost_names = {k for k in old.names.keys() | book.names.keys() if old.names.get(k) != book.names.get(k)}
    lost_rules = {k for k in old.rules.keys() | book.rules.keys() if old.rules.get(k) != book.rules.get(k)}
    shifted = set(moved_results(p, book, vals)) if vals is not None else set()
    still, plain_no = [], []
    for i in items:
        if not any(inside(c, b) for c in book.formulas for b in i.boxes):
            continue
        no = [t for t in i.tests if t.startswith("なし")]
        # もとからあるブックで、式も値も結果も前の版のままの項目には、答えを求めない（求めると、見ていない所に「なし」と書かせてしまう）
        touched = (p.source is not None or vals is None or any(inside(c, b) for c in [*ch, *shifted] for b in i.boxes)
                   or any(lost_names & o[1].keys() or lost_rules & o[2].keys() for o in (item_owns(i, old), item_owns(i, book))))
        if i.tests and len(no) < len(i.tests) and not any(c in book.formulas and any(inside(c, b) for b in i.boxes) for c in test_cells(i)):
            (warn if easy else un).append(f"{i.id} {i.title}: 「確認」が、この項目の式を確かめていない（範囲の中の、式のセルを書く）")
        elif no and any(not re.match(r"なし\s*[（(].*\S.*[）)]", t) for t in no):
            [] if easy else un.append(f"{i.id} {i.title}: 答えの分かっている値が無い（「確認: なし」には理由を書く。例「- 確認: なし（理由）」）")
        elif not i.tests and touched:
            [] if easy else un.append(f"{i.id} {i.title}: 答えの分かっている値が無い（「- 確認: シート!セル = 値」を書く。確かめようが無ければ「- 確認: なし（理由）」）")
        elif not i.tests:
            still.append(i)
        elif len(no) == len(i.tests):
            plain_no.append(i)
    if still and not easy:
        warn.append(f"前の版から変わっていない項目 {len(still)} 個は、計算の正しさを確かめていない: {'、'.join(i.id for i in still)}")
    if plain_no and not easy:
        warn.append(f"「確認: なし」の項目 {len(plain_no)} 個は、計算の正しさを確かめていない: " + "、".join(f"{i.id} {i.title}" for i in plain_no))
    return ng, un, warn


def report(ng: list[str], un: list[str], warn: list[str]) -> int:
    for mark, rows in (("NG", ng), ("未検証", un), ("注意", warn)):
        for r in rows:
            print(f"{mark}  {r}")
    print("結果: " + (f"NG {len(ng)} 件" if ng else f"未検証 {len(un)} 件（合格ではない）" if un else "合格")
          + (f"・注意 {len(warn)} 件" if warn else ""))
    return 1 if ng else 2 if un else 0


# ---- AI に渡す材料 -------------------------------------------------------------
OFFICE_SECONDS = int(os.environ.get("EXCEL_HARNESS_OFFICE_SECONDS", 90))      # 1回の実行が約120秒で切られる環境でも、理由を出して終われるように
PAGE = 4000      # 1回に出す文字数の上限。AI の画面や道具が途中で切らないよう、短めにする（--max で変えられる）
SAMPLE = 12      # 値だけの行がこれより長く続いたら、初めと終わりだけを出す


def spot(b: Box) -> str:
    return box_text(b).rpartition("!")[2]


def describe(book: Book, cells: list[Cell]) -> list[tuple[Cell, str]]:
    """セルの中身を、同じ形の式と、続いた値をまとめて書く。(先頭のセル, 1行) を、シート・行の順に返す。省いたときは、省いたと書く。"""
    order = {s: n for n, s in enumerate(book.sheets)}
    forms, rows = collections.defaultdict(list), collections.defaultdict(list)
    for c in cells:
        if c in book.formulas:
            forms[(c[0], pattern(book.formulas[c], c[1], c[2]))].append(c)
        else:
            rows[(c[0], c[1])].append(c)
    out = []
    for m in forms.values():
        bs = sorted((b for b, _ in groups(m)), key=lambda b: (b[1], b[2]))
        first = (bs[0][0], bs[0][1], bs[0][2])
        more = f"（同じ形の式 {len(m)}セル。左上の式を示す" + (f"。ほか {len(bs) - 8} か所にもある" if len(bs) > 8 else "") + "）" if len(m) > 1 else ""
        out.append((first, f"{'、'.join(map(spot, bs[:8]))}: {book.cells[first]}{more}"))

    def line(cs):
        parts_ = []
        for run in groups(cs):
            b, got = run
            parts_.append((b, f"{spot(b)}: " + " | ".join(short(book.cells[c], 400) for c in sorted(got))))
        return [((b[0], b[1], b[2]), t) for b, t in parts_]
    pending: list[tuple] = []      # 列の並びが同じ、値だけの行の続き

    def flush():
        if len(pending) > SAMPLE:
            for k in (*pending[:3], pending[-1]):
                if k == pending[-1]:
                    a, b = pending[3], pending[-2]
                    cs = rows[a]
                    where = f"{q_sheet(a[0])}!{get_column_letter(min(c[2] for c in cs))}{a[1]}:{get_column_letter(max(c[2] for c in cs))}{b[1]}"
                    out.append(((a[0], a[1], 1), f"（{a[1]}〜{b[1]} 行の値 {len(pending) - 4} 行は省いた。見るときは brief --cell \"{where}\"）"))
                out.extend(line(rows[k]))
        else:
            for k in pending:
                out.extend(line(rows[k]))
        pending.clear()
    for k in sorted(rows, key=lambda k: (order[k[0]], k[1])):
        if pending and (pending[-1][0], pending[-1][1] + 1) != k or pending and {c[2] for c in rows[pending[-1]]} != {c[2] for c in rows[k]}:
            flush()
        pending.append(k)
    flush()
    return sorted(out, key=lambda x: (order[x[0][0]], x[0][1], x[0][2]))


def q_sheet(s: str) -> str:
    return "'" + s.replace("'", "''") + "'" if re.search(r"[^\w]", s) or s[:1].isdigit() else s


def pages(rows: list, limit: int) -> list[list]:
    """limit 文字ずつに分ける。行は途中で切らない（1行だけで limit を超えるときは、続きと分かるように切る）。行は文字か (セル, 文字)。"""
    limit = max(300, limit - 150)      # 見出しと終わりの行の分
    out, used = [[]], 0
    for r in rows:
        c, t = r if isinstance(r, tuple) else (None, r)
        cut = [t[k:k + limit - 10] for k in range(0, len(t), limit - 10)] or [""]
        for n, x in enumerate(cut):
            x = "（続き）" * (n > 0) + x
            if out[-1] and used + len(x) + 1 > limit:
                out.append([])
                used = 0
            out[-1].append((c, x) if isinstance(r, tuple) else x)
            used += len(x) + 1
    return out


def content(p: Project, book: Book, item: Item) -> list[tuple[Cell | None, str]]:
    """1つの項目の中身。(先頭のセル, 1行)。シートが変わる所に見出しを入れる。"""
    own = book.pick(item.boxes)
    out: list[tuple[Cell | None, str]] = [(None, f"入力規則 {k[0]}!{k[1]}: {v}") for k, v in book.rules.items()
                                          if any(overlap(a, b) for a in book.rule_boxes(k) for b in item.boxes)]
    names: dict = {}
    for c in own:
        if c in book.formulas:
            names.update(book.names_used(book.formulas[c], c[0]))
    out += [(None, f"名前 {k[1]}: {v}") for k, v in names.items()]
    for n in item.macros:
        if (p.root / n).exists():
            out += [(None, f"--- {n} ---")] + [(None, x) for x in vba_text(p.root / n).splitlines()]
    last = None
    for c, r in describe(book, own):
        if c[0] != last:
            out.append((c, f"[シート {c[0]}]"))
            last = c[0]
        out.append((c, r))
    return out


def item_pages(p: Project, book: Book, item: Item, limit: int, head: list[str] | None = None) -> list[list[str]]:
    """項目の中身のページ。head（説明）を渡すと1ページ目に入れ、ページが複数なら、どのページにどこが載っているかも書く。"""
    body = content(p, book, item)

    def where(page):
        cells = [c for c, _ in page if c]
        spans: dict[str, list[Cell]] = {}
        for c in cells:
            spans.setdefault(c[0], []).append(c)
        return "、".join(f"{s} {a1(cs[0]).rpartition('!')[2]} から {a1(cs[-1]).rpartition('!')[2]} まで" for s, cs in spans.items()) or "説明・入力規則・名前・マクロ"
    top: list[tuple] = [(None, x) for x in head or []]
    got = pages(top + body, limit)
    for _ in range(5):      # 索引の行を足すとページ数が変わることがあるので、落ち着くまでくり返す
        table = [(None, "ページの索引（行の順。横に長い表は、同じ行が何ページにも続く）:")] + [(None, f"  {n}: {where(x)}") for n, x in enumerate(got, 1)] if head and len(got) > 1 else []
        new = pages(top + table + body, limit)
        if [where(x) for x in new] == [where(x) for x in got]:
            got = new
            break
        got = new
    out = []
    for n, page in enumerate(got):
        lines = [t for _, t in page]
        first = next((c for c, _ in page if c), None)
        if n and first and not any(t.startswith("[シート") for c, t in page[:1]):
            lines.insert(0, f"[シート {first[0]}（続き）]")
        out.append(lines)
    return out


def links(book: Book, items: list[Item]) -> dict[str, set[str]]:
    """項目 → 式が直接見ている、ほかの項目。"""
    on = collections.defaultdict(list)
    for i in items:
        for b in i.boxes:
            on[b[0]].append((i.id, b))
    out = {}
    for i in items:
        seen = {b for c in book.pick(i.boxes) if c in book.formulas for b in book.refs(c)[0]}
        out[i.id] = {x for b in seen for x, o in on.get(b[0], ()) if x != i.id and overlap(o, b)}
    return out


def search(book: Book, items: list[Item], words: list[str], formulas: bool = False) -> dict[str, list[Cell]]:
    """言葉 → その言葉がある見出しなど（formulas のときは式の中も）。"""
    texts = [(c, str(v).lower()) for c, v in book.cells.items() if isinstance(v, str) and (formulas or c not in book.formulas)]
    out = {}
    for w in words:
        m = re.fullmatch(r"([A-Za-z]{1,3})(\d+)", w)
        at = parse_ref(w, None) if "!" in w else None
        if at and at[0] in book.sheets and at[1:3] == at[3:5]:      # シートつきの番地: そのセルを見ている式と、シート名と番地の両方が出てくる文
            rx = re.compile(rf"(?<![A-Za-z0-9$])\$?{get_column_letter(at[2])}\$?{at[1]}(?!\d)", re.I)
            users, _ = book.graph()
            out[w] = sorted({c for b, cs in users.items() if inside(at[:3], b) for c in cs}
                            | {c for c, t in texts if c not in book.formulas and at[0].lower() in t and rx.search(t)})
        elif m:      # セル番地: H1 で H10 や AH1 に当たらないようにし、$H$1 には当てる
            rx = re.compile(rf"(?<![A-Za-z0-9$])\$?{m[1]}\$?{m[2]}(?!\d)", re.I)
            out[w] = sorted(c for c, t in texts if rx.search(t))
        else:
            out[w] = sorted(c for c, t in texts if w.lower() in t)
    return out


def owner(items: list[Item], c: Cell) -> str:
    return "・".join(i.id for i in items if any(inside(c, b) for b in i.boxes)) or "項目なし"


def end(page: int, total: int, following: str = "") -> str:
    return f"\n―― 終わり（{page}/{total} ページ）――" + (f" 次: {following}" if page < total else "") + "（この行が無ければ途中で切れている）"


def book_line(p: Project, book: Book) -> str:
    return f"{p.state['book']}（シート: {'、'.join(book.sheets)}）" + (f"。正本は {p.source.name}" if p.source else "")


def item_head(book: Book, items: list[Item], item: Item, to: dict[str, set[str]]) -> list[str]:
    dep = book.dependents(set(book.pick(item.boxes)))
    near = [i for i in items if i is not item and any(inside(c, b) for c in dep for b in i.boxes)]
    text = re.sub(r"<!--.*?-->", "", item.text, flags=re.S).strip()
    if not item.inputs and "入力の候補" not in text and (line := input_line(book, item)):
        text += f"\n（式が使う、直接入れた数の範囲。日々入れ替える所なら、この形のまま spec.md に書く → {line}）"
    return [*text.splitlines(), "もとにしている項目: " + ("、".join(f"{x.id} {x.title}" for x in items if x.id in to[item.id]) or "なし"),
            "ここを変えると結果が変わりうる項目: " + ("、".join(f"{i.id} {i.title}" for i in near) or "なし")]


def item_text(item: Item, got: list[list[str]], page: int) -> str:
    if not 1 <= page <= len(got):
        raise Stop(f"{item.id} は {len(got)} ページまで")
    return "\n".join([f"# {item.id} {item.title}（{page}/{len(got)} ページ）", *got[page - 1]]) + end(page, len(got), f"brief --id {item.id} --page {page + 1}")


def cell_brief(p: Project, book: Book, items: list[Item], refs: list[str], page: int, limit: int) -> str:
    """指定したセルの中身・最後の合格版の結果・見ている先・使っている式。省かない。"""
    boxes = [parse_ref(r, None) for r in refs]
    for r, b in zip(refs, boxes):
        if not b or not b[0] or b[0] not in book.sheets:
            raise Stop(f"「{r}」を読めない（例: --cell 集計!B2:D9 \"'シート 1'!A1\"）")
    (known, when), (users, _) = p.last_results(), book.graph()
    rows, last = [], None
    for c in sorted(book.pick(boxes), key=lambda c: (book.sheets.index(c[0]), c[1], c[2])):
        if c not in book.formulas:
            if last and rows and (c[0], c[1], c[2] - 1) == last:      # 同じ行に続く値は1行にまとめる
                rows[-1] += f" | {book.cells[c]}"
            else:
                rows.append(f"{a1(c)}: {book.cells[c]}")
            last = c
            continue
        last = None
        rows.append(f"{a1(c)}{label(book, c)}: {book.cells[c]}" + (f"  ＝ {result_text(known[c])}（{when}）" if c in known else ""))
        near, odd = book.refs(c)
        if near or odd:
            rows.append("  見ている先: " + "、".join([box_text(b) for b in dict.fromkeys(near)][:12] + odd[:3]))
        by = sorted({u for b, us in users.items() if inside(c, b) for u in us}) if len(rows) < 2000 else []
        if by:
            rows.append(f"  使っている式 {len(by)} 個: " + "、".join(a1(u) for u in by[:8]) + (" ほか" if len(by) > 8 else ""))
    if not known and any(c in book.formulas for c in book.pick(boxes)):
        rows.append("（計算結果はまだ無い。check を1回動かすと、ここに出る）")
    near_by = list(dict.fromkeys(t for b, t in book.layout if any(overlap(b, x) for x in boxes)))
    near_by += [f"入力規則 {k[1]}: {v}" for k, v in book.rules.items() if any(overlap(x, y) for x in book.rule_boxes(k) for y in boxes)]
    if near_by:
        rows += ["この範囲にかかっている配置（行や列を足す・移すときは、これも移す）:", *(f"  {t}" for t in near_by)]
    got = pages(rows or ["（空）"], limit)
    if not 1 <= page <= len(got):
        raise Stop(f"{len(got)} ページまで")
    where = "・".join(dict.fromkeys(i.id for i in items if any(overlap(a, b) for a in i.boxes for b in boxes))) or "無し"
    return f"# {'、'.join(refs)}（受け持つ項目: {where}）\n" + "\n".join(got[page - 1]) + end(page, len(got), f"同じ命令に --page {page + 1}")


def find_brief(book: Book, items: list[Item], words: list[str], page: int, limit: int) -> str:
    rows = []
    for w, cs in search(book, items, words, formulas=True).items():
        named = [f"名前 {k[1]}: {v}" for k, v in book.names.items() if w.lower() in (k[1] + v).lower()]
        same = groups(cs, lambda c: (pattern(book.formulas[c], c[1], c[2]) if c in book.formulas else book.cells[c], owner(items, c)))
        rows += [f"「{w}」 {len(cs) + len(named)} か所", *(f"  {x}" for x in named),
                 *(f"  {owner(items, m[0])} {box_text(b)}: {short(book.cells[m[0]], 160)}" + (f"（同じ形 {len(m)}セル）" if len(m) > 1 else "") for b, m in same)]
    got = pages(rows, limit)
    if not 1 <= page <= len(got):
        raise Stop(f"{len(got)} ページまで")
    return "\n".join(got[page - 1]) + end(page, len(got), f"同じ命令に --page {page + 1}")


def headings(book: Book, cells: list[Cell]) -> str:
    """文字が最も多く並ぶ行（表の見出しらしい行）。「内容」が書かれていない項目の手がかりにする。"""
    rows = collections.defaultdict(list)
    for c in cells:
        if isinstance(book.cells[c], str) and c not in book.formulas:
            rows[(c[0], c[1])].append(c)
    best = max(rows.items(), key=lambda x: (len(x[1]), -x[0][1]), default=(None, []))[1]
    return short("・".join(short(book.cells[c], 14) for c in sorted(best)), 80) if len(best) > 1 else ""


def index(p: Project, book: Book, rules: str, items: list[Item], ask: str, limit: int, count: dict[str, int], files: bool = False) -> list[list[str]]:
    """大きいブックの地図。中身は載せず、どこを読めばよいかだけを出す。"""
    to = links(book, items)
    rows = [f"# 頼みたいこと\n{ask}\n", f"# このブックの決まり\n{rules or '（まだ無い）'}\n", "# ブック", book_line(p, book), "",
            "このブックは一度に読み切れないので、これは索引。中身は載っていない。",
            *([f"- 決まりは {BRIEF}01_rules.md。項目の中身は、同じ場所の {BRIEF}R1_1.md（項目_ページ）。関係する項目のファイルだけを読む。",
               "- 直す式と、その式が見ている先、その結果を使っている項目（下の「先」）は、必ずファイルを開いて見る。読んでいない所を推測で直さない。"] if files else
              [f"- 決まりは {p.state['guide']}（先に読む）。下から関係する所だけを、次の命令で読む（どれも前に python {Path(__file__).name} を付ける）。",
               "  項目の中身: brief --id R1 [--page 2]   セル: brief --cell 'シート 1'!B2:D9   言葉や数: brief --find 言葉 0.05",
               "- 直す式と、その「見ている先」「使っている式」は、必ず --cell で見る。読んでいない所を推測で直さない。"]), ""]
    words = [w for w in dict.fromkeys(re.findall(r"[一-龥々]{2,}|[ァ-ヶー]{2,}|[A-Za-z][A-Za-z0-9_]+", ask))][:12]
    labels = {v for c, v in book.cells.items() if isinstance(v, str) and c not in book.formulas and 2 <= len(v) <= 30 and v in ask}
    words = sorted({*words, *labels}, key=lambda w: (-len(w), w))
    titles = [i for i in items if any(w.lower() in i.title.lower() for w in words)]
    hits = [(w, cs) for w, cs in search(book, items, words).items() if cs]
    if hits or titles:
        rows.append("# 頼みごとの言葉がある場所（手がかり。これで全部とは限らない）")
        if titles:
            rows.append("- 項目名: " + "、".join(f"{i.id} {i.title}" for i in titles))
        users, _ = book.graph()

        def used(c):      # 見出しの右隣が数なら、それを使っている式の数（古い設定と、生きている設定を見分ける）
            n = (c[0], c[1], c[2] + 1)
            if not isinstance(book.cells.get(n), (int, float)):
                return ""
            k = len({u for b, us in users.items() if inside(n, b) for u in us})
            return f"、隣の {a1(n).rpartition('!')[2]} を使う式 {k} 個" if k else f"、隣の {a1(n).rpartition('!')[2]} はどの式も使っていない"
        for w, cs in hits[:12]:
            by = collections.Counter(owner(items, c) for c in cs)
            rows.append(f"- 「{w}」 {len(cs)} か所: " + "、".join(f"{a1(c)}（{owner(items, c)}{used(c)}）" for c in cs[:5])
                        + (f" ほか。項目ごとの数: {'、'.join(f'{k} {n}' for k, n in by.items())}" if len(cs) > 5 else ""))
        rows.append("")
    # 頼みごとに出てくる数と、言葉の右隣の数が、式に直接書かれていないか（設定だけを直すと、そこが残る）
    near = {float(x) / (100 if y else 1) for x, y in re.findall(r"(\d+(?:\.\d+)?)\s*([%％]?)", ask)}
    for w, cs in hits:
        near |= {float(v) for c in cs[:50] if isinstance(v := book.cells.get((c[0], c[1], c[2] + 1)), (int, float)) and not isinstance(v, bool)}
    near |= {round(k, 12) for x in near if 0 < x < 1 for k in (1 - x, 1 + x)}      # 率は「0.9 を掛ける」の形でも書かれる
    direct = [(n, cs) for n, cs in sorted(written_numbers(book).items()) if n in near]

    def spans(cs, limit):
        bs = groups(cs)
        return "、".join(f"{box_text(b)}（{owner(items, m[0])}）{short(str(book.cells[m[0]]), 70)}" for b, m in bs[:limit]) + (f" ほか {len(bs) - limit} か所" if len(bs) > limit else "")
    if direct:
        rows.append("# 頼みごとに関わる数が、式に直接書かれている場所（設定のセルを直しても、ここは変わらない。載せるのは、頼みごとの数と設定の値に合うものだけ。関係ない同じ数のこともある）")
        rows += [f"- {n:g}: {spans(cs, 6)}" for n, cs in direct[:8]]
        rows.append("")
    odd = odd_ones(book)
    if odd:
        rows.append("# 上下と形が違う式か、式の列に直接入れた数（わざとか、直し忘れかを見る）")
        for i in items:
            mine = sorted(c for c in odd if any(inside(c, b) for b in i.boxes))
            if mine:
                rows.append(f"- {i.id} {i.title} {len(mine)} か所: {spans(mine, 3)}")
        rows.append("")
    if p.source:
        files = {}
        for n in (x for x in p.tracked() if x.endswith(".py")):
            for sheet, *_ in code_places(p.root / n):
                files.setdefault(sheet, n)
        rows += ["# コード（正本。直すのはこちら。該当する行は brief --code 集計!B8 か brief --code 言葉 で出る）",
                 *(f"- {sheet}: {n}.txt" for sheet, n in files.items()), ""]
    rows.append("# 設計項目の索引（もと＝式が直接見ている項目、先＝この項目を直接見ている項目）")
    for i in items:
        own = book.pick(i.boxes)
        n = sum(c in book.formulas for c in own)
        first = next((x.strip() for x in i.text.splitlines() if re.match(r"-\s*内容", x) and "（このシートが何を計算し" not in x), "")
        rows.append(f"- {i.id} {i.title}｜{'、'.join(map(box_text, i.boxes))}｜式 {n}・値 {len(own) - n}｜{count[i.id]} ページ"
                    f"｜もと: {' '.join(x.id for x in items if x.id in to[i.id]) or 'なし'}｜先: {' '.join(x.id for x in items if i.id in to[x.id]) or 'なし'}"
                    + (f"\n  {short(first, 120)}" if first else f"\n  見出し: {heads}" if (heads := headings(book, own)) else ""))
    if book.names:
        rows += ["", f"# 名前 {len(book.names)} 個"] + [f"- {k[1]}: {short(v, 80)}" for k, v in book.names.items()]
    return pages(rows, limit)


def brief(p: Project, book: Book, rules: str, items: list[Item], ask: str, ids: list[str], limit: int, page: int = 1) -> str:
    unknown = set(ids) - {i.id for i in items}
    if unknown:
        raise Stop(f"{SPEC} に無い項目: {'、'.join(sorted(unknown))}")
    chosen = [i for i in items if i.id in ids]
    to = links(book, items)
    if len(chosen) == 1:
        return item_text(chosen[0], item_pages(p, book, chosen[0], limit, item_head(book, items, chosen[0], to)), page)
    guide = (p.root / p.state["guide"]).read_text(encoding="utf-8").strip() if (p.root / p.state["guide"]).exists() else ""
    head = f"# 頼みたいこと\n{ask}\n\n# 守ること\n{guide}\n\n# このブックの決まり\n{rules or '（まだ無い）'}\n\n# ブック\n{book_line(p, book)}\n"
    each = {i.id: item_pages(p, book, i, limit, item_head(book, items, i, to)) for i in chosen or items}
    if page == 1 and all(len(x) == 1 for x in each.values()):      # 小さいブックは全部を1つにまとめる
        whole = head + "".join("\n".join(["", f"# {i.id} {i.title}", *each[i.id][0], ""]) for i in chosen or items)
        if len(whole) > limit - 60:      # 決まりの全文を外せば収まるなら、1枚で出す
            whole = whole.replace(guide, f"{p.state['guide']} に書いてある。先に読む", 1) if guide else whole
        if len(whole) <= limit - 60:
            return whole + end(1, 1)
    if chosen:
        return "まとめると長いので、1つずつ読む:\n" + "\n".join(f"- brief --id {i.id}（{len(each[i.id])} ページ）{i.title}" for i in chosen) + end(1, 1)
    got = index(p, book, rules, items, ask, limit, {k: len(v) for k, v in each.items()})
    if not 1 <= page <= len(got):
        raise Stop(f"索引は {len(got)} ページまで")
    return "\n".join(got[page - 1]) + end(page, len(got), f"同じ命令に --page {page + 1}")


def start_notes(p: Project, book: Book, items: list[Item]) -> str:
    """直し始める前に知らせること: 本人が Excel で変えた所と、合っているか聞く数字。"""
    out = []
    if p.version()["kind"] != WIP and (ch := changes(p.base_book, book)):
        out += [f"■ コードの直しで変わった所 {len(ch)} セル（まだ done していない）" if p.source else f"■ 前の版のあとで、本人が Excel で変えた所 {len(ch)} セル（直し始める前に done \"本人の変更\" で残す）", *(f"  {x}" for x in show_changes(ch, 5))]
    known = p.results()
    if known and not any(not t.startswith("なし") for i in items for t in i.tests) and (keys := key_numbers(book, items, known)):
        out += ["■ 本人に聞く: 次の数字は合っていますか（合っていると言われたものを ok " + " ".join(map(cell_name, keys[:2])) + " … で覚えると、式が壊れたときに止まる）",
                *(f"  {a1(c)}{label(book, c)} = {result_text(known[c])}" for c in keys)]
    return "\n" + "\n".join(out) if out else ""


def code_places(path: Path) -> list[tuple[str, Box, int, int, list | None]]:
    """コードの中で、どのシートのどの範囲を、何行目が書いているか。(シート, 範囲, 初めの行, 終わりの行, 1行に並んだ値の部品)。部品が無く、行番号が負のものは、書式などの配置。"""
    try:
        tree = ast.parse(path.read_text(encoding="utf-8"))
    except SyntaxError as e:
        raise Stop(f"{path.name} の {e.lineno} 行目が、Python として読めない: {e.msg}") from e
    out = []
    for fn in (x for x in ast.walk(tree) if isinstance(x, ast.FunctionDef) and ast.get_docstring(x)):
        name = ast.get_docstring(fn, clean=False)
        for st in fn.body:
            for x in ast.walk(st):
                if isinstance(x, ast.Call) and isinstance(x.func, ast.Name) and x.func.id in ("put", "fill", "text") and len(x.args) > 2 and isinstance(x.args[1], ast.Constant):
                    at = parse_ref(str(x.args[1].value), name)
                    if not at:
                        continue
                    _, r, c = at[:3]
                    if x.func.id == "put" and isinstance(x.args[2], ast.List):
                        for k, line in enumerate(x.args[2].elts):
                            cells = line.elts if isinstance(line, ast.List) else [line]
                            out.append((name, (name, r + k, c, r + k, c + len(cells) - 1), line.lineno, line.end_lineno, cells))
                    elif x.func.id == "fill" and isinstance(x.args[2], ast.Constant):
                        out.append((name, (name, r, c, int(x.args[2].value), c), x.lineno, x.end_lineno, None))
                    else:
                        out.append((name, (name, r, c, r, c), x.lineno, x.end_lineno, None))
                elif isinstance(x, ast.Assign) and isinstance(t := x.targets[0], ast.Subscript) and isinstance(t.slice, ast.Constant) and (b := parse_ref(str(t.slice.value), name)):
                    out.append((name, b, x.lineno, x.end_lineno, None))
            if isinstance(st, ast.Expr) and isinstance(st.value, ast.Call) and not (isinstance(st.value.func, ast.Name) and st.value.func.id in ("put", "fill", "text", "chart")):
                for x in ast.walk(st):      # style・結合・条件付き書式・入力規則
                    if isinstance(x, ast.Constant) and isinstance(x.value, str) and re.fullmatch(r"[A-Z$]{1,4}\d+[A-Z0-9:$ ]*", x.value):
                        out += [(name, b, -st.lineno, -st.end_lineno, None) for y in x.value.split() if (b := parse_ref(y, name))]
    return out


def code_brief(p: Project, words: list[str], page: int, limit: int) -> str:
    """正本のコードのどこを直せばよいか。セル（集計!B8）か言葉で引く。"""
    if not p.source:
        raise Stop("このブックは .py を正本にしていない（Excel を直接直す）")
    files = [p.root / n for n in p.tracked() if n.endswith(".py")]
    texts = {x: x.read_text(encoding="utf-8") for x in files}
    rows = []
    for w in words:
        b = parse_ref(w, None) if "!" in w else None
        if not b:
            keys = {w.lower(), repr(w)[1:-1].lower()}      # 全角の空白などは、コードの中では \u3000 と書かれている
            hits = [(x, n, t) for x in files for n, t in enumerate(texts[x].splitlines(), 1) if any(k in t.lower() for k in keys)]
            rows.append(f"「{w}」 {len(hits)} か所")
            for x, n, t in hits:
                k = min((i for i in (t.lower().find(q) for q in keys) if i >= 0), default=0)
                rows.append(f"[{x.name}.txt {n} 行] " + (t.strip() if len(t) <= 400 else f"…{t[max(0, k - 150):k + 250]}…"))
            continue
        found, around, home = [], [], None
        for x in files:
            for name, box, m, n, cells in code_places(x):
                if name.lower() != b[0].lower():
                    continue
                home = home or x
                if not overlap(box, b):
                    continue
                if m < 0:
                    around.append(f"  [{x.name}.txt {-m} 行] {short(texts[x].splitlines()[-m - 1].strip(), 150)}")
                elif cells and (len(cells) > 6 or n > m):      # 横に長い行は、頼まれたセルの部品だけを出す
                    for k, e in enumerate(cells):
                        at = (box[0], box[1], box[2] + k)
                        if inside(at, b) and not (isinstance(e, ast.Constant) and e.value is None):
                            found.append(f"[{x.name}.txt {e.lineno} 行] {a1(at)} は、この行の {k + 1} 番目: {ast.get_source_segment(texts[x], e)}")
                else:
                    found.append(f"[{x.name}.txt {m}{f'〜{n}' if n > m else ''} 行] " + "\n".join(texts[x].splitlines()[m - 1:min(n, m + 11)]).strip())
        rows.append(f"「{w}」 {len(found)} か所")
        rows += found
        if home:
            last = f"{home.name}.txt の、このシートの関数の最後に ws['{spot(b).split(':')[0]}'] = '=…' と足してもよい（後に書いたほうが使われる）"
            rows.append(f"  {'空のセル。足すなら、' if not found else '書き換える代わりに、'}{last}")
        if around:
            rows += ["  この範囲にかかる書式・結合など（表を移す・行を足すときは、これも直す）:", *dict.fromkeys(around[:12])]
    got = pages(rows, limit)
    if not 1 <= page <= len(got):
        raise Stop(f"{len(got)} ページまで")
    return "\n".join(got[page - 1]) + end(page, len(got), f"同じ命令に --page {page + 1}")


def write_files(p: Project, book: Book, rules: str, items: list[Item], ask: str, ids: list[str], limit: int) -> str:
    """AI がコマンドを使えないとき、渡せるようにファイルへ分けて書く。"""
    def out(name: str) -> Path:
        return p.root / f"{BRIEF}{name}.md"
    for f in p.root.glob(f"{BRIEF}*.md"):      # 前に書いた分だけを片付ける（古い中身を渡さないように）
        if re.fullmatch(BRIEF + r"(?:00_index(?:_\d+)?|01_rules|R[\w-]+_\d+)\.md", f.name):
            f.unlink()
    to = links(book, items)
    each = {i.id: item_pages(p, book, i, limit, item_head(book, items, i, to)) for i in items}
    got = index(p, book, rules, items, ask, limit, {k: len(v) for k, v in each.items()}, files=True)
    for n, rows in enumerate(got, 1):
        out(f"00_index{f'_{n}' if n > 1 else ''}").write_text("\n".join(rows) + end(n, len(got), f"{BRIEF}00_index_{n + 1}.md"), encoding="utf-8")
    guide = p.root / p.state["guide"]
    out("01_rules").write_text(guide.read_text(encoding="utf-8") if guide.exists() else "", encoding="utf-8")
    chosen = [i for i in items if not ids or i.id in ids]
    for i in chosen:
        for n in range(1, len(each[i.id]) + 1):
            out(f"{i.id}_{n}").write_text(item_text(i, each[i.id], n), encoding="utf-8")
    return (f"同じ場所に書いた: 索引（{BRIEF}00_index.md{'' if len(got) == 1 else f' から {len(got)} 個'}）・決まり（{BRIEF}01_rules.md）・中身 {sum(len(each[i.id]) for i in chosen)} 個。"
            f"AI には {BRIEF}00_index.md と {BRIEF}01_rules.md を先に渡し、AI が求めた項目のファイルだけを足す")


# ---- 操作 -------------------------------------------------------------------
def write_pack(root: Path) -> Path | None:
    """履歴を1つの文字のファイルにまとめる。同じ中身は1回だけ入れる。"""
    state = root / f"{HISTORY}_state.json"
    if not state.exists():
        return None
    got = json.loads(state.read_text(encoding="utf-8"))
    keep, books = {v["n"] for v in (got["versions"][0], *got["versions"][-2:])}, set()
    for v in reversed(got["versions"]):
        if v["kind"] != WIP:
            books.add(v["files"].get(got["book"]))
            if len(books) > PACK_LAST:
                break
            keep.add(v["n"])
    keep |= {v["n"] for v in [v for v in got["versions"] if v["message"].endswith("に戻す前の控え")][-1:]}
    files, data = {}, {}
    for x in sorted(root.glob(f"{HISTORY}_*")):
        name = x.name[len(HISTORY) + 1:]
        m = re.match(r"(\d{4,})_", name)
        if name == PACK or name.startswith(("replaced_", "tmp_")) or name.endswith(".tmp") or m and int(m[1]) not in keep:
            continue
        raw = x.read_bytes()
        files[x.name] = digest(raw)
        data[files[x.name]] = raw
    own = [root / got["guide"], root / SPEC, *(x for x in root.glob("vba_*.txt")), *(x for x in root.glob("*.py.txt") if got.get("py") and x.name not in TOOLS and not x.name.startswith(OWN))]
    for x in own:
        if x.exists():
            raw = x.read_bytes()
            files[x.name] = digest(raw)
            data[files[x.name]] = raw
    box = io.BytesIO()
    with zipfile.ZipFile(box, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("files.json", json.dumps(files, ensure_ascii=False))
        for k, raw in data.items():
            z.writestr(k, raw)
    text = base64.b64encode(box.getvalue()).decode()
    out, tmp = root / f"{HISTORY}_{PACK}", root / f"{HISTORY}_pack.tmp"
    tmp.write_text(f"excel_harness の履歴のまとめ。中身を読んだり、書き写したり、直したりしない。ファイルごと保存する。\n{digest(text.encode())}\n{text}\n", encoding="utf-8")
    tmp.replace(out)
    return out


def older_files(p: Project) -> str:
    """今のファイルが、最新でない版の中身のままか（保存し忘れて、前のファイルを渡し直したときに起きる）。"""
    last, out = p.state["versions"][-1], []
    codes = [n for n in last["files"] if n.endswith(".py")]
    back = next((v["files"] for v in p.state["versions"] if v["n"] == p.state.get("restored")), {})
    for name in (p.state["book"], SPEC, *codes):
        path = p.root / name
        sha = digest(path.read_bytes()) if path.exists() else None
        if sha and sha not in (last["files"].get(name), back.get(name)) and not (name == SPEC and (back or last["kind"] == WIP)):
            n = next((v["n"] for v in reversed(p.state["versions"][:-1]) if v["files"].get(name) == sha), None)
            if n and name == p.state["book"]:
                p.state["old_book"] = n
                p.write_state()
            if n and n != p.state.get("restored") and not (name in codes and sha == p.state.get("txt", {}).get(name)):      # わざと戻したものは、知らせない
                out.append(f"{name} は版 {n} の中身のまま")
        elif sha and name == p.state["book"] and p.state.pop("old_book", None):      # 新しいほうに置き直した
            p.write_state()
    if any(x.split(" は版")[0] in codes for x in out):
        raise Stop(f"{'、'.join(out[:4])}（最新は版 {last['n']}）。古いコードでブックを作り直すと、直した所が消えるので止めた。restore {last['n']} で最新に戻してから続ける")
    return (f"注意: {'、'.join(out)}（最新は版 {last['n']}）。新しいほうを保存し忘れて、前のファイルを置いた可能性がある。"
            f"わざとでなければ、直し始める前に restore {last['n']} で最新に戻す") if out else ""


def read_pack(root: Path) -> None:
    """まとめから履歴を戻す。手元に履歴があれば、まとめがその続きのときだけ置き換える。古いとわかる設計書とコードも新しくする。"""
    pack, here = root / f"{HISTORY}_{PACK}", root / f"{HISTORY}_state.json"
    if not pack.exists() or (root / HISTORY / "state.json").exists():
        return
    try:
        _, sha, text = pack.read_text(encoding="utf-8").split("\n")[:3]
        if digest(text.encode()) != sha:
            raise ValueError
        z = zipfile.ZipFile(io.BytesIO(base64.b64decode(text)))
        files = json.loads(z.read("files.json"))
        state = json.loads(z.read(files[here.name]))
    except (ValueError, KeyError, zipfile.BadZipFile) as e:
        if here.exists():      # 手元の履歴は無事なので、作業は続けられる（終わりに作り直す）
            print(f"注意: {pack.name} が壊れている。手元の履歴を使う", file=sys.stderr)
            return
        raise Stop(f"{pack.name} が壊れている（途中で切れたか、書き写された）。元のファイルを、ファイルごと置き直す") from e
    if here.exists() and (mine := json.loads(here.read_text(encoding="utf-8"))["book"]) != state["book"]:
        raise Stop(f"ここには {mine} の履歴があるのに、{pack.name} は別のブック（{state['book']}）のもの。1つのフォルダで管理するブックは1つなので、{state['book']} とその {pack.name} を、新しい別のフォルダに置いて始める")
    if here.exists():
        a, b = ([(v["n"], v["time"], v["message"]) for v in x["versions"]] for x in (json.loads(here.read_text(encoding="utf-8")), state))
        if len(b) <= len(a) and a[:len(b)] == b:
            return
        if b[:len(a)] != a:
            raise Stop(f"手元の履歴（版 {a[-1][0]} まで）と {pack.name}（版 {b[-1][0]} まで）が、別々に進んでいる。どちらを使うかを本人に聞き、使わないほうの history_ のファイルを別の場所へ移してからやり直す")
    past: dict[str, set] = collections.defaultdict(set)      # 名前 → これまでの版の中身
    for v in state["versions"]:
        for n, x in v["files"].items():
            past[n].add(x)
    count, kept = 0, []
    for name, k in files.items():
        if Path(name).name != name:
            continue
        raw, path = z.read(k), root / name
        if path.exists() and path.read_bytes() != raw and not name.startswith(OWN):
            if digest(path.read_bytes()) not in past[name[:-4] if name.endswith(".py.txt") else name]:      # どの版とも違う。手で直した可能性があるので残す
                kept.append(name)
                continue
            print(f"{name} は前の版の中身だったので、最後に使っていたものに戻した", file=sys.stderr)
        if not path.exists() or path.read_bytes() != raw:
            path.write_bytes(raw)
            count += 1
    if count:
        print(f"{pack.name} から履歴を戻した（{count} 個）", file=sys.stderr)
    if kept:
        print(f"注意: {'、'.join(kept)} は {pack.name} の中身と違う。置いてあるほうを使う", file=sys.stderr)


def to_keep(root: Path) -> str:
    """次も使うために残すファイル。"""
    got = json.loads((root / f"{HISTORY}_state.json").read_text(encoding="utf-8"))
    names = [got["book"], f"{HISTORY}_{PACK}"]
    first = root / f"{HISTORY}_{got['versions'][0]['n']:04d}_{got['book']}"
    if (not first.exists() or not by_openpyxl(first)) and all(v["files"].get(got["book"]) == got["versions"][0]["files"].get(got["book"]) for v in got["versions"]):
        return f"■ 残すファイル（次の会話で要る。残る場所へ、ファイルごと上書き保存する）: {names[1]}\n  （ブックは変えていないので、今あるもののままでよい。履歴と設計書は {names[1]} に入っている。ほかのファイルは残さない。古いものが混ざる元になる）"
    return f"■ 残すファイル（次の会話で要る。残る場所へ、ファイルごと上書き保存する）: {'、'.join(names)}\n  （履歴・設計書{'・作成用のコード' if got.get('py') else ''}は {HISTORY}_{PACK} に入っている。ほかのファイルは残さない。古いものが混ざる元になる）" + (
        "\n  （本人に伝える: ブックは Excel で開くと計算される。プレビューや、上に「編集を有効にする」と出ている間は、合計が空か 0 に見えることがある）" if zipfile.is_zipfile(root / got["book"]) and by_openpyxl(root / got["book"]) else "")


def keep_tools(root: Path) -> None:
    """道具そのものも .py と .py.txt の両方を残す（.py が保存されない環境で、次に使えるように）。動いているほうを正しいとみなす。"""
    me = Path(__file__).resolve()
    if me.parent != root.resolve():
        return
    for name in (f"{MODULE}.py", "xlsx2py.py"):
        py, txt = root / name, root / f"{name}.txt"
        a, b = (txt, py) if me == txt.resolve() or not py.exists() else (py, txt)
        try:
            if a.exists() and (not b.exists() or a.read_bytes() != b.read_bytes()):
                shutil.copyfile(a, b)
        except OSError:      # 書けない場所でも、作業は続けられる
            pass


def init(root: Path, name: str, py: str | None) -> int:
    if (root / HISTORY / "state.json").exists() or (root / f"{HISTORY}_state.json").exists():
        raise Stop(f"このフォルダはもう始めている。1つのフォルダで管理するブックは1つなので、別のブックなら、別のフォルダへ移して始める" + ("（コードを正本にして大きく作り直すなら、init でなく code を動かす）" if py else ""))
    if left := sorted(x.name for x in root.glob(f"{HISTORY}_*")):
        if len(left) == 1 and re.match(rf"{HISTORY}_pack\b.*\.txt$", left[0]):
            raise Stop(f"{left[0]} は、前の履歴のまとめ。{HISTORY}_{PACK} という名前に直して、もう一度動かす（別の場所へ移すと、履歴と覚えた数字が無くなる）")
        raise Stop(f"前の履歴らしいファイルがある（{'、'.join(left[:3])}）。上書きしないように止めた。別の場所へ移してから始める")
    for f in (name, py):
        if f and Path(f).name != f:
            raise Stop("ブックと .py は、いまいるフォルダに置いて、名前だけを書く")
    if Path(name).suffix.lower() != ".xlsx":
        raise Stop(".xlsx だけを扱う。マクロ入り（.xlsm）は、原本を残したまま、Excel で .xlsx として保存したものを置き、"
                   "マクロは Alt+F11 で開いて中身を vba_名前.txt に写す（この環境ではマクロを残したまま保存できない）")
    if py and py.endswith(".py.txt"):
        py = py[:-4]
    if py and not (root / py).exists() and not (root / f"{py}.txt").exists():
        raise Stop(f"{py} も {py}.txt も無い")
    if not py and not (root / name).exists():
        raise Stop(f"{name} が無い（新しく作るなら、Excel を作る .py を書いて --py で指定する）")
    guide = "AGENTS.md" if not (root / "AGENTS.md").exists() else "AGENTS_excel.md"
    try:
        state = {"book": name, "py": py, "guide": guide, "versions": [], "confirmed": {}}
        (root / f"{HISTORY}_state.json").write_text(json.dumps(state, ensure_ascii=False), encoding="utf-8")
        p = Project(root)
        p.sync_py()
        book = p.build()
        if not (root / SPEC).exists():
            rows = [f"# {name} の設計書\n", SPEC_HELP, "## 決まり", "- （本人に直されたこと・守る約束を1行ずつ）\n"]
            for n, s in enumerate((s for s in book.sheets if book.pick([(s, 1, 1, MAX_ROW, MAX_COL)])), 1):      # 空のシートとグラフだけのシートは、受け持つセルが無い
                ref = f"{q_sheet(s)}!*"
                rows += [f"## R{n} {s}", f"- 範囲: {ref}", "- 内容: （このシートが何を計算し、誰がどう使うか）"]
                draft = Item(f"R{n}", s)
                draft.boxes = [(s, 1, 1, MAX_ROW, MAX_COL)]
                if line := input_line(book, draft):
                    rows.append(line.replace("- 入力:", "- 入力の候補:"))
                rows.append("")
            (root / SPEC).write_text("\n".join(rows), encoding="utf-8")
        how = HOW_PY.format(book=name) if py else HOW_XLSX.format(stem=MODULE)
        (root / guide).write_text(AGENTS.format(me=Path(__file__).name, spec=SPEC, how=how, book=name, intake=(IN_PY if py else IN_XLSX).format(book=name)), encoding="utf-8")
        items = read_spec(root)[1]
        for i in items:      # 出発点の中身を基準にする（正しいと確かめたという意味ではない）
            p.state["confirmed"][i.id] = [confirmation(i, items, book, "始めたときの中身（正しさは未確認）", "")]
        p.save("始めたときの状態（正しさは未確認）", "", [])
        got, _ = p.values(book) if book.formulas else (None, "")
        if got is not None:
            p.keep_results(book, got)
    except BaseException:
        for x in root.glob(f"{HISTORY}_*"):      # いま作ったばかりの履歴だけを片付ける（始める前に、1つも無いことを確かめてある）
            x.unlink()
        raise
    made = [x.name for x in sorted(root.glob(f"{HISTORY}_*"))]
    print(f"履歴を作った（{root}）: {'、'.join(made)}")
    print(f"始めた。{guide}（AI への決まり）を読む。{SPEC}（設計書）は道具が書くので、埋めなくてよい。本人に聞くのは、合計などの数字が合っているかだけ")
    return 0


def command(a: argparse.Namespace) -> int:
    root = Path.cwd()
    keep_tools(root)
    had = (root / f"{HISTORY}_state.json").exists()
    read_pack(root)
    if a.cmd == "init":
        return init(root, a.book, a.py)
    if a.cmd == "brief" and not any((root / x).exists() for x in (f"{HISTORY}_state.json", f"{HISTORY}/state.json")):
        books = [x for x in books_in(root) if not a.target or x.name == a.target]      # brief は直す前に動かすので、ここで始めてよい。check や save から始めると、直した後を「もと」にしてしまう
        if len(books) == 1:
            print(f"履歴がまだ無いので、今の {books[0].name} を「始めたときの状態」として始める（もう直した後なら、直す前のブックでやり直す）")
            init(root, books[0].name, None)
            print()
    state_ = root / f"{HISTORY}_state.json"
    if a.target and state_.exists() and (mine := json.loads(state_.read_text(encoding="utf-8"))["book"]) != a.target and (root / mine).exists():
        raise Stop(f"このフォルダで管理しているのは {mine} で、{a.target} ではない。1つのフォルダで管理するブックは1つ。{a.target} を管理するなら、別のフォルダへ移してから始める。"
                   f"{a.target} が {mine} の新しい中身なら、{mine} という名前に置き換えてから続ける")
    if getattr(a, "removed_ok", None) is not None and len(a.removed_ok.strip()) < 3:
        raise Stop("--removed-ok には、なぜ減らしてよいかを本人の言葉で書く")
    p = Project(root)
    if a.cmd in ("brief", "impact", "check", "save", "done", "code", "log") and (old := older_files(p)):
        print(old + "\n")
    if a.cmd == "done" and not p.state.get("hand") and not p.source and not p.state.get("old_book") and p.book_path.exists() and zipfile.is_zipfile(p.book_path) and not by_openpyxl(p.book_path) \
            and digest(p.book_path.read_bytes()) not in {v["files"].get(p.state["book"]) for v in p.state["versions"]}:
        p.find_old()
    if a.cmd in ("brief", "log") and not had and not p.source and p.book_path.exists() and zipfile.is_zipfile(p.book_path) and by_openpyxl(p.book_path) \
            and digest(p.book_path.read_bytes()) not in {v["files"].get(p.state["book"]) for v in p.state["versions"]}:
        print(f"注意: {HISTORY}_{PACK} が、このブックより古いかもしれない（AI が保存したブックなのに、どの版とも違う。履歴の最新は版 {p.version()['n']}）。新しい {HISTORY}_{PACK} が残る場所にあれば、渡し直す。無ければ、このまま続けてよい\n")
    if a.cmd in ("brief", "log") and p.note_hand() and a.cmd == "log":
        print("本人が Excel で保存し直したブックを控えた（図形・グラフ・色などの直しは、次の done で落とさない）\n")
    if a.cmd in ("brief", "log") and p.state.get("hand") and (n := p.state.get("old_book")):
        print(f"注意: 本人が、古い版 {n} の写しに手を入れたらしい（最新は版 {p.version()['n']}）。このまま続けると、版 {n} のあとの直しが消える。"
              f"本人が入れた分を控えてから restore {p.version()['n']} で最新に戻し、入れ直すのがよい。このまま進めるときも、done が消える直しを出して聞く\n")
    if not (root / SPEC).exists() and (n := next((v["n"] for v in reversed(p.state["versions"]) if p.stored(v["n"], SPEC).exists()), None)):
        shutil.copyfile(p.stored(n, SPEC), root / SPEC)
        print(f"{SPEC} が無くなっていたので、版 {n} から戻した", file=sys.stderr)
    if a.cmd not in ("log", "restore"):      # 正本が両方とも壊れていても、戻す命令は動くように
        p.sync_py()
    if (w := p.state.get("waiting")) and a.cmd in ("brief", "impact", "check", "log") and not (a.cmd == "brief" and (a.id or a.cell or a.find or a.code)):
        print(f"■ 直しは終わっていて、本人の答えを待っている: {w['message']}")
        print("\n".join(f"  ？ {x['text'].split('。狙いどおりなら')[0].split('。直し忘れなら')[0]}" for x in w["asked"]))
        print(f"  本人が「合っている」「それでよい」と言ったら（前の会話で聞いてあれば、いまの返事でよい）: ok {w['cells']} だけで仕上がる。違うと言ったら、直して done。元に戻すなら restore\n")
    if a.cmd == "log":
        for v in reversed(p.state["versions"]):
            here = all(p.stored(v["n"], x).exists() for x in v["files"] if not x.endswith(".py"))
            print(f"{v['n']:>4}  {v['time']}  {v['who']}  {v['kind']}{' ' if v['kind'] else ''}{v['message']}{'' if here else '（古いので写しは残っていない。戻せない）'}")
        return 0
    if a.cmd == "fix":
        if p.source:
            raise Stop(f"{p.state['book']} は {p.source.name} から作るので、{p.source.name} の先頭（import の後）に次の2行を足す:\n"
                       "from openpyxl.descriptors.nested import NestedText\n"
                       "NestedText.from_tree = lambda self, node: node.text or (\"\" if self.expected_type is str else None)")
        if back_ := put_back_shapes(p.base(), p.book_path):
            print(f"保存で落ちた図形 {len(back_)} 個を、前のブックから戻した（位置は前のまま）")
        put_back_details(p.base(), p.book_path)
        if chart_texts(p.base())["None"]:
            raise Stop("もとのグラフにも None という文字があるので、自動では直せない")
        if not none_added(p.base(), p.book_path):
            put_back_charts(p.base(), p.book_path)
            print("直す所は無い")
            return 0
        kept = p.keep([p.state["book"]])
        print(f"グラフの「None」{fix_none(p.book_path)} か所を空の文字に戻した（前のブックの控え: {kept}）")
        put_back_charts(p.base(), p.book_path)
        return 0
    if a.cmd == "diff":
        olds = Book(p.book_at(a.old))
        new = p.build() if a.new is None else Book(p.book_at(a.new))
        print("\n".join(name_changes(olds, new) + show_changes(changes(olds, new), 10 ** 9 if a.all else 60)) or "セルの変更なし")
        return 0
    if a.cmd == "restore":
        v = p.version(a.version)
        if gone := [n for n in v["files"] if not p.stored(v["n"], n).exists()]:
            raise Stop(f"版 {v['n']} の {'、'.join(gone)} の写しが無いので、戻せない（.py を保存できない環境で消えた可能性がある）")
        if p.book_path.exists() and (why := locked(p.book_path)):
            raise Stop(why + "。それでも戻すなら、このブックを別の名前にして残してから")
        known = {(n, sha) for x in p.state["versions"] for n, sha in x["files"].items()}
        risk = [n for n in {*p.tracked(), *v["files"]} if (root / n).exists() and (n, digest((root / n).read_bytes())) not in known]
        kept = p.keep(sorted({*p.tracked(), *risk})) if risk or p.dirty() else None
        if p.state["book"] in risk and not p.source and zipfile.is_zipfile(p.book_path):      # まだ版になっていない直しがあった
            lost = changes(p.base_book, Book(p.book_path))
            p.save(f"版 {v['n']} に戻す前の控え", WIP, [])
            if lost:
                print(f"■ まだ版になっていなかった直し {len(lost)} セルは、版 {p.version()['n']} に控えた。要るものは、そこを見て入れ直す（本人に伝える）:")
                print("\n".join(f"  {x}" for x in show_changes(lost, 5, Book(p.book_path))))
        rules = RULES.search((root / SPEC).read_text(encoding="utf-8-sig")) if (root / SPEC).exists() else None
        for name in v["files"]:
            (root / name).parent.mkdir(exist_ok=True)
            shutil.copyfile(p.stored(v["n"], name), root / name)
        if rules and SPEC in v["files"]:      # 本人に言われた決まりは、戻しても忘れない
            text = (root / SPEC).read_text(encoding="utf-8-sig")
            if (m := RULES.search(text)) and m[0] != rules[0]:
                (root / SPEC).write_text(text[:m.start()] + rules[0] + text[m.end():], encoding="utf-8")
        p.state["restored"] = v["n"]
        p.state.pop("old_book", None)
        if (p.state.get("waiting") or {}).get("n") != v["n"]:
            for k in ("waiting", "fine", "placed", "moved_tests"):
                p.state.pop(k, None)
        py = v["py"] if "py" in v else p.state.get("py") if v.get("made") else None
        if py != p.state.get("py"):      # コードを正本にする前（終えた後）の版へ戻すときは、形も一緒に戻す
            drop_code(p) if py is None else p.state.update(py=py)
            p.source = root / py if py else None
            set_guide(p)
        p.write_state()
        if v.get("made"):      # 保存したときの対応をそのまま戻す。ここで「今の .py から作った」とすると、ずれや手直しが隠れる
            p.state.update(v["made"])
            p.write_state()
        for n in v["files"]:
            if n.endswith(".py") and (root / f"{n}.txt").exists():      # 並べて残す写しも、戻した中身にする
                if (root / f"{n}.txt").read_bytes() not in ((root / n).read_bytes(),) and digest((root / f"{n}.txt").read_bytes()) != p.state.get("txt", {}).get(n):
                    p.keep([f"{n}.txt"])
                (root / f"{n}.txt").unlink()
        p.sync_py()
        if py and p.source:
            print("この版は、コードで直していた頃のもの。直すのは 作成_….py.txt だけになる。Excel を直接直すなら、先に code --end")
        print(f"版 {v['n']} の中身に戻した（{'、'.join(v['files'])}）" + (f"。戻す前の中身の控え: {kept}" if kept else ""))
        if v["kind"] == WIP:
            print("これは点検前の控え。続けて直すか、このままでよければ done を動かして仕上げる")
            return 0
        return finish(Project(root), f"版 {v['n']} に戻した", None)
    if a.cmd in ("save", "done") and not a.message.strip():
        raise Stop("何をなぜ変えたかを書く")
    if a.cmd == "save" and a.wip:      # 壊れて開けないブックや動かない .py でも控えられるよう、中身は読まない
        if not p.dirty():
            print("前の版から変わっていない")
            return 0
        print(f"途中の控えとして残した: 版 {p.save(a.message, WIP, [])}（点検していない。渡さない）")
        return 0
    if a.cmd == "code":
        return to_code(p, a.end, a.keep_book)
    if a.cmd == "done":
        return finish(p, a.message, a.removed_ok)
    if a.cmd == "brief" and a.code:
        print(code_brief(p, a.code, a.page, a.max))
        return 0
    book = p.build()
    if a.cmd == "ok":
        code = ok(p, book, a.cells, a.was)
        if message := p.state.get("waiting"):      # 本人の答えを待っていた直しを、そのまま仕上げる
            print()
            code = finish(Project(root), message["message"], message.get("removed_ok"))
            if not code:
                print("\nこれで仕上がった。もう一度 done を動かさなくてよい")
            return code
        if set(p.dirty()) == {SPEC} and p.version()["kind"] != WIP:      # 数字を覚えただけなら、そのまま版にする
            for i in review_items(p, read_spec(root)[1], book):
                p.state["confirmed"].setdefault(i.id, []).append(confirmation(i, read_spec(root)[1], book, "本人が合っていると言った", datetime.datetime.now().strftime("%Y-%m-%d %H:%M")))
            p.state.pop("placed", None)
            old, n = p.results(), p.save("本人が合っていると言った数字を覚えた: " + "、".join(getattr(p, "learned", None) or a.cells), "合格", [])
            if old is not None:
                p.keep_results(book, {c: v for c, v in old.items()})
        elif not code and p.dirty():
            a.unfinished = True
            print("■ まだ仕上がっていない。ブックの直しが版になっていないので、続けて done \"何をなぜ変えたか\" を動かす")
        return code
    rules, items = read_spec(root)
    if a.cmd == "trace":
        print(trace(p, book, a.cells, a.page, a.max))
        return 0
    if a.cmd == "brief":
        if a.files:
            print(write_files(p, book, rules, items, a.ask, a.id or [], a.max))
        elif a.cell:
            print(cell_brief(p, book, items, a.cell, a.page, a.max))
        elif a.find:
            print(find_brief(book, items, a.find, a.page, a.max))
        else:
            print(brief(p, book, rules, items, a.ask, a.id or [], a.max, a.page))
            if not a.id and a.page == 1:
                print(start_notes(p, book, items))
        return 0
    if a.cmd == "confirm":
        *ids, note = a.words
        if not ids or re.fullmatch(r"R\d[\w-]*", note):
            raise Stop('confirm R2 [R3 …] "何をどう確かめたか" の形で書く')
        if missing := [x for x in ids if x not in {i.id for i in items}]:
            raise Stop(f"{SPEC} に {'、'.join(missing)} が無い")
        if len(note.strip()) < 5:
            raise Stop("何をどう確かめたかを書く")
        done = [i for i in items if i.id in ids]
        for item in done:
            p.state["confirmed"].setdefault(item.id, []).append(
                confirmation(item, items, book, note, datetime.datetime.now().strftime("%Y-%m-%d %H:%M")))
        with open(p.at("LOG.md"), "a", encoding="utf-8") as f:
            f.write("".join(f"- 確認 {i.id} {i.title}: {note}\n" for i in done))
        p.write_state()
        print("記録した: " + "、".join(f"{i.id} {i.title}" for i in done))
        return 0
    if a.cmd == "check":
        code = report(*check(p, book, items, a.removed_ok))
        if p.vals is not None:
            p.keep_latest(book, p.vals)
            print("\n".join(result_changes(p, book, items, p.vals)[0]))
        return code
    ch, dep, must, maybe, named = impact(p, book, items)
    gone = moves(p.base_book, book, ch)
    came = set(gone.values())
    left = {c: v for c, v in ch.items() if not ((c in gone and (c not in book.cells or c in came)) or (c in came and c not in p.base_book.cells))}
    lines = [f"変わったセル {len(ch)}・影響を受ける式 {len(dep)}", *named]
    if gone:
        lines.append(f"うち、行や列がずれて場所が移っただけのセル {len(gone)} 個（下には載せない）: " + "、".join(f"{a1(c)} → {a1(d)}" for c, d in sorted(gone.items())[:4]) + (" ほか" if len(gone) > 4 else ""))
    lines += show_changes(left, 30 if a.cmd == "impact" else 20)
    if a.cmd == "impact":
        print("\n".join(lines))
        if dep:
            print("\n影響を受ける式（ここの結果が変わりうる）")
            for s, n in collections.Counter(c[0] for c in dep).items():
                bs = [box_text(b) for b, _ in groups([c for c in dep if c[0] == s])]
                print(f"  {s} {n} 個: {'、'.join(bs[:8])}{' ほか' if len(bs) > 8 else ''}")
        touched = [f"{k[0]}!{k[1]}" for k in book.rules if any(inside(c, b) for b in book.rule_refs(k)[0] for c in [*ch, *dep])]
        if touched:
            print(f"候補や条件が変わりうる入力規則: {'、'.join(touched[:10])}")
        print("\n見直す設計項目（中身が変わった → 見直して confirm）")
        only = text_only(p, book, items, ch)
        print("\n".join(f"  {i.id} {i.title}" for i in must if i not in only) or "  なし")
        if only:
            print(f"設計書の文だけが変わった項目（中身は前の版のまま。説明が合うかだけを見る）: {'、'.join(i.id for i in only)}")
        print("結果が変わりうる設計項目（式は同じ。数字が妥当かを見る）")
        print("\n".join(f"  {i.id} {i.title}" for i in maybe) or "  なし")
        if below := below_changed_text(p, items, book):
            print("もとになる項目の文章が変わった設計項目（説明や決まりが今も合うかを見て confirm）")
            print("\n".join(f"  {i.id} {i.title}" for i in below))
        blind = {o for c in book.formulas for o in book.refs(c)[1] if o.startswith("追えない")}
        if blind:
            print(f"たどれていない参照がある（影響先に漏れがありうる）: {'、'.join(sorted(blind)[:5])}")
        return 0
    # save
    if not p.dirty() and p.version()["kind"] != WIP:
        print("前の版から変わっていない")
        return 0
    if not ch and not named:
        lines = ["セルの値・式は変わらない（見た目・設計書・.py だけの変更）"]
    ng, un, warn = check(p, book, items, a.removed_ok)
    code = report(ng, un, warn)
    if code:
        print("保存していない。直してからやり直す（途中の控えを残すだけなら --wip）")
        return code
    moved, every = result_changes(p, book, items, p.vals) if p.vals is not None else ([], [])
    for k in ("waiting", "moved_tests", "fine", "old_book", "placed"):
        p.state.pop(k, None)
    n = p.save(a.message, "合格", lines + moved + [f"注意: {w}" for w in warn])
    if p.vals is not None:
        p.keep_results(book, p.vals)
    saved = f"保存した: 版 {n}（写しは {p.shown}{n:04d}_*）"
    if every:
        p.at(f"{n:04d}_results.txt").write_text("\n".join(every) + "\n", encoding="utf-8")
        moved.append(f"全部は {p.shown}{n:04d}_results.txt。この前後の数字を、そのまま本人への報告に載せる")
    if moved:
        print("\n".join(moved))
    macro_steps(p, n)
    print(saved)
    return 0


def main(argv: list[str] | None = None) -> int:
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, "reconfigure"):
            # 端末以外（AI やファイル）へは UTF-8 で出す。端末で出せない文字があっても止まらない
            s.reconfigure(errors="replace") if s.isatty() else s.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--book", dest="target", help="直すブックの名前。このフォルダで管理しているブックと違えば止まる")
    sub = ap.add_subparsers(dest="cmd", required=True, metavar="操作")

    def add(name, *args):
        q = sub.add_parser(name)
        for names, kw in args:
            q.add_argument(*names, **kw)
    add("init", (["book"], {}), (["--py"], {}))
    add("brief", (["ask"], {"nargs": "?", "default": "（書いていない）"}), (["--id"], {"nargs": "+"}), (["--page"], {"type": int, "default": 1}), (["--cell"], {"nargs": "+"}),
        (["--find"], {"nargs": "+"}), (["--code"], {"nargs": "+"}), (["--files"], {"action": "store_true"}), (["--max"], {"type": int, "default": PAGE}))
    add("impact")
    add("trace", (["cells"], {"nargs": "+"}), (["--page"], {"type": int, "default": 1}), (["--max"], {"type": int, "default": PAGE}))
    add("fix")
    add("done", (["message"], {}), (["--removed-ok"], {"metavar": "理由"}))
    add("code", (["--end"], {"action": "store_true"}), (["--keep-book"], {"action": "store_true"}))
    add("ok", (["cells"], {"nargs": "+"}), (["--from"], {"dest": "was", "metavar": "元の場所"}))
    add("confirm", (["words"], {"nargs": "+"}))
    add("check", (["--removed-ok"], {"metavar": "理由"}))
    add("save", (["message"], {}), (["--wip"], {"action": "store_true"}), (["--removed-ok"], {"metavar": "理由"}))
    add("log")
    add("diff", (["old"], {"nargs": "?", "type": int}), (["new"], {"nargs": "?", "type": int}), (["--all"], {"action": "store_true"}))
    add("restore", (["version"], {"type": int}))
    try:
        a = ap.parse_args(argv)
        state = Path.cwd() / f"{HISTORY}_state.json"
        started = state.exists()
        code = command(a)
        if state.exists():
            write_pack(Path.cwd())
            if a.cmd in ("done", "restore") and code and not json.loads((Path.cwd() / f"{HISTORY}_state.json").read_text(encoding="utf-8"))["versions"][-1]["message"].endswith("計算し直すのを待っている）") and not json.loads((Path.cwd() / f"{HISTORY}_state.json").read_text(encoding="utf-8")).get("waiting"):
                print("\n■ まだ、残る場所へ保存しない（直しきれずに終わるときは、前の合格版のまま残しておく）")
            elif not getattr(a, "unfinished", False) and (a.cmd in ("init", "save", "done", "ok", "code", "restore") or not started):
                print("\n" + to_keep(Path.cwd()))
        sys.stdout.flush()
        return code
    except Stop as e:
        print(f"止めた: {e}", file=sys.stderr)
        return 1
    except BrokenPipeError:      # 出力を head などで途中までしか読まなかった。記録は書き終えている
        sys.stdout = open(os.devnull, "w")
        return 1
    except PermissionError as e:
        print(f"止めた: {e.filename} に書けない。Excel で開いていたら閉じてからやり直す", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
