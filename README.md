# code-support

AI に Excel の作成と修正を任せるための道具。

| フォルダ | 目的 |
|---|---|
| [excel-to-py](excel-to-py/README.md) | 今ある Excel を、AI が読んで直せる .py に変える |
| [excel-harness](excel-harness/README.md) | AI が Excel を直すたびに、影響・点検・版の履歴を回し、壊れたものを通さない |

## 組み合わせて使う
1. 作業するフォルダに、元の Excel と `xlsx2py.py`・`excel_harness.py` を置く。
2. `python xlsx2py.py ブック.xlsx 作成.py` で .py にする。
3. `python excel_harness.py init ブック.xlsx --py 作成.py` で始める。以後は .py を直す。

変換できない部品（ピボット・図形など）があるブックや、人が値を入れるブックは、2 を飛ばして `init ブック.xlsx` で始め、.xlsx を直接直す。
必要なもの: Python（3.12 で確認。3.9 以上で動く）、`pip install openpyxl`、LibreOffice（計算の確認に使う。24.2.7.2 で確認）。テストは `python -m pytest`。
