# code-support

AI に Excel（.xlsx）の作成と修正を任せるための道具。

| 場所 | 中身 |
|---|---|
| [excel-work/SKILL.md](excel-work/SKILL.md) | AI が最初に読む手順。skill としてそのまま使える |
| [excel-work/README.md](excel-work/README.md) | 目的・役割・詳しい使い方 |
| `excel-work/excel_harness.py` | 影響・点検・版の履歴を回し、点検に通らないものを合格の版にしない |
| `excel-work/xlsx2py.py` | 今ある Excel を、AI が読んで直せる .py に変える |
| `tests/` | テスト。乱数で作ったブックと変更での試験も含む |

使う環境へは `excel-work` フォルダを1つ写す。
必要なもの: Python（3.12 で確認。3.9 以上で動く）、`pip install openpyxl`、LibreOffice（計算の確認に使う。24.2.7.2 で確認）。
テスト: `python -m pytest`。乱数試験を増やすときは `RANDOM_TRIALS=20 python -m pytest tests/test_random.py`。
