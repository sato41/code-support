---
name: excel-work
description: Excel（.xlsx）を作る・直す・大きく作り直すときの手順と道具。変えた所と変わった数字を必ず出し、壊れたら止め、前の版に戻せる。「Excel を作って」「この Excel を直して」「大きく改修して」「管理を始めて」「前の版に戻して」と言われたときに使う。中身を読む・集計するだけのときは使わない。
---
**本人がすることは2つだけ: 直したいことを言う、数字が合っているかに答える。** 残りは全部、AI が次の順で行う。
この文書や道具の .py は書き直さない。「SKILL.md を進めて」は「この手順でブックの作業をして」という意味。

```
brief "頼まれたこと"   読む（初めてなら、ここで履歴も始まる）
（直す）
done "何を変えたか"     点検・記録・保存まで済む。「できた（版 N）」が出れば終わり
```

## 動かし方
コマンド画面があれば、ブックのある場所で `python excel_harness.py.txt brief "…"`（`.txt` が付いていない名前でも、`python3` でも同じ）。

**Python だけ使えるとき、または「ファイルが残る場所」と「Python が動く場所（`/mnt/data` など）」が別のとき:**
道具（スキルのフォルダ）とブック（作業のフォルダ）は、別のフォルダにあってよい。Python に、ブック・同じ場所の `history_pack.txt`（あれば）・スキルのフォルダの `excel_harness.py.txt`（大きな改修なら `xlsx2py.py.txt` も）を渡し、次をそのまま動かす。道具がブックの場所へ集まる。直す作業も Python の中でする。
```python
import subprocess, sys, glob, os, shutil
BOOK = "ブック.xlsx"      # 直すブックの名前に変える
TOP = "/mnt/data"        # 渡したファイルが置かれる場所。違えば変える
found = lambda name: sorted(glob.glob(f"{TOP}/**/{name}", recursive=True), key=lambda p: (p.count("/"), p))
if not found(BOOK) or not found("excel_harness.py*"):
    sys.exit("渡したファイルが見つからない: " + ", ".join(found("*.*")[:50]))
os.chdir(os.path.dirname(found(BOOK)[0]))
for t in ("excel_harness.py", "xlsx2py.py"):      # 道具を、ブックと同じ場所に置く
    for p in [p for p in found(t + "*") if os.path.dirname(p) != os.getcwd()][:1]:
        shutil.copyfile(p, t); shutil.copyfile(p, t + ".txt")
def run(*a):
    tool = "excel_harness.py" if os.path.exists("excel_harness.py") else "excel_harness.py.txt"
    r = subprocess.run([sys.executable, tool, *a], capture_output=True, text=True, encoding="utf-8")
    print(r.stdout, r.stderr, "終了コード", r.returncode)
print(os.getcwd(), os.listdir("."))
run("brief", "頼まれたことをそのまま書く")
```
1回の実行に時間の上限（約120秒など）があれば、命令は1回に1つずつ。

## 手順
1. **読む**: `brief "頼まれたこと"`。できた `AGENTS.md` も読む。大きいブックは索引だけが出るので、`brief --id R2 --page 2`・`brief --cell 集計!B2:D9`・`brief --find 言葉` で要る所を読む。最後に「―― 終わり」の行が無ければ、途中で切れている。
2. **数字を聞く**: 「本人に聞く」に出た数字を見せ、「合っていますか」と聞く。合っていると言われたものだけ `ok まとめ!C9 まとめ!E9` で覚える。答えを待つ間も、直す作業は進めてよい。
3. **直す**: openpyxl で直す（コードの先頭に `sys.path.insert(0, "."); import excel_harness`）。
4. **仕上げる**: `done "何を変えたか"`。✕ が出たら直して、もう一度 `done`。
5. **見せる**: `done` が出した「変えた所」「変わった数字」「気をつけること」を、省かずに本人へ見せる。
6. **残す**: 最後に出る「残すファイル」（ブックと `history_pack.txt` の2つ）を、残る場所へファイルごと上書き保存し、一覧を見せる。`history_pack.txt` の中身は読まない・書き写さない。`.py` が保存されない環境では、残したい `.py` に `.txt` を付ける。

- 動かないときは、直し始めずに、出たエラーをそのまま本人に見せる。動かしたふりをしない。
- 頼みごとがまだ無いとき（「管理を始めて」「SKILL.md を進めて」だけ）: 1 と 2 と 6 をして、「何を直しますか」と聞く。ブックは直さない。
- 前に戻す: `log` で版を見て `restore 版`。

## 大きく作り直すとき（多くのシートを一度に変える、並べ替える、統合する）
1. `python xlsx2py.py.txt ブック.xlsx 作成.py` で、ブックを作り直すコードにする。大きければ、シートごとのファイルに自動で分かれる。
   「変換できないもの」「元との違い」が両方「なし」のときだけ、この方法を使う。どちらかがあれば、上の手順で Excel を直接直す。
2. `init ブック.xlsx --py 作成.py`、続けて `brief "頼まれたこと"`。数字を聞いて `ok` で覚える（作り直しで壊れたかは、これで分かる）。
3. 直すのは `作成….py.txt` だけ。全部を読まない。`brief --code 集計!B8` か `brief --code 言葉` で、直す行だけを引く。
4. 1つ変えるごとに `done`。ブックは自動で作り直される。この間、本人は Excel に手で入力しない。
5. 終わったら、できたブックだけを新しい場所へ移し、上の手順で Excel を直接管理する形に戻す。

## 新しく作るとき
作成.py を書く（保存先は `sys.argv[1]`）→ `init ブック.xlsx --py 作成.py` → 上と同じ。

`.xlsm` は扱えない。本人に Excel で `.xlsx` として保存してもらい、マクロは `vba_名前.txt` に写す。詳しいことは `README.md`。
