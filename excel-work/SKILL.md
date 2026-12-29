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
FIRST = False            # このブックの管理を初めて始めるときだけ True
TOP = "/mnt/data"        # 渡したファイルが置かれる場所。違えば変える
found = lambda name: sorted(glob.glob(f"{TOP}/**/{name}", recursive=True), key=lambda p: (p.count("/"), p))
if not found(BOOK) or not found("excel_harness.py*"):
    sys.exit("渡したファイルが見つからない: " + ", ".join(found("*.*")[:50]))
os.chdir(os.path.dirname(found(BOOK)[0]))
if not FIRST and not os.path.exists("history_pack.txt"):
    sys.exit("ブックと同じ場所に history_pack.txt が無い。残る場所にあれば、一緒に渡す（無いまま続けると、前の履歴が消える）。本当に初めてなら FIRST = True にする。見つかったもの: " + ", ".join(found("history_pack.txt")))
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
**ファイルを渡し直すと、直したブックが前のものに戻る。** 直す・`done`・`ok` は、上のコードの最後の `run("brief", …)` を次に置き換え、1回の実行の中で続ける。終わったら、すぐ「残すファイル」を保存する。
```python
run("log")      # 前の会話の続きや、古いブックを渡していないかが出る。「注意」が出たら、直す前にそれに従う
sys.path.insert(0, "."); import excel_harness, openpyxl
wb = openpyxl.load_workbook(BOOK)
# ここで直す
wb.save(BOOK)
run("done", "何をなぜ変えたか")
```

## 手順
1. **読む**: `brief "頼まれたこと"`。できた `AGENTS.md` も読む。大きいブックは索引だけが出るので、`brief --id R2 --page 2`・`brief --cell 集計!B2:D9`・`brief --find 言葉` で要る所を読む。最後に「―― 終わり」の行が無ければ、途中で切れている。
2. **数字を聞く**: 「本人に聞く」に出た数字を見せ、「合っていますか」と聞く。合っていると言われたものは、**直す前に**全部 `ok まとめ!C9 まとめ!E9` で覚える。これから変わる数字でも覚えてよい（入力の値を変えただけ、行を足して範囲を広げただけなら、`done` が自動で更新して前後を出す。ほかの理由で動いたら聞く）。
3. **直す**: 索引に「式に直接書かれている数」が出て、頼まれた変更と同じ意味なら（率を変えるのに、1行だけ古い率が直接書いてあるなど）、そこも一緒に直して本人に伝える。意味が違うかもしれないときは、直さずに聞く。
4. **仕上げる**: `done "何を変えたか"`。✕ が出たら直して、もう一度 `done`。？ が出たら、そのまま本人に見せて聞く（数字が変わったが合っているか、足した行をこの合計に入れるか、など）。**聞かずに `ok` しない。** ただし、足した行を合計に入れ忘れたと分かったら、直してもう一度 `done`。 答えを待つ間も、先に 6 の保存をする（途中の控えが入っている）。よいと言われたら、`ok …` だけで仕上がる。
5. **見せる**: `done` が出した「変えた所」「変わった数字」「覚えている数字」「気をつけること」を、省かずに本人へ見せる。データを足したのに「覚えている数字」が（変わらない）なら、範囲や集計への入れ忘れを疑って見直す。
6. **残す**: 最後に出る「残すファイル」（ブックと `history_pack.txt`。ブックを変えていなければ後者だけ）を、残る場所へファイルごと上書き保存し、一覧を見せる。`history_pack.txt` の中身は読まない・書き写さない。`.py` が保存されない環境では、残したい `.py` に `.txt` を付ける。 **一覧の時刻か大きさが変わったのを見てから「保存した」と言う。**

- 動かないときは、直し始めずに、出たエラーをそのまま本人に見せる。動かしたふりをしない。
- 頼みごとがまだ無いとき（「管理を始めて」「SKILL.md を進めて」だけ）: 1 と 2 と 6 をして、「何を直しますか」と聞く。ブックは直さない。本人に聞くのは数字が合っているかだけ。設計書（`spec.md`）の「内容」や「入力の候補」は、埋めなくてよいし、聞かない。
- 「続きをして」「合ってる。仕上げて」と言われたとき: まず `brief "続き"`。「本人の答えを待っている」と出たら、そこに書いてある `ok …` を動かす。
- 前に戻す: `log` で版を見て `restore 版` → `done "版 N に戻した"` → 残すファイルを保存。
- 覚えた数字の場所を移したときは `ok 新しい場所 --from 元の場所`。本人が「もう要らない」と言って消したものは、`done "…" --removed-ok "本人の言葉"`。

## 大きく作り直すとき（多くのシートを一度に変える、並べ替える、統合する）
数か所の直しや、1行足すだけなら使わない（上の手順のほうが早い）。Python には `xlsx2py.py.txt` も渡す。
1. 上の 1 と 2（読む・数字を聞く）。まだ done していない変更があれば、先に `done`。
2. `code`: ブックを、作り直すコード（`作成_….py.txt`。大きければシートごとに分かれる）にする。ピボット・図形など、コードにできないものがあれば止まるので、そのときは Excel を直接直す。
3. 直すのは `作成_….py.txt` だけ。全部を読まない。`brief --code 集計!B8` か `brief --code 言葉` で、直す行だけを引く。書式・結合の行も出る。
4. 1つ変えるごとに `done`。ブックは自動で作り直される。この間、本人は Excel に手で入力しない。
5. 終わったら `code --end`。Excel を直接直す形に戻る。覚えた数字と履歴はそのまま続く。
途中で会話が変わっても、残すのは同じ2つでよい（コードも `history_pack.txt` に入っている）。

## 新しく作るとき
作成.py を書く（保存先は `sys.argv[1]`）→ `init ブック.xlsx --py 作成.py` → 上と同じ。

`.xlsm` は扱えない。本人に Excel で `.xlsx` として保存してもらい、マクロは `vba_名前.txt` に写す。詳しいことは `README.md`。
