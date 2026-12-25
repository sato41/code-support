"""乱数でブックと変更を作り、正解を（ハーネスとも LibreOffice とも別の計算で）出す。test_random.py が使う。"""
import copy
import random

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

SHEETS = ["入力", "損益", "1月", "集計 表", "Sum-Up", "まとめ", "Rates"]
ERR = "#DIV/0!"


def q(sheet):
    return sheet if sheet in ("入力", "損益", "まとめ", "Rates", "集計") else f"'{sheet}'"


class Model:
    """cells: (シート, 行, 列) → 値、または (式の文字, 計算のしかた)。計算のしかたは入れ子の組で、下の value が解く。"""

    def __init__(self, seed):
        self.rnd = r = random.Random(seed)
        self.cells, self.names, self.rules, self.chart, self.formats = {}, {}, {}, True, {}
        self.sheets = r.sample(SHEETS, r.randint(3, 6))
        self.columns = []      # でき上がった列 (シート, 列, 最後の行)。式は、先にできた列だけを見るので循環しない
        self.made = {}      # 式の列 → それより先にあった列の数
        self.last = {}
        for s in self.sheets:
            n = self.last[s] = r.randint(5, 12)
            for i in range(2, n + 1):
                self.cells[(s, i, 1)] = f"{s[0]}{i}"
                self.cells[(s, i, 2)] = r.randint(1, 99)
            self.columns.append((s, 2, n))
        for i in range(r.randint(1, 3)):
            s, c, n = r.choice(self.columns)
            self.names[f"範囲_{i}"] = (s, 2, c, r.randint(3, n), c)
        for _ in range(r.randint(3, 9)):
            s = r.choice(self.sheets)
            c = max(k[2] for k in self.cells if k[0] == s) + 1
            self.made[(s, c)] = len(self.columns)
            kind = r.randrange(5)
            a, b = r.choice(self.columns), r.choice(self.columns)
            for i in range(2, self.last[s] + 1):
                if kind == 0:      # 下へコピーした形
                    self.cells[(s, i, c)] = self.arith(s, (a[0], min(i, a[2]), a[1]), (b[0], min(i, b[2]), b[1]))
                else:
                    self.cells[(s, i, c)] = self.formula(s, self.columns)
            self.columns.append((s, c, self.last[s]))
        s = r.choice(self.sheets)
        self.rules[(s, f"B2:B{self.last[s]}")] = ("whole", "between", "1", "99")
        t = r.choice(self.columns)
        self.rules[(r.choice(self.sheets), "Z1")] = ("list", None, f"{q(t[0])}!${L(t[1])}$2:${L(t[1])}${t[2]}", None)

    # ---- 式を作る
    def ref(self, home, cell):
        s, r, c = cell
        d1, d2 = self.rnd.choice(["", "$"]), self.rnd.choice(["", "$"])
        return ("" if s == home else q(s) + "!") + f"{d1}{L(c)}{d2}{r}"

    def area(self, home, box):
        s, r1, c1, r2, c2 = box
        return ("" if s == home else q(s) + "!") + f"{L(c1)}{r1}:{L(c2)}{r2}"

    def arith(self, home, a, b):
        k = self.rnd.randint(2, 9)
        return f"={self.ref(home, a)}+{self.ref(home, b)}*{k}", ("arith", a, b, k)

    def formula(self, home, columns):
        r = self.rnd

        def cell():
            s, c, n = r.choice(columns)
            return (s, r.randint(2, n), c)

        def box():
            s, c, n = r.choice(columns)
            a, b = sorted((r.randint(2, n), r.randint(2, n)))
            return (s, a, c, b, c)
        kind = r.randrange(8)
        a, b, c, k = cell(), cell(), cell(), r.randint(1, 60)
        if kind == 0:
            return self.arith(home, a, b)
        if kind == 1:
            x = box()
            fn = r.choice(["SUM", "MAX", "MIN"])
            return f"={fn}({self.area(home, x)})", (fn, x)
        if kind == 2:
            return f"=IF({self.ref(home, a)}>{k},{self.ref(home, b)},{self.ref(home, c)})", ("if", a, k, b, c)
        if kind == 3:
            x = box()
            return f'=SUMIF({self.area(home, x)},">{k}")', ("sumif", x, k)
        if kind == 4:
            s = r.choice(self.sheets)
            n, i = self.last[s], r.randint(2, self.last[s])
            t = self.cells[(s, i, 1)]
            return f'=INDEX({self.area(home, (s, 2, 2, n, 2))},MATCH("{t}",{self.area(home, (s, 2, 1, n, 1))},0))', ("match", s, n, t)
        if kind == 5:
            usable = [n for n, x in self.names.items() if any((x[0], x[2]) == y[:2] for y in columns)]
            if usable:
                n = r.choice(usable)
                return f"=SUM({n})+{k}", ("name", n, k)
        if kind == 6:
            return f"=ROUND({self.ref(home, a)}/7,2)", ("round", a)
        return f"=({self.ref(home, a)}+{self.ref(home, b)})*2-{self.ref(home, c)}", ("three", a, b, c)

    # ---- 正解の計算
    def values(self):
        memo = {}

        def get(cell):
            if cell not in memo:
                v = self.cells.get(cell)
                memo[cell] = run(v[1]) if isinstance(v, tuple) else v
            return memo[cell]

        def num(cell):
            v = get(cell)
            if v == ERR:
                raise ZeroDivisionError
            return 0 if v is None else v

        def many(x):
            got = [get((x[0], i, j)) for i in range(x[1], x[3] + 1) for j in range(x[2], x[4] + 1)]
            if ERR in got:
                raise ZeroDivisionError
            return [v for v in got if isinstance(v, (int, float))]

        def run(t):
            try:
                k = t[0]
                if k == "arith":
                    return num(t[1]) + num(t[2]) * t[3]
                if k in ("SUM", "MAX", "MIN"):
                    return {"SUM": sum, "MAX": max, "MIN": min}[k](many(t[1]) or [0])
                if k == "if":
                    return num(t[3]) if num(t[1]) > t[2] else num(t[4])
                if k == "sumif":
                    got = [get((t[1][0], i, t[1][2])) for i in range(t[1][1], t[1][3] + 1)]
                    return sum(v for v in got if isinstance(v, (int, float)) and v > t[2])
                if k == "match":
                    return num(next((t[1], i, 2) for i in range(2, t[2] + 1) if self.cells.get((t[1], i, 1)) == t[3]))
                if k == "name":
                    return sum(many(self.names[t[1]])) + t[2]
                if k == "round":
                    v = num(t[1]) / 7
                    return float(f"{abs(v) + 1e-9:.2f}") * (1 if v >= 0 else -1)
                if k == "three":
                    return (num(t[1]) + num(t[2])) * 2 - num(t[3])
                return ERR
            except ZeroDivisionError:
                return ERR
        for c in self.cells:
            get(c)
        return {c: v for c, v in memo.items() if c in self.cells}

    # ---- 変える
    def change(self, kind):
        """kind の変更を1つ加えた写しを返す。できなければ None。"""
        m = copy.deepcopy(self)
        r = m.rnd
        forms = [c for c, v in m.cells.items() if isinstance(v, tuple)]
        numbers = [c for c, v in m.cells.items() if isinstance(v, int)]
        if kind == "数値":
            c = r.choice(numbers)
            m.cells[c] += r.randint(1, 50)
        elif kind == "式":
            c = r.choice(forms)
            new = m.formula(c[0], m.columns[:m.made[(c[0], c[2])]])
            if new[1] == m.cells[c][1]:
                return None
            m.cells[c] = new
        elif kind == "式を値に":
            c = r.choice(forms)
            m.cells[c] = self.values()[c]
        elif kind == "消す":
            c = r.choice(numbers)
            del m.cells[c]
        elif kind == "名前":
            n = r.choice(list(m.names))
            s, r1, c1, r2, c2 = m.names[n]
            m.names[n] = (s, r1, c1, r2 - 1, c2)
        elif kind == "入力規則":
            k = next(iter(m.rules))
            m.rules[k] = ("whole", "between", "1", str(r.randint(100, 999)))
        elif kind == "グラフ":
            m.chart = False
        elif kind == "割り算":
            c = r.choice(forms)
            m.cells[c] = ("=1/0", ("err",))
        elif kind == "見た目":
            m.formats[r.choice(numbers)] = "0.000"
        elif kind != "何もしない":
            raise ValueError(kind)
        return m

    def seen_by(self, sheet):
        """sheet の式が直接見ている、ほかのシート。"""
        out = set()
        for c, v in self.cells.items():
            if c[0] == sheet and isinstance(v, tuple):
                t = v[1]
                out |= {x[0] for x in t if isinstance(x, tuple)} | {self.names[x][0] for x in t if x in self.names} | ({t[1]} if t[0] == "match" else set())
        return out - {sheet}

    def save(self, path):
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for s in self.sheets:
            wb.create_sheet(s)
        for (s, r, c), v in self.cells.items():
            wb[s].cell(r, c, v[0] if isinstance(v, tuple) else v)
        for (s, r, c), f in self.formats.items():
            wb[s].cell(r, c).number_format = f
        for n, (s, r1, c1, r2, c2) in self.names.items():
            wb.defined_names[n] = DefinedName(n, attr_text=f"{q(s)}!${L(c1)}${r1}:${L(c2)}${r2}")
        for (s, where), (t, op, f1, f2) in self.rules.items():
            dv = DataValidation(type=t, operator=op, formula1=f1, formula2=f2)
            dv.add(where)
            wb[s].add_data_validation(dv)
        if self.chart:
            ws, ch = wb[self.sheets[0]], BarChart()
            ch.add_data(Reference(ws, min_col=2, min_row=2, max_row=5))
            ws.add_chart(ch, "AB2")
        wb.save(path)

    # ---- 正解
    def text(self, c):
        v = self.cells.get(c)
        return v[0] if isinstance(v, tuple) else v

    def answer(self, new):
        """(中身が変わったセル, 計算結果が変わった式)"""
        a, b = self.values(), new.values()
        wrote = {c for c in self.cells.keys() | new.cells.keys() if self.text(c) != new.text(c) or self.formats.get(c) != new.formats.get(c)}
        moved = {c for c, v in new.cells.items() if isinstance(v, tuple) and c not in wrote and a.get(c) != b.get(c)}
        return wrote, moved


KINDS = ["数値", "式", "式を値に", "消す", "名前", "入力規則", "グラフ", "割り算", "見た目", "何もしない"]
