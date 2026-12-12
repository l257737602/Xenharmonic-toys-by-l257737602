# -*- coding: utf-8 -*-
"""
有理数 p/q 枚举器（tkinter UI + monzo 网格 xlsx 导出）

筛选条件：
  1. min_val <= p/q <= max_val
  2. p_min <= p <= p_max
  3. q_min <= q <= q_max
  4. p、q 的所有素因数 <= max_prime（monzo 意义下的光滑数；0 和 1 无素因数，视为满足）

新增功能：
  * 结果框上方的排序下拉：p/q 升/降、p 升/降、q 升/降（切换即时重排）
  * 每个素数可分配二维整数向量 v(p)=(x,y)，导出 xlsx：
      中心格放 r，每个分数 f 的偏移 = Σ monzo指数_e * v(p_e)
      （monzo 按 f = Π p^e 计，分子指数为正、分母为负，如 81/80 = [-4,4,-1>）
      目标格已有内容 -> 跳过该分数，并高亮那一格（红色）

运行：python rational_finder.py     xlsx 导出依赖 openpyxl（pip install openpyxl）
"""
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from fractions import Fraction
import threading

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_XLSX = True
except Exception:
    HAS_XLSX = False

# ============================================================================
#  默认参数 —— 想改初始值只动这一块，不用翻下面的 UI 代码
#  数值一律写成字符串（和界面输入框里看到的一模一样，支持 "1/3"、"0.25"）
#  prime_vecs 的键是素数字符串，值是 "x y" 两个整数（空格或逗号隔开）
# ============================================================================
DEFAULTS = {
    "min_val": "1",
    "max_val": "2",
    "p_min": "0",
    "p_max": "686",
    "q_min": "1",
    "q_max": "343",
    "max_prime": "7",
    "sort_by": "q 升序",
    "separator": "换行",
    "keep_dup": False,
    "show_frac": True,
    "center_r": "1/1",
    # 默认素因数向量映射
    "prime_vecs": {
        "2": "0 0",
        "3": "1 -1",
        "5": "1 2",
        "7": "2 2"
    }
}

# max_prime 超出 prime_vecs 表时用的兜底向量（表里有值一律以 DEFAULTS 为准）
FALLBACK_VEC = {11: (-2, -1), 13: (-2, 1), 17: (-3, -1),
                19: (-3, 1), 23: (-4, -1)}

# 下拉框可选值（sort_by / separator 必须在这里面，否则自动回落到第一项）
SORT_CHOICES = ["p/q 升序", "p/q 降序", "p 升序", "p 降序", "q 升序", "q 降序"]
SEP_CHOICES = ["换行", ", ", ",", " ", "Tab", ";", "|", "无"]

# ---------------------------------------------------------------- 数学部分

def sieve(limit):
    if limit < 2:
        return []
    is_p = bytearray([1]) * (limit + 1)
    is_p[0] = is_p[1] = 0
    for i in range(2, int(limit ** 0.5) + 1):
        if is_p[i]:
            is_p[i * i::i] = b"\x00" * len(range(i * i, limit + 1, i))
    return [i for i, b in enumerate(is_p) if b]


def smooth_numbers(lo, hi, primes):
    """[lo, hi] 内素因数全部取自 primes 的整数（含 0）"""
    if hi < 0:
        return []
    res = [0] if lo <= 0 else []
    start = max(lo, 1)
    if start <= hi:
        stack = [1]
        while stack:
            n = stack.pop()
            if n >= start:
                res.append(n)
            for p in primes:
                m = n * p
                if m <= hi:
                    stack.append(m)
        res = sorted(set(res))
    return res


def monzo_of(n, primes):
    """正整数 n 关于 primes 的指数列表；n<=1 全 0"""
    e = [0] * len(primes)
    if n <= 1:
        return e
    for i, p in enumerate(primes):
        while n % p == 0:
            n //= p
            e[i] += 1
    return e


def parse_num(s):
    """支持 '3/7'、'0.25'、'-2'"""
    s = str(s).strip()
    if not s:
        raise ValueError("空输入")
    return Fraction(s)


def find_rationals(min_val, max_val, p_lo, p_hi, q_lo, q_hi, max_prime, keep_dup=False):
    primes = sieve(max_prime)
    pcand = smooth_numbers(max(0, p_lo), p_hi, primes)
    qcand = [q for q in smooth_numbers(max(0, q_lo), q_hi, primes) if q != 0]
    seen, out = set(), []
    for p in pcand:
        for q in qcand:
            f = Fraction(p, q)
            if f < min_val or f > max_val:
                continue
            if keep_dup:
                out.append(f)
            elif f not in seen:
                seen.add(f)
                out.append(f)
    return out


SORT_MODES = {
    "p/q 升序": (lambda f: f, False),
    "p/q 降序": (lambda f: f, True),
    "p 升序":   (lambda f: (f.numerator, f), False),
    "p 降序":   (lambda f: (f.numerator, f), True),
    "q 升序":   (lambda f: (f.denominator, f), False),
    "q 降序":   (lambda f: (f.denominator, f), True),
}


def sort_rationals(lst, mode):
    key, rev = SORT_MODES.get(mode, (lambda f: f, False))
    return sorted(lst, key=key, reverse=rev)


# ---------------------------------------------------------------- xlsx 部分

def fmt_frac(f):
    if f == 0:
        return "0"
    return str(f.numerator) if f.denominator == 1 else f"{f.numerator}/{f.denominator}"


def export_xlsx(path, fracs, r, prime_vecs, primes, note=""):
    """
    按当前顺序依次把 fracs 放进网格；中心 (0,0) 放 r。
    冲突（该格已有内容）-> 跳过该分数，高亮该格。
    返回统计信息 dict
    """
    idx = {p: i for i, p in enumerate(primes)}
    # 预计算偏移
    offs = []
    for f in fracs:
        e = monzo_of(f.numerator, primes)
        ed = monzo_of(f.denominator, primes)
        e = [a - b for a, b in zip(e, ed)]
        x = y = 0
        for p, (vx, vy) in prime_vecs.items():
            k = e[idx[p]]
            if k:
                x += k * vx
                y += k * vy
        offs.append((x, y, f))

    grid = {}                      # (x,y) -> 第一个放进去的分数
    center = (0, 0)
    grid[center] = r               # 中心先占位（r 本身也算“已有东西”）
    placed, skipped, conflict = [], [], set()
    for x, y, f in offs:
        c = (x, y)
        if c in grid:
            skipped.append((f, c))
            conflict.add(c)        # 高亮被撞的那一格
        else:
            grid[c] = f
            placed.append(f)

    xs = [x for x, y in grid] + [0]
    ys = [y for x, y in grid] + [0]
    minx, maxx, miny, maxy = min(xs), max(xs), min(ys), max(ys)
    ncols, nrows = maxx - minx + 1, maxy - miny + 1

    wb = Workbook()
    ws = wb.active
    ws.title = "monzo grid"

    center_fill = PatternFill("solid", fgColor="FFE699")   # 中心 黄
    conflict_fill = PatternFill("solid", fgColor="FF7C80")  # 冲突 红
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for gy in range(nrows):
        y = maxy - gy                       # y 向上为正
        ws.row_dimensions[gy + 1].height = 24
        for gx in range(ncols):
            x = minx + gx
            c = ws.cell(row=gy + 1, column=gx + 1)
            c.border = border
            c.alignment = Alignment(horizontal="center", vertical="center")
            key = (x, y)
            if key in grid:
                c.value = fmt_frac(grid[key])
            if key == center:
                c.fill = center_fill
                c.font = Font(bold=True)
            elif key in conflict:
                c.fill = conflict_fill

    # 外侧坐标标注
    note_row = nrows + 2
    for gx in range(ncols):
        c = ws.cell(row=note_row, column=gx + 1, value=f"x={minx + gx}")
        c.font = Font(color="808080", size=9)
        c.alignment = Alignment(horizontal="center")
    for gy in range(nrows):
        c = ws.cell(row=gy + 1, column=ncols + 2, value=f"y={maxy - gy}")
        c.font = Font(color="808080", size=9)
    ws.cell(row=note_row, column=ncols + 2, value="y\\x").font = Font(color="808080", size=9)
    for gx in range(1, ncols + 1):
        ws.column_dimensions[get_column_letter(gx)].width = 10
    ws.column_dimensions[get_column_letter(ncols + 2)].width = 6
    ws.freeze_panes = None

    # 说明页
    ws2 = wb.create_sheet("info")
    rows = [["中心分数 r", str(r)],
            ["输入分数总数", len(fracs)],
            ["成功放入", len(placed)],
            ["因格子被占而跳过", len(skipped)],
            ["网格范围", f"x∈[{minx},{maxx}], y∈[{miny},{maxy}]（y 向上为正）"],
            ["颜色", "黄色=中心格 r；红色=发生碰撞的格子"],
            [], ["素数", "monzo 索引", "向量 x", "向量 y"]]
    for i, p in enumerate(primes):
        rows.append([p, i, prime_vecs[p][0], prime_vecs[p][1]])
    rows += [[], ["跳过的分数", "所在格(x,y)"]]
    for f, (x, y) in skipped:
        rows.append([fmt_frac(f), f"({x},{y})"])
    if note:
        rows += [[], ["排序方式", note]]
    rows += [[], ["monzo 约定", "f = Π p_i^e_i，分子指数正、分母指数负；81/80 = 2^-4·3^4·5^-1 → [-4,4,-1>"]]
    for row in rows:
        ws2.append(row)
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 16
    ws2.column_dimensions["C"].width = 10
    ws2.column_dimensions["D"].width = 10

    wb.save(path)
    return dict(total=len(fracs), placed=len(placed), skipped=len(skipped),
                minx=minx, maxx=maxx, miny=miny, maxy=maxy)


# ---------------------------------------------------------------- UI 部分

PAD = {"padx": 4, "pady": 3}


class App:
    def __init__(self, root):
        self.root = root
        root.title("有理数 p/q 枚举器  ·  排序 + monzo 网格导出")
        root.geometry("880x700")
        self.results = []
        self.vec_rows = {}
        self._vec_job = None

        pad = PAD

        # ---- 筛选条件
        top = ttk.LabelFrame(root, text="筛选条件")
        top.pack(fill="x", **pad)
        self.entries = {}
        fields = [
            ("min_val", "数值最小值", DEFAULTS["min_val"]),
            ("max_val", "数值最大值", DEFAULTS["max_val"]),
            ("p_min", "最小分子 p", DEFAULTS["p_min"]),
            ("p_max", "最大分子 p", DEFAULTS["p_max"]),
            ("q_min", "最小分母 q", DEFAULTS["q_min"]),
            ("q_max", "最大分母 q", DEFAULTS["q_max"]),
            ("max_prime", "最大素因数", DEFAULTS["max_prime"]),
        ]
        # 每行放 2 组（标签+输入框占 2 列），共 8 列；行号 0,1,2 连续排，不再跳行留空洞
        PER_ROW = 2
        for i, (key, label, default) in enumerate(fields):
            r, c = divmod(i, PER_ROW)
            ttk.Label(top, text=label).grid(row=r, column=c * 2, sticky="e", **pad)
            e = ttk.Entry(top, width=10)
            e.insert(0, default)
            e.grid(row=r, column=c * 2 + 1, sticky="w", **pad)
            self.entries[key] = e
        for c in range(PER_ROW * 2):          # 让各列随窗口伸缩，输入框不被挤掉
            top.grid_columnconfigure(c, weight=1 if c % 2 == 0 else 0)
        self.entries["max_prime"].bind("<KeyRelease>", lambda e: self.schedule_vec_refresh())

        # 复选框单独占一行（row=4），绝不压住 q_min / q_max / max_prime
        self.keep_dup = tk.BooleanVar(value=bool(DEFAULTS["keep_dup"]))
        self.show_frac = tk.BooleanVar(value=bool(DEFAULTS["show_frac"]))
        cb_row = (len(fields) + PER_ROW - 1) // PER_ROW
        ttk.Checkbutton(top, text="保留等值重复(1/2与2/4都留)", variable=self.keep_dup,
                        command=self.compute).grid(row=cb_row, column=0, columnspan=2 * PER_ROW,
                                                   sticky="w", **pad)
        ttk.Checkbutton(top, text="以 p/q 形式显示(否则小数)", variable=self.show_frac,
                        command=self.render).grid(row=cb_row + 1, column=0, columnspan=2 * PER_ROW,
                                                  sticky="w", **pad)

        # ---- 排序 + 分隔符（结果框上方）
        mid = ttk.LabelFrame(root, text="输出设置")
        mid.pack(fill="x", **pad)
        ttk.Label(mid, text="排序方式").grid(row=0, column=0, sticky="e", **pad)
        self.sort_cb = ttk.Combobox(mid, width=12, state="readonly", values=SORT_CHOICES)
        self.sort_cb.set(DEFAULTS["sort_by"] if DEFAULTS["sort_by"] in SORT_CHOICES else SORT_CHOICES[0])
        self.sort_cb.grid(row=0, column=1, sticky="w", **pad)
        self.sort_cb.bind("<<ComboboxSelected>>", lambda e: self.render())

        ttk.Label(mid, text="分隔符").grid(row=0, column=2, sticky="e", **pad)
        self.sep_cb = ttk.Combobox(mid, width=10, state="readonly", values=SEP_CHOICES)
        self.sep_cb.set(DEFAULTS["separator"] if DEFAULTS["separator"] in SEP_CHOICES else SEP_CHOICES[0])
        self.sep_cb.grid(row=0, column=3, sticky="w", **pad)
        self.sep_cb.bind("<<ComboboxSelected>>", lambda e: self.render())

        ttk.Label(mid, text="（排序切换即时生效；导出 xlsx 时按此顺序落格）",
                  foreground="gray").grid(row=0, column=4, sticky="w", **pad)

        # ---- 素因数向量
        vec = ttk.LabelFrame(root, text="素因数 → 二维整数向量（monzo 网格用；x y 填两个整数，空格或逗号隔开）")
        vec.pack(fill="x", **pad)
        head = ttk.Frame(vec)
        head.pack(fill="x")
        for t, w in (("素数", 6), ("向量 (x, y)", 16), ("素数", 6), ("向量 (x, y)", 16)):
            ttk.Label(head, text=t, width=w).pack(side="left", **pad)
        self.vec_body = ttk.Frame(vec)
        self.vec_body.pack(fill="x")
        bar = ttk.Frame(vec)
        bar.pack(fill="x")
        ttk.Button(bar, text="按最大素因数刷新素数表", command=self.refresh_vec_rows).pack(side="left", **pad)
        ttk.Label(bar, text="  中心分数 r =").pack(side="left")
        self.r_entry = ttk.Entry(bar, width=10)
        self.r_entry.insert(0, DEFAULTS["center_r"])
        self.r_entry.pack(side="left", **pad)
        ttk.Label(bar, text="向量初值取自源码顶部 DEFAULTS[\"prime_vecs\"]", foreground="gray").pack(side="left")

        # ---- 按钮
        btns = ttk.Frame(root)
        btns.pack(fill="x", **pad)
        ttk.Button(btns, text="开始计算", command=self.compute).pack(side="left", **pad)
        ttk.Button(btns, text="复制结果", command=self.copy).pack(side="left", **pad)
        ttk.Button(btns, text="导出 xlsx (monzo 网格)", command=self.export).pack(side="left", **pad)
        ttk.Button(btns, text="清空", command=lambda: (self.text.delete("1.0", "end"),
                                                    self.results.clear(),
                                                    self.status.config(text="已清空"))).pack(side="left", **pad)
        self.status = ttk.Label(root, text="就绪")
        self.status.pack(fill="x", **pad)

        # ---- 结果框
        box = ttk.LabelFrame(root, text="结果")
        box.pack(fill="both", expand=True, **pad)
        self.text = tk.Text(box, wrap="none", font=("Consolas", 10))
        sb = ttk.Scrollbar(box, orient="vertical", command=self.text.yview)
        self.text.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.text.pack(fill="both", expand=True)

        self.refresh_vec_rows()
        self.root.after(50, self.compute)   # 启动即按 DEFAULTS 算一遍，省得手点

    # ------------------------------------------------------------ 向量表
    def default_vec(self, p):
        """向量初值：先查 DEFAULTS["prime_vecs"]，没写则查 FALLBACK_VEC，再没有就 (0,0)"""
        cfg = {int(k): v for k, v in DEFAULTS.get("prime_vecs", {}).items()}   # 配置键是字符串，统一转 int
        if p in cfg:
            try:
                parts = str(cfg[p]).replace(",", " ").split() + ["0", "0"]
                return (int(parts[0]), int(parts[1]))
            except (ValueError, IndexError):
                pass
        return FALLBACK_VEC.get(p, (0, 0))

    def schedule_vec_refresh(self):
        if self._vec_job:
            self.root.after_cancel(self._vec_job)
        self._vec_job = self.root.after(400, self.refresh_vec_rows)

    def refresh_vec_rows(self):
        self._vec_job = None
        try:
            mp = int(self.entries["max_prime"].get())
        except ValueError:
            mp = 5
        primes = sieve(mp)
        old = {p: e.get() for p, e in self.vec_rows.items()}
        for w in self.vec_body.winfo_children():
            w.destroy()
        self.vec_rows = {}
        for i, p in enumerate(primes):
            row = ttk.Frame(self.vec_body)
            row.grid(row=i // 2, column=(i % 2) * 2, sticky="w")
            ttk.Label(row, text=str(p), width=6).pack(side="left", **PAD)
            dx, dy = self.default_vec(p)
            val = old.get(p, f"{dx} {dy}")
            e = ttk.Entry(row, width=16)
            e.insert(0, val)
            e.pack(side="left", **PAD)
            self.vec_rows[p] = e

    def get_vec_dict(self):
        out = {}
        for p, e in self.vec_rows.items():
            parts = e.get().replace(",", " ").split()
            parts += ["0", "0"]
            out[p] = (int(parts[0]), int(parts[1]))
        return out

    # ------------------------------------------------------------ 计算
    def compute(self):
        try:
            kw = {k: parse_num(v.get()) for k, v in self.entries.items()}
            kw["max_prime"] = int(kw["max_prime"])
            if kw["max_prime"] < 2:
                raise ValueError("最大素因数至少为 2")
            if kw["q_min"] < 0:
                raise ValueError("分母不能为负")
            if kw["p_min"] > kw["p_max"] or kw["q_min"] > kw["q_max"]:
                raise ValueError("最小/最大值写反了")
            if kw["min_val"] > kw["max_val"]:
                raise ValueError("数值最小值大于最大值")
            parse_num(self.r_entry.get())
            self.get_vec_dict()
        except Exception as ex:
            messagebox.showerror("输入有误", str(ex))
            return
        self.refresh_vec_rows()
        self.status.config(text="计算中…")
        self.root.update_idletasks()
        try:
            lst = find_rationals(kw["min_val"], kw["max_val"], kw["p_min"], kw["p_max"],
                                 kw["q_min"], kw["q_max"], kw["max_prime"],
                                 keep_dup=self.keep_dup.get())
            self.results = sort_rationals(lst, self.sort_cb.get())
        except Exception as ex:
            messagebox.showerror("计算失败", str(ex))
            self.status.config(text="计算失败")
            return
        self.render()
        self.status.config(text=f"共 {len(self.results)} 个"
                                + ("（范围较大，导出网格可能很慢）" if len(self.results) > 5000 else ""))

    def sep(self):
        return {"换行": "\n", ", ": ", ", ",": ",", " ": " ", "Tab": "\t",
                ";": ";", "|": "|", "无": ""}[self.sep_cb.get()]

    def fmt(self, f):
        if self.show_frac.get():
            return str(f.numerator) if f.denominator == 1 else f"{f.numerator}/{f.denominator}"
        return str(float(f))

    def render(self):
        self.text.delete("1.0", "end")
        self.results = sort_rationals(self.results, self.sort_cb.get())   # 切排序即时重排
        self.text.insert("1.0", self.sep().join(self.fmt(f) for f in self.results))

    def copy(self):
        self.root.clipboard_clear()
        self.root.clipboard_append(self.sep().join(self.fmt(f) for f in self.results))
        self.status.config(text="已复制到剪贴板")

    # ------------------------------------------------------------ 导出
    def export(self):
        if not HAS_XLSX:
            messagebox.showerror("缺少依赖", "请先安装 openpyxl：pip install openpyxl")
            return
        if not self.results:
            messagebox.showinfo("提示", "先点「开始计算」")
            return
        try:
            r = parse_num(self.r_entry.get())
            primes = sieve(int(self.entries["max_prime"].get()))
            vecs = self.get_vec_dict()
            path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                                initialfile="monzo_grid.xlsx",
                                                filetypes=[("Excel", "*.xlsx")])
            if not path:
                return
            info = export_xlsx(path, self.results, r, vecs, primes, note=self.sort_cb.get())
            self.status.config(text=f"已导出｜放入 {info['placed']} 个，跳过 {info['skipped']} 个｜"
                                    f"x∈[{info['minx']},{info['maxx']}] y∈[{info['miny']},{info['maxy']}]")
        except Exception as ex:
            messagebox.showerror("导出失败", str(ex))


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
