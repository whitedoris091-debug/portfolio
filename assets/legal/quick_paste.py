#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
法务效率助手 v3.0
- Tab1: 📋 粘贴 - 自定义按钮 + 预设文本，一键粘贴
- Tab2: 🧮 计算 - 自定义公式引擎（多变量、多输出、可增删排序）
- Tab3: 🔄 格式 - 日期转换 + 小数位数格式化
- 全局热键 Ctrl+Alt+Q
依赖安装：pip install pyperclip keyboard pywin32
"""

import tkinter as tk
from tkinter import ttk, messagebox
import json, os, sys, time, re, ast

# ---- 依赖检查 ----
MISSING_DEPS = []
try:
    import pyperclip
except ImportError:
    MISSING_DEPS.append("pyperclip")
try:
    import keyboard
except ImportError:
    MISSING_DEPS.append("keyboard")
IS_WINDOWS = sys.platform == "win32"
if IS_WINDOWS:
    try:
        import win32gui, win32con, win32api
    except ImportError:
        MISSING_DEPS.append("pywin32")

# ============================================================
# 路径 & 常量
# ============================================================
CONFIG_DIR = os.path.join(os.path.expanduser("~"), ".quick_paste")
CONFIG_FILE = os.path.join(CONFIG_DIR, "snippets.json")
FORMULAS_FILE = os.path.join(CONFIG_DIR, "formulas.json")
CALC_SETTINGS_FILE = os.path.join(CONFIG_DIR, "calc_settings.json")

COLOR_POOL = [
    "#FF6B6B", "#4ECDC4", "#45B7D1", "#96CEB4",
    "#F39C12", "#DDA0DD", "#E67E22", "#0984E3",
    "#A29BFE", "#E84395", "#E17055", "#00CEC9",
]

DEFAULT_SNIPPETS = [
    {"name": "被告身份证", "text": "被告身份证", "color": "#FF6B6B"},
    {"name": "授权委托书", "text": "授权委托书", "color": "#4ECDC4"},
    {"name": "账单详情", "text": "账单详情", "color": "#45B7D1"},
    {"name": "物流信息", "text": "物流信息", "color": "#96CEB4"},
    {"name": "催缴记录", "text": "催缴记录", "color": "#F39C12"},
    {"name": "订单详情", "text": "订单详情", "color": "#DDA0DD"},
    {"name": "交易快照", "text": "交易快照", "color": "#E67E22"},
]

DEFAULT_FORMULAS = [
    {
        "name": "买断计算",
        "variables": ["买断价", "押金", "已交租金", "违约金"],
        "defaults": {"违约金": "3650", "押金": "0"},
        "outputs": [
            {"label": "买断款", "expr": "A - B - C"},
            {"label": "合计", "expr": "A - B - C + D"},
        ]
    },
    {
        "name": "租金计算",
        "variables": ["租金单价", "期数", "总租金"],
        "defaults": {"期数": "12"},
        "outputs": [
            {"label": "最后一期", "expr": "C - A * (B - 1)"},
        ]
    },
]

# ============================================================
# 数据持久化
# ============================================================
def load_snippets():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list) and len(data) > 0:
                    return data
        except Exception:
            pass
    return list(DEFAULT_SNIPPETS)

def save_snippets(snippets):
    os.makedirs(CONFIG_DIR, exist_ok=True)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(snippets, f, ensure_ascii=False, indent=2)

def load_formulas():
    # 优先从 formulas.json 加载
    if os.path.exists(FORMULAS_FILE):
        try:
            with open(FORMULAS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list) and len(data) > 0:
                    return data
        except Exception:
            pass
    # 迁移旧 calc_settings.json
    if os.path.exists(CALC_SETTINGS_FILE):
        try:
            with open(CALC_SETTINGS_FILE, "r", encoding="utf-8") as f:
                old = json.load(f)
            formulas = list(DEFAULT_FORMULAS)
            # 迁移自定义默认值
            if "penalty" in old:
                formulas[0]["defaults"]["违约金"] = old["penalty"]
            if "periods" in old:
                formulas[1]["defaults"]["期数"] = old["periods"]
            save_formulas(formulas)
            return formulas
        except Exception:
            pass
    return [dict(f) for f in DEFAULT_FORMULAS]

def save_formulas(formulas):
    os.makedirs(CONFIG_DIR, exist_ok=True)
    with open(FORMULAS_FILE, "w", encoding="utf-8") as f:
        json.dump(formulas, f, ensure_ascii=False, indent=2)

# ============================================================
# 安全表达式求值器
# ============================================================
def safe_eval_expr(expr_str, variables):
    """安全计算数学表达式，变量 A/B/C/D... 映射到 variables 字典"""
    try:
        tree = ast.parse(expr_str, mode='eval')
        return _eval_node(tree.body, variables)
    except ZeroDivisionError:
        raise ValueError("除数不能为零")
    except Exception as e:
        raise ValueError(f"公式错误: {e}")

def _eval_node(node, variables):
    if isinstance(node, ast.BinOp):
        left = _eval_node(node.left, variables)
        right = _eval_node(node.right, variables)
        ops = {
            ast.Add: lambda a, b: a + b,
            ast.Sub: lambda a, b: a - b,
            ast.Mult: lambda a, b: a * b,
            ast.Div: lambda a, b: a / b,
            ast.Pow: lambda a, b: a ** b,
            ast.Mod: lambda a, b: a % b,
        }
        op_func = ops.get(type(node.op))
        if op_func:
            return op_func(left, right)
        raise ValueError(f"不支持的运算符: {type(node.op).__name__}")
    elif isinstance(node, ast.UnaryOp):
        operand = _eval_node(node.operand, variables)
        if isinstance(node.op, ast.USub):
            return -operand
        elif isinstance(node.op, ast.UAdd):
            return operand
        raise ValueError(f"不支持的一元运算: {type(node.op).__name__}")
    elif isinstance(node, ast.Call):
        func_name = node.func.id if isinstance(node.func, ast.Name) else None
        args = [_eval_node(a, variables) for a in node.args]
        funcs = {
            'abs': lambda a: abs(a[0]) if len(a) == 1 else None,
            'round': lambda a: round(a[0]) if len(a) == 1 else (round(a[0], int(a[1])) if len(a) == 2 else None),
            'min': lambda a: min(a),
            'max': lambda a: max(a),
        }
        if func_name in funcs:
            result = funcs[func_name](args)
            if result is not None:
                return result
        raise ValueError(f"不支持的函数: {func_name}")
    elif isinstance(node, ast.Name):
        name = node.id
        if name in variables:
            return variables[name]
        raise ValueError(f"未知变量: {name}")
    elif isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return float(node.value)
    elif isinstance(node, ast.Num):  # Python 3.7 兼容
        return float(node.n)
    raise ValueError(f"不支持的表达式: {type(node).__name__}")

def parse_num(text):
    """解析数字：自动去除千分位逗号、前后空格"""
    cleaned = text.strip().replace(",", "").replace("，", "").replace(" ", "")
    if not cleaned:
        return 0.0
    return float(cleaned)

def fmt(value, n=2):
    """格式化数字：n=0 整数无小数点，n>0 保留n位小数"""
    n = max(0, int(n))
    if n == 0:
        return str(int(round(value)))
    return f"{value:.{n}f}"

# ============================================================
# 悬浮面板
# ============================================================
class FloatingPanel:
    """悬浮面板 - 3个标签页"""

    def __init__(self, master, snippets, formulas, app=None):
        self.master = master
        self.snippets = snippets
        self.formulas = formulas
        self.app = app
        self.panel = None
        self.buttons = []
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", self._on_search_changed)
        self._visible = False
        self.auto_paste = True
        self._tab = "paste"

        # Toast
        self._toast_label = None
        self._toast_after_id = None

        # 小数位数（格式标签页用）
        self._decimals = 2
        self._decimals_label = None

        # 日期转换
        self.date_input = tk.StringVar()
        self.date_result = tk.StringVar(value="—")
        self.date_pad_zero = tk.BooleanVar(value=True)

        # 计算标签页动态变量 {formula_idx: {var_name: StringVar}}
        self._calc_vars = {}
        # 锁定状态 {(formula_idx, var_name): bool}
        self._calc_locks = {}
        # 输入框引用 {formula_idx: {var_name: Entry}}
        self._calc_entries = {}
        # 锁定按钮引用 {(formula_idx, var_name): Button}
        self._calc_lock_btns = {}

        self._build_panel()

    def _build_panel(self):
        if self.panel is not None:
            try:
                self.panel.destroy()
            except Exception:
                pass

        self.panel = tk.Toplevel(self.master)
        self.panel.title("法务效率助手")
        self.panel.attributes("-topmost", True)
        self.panel.overrideredirect(True)
        self.panel.protocol("WM_DELETE_WINDOW", self._hide_panel)

        panel_w, panel_h = 300, 520
        screen_w = self.panel.winfo_screenwidth()
        screen_h = self.panel.winfo_screenheight()
        x = screen_w - panel_w - 20
        y = screen_h - panel_h - 80
        self.panel.geometry(f"{panel_w}x{panel_h}+{x}+{y}")

        if IS_WINDOWS:
            try:
                self.panel.attributes("-alpha", 0.95)
            except Exception:
                pass

        # ── 标题栏 ──
        title_frame = tk.Frame(self.panel, bg="#2D3436", height=36)
        title_frame.pack(fill="x")
        title_frame.pack_propagate(False)
        tk.Label(
            title_frame, text="⚖ 法务效率助手", font=("Microsoft YaHei", 11, "bold"),
            bg="#2D3436", fg="white"
        ).pack(side="left", padx=10, pady=6)
        tk.Button(
            title_frame, text="—", font=("Arial", 10),
            bg="#2D3436", fg="white", bd=0, relief="flat",
            command=self._hide_panel, cursor="hand2"
        ).pack(side="right", padx=4, pady=6)
        title_frame.bind("<ButtonPress-1>", self._start_drag)
        title_frame.bind("<B1-Motion>", self._on_drag)

        # ── 标签栏 ──
        tab_frame = tk.Frame(self.panel, bg="#DFE6E9", height=32)
        tab_frame.pack(fill="x")
        tab_frame.pack_propagate(False)
        self._tab_buttons = {}
        tabs = [("paste", "📋 粘贴"), ("calc", "🧮 计算"), ("format", "🔄 格式")]
        for tab_id, tab_text in tabs:
            btn = tk.Button(
                tab_frame, text=tab_text, font=("Microsoft YaHei", 9, "bold"),
                bd=0, relief="flat", cursor="hand2",
                command=lambda t=tab_id: self._switch_tab(t), padx=6, pady=4
            )
            btn.pack(side="left", padx=2, pady=4, fill="x", expand=True)
            self._tab_buttons[tab_id] = btn

        # ── 内容区域 ──
        self.content_frame = tk.Frame(self.panel, bg="#F5F6FA")
        self.content_frame.pack(fill="both", expand=True)

        self._build_paste_tab()
        self._build_calc_tab()
        self._build_format_tab()

        # ── 底部状态栏 ──
        bottom = tk.Frame(self.panel, bg="#F5F6FA", height=32)
        bottom.pack(fill="x", side="bottom")
        bottom.pack_propagate(False)

        self._settings_btn = tk.Button(
            bottom, text="⚙", font=("Microsoft YaHei", 9),
            bg="#636E72", fg="white", bd=0, relief="flat",
            command=self._on_settings_click, cursor="hand2", padx=8, pady=4
        )
        self._mode_btn = tk.Button(
            bottom, text="仅复制", font=("Microsoft YaHei", 8),
            bg="#0984E3", fg="white", bd=0, relief="flat",
            command=self._toggle_mode, cursor="hand2", padx=8
        )
        self._mode_btn.pack(side="right", padx=4, pady=4)
        self._mode_label = tk.Label(
            bottom, text="模式: 自动粘贴", font=("Microsoft YaHei", 8),
            bg="#F5F6FA", fg="#636E72"
        )
        self._mode_label.pack(side="right", padx=2, pady=4)

        self._switch_tab("paste")
        self.panel.withdraw()

    # ──────────── 标签页切换 ────────────
    def _switch_tab(self, tab_id):
        self._tab = tab_id
        for w in self.content_frame.winfo_children():
            w.pack_forget()
        colors = {True: ("#0984E3", "white"), False: ("#B2BEC3", "#2D3436")}
        for tid, btn in self._tab_buttons.items():
            active = (tid == tab_id)
            bg, fg = colors[active]
            btn.config(bg=bg, fg=fg)
        if tab_id == "paste":
            self.paste_frame.pack(fill="both", expand=True)
            self._settings_btn.pack(side="left", padx=4, pady=4)
        elif tab_id == "calc":
            self.calc_frame.pack(fill="both", expand=True)
            self._settings_btn.pack(side="left", padx=4, pady=4)
        elif tab_id == "format":
            self.format_frame.pack(fill="both", expand=True)
            self._settings_btn.pack_forget()
        # 切换标签页后重新绑定滚轮到对应画布
        self._bind_mousewheel()

    def _bind_mousewheel(self):
        """全局鼠标滚轮绑定：自动判断鼠标所在位置的画布进行滚动"""
        # 主面板画布
        main_canvases = [self.canvas, self._calc_canvas]
        # 设置窗口画布（从 app 层级查找）
        settings_canvas = None
        if self.app and hasattr(self.app, 'settings_window') and self.app.settings_window:
            sw = self.app.settings_window
            if hasattr(sw, '_settings_canvas') and sw._settings_canvas and sw._settings_canvas.winfo_exists():
                settings_canvas = sw._settings_canvas

        def _find_canvas_under_mouse():
            """通过屏幕坐标查找鼠标下方的画布，设置窗口优先"""
            try:
                x, y = event.x_root, event.y_root
                # 优先检查设置窗口（topmost=True，始终在最上层）
                if settings_canvas and settings_canvas.winfo_exists():
                    top_win = settings_canvas.winfo_toplevel()
                    if top_win.winfo_viewable():
                        wx = top_win.winfo_rootx()
                        wy = top_win.winfo_rooty()
                        ww = top_win.winfo_width()
                        wh = top_win.winfo_height()
                        if wx <= x <= wx + ww and wy <= y <= wy + wh:
                            # 鼠标在设置窗口内，进一步检查是否在 canvas 区域内
                            cx = settings_canvas.winfo_rootx()
                            cy = settings_canvas.winfo_rooty()
                            cw = settings_canvas.winfo_width()
                            ch = settings_canvas.winfo_height()
                            if cx <= x <= cx + cw and cy <= y <= cy + ch:
                                return settings_canvas
                # 然后检查主面板画布
                for c in main_canvases:
                    try:
                        if c.winfo_exists():
                            top_win = c.winfo_toplevel()
                            if not top_win.winfo_viewable():
                                continue
                            cx = c.winfo_rootx()
                            cy = c.winfo_rooty()
                            cw = c.winfo_width()
                            ch = c.winfo_height()
                            if cx <= x <= cx + cw and cy <= y <= cy + ch:
                                return c
                    except Exception:
                        pass
            except Exception:
                pass
            return None

        def _on_mousewheel(event):
            try:
                target_canvas = _find_canvas_under_mouse()
                if target_canvas is None:
                    # 回退到当前标签页的画布
                    if self._tab == "paste":
                        target_canvas = self.canvas
                    elif self._tab == "calc":
                        target_canvas = self._calc_canvas
                    else:
                        return
                target_canvas.yview_scroll(-1 * (event.delta // 120), "units")
            except Exception:
                pass
            return "break"

        # 使用 bind_all 确保全局生效
        if main_canvases:
            main_canvases[0].bind_all("<MouseWheel>", _on_mousewheel)

    def _on_settings_click(self):
        if self._tab == "paste":
            self.app.show_settings(self.snippets, self._on_snippets_saved)
        elif self._tab == "calc":
            self.app.show_formula_settings(self.formulas, self._on_formulas_saved)
        # 设置窗口打开后重新绑定滚轮（使其能感知到设置窗口的画布）
        self.panel.after(100, self._bind_mousewheel)

    def _on_snippets_saved(self, new_snippets):
        self.snippets = new_snippets
        if self.app:
            self.app.snippets = new_snippets
        self._refresh_buttons()

    def _on_formulas_saved(self, new_formulas):
        self.formulas = new_formulas
        if self.app:
            self.app.formulas = new_formulas
        self._rebuild_calc_tab()

    # ──────────── Tab1: 快捷粘贴 ────────────
    def _build_paste_tab(self):
        self.paste_frame = tk.Frame(self.content_frame, bg="#F5F6FA")
        sf = tk.Frame(self.paste_frame, bg="#DFE6E9", padx=8, pady=3)
        sf.pack(fill="x")
        tk.Label(sf, text="🔍", bg="#DFE6E9", font=("Segoe UI Emoji", 9)).pack(side="left")
        tk.Entry(
            sf, textvariable=self.search_var, font=("Microsoft YaHei", 9),
            bd=0, bg="white", relief="flat"
        ).pack(side="left", fill="x", expand=True, padx=(4, 0), pady=3)
        sf.bind("<ButtonPress-1>", self._start_drag)
        sf.bind("<B1-Motion>", self._on_drag)

        canvas_frame = tk.Frame(self.paste_frame, bg="#F5F6FA")
        canvas_frame.pack(fill="both", expand=True, padx=4, pady=2)
        self.canvas = tk.Canvas(canvas_frame, bg="#F5F6FA", highlightthickness=0)
        scrollbar = ttk.Scrollbar(canvas_frame, orient="vertical", command=self.canvas.yview)
        self.scroll_frame = tk.Frame(self.canvas, bg="#F5F6FA")
        self.scroll_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.create_window((0, 0), window=self.scroll_frame, anchor="nw", width=270)
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        # 滚轮绑定移到 _bind_mousewheel 统一处理，避免被后续 tab 覆盖
        self._refresh_buttons()

    def _refresh_buttons(self):
        for w in self.scroll_frame.winfo_children():
            w.destroy()
        self.buttons.clear()
        search_text = self.search_var.get().strip().lower()
        for i, snippet in enumerate(self.snippets):
            name = snippet.get("name", "")
            if search_text and search_text not in name.lower() and search_text not in snippet.get("text", "").lower():
                continue
            color = snippet.get("color", COLOR_POOL[i % len(COLOR_POOL)])
            btn = tk.Button(
                self.scroll_frame, text=f"  {name}  ",
                font=("Microsoft YaHei", 10, "bold"),
                bg=color, fg="white", activebackground=self._lighten_color(color),
                activeforeground="white", bd=0, relief="flat", cursor="hand2",
                padx=10, pady=8, anchor="w",
                command=lambda t=snippet["text"], b=None: self._on_btn_click(t, b)
            )
            btn.pack(fill="x", padx=4, pady=2, ipady=3)
            btn.bind("<Enter>", lambda e, b=btn, c=color: b.config(bg=self._lighten_color(c)))
            btn.bind("<Leave>", lambda e, b=btn, c=color: b.config(bg=c))
            btn.config(command=lambda t=snippet["text"], b=btn: self._on_btn_click(t, b))
            self.buttons.append(btn)

    def _on_btn_click(self, text, btn):
        if self.auto_paste:
            self._hide_panel()
            if self.app:
                self.app._force_hide_root()
            time.sleep(0.15)
            paste_text_to_active_window(text)
        else:
            copy_text_only(text)
        if self.app:
            self.app._force_hide_root()

    def _on_search_changed(self, *args):
        self._refresh_buttons()

    # ──────────── Tab2: 计算（动态公式） ────────────
    def _build_calc_tab(self):
        self.calc_frame = tk.Frame(self.content_frame, bg="#F5F6FA")
        self._calc_vars = {}

        if not self.formulas:
            tk.Label(
                self.calc_frame, text="暂无公式\n点击左下角 ⚙ 添加公式",
                font=("Microsoft YaHei", 10), bg="#F5F6FA", fg="#B2BEC3",
                justify="center"
            ).pack(expand=True)
            return

        # 用 Canvas 让多个公式可滚动
        canvas_frame = tk.Frame(self.calc_frame, bg="#F5F6FA")
        canvas_frame.pack(fill="both", expand=True, padx=2, pady=2)
        self._calc_canvas = tk.Canvas(canvas_frame, bg="#F5F6FA", highlightthickness=0)
        calc_sb = ttk.Scrollbar(canvas_frame, orient="vertical", command=self._calc_canvas.yview)
        self._calc_scroll_frame = tk.Frame(self._calc_canvas, bg="#F5F6FA")
        self._calc_scroll_frame.bind("<Configure>", lambda e: self._calc_canvas.configure(scrollregion=self._calc_canvas.bbox("all")))
        self._calc_canvas.create_window((0, 0), window=self._calc_scroll_frame, anchor="nw", width=278)
        self._calc_canvas.configure(yscrollcommand=calc_sb.set)
        self._calc_canvas.pack(side="left", fill="both", expand=True)
        calc_sb.pack(side="right", fill="y")
        # 滚轮绑定移到 _bind_mousewheel 统一处理，避免被后续 tab 覆盖

        for fi, formula in enumerate(self.formulas):
            self._render_one_formula(fi, formula)

    def _render_one_formula(self, fi, formula):
        parent = self._calc_scroll_frame
        fname = formula.get("name", f"公式{fi+1}")
        variables = formula.get("variables", [])
        defaults = formula.get("defaults", {})
        outputs = formula.get("outputs", [])

        # 公式标题
        tk.Label(
            parent, text=f"▸ {fname}", font=("Microsoft YaHei", 10, "bold"),
            bg="#F5F6FA", fg="#2D3436", anchor="w"
        ).pack(fill="x", padx=8, pady=(6, 1))

        # 变量输入
        var_refs = {}
        for vi, var_name in enumerate(variables):
            var_letter = chr(65 + vi)  # A, B, C, ...
            row = tk.Frame(parent, bg="#F5F6FA")
            row.pack(fill="x", padx=10, pady=1)
            tk.Label(
                row, text=f"{var_letter}", font=("Microsoft YaHei", 8, "bold"),
                bg="#F5F6FA", fg="#636E72", width=2, anchor="e"
            ).pack(side="left", padx=(0, 1))
            tk.Label(
                row, text=var_name, font=("Microsoft YaHei", 8),
                bg="#F5F6FA", fg="#636E72", width=6, anchor="e"
            ).pack(side="left", padx=(0, 3))
            sv = tk.StringVar(value=defaults.get(var_name, ""))
            var_refs[var_name] = sv
            entry = tk.Entry(row, textvariable=sv, font=("Microsoft YaHei", 10),
                             bd=1, relief="solid", bg="white", width=14)
            entry.pack(side="left", padx=2)
            # 存储 entry 引用
            if fi not in self._calc_entries:
                self._calc_entries[fi] = {}
            self._calc_entries[fi][var_name] = entry
            # 🔒 锁定按钮（正方形固定尺寸）
            lock_btn = tk.Button(
                row, text="🔓", font=("Segoe UI Emoji", 9),
                bg="#B2BEC3", fg="white", bd=0, relief="flat",
                cursor="hand2", width=3, height=1,
                command=lambda f=fi, v=var_name: self._toggle_lock(f, v)
            )
            lock_btn.pack(side="right", padx=(2, 0))
            #  复制按钮（正方形固定尺寸）
            copy_btn = tk.Button(
                row, text="📋", font=("Segoe UI Emoji", 9),
                bg="#B2BEC3", fg="white", bd=0, relief="flat",
                cursor="hand2", width=3, height=1,
                command=lambda f=fi, v=var_name: self._copy_input(f, v)
            )
            copy_btn.pack(side="right", padx=(2, 0))
            self._calc_lock_btns[(fi, var_name)] = lock_btn
        self._calc_vars[fi] = var_refs

        # 计算按钮
        tk.Button(
            parent, text="📐 计算", font=("Microsoft YaHei", 9, "bold"),
            bg="#0984E3", fg="white", bd=0, relief="flat",
            command=lambda idx=fi: self._calc_formula(idx),
            cursor="hand2", padx=16, pady=3
        ).pack(pady=3)

        # 结果区
        results_frame = tk.Frame(parent, bg="white", bd=1, relief="solid")
        results_frame.pack(fill="x", padx=10, pady=(1, 4))
        for oi, output in enumerate(outputs):
            lbl = output.get("label", f"结果{oi+1}")
            rvar = tk.StringVar(value="—")
            rrow = tk.Frame(results_frame, bg="white")
            rrow.pack(fill="x", padx=6, pady=2)
            tk.Label(rrow, text=lbl, font=("Microsoft YaHei", 9, "bold"),
                     bg="white", fg="#2D3436", width=7, anchor="w").pack(side="left", padx=2)
            result_label = tk.Label(rrow, textvariable=rvar,
                                    font=("Microsoft YaHei", 11, "bold"),
                                    bg="white", fg="#FF6B6B", width=12, anchor="e")
            result_label.pack(side="left", fill="x", expand=True, padx=2)
            result_label.bind("<Button-1>", lambda e, v=rvar: self._copy_result(v))
            result_label.config(cursor="hand2")
            tk.Button(rrow, text=" 复制", font=("Microsoft YaHei", 8),
                      bg="#0984E3", fg="white", bd=0, relief="flat",
                      command=lambda v=rvar: self._copy_result(v),
                      cursor="hand2", padx=4, pady=1).pack(side="right", padx=1)
            # 存储引用以便更新
            if not hasattr(self, '_calc_result_vars'):
                self._calc_result_vars = {}
            self._calc_result_vars[(fi, oi)] = rvar

        # 分割线
        tk.Frame(parent, bg="#DFE6E9", height=1).pack(fill="x", padx=8, pady=2)

    def _rebuild_calc_tab(self):
        self._calc_result_vars = {}
        for w in self.calc_frame.winfo_children():
            w.destroy()
        self._calc_vars = {}
        self._calc_entries = {}
        self._calc_locks = {}
        self._calc_lock_btns = {}
        self._build_calc_tab()

    def _toggle_lock(self, fi, var_name):
        """切换输入框锁定状态"""
        key = (fi, var_name)
        locked = self._calc_locks.get(key, False)
        entry = self._calc_entries.get(fi, {}).get(var_name)
        lock_btn = self._calc_lock_btns.get(key)
        if entry is None:
            return
        if locked:
            # 解锁
            self._calc_locks[key] = False
            entry.config(state="normal", bg="white", readonlybackground="white")
            if lock_btn:
                lock_btn.config(text="🔓")
        else:
            # 上锁
            self._calc_locks[key] = True
            entry.config(state="disabled", disabledbackground="#DFE6E9")
            if lock_btn:
                lock_btn.config(text="🔒")

    def _calc_formula(self, fi):
        formula = self.formulas[fi]
        variables = formula.get("variables", [])
        outputs = formula.get("outputs", [])
        var_refs = self._calc_vars.get(fi, {})
        n = self._decimals

        # 解析变量值
        var_values = {}
        for vi, var_name in enumerate(variables):
            var_letter = chr(65 + vi)
            raw = var_refs.get(var_name, tk.StringVar()).get()
            try:
                var_values[var_letter] = parse_num(raw)
            except ValueError:
                self._show_toast(f"⚠️ {var_name} 输入无效")
                return

        # 格式化输入值（锁定字段跳过）
        for vi, var_name in enumerate(variables):
            if self._calc_locks.get((fi, var_name), False):
                continue
            raw = var_refs.get(var_name, tk.StringVar()).get()
            if raw.strip():
                try:
                    var_refs[var_name].set(fmt(var_values[chr(65 + vi)], n))
                except tk.TclError:
                    pass

        # 计算各输出
        for oi, output in enumerate(outputs):
            expr = output.get("expr", "0")
            try:
                result = safe_eval_expr(expr, var_values)
                key = (fi, oi)
                if key in self._calc_result_vars:
                    self._calc_result_vars[key].set(fmt(result, n))
            except ValueError as e:
                key = (fi, oi)
                if key in self._calc_result_vars:
                    self._calc_result_vars[key].set("错误")
                self._show_toast(f"⚠️ {e}")

    def _copy_result(self, var):
        val = var.get()
        if val and val != "—" and val != "错误":
            copy_text_only(val)
            self._show_toast(f"✅ 已复制: {val}")

    def _copy_input(self, fi, var_name):
        """复制输入框的值到剪贴板"""
        entry = self._calc_entries.get(fi, {}).get(var_name)
        if entry is None:
            return
        val = entry.get()
        if val:
            copy_text_only(val)
            self._show_toast(f"✅ 已复制: {val}")

    # ──────────── Tab3: 格式 ────────────
    def _build_format_tab(self):
        self.format_frame = tk.Frame(self.content_frame, bg="#F5F6FA")

        # ── 日期格式转换（常用，放前面）──
        tk.Label(
            self.format_frame, text="📅 日期格式转换",
            font=("Microsoft YaHei", 10, "bold"), bg="#F5F6FA", fg="#2D3436"
        ).pack(pady=(8, 2))

        date_input_row = tk.Frame(self.format_frame, bg="#F5F6FA")
        date_input_row.pack(fill="x", padx=12, pady=2)
        tk.Entry(date_input_row, textvariable=self.date_input,
                 font=("Microsoft YaHei", 10), bd=1, relief="solid", bg="white"
                 ).pack(side="left", fill="x", expand=True)

        pad_row = tk.Frame(self.format_frame, bg="#F5F6FA")
        pad_row.pack(fill="x", padx=12, pady=1)
        tk.Checkbutton(
            pad_row, text="单位数补零（8月→08月）",
            variable=self.date_pad_zero, font=("Microsoft YaHei", 8),
            bg="#F5F6FA", fg="#636E72", activebackground="#F5F6FA"
        ).pack(side="left")

        date_btn_row = tk.Frame(self.format_frame, bg="#F5F6FA")
        date_btn_row.pack(fill="x", padx=12, pady=3)
        tk.Button(date_btn_row, text="转 年月日", font=("Microsoft YaHei", 9),
                  bg="#6C5CE7", fg="white", bd=0, relief="flat",
                  command=lambda: self._convert_date("cn"), cursor="hand2", padx=6, pady=3
                  ).pack(side="left", padx=1, fill="x", expand=True)
        tk.Button(date_btn_row, text="⇄ 互换", font=("Microsoft YaHei", 9, "bold"),
                  bg="#E17055", fg="white", bd=0, relief="flat",
                  command=self._convert_date_swap, cursor="hand2", padx=6, pady=3
                  ).pack(side="left", padx=1, fill="x", expand=True)
        tk.Button(date_btn_row, text="转 横杠", font=("Microsoft YaHei", 9),
                  bg="#A29BFE", fg="white", bd=0, relief="flat",
                  command=lambda: self._convert_date("dash"), cursor="hand2", padx=6, pady=3
                  ).pack(side="left", padx=1, fill="x", expand=True)

        date_result_row = tk.Frame(self.format_frame, bg="white", bd=1, relief="solid")
        date_result_row.pack(fill="x", padx=12, pady=3)
        dr_label = tk.Label(date_result_row, textvariable=self.date_result,
                             font=("Microsoft YaHei", 11, "bold"),
                             bg="white", fg="#6C5CE7", anchor="e", padx=8, pady=4)
        dr_label.pack(side="left", fill="x", expand=True)
        dr_label.bind("<Button-1>", lambda e: self._copy_date_result())
        dr_label.config(cursor="hand2")
        tk.Button(date_result_row, text=" 复制", font=("Microsoft YaHei", 8),
                  bg="#6C5CE7", fg="white", bd=0, relief="flat",
                  command=self._copy_date_result, cursor="hand2", padx=4, pady=1
                  ).pack(side="right", padx=2)

        # ── 分割线 ──
        tk.Frame(self.format_frame, bg="#DFE6E9", height=1).pack(fill="x", padx=8, pady=(8, 4))

        # ── 小数位数格式化 ──
        tk.Label(
            self.format_frame, text="🔢 小数位数格式化",
            font=("Microsoft YaHei", 10, "bold"), bg="#F5F6FA", fg="#2D3436"
        ).pack(pady=(2, 2))

        n_row = tk.Frame(self.format_frame, bg="#F5F6FA")
        n_row.pack(fill="x", padx=12, pady=2)
        tk.Label(n_row, text="N =", font=("Microsoft YaHei", 11, "bold"),
                 bg="#F5F6FA", fg="#2D3436").pack(side="left", padx=(0, 6))
        tk.Button(n_row, text=" — ", font=("Microsoft YaHei", 10),
                  bg="#636E72", fg="white", bd=0, relief="flat",
                  command=self._dec_decimals, cursor="hand2", padx=6).pack(side="left")
        self._decimals_label = tk.Label(n_row, text=str(self._decimals),
                                         font=("Microsoft YaHei", 14, "bold"),
                                         bg="#F5F6FA", fg="#0984E3", width=3)
        self._decimals_label.pack(side="left", padx=8)
        tk.Button(n_row, text=" + ", font=("Microsoft YaHei", 10),
                  bg="#0984E3", fg="white", bd=0, relief="flat",
                  command=self._inc_decimals, cursor="hand2", padx=6).pack(side="left")

        tk.Label(self.format_frame, text="0=整数无小数 · 1=1位 · 2=2位 …",
                 font=("Microsoft YaHei", 7), bg="#F5F6FA", fg="#B2BEC3").pack()

        # 输入 & 格式化
        fmt_input_row = tk.Frame(self.format_frame, bg="#F5F6FA")
        fmt_input_row.pack(fill="x", padx=12, pady=(6, 2))
        self._fmt_input_var = tk.StringVar()
        tk.Entry(fmt_input_row, textvariable=self._fmt_input_var,
                 font=("Microsoft YaHei", 10), bd=1, relief="solid", bg="white"
                 ).pack(side="left", fill="x", expand=True)
        tk.Button(fmt_input_row, text="格式化", font=("Microsoft YaHei", 9),
                  bg="#0984E3", fg="white", bd=0, relief="flat",
                  command=self._format_number, cursor="hand2", padx=8, pady=2
                  ).pack(side="right", padx=(4, 0))

        # 格式化结果
        self._fmt_result_var = tk.StringVar(value="—")
        fmt_result_row = tk.Frame(self.format_frame, bg="white", bd=1, relief="solid")
        fmt_result_row.pack(fill="x", padx=12, pady=2)
        fmt_result_label = tk.Label(fmt_result_row, textvariable=self._fmt_result_var,
                                     font=("Microsoft YaHei", 12, "bold"),
                                     bg="white", fg="#0984E3", anchor="e", padx=8, pady=4)
        fmt_result_label.pack(side="left", fill="x", expand=True)
        fmt_result_label.bind("<Button-1>", lambda e: self._copy_fmt_result())
        fmt_result_label.config(cursor="hand2")
        tk.Button(fmt_result_row, text=" 复制", font=("Microsoft YaHei", 8),
                  bg="#0984E3", fg="white", bd=0, relief="flat",
                  command=self._copy_fmt_result, cursor="hand2", padx=4, pady=1
                  ).pack(side="right", padx=2)

    def _format_number(self):
        raw = self._fmt_input_var.get().strip()
        if not raw:
            self._show_toast("⚠️ 请输入数字")
            return
        try:
            val = parse_num(raw)
            self._fmt_result_var.set(fmt(val, self._decimals))
        except ValueError:
            self._show_toast("⚠️ 无法识别的数字")

    def _copy_fmt_result(self):
        val = self._fmt_result_var.get()
        if val and val != "—":
            copy_text_only(val)
            self._show_toast(f"✅ 已复制: {val}")

    def _inc_decimals(self):
        if self._decimals < 6:
            self._decimals += 1
            self._decimals_label.config(text=str(self._decimals))
            self._show_toast(f"📐 小数位数 N={self._decimals}")

    def _dec_decimals(self):
        if self._decimals > 0:
            self._decimals -= 1
            self._decimals_label.config(text=str(self._decimals))
            self._show_toast(f"📐 小数位数 N={self._decimals}")

    def _convert_date(self, target_fmt):
        raw = self.date_input.get().strip()
        if not raw:
            self._show_toast("⚠️ 请先输入日期")
            return
        pad = self.date_pad_zero.get()
        year, month, day = None, None, None

        m = re.match(r'(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?', raw)
        if m:
            year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if year is None:
            m = re.match(r'(\d{4})\s*[-/]\s*(\d{1,2})\s*[-/]\s*(\d{1,2})', raw)
            if m:
                year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if year is None:
            m = re.match(r'^(\d{4})(\d{2})(\d{2})$', raw)
            if m:
                year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if year is None:
            self._show_toast("⚠️ 无法识别日期格式")
            return

        if pad:
            m_str, d_str = f"{month:02d}", f"{day:02d}"
        else:
            m_str, d_str = str(month), str(day)

        if target_fmt == "cn":
            result = f"{year}年{m_str}月{d_str}日"
        else:
            result = f"{year}-{m_str}-{d_str}"
        self.date_result.set(result)

    def _convert_date_swap(self):
        raw = self.date_input.get().strip()
        # 如果输入框为空，尝试从输出结果回填（首次使用）
        if not raw:
            result = self.date_result.get().strip()
            if result and result != "—":
                self.date_input.insert(0, result)
                raw = result
            else:
                self._show_toast("⚠️ 请先输入日期")
                return
        if re.search(r'[年]', raw):
            self._convert_date("dash")
        elif re.search(r'[-/]', raw):
            self._convert_date("cn")
        elif re.match(r'^\d{8}$', raw):
            self._convert_date("cn")
        else:
            self._show_toast("⚠️ 无法识别日期格式")
            return
        # 互换后把结果回填到输入框，实现双向循环
        new_result = self.date_result.get().strip()
        if new_result and new_result != "—":
            self.date_input.delete(0, tk.END)
            self.date_input.insert(0, new_result)

    def _copy_date_result(self):
        val = self.date_result.get()
        if val and val != "—":
            copy_text_only(val)
            self._show_toast(f"✅ 已复制: {val}")

    # ──────────── Toast ────────────
    def _show_toast(self, msg, duration=1500):
        if self._toast_label is None:
            self._toast_label = tk.Label(
                self.panel, text="", font=("Microsoft YaHei", 9, "bold"),
                bg="#00B894", fg="white", anchor="w", padx=10, pady=5
            )
        self._toast_label.config(text=msg)
        self._toast_label.place(relx=0.5, rely=0.88, anchor="center", relwidth=0.9)
        self._toast_label.lift()
        if self._toast_after_id:
            self.panel.after_cancel(self._toast_after_id)
        self._toast_after_id = self.panel.after(duration, self._hide_toast)

    def _hide_toast(self):
        if self._toast_label and self._toast_label.winfo_exists():
            try:
                self._toast_label.place_forget()
            except Exception:
                pass

    # ──────────── 通用 ────────────
    def _toggle_mode(self):
        self.auto_paste = not self.auto_paste
        self._mode_label.config(text=f"模式: {'自动粘贴' if self.auto_paste else '仅复制'}")
        self._mode_btn.config(text="自动粘贴" if not self.auto_paste else "仅复制")

    def _show_panel(self):
        if self.panel is None or not self.panel.winfo_exists():
            self._build_panel()
        self.panel.deiconify()
        self.panel.lift()
        self.panel.attributes("-topmost", True)
        self.panel.focus_force()
        self._visible = True

    def _hide_panel(self):
        if self.panel and self.panel.winfo_exists():
            self.panel.withdraw()
        self._visible = False

    _drag_x = 0
    _drag_y = 0
    def _start_drag(self, event):
        self._drag_x = event.x
        self._drag_y = event.y
    def _on_drag(self, event):
        x = self.panel.winfo_x() + event.x - self._drag_x
        y = self.panel.winfo_y() + event.y - self._drag_y
        self.panel.geometry(f"+{x}+{y}")

    @staticmethod
    def _lighten_color(hex_color):
        hex_color = hex_color.lstrip("#")
        r, g, b = int(hex_color[:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16)
        return f"#{min(255,r+30):02x}{min(255,g+30):02x}{min(255,b+30):02x}"


# ============================================================
# 粘贴设置窗口
# ============================================================
class SettingsWindow:
    """管理快捷文本"""
    def __init__(self, master, snippets, on_save):
        self.master = master
        self.snippets = snippets
        self.on_save = on_save
        self.win = None
        self._build()

    def _build(self):
        self.win = tk.Toplevel(self.master)
        self.win.title("⚙ 管理快捷文本")
        self.win.geometry("550x500")
        self.win.attributes("-topmost", True)
        self.win.configure(bg="#F5F6FA")

        tk.Label(self.win, text="📋 管理快捷文本", font=("Microsoft YaHei", 14, "bold"),
                 bg="#F5F6FA", fg="#2D3436").pack(pady=(15, 5))

        list_frame = tk.Frame(self.win, bg="white", bd=1, relief="solid")
        list_frame.pack(fill="both", expand=True, padx=15, pady=5)

        header = tk.Frame(list_frame, bg="#DFE6E9", height=30)
        header.pack(fill="x"); header.pack_propagate(False)
        tk.Label(header, text="按钮名称", font=("Microsoft YaHei", 9, "bold"),
                 bg="#DFE6E9", width=18, anchor="w").pack(side="left", padx=8)
        tk.Label(header, text="文本内容", font=("Microsoft YaHei", 9, "bold"),
                 bg="#DFE6E9", anchor="w").pack(side="left", fill="x", expand=True, padx=8)
        tk.Label(header, text="操作", font=("Microsoft YaHei", 9, "bold"),
                 bg="#DFE6E9", width=12).pack(side="right", padx=8)

        canvas = tk.Canvas(list_frame, bg="white", highlightthickness=0)
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=canvas.yview)
        self.inner = tk.Frame(canvas, bg="white")
        self.inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.inner, anchor="nw", width=500)
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self._settings_canvas = canvas
        # 滚轮事件由主面板 bind_all 统一处理，此处不单独绑定
        self._refresh()

        btn_frame = tk.Frame(self.win, bg="#F5F6FA")
        btn_frame.pack(fill="x", padx=15, pady=10)
        tk.Button(btn_frame, text="➕ 添加", font=("Microsoft YaHei", 10),
                  bg="#00B894", fg="white", bd=0, relief="flat",
                  command=self._add, cursor="hand2", padx=15, pady=4).pack(side="left")
        tk.Button(btn_frame, text="💾 保存", font=("Microsoft YaHei", 10),
                  bg="#0984E3", fg="white", bd=0, relief="flat",
                  command=self._save, cursor="hand2", padx=15, pady=4).pack(side="right")

    def _refresh(self):
        for w in self.inner.winfo_children():
            w.destroy()
        for i, s in enumerate(self.snippets):
            row = tk.Frame(self.inner, bg="white" if i % 2 == 0 else "#F8F9FA", height=40)
            row.pack(fill="x"); row.pack_propagate(False)
            color = s.get("color", COLOR_POOL[i % len(COLOR_POOL)])
            tk.Label(row, text="●", fg=color, bg=row.cget("bg"), font=("Arial", 14)).pack(side="left", padx=(8, 2))
            tk.Label(row, text=s["name"], font=("Microsoft YaHei", 9),
                     bg=row.cget("bg"), width=14, anchor="w").pack(side="left", padx=4)
            preview = s["text"][:25] + "..." if len(s["text"]) > 25 else s["text"]
            tk.Label(row, text=preview, font=("Microsoft YaHei", 8),
                     bg=row.cget("bg"), fg="#636E72").pack(side="left", fill="x", expand=True, padx=4)
            tk.Button(row, text="✏️", font=("Segoe UI Emoji", 9), bg=row.cget("bg"), bd=0,
                      relief="flat", cursor="hand2",
                      command=lambda idx=i: self._edit(idx)).pack(side="right", padx=2)
            tk.Button(row, text="🗑️", font=("Segoe UI Emoji", 9), bg=row.cget("bg"), bd=0,
                      relief="flat", cursor="hand2",
                      command=lambda idx=i: self._delete(idx)).pack(side="right", padx=2)
            if i > 0:
                tk.Button(row, text="↑", font=("Arial", 10), bg=row.cget("bg"), bd=0,
                          relief="flat", cursor="hand2",
                          command=lambda idx=i: self._move(idx, -1)).pack(side="right", padx=2)
            if i < len(self.snippets) - 1:
                tk.Button(row, text="↓", font=("Arial", 10), bg=row.cget("bg"), bd=0,
                          relief="flat", cursor="hand2",
                          command=lambda idx=i: self._move(idx, 1)).pack(side="right", padx=2)

    def _add(self):
        self._open_editor(-1)
    def _edit(self, idx):
        self._open_editor(idx)

    def _open_editor(self, idx):
        is_edit = idx >= 0
        editor = tk.Toplevel(self.win)
        editor.title("编辑片段" if is_edit else "添加新片段")
        editor.geometry("400x280")
        editor.attributes("-topmost", True)
        editor.configure(bg="#F5F6FA")
        editor.transient(self.win)
        editor.grab_set()

        tk.Label(editor, text="按钮名称:", font=("Microsoft YaHei", 10), bg="#F5F6FA").pack(anchor="w", padx=20, pady=(15, 2))
        name_entry = tk.Entry(editor, font=("Microsoft YaHei", 10), width=35)
        name_entry.pack(padx=20)
        if is_edit:
            name_entry.insert(0, self.snippets[idx]["name"])
        name_entry.focus_set()

        tk.Label(editor, text="文本内容:", font=("Microsoft YaHei", 10), bg="#F5F6FA").pack(anchor="w", padx=20, pady=(10, 2))
        text_box = tk.Text(editor, font=("Microsoft YaHei", 9), width=40, height=6)
        text_box.pack(padx=20)
        if is_edit:
            text_box.insert("1.0", self.snippets[idx]["text"])

        def do_save():
            name = name_entry.get().strip()
            text = text_box.get("1.0", "end").strip()
            if not name or not text:
                messagebox.showwarning("提示", "名称和内容不能为空", parent=editor); return
            if is_edit:
                self.snippets[idx]["name"] = name
                self.snippets[idx]["text"] = text
            else:
                color = COLOR_POOL[len(self.snippets) % len(COLOR_POOL)]
                self.snippets.append({"name": name, "text": text, "color": color})
            self._refresh()
            editor.destroy()

        bf = tk.Frame(editor, bg="#F5F6FA")
        bf.pack(fill="x", padx=20, pady=15)
        tk.Button(bf, text="保存", font=("Microsoft YaHei", 10), bg="#00B894", fg="white",
                  bd=0, relief="flat", command=do_save, cursor="hand2", padx=20, pady=4).pack(side="right")
        tk.Button(bf, text="取消", font=("Microsoft YaHei", 10), bg="#636E72", fg="white",
                  bd=0, relief="flat", command=editor.destroy, cursor="hand2", padx=20, pady=4).pack(side="right", padx=(0, 10))

    def _delete(self, idx):
        name = self.snippets[idx]["name"]
        if messagebox.askyesno("确认删除", f"确定删除「{name}」吗？"):
            self.snippets.pop(idx)
            self._refresh()

    def _move(self, idx, d):
        new = idx + d
        if 0 <= new < len(self.snippets):
            self.snippets[idx], self.snippets[new] = self.snippets[new], self.snippets[idx]
            self._refresh()

    def _save(self):
        save_snippets(self.snippets)
        self.on_save(self.snippets)
        self.win.destroy()


# ============================================================
# 公式设置窗口
# ============================================================
class FormulaSettingsWindow:
    """管理自定义公式"""
    def __init__(self, master, formulas, on_save):
        self.master = master
        self.formulas = formulas
        self.on_save = on_save
        self.win = None
        self._build()

    def _build(self):
        self.win = tk.Toplevel(self.master)
        self.win.title("⚙ 公式管理")
        self.win.geometry("600x520")
        self.win.attributes("-topmost", True)
        self.win.configure(bg="#F5F6FA")

        tk.Label(self.win, text="🧮 管理计算公式",
                 font=("Microsoft YaHei", 14, "bold"),
                 bg="#F5F6FA", fg="#2D3436").pack(pady=(15, 3))
        tk.Label(self.win, text="变量用 A/B/C/D 引用，支持 + - * / () 和函数 abs/round/min/max",
                 font=("Microsoft YaHei", 8), bg="#F5F6FA", fg="#636E72").pack(pady=(0, 8))

        list_frame = tk.Frame(self.win, bg="white", bd=1, relief="solid")
        list_frame.pack(fill="both", expand=True, padx=15, pady=5)

        canvas = tk.Canvas(list_frame, bg="white", highlightthickness=0)
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=canvas.yview)
        self.inner = tk.Frame(canvas, bg="white")
        self.inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.inner, anchor="nw", width=560)
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self._settings_canvas = canvas
        # 滚轮事件由主面板 bind_all 统一处理，此处不单独绑定
        self._refresh()

        bf = tk.Frame(self.win, bg="#F5F6FA")
        bf.pack(fill="x", padx=15, pady=10)
        tk.Button(bf, text="➕ 添加公式", font=("Microsoft YaHei", 10),
                  bg="#00B894", fg="white", bd=0, relief="flat",
                  command=self._add, cursor="hand2", padx=15, pady=4).pack(side="left")
        tk.Button(bf, text="💾 保存", font=("Microsoft YaHei", 10),
                  bg="#0984E3", fg="white", bd=0, relief="flat",
                  command=self._save, cursor="hand2", padx=15, pady=4).pack(side="right")

    def _refresh(self):
        for w in self.inner.winfo_children():
            w.destroy()
        for i, f in enumerate(self.formulas):
            row = tk.Frame(self.inner, bg="white" if i % 2 == 0 else "#F8F9FA", height=48)
            row.pack(fill="x"); row.pack_propagate(False)

            info = tk.Frame(row, bg=row.cget("bg"))
            info.pack(side="left", fill="x", expand=True, padx=8)
            tk.Label(info, text=f.get("name", f"公式{i+1}"),
                     font=("Microsoft YaHei", 10, "bold"),
                     bg=row.cget("bg"), anchor="w").pack(anchor="w")
            vars_str = ", ".join(f.get("variables", []))
            outputs_str = " | ".join([o.get("label", "") + " = " + o.get("expr", "") for o in f.get("outputs", [])])
            tk.Label(info, text=f"变量: {vars_str}    输出: {outputs_str}",
                     font=("Microsoft YaHei", 7), bg=row.cget("bg"), fg="#636E72",
                     anchor="w").pack(anchor="w")

            btns = tk.Frame(row, bg=row.cget("bg"))
            btns.pack(side="right", padx=4)
            tk.Button(btns, text="✏️", font=("Segoe UI Emoji", 9), bg=row.cget("bg"), bd=0,
                      relief="flat", cursor="hand2",
                      command=lambda idx=i: self._edit(idx)).pack(side="left", padx=2)
            tk.Button(btns, text="🗑️", font=("Segoe UI Emoji", 9), bg=row.cget("bg"), bd=0,
                      relief="flat", cursor="hand2",
                      command=lambda idx=i: self._delete(idx)).pack(side="left", padx=2)
            if i > 0:
                tk.Button(btns, text="↑", font=("Arial", 10), bg=row.cget("bg"), bd=0,
                          relief="flat", cursor="hand2",
                          command=lambda idx=i: self._move(idx, -1)).pack(side="left", padx=2)
            if i < len(self.formulas) - 1:
                tk.Button(btns, text="↓", font=("Arial", 10), bg=row.cget("bg"), bd=0,
                          relief="flat", cursor="hand2",
                          command=lambda idx=i: self._move(idx, 1)).pack(side="left", padx=2)

    def _add(self):
        self._open_editor(-1)
    def _edit(self, idx):
        self._open_editor(idx)

    def _open_editor(self, idx):
        is_edit = idx >= 0
        editor = tk.Toplevel(self.win)
        editor.title("编辑公式" if is_edit else "添加新公式")
        editor.geometry("520x580")
        editor.attributes("-topmost", True)
        editor.configure(bg="#F5F6FA")
        editor.transient(self.win)
        editor.grab_set()

        # 公式名称
        tk.Label(editor, text="公式名称:", font=("Microsoft YaHei", 10, "bold"),
                 bg="#F5F6FA").pack(anchor="w", padx=20, pady=(15, 2))
        name_entry = tk.Entry(editor, font=("Microsoft YaHei", 10), width=40)
        name_entry.pack(padx=20)
        if is_edit:
            name_entry.insert(0, self.formulas[idx]["name"])
        name_entry.focus_set()

        # ── 变量区域 ──
        tk.Label(editor, text="变量（每行一个，自动标记为 A/B/C/D…）:",
                 font=("Microsoft YaHei", 9, "bold"), bg="#F5F6FA").pack(anchor="w", padx=20, pady=(12, 2))
        vars_frame = tk.Frame(editor, bg="#F5F6FA")
        vars_frame.pack(fill="x", padx=20)

        var_entries = []

        def add_var_row(default_val=""):
            row = tk.Frame(vars_frame, bg="#F5F6FA")
            row.pack(fill="x", pady=1)
            letter_lbl = tk.Label(row, text=f"{chr(65 + len(var_entries))}",
                                   font=("Microsoft YaHei", 9, "bold"),
                                   bg="#F5F6FA", fg="#0984E3", width=2)
            letter_lbl.pack(side="left", padx=(0, 4))
            e = tk.Entry(row, font=("Microsoft YaHei", 9), width=20)
            e.pack(side="left", fill="x", expand=True)
            if default_val:
                e.insert(0, default_val)

            def remove_row():
                row.destroy()
                _refresh_var_letters()

            tk.Button(row, text="✕", font=("Arial", 8), bg="#FF6B6B", fg="white",
                      bd=0, relief="flat", command=remove_row, cursor="hand2",
                      padx=4).pack(side="right", padx=(4, 0))
            var_entries.append((row, e, letter_lbl))
            return row

        def _refresh_var_letters():
            # 清理空行
            valid = [(r, e, l) for r, e, l in var_entries if r.winfo_exists()]
            var_entries.clear()
            var_entries.extend(valid)
            for i, (r, e, l) in enumerate(var_entries):
                l.config(text=chr(65 + i))

        tk.Button(editor, text="➕ 添加变量", font=("Microsoft YaHei", 8),
                  bg="#DFE6E9", fg="#2D3436", bd=0, relief="flat",
                  command=add_var_row, cursor="hand2", padx=8, pady=2).pack(anchor="w", padx=20, pady=4)

        # 预填变量
        if is_edit:
            for v in self.formulas[idx].get("variables", []):
                add_var_row(v)
        else:
            add_var_row()

        # ── 默认值区域 ──
        tk.Label(editor, text="默认值（可选，格式: 变量名=值）:",
                 font=("Microsoft YaHei", 9, "bold"), bg="#F5F6FA").pack(anchor="w", padx=20, pady=(8, 2))
        defaults_entry = tk.Entry(editor, font=("Microsoft YaHei", 9), width=50)
        defaults_entry.pack(padx=20)
        if is_edit:
            defs = self.formulas[idx].get("defaults", {})
            defaults_entry.insert(0, ", ".join(f"{k}={v}" for k, v in defs.items()))

        # ── 输出表达式区域 ──
        tk.Label(editor, text="输出表达式（标签 = 公式）:",
                 font=("Microsoft YaHei", 9, "bold"), bg="#F5F6FA").pack(anchor="w", padx=20, pady=(12, 2))
        outputs_frame = tk.Frame(editor, bg="#F5F6FA")
        outputs_frame.pack(fill="x", padx=20)

        output_rows = []

        def add_output_row(label_val="", expr_val=""):
            row = tk.Frame(outputs_frame, bg="#F5F6FA")
            row.pack(fill="x", pady=1)
            lbl_e = tk.Entry(row, font=("Microsoft YaHei", 9), width=10)
            lbl_e.pack(side="left", padx=(0, 4))
            if label_val:
                lbl_e.insert(0, label_val)
            tk.Label(row, text="=", font=("Microsoft YaHei", 9, "bold"),
                     bg="#F5F6FA").pack(side="left", padx=2)
            expr_e = tk.Entry(row, font=("Microsoft YaHei", 9), width=25)
            expr_e.pack(side="left", fill="x", expand=True)
            if expr_val:
                expr_e.insert(0, expr_val)

            def remove_row():
                row.destroy()

            tk.Button(row, text="✕", font=("Arial", 8), bg="#FF6B6B", fg="white",
                      bd=0, relief="flat", command=remove_row, cursor="hand2",
                      padx=4).pack(side="right", padx=(4, 0))
            output_rows.append((row, lbl_e, expr_e))

        tk.Button(editor, text="➕ 添加输出", font=("Microsoft YaHei", 8),
                  bg="#DFE6E9", fg="#2D3436", bd=0, relief="flat",
                  command=add_output_row, cursor="hand2", padx=8, pady=2).pack(anchor="w", padx=20, pady=4)

        if is_edit:
            for o in self.formulas[idx].get("outputs", []):
                add_output_row(o.get("label", ""), o.get("expr", ""))
        else:
            add_output_row()

        # ── 保存 ──
        def do_save():
            name = name_entry.get().strip()
            if not name:
                messagebox.showwarning("提示", "请输入公式名称", parent=editor); return

            variables = []
            for r, e, l in var_entries:
                if r.winfo_exists():
                    v = e.get().strip()
                    if v:
                        variables.append(v)
            if not variables:
                messagebox.showwarning("提示", "至少需要一个变量", parent=editor); return

            # 解析默认值
            defaults = {}
            defs_raw = defaults_entry.get().strip()
            if defs_raw:
                for part in defs_raw.split(","):
                    part = part.strip()
                    if "=" in part:
                        k, v = part.split("=", 1)
                        defaults[k.strip()] = v.strip()

            outputs = []
            for r, lbl_e, expr_e in output_rows:
                if r.winfo_exists():
                    lbl = lbl_e.get().strip()
                    expr = expr_e.get().strip()
                    if lbl and expr:
                        outputs.append({"label": lbl, "expr": expr})
            if not outputs:
                messagebox.showwarning("提示", "至少需要一个输出表达式", parent=editor); return

            # 验证表达式语法
            var_letters = {chr(65 + i): 1.0 for i in range(len(variables))}
            for o in outputs:
                try:
                    safe_eval_expr(o["expr"], var_letters)
                except ValueError as e:
                    messagebox.showwarning("公式错误", f"输出「{o['label']}」: {e}", parent=editor)
                    return

            formula = {
                "name": name,
                "variables": variables,
                "defaults": defaults,
                "outputs": outputs,
            }

            if is_edit:
                self.formulas[idx] = formula
            else:
                self.formulas.append(formula)
            self._refresh()
            editor.destroy()

        bf = tk.Frame(editor, bg="#F5F6FA")
        bf.pack(fill="x", padx=20, pady=15)
        tk.Button(bf, text="保存", font=("Microsoft YaHei", 10), bg="#00B894", fg="white",
                  bd=0, relief="flat", command=do_save, cursor="hand2", padx=20, pady=4).pack(side="right")
        tk.Button(bf, text="取消", font=("Microsoft YaHei", 10), bg="#636E72", fg="white",
                  bd=0, relief="flat", command=editor.destroy, cursor="hand2", padx=20, pady=4).pack(side="right", padx=(0, 10))

    def _delete(self, idx):
        name = self.formulas[idx]["name"]
        if messagebox.askyesno("确认删除", f"确定删除公式「{name}」吗？"):
            self.formulas.pop(idx)
            self._refresh()

    def _move(self, idx, d):
        new = idx + d
        if 0 <= new < len(self.formulas):
            self.formulas[idx], self.formulas[new] = self.formulas[new], self.formulas[idx]
            self._refresh()

    def _save(self):
        save_formulas(self.formulas)
        self.on_save(self.formulas)
        self.win.destroy()


# ============================================================
# 主应用
# ============================================================
class QuickPasteApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("法务效率助手")
        self.root.geometry("1x1-99999-99999")
        self.root.overrideredirect(True)
        if IS_WINDOWS:
            self.root.attributes("-alpha", 0.0)
            self.root.attributes("-toolwindow", True)
        self.root.withdraw()
        self.root.configure(bg="#2D3436")

        self.snippets = load_snippets()
        self.formulas = load_formulas()
        self.floating_panel = None
        self.settings_window = None
        self._hotkey_id = None

        self._init_hotkey()
        self._show_floating_panel()
        self._show_startup_notice()

    def _init_hotkey(self):
        try:
            self._hotkey_id = keyboard.add_hotkey(
                "ctrl+alt+q", lambda: self.root.after(0, self._toggle_panel), suppress=False
            )
            print("✅ 全局热键: Ctrl+Alt+Q")
        except Exception as e:
            print(f"⚠️ 热键失败: {e}")

    def _toggle_panel(self):
        self._force_hide_root()
        if self.floating_panel:
            if self.floating_panel._visible:
                self.floating_panel._hide_panel()
            else:
                self.floating_panel._show_panel()

    def _force_hide_root(self):
        try:
            self.root.withdraw()
            if IS_WINDOWS:
                self.root.attributes("-alpha", 0.0)
            self.root.geometry("1x1-99999-99999")
        except Exception:
            pass

    def _show_floating_panel(self):
        self.floating_panel = FloatingPanel(self.root, self.snippets, self.formulas, app=self)
        self.floating_panel._show_panel()

    def show_settings(self, snippets, on_save):
        if self.settings_window and self.settings_window.win and self.settings_window.win.winfo_exists():
            self.settings_window.win.lift(); return
        self.settings_window = SettingsWindow(self.root, snippets, on_save)

    def show_formula_settings(self, formulas, on_save):
        if self.settings_window and self.settings_window.win and self.settings_window.win.winfo_exists():
            self.settings_window.win.lift(); return
        self.settings_window = FormulaSettingsWindow(self.root, formulas, on_save)

    def _show_startup_notice(self):
        notice = tk.Toplevel(self.root)
        notice.title("启动成功")
        notice.geometry("420x280")
        notice.attributes("-topmost", True)
        notice.configure(bg="#2D3436")
        notice.update_idletasks()
        sw, sh = notice.winfo_screenwidth(), notice.winfo_screenheight()
        notice.geometry(f"+{sw//2-210}+{sh//2-140}")

        tk.Label(notice, text="✅ 法务效率助手 v3.0 已启动",
                 font=("Microsoft YaHei", 13, "bold"),
                 bg="#2D3436", fg="#00B894").pack(pady=(15, 8))
        tk.Label(notice,
                 text="全局热键：Ctrl + Alt + Q\n\n"
                      "📋 快捷粘贴 → 一键粘贴预设文本\n"
                      "🧮 自定义公式 → 支持增删改排序\n"
                      "🔄 格式转换 → 日期 / 小数格式化\n\n"
                      "计算结果可直接复制到剪贴板",
                 font=("Microsoft YaHei", 10), bg="#2D3436", fg="white",
                 justify="left").pack(padx=20)
        tk.Button(notice, text="知道了", font=("Microsoft YaHei", 10),
                  bg="#00B894", fg="white", bd=0, relief="flat",
                  command=notice.destroy, cursor="hand2", padx=20, pady=4).pack(pady=8)

        def auto_close():
            try:
                notice.destroy()
            except Exception:
                pass
            self._force_hide_root()
        self.root.after(4000, auto_close)

    def run(self):
        self.root.mainloop()

    def on_closing(self):
        if self._hotkey_id is not None:
            try:
                keyboard.remove_hotkey(self._hotkey_id)
            except Exception:
                pass
            keyboard.unhook_all()
        self.root.destroy()


# ============================================================
# 功能函数
# ============================================================
def paste_text_to_active_window(text):
    pyperclip.copy(text)
    time.sleep(0.05)
    if IS_WINDOWS:
        try:
            win32api.keybd_event(0x11, 0, 0, 0)
            win32api.keybd_event(0x56, 0, 0, 0)
            time.sleep(0.02)
            win32api.keybd_event(0x56, 0, win32con.KEYEVENTF_KEYUP, 0)
            win32api.keybd_event(0x11, 0, win32con.KEYEVENTF_KEYUP, 0)
            return True
        except Exception:
            return False
    return False

def copy_text_only(text):
    pyperclip.copy(text)


# ============================================================
# 入口
# ============================================================
def check_dependencies():
    if MISSING_DEPS:
        print("=" * 50)
        print("❌ 缺少依赖：" + ", ".join(MISSING_DEPS))
        print("请运行：pip install pyperclip keyboard pywin32")
        print("=" * 50)
        try:
            root = tk.Tk(); root.withdraw()
            messagebox.showerror("缺少依赖", f"缺少：{', '.join(MISSING_DEPS)}\n\n请运行：\npip install pyperclip keyboard pywin32")
            root.destroy()
        except Exception:
            pass
        sys.exit(1)

def main():
    check_dependencies()
    app = QuickPasteApp()
    app.run()

if __name__ == "__main__":
    main()
