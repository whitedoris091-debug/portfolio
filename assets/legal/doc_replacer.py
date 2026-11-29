#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文书模板替换工具 v3.0
- 多模板管理：每个 Word 模板对应一套字段配置，保存命名后可随时切换
- 上传 Word 模板，定义替换字段（精确文本匹配）
- 日常使用时填入新值，一键替换所有字段
- 保持原文档格式（字体、大小、颜色等不变）
- 支持导出 Word (.docx) 和 PDF
- 自动识别【...】和 [...] 两种占位符格式
- 支持替换后在线预览（未替换占位符红色高亮）
- 无边框窗口 + 自定义标题栏
- 全局热键 Ctrl+Alt+R 切换窗口显隐
依赖安装：pip install python-docx pywin32 keyboard
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import json, os, sys, re, copy, ctypes

# ---- 依赖检查 ----
MISSING_DEPS = []
try:
    from docx import Document
    from docx.shared import Pt, RGBColor
except ImportError:
    MISSING_DEPS.append("python-docx")

IS_WINDOWS = sys.platform == "win32"
if IS_WINDOWS:
    try:
        import win32com.client
    except ImportError:
        MISSING_DEPS.append("pywin32")

try:
    import keyboard
except ImportError:
    MISSING_DEPS.append("keyboard")

# ============================================================
# 路径 & 常量
# ============================================================
CONFIG_DIR = os.path.join(os.path.expanduser("~"), ".doc_replacer")
TEMPLATES_FILE = os.path.join(CONFIG_DIR, "templates.json")
FIELDS_FILE = os.path.join(CONFIG_DIR, "fields.json")  # 旧版兼容
LOG_FILE = os.path.join(CONFIG_DIR, "startup.log")

def log(msg):
    """写入启动日志，方便排查问题"""
    try:
        os.makedirs(CONFIG_DIR, exist_ok=True)
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(f"[{__import__('datetime').datetime.now().strftime('%H:%M:%S')}] {msg}\n")
    except Exception:
        pass


# ============================================================
# 数据持久化（多模板）
# ============================================================
def load_templates():
    """加载所有模板配置，返回 dict: {name: {template_path, fields}}"""
    templates = {}

    # 尝试加载新版 templates.json
    if os.path.exists(TEMPLATES_FILE):
        try:
            with open(TEMPLATES_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass

    # 兼容旧版 fields.json：迁移为默认模板
    if os.path.exists(FIELDS_FILE):
        try:
            with open(FIELDS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list) and data:
                    templates["默认模板"] = {"template_path": "", "fields": data}
                    save_templates(templates)
        except Exception:
            pass

    return templates


def save_templates(templates):
    """保存所有模板配置"""
    os.makedirs(CONFIG_DIR, exist_ok=True)
    with open(TEMPLATES_FILE, "w", encoding="utf-8") as f:
        json.dump(templates, f, ensure_ascii=False, indent=2)


# ============================================================
# Word 文档处理
# ============================================================
def extract_all_text(doc):
    """提取文档全部文本（用于预览）"""
    lines = []
    for para in doc.paragraphs:
        lines.append(para.text)
    return "\n".join(lines)


def detect_placeholders(doc):
    """自动检测【...】、〔...〕和 [...] 格式的占位符"""
    placeholders = []
    seen = set()
    pattern = re.compile(r'[【〔\[]([^\]】〕]+)[】〕\]]')
    for para in doc.paragraphs:
        for m in pattern.finditer(para.text):
            inner = m.group(1)
            full = m.group(0)
            if full not in seen:
                seen.add(full)
                placeholders.append({
                    "field_name": inner.strip(),
                    "match_text": full
                })
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for m in pattern.finditer(para.text):
                        inner = m.group(1)
                        full = m.group(0)
                        if full not in seen:
                            seen.add(full)
                            placeholders.append({
                                "field_name": inner.strip(),
                                "match_text": full
                            })
    return placeholders


def replace_fields_in_doc(doc, replacements):
    """
    替换文档中的字段。
    replacements: {match_text: new_value}
    支持【...】、〔...〕和 [...] 三种括号格式。
    处理 Word 将括号和内容拆到不同 run 的各种情况。
    保持原有格式（字体、大小、颜色、粗体等）
    """
    replaced_count = 0

    def process_runs(paragraph, replacements):
        nonlocal replaced_count
        runs = paragraph.runs
        if not runs:
            return

        for match_text, new_value in replacements.items():
            if match_text not in paragraph.text:
                continue

            # 提取括号内内容，识别括号类型
            open_b = close_b = None
            ob_char = cb_char = None
            for i, c in enumerate(match_text):
                if c in '【〔[':
                    open_b = i
                    ob_char = c
                elif c in '】〕]':
                    close_b = i
                    cb_char = c
                    break
            if open_b is None or close_b is None:
                continue
            prefix = match_text[:open_b]
            inner = match_text[open_b+1:close_b]
            suffix = match_text[close_b+1:]

            # 确定期望的闭括号字符
            cb_expected = cb_char

            # ── Case 1: 整个匹配在单个 run 内（替换所有出现）──
            found_single = False
            for run in runs:
                if match_text in run.text:
                    cnt = run.text.count(match_text)
                    run.text = run.text.replace(match_text, prefix + new_value + suffix)
                    replaced_count += cnt
                    found_single = True
                    break

            if found_single:
                continue

            # ── Case 2: 跨 run 替换（括号和内容可能分散在多个 run）──
            i = 0
            while i < len(runs):
                found_cross = False
                rt = runs[i].text
                ob_pos = rt.rfind(ob_char)
                if ob_pos < 0:
                    i += 1
                    continue
                if prefix and not rt.startswith(prefix):
                    if prefix + ob_char not in rt:
                        i += 1
                        continue
                    ob_pos = rt.rfind(prefix + ob_char)
                    if ob_pos < 0:
                        i += 1
                        continue
                    run_prefix = rt[:ob_pos]
                    ob_trailing = rt[ob_pos + len(prefix) + 1:]
                else:
                    run_prefix = rt[:ob_pos]
                    ob_trailing = rt[ob_pos + 1:]

                content_text = ob_trailing
                j = i + 1
                while j < len(runs):
                    rjt = runs[j].text
                    cb_pos = rjt.find(cb_expected)
                    if cb_pos >= 0:
                        run_suffix = rjt[cb_pos + 1:]
                        content_text += rjt[:cb_pos]
                        if content_text.strip() == inner.strip():
                            content_runs = list(range(i + 1, j))
                            if content_runs:
                                runs[content_runs[0]].text = new_value
                                runs[i].text = run_prefix
                                runs[j].text = run_suffix
                                for k in content_runs[1:]:
                                    runs[k].text = ""
                            else:
                                runs[i].text = run_prefix + new_value
                                runs[j].text = run_suffix
                            replaced_count += 1
                            found_cross = True
                            i = j + 1
                            break
                        else:
                            content_text += rjt
                            j += 1
                    else:
                        content_text += rjt
                        j += 1
                if not found_cross:
                    i += 1

    # 正文段落
    for para in doc.paragraphs:
        process_runs(para, replacements)

    # 表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    process_runs(para, replacements)

    # 页眉页脚
    for section in doc.sections:
        for para in section.header.paragraphs:
            process_runs(para, replacements)
        for para in section.footer.paragraphs:
            process_runs(para, replacements)

    return replaced_count


def export_pdf(docx_path, pdf_path):
    """使用 Word COM 接口导出 PDF"""
    if not IS_WINDOWS:
        raise RuntimeError("PDF 导出仅支持 Windows")
    word = None
    doc = None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        doc = word.Documents.Open(os.path.abspath(docx_path))
        doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17)
    finally:
        if doc:
            doc.Close(False)
        if word:
            word.Quit()


# ============================================================
# 主应用
# ============================================================
class DocReplacerApp:
    def __init__(self):
        log("=== 启动 doc_replacer v3.0 ===")
        self.root = tk.Tk()
        self.root.title("文书模板替换工具 v3.0")
        # 隐藏 root，用 Toplevel 做主 UI（和 quick_paste 同方案）
        self.root.geometry("1x1-99999-99999")
        self.root.overrideredirect(True)
        self.root.withdraw()
        log("root 已隐藏")

        # 主 UI 用 Toplevel
        self.win = tk.Toplevel(self.root)
        self.win.title("文书模板替换工具 v3.0")
        self.win.geometry("440x680")
        self.win.minsize(400, 500)
        self.win.configure(bg="#F5F6FA")
        self.win.overrideredirect(True)
        self._visible = False
        log("Toplevel 已创建")

        # 多模板数据
        self.all_templates = load_templates()
        log(f"已加载 {len(self.all_templates)} 个模板: {list(self.all_templates.keys())}")
        self.current_template_name = ""  # 当前选中的模板名
        self.fields_config = []          # 当前模板的字段配置
        self._use_template_path = None   # 待替换文档路径（日常使用）
        self._current_template_path = None  # 当前模板的原始 Word 文件路径
        self._use_vars = {}
        self._use_entries = {}
        self._field_rows = []

        log("开始构建 UI...")
        self._build_title_bar()
        log("标题栏构建完成")
        self._build_ui()
        log("UI 构建完成")
        self._init_hotkey()

        # 如果有已保存的模板，自动选中第一个
        if self.all_templates:
            first_name = list(self.all_templates.keys())[0]
            log(f"自动选中模板: {first_name}")
            self._select_template_by_name(first_name)

        # 启动时确保窗口显示
        self.win.deiconify()
        self._force_foreground()
        self._visible = True
        log("启动完成，窗口已显示")

    def _build_title_bar(self):
        """自定义标题栏：可拖拽 + 只有隐藏按钮"""
        self.title_bar = tk.Frame(self.win, bg="#2D3436", height=32, relief="flat", bd=0)
        self.title_bar.pack(fill="x", side="top")
        self.title_bar.pack_propagate(False)

        tk.Label(self.title_bar, text="📄 文书模板替换工具 v3.0",
                 font=("Microsoft YaHei", 10, "bold"),
                 bg="#2D3436", fg="#DFE6E9").pack(side="left", padx=10)

        hide_btn = tk.Button(self.title_bar, text="—", font=("Microsoft YaHei", 9),
                             bg="#2D3436", fg="white", bd=0, relief="flat",
                             width=3, cursor="hand2",
                             command=self._hide_window)
        hide_btn.pack(side="right", padx=4, pady=2)

        self.title_bar.bind("<ButtonPress-1>", self._start_drag)
        self.title_bar.bind("<B1-Motion>", self._do_drag)
        for child in self.title_bar.winfo_children():
            if child != hide_btn:
                child.bind("<ButtonPress-1>", self._start_drag)
                child.bind("<B1-Motion>", self._do_drag)

    def _start_drag(self, event):
        self._drag_x = event.x
        self._drag_y = event.y

    def _do_drag(self, event):
        x = self.win.winfo_x() + event.x - self._drag_x
        y = self.win.winfo_y() + event.y - self._drag_y
        self.win.geometry(f"+{x}+{y}")

    def _hide_window(self):
        if self.win and self.win.winfo_exists():
            self.win.withdraw()
        self._visible = False

    def _init_hotkey(self):
        try:
            self._hotkey_id = keyboard.add_hotkey(
                "ctrl+alt+r", lambda: self.root.after(0, self._toggle_visibility), suppress=False
            )
            print("✅ 全局热键: Ctrl+Alt+R")
        except Exception as e:
            print(f"⚠️ 热键注册失败: {e}")

    def _toggle_visibility(self):
        if self._visible:
            if self.win and self.win.winfo_exists():
                self.win.withdraw()
            self._visible = False
        else:
            if self.win is None or not self.win.winfo_exists():
                self.win = tk.Toplevel(self.root)
                self.win.title("文书模板替换工具 v3.0")
                self.win.geometry("440x680")
                self.win.minsize(400, 500)
                self.win.configure(bg="#F5F6FA")
                self.win.overrideredirect(True)
                self._build_ui()
                if self.all_templates and self.current_template_name:
                    self._select_template_by_name(self.current_template_name)
            self.win.deiconify()
            self._force_foreground()
            self._visible = True

    def _force_foreground(self):
        self.win.attributes('-topmost', True)
        self.win.lift()
        self.win.focus_force()
        self.win.update()

    # ============================================================
    # UI 构建
    # ============================================================
    def _build_ui(self):
        style = ttk.Style()
        style.configure("Doc.TNotebook", background="#F5F6FA")
        style.configure("Doc.TNotebook.Tab", padding=[12, 4], font=("Microsoft YaHei", 10, "bold"))

        self.notebook = ttk.Notebook(self.win, style="Doc.TNotebook")
        self.notebook.pack(fill="both", expand=True, padx=4, pady=4)

        self.setup_frame = tk.Frame(self.notebook, bg="#F5F6FA")
        self.use_frame = tk.Frame(self.notebook, bg="#F5F6FA")
        self.notebook.add(self.setup_frame, text="⚙️ 模板设置")
        self.notebook.add(self.use_frame, text="📝 日常使用")

        self._build_setup_tab()
        log("setup tab 构建完成")
        self._build_use_tab()
        log("use tab 构建完成")

        # 统一绑定鼠标滚轮：根据当前标签页滚动对应的 canvas
        self.win.bind_all("<MouseWheel>", self._on_global_mousewheel)

    def _on_global_mousewheel(self, event):
        """根据当前激活的标签页，滚动对应的 canvas"""
        try:
            current = self.notebook.index(self.notebook.select())
        except Exception:
            return
        if current == 0 and hasattr(self, '_fields_canvas'):
            self._fields_canvas.yview_scroll(-1 * (event.delta // 120), "units")
        elif current == 1 and hasattr(self, '_use_canvas'):
            self._use_canvas.yview_scroll(-1 * (event.delta // 120), "units")

    # ============================================================
    # Tab 1: 模板设置（含模板管理）
    # ============================================================
    def _build_setup_tab(self):
        parent = self.setup_frame

        # ── 模板管理区 ──
        mgr_frame = tk.LabelFrame(parent, text="📁 模板管理",
                                   font=("Microsoft YaHei", 9, "bold"),
                                   bg="#F5F6FA", fg="#2D3436", padx=8, pady=6)
        mgr_frame.pack(fill="x", padx=8, pady=(8, 4))

        # 模板选择行
        select_row = tk.Frame(mgr_frame, bg="#F5F6FA")
        select_row.pack(fill="x")
        tk.Label(select_row, text="当前模板:", font=("Microsoft YaHei", 9, "bold"),
                 bg="#F5F6FA", fg="#2D3436").pack(side="left", padx=(0, 4))
        self._template_selector = ttk.Combobox(
            select_row, state="readonly", width=18,
            font=("Microsoft YaHei", 9),
            values=list(self.all_templates.keys())
        )
        self._template_selector.pack(side="left", fill="x", expand=True, padx=(0, 4))
        self._template_selector.bind("<<ComboboxSelected>>", self._on_template_select)

        tk.Button(select_row, text="🗑 删除", font=("Microsoft YaHei", 8),
                  bg="#D63031", fg="white", bd=0, relief="flat",
                  command=self._delete_template, cursor="hand2", padx=6, pady=2).pack(side="right")

        # ── 文件选择 ──
        file_frame = tk.LabelFrame(parent, text="① 选择模板文件",
                                    font=("Microsoft YaHei", 9, "bold"),
                                    bg="#F5F6FA", fg="#2D3436", padx=8, pady=6)
        file_frame.pack(fill="x", padx=8, pady=(4, 4))

        path_row = tk.Frame(file_frame, bg="#F5F6FA")
        path_row.pack(fill="x")
        self._template_var = tk.StringVar()
        tk.Entry(path_row, textvariable=self._template_var, font=("Microsoft YaHei", 8),
                 bg="white", bd=1, relief="solid", state="readonly",
                 readonlybackground="white").pack(side="left", fill="x", expand=True, padx=(0, 4))
        tk.Button(path_row, text="选择文件", font=("Microsoft YaHei", 9),
                  bg="#0984E3", fg="white", bd=0, relief="flat",
                  command=self._select_template, cursor="hand2", padx=10, pady=2).pack(side="right")

        detect_row = tk.Frame(file_frame, bg="#F5F6FA")
        detect_row.pack(fill="x", pady=(6, 0))
        tk.Button(detect_row, text="🔍 自动检测占位符", font=("Microsoft YaHei", 9),
                  bg="#00B894", fg="white", bd=0, relief="flat",
                  command=self._auto_detect, cursor="hand2", padx=10, pady=2).pack(side="left")
        tk.Label(detect_row, text="支持【...】和 [...] 两种格式",
                 font=("Microsoft YaHei", 8), bg="#F5F6FA", fg="#636E72").pack(side="left", padx=6)

        # ── 字段列表 ──
        fields_frame = tk.LabelFrame(parent, text="② 定义替换字段",
                                      font=("Microsoft YaHei", 9, "bold"),
                                      bg="#F5F6FA", fg="#2D3436", padx=8, pady=6)
        fields_frame.pack(fill="both", expand=True, padx=8, pady=4)

        header = tk.Frame(fields_frame, bg="#DFE6E9")
        header.pack(fill="x")
        tk.Label(header, text="字段名称", font=("Microsoft YaHei", 8, "bold"),
                 bg="#DFE6E9", fg="#2D3436", width=10, anchor="w").pack(side="left", padx=2, pady=2)
        tk.Label(header, text="要替换的原文（精确匹配）", font=("Microsoft YaHei", 8, "bold"),
                 bg="#DFE6E9", fg="#2D3436", anchor="w").pack(side="left", fill="x", expand=True, padx=2, pady=2)
        tk.Label(header, text="", font=("Microsoft YaHei", 8), bg="#DFE6E9", width=4).pack(side="right", padx=2, pady=2)

        self._fields_canvas_frame = tk.Frame(fields_frame, bg="#F5F6FA")
        self._fields_canvas_frame.pack(fill="both", expand=True)
        self._fields_canvas = tk.Canvas(self._fields_canvas_frame, bg="#F5F6FA", highlightthickness=0)
        fields_sb = ttk.Scrollbar(self._fields_canvas_frame, orient="vertical", command=self._fields_canvas.yview)
        self._fields_scroll_inner = tk.Frame(self._fields_canvas, bg="#F5F6FA")
        self._fields_scroll_inner.bind("<Configure>",
                                        lambda e: self._fields_canvas.configure(scrollregion=self._fields_canvas.bbox("all")))
        self._fields_canvas.create_window((0, 0), window=self._fields_scroll_inner, anchor="nw", width=380)
        self._fields_canvas.configure(yscrollcommand=fields_sb.set)
        self._fields_canvas.pack(side="left", fill="both", expand=True)
        fields_sb.pack(side="right", fill="y")
        def _on_fields_canvas_configure(event):
            items = self._fields_canvas.find_withtag("all")
            if items:
                self._fields_canvas.itemconfig(items[0], width=event.width)
        self._fields_canvas.bind("<Configure>", _on_fields_canvas_configure)

        add_row = tk.Frame(fields_frame, bg="#F5F6FA")
        add_row.pack(fill="x", pady=(4, 0))
        tk.Button(add_row, text="＋ 添加字段", font=("Microsoft YaHei", 9),
                  bg="#6C5CE7", fg="white", bd=0, relief="flat",
                  command=self._add_field_row, cursor="hand2", padx=12, pady=2).pack(side="left")
        tk.Button(add_row, text="🗑 清空全部", font=("Microsoft YaHei", 9),
                  bg="#D63031", fg="white", bd=0, relief="flat",
                  command=self._clear_all_fields, cursor="hand2", padx=12, pady=2).pack(side="left", padx=6)

        # ── 保存区（模板名 + 保存按钮）──
        save_frame = tk.Frame(parent, bg="#F5F6FA")
        save_frame.pack(fill="x", padx=8, pady=8)

        tk.Label(save_frame, text="模板名称:", font=("Microsoft YaHei", 9),
                 bg="#F5F6FA", fg="#2D3436").pack(side="left", padx=(0, 4))
        self._template_name_var = tk.StringVar()
        tk.Entry(save_frame, textvariable=self._template_name_var, font=("Microsoft YaHei", 9),
                 bg="white", bd=1, relief="solid", width=12).pack(side="left", padx=(0, 6))

        tk.Button(save_frame, text="💾 保存模板", font=("Microsoft YaHei", 10, "bold"),
                  bg="#00B894", fg="white", bd=0, relief="flat",
                  command=self._save_template, cursor="hand2", padx=12, pady=4).pack(side="left")

    # ────────────────────────────────────────
    # 模板管理方法
    # ────────────────────────────────────────
    def _on_template_select(self, event=None):
        """下拉选择器切换模板"""
        name = self._template_selector.get()
        if name:
            self._select_template_by_name(name)

    def _select_template_by_name(self, name):
        """加载指定模板的字段配置到编辑区"""
        if name not in self.all_templates:
            return
        self.current_template_name = name
        tpl = self.all_templates[name]
        self._current_template_path = tpl.get("template_path", "")
        self.fields_config = tpl.get("fields", [])

        # 更新 UI
        self._template_name_var.set(name)
        if self._current_template_path:
            self._template_var.set(os.path.basename(self._current_template_path))
        else:
            self._template_var.set("")

        # 刷新字段列表
        self._clear_all_fields()
        for field in self.fields_config:
            if isinstance(field, dict):
                self._add_field_row(field.get("field_name", ""), field.get("match_text", ""))

        # 刷新日常使用标签页
        self._rebuild_use_tab()

    def _select_template(self):
        """选择 Word 模板文件"""
        path = filedialog.askopenfilename(
            title="选择 Word 模板",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")]
        )
        if path:
            self._current_template_path = path
            self._template_var.set(os.path.basename(path))
            self._show_toast(f"✅ 已加载模板")

    def _auto_detect(self):
        """自动检测占位符"""
        if not self._current_template_path:
            self._show_toast("⚠️ 请先选择模板文件")
            return
        try:
            doc = Document(self._current_template_path)
            placeholders = detect_placeholders(doc)
            if not placeholders:
                self._show_toast("⚠️ 未检测到占位符，请手动添加字段")
                return
            self._clear_all_fields()
            for ph in placeholders:
                self._add_field_row(ph["field_name"], ph["match_text"])
            self._show_toast(f"✅ 检测到 {len(placeholders)} 个占位符")
        except Exception as e:
            self._show_toast(f"⚠️ 读取失败: {e}")

    def _add_field_row(self, name="", match=""):
        row = tk.Frame(self._fields_scroll_inner, bg="#F5F6FA")
        row.pack(fill="x", padx=2, pady=2)

        name_entry = tk.Entry(row, font=("Microsoft YaHei", 9), width=10, bg="white",
                              bd=1, relief="solid")
        name_entry.pack(side="left", padx=2)
        if name:
            name_entry.insert(0, name)

        match_entry = tk.Entry(row, font=("Microsoft YaHei", 9), bg="white",
                               bd=1, relief="solid")
        match_entry.pack(side="left", fill="x", expand=True, padx=2)
        if match:
            match_entry.insert(0, match)

        del_btn = tk.Button(row, text="✕", font=("Microsoft YaHei", 8),
                            bg="#FF6B6B", fg="white", bd=0, relief="flat",
                            width=2, cursor="hand2",
                            command=lambda r=row: self._del_field_row(r))
        del_btn.pack(side="right", padx=2)

        self._field_rows.append((row, name_entry, match_entry))

    def _del_field_row(self, row_widget):
        for i, (r, ne, me) in enumerate(self._field_rows):
            if r == row_widget:
                r.destroy()
                self._field_rows.pop(i)
                break

    def _clear_all_fields(self):
        for r, ne, me in self._field_rows:
            r.destroy()
        self._field_rows.clear()

    def _save_template(self):
        """保存当前模板（字段 + 文件路径）"""
        # 收集字段
        fields = []
        for r, name_entry, match_entry in self._field_rows:
            name = name_entry.get().strip()
            match = match_entry.get().strip()
            if name and match:
                fields.append({"field_name": name, "match_text": match})

        if not fields:
            self._show_toast("⚠️ 至少需要一个有效字段")
            return

        # 获取模板名称
        tpl_name = self._template_name_var.get().strip()
        if not tpl_name:
            self._show_toast("⚠️ 请输入模板名称")
            return

        # 保存到 all_templates
        self.all_templates[tpl_name] = {
            "template_path": self._current_template_path or "",
            "fields": fields
        }
        self.current_template_name = tpl_name
        self.fields_config = fields
        save_templates(self.all_templates)

        # 刷新选择器
        self._refresh_template_selector()
        self._template_selector.set(tpl_name)
        self._rebuild_use_tab()

        self._show_toast(f"✅ 模板「{tpl_name}」已保存（{len(fields)} 个字段）")

    def _delete_template(self):
        """删除当前选中的模板"""
        name = self._template_selector.get()
        if not name:
            self._show_toast("⚠️ 请先选择要删除的模板")
            return

        if not messagebox.askyesno("确认删除", f"确定要删除模板「{name}」吗？"):
            return

        del self.all_templates[name]
        save_templates(self.all_templates)

        if self.current_template_name == name:
            self.current_template_name = ""
            self.fields_config = []
            self._current_template_path = ""
            self._template_name_var.set("")
            self._template_var.set("")
            self._clear_all_fields()

        self._refresh_template_selector()

        # 自动选中第一个
        if self.all_templates:
            first_name = list(self.all_templates.keys())[0]
            self._select_template_by_name(first_name)
            self._template_selector.set(first_name)
        else:
            self._rebuild_use_tab()

        self._show_toast(f"🗑 模板「{name}」已删除")

    def _refresh_template_selector(self):
        """刷新模板选择器下拉列表"""
        names = list(self.all_templates.keys())
        self._template_selector["values"] = names

    # ============================================================
    # Tab 2: 日常使用
    # ============================================================
    def _build_use_tab(self):
        parent = self.use_frame

        # ── 模板选择器 ──
        tpl_row = tk.Frame(parent, bg="#F5F6FA")
        tpl_row.pack(fill="x", padx=8, pady=(8, 4))
        tk.Label(tpl_row, text="📋 模板:", font=("Microsoft YaHei", 9, "bold"),
                 bg="#F5F6FA", fg="#2D3436").pack(side="left", padx=(0, 4))
        self._use_template_selector = ttk.Combobox(
            tpl_row, state="readonly", width=16,
            font=("Microsoft YaHei", 9),
            values=list(self.all_templates.keys())
        )
        self._use_template_selector.pack(side="left", fill="x", expand=True, padx=(0, 4))
        self._use_template_selector.bind("<<ComboboxSelected>>", self._on_use_template_select)
        if self.current_template_name:
            self._use_template_selector.set(self.current_template_name)

        # 当前模板名标签
        self._use_tpl_info = tk.Label(tpl_row, text="",
                                       font=("Microsoft YaHei", 8),
                                       bg="#F5F6FA", fg="#636E72")
        self._use_tpl_info.pack(side="right")

        # ── 文件加载 ──
        file_row = tk.Frame(parent, bg="#F5F6FA")
        file_row.pack(fill="x", padx=8, pady=(4, 4))
        self._use_file_var = tk.StringVar()
        tk.Button(file_row, text="📂 加载待替换文档", font=("Microsoft YaHei", 9, "bold"),
                  bg="#0984E3", fg="white", bd=0, relief="flat",
                  command=self._load_use_file, cursor="hand2", padx=10, pady=3).pack(side="left")
        tk.Label(file_row, textvariable=self._use_file_var, font=("Microsoft YaHei", 8),
                 bg="#F5F6FA", fg="#636E72", anchor="w").pack(side="left", fill="x", expand=True, padx=4)

        # ── 输入区域（Canvas 滚动）──
        input_canvas_frame = tk.Frame(parent, bg="#F5F6FA")
        input_canvas_frame.pack(fill="both", expand=True, padx=4, pady=4)
        self._use_canvas = tk.Canvas(input_canvas_frame, bg="#F5F6FA", highlightthickness=0)
        use_sb = ttk.Scrollbar(input_canvas_frame, orient="vertical", command=self._use_canvas.yview)
        self._use_scroll_frame = tk.Frame(self._use_canvas, bg="#F5F6FA")
        self._use_scroll_frame.bind("<Configure>",
                                     lambda e: self._use_canvas.configure(scrollregion=self._use_canvas.bbox("all")))
        self._use_canvas.create_window((0, 0), window=self._use_scroll_frame, anchor="nw", width=400)
        self._use_canvas.configure(yscrollcommand=use_sb.set)
        self._use_canvas.pack(side="left", fill="both", expand=True)
        use_sb.pack(side="right", fill="y")
        def _on_use_canvas_configure(event):
            items = self._use_canvas.find_withtag("all")
            if items:
                self._use_canvas.itemconfig(items[0], width=event.width)
        self._use_canvas.bind("<Configure>", _on_use_canvas_configure)

        self._rebuild_use_tab()

        # ── 底部按钮 ──
        btn_frame = tk.Frame(parent, bg="#F5F6FA")
        btn_frame.pack(fill="x", padx=8, pady=(0, 8))

        tk.Button(btn_frame, text="🔄 一键替换", font=("Microsoft YaHei", 10, "bold"),
                  bg="#E67E22", fg="white", bd=0, relief="flat",
                  command=self._do_replace, cursor="hand2", padx=8, pady=5).pack(side="left", expand=True, fill="x", padx=(0, 2))
        tk.Button(btn_frame, text="👁 预览", font=("Microsoft YaHei", 9, "bold"),
                  bg="#3498DB", fg="white", bd=0, relief="flat",
                  command=self._preview, cursor="hand2", padx=6, pady=5).pack(side="left", expand=True, fill="x", padx=(2, 2))
        tk.Button(btn_frame, text="🗑 清空", font=("Microsoft YaHei", 9, "bold"),
                  bg="#95A5A6", fg="white", bd=0, relief="flat",
                  command=self._clear_inputs, cursor="hand2", padx=6, pady=5).pack(side="left", expand=True, fill="x", padx=(2, 2))
        tk.Button(btn_frame, text="导出 Word", font=("Microsoft YaHei", 9, "bold"),
                  bg="#27AE60", fg="white", bd=0, relief="flat",
                  command=self._export_word, cursor="hand2", padx=6, pady=5).pack(side="left", expand=True, fill="x", padx=(2, 0))

    def _on_use_template_select(self, event=None):
        """日常使用标签页切换模板"""
        name = self._use_template_selector.get()
        if name and name in self.all_templates:
            self._select_template_by_name(name)
            # 同步设置标签页的选择器
            if hasattr(self, '_template_selector'):
                self._template_selector.set(name)

    def _load_use_file(self):
        """加载待替换的文档"""
        path = filedialog.askopenfilename(
            title="选择要替换的文档",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")]
        )
        if path:
            self._use_template_path = path
            self._use_file_var.set(os.path.basename(path))
            self._show_toast(f"✅ 已加载文档")

    def _rebuild_use_tab(self):
        """根据当前模板刷新日常使用的字段输入区"""
        if not hasattr(self, '_use_scroll_frame'):
            return
        for w in self._use_scroll_frame.winfo_children():
            w.destroy()
        self._use_vars = {}
        self._use_entries = {}

        # 更新模板信息标签
        if hasattr(self, '_use_tpl_info'):
            count = len(self.fields_config)
            self._use_tpl_info.config(text=f"共 {count} 个字段" if count else "")

        # 更新日常使用的选择器
        if hasattr(self, '_use_template_selector'):
            names = list(self.all_templates.keys())
            self._use_template_selector["values"] = names
            if self.current_template_name:
                self._use_template_selector.set(self.current_template_name)

        if not self.fields_config:
            tk.Label(self._use_scroll_frame,
                     text="暂无字段配置\n请先在「模板设置」中添加字段",
                     font=("Microsoft YaHei", 10), bg="#F5F6FA", fg="#B2BEC3",
                     justify="center").pack(expand=True, pady=30)
            return

        for fi, field in enumerate(self.fields_config):
            if not isinstance(field, dict):
                continue
            fname = field.get("field_name", "")
            if not fname:
                continue
            row = tk.Frame(self._use_scroll_frame, bg="#F5F6FA")
            row.pack(fill="x", padx=8, pady=2)
            tk.Label(row, text=fname, font=("Microsoft YaHei", 9, "bold"),
                     bg="#F5F6FA", fg="#2D3436", width=10, anchor="e").pack(side="left", padx=(0, 4))
            sv = tk.StringVar()
            self._use_vars[fname] = sv
            entry = tk.Entry(row, textvariable=sv, font=("Microsoft YaHei", 10),
                             bd=1, relief="solid", bg="white")
            entry.pack(side="left", fill="x", expand=True)
            self._use_entries[fname] = entry

    def _clear_inputs(self):
        """清空所有输入框的值"""
        for fname, sv in self._use_vars.items():
            sv.set("")
        self._show_toast("✅ 已清空所有输入")

    def _get_active_template(self):
        """获取当前激活的模板配置"""
        name = self.current_template_name
        if name and name in self.all_templates:
            return self.all_templates[name]
        return None

    def _do_replace(self):
        tpl = self._get_active_template()
        if not tpl:
            self._show_toast("⚠️ 请先选择模板")
            return

        tpl_path = tpl.get("template_path", "")
        if not tpl_path or not os.path.exists(tpl_path):
            self._show_toast("⚠️ 模板文件不存在，请在模板设置中重新选择")
            return

        if not self._use_template_path or not os.path.exists(self._use_template_path):
            self._show_toast("⚠️ 请先加载待替换文档")
            return

        fields = tpl.get("fields", [])
        if not fields:
            self._show_toast("⚠️ 当前模板没有字段配置")
            return

        replacements = {}
        for field in fields:
            if not isinstance(field, dict):
                continue
            fname = field.get("field_name", "")
            match_text = field.get("match_text", "")
            if not fname or not match_text:
                continue
            new_val = self._use_vars.get(fname, tk.StringVar()).get().strip()
            if new_val:
                replacements[match_text] = new_val

        if not replacements:
            self._show_toast("⚠️ 请至少填写一个字段值")
            return

        try:
            doc = Document(self._use_template_path)
            count = replace_fields_in_doc(doc, replacements)
            temp_path = os.path.join(CONFIG_DIR, "_temp_replaced.docx")
            os.makedirs(CONFIG_DIR, exist_ok=True)
            doc.save(temp_path)
            self._replaced_doc_path = temp_path
            self._show_toast(f"✅ 已替换 {count} 处，可以点击导出")
        except Exception as e:
            self._show_toast(f"⚠️ 替换失败: {e}")

    def _preview(self):
        """预览替换后的文档"""
        tpl = self._get_active_template()
        if not tpl:
            self._show_toast("⚠️ 请先选择模板")
            return

        if not self._use_template_path or not os.path.exists(self._use_template_path):
            self._show_toast("⚠️ 请先加载待替换文档")
            return

        fields = tpl.get("fields", [])
        if not fields:
            self._show_toast("⚠️ 当前模板没有字段配置")
            return

        replacements = {}
        for field in fields:
            if not isinstance(field, dict):
                continue
            fname = field.get("field_name", "")
            match_text = field.get("match_text", "")
            if not fname or not match_text:
                continue
            new_val = self._use_vars.get(fname, tk.StringVar()).get().strip()
            if new_val:
                replacements[match_text] = new_val

        if not replacements:
            self._show_toast("⚠️ 请至少填写一个字段值")
            return

        try:
            doc = Document(self._use_template_path)
            replace_fields_in_doc(doc, replacements)
            text = extract_all_text(doc)
        except Exception as e:
            self._show_toast(f"⚠️ 预览失败: {e}")
            return

        preview = tk.Toplevel(self.win)
        preview.title("📄 替换预览")
        preview.geometry("700x600")
        preview.configure(bg="#2D3436")
        preview.attributes('-topmost', True)

        pv_title = tk.Frame(preview, bg="#2D3436", height=32)
        pv_title.pack(fill="x")
        pv_title.pack_propagate(False)
        tk.Label(pv_title, text="📄 替换预览（只读）",
                 font=("Microsoft YaHei", 10, "bold"),
                 bg="#2D3436", fg="#3498DB").pack(side="left", padx=10)
        tk.Button(pv_title, text="✕", font=("Microsoft YaHei", 10),
                  bg="#2D3436", fg="white", bd=0, relief="flat",
                  width=3, cursor="hand2",
                  command=preview.destroy).pack(side="right", padx=4)

        text_widget = tk.Text(preview, wrap="word", font=("FangSong", 11),
                              bg="white", fg="#2D3436", relief="flat", bd=0,
                              padx=12, pady=8, state="normal")
        text_widget.pack(fill="both", expand=True, padx=4, pady=(0, 4))

        text_widget.tag_configure("placeholder", foreground="#E74C3C", font=("FangSong", 11, "bold"))

        placeholder_re = re.compile(r'[【〔\[]([^\]】〕]+)[】〕\]]')
        last_end = 0
        for m in placeholder_re.finditer(text):
            text_widget.insert("end", text[last_end:m.start()])
            text_widget.insert("end", m.group(0), "placeholder")
            last_end = m.end()
        text_widget.insert("end", text[last_end:])

        text_widget.configure(state="disabled")
        preview.after(3000, lambda: preview.attributes('-topmost', False))

    def _export_word(self):
        temp_path = getattr(self, '_replaced_doc_path', None)
        if not temp_path or not os.path.exists(temp_path):
            self._show_toast("⚠️ 请先点击「一键替换」")
            return
        base_name = ""
        if self._use_template_path:
            base_name = os.path.splitext(os.path.basename(self._use_template_path))[0]
        save_path = filedialog.asksaveasfilename(
            title="导出 Word 文档",
            defaultextension=".docx",
            initialfile=f"{base_name}_已替换.docx" if base_name else "已替换.docx",
            filetypes=[("Word 文档", "*.docx")]
        )
        if save_path:
            try:
                import shutil
                shutil.copy2(temp_path, save_path)
                self._show_toast(f"✅ 已导出: {os.path.basename(save_path)}")
            except Exception as e:
                self._show_toast(f"⚠️ 导出失败: {e}")

    def _export_pdf(self):
        temp_path = getattr(self, '_replaced_doc_path', None)
        if not temp_path or not os.path.exists(temp_path):
            self._show_toast("⚠️ 请先点击「一键替换」")
            return
        base_name = ""
        if self._use_template_path:
            base_name = os.path.splitext(os.path.basename(self._use_template_path))[0]
        save_path = filedialog.asksaveasfilename(
            title="导出 PDF",
            defaultextension=".pdf",
            initialfile=f"{base_name}_已替换.pdf" if base_name else "已替换.pdf",
            filetypes=[("PDF 文件", "*.pdf")]
        )
        if save_path:
            try:
                export_pdf(temp_path, save_path)
                self._show_toast(f"✅ PDF 已导出: {os.path.basename(save_path)}")
            except Exception as e:
                self._show_toast(f"⚠️ PDF 导出失败: {e}\n需要安装 Microsoft Word")

    # ============================================================
    # Toast 提示
    # ============================================================
    def _show_toast(self, msg, duration=1500):
        if not hasattr(self, '_toast_label') or self._toast_label is None:
            self._toast_label = tk.Label(
                self.win, text="", font=("Microsoft YaHei", 9),
                bg="#2D3436", fg="white", padx=12, pady=4,
                relief="flat", bd=0
            )
        self._toast_label.config(text=msg)
        self._toast_label.place(relx=0.5, rely=0.92, anchor="center")
        self.root.after(duration, lambda: self._toast_label.place_forget())

    def run(self):
        self.win.protocol("WM_DELETE_WINDOW", self._on_closing)
        self.root.mainloop()

    def _on_closing(self):
        try:
            if hasattr(self, '_hotkey_id') and self._hotkey_id is not None:
                keyboard.remove_hotkey(self._hotkey_id)
            keyboard.unhook_all()
        except Exception:
            pass
        self.root.destroy()


# ============================================================
# 入口
# ============================================================
def check_dependencies():
    if MISSING_DEPS:
        print("=" * 50)
        print("❌ 缺少依赖：" + ", ".join(MISSING_DEPS))
        print("请运行：pip install python-docx pywin32 keyboard")
        print("=" * 50)
        root = tk.Tk()
        root.withdraw()
        from tkinter import messagebox
        messagebox.showerror("缺少依赖",
                             f"请安装以下依赖：\n{', '.join(MISSING_DEPS)}\n\n"
                             f"pip install {' '.join(MISSING_DEPS)}")
        sys.exit(1)


if __name__ == "__main__":
    log("程序入口开始执行")
    check_dependencies()
    try:
        app = DocReplacerApp()
        app.run()
    except Exception as e:
        import traceback
        tb = traceback.format_exc()
        log(f"启动失败: {e}\n{tb}")
        print(f"启动失败: {e}\n{tb}")
        try:
            import tkinter.messagebox as mb
            root_err = tk.Tk()
            root_err.withdraw()
            mb.showerror("启动失败", f"程序出错：{e}\n\n详细错误已保存到:\n{LOG_FILE}")
        except Exception:
            pass
