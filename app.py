"""
图纸尺寸提取工具 - 桌面版
左：图纸预览（点击尺寸高亮气球并居中）；右：尺寸清单（双击可编辑）
"""

import os
import sys
import json
import math
import re
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog, colorchooser

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from core import parse_pdf, ocr_needed  # noqa: E402

try:
    import pymupdf
except ImportError:
    import fitz as pymupdf

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

COLUMNS = ["编号", "SPC编号", "尺寸值", "上偏差", "下偏差", "公差", "类型", "参考基准", "尺寸描述", "页", "位置", "X", "Y", "原文"]
EDITABLE = {"编号", "SPC编号", "尺寸值", "上偏差", "下偏差", "类型", "参考基准", "尺寸描述", "公差", "位置", "原文"}
# 表头显示名（内部键名不变，仅显示/导出用）
DISPLAY_NAMES = {
    "编号": "FAI No.", "SPC编号": "SPC No.", "尺寸值": "Nominal", "上偏差": "Tol +",
    "下偏差": "Tol -", "类型": "Type", "参考基准": "Datum", "尺寸描述": "Description", "公差": "Tolerance",
    "位置": "Zone", "页": "Page", "X": "X", "Y": "Y", "原文": "Raw", "公差来源": "Tol Source",
}

# 各列宽度 / 对齐（人工新增列走默认 120 / 左对齐）
_COL_W = {"编号": 68, "SPC编号": 66, "尺寸值": 96, "上偏差": 62, "下偏差": 62, "公差": 100,
          "类型": 66, "参考基准": 66, "尺寸描述": 128, "页": 54, "位置": 54, "X": 0, "Y": 0, "原文": 0}
_COL_ANCHOR = {"尺寸描述": "w"}
_ALWAYS_HIDDEN = {"X", "Y", "原文"}

# 未注公差表：按尺寸值小数位数选公差，分线性/角度两类
def _data_dir():
    """打包(frozen)后用可写的用户数据目录；开发运行沿用脚本目录。"""
    if getattr(sys, "frozen", False):
        if sys.platform == "darwin":
            base = os.path.expanduser("~/Library/Application Support/EVW QE Drawing Summary Tool")
        elif os.name == "nt":
            base = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")),
                                "EVW_QE_DrawingSummaryTool")
        else:
            base = os.path.expanduser("~/.config/EVW_QE_DrawingSummaryTool")
        try:
            os.makedirs(base, exist_ok=True)
        except OSError:
            base = os.path.expanduser("~")
        return base
    return os.path.dirname(os.path.abspath(__file__))


def _cfg_path(name):
    """配置路径；旧位置(脚本目录)已有则迁移到数据目录，保留用户既有数据。"""
    new = os.path.join(_data_dir(), name)
    if not os.path.exists(new):
        old = os.path.join(os.path.dirname(os.path.abspath(__file__)), name)
        if os.path.abspath(old) != os.path.abspath(new) and os.path.exists(old):
            try:
                import shutil
                shutil.copy2(old, new)
            except OSError:
                pass
    return new


TOL_CFG_FILE = _cfg_path("未注公差表.json")
# 界面设置（预览区/清单区宽度比例等）
UI_CFG_FILE = _cfg_path("界面设置.json")


def _res_path(name):
    """查找随程序打包的资源文件（PyInstaller onefile/onedir 的 _MEIPASS 或脚本目录）。"""
    for base in (getattr(sys, "_MEIPASS", None),
                 os.path.dirname(os.path.abspath(__file__))):
        if not base:
            continue
        p = os.path.join(base, name)
        if os.path.exists(p):
            return p
    return ""


DEFAULT_PV_RATIO = 2 / 5   # 预览区:清单区 = 2:3（预览占总宽 40%）

# 界面参数默认值（可在【设置 → 参数设置…】中修改并持久化）
DEFAULT_UI_CFG = {
    "app_name": "EVW QE Drawing Summary Tool v5.6",
    "panel_left_title": "图纸预览",
    "panel_right_title": "尺寸清单",
    "title_font_size": 12,
    "heading_font_size": 11,
    "row_height": 22,
    "title_color": "#1D1D1F",
    "app_icon": "",            # 软件图标图片路径（空=使用内置默认图标）
    "col_widths": {},          # 按列名覆盖默认宽度，如 {"编号": 80}
    "admin_password": "admin",  # 参数设置入口密码
    "help_items": [
        ["图纸 PDF 文件质量影响软件识别精度，请使用矢量型 PDF 文件。", "矢量型 PDF 文件"],
        ["按照图纸维护未注公差表，勾选【批量填入未注公差】进行批量导入，目前只适用线性尺寸及角度。", "未注公差表", "线性尺寸及角度"],
        ["请仔细核对图纸，双击单元格或右键【编辑整行】可以修正尺寸信息。", "双击单元格", "编辑整行"],
        ["清单顶部【＋/－】可新增或隐藏列；右键表头可在此列右侧新增、删除、隐藏或显示隐藏列，自定义列导出时可勾选一并导出。", "右键表头", "＋/－"],
    ],
}
# 线性：[格式标签, 小数位数, ±公差]；角度：[格式标签, 小数位数, ±公差]
DEFAULT_TOL_CFG = {
    "linear": [
        ["X", 0, "0.5"],
        ["X.X", 1, "0.2"],
        ["X.XX", 2, "0.10"],
        ["X.XXX", 3, "0.050"],
    ],
    "angle": [
        ["ANGLES", 0, "0.5"],
    ],
}
# 距离尺寸类型（适用未注公差）
DISTANCE_TYPES = {"线性尺寸", "直径", "半径", "角度"}

# 定位放大倍数（点击尺寸时预览默认放大到此值）与缩放上限
LOCATE_ZOOM = 6.0
MAX_ZOOM = 10.0

# 尺寸类型维护表
TYPE_CFG_FILE = _cfg_path("尺寸类型表.json")
DEFAULT_TYPES = [
    "线性尺寸", "直径", "半径", "角度", "螺纹", "配合公差", "参考尺寸",
    "位置度", "平面度", "直线度", "面轮廓度", "线轮廓度", "圆度", "圆柱度",
    "平行度", "垂直度", "倾斜度", "同心度", "对称度", "全跳动", "圆跳动",
]


def load_types():
    try:
        with open(TYPE_CFG_FILE, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list) and data:
            return [str(x) for x in data]
    except (OSError, ValueError):
        pass
    return list(DEFAULT_TYPES)


def save_types(types):
    with open(TYPE_CFG_FILE, "w", encoding="utf-8") as f:
        json.dump(types, f, ensure_ascii=False, indent=1)


def load_tol_table():
    try:
        with open(TOL_CFG_FILE, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):  # 兼容旧版（仅线性范围表）
            return {"linear": data, "angle": [list(r) for r in DEFAULT_TOL_CFG["angle"]]}
        return {"linear": data.get("linear", []), "angle": data.get("angle", [])}
    except (OSError, ValueError):
        return {k: [list(r) for r in v] for k, v in DEFAULT_TOL_CFG.items()}


def save_tol_table(cfg):
    with open(TOL_CFG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=1)


def _decimal_digits(value_str):
    """提取尺寸值的小数位数；先剥离数量前缀(4X/2X)、直径/半径/螺纹符号；无小数返回 0，无法解析返回 None"""
    v = str(value_str or "")
    v = re.sub(r"^\s*\d+\s*[X×]\s+", "", v)   # 数量前缀 4X / 2X / 17X
    v = v.lstrip("⌀ØøRrMm ")
    parts = v.split("×")[0].split()
    v = parts[0] if parts else ""
    v = v.rstrip("°˚")
    m = re.search(r"(\d+)\.(\d+)", v)
    if m:
        return len(m.group(2))
    if re.fullmatch(r"\d+", v):
        return 0
    return None


def tol_for(value_str, cfg, category="linear"):
    """按尺寸值小数位数查未注公差表；category: linear/angle。返回 ±公差字符串或 None"""
    rows = cfg.get(category, []) if isinstance(cfg, dict) else cfg
    d = _decimal_digits(value_str)
    if d is None:
        return None
    # 精确匹配小数位数
    for label, digits, tol in rows:
        try:
            if int(digits) == d:
                return str(tol)
        except (TypeError, ValueError):
            continue
    # 角度表常只给一档（ANGLES）：取任一档兜底
    if category == "angle" and rows:
        return str(rows[0][2])
    return None


def _round_rect(cv, x1, y1, x2, y2, r, **kw):
    """在 Canvas 上画圆角矩形（多边形平滑近似）。"""
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
           x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return cv.create_polygon(pts, smooth=True, **kw)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("EVW QE Drawing Summary Tool v5.5")
        self.configure(bg="#EFEFEF")
        self.geometry("1500x860")
        self.records = []
        self.page_info = []
        self.doc = None            # pymupdf 文档
        self.doc_path = ""
        self.pix = None            # 当前页渲染图像
        self.page_scale = 1.0
        self.cur_page = 1
        self.total_pages = 0
        self.hl_item = None        # 当前高亮记录
        self._located = False      # 是否处于定位态（pan=图像原点）
        self.custom_cols = []      # 人工新增列（键名=列标题）
        self.col_order = list(COLUMNS)  # 全部列的显示顺序（内置+自定义）
        # 预览区/清单区宽度比例 + 界面参数（持久化，默认 2:3）
        self._pv_ratio = DEFAULT_PV_RATIO
        self.ui_cfg = dict(DEFAULT_UI_CFG)
        self.ui_cfg["col_widths"] = {}
        self.ui_cfg["help_items"] = [list(x) for x in DEFAULT_UI_CFG["help_items"]]
        try:
            with open(UI_CFG_FILE, encoding="utf-8") as f:
                data = json.load(f)
            r = data.get("preview_ratio")
            if r and 0.1 <= float(r) <= 0.9:
                self._pv_ratio = float(r)
            for k in DEFAULT_UI_CFG:
                if k in data:
                    self.ui_cfg[k] = data[k]
        except (OSError, ValueError):
            pass
        self.hidden_cols = set()   # 被隐藏的列
        self._sel_col = None       # 当前选中的列（点表头选中）
        self._build_ui()
        self._apply_ui_cfg()   # 应用参数配置（软件名称/标题/字号/行高/列宽）

    # ---------- UI ----------
    def _build_ui(self):
        st = ttk.Style(self)
        self._style = st
        try:
            if st.theme_use() == "aqua":  # macOS 原生主题不渲染边框/按钮底色
                st.theme_use("clam")
        except tk.TclError:
            pass
        # 1) 预览区 / 尺寸清单区方框线：最细 + 深色；面板底色调白
        for w in ("TLabelframe", "TLabelframe.Label", "Treeview", "Treeview.Heading"):
            st.configure(w, borderwidth=1, relief="solid", bordercolor="#4A4A4A")
        st.configure("TLabelframe", background="#FFFFFF")
        st.configure("TLabelframe.Label", background="#FFFFFF")
        st.configure("TFrame", background="#EFEFEF")
        st.configure("TLabel", background="#EFEFEF")
        st.configure("TCheckbutton", background="#EFEFEF")
        st.configure("Treeview", fieldbackground="#FFFFFF", background="#FFFFFF",
                     borderwidth=1, relief="solid", bordercolor="#4A4A4A",
                     rowheight=self.ui_cfg["row_height"])
        st.map("Treeview", background=[("selected", "#DCE6F5")],
               foreground=[("selected", "#1D1D1F")])
        # 清单：表头去掉按钮感，改平面 + 列间最细竖线（细边框在相邻表头间形成竖分隔线）
        st.configure("Treeview.Heading", relief="solid", borderwidth=1,
                     background="#FBFBFB", bordercolor="#DCDCDC",
                     foreground="#3A3A3C", padding=(4, 6),
                     font=("PingFang SC", 11, "bold"))
        st.configure("Treeview", bordercolor="#D2D2D2")
        # 斑马纹改用 tag_configure（st.configure("odd") 对行标签无效），在创建 tree 后设置
        # 2) 所有按钮：浅灰底色（加深）
        st.configure("TButton", background="#D5D5D5", relief="solid", bordercolor="#A6A6A6")
        st.map("TButton", background=[("active", "#C8C8C8"), ("pressed", "#BEBEBE"),
                                      ("disabled", "#E4E4E4")])
        # ---- 菜单栏：文件 / 设置 / 帮助 ----
        st.configure("Small.TButton", font=("PingFang SC", 9), padding=(3, 1))
        mb = tk.Menu(self)
        m_file = tk.Menu(mb, tearoff=0)
        m_file.add_command(label="选择 PDF 图纸…", command=self.choose_file)
        m_file.add_command(label="导出 Excel…", command=self.export_xlsx)
        mb.add_cascade(label="文件", menu=m_file)
        m_set = tk.Menu(mb, tearoff=0)
        m_set.add_command(label="维护尺寸类型…", command=self.edit_type_table)
        m_set.add_command(label="维护未注公差表…", command=self.edit_tol_table)
        m_set.add_separator()
        m_set.add_command(label="预览区/清单区宽度比例…", command=self.set_layout_ratio)
        m_set.add_command(label="参数设置…", command=self.open_param_settings)
        mb.add_cascade(label="设置", menu=m_set)
        m_help = tk.Menu(mb, tearoff=0)
        m_help.add_command(label="使用说明…", command=self.show_help)
        mb.add_cascade(label="帮助", menu=m_help)
        self.config(menu=mb)

        # 状态行：运行信息（左）＋ 路径显示框与【路径】标签（最右侧）
        srow = tk.Frame(self)
        srow.pack(fill="x")
        self.status = tk.StringVar(value="请选择 PDF 图纸（矢量/FAI气球/扫描自动检测）")
        ttk.Label(srow, textvariable=self.status, relief="sunken", anchor="w",
                  padding=(6, 3)).pack(side="left", fill="x", expand=True)
        self.path_var = tk.StringVar()
        ttk.Label(srow, text="路径").pack(side="right", padx=(0, 6))
        ttk.Entry(srow, textvariable=self.path_var, state="readonly", width=40).pack(side="right", padx=(6, 2))

        body = self.body = tk.PanedWindow(self, orient="horizontal", bg="#E9E9E9", sashwidth=1,
                                          sashrelief="flat", sashpad=5, handlesize=8, showhandle=False)
        body.pack(fill="both", expand=True, padx=6, pady=(2, 4))

        # ---- 左：预览区（圆角白底面板 + 标题居中）----
        left, left_in = self._rounded_panel(body)
        body.add(left, minsize=360, stretch="always")
        self._left_pane = left
        self._lbl_left = tk.Label(left_in, text=self.ui_cfg["panel_left_title"], bg="#FFFFFF",
                                  fg=self.ui_cfg["title_color"],
                                  font=("PingFang SC", self.ui_cfg["title_font_size"]))
        self._lbl_left.pack(fill="x", pady=(7, 5))
        tk.Frame(left_in, bg="#4A4A4A", height=1).pack(fill="x")
        pvbar = tk.Frame(left_in, bg="#FFFFFF")
        pvbar.pack(fill="x", padx=4, pady=2)
        ttk.Button(pvbar, text="◀ 上一页", style="Small.TButton",
                   command=lambda: self._turn_page(-1)).pack(side="left")
        ttk.Button(pvbar, text="下一页 ▶", style="Small.TButton",
                   command=lambda: self._turn_page(1)).pack(side="left", padx=4)
        self.page_lbl = tk.StringVar(value="无文档")
        tk.Label(pvbar, textvariable=self.page_lbl, bg="#FFFFFF", fg="#1D1D1F",
                 font=("PingFang SC", 9)).pack(side="left", padx=8)
        ttk.Button(pvbar, text="＋", width=2, style="Small.TButton",
                   command=lambda: self._zoom_by(1.25)).pack(side="right")
        ttk.Button(pvbar, text="－", width=2, style="Small.TButton",
                   command=lambda: self._zoom_by(0.8)).pack(side="right", padx=(0, 4))
        tk.Label(pvbar, text="滚轮缩放，拖动平移", bg="#FFFFFF", fg="#8A8A8E",
                 font=("PingFang SC", 8)).pack(side="right", padx=4)

        self.canvas = tk.Canvas(left_in, bg="#404040", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True, padx=2, pady=(0, 2))
        self._zoom = 1.0
        self._pan_x = self._pan_y = 0
        self.canvas.bind("<Configure>", lambda e: self._render_page())
        self.canvas.bind("<MouseWheel>", self._on_wheel)          # 滚轮/双指滚动
        self.canvas.bind("<Command-MouseWheel>", self._on_cmd_wheel)  # ⌘+双指滚动缩放
        self.canvas.bind("<Control-MouseWheel>", self._on_cmd_wheel)
        self.canvas.bind("<Button-4>", lambda e: self._zoom_by(1.1))
        self.canvas.bind("<Button-5>", lambda e: self._zoom_by(0.9))
        self.canvas.bind("<<Zoom>>", self._on_pinch)              # 触控板捏合（部分构建支持）
        self.canvas.bind("<ButtonPress-2>", self._on_drag_start)  # 中键拖动平移
        self.canvas.bind("<B2-Motion>", self._on_drag)
        self.canvas.bind("<Button-1>", self._on_drag_start)
        self.canvas.bind("<B1-Motion>", self._on_drag)

        # ---- 右：尺寸清单（圆角白底面板 + 标题居中 + 右侧列增删按钮）----
        right, right_in = self._rounded_panel(body)
        body.add(right, minsize=340, stretch="always")
        self._right_pane = right
        # 标题行：与左侧「图纸预览」同一行居中
        self._lbl_right = tk.Label(right_in, text=self.ui_cfg["panel_right_title"], bg="#FFFFFF",
                                   fg=self.ui_cfg["title_color"],
                                   font=("PingFang SC", self.ui_cfg["title_font_size"]))
        self._lbl_right.pack(fill="x", pady=(7, 5))
        tk.Frame(right_in, bg="#4A4A4A", height=1).pack(fill="x")
        # 工具行：左「批量填入未注公差」；右搜索（最右优先保底可见）与列增删按钮
        rbar = tk.Frame(right_in, bg="#FFFFFF")
        rbar.pack(fill="x", padx=4, pady=2)
        self.apply_tol_var = tk.BooleanVar(value=False)
        self._check_row(rbar, "批量填入未注公差", self.apply_tol_var,
                        bg="#FFFFFF", command=self.apply_default_tolerances).pack(side="left")
        # 搜索框：下拉限定列 + 输入 + 放大镜（先 pack 的显示在最右，宽度过小时最后被裁）
        sfrm = tk.Frame(rbar, bg="#FFFFFF")
        sfrm.pack(side="right")
        self.search_var = tk.StringVar()
        self.search_col_var = tk.StringVar(value="所有列")
        self.search_col_cb = ttk.Combobox(sfrm, textvariable=self.search_col_var,
                                          state="readonly", width=6, font=("PingFang SC", 9))
        self.search_col_cb.pack(side="left", padx=(0, 2))
        sent = ttk.Entry(sfrm, textvariable=self.search_var, width=10, font=("PingFang SC", 9))
        sent.pack(side="left")
        sent.bind("<Return>", lambda e: self.search_table())
        ttk.Button(sfrm, text="🔍", width=2, style="Small.TButton",
                   command=self.search_table).pack(side="left", padx=(2, 0))
        # 顶部横排小按钮：＋ 新增列 / － 隐藏选中列（右键表头有更多列操作）
        cbtns = tk.Frame(rbar, bg="#FFFFFF")
        cbtns.pack(side="right")
        tk.Label(cbtns, text="列", bg="#FFFFFF", fg="#8A8A8E",
                 font=("PingFang SC", 8)).pack(side="left", padx=(0, 2))
        ttk.Button(cbtns, text="＋", width=2, style="Small.TButton",
                   command=self.add_column).pack(side="left", padx=1)
        ttk.Button(cbtns, text="－", width=2, style="Small.TButton",
                   command=self.hide_selected_column).pack(side="left", padx=1)

        self.tree = ttk.Treeview(right_in, columns=list(COLUMNS), show="headings")
        # 斑马纹（ttk 逐格网格线无法绘制，用交替行底色近似表格观感）
        self.tree.tag_configure("odd", background="#FFFFFF")
        self.tree.tag_configure("even", background="#F4F6F9")
        vsb = ttk.Scrollbar(right_in, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        # 单元格编辑
        self._entry = None
        self.tree.bind("<Double-1>", self._edit_cell)
        self.tree.bind("<Button-1>", self._on_tree_click, add="+")
        # 右键菜单：表头→列操作，行→行操作（macOS 右键=Button-2，另兼容 Button-3）
        self.tree.bind("<Button-3>", self._on_right_click)
        self.tree.bind("<Button-2>", self._on_right_click)
        self._refresh_columns()
        # 窗口布局完成后按已存比例分栏（默认预览:清单 = 2:3）
        self.after(80, self._apply_layout_ratio)

    # ---------- 动态列 ----------
    def _all_cols(self):
        return list(self.col_order)

    def _visible_cols(self):
        return [c for c in self.col_order
                if c not in self.hidden_cols and c not in _ALWAYS_HIDDEN]

    def _refresh_columns(self):
        cols = list(self.col_order)
        self.tree.configure(columns=cols)
        # 表头字号走参数配置
        self._style.configure("Treeview.Heading",
                              font=("PingFang SC", self.ui_cfg["heading_font_size"], "bold"))
        # 每次重配后重新写回表头文字/宽度/对齐，避免 configure(columns=…) 令表头丢失
        for c in cols:
            is_custom = c in self.custom_cols
            w = self.ui_cfg["col_widths"].get(c) or _COL_W.get(c, 120)
            anchor = _COL_ANCHOR.get(c, "w" if is_custom else "center")
            self.tree.heading(c, text=DISPLAY_NAMES.get(c, c),
                              command=lambda col=c: self._select_col(col))
            self.tree.column(c, width=w, minwidth=(w if w > 0 else 0),
                             stretch=(c not in _ALWAYS_HIDDEN), anchor=anchor)
        self.tree["displaycolumns"] = self._visible_cols()
        # 搜索限定列的下拉选项跟随可见列变化
        vis = self._visible_cols()
        if hasattr(self, "search_col_cb"):
            names = ["所有列"] + [DISPLAY_NAMES.get(c, c) for c in vis]
            self.search_col_cb["values"] = names
            if self.search_col_var.get() not in names:
                self.search_col_var.set("所有列")

    def _select_col(self, col):
        self._sel_col = col
        self.set_status(f"已选中列「{DISPLAY_NAMES.get(col, col)}」，点 − 可隐藏该列（或右键表头更多操作）")

    def _ask_col_name(self):
        name = simpledialog.askstring("新增列", "请输入新列的标题名称：", parent=self)
        if not name:
            return None
        name = name.strip()
        if not name:
            return None
        if name in self.col_order:
            messagebox.showinfo("提示", f"列「{name}」已存在。", parent=self)
            return None
        return name

    def _new_custom_col(self, name):
        self.custom_cols.append(name)
        EDITABLE.add(name)
        for r in self.records:
            r.setdefault(name, "")

    def add_column(self):
        name = self._ask_col_name()
        if not name:
            return
        self.col_order.append(name)
        self._new_custom_col(name)
        self._refresh_columns()
        self._render_table()
        self.set_status(f"已新增列「{name}」，双击单元格填写内容；导出时可勾选一并导出")

    def insert_col_after(self, anchor):
        name = self._ask_col_name()
        if not name:
            return
        idx = self.col_order.index(anchor) + 1 if anchor in self.col_order else len(self.col_order)
        self.col_order.insert(idx, name)
        self._new_custom_col(name)
        self._refresh_columns()
        self._render_table()
        self.set_status(f"已在「{DISPLAY_NAMES.get(anchor, anchor)}」右侧新增列「{name}」")

    def delete_column(self, col):
        if col == "编号":
            messagebox.showinfo("提示", "FAI No. 列不可删除。", parent=self)
            return
        if col in self.custom_cols:
            if not messagebox.askyesno("确认", f"删除自定义列「{col}」将清除其所有数据，确定？", parent=self):
                return
            self.custom_cols.remove(col)
            EDITABLE.discard(col)
            for r in self.records:
                r.pop(col, None)
        self.hidden_cols.discard(col)
        if col in self.col_order:
            self.col_order.remove(col)
        if self._sel_col == col:
            self._sel_col = None
        self._refresh_columns()
        self._render_table()
        self.set_status(f"已删除列「{DISPLAY_NAMES.get(col, col)}」")

    def _hide_col(self, col):
        if col == "编号":
            return
        self.hidden_cols.add(col)
        if self._sel_col == col:
            self._sel_col = None
        self._refresh_columns()
        self.set_status(f"已隐藏列「{DISPLAY_NAMES.get(col, col)}」（数据保留，可右键表头→显示隐藏列）")

    def _show_col(self, col):
        self.hidden_cols.discard(col)
        self._refresh_columns()
        self.set_status(f"已显示列「{DISPLAY_NAMES.get(col, col)}」")

    def hide_selected_column(self):
        if not self._sel_col:
            messagebox.showinfo("提示", "请先点击某一列的表头以选中该列，再点 − 隐藏（或右键表头选择隐藏）。", parent=self)
            return
        if self._sel_col == "编号":
            messagebox.showinfo("提示", "FAI No. 列不可隐藏。", parent=self)
            return
        self._hide_col(self._sel_col)

    def _col_at(self, event):
        colid = self.tree.identify_column(event.x)
        if not colid:
            return None
        disp = list(self.tree["displaycolumns"])
        try:
            return disp[int(colid.replace("#", "")) - 1]
        except (ValueError, IndexError):
            return None

    def _on_col_menu(self, event):
        col = self._col_at(event)
        if not col:
            return
        self._sel_col = col
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="在此列右侧新增列", command=lambda: self.insert_col_after(col))
        menu.add_command(label="删除此列", command=lambda: self.delete_column(col))
        if col != "编号":
            menu.add_command(label="隐藏此列", command=lambda: self._hide_col(col))
        if self.hidden_cols:
            sub = tk.Menu(menu, tearoff=0)
            hidden = [c for c in self.col_order if c in self.hidden_cols]
            for hc in hidden:
                sub.add_command(label=DISPLAY_NAMES.get(hc, hc), command=lambda x=hc: self._show_col(x))
            menu.add_cascade(label="显示隐藏列", menu=sub)
        else:
            menu.add_command(label="显示隐藏列（无）", state="disabled")
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    # ---------- 右键行菜单 ----------
    def _on_right_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region in ("heading", "separator"):
            self._on_col_menu(event)
        else:
            self._on_row_menu(event)

    def _on_row_menu(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
        has_sel = bool(self.tree.selection())
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="在此行下方增加行", command=self.add_row_after)
        if has_sel:
            menu.add_command(label="编辑整行", command=self.edit_selected_record)
            menu.add_command(label="编辑单元格", command=lambda: self._edit_cell(event))
            menu.add_separator()
            menu.add_command(label="删除此行", command=self.delete_row)
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def add_row_after(self):
        sel = self.tree.selection()
        idx = self.tree.index(sel[0]) + 1 if sel else len(self.records)
        blank = {c: "" for c in COLUMNS}
        self.records.insert(idx, blank)
        self._render_table()
        children = self.tree.get_children()
        if idx < len(children):
            self.tree.selection_set(children[idx])
            self.tree.see(children[idx])
        self.set_status(f"已在第 {idx + 1} 行下方新增一行，双击单元格填写内容")

    def delete_row(self):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        r = self.records[idx]
        if not messagebox.askyesno(
                "确认", f"确定删除第 {idx + 1} 行（FAI No. {r.get('编号', '') or '空'}）？", parent=self):
            return
        del self.records[idx]
        self.hl_item = None
        self._pending_idx = None
        self._cancel_locate()
        self._render_table()
        self.set_status(f"已删除第 {idx + 1} 行")

    # ---------- 清单搜索 ----------
    def search_table(self):
        q = self.search_var.get().strip().lower()
        if not q:
            self.set_status("请先输入搜索内容，再点放大镜（或回车）")
            return
        if not self.records:
            self.set_status("清单为空，无可搜索内容")
            return
        vis = self._visible_cols()
        sel_name = self.search_col_var.get()
        if sel_name and sel_name != "所有列":
            cols = [c for c in vis if DISPLAY_NAMES.get(c, c) == sel_name]
            if not cols:
                cols = vis
        else:
            cols = vis
        n = len(self.records)
        sel = self.tree.selection()
        start = (self.tree.index(sel[0]) + 1) % n if sel else 0
        # 从当前选中行的下一行开始循环搜索
        for idx in [(start + i) % n for i in range(n)]:
            r = self.records[idx]
            for c in cols:
                v = r.get(c, "")
                # 与表格显示一致的渲染值
                if c == "页" and v not in ("", None):
                    v = f"P{v}"
                if c == "公差" and r.get("公差来源") == "未注公差表":
                    v = (v or "") + " *"
                if q in str(v).lower():
                    item = self.tree.get_children()[idx]
                    self.tree.selection_set(item)
                    self.tree.see(item)
                    self.set_status(f"找到第 {idx + 1} 行：「{DISPLAY_NAMES.get(c, c)}」= {v}")
                    return
        self.set_status(f"未找到包含「{q}」的行")

    # ---------- 预览区/清单区宽度比例 ----------
    def _apply_layout_ratio(self, retry=True):
        w = self.body.winfo_width()
        if w < 200:
            if retry:
                self.after(120, lambda: self._apply_layout_ratio(retry))
            return
        pos = int(w * self._pv_ratio)
        # macOS aqua 下 sashpos 对经典 PanedWindow 常不生效；改用 paneconfigure
        # 固定左栏宽度，右栏 stretch="always" 吸收剩余空间，保证比例一定生效
        try:
            self.body.paneconfigure(self._left_pane, width=pos,
                                    stretch="never", minsize=160)
            self.body.paneconfigure(self._right_pane, stretch="always")
            self.body.update_idletasks()
        except tk.TclError:
            pass

    def _save_layout_ratio(self):
        try:
            with open(UI_CFG_FILE, "w", encoding="utf-8") as f:
                json.dump({"preview_ratio": self._pv_ratio}, f)
        except OSError:
            pass

    def set_layout_ratio(self):
        win = tk.Toplevel(self)
        win.title("预览区/清单区宽度比例")
        win.geometry("460x150")
        win.transient(self)
        old = self._pv_ratio
        tk.Label(win, text="拖动滑块调整左右分栏（默认预览区 : 清单区 = 2 : 3）",
                 font=("PingFang SC", 11)).pack(pady=(14, 4))
        lbl_var = tk.StringVar()

        def fmt(p):
            a, b = int(round(p)), 100 - int(round(p))
            g = math.gcd(a, b)
            return f"预览区 {int(round(p))}% ｜ 清单区 {100 - int(round(p))}%（约 {a // g} : {b // g}）"

        lbl_var.set(fmt(self._pv_ratio * 100))
        tk.Label(win, textvariable=lbl_var, fg="#1D1D1F",
                 font=("PingFang SC", 12, "bold")).pack(pady=(0, 6))

        def on_move(v):
            self._pv_ratio = float(v) / 100
            lbl_var.set(fmt(float(v)))
            self._apply_layout_ratio()

        scale = ttk.Scale(win, from_=20, to=80, value=self._pv_ratio * 100,
                          command=on_move)
        scale.pack(fill="x", padx=30)
        btns = tk.Frame(win)
        btns.pack(pady=(8, 4))
        ttk.Button(btns, text="恢复默认 2:3",
                   command=lambda: scale.set(DEFAULT_PV_RATIO * 100)).pack(side="left", padx=6)
        ttk.Button(btns, text="确定", command=lambda: (self._save_layout_ratio(), win.destroy())
                   ).pack(side="left", padx=6)
        ttk.Button(btns, text="取消", command=lambda: (setattr(self, "_pv_ratio", old),
                                                       self._apply_layout_ratio(), win.destroy())
                   ).pack(side="left", padx=6)

    # ---------- 参数设置（密码保护） ----------
    def _save_ui_cfg(self):
        try:
            data = {"preview_ratio": self._pv_ratio}
            data.update(self.ui_cfg)
            with open(UI_CFG_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
        except OSError:
            pass

    def _apply_ui_cfg(self):
        self.title(self.ui_cfg["app_name"])
        try:
            fs = int(self.ui_cfg["title_font_size"])
            for lbl, key in ((self._lbl_left, "panel_left_title"),
                             (self._lbl_right, "panel_right_title")):
                lbl.config(text=self.ui_cfg[key], fg=self.ui_cfg["title_color"],
                           font=("PingFang SC", fs))
            self._style.configure("Treeview", rowheight=int(self.ui_cfg["row_height"]))
        except (tk.TclError, ValueError):
            pass
        self._refresh_columns()
        self._apply_app_icon()

    def _load_icon_image(self, path, px=256):
        """把任意图片路径转成可被 Tk PhotoImage 加载的 PNG（缓存到数据目录）。"""
        if not path or not os.path.exists(path):
            return ""
        if path.lower().endswith((".png", ".gif", ".ppm", ".pgm")):
            return path
        try:
            from PIL import Image
            out = os.path.join(_data_dir(), "app_icon.png")
            Image.open(path).convert("RGBA").resize((px, px), Image.LANCZOS).save(out)
            return out
        except Exception:  # noqa: BLE001
            return ""

    def _apply_app_icon(self):
        path = self._load_icon_image(self.ui_cfg.get("app_icon") or _res_path("icon_1024.png"))
        if not path:
            return
        try:
            big = tk.PhotoImage(file=path)
            small = big.subsample(max(1, big.width() // 32), max(1, big.height() // 32)) \
                if big.width() > 32 else big
            self._icon_imgs = [small, big]      # 保留引用，防止被回收
            self.iconphoto(True, small, big)    # 作用于全部窗口/Dock
        except tk.TclError:
            pass

    def open_param_settings(self):
        pwd = simpledialog.askstring("参数设置", "请输入管理密码：", show="*", parent=self)
        if pwd is None:
            return
        if pwd != str(self.ui_cfg.get("admin_password", "admin")):
            messagebox.showerror("密码错误", "密码不正确，无法进入参数设置。", parent=self)
            return
        cfg = self.ui_cfg
        win = tk.Toplevel(self)
        win.title("参数设置")
        win.geometry("620x680")
        win.transient(self)
        frm = ttk.Frame(win, padding=14)
        frm.pack(fill="both", expand=True)

        def row(r, label, widget):
            ttk.Label(frm, text=label).grid(row=r, column=0, sticky="w", pady=4, padx=(0, 10))
            widget.grid(row=r, column=1, columnspan=3, sticky="w", pady=4)

        e_name = ttk.Entry(frm, width=42); e_name.insert(0, cfg["app_name"])
        e_left = ttk.Entry(frm, width=14); e_left.insert(0, cfg["panel_left_title"])
        e_right = ttk.Entry(frm, width=14); e_right.insert(0, cfg["panel_right_title"])
        s_title = ttk.Spinbox(frm, from_=8, to=24, width=5); s_title.delete(0, "end")
        s_title.insert(0, str(cfg["title_font_size"]))
        s_head = ttk.Spinbox(frm, from_=8, to=20, width=5); s_head.delete(0, "end")
        s_head.insert(0, str(cfg["heading_font_size"]))
        s_rowh = ttk.Spinbox(frm, from_=16, to=48, width=5); s_rowh.delete(0, "end")
        s_rowh.insert(0, str(cfg["row_height"]))
        color = {"v": cfg["title_color"]}
        cbtn = tk.Frame(frm, bg=cfg["title_color"], width=40, height=18,
                        highlightbackground="#A6A6A6", highlightthickness=1)

        def pick_color():
            c = colorchooser.askcolor(color=color["v"], parent=win)
            if c and c[1]:
                color["v"] = c[1]
                cbtn.config(bg=c[1])
        cbtn.config(cursor="hand2")
        cbtn.bind("<Button-1>", lambda e: pick_color())

        row(0, "软件名称", e_name)
        row(1, "左面板标题", e_left)
        row(2, "右面板标题", e_right)
        row(3, "标题字号", s_title)
        row(4, "表头字号", s_head)
        row(5, "清单行高", s_rowh)
        row(6, "标题颜色（点击选择）", cbtn)

        ttk.Separator(frm, orient="horizontal").grid(row=7, column=0, columnspan=4,
                                                     sticky="ew", pady=8)
        # 列宽
        ttk.Label(frm, text="栏位宽度（px，0=默认）").grid(row=8, column=0, columnspan=4, sticky="w")
        wgrid = ttk.Frame(frm)
        wgrid.grid(row=9, column=0, columnspan=4, sticky="w")
        wspins = {}
        cols = [c for c in self.col_order if c not in _ALWAYS_HIDDEN]
        for i, c in enumerate(cols):
            r_, c_ = divmod(i, 4)
            ttk.Label(wgrid, text=DISPLAY_NAMES.get(c, c)).grid(row=r_, column=c_ * 2,
                                                                sticky="e", padx=(6, 2), pady=2)
            sp = ttk.Spinbox(wgrid, from_=0, to=400, width=5)
            sp.delete(0, "end")
            sp.insert(0, str(cfg["col_widths"].get(c, _COL_W.get(c, 120))))
            sp.grid(row=r_, column=c_ * 2 + 1, sticky="w", pady=2)
            wspins[c] = sp

        ttk.Separator(frm, orient="horizontal").grid(row=10, column=0, columnspan=4,
                                                     sticky="ew", pady=8)
        # 使用说明：每行「文字|关键词1,关键词2」
        ttk.Label(frm, text="使用说明（每行一条，用 | 分隔红色关键词，逗号隔开多个）").grid(
            row=11, column=0, columnspan=4, sticky="w")
        txt = tk.Text(frm, height=7, width=76, font=("PingFang SC", 10))
        txt.grid(row=12, column=0, columnspan=4, sticky="w", pady=4)
        for it in cfg["help_items"]:
            txt.insert("end", it[0] + ("|" + ",".join(it[1:]) if len(it) > 1 else "") + "\n")
        # 软件图标
        ttk.Label(frm, text="软件图标").grid(row=13, column=0, sticky="w", pady=4, padx=(0, 10))
        ibox = ttk.Frame(frm)
        ibox.grid(row=13, column=1, columnspan=3, sticky="w", pady=4)
        iprev = tk.Label(ibox, bg="#FFFFFF", width=4, height=2, relief="solid", bd=1)
        iprev.pack(side="left", padx=(0, 8))
        _prev_img = {}

        def set_preview(p):
            png = self._load_icon_image(p, 48)
            if not png:
                _prev_img.clear()
                iprev.config(image="", text="无")
                return
            try:
                im = tk.PhotoImage(file=png)
                _prev_img["im"] = im
                iprev.config(image=im, text="")
            except tk.TclError:
                iprev.config(image="", text="—")

        def pick_icon():
            p = filedialog.askopenfilename(
                parent=win, title="选择软件图标",
                filetypes=[("图片", "*.png *.gif *.ico *.icns *.jpg *.jpeg *.bmp"),
                           ("所有文件", "*.*")])
            if not p:
                return
            png = self._load_icon_image(p)
            cfg["app_icon"] = png or p
            set_preview(cfg["app_icon"])

        def clear_icon():
            cfg["app_icon"] = ""
            set_preview(_res_path("icon_1024.png"))
        ttk.Button(ibox, text="选择图片…", style="Small.TButton", command=pick_icon).pack(side="left")
        ttk.Button(ibox, text="恢复默认", style="Small.TButton", command=clear_icon).pack(side="left", padx=6)
        set_preview(cfg.get("app_icon") or _res_path("icon_1024.png"))

        e_pwd = ttk.Entry(frm, width=20, show="*")
        row(14, "新管理密码（留空不改）", e_pwd)

        def save():
            try:
                cfg["title_font_size"] = int(s_title.get())
                cfg["heading_font_size"] = int(s_head.get())
                cfg["row_height"] = int(s_rowh.get())
            except ValueError:
                messagebox.showerror("参数错误", "字号/行高必须是整数。", parent=win)
                return
            cfg["app_name"] = e_name.get().strip() or DEFAULT_UI_CFG["app_name"]
            cfg["panel_left_title"] = e_left.get().strip() or "图纸预览"
            cfg["panel_right_title"] = e_right.get().strip() or "尺寸清单"
            cfg["title_color"] = color["v"]
            widths = {}
            for c, sp in wspins.items():
                try:
                    v = int(sp.get())
                except ValueError:
                    v = 0
                if v > 0:
                    widths[c] = v
            cfg["col_widths"] = widths
            items = []
            for line in txt.get("1.0", "end").splitlines():
                line = line.strip()
                if not line:
                    continue
                parts = line.split("|")
                items.append([p.strip() for p in parts if p.strip()])
            cfg["help_items"] = items or [list(x) for x in DEFAULT_UI_CFG["help_items"]]
            np = e_pwd.get().strip()
            if np:
                cfg["admin_password"] = np
            self._save_ui_cfg()
            self._apply_ui_cfg()
            self.set_status("参数已保存并应用")
            win.destroy()

        btns = ttk.Frame(frm)
        btns.grid(row=15, column=0, columnspan=4, sticky="ew", pady=(10, 0))
        ttk.Button(btns, text="恢复默认", command=lambda: (
            cfg.update({k: (list(x) if isinstance(x, list) else
                            dict(x) if isinstance(x, dict) else x)
                        for k, x in DEFAULT_UI_CFG.items()}),
            self._save_ui_cfg(), self._apply_ui_cfg(), win.destroy())).pack(side="left")
        ttk.Button(btns, text="取消", command=win.destroy).pack(side="right")
        ttk.Button(btns, text="保存并应用", command=save).pack(side="right", padx=6)

    def _rounded_panel(self, parent, radius=12, fill="#FFFFFF", outline="#4A4A4A", bg="#EFEFEF"):
        """返回 (outer, inner)：outer 放进 PanedWindow，inner 里放内容；外框为圆角矩形。"""
        outer = tk.Frame(parent, bg=bg)
        cv = tk.Canvas(outer, bg=bg, highlightthickness=0)
        cv.pack(fill="both", expand=True)
        inner = tk.Frame(cv, bg=fill)
        wid = cv.create_window(0, 0, window=inner, anchor="nw")

        def redraw(_=None):
            w, h = cv.winfo_width(), cv.winfo_height()
            if w < 6 or h < 6:
                return
            cv.delete("shape")
            _round_rect(cv, 1, 1, w - 1, h - 1, radius,
                        fill=fill, outline=outline, width=1, tags="shape")
            cv.tag_lower("shape")
            pad = 3
            cv.coords(wid, pad, pad)
            cv.itemconfigure(wid, width=w - 2 * pad, height=h - 2 * pad)

        cv.bind("<Configure>", redraw)
        outer.bind("<Map>", lambda e: cv.after(20, redraw))
        return outer, inner

    def show_help(self):
        win = tk.Toplevel(self)
        win.title("使用说明")
        win.configure(bg="#FFFFFF")
        win.geometry(f"500x{max(220, 120 + 76 * len(self.ui_cfg['help_items']))}")
        win.resizable(False, False)
        win.transient(self)
        try:
            win.attributes("-topmost", True)
            win.after(300, lambda: win.attributes("-topmost", False))
        except tk.TclError:
            pass
        tk.Label(win, text="使用说明", bg="#FFFFFF", fg="#1D1D1F",
                 font=("PingFang SC", 17, "bold")).pack(anchor="w", padx=22, pady=(18, 2))
        tk.Label(win, text=self.ui_cfg["app_name"], bg="#FFFFFF", fg="#8A8A8E",
                 font=("PingFang SC", 11)).pack(anchor="w", padx=22)
        body = tk.Frame(win, bg="#FFFFFF")
        body.pack(fill="both", expand=True, padx=22, pady=(12, 6))
        RED = "#D70015"
        items = [x for x in self.ui_cfg["help_items"] if x and x[0]]
        for i, it in enumerate(items, 1):
            txt, keys = it[0], list(it[1:])
            row = tk.Frame(body, bg="#FFFFFF")
            row.pack(fill="x", pady=6, anchor="w")
            num = tk.Canvas(row, width=22, height=22, bg="#FFFFFF", highlightthickness=0)
            num.create_oval(1, 1, 21, 21, fill="#EFF3FB", outline="#2F5597", width=1)
            num.create_text(11, 11, text=str(i), fill="#2F5597", font=("Helvetica", 12, "bold"))
            num.pack(side="left", padx=(0, 12))
            tx = tk.Text(row, height=2, width=42, wrap="word", bg="#FFFFFF", fg="#1D1D1F",
                         relief="flat", font=("PingFang SC", 12), padx=0, pady=0,
                         takefocus=0, cursor="arrow")
            tx.insert("1.0", txt)
            for kw in keys:
                idx = tx.search(kw, "1.0", stopindex="end")
                while idx:
                    end = "%s+%dc" % (idx, len(kw))
                    tx.tag_add("key", idx, end)
                    idx = tx.search(kw, end, stopindex="end")
            tx.tag_config("key", foreground=RED)
            tx.config(state="disabled")
            tx.pack(side="left", fill="x", expand=True)
        btns = tk.Frame(win, bg="#FFFFFF")
        btns.pack(fill="x", padx=22, pady=(6, 16))
        ttk.Button(btns, text="知道了", command=win.destroy).pack(side="right")
        win.bind("<Escape>", lambda e: win.destroy())
        win.bind("<Return>", lambda e: win.destroy())
        win.grab_set()

    # ---------- 未注公差 ----------
    def edit_tol_table(self):
        win = tk.Toplevel(self)
        win.title("未注公差表（按尺寸值小数位数选公差）")
        win.geometry("440x400")
        win.transient(self)
        cfg = load_tol_table()

        ttk.Label(win, text="类别 / 格式 / 小数位数 / ±公差").pack(pady=(6, 0))
        frame = ttk.Frame(win)
        frame.pack(fill="both", expand=True, padx=8, pady=6)
        tree = ttk.Treeview(frame, columns=["cat", "label", "digits", "tol"], show="headings", height=12)
        for c, t, w in zip(["cat", "label", "digits", "tol"],
                           ["类别", "格式(如 X.X)", "小数位数", "±公差"], [70, 110, 70, 80]):
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor="center")
        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        for cat in ("linear", "angle"):
            for label, digits, tol in cfg.get(cat, []):
                tree.insert("", "end", values=["线性" if cat == "linear" else "角度", label, digits, tol])

        def add_row():
            tree.insert("", "end", values=["线性", "X.X", "1", "0.2"])
            tree.yview_moveto(1)

        def del_row():
            for s in tree.selection():
                tree.delete(s)

        def save():
            new = {"linear": [], "angle": []}
            for iid in tree.get_children():
                v = tree.item(iid, "values")
                cat = "angle" if str(v[0]).startswith("角") else "linear"
                try:
                    new[cat].append([str(v[1]), int(v[2]), str(v[3])])
                except ValueError:
                    messagebox.showerror("格式错误", f"小数位数须为整数：{v}", parent=win)
                    return
            save_tol_table(new)
            self.apply_default_tolerances()
            messagebox.showinfo("已保存", f"未注公差表已保存（线性 {len(new['linear'])} 档 / 角度 {len(new['angle'])} 档）", parent=win)
            win.destroy()

        btns = ttk.Frame(win)
        btns.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Button(btns, text="新增", command=add_row).pack(side="left")
        ttk.Button(btns, text="删除选中", command=del_row).pack(side="left", padx=4)
        ttk.Button(btns, text="保存", command=save).pack(side="right")
        tree.bind("<Double-1>", lambda e: self._edit_tree_cell(win, tree, e))

    def edit_type_table(self):
        win = tk.Toplevel(self)
        win.title("维护尺寸类型（用于清单类型列下拉）")
        win.geometry("300x440")
        win.transient(self)
        types = load_types()
        ttk.Label(win, text="双击可改，选中后删除；新增后保存生效").pack(pady=(6, 2))
        frame = ttk.Frame(win)
        frame.pack(fill="both", expand=True, padx=8, pady=4)
        lb = tk.Listbox(frame, activestyle="dotbox", font=("TkDefaultFont", 11))
        for t in types:
            lb.insert("end", t)
        lsb = ttk.Scrollbar(frame, orient="vertical", command=lb.yview)
        lb.configure(yscrollcommand=lsb.set)
        lb.pack(side="left", fill="both", expand=True)
        lsb.pack(side="right", fill="y")

        def add_type():
            dlg = tk.Toplevel(win)
            dlg.title("新增类型"); dlg.geometry("220x90"); dlg.transient(win)
            ttk.Label(dlg, text="类型名称：").pack(anchor="w", padx=8, pady=(8, 0))
            ent = ttk.Entry(dlg); ent.pack(fill="x", padx=8, pady=4)
            ent.focus_set()

            def ok(_e=None):
                v = ent.get().strip()
                if v and v not in lb.get(0, "end"):
                    lb.insert("end", v)
                dlg.destroy()

            ttk.Button(dlg, text="确定", command=ok).pack(side="right", padx=8, pady=4)
            ent.bind("<Return>", ok)

        def del_type():
            for i in reversed(lb.curselection()):
                lb.delete(i)

        def rename(_e=None):
            sel = lb.curselection()
            if not sel:
                return
            i = sel[0]
            old = lb.get(i)
            ent = ttk.Entry(win)
            ent.insert(0, old)
            ent.place(x=20, y=40, width=200, height=24)
            ent.focus_set()

            def commit(_e=None):
                v = ent.get().strip()
                if v:
                    lb.delete(i); lb.insert(i, v); lb.selection_set(i)
                ent.destroy()

            ent.bind("<Return>", commit)
            ent.bind("<FocusOut>", commit)
            ent.bind("<Escape>", lambda e: ent.destroy())

        def save():
            new = list(lb.get(0, "end"))
            if not new:
                messagebox.showerror("不能为空", "至少保留一个类型", parent=win)
                return
            save_types(new)
            self.apply_default_tolerances()
            messagebox.showinfo("已保存", f"尺寸类型表已保存（{len(new)} 项），类型列下拉已更新。", parent=win)
            win.destroy()

        btns = ttk.Frame(win)
        btns.pack(fill="x", padx=8, pady=6)
        ttk.Button(btns, text="新增", command=add_type).pack(side="left")
        ttk.Button(btns, text="删除选中", command=del_type).pack(side="left", padx=4)
        ttk.Button(btns, text="保存", command=save).pack(side="right")
        lb.bind("<Double-1>", rename)

    def _edit_tree_cell(self, win, tree, event):
        row = tree.identify_row(event.y)
        col = tree.identify_column(event.x)
        if not row or not col:
            return
        colname = tree["columns"][int(col.replace("#", "")) - 1]
        x, y, w, h = tree.bbox(row, col)
        cur = tree.set(row, colname)

        ent = ttk.Entry(win)
        ent.insert(0, str(cur))
        ent.place(in_=tree, x=x, y=y, width=max(w, 60), height=h)
        ent.focus_set()
        ent.select_range(0, "end")

        def commit(_e=None):
            tree.set(row, colname, ent.get().strip())
            ent.destroy()

        def cancel(_e=None):
            ent.destroy()

        ent.bind("<Return>", commit)
        ent.bind("<Escape>", cancel)
        ent.bind("<FocusOut>", commit)

    def apply_default_tolerances(self):
        """勾选后：距离/角度尺寸无公差时按未注公差表填入（形位公差不适用）"""
        if not self.records:
            return
        cfg = load_tol_table()
        n = 0
        for r in self.records:
            typ = r.get("类型", "")
            # 先清除旧的自动填入，恢复图面标注态
            if r.get("公差来源") == "未注公差表":
                r["上偏差"] = r["下偏差"] = r["公差"] = ""
            r["公差来源"] = "图面标注"
            if not self.apply_tol_var.get():
                continue
            if typ not in DISTANCE_TYPES:
                continue  # 形位公差/螺纹/配合等不适用
            if r.get("上偏差") or r.get("下偏差"):
                continue  # 图面已有公差
            cat = "angle" if typ == "角度" else "linear"
            tol = tol_for(r.get("尺寸值", ""), cfg, cat)
            if tol:
                sign = "°" if typ == "角度" else ""
                r["上偏差"] = "+" + tol + sign
                r["下偏差"] = "-" + tol + sign
                r["公差"] = f"±{tol}{sign}"
                r["公差来源"] = "未注公差表"
                n += 1
        self._render_table()
        if self.apply_tol_var.get():
            self.set_status(f"已按未注公差表填入 {n} 条（仅距离/角度尺寸；形位公差不适用，公差列带 * 标记）")

    # ---------- 文件 ----------
    def choose_file(self):
        paths = filedialog.askopenfilenames(
            title="选择 PDF 图纸", filetypes=[("PDF 图纸", "*.pdf"), ("所有文件", "*.*")])
        if paths:
            self.path_var.set(paths[0])
            self._parse_batch(list(paths))

    def _parse_batch(self, paths):
        # 解析进度窗口（按文件数推进）
        prog = tk.Toplevel(self)
        prog.title("解析图纸")
        prog.geometry("360x110")
        prog.transient(self)
        prog.resizable(False, False)
        tk.Label(prog, text="正在解析图纸，请稍候…", font=("PingFang SC", 11)).pack(pady=(16, 6))
        self._prog_lbl = tk.StringVar(value="正在打开…")
        tk.Label(prog, textvariable=self._prog_lbl, fg="#8A8A8E",
                 font=("PingFang SC", 9)).pack()
        self._prog_bar = ttk.Progressbar(prog, maximum=len(paths), value=0)
        self._prog_bar.pack(fill="x", padx=24, pady=(6, 16))
        prog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - 360) // 2
        y = self.winfo_rooty() + (self.winfo_height() - 110) // 2
        prog.geometry(f"+{x}+{y}")
        self._prog_win = prog
        threading.Thread(target=self.__parse, args=(paths,), daemon=True).start()

    def _prog_step(self, done, total, name):
        if getattr(self, "_prog_bar", None):
            try:
                self._prog_bar["value"] = done
                self._prog_bar["maximum"] = total
                self._prog_lbl.set(f"已完成 {done}/{total}：{name}")
            except tk.TclError:
                pass

    def _prog_close(self):
        win = getattr(self, "_prog_win", None)
        if win:
            try:
                win.destroy()
            except tk.TclError:
                pass
        self._prog_win = self._prog_bar = None

    def __parse(self, paths):
        all_records, all_info = [], []
        doc = None
        total = len(paths)
        for i, p in enumerate(paths):
            self.set_status(f"正在解析 {os.path.basename(p)} …")
            try:
                recs, info = parse_pdf(p)
                all_records.extend(recs)
                for i2 in info:
                    i2["文件"] = os.path.basename(p)
                all_info.extend(info)
                if doc is None:
                    doc = pymupdf.open(p)  # 预览用第一个文件
                    self.doc_path = p
            except Exception as e:  # noqa: BLE001
                self.after(0, lambda e=e, p=p: messagebox.showerror("解析失败", f"{p}\n{e}"))
            self.after(0, self._prog_step, i + 1, total, os.path.basename(p))
        self.after(0, self._done_parse, all_records, all_info, doc)

    def _done_parse(self, records, info, doc):
        self._prog_close()
        self.records = records
        self.page_info = info
        self.doc = doc
        self.total_pages = len(doc) if doc else 0
        self.cur_page = 1
        self._zoom = 1.0
        self._located = False
        self._pan_x = self._pan_y = 0
        self._render_table()
        if doc:
            self._render_page()
        scanned = ocr_needed(info)
        msg = f"共提取 {len(records)} 条尺寸，来自 {len(info)} 页。"
        if scanned:
            pages = "、".join(str(p["页"]) for p in info if "扫描" in p["模式"] or "无文本" in p["模式"])
            msg += f" 第 {pages} 页为扫描件/无文字层，需 OCR。"
        self.set_status(msg)

    def set_status(self, msg):
        self.status.set(msg)

    # ---------- 表格 ----------
    def _render_table(self):
        self.tree.delete(*self.tree.get_children())
        allc = self._all_cols()
        pi = allc.index("页") if "页" in allc else -1
        ti = allc.index("公差") if "公差" in allc else -1
        for n, r in enumerate(self.records):
            vals = [r.get(c, "") for c in allc]
            # 页码显示为 P+数字
            if pi >= 0 and vals[pi] not in ("", None):
                vals[pi] = f"P{vals[pi]}"
            # 公差列追加来源标记（未注公差表填入的加 *）
            if ti >= 0 and r.get("公差来源") == "未注公差表":
                vals[ti] = (vals[ti] or "") + " *"
            self.tree.insert("", "end", values=vals, tags=("even" if n % 2 else "odd",))
        self._update_page_lbl()

    def _on_select(self, _evt=None):
        sel = self.tree.selection()
        if not sel:
            return
        idx = self.tree.index(sel[0])
        if not (0 <= idx < len(self.records)):
            return
        self.hl_item = sel[0]
        # 延迟定位：双击编辑会在窗口期内取消，避免慢速重绘吞掉第二次点击（原需单击3次）
        self._pending_idx = idx
        job = getattr(self, "_locate_job", None)
        if job:
            self.after_cancel(job)
        self._locate_job = self.after(180, self._do_locate)

    def _cancel_locate(self):
        job = getattr(self, "_locate_job", None)
        if job:
            self.after_cancel(job)
            self._locate_job = None

    def _do_locate(self):
        self._locate_job = None
        idx = getattr(self, "_pending_idx", None)
        if idx is None or not (0 <= idx < len(self.records)):
            return
        self._locate(self.records[idx])

    def _locate(self, rec):
        """跳转到记录所在页，放大显示并让气泡居中高亮"""
        try:
            page = int(rec.get("页") or 1)
        except (TypeError, ValueError):
            return
        if self.doc and 1 <= page <= self.total_pages:
            self.cur_page = page
            self._zoom = max(self._zoom, LOCATE_ZOOM)  # 定位放大倍数（≈连点4次＋的水准）
            try:
                self._center_to(float(rec["X"]), float(rec["Y"]))
            except (KeyError, TypeError, ValueError):
                self._render_page()
        self._update_page_lbl()

    def _edit_cell(self, event):
        self._cancel_locate()
        if self._entry:
            self._commit_edit()
        row = self.tree.identify_row(event.y)
        col = self.tree.identify_column(event.x)
        if not row or not col:
            return
        disp = list(self.tree["displaycolumns"])
        colname = disp[int(col.replace("#", "")) - 1]
        if colname not in EDITABLE:
            return
        x, y, w, h = self.tree.bbox(row, col)
        idx = self.tree.index(row)
        cur = self.tree.set(row, colname)
        if colname == "类型":
            # 类型列：下拉选择维护过的尺寸类型，双击即自动展开
            self._entry = ttk.Combobox(self.tree, values=load_types(), state="readonly")
            if str(cur) in load_types():
                self._entry.set(str(cur))
            self._entry.place(x=x, y=y, width=max(w, 90), height=h)
            self._entry.focus_set()
            self._entry.bind("<Return>", lambda e: self._commit_edit())
            self._entry.bind("<Escape>", lambda e: self._clear_edit())
            self._entry.bind("<<ComboboxSelected>>", lambda e: self._commit_edit())
            self._entry.bind("<FocusOut>", lambda e: self._commit_edit())
            # 自动展开下拉列表
            self.after(30, lambda: self._post_combo())
        else:
            self._entry = ttk.Entry(self.tree)
            self._entry.insert(0, str(cur))
            self._entry.place(x=x, y=y, width=max(w, 60), height=h)
            self._entry.focus_set()
            self._entry.bind("<Return>", lambda e: self._commit_edit())
            self._entry.bind("<Escape>", lambda e: self._clear_edit())
            self._entry.bind("<FocusOut>", lambda e: self._commit_edit())
        self._edit_target = (idx, row, colname)

    def _post_combo(self):
        """程序化展开 Combobox 下拉列表"""
        try:
            if self._entry:
                self._entry.tk.call(self._entry, "post")
        except Exception:  # noqa: BLE001
            pass

    def _on_tree_click(self, event):
        # 仅当点击到"不同行"时才提交并关闭当前编辑器；同一行的双击不干扰
        if self._entry and getattr(self, "_edit_target", None):
            row = self.tree.identify_row(event.y)
            if row and row != self._edit_target[1]:
                self._commit_edit()

    def _commit_edit(self):
        if not self._entry or not getattr(self, "_edit_target", None):
            self._clear_edit()
            return
        idx, row, colname = self._edit_target
        val = self._entry.get().strip()
        if 0 <= idx < len(self.records):
            self.records[idx][colname] = val
            self.tree.set(row, colname, val)
            if colname in ("上偏差", "下偏差", "公差"):
                # 人工改过公差 → 不再属于未注公差
                self.records[idx]["公差来源"] = "图面标注"
        self._clear_edit()

    def _clear_edit(self):
        if self._entry:
            self._entry.destroy()
            self._entry = None
        self._edit_target = None

    # ---------- 人工编辑弹窗（一次修改多个属性） ----------
    def edit_selected_record(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在左侧清单中选中一个尺寸，再点击“编辑选中尺寸”。")
            return
        idx = self.tree.index(sel[0])
        if not (0 <= idx < len(self.records)):
            return
        self._cancel_locate()
        self._open_record_editor(idx)

    def _open_record_editor(self, idx):
        rec = self.records[idx]
        win = tk.Toplevel(self)
        win.title(f"编辑尺寸  FAI No. {rec.get('编号','')}  ·  P{rec.get('页','')}")
        win.configure(bg="#FFFFFF")
        win.transient(self)
        win.resizable(False, False)
        try:
            win.attributes("-topmost", True)
            win.after(300, lambda: win.attributes("-topmost", False))
        except tk.TclError:
            pass

        head = tk.Frame(win, bg="#FFFFFF")
        head.pack(fill="x", padx=18, pady=(16, 4))
        tk.Label(head, text="FAI No.", bg="#FFFFFF", fg="#8A8A8E",
                 font=("PingFang SC", 11)).grid(row=0, column=0, sticky="w")
        tk.Label(head, text=str(rec.get("编号", "")), bg="#FFFFFF", fg="#1D1D1F",
                 font=("PingFang SC", 15, "bold")).grid(row=1, column=0, sticky="w")
        tk.Label(head, text="页", bg="#FFFFFF", fg="#8A8A8E",
                 font=("PingFang SC", 11)).grid(row=0, column=1, sticky="w", padx=(24, 0))
        tk.Label(head, text=f"P{rec.get('页','')}", bg="#FFFFFF", fg="#1D1D1F",
                 font=("PingFang SC", 15, "bold")).grid(row=1, column=1, sticky="w", padx=(24, 0))
        tk.Label(head, text="原文", bg="#FFFFFF", fg="#8A8A8E",
                 font=("PingFang SC", 11)).grid(row=0, column=2, sticky="w", padx=(24, 0))
        tk.Label(head, text=rec.get("原文", "") or "—", bg="#FFFFFF", fg="#6E6E73",
                 font=("PingFang SC", 11)).grid(row=1, column=2, sticky="w", padx=(24, 0))

        body = tk.Frame(win, bg="#FFFFFF")
        body.pack(fill="both", expand=True, padx=18, pady=(10, 6))

        fields = ["编号", "SPC编号", "尺寸值", "上偏差", "下偏差", "公差", "类型", "参考基准", "尺寸描述", "位置"] + list(self.custom_cols)
        entries = {}
        types = load_types()
        for r, key in enumerate(fields):
            lbl = DISPLAY_NAMES.get(key, key)
            tk.Label(body, text=lbl, bg="#FFFFFF", fg="#6E6E73",
                     font=("PingFang SC", 11)).grid(row=r, column=0, sticky="w", pady=5, padx=(0, 12))
            if key == "类型":
                var = tk.StringVar(value=rec.get(key, ""))
                cb = ttk.Combobox(body, textvariable=var, values=types, width=22)
                cb.grid(row=r, column=1, sticky="w", pady=5)
                entries[key] = var
            else:
                var = tk.StringVar(value=str(rec.get(key, "")))
                ent = tk.Entry(body, textvariable=var, width=24,
                               font=("PingFang SC", 12), relief="solid", bd=1)
                ent.grid(row=r, column=1, sticky="w", pady=5)
                entries[key] = var

        rr = len(fields)
        tk.Label(body, text="原文", bg="#FFFFFF", fg="#6E6E73",
                 font=("PingFang SC", 11)).grid(row=rr, column=0, sticky="w", pady=5, padx=(0, 12))
        raw_var = tk.StringVar(value=str(rec.get("原文", "")))
        raw_ent = tk.Entry(body, textvariable=raw_var, width=40,
                           font=("PingFang SC", 12), relief="solid", bd=1)
        raw_ent.grid(row=rr, column=1, sticky="w", pady=5)
        entries["原文"] = raw_var

        def do_save():
            for key, var in entries.items():
                rec[key] = var.get().strip()
            win.destroy()
            self._render_table()
            items = self.tree.get_children()
            if 0 <= idx < len(items):
                self.tree.selection_set(items[idx])
                self.tree.see(items[idx])
                self._pending_idx = idx
                self._locate(self.records[idx])
            self.set_status(f"已更新 FAI No. {rec.get('编号','')} 的尺寸信息")

        btns = tk.Frame(win, bg="#FFFFFF")
        btns.pack(fill="x", padx=18, pady=(4, 16))
        ttk.Button(btns, text="保存", command=do_save).pack(side="right")
        ttk.Button(btns, text="取消", command=win.destroy).pack(side="right", padx=6)

        win.bind("<Escape>", lambda e: win.destroy())
        win.bind("<Return>", lambda e: do_save())
        win.grab_set()
        win.wait_visibility()
        win.focus_set()

    # ---------- 预览渲染 ----------
    def _turn_page(self, d):
        if not self.doc:
            return
        self.cur_page = min(max(1, self.cur_page + d), self.total_pages)
        self._located = False
        self._pan_x = self._pan_y = 0
        self._render_page()
        self._update_page_lbl()

    def _update_page_lbl(self):
        if self.doc:
            self.page_lbl.set(f"第 {self.cur_page}/{self.total_pages} 页")
        else:
            self.page_lbl.set("无文档")

    def _fit_scale(self):
        cw = max(self.canvas.winfo_width(), 50)
        ch = max(self.canvas.winfo_height(), 50)
        pw, ph = self.doc[self.cur_page - 1].rect.width, self.doc[self.cur_page - 1].rect.height
        return min(cw / pw, ch / ph)
    def _render_page(self, center=None):
        if not self.doc:
            return
        if center:
            try:
                cx, cy = float(center[0]), float(center[1])
                self._center_to(cx, cy)
            except (TypeError, ValueError):
                pass
            return
        self.canvas.delete("all")
        page = self.doc[self.cur_page - 1]
        cw, ch = max(self.canvas.winfo_width(), 50), max(self.canvas.winfo_height(), 50)
        base = self._fit_scale()
        scale = base * self._zoom
        pw, ph = page.rect.width * scale, page.rect.height * scale
        if not self._located:
            # 非定位态：图像自身居中
            self._pan_x = (cw - pw) / 2
            self._pan_y = (ch - ph) / 2
        # 定位态：pan 即图像原点，由 _center_to/_clamp 维护
        ox, oy = self._pan_x, self._pan_y
        pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale))
        img = tk.PhotoImage(data=pix.tobytes("png"), format="png")
        self._img = img  # 防 GC
        self._geom = (ox, oy, pw, ph, scale)
        self.canvas.create_image(ox, oy, image=img, anchor="nw")
        # 高亮当前选中记录
        if self.hl_item and self.tree.selection():
            idx = self.tree.index(self.hl_item)
            if 0 <= idx < len(self.records):
                rec = self.records[idx]
                if int(rec.get("页") or 0) == self.cur_page:
                    try:
                        hx, hy = float(rec["X"]), float(rec["Y"])
                        r = 15 * scale + 18  # 气球约30pt直径 + 边距
                        self.canvas.create_oval(ox + hx * scale - r, oy + hy * scale - r,
                                                ox + hx * scale + r, oy + hy * scale + r,
                                                outline="#FF3B30", width=3, tags="hl")
                    except (KeyError, TypeError, ValueError):
                        pass

    def _center_to(self, cx, cy):
        """把页面坐标 (cx,cy) 置于画布中心并重绘 + 高亮"""
        self._located = True
        cw, ch = max(self.canvas.winfo_width(), 50), max(self.canvas.winfo_height(), 50)
        scale = self._fit_scale() * self._zoom
        self._pan_x = cw / 2 - cx * scale
        self._pan_y = ch / 2 - cy * scale
        self._clamp()
        self._render_page()

    # ---------- 缩放 ----------
    def _selected_center(self):
        """当前选中记录的页面坐标；无选中返回 None"""
        if not (self.hl_item and self.tree.selection()):
            return None
        idx = self.tree.index(self.hl_item)
        if not (0 <= idx < len(self.records)):
            return None
        rec = self.records[idx]
        if int(rec.get("页") or 0) != self.cur_page:
            return None
        try:
            return float(rec["X"]), float(rec["Y"])
        except (KeyError, TypeError, ValueError):
            return None

    def _zoom_by(self, f, anchor=None):
        """缩放 f 倍：优先以选中气泡为锚点保持居中；否则以当前视野中心为锚"""
        if not self.doc:
            return
        new_zoom = min(max(self._zoom * f, 0.3), MAX_ZOOM)
        if abs(new_zoom - self._zoom) < 1e-9:
            return
        c = anchor or self._selected_center() or self._view_center_page()
        self._zoom = new_zoom
        if c:
            self._center_to(c[0], c[1])
        else:
            self._located = False
            self._render_page()

    def _on_wheel(self, e):
        if not self.doc:
            return
        d = getattr(e, "delta", 0)
        if d == 0:
            return
        # macOS 触控板双指滚动 / 滚轮：delta 正为放大方向
        f = 1.1 if d > 0 else 0.9
        self._zoom_by(f)

    def _on_pinch(self, e):
        # 部分 Tk 构建把触控板捏合派发为 <<Zoom>>；无则此绑定不触发（用双指滚动或＋/－按钮）
        if not self.doc or not getattr(e, "delta", 0):
            return
        self._zoom_by(1.15 if e.delta > 0 else 0.87)

    def _on_cmd_wheel(self, e):
        # ⌘/Ctrl + 双指滚动 = 缩放
        self._on_wheel(e)

    def _on_drag_start(self, e):
        self._drag = (e.x, e.y, self._pan_x, self._pan_y)
        self._located = True  # 拖动后 pan 即图像原点

    def _on_drag(self, e):
        if not getattr(self, "_drag", None):
            return
        dx = e.x - self._drag[0]
        dy = e.y - self._drag[1]
        self._pan_x = self._drag[2] + dx
        self._pan_y = self._drag[3] + dy
        self._clamp()
        self._render_page()

    def _clamp(self):
        if not self.doc:
            return
        cw, ch = max(self.canvas.winfo_width(), 50), max(self.canvas.winfo_height(), 50)
        page = self.doc[self.cur_page - 1]
        scale = self._fit_scale() * self._zoom
        pw, ph = page.rect.width * scale, page.rect.height * scale
        # pan 即图像原点：限制图像不跑出视野半屏以上（保证边缘气泡可居中）
        if pw > cw:
            self._pan_x = min(max(self._pan_x, cw - pw - cw / 2), cw / 2)
        else:
            self._pan_x = (cw - pw) / 2
        if ph > ch:
            self._pan_y = min(max(self._pan_y, ch - ph - ch / 2), ch / 2)
        else:
            self._pan_y = (ch - ph) / 2

    def _view_center_page(self):
        """当前画布中心对应的页面坐标（用于无选中时以视野中心为锚缩放）"""
        scale = self._fit_scale() * self._zoom
        cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
        if scale <= 0:
            return None
        return (cw / 2 - self._pan_x) / scale, (ch / 2 - self._pan_y) / scale

    # ---------- 导出 ----------
    def export_xlsx(self):
        if not self.records:
            messagebox.showinfo("提示", "先解析出尺寸再导出")
            return
        if not HAS_XLSX:
            messagebox.showerror("缺少依赖", "请先安装 openpyxl：pip3 install openpyxl")
            return
        # 导出列勾选对话框
        all_cols = self._all_cols() + ["公差来源"]
        default_on = {"编号", "SPC编号", "尺寸值", "上偏差", "下偏差", "类型", "参考基准", "尺寸描述", "公差", "页", "位置", "公差来源"} | set(self.custom_cols)
        dlg = tk.Toplevel(self)
        dlg.title("选择要导出的列")
        dlg.geometry("320x460")
        dlg.transient(self)
        ttk.Label(dlg, text="勾选需要导出的列：").pack(anchor="w", padx=10, pady=(8, 2))
        vars_ = {}
        grid = ttk.Frame(dlg)
        grid.pack(fill="both", expand=True, padx=10)
        for i, c in enumerate(all_cols):
            v = tk.BooleanVar(value=c in default_on)
            vars_[c] = v
            self._check_row(grid, f"{DISPLAY_NAMES.get(c, c)}（{c}）", v).grid(
                row=i, column=0, sticky="w", pady=2)

        chosen = []

        def do_export():
            chosen_cols = [c for c in all_cols if vars_[c].get()]
            if not chosen_cols:
                messagebox.showwarning("提示", "至少选择一列", parent=dlg)
                return
            dlg.destroy()
            self._write_xlsx(chosen_cols)

        def sel_all():
            for v in vars_.values():
                v.set(True)

        def sel_none():
            for v in vars_.values():
                v.set(False)

        btns = ttk.Frame(dlg)
        btns.pack(fill="x", padx=10, pady=8)
        ttk.Button(btns, text="全选", command=sel_all).pack(side="left")
        ttk.Button(btns, text="全不选", command=sel_none).pack(side="left", padx=4)
        ttk.Button(btns, text="导出…", command=do_export).pack(side="right")

    def _check_row(self, parent, text, var, bg="#EFEFEF", command=None):
        """自绘勾选框（clam 主题的 ttk.Checkbutton 指示符显示为 ×，统一改为饱满折线勾 √）。"""
        frm = tk.Frame(parent, bg=bg)
        box = tk.Canvas(frm, width=17, height=17, bg=bg, highlightthickness=0)

        def draw():
            box.delete("all")
            if var.get():
                box.create_rectangle(1, 1, 16, 16, outline="#2F5597", width=1)
                # 饱满的勾：圆角折线（较粗笔宽 + round 端点）
                box.create_line(3.5, 9, 7, 12.5, 13.5, 4.5, fill="#2F5597", width=2.4,
                                capstyle="round", joinstyle="round")
            else:
                box.create_rectangle(1, 1, 16, 16, outline="#8A8A8E", width=1)
        draw()
        box.pack(side="left", padx=(0, 6))

        def toggle(_e=None):
            var.set(not var.get())
            if command:
                command()
        box.bind("<Button-1>", toggle)
        box.config(cursor="hand2")
        lbl = tk.Label(frm, text=text, bg=bg, fg="#1D1D1F",
                       font=("PingFang SC", 11), cursor="hand2")
        lbl.bind("<Button-1>", toggle)
        lbl.pack(side="left")
        var.trace_add("write", lambda *_: draw())
        return frm

    def _write_xlsx(self, chosen_cols):
        path = filedialog.asksaveasfilename(
            title="导出 Excel", defaultextension=".xlsx",
            filetypes=[("Excel 工作簿", "*.xlsx")],
            initialfile="尺寸提取结果.xlsx")
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "尺寸明细"
        head_font = Font(bold=True, color="FFFFFF")
        head_fill = PatternFill("solid", fgColor="2F5597")
        center = Alignment(horizontal="center", vertical="center")
        thin = Border(*[Side(style="thin", color="999999")] * 4)
        ws.append([DISPLAY_NAMES.get(c, c) for c in chosen_cols])
        for c in ws[1]:
            c.font, c.fill, c.alignment, c.border = head_font, head_fill, center, thin
        for r in self.records:
            ws.append([f"P{r.get('页','')}" if c == "页" else r.get(c, "") for c in chosen_cols])
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment, c.border = center, thin
        width_map = {"编号": 8, "SPC编号": 9, "尺寸值": 11, "上偏差": 9, "下偏差": 9,
                     "类型": 12, "参考基准": 10, "尺寸描述": 24, "公差": 16, "页": 6, "位置": 8, "X": 7, "Y": 7,
                     "原文": 30, "公差来源": 12}
        from openpyxl.utils import get_column_letter
        for j, c in enumerate(chosen_cols, 1):
            ws.column_dimensions[get_column_letter(j)].width = width_map.get(c, 12)
        if self.page_info:
            ws2 = wb.create_sheet("页面信息")
            ws2.append(["文件", "页", "模式"])
            for p in self.page_info:
                ws2.append([p.get("文件", ""), p["页"], p["模式"]])
            for c in ws2[1]:
                c.font, c.fill = head_font, head_fill
        try:
            wb.save(path)
        except PermissionError:
            messagebox.showerror("导出失败", "文件被占用，请先关闭 Excel 再导出")
            return
        messagebox.showinfo("完成", f"已导出 {len(self.records)} 条 × {len(chosen_cols)} 列到\n{path}")


if __name__ == "__main__":
    App().mainloop()
