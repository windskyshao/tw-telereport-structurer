"""
電傳謄本處理系統 - GUI 版本（現代化介面）
==========================================

功能：
- 資料來源選擇（資料夾或多檔案）
  * 資料夾選擇（支援遞迴搜尋）
  * 多檔案選擇（直接選擇多個 PDF）
- PDF 檔案列表（按地號分組）
- 批次處理（多檔案合併）
- 進度顯示
- 結果匯出（JSON/TXT/Excel）

建立日期：2025-11-16
版本：見 telereport_simple.__version__（單一來源）。本檔為電傳謄本結構化的主程式進入點，
      由 啟動GUI.bat 啟動（python GUI_telereport.py）。
"""

import os
import sys
import json
import threading
import tkinter as tk
from tkinter import ttk, scrolledtext, filedialog, messagebox
from datetime import datetime
from typing import List, Dict

# 🔥 打包成 exe（windowed）時 stdout 可能是 cp950，遇到 emoji（如 📂）會丟
# UnicodeEncodeError 而中斷處理。把 stdout/stderr 設為 utf-8/replace，讓所有 print 安全。
import io as _io
for _s in ('stdout', 'stderr'):
    _stream = getattr(sys, _s, None)
    if _stream is None:
        setattr(sys, _s, open(os.devnull, 'w', encoding='utf-8', errors='replace'))
        continue
    try:
        _stream.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        try:
            _buf = getattr(_stream, 'buffer', None)
            if _buf is not None:
                setattr(sys, _s, _io.TextIOWrapper(_buf, encoding='utf-8', errors='replace'))
        except Exception:
            pass

# 加入路徑（使用相對路徑，避免硬編碼磁碟機代號）
current_dir = os.path.dirname(os.path.abspath(__file__))
project_root = os.path.dirname(os.path.dirname(current_dir))  # A 目錄
sys.path.insert(0, project_root)
sys.path.insert(0, current_dir)

from telereport_simple import TelereportSimpleParser, __version__ as TELEREPORT_VERSION
from telereport_merger import TelereportFileMerger
from telereport_output_writer import TelereportOutputWriter, create_all_lots_summary_excel, create_global_summary_excel, write_transcript_json, to_transcript_records


# ==================== 螢幕適應性工具 ====================
class ScreenUtils:
    """螢幕適應性工具類"""

    @staticmethod
    def get_screen_geometry():
        """獲取可用螢幕區域（扣除工作列）"""
        root = tk.Tk()
        root.withdraw()

        screen_width = root.winfo_screenwidth()
        screen_height = root.winfo_screenheight()

        try:
            if os.name == 'nt':
                import ctypes

                class RECT(ctypes.Structure):
                    _fields_ = [("left", ctypes.c_long),
                               ("top", ctypes.c_long),
                               ("right", ctypes.c_long),
                               ("bottom", ctypes.c_long)]

                rect = RECT()
                ctypes.windll.user32.SystemParametersInfoW(48, 0, ctypes.byref(rect), 0)

                work_width = rect.right - rect.left
                work_height = rect.bottom - rect.top
                work_x = rect.left
                work_y = rect.top
            else:
                work_width = screen_width
                work_height = screen_height - 60
                work_x = 0
                work_y = 0
        except Exception:
            work_width = screen_width
            work_height = screen_height - 80
            work_x = 0
            work_y = 0

        root.destroy()

        return {
            'screen_width': screen_width,
            'screen_height': screen_height,
            'work_width': work_width,
            'work_height': work_height,
            'work_x': work_x,
            'work_y': work_y
        }

    @staticmethod
    def calculate_optimal_window_size(target_width=1200, target_height=750, margin=50):
        """計算最佳視窗大小和位置"""
        screen_info = ScreenUtils.get_screen_geometry()

        available_width = screen_info['work_width'] - (margin * 2)
        available_height = screen_info['work_height'] - (margin * 2)

        window_width = min(target_width, available_width)
        window_height = min(target_height, available_height)

        pos_x = screen_info['work_x'] + (screen_info['work_width'] - window_width) // 2
        pos_y = screen_info['work_y'] + (screen_info['work_height'] - window_height) // 2

        pos_x = max(screen_info['work_x'] + margin, pos_x)
        pos_y = max(screen_info['work_y'] + margin, pos_y)

        return {
            'width': int(window_width),
            'height': int(window_height),
            'x': int(pos_x),
            'y': int(pos_y)
        }

    @staticmethod
    def calculate_dialog_position(parent, dialog_width, dialog_height):
        """計算對話框最佳位置"""
        parent.update_idletasks()
        parent_x = parent.winfo_rootx()
        parent_y = parent.winfo_rooty()
        parent_width = parent.winfo_width()
        parent_height = parent.winfo_height()

        x = parent_x + (parent_width - dialog_width) // 2
        y = parent_y + (parent_height - dialog_height) // 2

        screen_info = ScreenUtils.get_screen_geometry()
        x = max(screen_info['work_x'], min(x, screen_info['work_x'] + screen_info['work_width'] - dialog_width))
        y = max(screen_info['work_y'], min(y, screen_info['work_y'] + screen_info['work_height'] - dialog_height))

        return int(x), int(y)


# ==================== 自訂大字級對話框（取代 messagebox） ====================
# Windows 的 tkinter.messagebox 不吃字型設定，文字一律偏小；改用自訂 Toplevel，
# 字級可控、彈窗依內容自動加大。API 與 messagebox 相容（showinfo/showwarning/
# showerror/askyesno/askyesnocancel），呼叫端只要把 _BigBox. 換成 _BigBox. 即可。
_APP_ROOT = None  # App 啟動時設為主視窗，給對話框當父視窗/置中用


def _big_dialog(title, message, icon="info", buttons=(("確定", "ok", True),),
                close_value=None, parent=None):
    """大字級模態對話框。buttons=[(顯示文字, 回傳值, 是否預設鈕)]，回傳被點按鈕的值。"""
    root = parent or _APP_ROOT or tk._default_root
    win = tk.Toplevel(root)
    win.title(title)
    win.configure(bg="#FFFFFF")
    win.resizable(False, False)
    try:
        win.transient(root)
    except Exception:
        pass
    result = {"v": close_value}

    ICONS = {"info": "ℹ️", "warning": "⚠️",
             "error": "❌", "question": "❓"}
    emoji = ICONS.get(icon, ICONS["info"])

    body = tk.Frame(win, bg="#FFFFFF")
    body.pack(fill="both", expand=True, padx=26, pady=(22, 16))
    tk.Label(body, text=emoji, font=("Segoe UI Emoji", 30), bg="#FFFFFF").pack(
        side="left", anchor="n", padx=(0, 18))
    tk.Label(body, text=message, font=("Microsoft JhengHei", 14), bg="#FFFFFF",
             justify="left", wraplength=560).pack(side="left", anchor="n", fill="both", expand=True)

    bar = tk.Frame(win, bg="#F0F0F0")
    bar.pack(fill="x")
    inner = tk.Frame(bar, bg="#F0F0F0")
    inner.pack(side="right", padx=16, pady=12)

    def _close(val):
        result["v"] = val
        win.destroy()

    default_btn = None
    for text, value, is_default in buttons:
        if is_default:
            bg, fg, abg, weight = "#E67E22", "white", "#D35400", "bold"
        else:
            bg, fg, abg, weight = "#E0E0E0", "#333333", "#CFCFCF", "normal"
        b = tk.Button(inner, text=text, font=("Microsoft JhengHei", 13, weight),
                      width=8, command=lambda v=value: _close(v), bg=bg, fg=fg,
                      activebackground=abg, activeforeground=fg, relief="flat", bd=0,
                      padx=12, pady=7, cursor="hand2")
        b.pack(side="left", padx=6)
        if is_default and default_btn is None:
            default_btn = b

    _default_val = next((v for (_t, v, _d) in buttons if _d),
                        buttons[0][1] if buttons else close_value)
    win.bind("<Return>", lambda e: _close(_default_val))
    win.bind("<Escape>", lambda e: _close(close_value))

    win.update_idletasks()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    try:
        if root is not None and root.winfo_viewable():
            x = root.winfo_rootx() + (root.winfo_width() - w) // 2
            y = root.winfo_rooty() + (root.winfo_height() - h) // 2
        else:
            x = (win.winfo_screenwidth() - w) // 2
            y = (win.winfo_screenheight() - h) // 3
    except Exception:
        x = (win.winfo_screenwidth() - w) // 2
        y = (win.winfo_screenheight() - h) // 3
    win.geometry(f"+{max(0, x)}+{max(0, y)}")

    if default_btn is not None:
        default_btn.focus_set()
    try:
        win.grab_set()
    except Exception:
        pass
    win.wait_window()
    return result["v"]


class _BigBox:
    """messagebox 相容介面（大字級版）。"""
    @staticmethod
    def showinfo(title, message, **kw):
        return _big_dialog(title, message, "info", [("確定", "ok", True)], close_value="ok")

    @staticmethod
    def showwarning(title, message, **kw):
        return _big_dialog(title, message, "warning", [("確定", "ok", True)], close_value="ok")

    @staticmethod
    def showerror(title, message, **kw):
        return _big_dialog(title, message, "error", [("確定", "ok", True)], close_value="ok")

    @staticmethod
    def askyesno(title, message, default=True, **kw):
        # default=True → 預設鈕為「是」；default=False → 預設鈕為「否」
        btns = [("是(Y)", True, default is True), ("否(N)", False, default is False)]
        return _big_dialog(title, message, "question", btns, close_value=False) is True

    @staticmethod
    def askyesnocancel(title, message, **kw):
        return _big_dialog(title, message, "question",
                           [("是(Y)", True, True), ("否(N)", False, False), ("取消", None, False)],
                           close_value=None)


# ==================== 自訂進度條（顏色 100% 可控） ====================
class ColorProgressBar(tk.Frame):
    """不靠 ttk 主題的進度條（Windows 原生主題會忽略 ttk 進度條的顏色）。
    用法與 ttk.Progressbar 相容：pb['value'] = 0~100；換色用 pb.set_color('#...')。"""

    def __init__(self, master, height=24, trough="#FDE8D0", color="#27AE60", **kw):
        super().__init__(master, bg=trough, height=height,
                         highlightthickness=1, highlightbackground="#E3C8A8", **kw)
        self.pack_propagate(False)
        self._value = 0.0
        self._bar = tk.Frame(self, bg=color)
        self._bar.place(x=0, y=0, relheight=1.0, relwidth=0.0)

    def __setitem__(self, key, val):
        if key == 'value':
            try:
                v = max(0.0, min(100.0, float(val)))
            except Exception:
                v = 0.0
            self._value = v
            self._bar.place_configure(relwidth=v / 100.0)

    def __getitem__(self, key):
        return self._value if key == 'value' else None

    def set_color(self, color):
        self._bar.config(bg=color)

    def config(self, **kw):
        kw.pop('style', None)   # 相容舊呼叫（原本傳 style=...）；改用 set_color
        kw.pop('mode', None)
        if kw:
            super().config(**kw)
    configure = config


# ==================== 現代化樣式設定 ====================
class ModernStyle:
    """現代化UI樣式 - 暖橘色主題"""

    # 主要色彩
    PRIMARY = "#E67E22"       # 暖橘色
    SECONDARY = "#D35400"     # 深橘色
    SUCCESS = "#27AE60"       # 綠色
    WARNING = "#F39C12"       # 琥珀色
    DANGER = "#E74C3C"        # 紅色
    INFO = "#3498DB"          # 藍色

    # 背景色
    BG_PRIMARY = "#FFF8F0"    # 暖白色
    BG_SECONDARY = "#FDE8D0"  # 暖淺色
    BG_LIGHT = "#FFFFFF"      # 白色

    # 文字色
    TEXT_PRIMARY = "#2C3E50"
    TEXT_SECONDARY = "#7F8C8D"
    TEXT_LIGHT = "#FFFFFF"

    # 字體
    FONT_MAIN = ("Segoe UI", 14)
    FONT_HEADER = ("Segoe UI", 16, "bold")
    FONT_TITLE = ("Segoe UI", 22, "bold")
    FONT_CODE = ("Consolas", 13)

    @classmethod
    def configure_ttk_style(cls):
        """配置 ttk 樣式"""
        style = ttk.Style()

        # Treeview 樣式
        style.configure("Modern.Treeview",
                        font=("Microsoft JhengHei", 13),
                        rowheight=36,
                        background=cls.BG_LIGHT,
                        fieldbackground=cls.BG_LIGHT,
                        foreground=cls.TEXT_PRIMARY)
        style.configure("Modern.Treeview.Heading",
                        font=("Microsoft JhengHei", 14, "bold"),
                        background=cls.BG_SECONDARY,
                        foreground=cls.TEXT_PRIMARY)
        style.map("Modern.Treeview",
                  background=[("selected", cls.PRIMARY)],
                  foreground=[("selected", cls.TEXT_LIGHT)])

        # 進度條樣式：Windows 原生主題(vista)會忽略 background（進度條永遠是原生綠），
        # 借用 clam 主題的進度條元件，才能讓「掃描=綠、處理=藍」的顏色生效。
        try:
            style.element_create('colored.pbar', 'from', 'clam')
        except Exception:
            pass  # 已建立過（重複呼叫）就略過
        _pbar_layout = [('Horizontal.Progressbar.trough',
                         {'children': [('Horizontal.Progressbar.colored.pbar',
                                        {'side': 'left', 'sticky': 'ns'})],
                          'sticky': 'nswe'})]
        for _nm, _col in (("Modern.Horizontal.TProgressbar", cls.SUCCESS),
                          ("Scan.Horizontal.TProgressbar", cls.SUCCESS),    # 掃描=綠
                          ("Process.Horizontal.TProgressbar", cls.INFO)):   # 處理=藍
            try:
                style.layout(_nm, _pbar_layout)
            except Exception:
                pass
            style.configure(_nm, thickness=24, troughcolor=cls.BG_SECONDARY, background=_col)

        # PanedWindow 樣式
        style.configure("Modern.TPanedwindow",
                        background=cls.BG_PRIMARY)


# ==================== 現代化按鈕 ====================
class ModernButton(tk.Button):
    """現代化按鈕（含 hover 效果）"""
    def __init__(self, parent, text="", command=None, style="primary", **kwargs):
        self.button_style = style

        if style == "primary":
            bg = ModernStyle.PRIMARY
            fg = ModernStyle.TEXT_LIGHT
            active_bg = "#CF6E17"
        elif style == "success":
            bg = ModernStyle.SUCCESS
            fg = ModernStyle.TEXT_LIGHT
            active_bg = "#1E8449"
        elif style == "warning":
            bg = ModernStyle.WARNING
            fg = ModernStyle.TEXT_PRIMARY
            active_bg = "#D68910"
        elif style == "danger":
            bg = ModernStyle.DANGER
            fg = ModernStyle.TEXT_LIGHT
            active_bg = "#C0392B"
        elif style == "info":
            bg = ModernStyle.INFO
            fg = ModernStyle.TEXT_LIGHT
            active_bg = "#2E86C1"
        else:  # secondary
            bg = ModernStyle.BG_SECONDARY
            fg = ModernStyle.TEXT_PRIMARY
            active_bg = "#E0C8A8"

        default_config = {
            "bg": bg,
            "fg": fg,
            "activebackground": active_bg,
            "activeforeground": fg,
            "font": ("Microsoft JhengHei", 11, "bold"),
            "relief": "flat",
            "borderwidth": 0,
            "cursor": "hand2",
            "padx": 12,
            "pady": 8
        }

        final_config = {**default_config, **kwargs}
        super().__init__(parent, text=text, command=command, **final_config)

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)

        self.default_bg = bg
        self.hover_bg = active_bg

    def _on_enter(self, event):
        """滑鼠進入事件"""
        if self.cget("state") != "disabled":
            self.config(bg=self.hover_bg)

    def _on_leave(self, event):
        """滑鼠離開事件"""
        if self.cget("state") != "disabled":
            self.config(bg=self.default_bg)


# ==================== 現代化框架 ====================
class ModernFrame(tk.Frame):
    """現代化框架（含標題）"""
    def __init__(self, parent, title="", **kwargs):
        default_config = {
            "bg": ModernStyle.BG_LIGHT,
            "relief": "solid",
            "borderwidth": 1,
            "padx": 10,
            "pady": 10
        }

        final_config = {**default_config, **kwargs}
        super().__init__(parent, **final_config)

        if title:
            title_label = tk.Label(self, text=title,
                                   font=ModernStyle.FONT_HEADER,
                                   bg=ModernStyle.BG_LIGHT,
                                   fg=ModernStyle.PRIMARY)
            title_label.pack(anchor="w", pady=(0, 8))


class TelereportGUI:
    """電傳謄本處理系統 GUI"""

    def __init__(self, root, base_dir=None):
        self.root = root
        global _APP_ROOT
        _APP_ROOT = root  # 給自訂大字對話框當父視窗/置中用
        # 放大 tkinter 具名預設字型 → 所有標準彈窗(messagebox)及用預設字的元件文字一起變大，
        # 且 messagebox 會自動依字型加大尺寸（解決「彈窗字太小、彈窗也沒跟著放大」）。
        try:
            import tkinter.font as _tkfont
            for _fn in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont",
                        "TkCaptionFont", "TkSmallCaptionFont", "TkTooltipFont", "TkIconFont"):
                try:
                    _tkfont.nametofont(_fn).configure(size=13)
                except Exception:
                    pass
        except Exception:
            pass
        # base_dir：由 main.py 以 --base-dir 傳入時，trans_*.json 會另存一份到 <base_dir>\output\
        # 供 main.py 物件編輯自動載入；獨立執行（無 base_dir）時維持原本輸出行為。
        self.base_dir = base_dir
        self.root.title(f"電傳謄本結構化程式 v{TELEREPORT_VERSION}")

        # 使用 ScreenUtils 計算最佳視窗大小
        window_info = ScreenUtils.calculate_optimal_window_size(
            target_width=1340, target_height=860, margin=50
        )
        self.root.geometry(
            f"{window_info['width']}x{window_info['height']}+{window_info['x']}+{window_info['y']}"
        )
        self.root.minsize(1040, 720)
        self.root.configure(bg=ModernStyle.BG_PRIMARY)

        # 變數
        self.folder_path = tk.StringVar()
        # 應用程式基準目錄：base_dir（main.py 傳入）> exe 所在目錄（打包）> 程式碼上層（開發）
        # 打包後 __file__ 會指向暫存解壓目錄(_MEIPASS)，不能用它決定輸出/對話框路徑
        if self.base_dir:
            self.app_base = self.base_dir
        elif getattr(sys, 'frozen', False):
            self.app_base = os.path.dirname(sys.executable)
        else:
            self.app_base = os.path.dirname(current_dir)
        # 預設輸出路徑：基準目錄下的「輸出結果」資料夾
        default_output = os.path.join(self.app_base, "輸出結果")
        self.output_path = tk.StringVar(value=default_output)
        self.last_dir = self.app_base  # 檔案/資料夾對話框的起始目錄（記住上次）
        self.pdf_files = []
        self.lot_groups = {}
        self.processing = False
        self.abort_processing = False  # 中斷處理標誌
        self.source_mode = "folder"  # 'folder' 或 'files'
        self.last_segment_dir = None  # 記錄最近建立的地段資料夾
        # 掃描（載入分組）階段的狀態：可暫停/中斷
        self.scanning = False
        self.abort_scan = False
        self.pause_event = threading.Event()
        self.pause_event.set()  # set=不暫停；clear=暫停（worker 會阻塞等待）
        self.SCAN_WARN_THRESHOLD = 150  # 檔案數超過此值，掃描前先提示
        self.CHECK_ON = "☑"   # 地號清單勾選符號
        self.CHECK_OFF = "☐"
        self.node_to_lot = {}   # 地號樹節點 → lot_id
        self.node_to_file = {}  # 檔案樹節點 → 完整路徑（雙擊開啟用）
        # 輸出格式選擇（預設三種都輸出）
        self.out_json = tk.BooleanVar(value=True)
        self.out_txt = tk.BooleanVar(value=True)
        self.out_xlsx = tk.BooleanVar(value=True)
        # 輸出範圍選擇（個別地號檔 / 地段總覽）
        self.out_individual = tk.BooleanVar(value=True)
        self.out_summary = tk.BooleanVar(value=True)

        # 初始化合併器和解析器（延遲載入）
        self.merger = None
        self.parser = None

        # 配置 ttk 樣式
        ModernStyle.configure_ttk_style()

        # 建立 UI
        self.create_ui()

    def create_ui(self):
        """建立使用者介面"""

        # ===== 頂部：標題列 =====
        header_frame = tk.Frame(self.root, bg=ModernStyle.PRIMARY, height=78)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)

        title_label = tk.Label(
            header_frame,
            text="\U0001F4C4 電傳謄本結構化程式",
            font=("Segoe UI", 22, "bold"),
            bg=ModernStyle.PRIMARY,
            fg=ModernStyle.TEXT_LIGHT
        )
        title_label.pack(side=tk.LEFT, padx=20, pady=12)

        version_label = tk.Label(
            header_frame,
            text=f"v{TELEREPORT_VERSION}",
            font=("Segoe UI", 14),
            bg=ModernStyle.PRIMARY,
            fg="#FDEBD0"
        )
        version_label.pack(side=tk.RIGHT, padx=20, pady=12)

        # ===== 主要內容區域（三欄式 PanedWindow） =====
        main_paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        main_paned.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        # ----- 左側面板（資料來源 + 日誌） -----
        left_panel = tk.Frame(main_paned, bg=ModernStyle.BG_PRIMARY, width=440)
        main_paned.add(left_panel, weight=1)

        # 資料來源區塊
        source_frame = ModernFrame(left_panel, title="\U0001F4C1 資料來源")
        source_frame.pack(fill=tk.X, padx=4, pady=(4, 6))

        # 路徑列：可編輯的路徑欄 + 「前往」按鈕（可手動輸入/貼上路徑後前往）
        path_row = tk.Frame(source_frame, bg=ModernStyle.BG_LIGHT)
        path_row.pack(fill=tk.X, pady=(0, 8))
        self.source_entry = tk.Entry(
            path_row, textvariable=self.folder_path,
            font=("Microsoft JhengHei", 13),
            bg=ModernStyle.BG_LIGHT, relief="solid", bd=1
        )
        self.source_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.source_entry.bind('<Return>', lambda e: self.go_to_path())  # Enter 直接前往
        self.go_btn = ModernButton(path_row, text="前往", command=self.go_to_path, style="secondary")
        self.go_btn.pack(side=tk.LEFT, padx=(4, 0))

        btn_row = tk.Frame(source_frame, bg=ModernStyle.BG_LIGHT)
        btn_row.pack(fill=tk.X)

        self.left_folder_btn = ModernButton(
            btn_row, text="選擇資料夾",
            command=self.select_folder,
            style="primary"
        )
        self.left_folder_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))

        self.left_files_btn = ModernButton(
            btn_row, text="選擇檔案",
            command=self.select_files,
            style="info"
        )
        self.left_files_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

        # 日誌區塊
        log_frame = ModernFrame(left_panel, title="\U0001F4DD 處理日誌")
        log_frame.pack(fill=tk.BOTH, expand=True, padx=4, pady=(6, 4))

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=8,
            font=("Consolas", 13),
            wrap=tk.WORD,
            bg=ModernStyle.BG_LIGHT,
            relief="solid",
            bd=1
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # ----- 中央面板（Treeview 檔案列表） -----
        center_panel = tk.Frame(main_paned, bg=ModernStyle.BG_PRIMARY, width=440)
        main_paned.add(center_panel, weight=1)

        file_frame = ModernFrame(center_panel, title="\U0001F4CB PDF 檔案列表（按地號分組）")
        file_frame.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

        # Treeview 含捲軸
        tree_container = tk.Frame(file_frame, bg=ModernStyle.BG_LIGHT)
        tree_container.pack(fill=tk.BOTH, expand=True)

        tree_scroll_y = ttk.Scrollbar(tree_container, orient=tk.VERTICAL)
        tree_scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        tree_scroll_x = ttk.Scrollbar(tree_container, orient=tk.HORIZONTAL)
        tree_scroll_x.pack(side=tk.BOTTOM, fill=tk.X)

        self.file_tree = ttk.Treeview(
            tree_container,
            columns=('type', 'status'),
            yscrollcommand=tree_scroll_y.set,
            xscrollcommand=tree_scroll_x.set,
            style="Modern.Treeview",
            height=15
        )
        self.file_tree.pack(fill=tk.BOTH, expand=True)

        tree_scroll_y.config(command=self.file_tree.yview)
        tree_scroll_x.config(command=self.file_tree.xview)

        # 設定欄位
        self.file_tree.heading('#0', text='地號 / 檔案', anchor=tk.W)
        self.file_tree.heading('type', text='類型', anchor=tk.W)
        self.file_tree.heading('status', text='狀態', anchor=tk.W)

        self.file_tree.column('#0', width=360)
        self.file_tree.column('type', width=150)
        self.file_tree.column('status', width=200)

        # 綁定右鍵選單和 Delete 鍵
        self.file_tree.bind('<Button-3>', self._show_context_menu)
        self.file_tree.bind('<Delete>', self._delete_selected_item)
        # 左鍵點地號 → 切換勾選（☑/☐），控制是否要處理該地號
        self.file_tree.bind('<Button-1>', self._on_tree_click)
        # 雙擊檔案 → 用系統預設程式開啟該 PDF
        self.file_tree.bind('<Double-Button-1>', self._on_tree_double_click)
        # 執行中按 ESC → 跳出對話（暫停/中斷/繼續）
        self.root.bind('<Escape>', self._on_escape)

        # 建立右鍵選單
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="\U0001F5D1\uFE0F 移除選取項目", command=self._delete_selected_item)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="\U0001F4CB 全部展開", command=self._expand_all)
        self.context_menu.add_command(label="\U0001F4C1 全部收合", command=self._collapse_all)

        # ----- 右側面板（統計 + 進度 + 操作） -----
        right_panel = tk.Frame(main_paned, bg=ModernStyle.BG_PRIMARY, width=240)
        main_paned.add(right_panel, weight=0)

        # 強制「左欄(處理日誌)＝中欄(檔案列表)」等寬：weight 相同不夠（兩欄自然寬度不同），
        # 視窗每次改變大小（含最大化）時，把分隔線重新設到中點 → 兩欄一定一樣寬。
        self._main_paned = main_paned
        self._right_panel_w = 240
        main_paned.bind('<Configure>', self._balance_panes)

        # 統計資訊
        stats_frame = ModernFrame(right_panel, title="\U0001F4CA 統計資訊")
        stats_frame.pack(fill=tk.X, padx=4, pady=(4, 6))

        self.stats_label = tk.Label(
            stats_frame,
            text="PDF 檔案數：0\n地號數量：0",
            justify=tk.LEFT,
            font=("Microsoft JhengHei", 14),
            bg=ModernStyle.BG_LIGHT,
            fg=ModernStyle.TEXT_PRIMARY
        )
        self.stats_label.pack(padx=5, pady=5, anchor=tk.W)

        # 進度區塊
        progress_frame = ModernFrame(right_panel, title="\U0001F4C8 進度")
        progress_frame.pack(fill=tk.X, padx=4, pady=(6, 6))

        self.progress_bar = ColorProgressBar(
            progress_frame, height=24, color=ModernStyle.SUCCESS  # 預設綠（掃描色）
        )
        self.progress_bar.pack(fill=tk.X, pady=(0, 5))

        self.progress_label = tk.Label(
            progress_frame,
            text="等待開始...",
            font=("Microsoft JhengHei", 13),
            bg=ModernStyle.BG_LIGHT,
            fg=ModernStyle.TEXT_SECONDARY
        )
        self.progress_label.pack(pady=(0, 2))

        # 輸出格式（讓使用者勾選要產出哪些檔案）
        fmt_frame = ModernFrame(right_panel, title="\U0001F4E4 輸出格式")
        fmt_frame.pack(fill=tk.X, padx=4, pady=(6, 6))
        def _mk_check(parent, var, label):
            tk.Checkbutton(
                parent, text=label, variable=var,
                onvalue=True, offvalue=False,
                font=("Microsoft JhengHei", 13),
                bg=ModernStyle.BG_LIGHT, fg=ModernStyle.TEXT_PRIMARY,
                activebackground=ModernStyle.BG_LIGHT, anchor=tk.W,
                selectcolor=ModernStyle.BG_LIGHT
            ).pack(fill=tk.X, padx=5, anchor=tk.W)

        for var, label in ((self.out_json, "JSON（結構化資料）"),
                           (self.out_txt, "TXT（純文字報表）"),
                           (self.out_xlsx, "Excel（.xlsx 表格）")):
            _mk_check(fmt_frame, var, label)
        # 分隔線 + 輸出範圍（個別地號 / 地段總覽）
        tk.Frame(fmt_frame, height=1, bg="#D0D0D0").pack(fill="x", padx=6, pady=(5, 4))
        _mk_check(fmt_frame, self.out_individual, "個別地號檔")
        _mk_check(fmt_frame, self.out_summary, "地段總覽檔")

        # 操作按鈕
        action_frame = ModernFrame(right_panel, title="\u2699\uFE0F 操作")
        action_frame.pack(fill=tk.X, padx=4, pady=(6, 4))

        # 全選 / 全不選（控制下方清單要處理哪些地號）
        sel_row = tk.Frame(action_frame, bg=ModernStyle.BG_LIGHT)
        sel_row.pack(fill=tk.X, pady=(0, 6))
        self.check_all_btn = ModernButton(
            sel_row, text="☑ 全選", command=lambda: self._set_all_checks(True), style="secondary")
        self.check_all_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))
        self.uncheck_all_btn = ModernButton(
            sel_row, text="☐ 全不選", command=lambda: self._set_all_checks(False), style="secondary")
        self.uncheck_all_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

        # 控制按鈕：固定位置的容器，閒置時顯示「開始處理」，
        # 執行（掃描/處理）時就地換成「⏸ 暫停 / ⏹ 中斷」兩顆
        ctrl_holder = tk.Frame(action_frame, bg=ModernStyle.BG_LIGHT)
        ctrl_holder.pack(fill=tk.X, pady=(0, 6))

        self.process_btn = ModernButton(
            ctrl_holder,
            text="\U0001F680 開始處理",
            command=self.start_processing,
            style="success"
        )
        self.process_btn.pack(fill=tk.X)
        self.process_btn.config(state=tk.DISABLED)

        # 執行中控制列（暫停 + 中斷），初始不顯示
        self.running_ctrl = tk.Frame(ctrl_holder, bg=ModernStyle.BG_LIGHT)
        self.pause_btn = ModernButton(
            self.running_ctrl, text="⏸ 暫停", command=self.toggle_pause, style="secondary")
        self.pause_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 3))
        self.stop_btn = ModernButton(
            self.running_ctrl, text="⏹ 中斷", command=self.abort_current, style="danger")
        self.stop_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(3, 0))

        ModernButton(
            action_frame,
            text="\U0001F4C2 開啟輸出資料夾",
            command=self.open_output_folder,
            style="secondary"
        ).pack(fill=tk.X)

        # ===== 底部：狀態列 =====
        footer_frame = tk.Frame(self.root, bg=ModernStyle.BG_SECONDARY, height=42)
        footer_frame.pack(fill=tk.X, side=tk.BOTTOM)
        footer_frame.pack_propagate(False)

        self.status_label = tk.Label(
            footer_frame,
            text="就緒",
            anchor=tk.W,
            font=("Microsoft JhengHei", 13),
            bg=ModernStyle.BG_SECONDARY,
            fg=ModernStyle.TEXT_SECONDARY
        )
        self.status_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=10, pady=4)

        footer_version = tk.Label(
            footer_frame,
            text=f"電傳謄本結構化程式 v{TELEREPORT_VERSION}",
            anchor=tk.E,
            font=("Segoe UI", 12),
            bg=ModernStyle.BG_SECONDARY,
            fg=ModernStyle.TEXT_SECONDARY
        )
        footer_version.pack(side=tk.RIGHT, padx=10, pady=4)

    # ==================== 以下為業務邏輯方法（完全保留） ====================

    def log(self, message: str, level: str = "INFO"):
        """寫入日誌"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        prefix = {
            "INFO": "ℹ️",
            "SUCCESS": "✅",
            "WARNING": "⚠️",
            "ERROR": "❌"
        }.get(level, "ℹ️")

        log_msg = f"[{timestamp}] {prefix} {message}\n"
        self.log_text.insert(tk.END, log_msg)
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def _show_context_menu(self, event):
        """顯示右鍵選單"""
        # 選取點擊的項目
        item = self.file_tree.identify_row(event.y)
        if item:
            self.file_tree.selection_set(item)
        self.context_menu.post(event.x_root, event.y_root)

    def _delete_selected_item(self, event=None):
        """刪除選取的項目（地號或檔案）"""
        selected = self.file_tree.selection()
        if not selected:
            return

        for item in selected:
            # 取得項目文字
            item_text = self.file_tree.item(item, 'text')
            parent = self.file_tree.parent(item)

            if parent == '':
                # 這是地號節點（頂層）
                # 從 lot_groups 中移除
                lot_id = item_text.replace('📌 ', '')
                if lot_id in self.lot_groups:
                    del self.lot_groups[lot_id]
                    self.log(f"已移除地號: {lot_id}", "INFO")
            else:
                # 這是檔案節點（子項目）
                # 從對應的地號中移除該檔案
                parent_text = self.file_tree.item(parent, 'text')
                lot_id = parent_text.replace('📌 ', '')
                if lot_id in self.lot_groups:
                    # 找到並移除該檔案
                    self.lot_groups[lot_id] = [
                        f for f in self.lot_groups[lot_id]
                        if f['filename'][:60] != item_text
                    ]
                    # 如果地號下沒有檔案了，也移除地號
                    if not self.lot_groups[lot_id]:
                        del self.lot_groups[lot_id]
                        self.file_tree.delete(parent)
                        self.log(f"已移除檔案及空地號: {lot_id}", "INFO")
                    else:
                        self.log(f"已移除檔案: {item_text}", "INFO")

            # 從 Treeview 中刪除
            if self.file_tree.exists(item):
                self.file_tree.delete(item)

        # 更新統計
        total_files = sum(len(files) for files in self.lot_groups.values())
        self.stats_label.config(
            text=f"PDF 檔案數：{total_files}\n地號數量：{len(self.lot_groups)}"
        )
        self.status_label.config(text=f"已掃描 {total_files} 個檔案，{len(self.lot_groups)} 個地號")

        # 如果沒有地號了，停用處理按鈕
        if len(self.lot_groups) == 0:
            self.process_btn.config(state=tk.DISABLED)

    def _expand_all(self):
        """展開所有地號"""
        for item in self.file_tree.get_children():
            self.file_tree.item(item, open=True)

    def _collapse_all(self):
        """收合所有地號"""
        for item in self.file_tree.get_children():
            self.file_tree.item(item, open=False)

    def go_to_path(self):
        """前往路徑欄輸入的位置：資料夾→掃描；單一 PDF→當單檔處理"""
        if self.scanning:
            self.log("掃描進行中，請先完成或中斷", "WARNING")
            return
        p = (self.folder_path.get() or "").strip().strip('"').strip("'")
        if not p:
            _BigBox.showwarning("路徑為空", "請先在路徑欄輸入或貼上資料夾路徑，再按「前往」。")
            return
        if os.path.isdir(p):
            self.source_mode = "folder"
            self.folder_path.set(p)
            self.last_dir = p
            self.log(f"前往資料夾：{p}", "INFO")
            self.scan_folder()
        elif os.path.isfile(p) and p.lower().endswith('.pdf'):
            self.source_mode = "files"
            self.last_dir = os.path.dirname(p)
            self.log(f"前往檔案：{p}", "INFO")
            self.scan_files([p])
        else:
            _BigBox.showerror("找不到路徑", f"找不到這個資料夾或 PDF 檔案：\n{p}\n\n請確認路徑是否正確。")

    def apply_source_dir(self, source_dir):
        """由 main.py 以 --source-dir 帶入：預設開啟指定資料夾（通常是案件的「0.謄本」）並自動掃描。"""
        try:
            if source_dir and os.path.isdir(source_dir):
                self.last_dir = source_dir
                self.source_mode = "folder"
                self.folder_path.set(source_dir)
                self.log(f"預設開啟資料夾（0.謄本）：{source_dir}", "INFO")
                self.scan_folder()
        except Exception as e:
            try:
                self.log(f"套用預設資料夾失敗：{e}", "WARN")
            except Exception:
                pass

    def select_folder(self):
        """選擇資料夾"""
        folder = filedialog.askdirectory(title="選擇電傳謄本資料夾", initialdir=self.last_dir)
        if folder:
            self.last_dir = folder
            self.source_mode = "folder"
            self.folder_path.set(folder)
            self.log(f"已選擇資料夾: {folder}", "INFO")
            self.scan_folder()

    def select_files(self):
        """選擇多個檔案"""
        files = filedialog.askopenfilenames(
            title="選擇電傳謄本 PDF 檔案",
            initialdir=self.last_dir,
            filetypes=[("PDF 檔案", "*.pdf"), ("所有檔案", "*.*")]
        )
        if files:
            self.last_dir = os.path.dirname(files[0])
            self.source_mode = "files"
            file_count = len(files)
            # 顯示檔案數量
            if file_count == 1:
                self.folder_path.set(os.path.basename(files[0]))
            else:
                self.folder_path.set(f"已選擇 {file_count} 個 PDF 檔案")

            self.log(f"已選擇 {file_count} 個 PDF 檔案", "INFO")
            self.scan_files(files)

    def mainpy_startup_prompt(self):
        """由 main.py（地籍資料查詢系統）啟動時，詢問是否配合主程式，並自動勾選 JSON + 總覽。
        （不自動掃描；使用者自行「選擇資料夾/檔案」，對話框會開在程式所在目錄）"""
        if not self.base_dir:
            return
        msg = (
            "偵測到由「地籍資料查詢系統」啟動。\n\n"
            "要配合主程式處理電傳謄本嗎？\n\n"
            "選「是」會自動勾選【JSON】與【地段總覽】（主程式物件編輯需要）；\n"
            "處理後關閉本程式，主程式會自動載入結果到物件編輯。\n\n"
            "（不會自動掃描；請自行「選擇資料夾/檔案」或在路徑欄輸入後按「前往」）"
        )
        if not _BigBox.askyesno("配合地籍資料查詢系統", msg):
            return
        # 配合主程式模式：只保留 JSON + 地段總覽，其餘取消（不自動掃描）
        self.out_json.set(True)
        self.out_summary.set(True)
        self.out_txt.set(False)
        self.out_xlsx.set(False)
        self.out_individual.set(False)
        self.log("已切換為配合主程式模式：只輸出 JSON + 地段總覽", "INFO")

    def scan_folder(self):
        """選擇資料夾後，搜尋 PDF 並交由背景掃描（可暫停/中斷）"""
        folder = self.folder_path.get()
        if not folder or not os.path.exists(folder):
            return
        if self.scanning:
            self.log("掃描進行中，請先完成或中斷", "WARNING")
            return
        self.log("搜尋資料夾內 PDF 中...", "INFO")
        self.status_label.config(text="搜尋 PDF 中...")
        self.root.update_idletasks()
        pdf_files = []
        for root, dirs, files in os.walk(folder):
            for file in files:
                if file.lower().endswith('.pdf'):
                    pdf_files.append(os.path.join(root, file))
        self.log(f"找到 {len(pdf_files)} 個 PDF 檔案", "SUCCESS")
        self._start_scan(pdf_files)

    def scan_files(self, files):
        """選擇多個檔案後，交由背景掃描（可暫停/中斷）"""
        if not files:
            return
        if self.scanning:
            self.log("掃描進行中，請先完成或中斷", "WARNING")
            return
        self._start_scan(list(files))

    # ===== 背景掃描（載入分組）：可暫停/中斷 =====
    def _set_source_buttons_state(self, state):
        """掃描期間禁用/啟用來源選擇與全選按鈕"""
        for attr in ('left_folder_btn', 'left_files_btn', 'go_btn', 'check_all_btn', 'uncheck_all_btn'):
            btn = getattr(self, attr, None)
            if btn is not None:
                try:
                    btn.config(state=state)
                except Exception:
                    pass

    def _start_scan(self, pdf_files):
        """啟動背景掃描；檔案多時先提示使用者"""
        if not pdf_files:
            self.log("沒有找到 PDF 檔案", "WARNING")
            return
        n = len(pdf_files)
        # 載入前提示（檔案/資料夾過多時）
        if n > self.SCAN_WARN_THRESHOLD:
            if not _BigBox.askyesno(
                "檔案較多，確認掃描",
                f"找到 {n} 個 PDF 檔案。\n\n掃描需要逐檔讀取內容來分組，數量多時可能需要數分鐘。\n"
                f"（過程中可隨時「暫停」或「中斷」）\n\n要開始掃描嗎？"):
                self.log("已取消掃描", "WARNING")
                self.status_label.config(text="就緒")
                return

        # 清空列表
        for item in self.file_tree.get_children():
            self.file_tree.delete(item)
        self.pdf_files = pdf_files

        # 延遲載入合併器/解析器（掃描不啟用 OCR，加快速度）
        if self.merger is None:
            self.merger = TelereportFileMerger()
        if self.parser is None:
            self.parser = TelereportSimpleParser(enable_ocr=False)

        # 進入掃描狀態：切換成「暫停/中斷」控制列
        self.scanning = True
        self.abort_scan = False
        self.pause_event.set()
        self._set_source_buttons_state(tk.DISABLED)
        self._enter_running_mode()
        self.progress_bar.set_color(ModernStyle.SUCCESS)  # 掃描=綠
        self.progress_bar['value'] = 0
        self.progress_label.config(text=f"準備掃描 {n} 個檔案...")
        self.status_label.config(text="掃描中...")
        self.log(f"開始掃描分組 {n} 個檔案（可暫停/中斷）...", "INFO")

        threading.Thread(target=self._scan_worker, args=(pdf_files,), daemon=True).start()

    def _scan_abort_check(self):
        """供 merger 在每個檔案前呼叫：暫停時阻塞，回傳是否中斷"""
        self.pause_event.wait()   # 暫停時卡在這裡，直到「繼續」
        return self.abort_scan

    def _scan_progress(self, idx, total, name):
        """供 merger 回報進度（在 worker 執行緒，需 marshal 回主執行緒）"""
        def _upd():
            pct = int(idx / total * 100) if total else 0
            self.progress_bar['value'] = pct
            self.progress_label.config(text=f"掃描中 {idx}/{total}")
        try:
            self.root.after(0, _upd)
        except Exception:
            pass

    def _scan_worker(self, pdf_files):
        """背景執行緒：執行分組"""
        try:
            groups = self.merger.group_files_by_lot_number(
                pdf_files, parser=self.parser,
                progress_callback=self._scan_progress,
                abort_check=self._scan_abort_check)
            self.root.after(0, lambda: self._scan_done(groups, None))
        except Exception as e:
            self.root.after(0, lambda err=e: self._scan_done(None, str(err)))

    def _scan_done(self, groups, error):
        """掃描完成（或中斷/錯誤）：還原按鈕並顯示結果（主執行緒）"""
        self.scanning = False
        self.pause_event.set()
        self._set_source_buttons_state(tk.NORMAL)
        self._exit_running_mode()

        if error:
            self.log(f"掃描發生錯誤：{error}", "ERROR")
            self.status_label.config(text="掃描錯誤")
            self.progress_label.config(text="掃描錯誤")
            self.process_btn.config(state=tk.DISABLED)
            return

        self.lot_groups = groups or {}
        if self.abort_scan:
            self.log(f"掃描已中斷（已分組 {len(self.lot_groups)} 個地號）", "WARNING")
            self.progress_label.config(text="已中斷")
        else:
            self.progress_bar['value'] = 100
            self.progress_label.config(text="掃描完成")

        self._populate_scan_results()

    def _populate_scan_results(self):
        """把分組結果填入樹狀清單與統計（主執行緒）"""
        skipped_files = getattr(self.merger, 'skipped_files', [])
        skipped_count = len(skipped_files)
        stats_text = f"PDF 檔案數：{len(self.pdf_files)}\n地號數量：{len(self.lot_groups)}"
        if skipped_count > 0:
            stats_text += f"\n跳過檔案：{skipped_count}"
        self.stats_label.config(text=stats_text)

        # node_to_lot：地號節點 id → lot_id（用於勾選 / 篩選要處理的地號）
        # node_to_file：檔案節點 id → 完整路徑（雙擊用系統程式開啟）
        self.node_to_lot = {}
        self.node_to_file = {}
        self.file_tree.tag_configure('lot_missing', foreground='#C0392B')  # 缺基本項標紅
        incomplete = 0
        for lot_id, files in self.lot_groups.items():
            # 檢查說明：基本應有「標示部 + 所有權部」，缺則標註
            note, ok = self._lot_check_note(files)
            if not ok:
                incomplete += 1
            # 地號列的「類型」欄補上類別（土地/建物），不再空白
            _cats = []
            for f in files:
                c = (f.get('類別', '') or '').strip()
                if c and c not in _cats:
                    _cats.append(c)
            cat_str = '·'.join(_cats)  # 例：土地 / 建物 / 土地·建物
            # 前綴 ☑（預設勾選）；使用者可點擊切換成 ☐ 表示不處理
            lot_node = self.file_tree.insert(
                '', tk.END, text=f"{self.CHECK_ON}  📌 {lot_id}",
                values=(cat_str, f"{len(files)}檔 {note}"), open=False,
                tags=() if ok else ('lot_missing',))
            self.node_to_lot[lot_node] = lot_id
            for file_info in files:
                fnode = self.file_tree.insert(
                    lot_node, tk.END, text=file_info['filename'][:60],
                    values=(f"{file_info['類別']}{file_info['子類型']}", '待處理'))
                fp = file_info.get('file_path')
                if fp:
                    self.node_to_file[fnode] = fp

        if skipped_files:
            self._display_skipped_files(skipped_files)

        self.log(f"共分為 {len(self.lot_groups)} 個地號（清單可勾選/取消要處理的地號）", "INFO")
        if incomplete:
            self.log(f"⚠ 有 {incomplete} 個地號缺基本項（標示部或所有權部），清單中以紅字標註", "WARNING")
        self.status_label.config(
            text=f"已掃描 {len(self.pdf_files)} 個檔案，{len(self.lot_groups)} 個地號" +
                 (f"（{incomplete} 個缺基本項）" if incomplete else ""))
        self._update_check_count()

        # 有結果才啟用「開始處理」
        if len(self.lot_groups) > 0:
            self.process_btn.config(state=tk.NORMAL)
        else:
            self.process_btn.config(state=tk.DISABLED)

    def _lot_check_note(self, files):
        """檢查地號是否具備基本二項（標示部、所有權部）。
        標示部通常 1 筆、所有權部可多筆、他項權利部可有可無。
        回傳 (狀態說明字串, 是否完整)。"""
        by_cat = {}
        for f in files:
            cat = (f.get('類別', '') or '').strip()
            sub = (f.get('子類型', '') or '').strip()
            if cat:
                by_cat.setdefault(cat, set()).add(sub)
        if not by_cat:
            return "無法判斷區段", False
        missing = []
        for cat, subs in by_cat.items():
            if '標示部' not in subs:
                missing.append(f"缺{cat}標示")
            if '所有權部' not in subs:
                missing.append(f"缺{cat}所有")
        # 列出實際存在的分部，用簡稱（標示 / 所有 / 他項），固定順序、去重
        SHORT = {'標示部': '標示', '所有權部': '所有', '他項權利部': '他項'}
        present = [short for full, short in SHORT.items()
                   if any(full in subs for subs in by_cat.values())]
        if missing:
            return "⚠ " + "、".join(missing), False
        return "✓ " + ",".join(present), True

    def _balance_panes(self, event=None):
        """讓左欄(處理日誌)與中欄(檔案列表)永遠等寬（右欄固定寬）。
        視窗每次 resize/最大化時，把兩條分隔線重設到「中點」與「總寬-右欄寬」。"""
        try:
            pw = self._main_paned
            total = pw.winfo_width()
            if total <= 50:
                return
            avail = max(200, total - self._right_panel_w)
            half = avail // 2
            if abs(pw.sashpos(0) - half) > 2:
                pw.sashpos(0, half)
            if abs(pw.sashpos(1) - avail) > 2:
                pw.sashpos(1, avail)
        except Exception:
            pass

    # ===== 地號清單勾選機制 =====
    def _on_tree_click(self, event):
        """點地號節點切換勾選（避開展開箭頭）"""
        elem = self.file_tree.identify_element(event.x, event.y)
        if 'indicator' in str(elem):  # 點到展開[+]箭頭，不切換
            return
        row = self.file_tree.identify_row(event.y)
        if row and row in self.node_to_lot:
            self._toggle_check(row)

    def _on_tree_double_click(self, event):
        """雙擊檔案節點 → 用系統預設程式開啟該 PDF"""
        row = self.file_tree.identify_row(event.y)
        if row and row in self.node_to_file:
            path = self.node_to_file[row]
            if not os.path.exists(path):
                _BigBox.showwarning("檔案不存在", f"找不到檔案：\n{path}")
                return
            try:
                os.startfile(path)  # Windows：用系統預設程式開啟
                self.log(f"已開啟檔案：{os.path.basename(path)}", "INFO")
            except Exception as e:
                self.log(f"無法開啟檔案：{e}", "ERROR")
                _BigBox.showerror("開啟失敗", f"無法開啟檔案：\n{path}\n\n{e}")

    def _toggle_check(self, node):
        txt = self.file_tree.item(node, 'text')
        if txt.startswith(self.CHECK_ON):
            txt = self.CHECK_OFF + txt[len(self.CHECK_ON):]
        elif txt.startswith(self.CHECK_OFF):
            txt = self.CHECK_ON + txt[len(self.CHECK_OFF):]
        self.file_tree.item(node, text=txt)
        self._update_check_count()

    def _set_all_checks(self, checked):
        for node in self.node_to_lot:
            txt = self.file_tree.item(node, 'text')
            mark = self.CHECK_ON if checked else self.CHECK_OFF
            if txt.startswith(self.CHECK_ON) or txt.startswith(self.CHECK_OFF):
                txt = mark + txt[len(self.CHECK_ON):]
                self.file_tree.item(node, text=txt)
        self._update_check_count()

    def _get_checked_lot_ids(self):
        """回傳目前打勾的 lot_id 集合"""
        out = []
        for node, lot_id in self.node_to_lot.items():
            if self.file_tree.item(node, 'text').startswith(self.CHECK_ON):
                out.append(lot_id)
        return out

    def _update_check_count(self):
        """更新統計列的『已勾選』數字"""
        if not getattr(self, 'node_to_lot', None):
            return
        checked = len(self._get_checked_lot_ids())
        total = len(self.node_to_lot)
        base = f"PDF 檔案數：{len(self.pdf_files)}\n地號數量：{total}\n✅ 已勾選：{checked} / {total}"
        skipped = getattr(self.merger, 'skipped_files', []) if self.merger else []
        if skipped:
            base += f"\n跳過檔案：{len(skipped)}"
        self.stats_label.config(text=base)

    # ===== 執行中（掃描 / 處理）的控制：暫停 + 中斷 =====
    def _enter_running_mode(self):
        """切換成「⏸ 暫停 / ⏹ 中斷」控制列（取代開始處理按鈕）"""
        self.process_btn.pack_forget()
        self.running_ctrl.pack(fill=tk.X)
        self.pause_btn.config(text="⏸ 暫停", state=tk.NORMAL)
        self.stop_btn.config(text="⏹ 中斷", state=tk.NORMAL)

    def _exit_running_mode(self):
        """還原成「開始處理」按鈕"""
        self.running_ctrl.pack_forget()
        self.process_btn.pack(fill=tk.X)
        self.process_btn.config(state=tk.NORMAL)

    def _is_running(self):
        return self.scanning or self.processing

    def toggle_pause(self):
        """暫停 / 繼續（掃描或處理階段共用）"""
        if not self._is_running():
            return
        phase = "掃描" if self.scanning else "處理"
        if self.pause_event.is_set():
            self.pause_event.clear()  # 暫停
            self.pause_btn.config(text="▶ 繼續")
            self.status_label.config(text=f"已暫停（{phase}）")
            self.log(f"已暫停{phase}", "INFO")
        else:
            self.pause_event.set()     # 繼續
            self.pause_btn.config(text="⏸ 暫停")
            self.status_label.config(text=f"{phase}中...")
            self.log(f"繼續{phase}", "INFO")

    def abort_current(self):
        """中斷目前的動作（掃描或處理）"""
        if self.scanning:
            self.abort_scan = True
            self.pause_event.set()  # 若正暫停，解除以便跑到中斷檢查
            self.log("使用者要求中斷掃描...", "WARNING")
            self.stop_btn.config(state=tk.DISABLED, text="中斷中...")
        elif self.processing:
            if _BigBox.askyesno("確認中斷",
                                   "確定要中斷處理嗎？\n\n已處理的檔案會保留，但總覽檔案可能不完整。"):
                self.abort_processing = True
                self.pause_event.set()
                self.log("使用者要求中斷處理...", "WARNING")
                self.stop_btn.config(state=tk.DISABLED, text="中斷中...")

    def _on_escape(self, event=None):
        """執行中按 ESC → 跳出對話詢問：暫停/繼續、中斷、繼續執行"""
        if not self._is_running():
            return
        phase = "掃描" if self.scanning else "處理"
        paused = not self.pause_event.is_set()
        # 用簡單對話：是=暫停或繼續、否=中斷、取消=不動作
        if paused:
            msg = f"目前已暫停（{phase}）。\n\n是(Yes)＝繼續執行\n否(No)＝中斷\n取消＝維持暫停"
        else:
            msg = f"{phase}進行中。\n\n是(Yes)＝暫停\n否(No)＝中斷\n取消＝繼續執行"
        ans = _BigBox.askyesnocancel("執行控制", msg)
        if ans is None:
            return  # 取消：不動作
        if ans is True:
            self.toggle_pause()       # 暫停或繼續（依目前狀態翻轉）
        else:
            self.abort_current()      # 中斷

    def _display_skipped_files(self, skipped_files: list):
        """
        在 Treeview 中顯示被跳過的檔案

        Args:
            skipped_files: 跳過的檔案列表，每個元素包含 filename, reason, format_type
        """
        skipped_count = len(skipped_files)

        # 插入「跳過的檔案」節點
        skipped_node = self.file_tree.insert(
            '',
            tk.END,
            text=f"⚠️ 跳過的檔案（非電傳謄本文字格式）",
            values=('', f"{skipped_count} 個檔案"),
            open=False,
            tags=('skipped',)
        )

        # 設定跳過節點的樣式（灰色）
        self.file_tree.tag_configure('skipped', foreground='#888888')
        self.file_tree.tag_configure('skipped_file', foreground='#999999')

        # 插入跳過的檔案
        for skipped in skipped_files:
            # 根據格式類型顯示原因
            format_type = skipped.get('format_type', 'unknown')
            if format_type == 'electronic_transcript':
                reason_short = "電子謄本（非電傳）→ 請用電子謄本結構化"
            elif format_type in ('scanned_image', 'image'):
                reason_short = "圖片型PDF，略過讀取"
            else:
                reason_short = "無法處理"

            sfnode = self.file_tree.insert(
                skipped_node,
                tk.END,
                text=skipped['filename'][:60],
                values=(reason_short, '已跳過'),
                tags=('skipped_file',)
            )
            # 跳過的檔案也可雙擊用系統程式開啟
            sfp = skipped.get('file_path')
            if sfp:
                self.node_to_file[sfnode] = sfp

        # 記錄跳過的檔案到日誌
        self.log(f"⚠️ 有 {skipped_count} 個檔案無法處理（非電傳謄本格式）", "WARNING")
        for skipped in skipped_files:
            format_type = skipped.get('format_type', 'unknown')
            if format_type in ('scanned_image', 'image'):
                reason = "圖片型PDF，略過讀取"
            else:
                reason = skipped.get('reason', '未知原因')[:40]
            self.log(f"  - {skipped['filename']}: {reason}", "WARNING")

    def start_processing(self):
        """開始處理（只跑勾選的地號）。暫停/中斷改由執行中控制列（⏸/⏹）負責。"""
        if self.processing or self.scanning:
            return

        if not self.lot_groups:
            _BigBox.showwarning("警告", "請先選擇資料夾並掃描 PDF 檔案")
            return

        # 至少要勾選一種輸出格式、且至少一種範圍（由 main.py 啟動時 trans 回流檔仍會輸出，故放行）
        if not self.base_dir:
            if not (self.out_json.get() or self.out_txt.get() or self.out_xlsx.get()):
                _BigBox.showwarning("未選輸出格式", "請至少勾選一種輸出格式（JSON / TXT / Excel）。")
                return
            if not (self.out_individual.get() or self.out_summary.get()):
                _BigBox.showwarning("未選輸出範圍", "請至少勾選一種輸出範圍（個別地號檔 / 地段總覽檔）。")
                return

        # 只處理「已勾選」的地號
        checked_ids = self._get_checked_lot_ids()
        if not checked_ids:
            _BigBox.showwarning("沒有勾選地號", "目前沒有勾選任何地號。\n\n請在中間清單點選要處理的地號（☑），或按右側「全選」。")
            return
        self.lots_to_process = {lid: self.lot_groups[lid] for lid in checked_ids if lid in self.lot_groups}

        # 勾選的地號中若有缺基本分部（標示部 / 所有權部）→ 詢問是否仍要處理那些缺的
        incomplete = [(lid, self._lot_check_note(files)[0])
                      for lid, files in self.lots_to_process.items()
                      if not self._lot_check_note(files)[1]]
        if incomplete:
            preview = "\n".join(f"  • {lid}（{note.lstrip('⚠ ')}）" for lid, note in incomplete[:8])
            more = f"\n  …等共 {len(incomplete)} 個" if len(incomplete) > 8 else ""
            ans = _BigBox.askyesnocancel(
                "部分地號缺基本分部",
                f"勾選要處理的地號中，有 {len(incomplete)} 個缺少基本分部（標示部或所有權部）：\n\n"
                f"{preview}{more}\n\n"
                f"是(Yes)＝連同這些缺的一起處理\n"
                f"否(No)＝只處理完整的、略過這些缺的\n"
                f"取消＝先不處理（返回調整）")
            if ans is None:
                return
            if ans is False:
                for lid, _ in incomplete:
                    self.lots_to_process.pop(lid, None)
                if not self.lots_to_process:
                    _BigBox.showinfo("無可處理地號", "排除缺基本分部的地號後，已沒有可處理的地號。")
                    return

        pdf_count = sum(len(v) for v in self.lots_to_process.values())

        # 確認（顯示實際要處理的勾選數）
        result = _BigBox.askyesno(
            "確認",
            f"即將處理已勾選的 {len(self.lots_to_process)} 個地號"
            f"（共 {pdf_count} 個 PDF；未勾選的 {len(self.lot_groups) - len(self.lots_to_process)} 個地號略過）\n\n是否繼續？"
        )

        if not result:
            return

        # 在背景執行緒中處理
        self.processing = True
        self.abort_processing = False  # 重置中斷標誌
        self.pause_event.set()
        self._set_source_buttons_state(tk.DISABLED)
        self._enter_running_mode()
        self.progress_bar.set_color(ModernStyle.INFO)  # 處理=藍
        self.progress_bar['value'] = 0
        thread = threading.Thread(target=self.process_all_lots, daemon=True)
        thread.start()

    def process_all_lots(self):
        """處理所有地號（在背景執行緒）"""
        try:
            # 初始化處理用解析器（啟用OCR，用於地址識別）
            self.log("初始化 OCR 解析器...", "INFO")
            processing_parser = TelereportSimpleParser(enable_ocr=True)
            output_writer = TelereportOutputWriter()

            # 準備輸出目錄（方案 C：按地段分層）
            output_dir = self.output_path.get()

            # 生成時間戳（用於所有輸出檔案，包含時間避免覆蓋）
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

            # 用於追蹤已創建的地段目錄（支持多地段處理）
            segment_dirs = {}  # {segment_name: {segment_dir, json_dir, txt_dir, excel_dir, summary_dir}}

            # 只處理使用者勾選的地號（start_processing 已備好；保險起見預設全部）
            lots_to_process = getattr(self, 'lots_to_process', None) or self.lot_groups
            total = len(lots_to_process)
            success = 0
            failed = 0
            all_lots_data = {}  # 改為字典，按地段分組：{segment_name: [merged_result, ...]}

            # 處理每個地號（佔 90% 進度）
            for i, (lot_id, files) in enumerate(lots_to_process.items(), 1):
                # 暫停：若使用者按了暫停，卡在這裡等待「繼續」
                self.pause_event.wait()
                # 檢查是否要中斷
                if self.abort_processing:
                    self.log(f"處理已中斷（已完成 {i-1}/{total} 個地號）", "WARNING")
                    break

                try:
                    self.log(f"[{i}/{total}] 處理: {lot_id}", "INFO")
                    # 進度條：處理個別地號佔 90%
                    progress = (i / total) * 90
                    self.progress_bar['value'] = progress
                    self.progress_label.config(text=f"{i}/{total} ({int(progress)}%)")

                    # 合併處理（使用啟用OCR的解析器）
                    merged_result = self.merger.merge_lot_data(files, processing_parser)

                    # 提取當前地號的地段名稱（每個地號獨立提取）
                    segment_name = self._extract_segment_name(lot_id)

                    # 如果是新地段，創建對應的目錄結構
                    if segment_name not in segment_dirs:
                        segment_dir = os.path.join(output_dir, segment_name)
                        individual_dir = os.path.join(segment_dir, '個別地號')
                        summary_dir = os.path.join(segment_dir, '總覽')

                        json_dir = os.path.join(individual_dir, 'JSON')
                        txt_dir = os.path.join(individual_dir, 'TXT')
                        excel_dir = os.path.join(individual_dir, 'Excel')

                        # 創建目錄
                        for d in [json_dir, txt_dir, excel_dir, summary_dir]:
                            os.makedirs(d, exist_ok=True)

                        # 記錄目錄路徑
                        segment_dirs[segment_name] = {
                            'segment_dir': segment_dir,
                            'json_dir': json_dir,
                            'txt_dir': txt_dir,
                            'excel_dir': excel_dir,
                            'summary_dir': summary_dir
                        }

                        self.log(f"創建地段目錄: {segment_name}", "INFO")

                    # 取得當前地段的目錄路徑
                    dirs = segment_dirs[segment_name]
                    json_dir = dirs['json_dir']
                    txt_dir = dirs['txt_dir']
                    excel_dir = dirs['excel_dir']

                    # 提取地號（去除縣市、鄉鎮市區、地段代碼）
                    short_lot_id = self._extract_short_lot_id(lot_id)

                    # 1. 儲存 JSON（依「個別」與格式勾選）
                    if self.out_individual.get() and self.out_json.get():
                        json_filename = f"merged_{segment_name}-{short_lot_id}_{timestamp}.json"
                        json_file = os.path.join(json_dir, json_filename)
                        with open(json_file, 'w', encoding='utf-8') as f:
                            json.dump(merged_result, f, ensure_ascii=False, indent=2)

                    # 1b. 個別地號的 main.py 相容檔（trans_*.json）；給 main.py 的「合併版」改在總覽/全局總覽輸出
                    if self.out_individual.get() and self.out_json.get():
                        try:
                            trans_filename = f"trans_{segment_name}-{short_lot_id}_電傳_{timestamp}.json"
                            write_transcript_json(merged_result, os.path.join(json_dir, trans_filename))
                        except Exception as _te:
                            print(f"[警告] 輸出個別 trans JSON 失敗: {_te}", flush=True)

                    # 2. 儲存 TXT（依「個別」與格式勾選）
                    if self.out_individual.get() and self.out_txt.get():
                        txt_filename = f"report_{segment_name}-{short_lot_id}_{timestamp}.txt"
                        txt_file = os.path.join(txt_dir, txt_filename)
                        output_writer.write_txt(merged_result, txt_file)

                    # 3. 儲存 Excel（依「個別」與格式勾選）
                    if self.out_individual.get() and self.out_xlsx.get():
                        excel_filename = f"report_{segment_name}-{short_lot_id}_{timestamp}.xlsx"
                        excel_file = os.path.join(excel_dir, excel_filename)
                        output_writer.write_excel(merged_result, excel_file, lot_number=i)

                    # 收集資料用於總覽（按地段分組）
                    if segment_name not in all_lots_data:
                        all_lots_data[segment_name] = []
                    all_lots_data[segment_name].append(merged_result)

                    self.log(f"✅ {lot_id} → JSON/TXT/Excel", "SUCCESS")
                    success += 1

                except Exception as e:
                    self.log(f"❌ {lot_id} 處理失敗: {str(e)[:100]}", "ERROR")
                    failed += 1

            # 生成總覽檔案（佔 10% 進度）- 為每個地段分別生成（依「總覽」勾選）
            if all_lots_data and self.out_summary.get():
                self.log("", "INFO")
                self.log("生成總覽檔案...", "INFO")
                self.progress_bar['value'] = 90
                self.progress_label.config(text="生成總覽檔案... (90%)")

                # 為每個地段生成總覽檔案
                for segment_name, lots_data in all_lots_data.items():
                    try:
                        summary_dir = segment_dirs[segment_name]['summary_dir']

                        # 總覽 JSON（依勾選）
                        if self.out_json.get():
                            summary_json = os.path.join(summary_dir, f"all_lots_{segment_name}_{timestamp}.json")
                            with open(summary_json, 'w', encoding='utf-8') as f:
                                json.dump(lots_data, f, ensure_ascii=False, indent=2)
                            # 總覽的 main.py 相容版（trans 格式：本地段所有地號記錄合併成一份）
                            seg_trans = []
                            for _m in lots_data:
                                seg_trans.extend(to_transcript_records(_m))
                            seg_trans_path = os.path.join(summary_dir, f"trans_total_{segment_name}_{timestamp}.json")
                            with open(seg_trans_path, 'w', encoding='utf-8') as f:
                                json.dump(seg_trans, f, ensure_ascii=False, indent=2)

                        # 總覽 Excel（依勾選）
                        if self.out_xlsx.get():
                            summary_excel = os.path.join(summary_dir, f"all_lots_{segment_name}_{timestamp}.xlsx")
                            create_all_lots_summary_excel(lots_data, summary_excel)

                        # 總覽 TXT（依勾選；合併所有個別地號的完整內容）
                        if self.out_txt.get():
                          summary_txt = os.path.join(summary_dir, f"all_lots_{segment_name}_{timestamp}.txt")
                          with open(summary_txt, 'w', encoding='utf-8') as f:
                            f.write("=" * 80 + "\n")
                            f.write(f"地段總覽：{segment_name}\n")
                            f.write("=" * 80 + "\n")
                            f.write(f"處理時間：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                            f.write(f"總地號數：{len(lots_data)}\n")
                            f.write("=" * 80 + "\n\n\n")

                            # 為每個地號生成完整的 TXT 內容
                            for idx, lot_data in enumerate(lots_data, 1):
                                # 使用 output_writer 生成完整的單個地號內容
                                import tempfile
                                with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', delete=False, suffix='.txt') as tmp:
                                    temp_path = tmp.name

                                output_writer.write_txt(lot_data, temp_path)

                                # 讀取生成的內容並寫入總覽檔案
                                with open(temp_path, 'r', encoding='utf-8') as tmp_file:
                                    content = tmp_file.read()
                                    f.write(content)
                                    f.write("\n\n" + "=" * 80 + "\n")
                                    f.write(f"第 {idx} 筆結束，共 {len(lots_data)} 筆\n")
                                    f.write("=" * 80 + "\n\n\n")

                                # 刪除臨時檔案
                                os.remove(temp_path)

                        self.log(f"✅ {segment_name} 總覽檔案已生成", "SUCCESS")

                    except Exception as e:
                        self.log(f"⚠️ {segment_name} 總覽檔案生成失敗: {str(e)[:100]}", "ERROR")

                # 如果處理了多個地段，生成全局總覽
                if len(segment_dirs) > 1:
                    self.log("", "INFO")
                    self.log("生成全局總覽...", "INFO")
                    self.log(f"偵測到 {len(segment_dirs)} 個地段，正在生成跨地段全局總覽", "INFO")

                    try:
                        # 創建全局總覽資料夾
                        global_summary_dir = os.path.join(output_dir, "全局總覽")
                        os.makedirs(global_summary_dir, exist_ok=True)

                        # 生成全局總覽 JSON（依勾選）
                        if self.out_json.get():
                            global_json = os.path.join(global_summary_dir, f"global_summary_{timestamp}.json")
                            with open(global_json, 'w', encoding='utf-8') as f:
                                json.dump(all_lots_data, f, ensure_ascii=False, indent=2)
                            # 全局總覽的 main.py 相容版（trans 格式：跨地段所有地號記錄合併成一份）
                            global_trans = []
                            for _seg_lots in all_lots_data.values():
                                for _m in _seg_lots:
                                    global_trans.extend(to_transcript_records(_m))
                            global_trans_path = os.path.join(global_summary_dir, f"trans_global_{timestamp}.json")
                            with open(global_trans_path, 'w', encoding='utf-8') as f:
                                json.dump(global_trans, f, ensure_ascii=False, indent=2)

                        # 生成全局總覽 Excel（依勾選；包含「彙整」工作表）
                        if self.out_xlsx.get():
                            global_excel = os.path.join(global_summary_dir, f"global_summary_{timestamp}.xlsx")
                            create_global_summary_excel(all_lots_data, global_excel)

                        # 生成全局總覽 TXT（依勾選；合併所有地段的總覽）
                        if self.out_txt.get():
                          global_txt = os.path.join(global_summary_dir, f"global_summary_{timestamp}.txt")
                          with open(global_txt, 'w', encoding='utf-8') as f:
                            f.write("=" * 80 + "\n")
                            f.write("全局總覽 - 跨地段整合報告\n")
                            f.write("=" * 80 + "\n")
                            f.write(f"處理時間：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                            f.write(f"總地段數：{len(segment_dirs)}\n")
                            f.write(f"總地號數：{sum(len(lots) for lots in all_lots_data.values())}\n")
                            f.write("=" * 80 + "\n\n")

                            # 為每個地段生成摘要
                            for segment_name, lots_data in all_lots_data.items():
                                f.write("\n" + "=" * 80 + "\n")
                                f.write(f"地段：{segment_name}\n")
                                f.write("=" * 80 + "\n")
                                f.write(f"地號數量：{len(lots_data)}\n\n")

                                # 列出每個地號的基本資訊
                                for idx, lot_data in enumerate(lots_data, 1):
                                    basic_info = lot_data.get("基本資訊", {})
                                    title_section = lot_data.get("土地標示部", {})
                                    ownership_section = lot_data.get("土地所有權部", [])

                                    f.write(f"\n{idx}. {basic_info.get('地號建號', '')}\n")
                                    f.write(f"   面積：{title_section.get('面積', '')}\n")
                                    f.write(f"   公告土地現值：{title_section.get('公告土地現值', '')}\n")

                                    # 列出所有權人
                                    if ownership_section:
                                        primary_owner = ownership_section[0]
                                        f.write(f"   所有權人：{primary_owner.get('所有權人', '')}\n")
                                        f.write(f"   權利範圍：{primary_owner.get('權利範圍', '')}\n")

                                f.write("\n")

                        self.log(f"✅ 全局總覽已生成於: {global_summary_dir}", "SUCCESS")

                    except Exception as e:
                        self.log(f"⚠️ 全局總覽生成失敗: {str(e)}", "ERROR")
                        import traceback
                        self.log(f"錯誤詳情: {traceback.format_exc()}", "ERROR")

                self.progress_bar['value'] = 100
                self.progress_label.config(text="完成 (100%)")
            else:
                # 沒有資料時也要更新進度到 100%
                self.progress_bar['value'] = 100
                self.progress_label.config(text="完成 (100%)")

            # 完成或中斷
            self.log("", "INFO")
            self.log("=" * 50, "INFO")
            if self.abort_processing:
                self.log(f"處理已中斷！成功: {success}, 失敗: {failed}, 未處理: {total - success - failed}", "WARNING")
            else:
                self.log(f"處理完成！成功: {success}, 失敗: {failed}", "SUCCESS")

            # 統計總檔案數
            total_files = sum(len(lots) for lots in all_lots_data.values())

            # 顯示每個地段的結果
            if segment_dirs:
                self.log(f"處理了 {len(segment_dirs)} 個地段，共 {total_files} 個地號", "INFO")
                for seg_name, dirs in segment_dirs.items():
                    lot_count = len(all_lots_data.get(seg_name, []))
                    self.log(f"  {seg_name}: {lot_count} 個地號", "INFO")
                    self.log(f"    結果位置: {dirs['segment_dir']}", "INFO")

                # 記錄最後一個地段目錄，供「開啟輸出資料夾」功能使用
                self.last_segment_dir = list(segment_dirs.values())[-1]['segment_dir']

            # main.py 物件編輯回流：把全部處理的地號記錄合併成「一份」trans json 寫到 <base_dir>\output\
            # （即「全局總覽的 main.py 相容版」；main.py 載入最新 json 後於「選擇要載入的記錄」勾選）
            if self.base_dir and all_lots_data:
                try:
                    mainpy_output = os.path.join(self.base_dir, 'output')
                    os.makedirs(mainpy_output, exist_ok=True)
                    huiliu_records = []
                    for _seg_lots in all_lots_data.values():
                        for _m in _seg_lots:
                            huiliu_records.extend(to_transcript_records(_m))
                    huiliu_path = os.path.join(mainpy_output, f"trans_電傳_{timestamp}.json")
                    with open(huiliu_path, 'w', encoding='utf-8') as f:
                        json.dump(huiliu_records, f, ensure_ascii=False, indent=2)
                    self.log(f"已回流 {len(huiliu_records)} 筆謄本記錄給 main.py 物件編輯", "SUCCESS")
                    print(f"[回流] 合併版 trans JSON 已輸出至 main.py output（{len(huiliu_records)} 筆）", flush=True)
                except Exception as _te:
                    print(f"[警告] main.py 回流失敗: {_te}", flush=True)

            # 更新UI（在主執行緒）
            # 如果有多個地段，傳遞輸出根目錄；如果只有一個地段，傳遞該地段目錄
            if len(segment_dirs) > 1:
                result_dir = output_dir
            elif segment_dirs:
                result_dir = list(segment_dirs.values())[0]['segment_dir']
            else:
                result_dir = output_dir

            self.root.after(0, self.processing_completed, success, failed, result_dir, self.abort_processing)

        except Exception as e:
            self.log(f"處理過程發生錯誤: {str(e)}", "ERROR")
            import traceback
            traceback.print_exc()
            self.root.after(0, self.processing_completed, 0, len(self.lot_groups), None, False)

    def _extract_segment_name(self, lot_id: str) -> str:
        """
        從地號 ID 提取地段名稱

        範例：
        - "高雄市 鳥松區 2223華美段-0777-0000" → "華美段"
        - "華美段-0777-0000" → "華美段"
        """
        # 移除地號部分（-0777-0000）
        if '-' in lot_id:
            segment_part = lot_id.split('-')[0]
            # 提取地段名稱（最後一個空格或數字之後的部分）
            # 格式：高雄市 鳥松區 2223華美段 → 華美段
            import re
            match = re.search(r'\d+(.+?)$', segment_part)
            if match:
                return match.group(1).strip()
            else:
                # 沒有數字，直接取最後一段
                parts = segment_part.split()
                return parts[-1] if parts else "未知地段"
        return "未知地段"

    def _extract_short_lot_id(self, lot_id: str) -> str:
        """
        從完整地號 ID 提取簡短地號

        範例：
        - "高雄市 鳥松區 2223華美段-0777-0000" → "0777-0000"
        - "華美段-0777-0001" → "0777-0001"
        """
        if '-' in lot_id:
            parts = lot_id.split('-')
            if len(parts) >= 2:
                return '-'.join(parts[-2:])  # 取最後兩段
        return lot_id

    def processing_completed(self, success: int, failed: int, output_dir: str = None, aborted: bool = False):
        """處理完成（在主執行緒）"""
        self.processing = False
        self.abort_processing = False  # 重置中斷標誌
        self.pause_event.set()
        self._exit_running_mode()
        self._set_source_buttons_state(tk.NORMAL)
        self.process_btn.config(state=tk.NORMAL)
        self.progress_bar['value'] = 100

        if aborted:
            self.progress_label.config(text="已中斷")
            self.status_label.config(text=f"處理已中斷：成功 {success} 個，失敗 {failed} 個")
            title = "處理已中斷"
            msg = f"處理已被使用者中斷\n\n成功處理：{success} 個地號\n失敗：{failed} 個地號\n\n"
        else:
            self.progress_label.config(text="完成")
            self.status_label.config(text=f"處理完成：成功 {success} 個，失敗 {failed} 個")
            title = "處理完成"
            msg = f"成功處理：{success} 個地號\n失敗：{failed} 個地號\n\n"

        if output_dir:
            # 依實際勾選的格式顯示（不再寫死 JSON/TXT/Excel）
            fmts = []
            if self.out_json.get():
                fmts.append("JSON")
            if self.out_txt.get():
                fmts.append("TXT")
            if self.out_xlsx.get():
                fmts.append("Excel")
            fmt_str = "/".join(fmts) if fmts else "（未選格式）"
            msg += f"結果已儲存至：\n{output_dir}\n\n包含：\n"
            if self.out_individual.get():
                msg += f"  ✓ 個別地號（{fmt_str}）\n"
            if self.out_summary.get():
                msg += f"  ✓ 總覽檔案（{fmt_str}）\n"
            msg += "\n是否開啟輸出資料夾？"
            if _BigBox.askyesno(title, msg, default=False):  # 預設「否」
                self.open_output_folder()
        else:
            msg += "結果已儲存"
            _BigBox.showinfo(title, msg)

    def open_output_folder(self):
        """開啟輸出資料夾"""
        # 優先開啟最近建立的地段資料夾
        if self.last_segment_dir and os.path.exists(self.last_segment_dir):
            os.startfile(self.last_segment_dir)
        else:
            # 否則開啟預設輸出資料夾
            output_dir = self.output_path.get()
            if os.path.exists(output_dir):
                os.startfile(output_dir)
            else:
                _BigBox.showwarning("提示", "輸出資料夾尚未建立")


def enable_dpi_awareness():
    """啟用 Windows DPI 感知（必須在創建窗口前調用）"""
    try:
        from ctypes import windll
        # 設定 DPI 感知等級
        # PROCESS_PER_MONITOR_DPI_AWARE = 2
        windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            # 舊版 Windows 的備用方法
            from ctypes import windll
            windll.user32.SetProcessDPIAware()
        except Exception:
            # 如果都失敗就忽略（非 Windows 或不支援）
            pass


def main():
    """主程式"""
    # 解析 --base-dir（由 main.py 啟動時帶入，決定 trans_*.json 的回流位置）
    import argparse
    arg_parser = argparse.ArgumentParser(add_help=False)
    arg_parser.add_argument('--base-dir', dest='base_dir', default=None)
    arg_parser.add_argument('--source-dir', dest='source_dir', default=None)  # main.py 指定預設開啟的資料夾(0.謄本)
    args, _ = arg_parser.parse_known_args()

    # 在創建窗口前啟用 DPI 感知
    enable_dpi_awareness()

    root = tk.Tk()
    app = TelereportGUI(root, base_dir=args.base_dir)
    # 由 main.py 啟動時，視窗顯示後彈出「是否配合主程式」提示（會勾選 JSON+總覽，但不自動掃描）
    if args.base_dir:
        root.after(400, app.mainpy_startup_prompt)
    # 🔥 main.py 帶入 --source-dir（案件的 0.謄本）→ 預設開啟並自動掃描該資料夾
    if args.source_dir:
        root.after(700, lambda: app.apply_source_dir(args.source_dir))
    root.mainloop()


if __name__ == "__main__":
    main()
