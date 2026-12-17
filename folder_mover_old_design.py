"""
Folder Mover - 軽量・分割表示ファイラー (Python / Tkinter, 標準ライブラリのみ)

特徴
  - アイコン/サムネイル/メタデータの読み込みをしない = フォルダ移動が速い
  - 1〜4画面の分割表示 (ツールバーで切替)
  - お気に入りフォルダ (左サイドバー)
  - コピー / 移動: ドラッグ&ドロップ (Ctrl押しながらでコピー) または F5 / F6

操作
  Enter / ダブルクリック : 開く (フォルダ) / 既定アプリで開く (ファイル)
  Backspace              : 上のフォルダへ
  Alt+←  / Alt+→         : 戻る / 進む
  Ctrl+D                 : 現在のフォルダをお気に入りに追加
  F5 / F6                : 選択項目を「隣の画面」へコピー / 移動
  F2                     : 名前の変更
  F7                     : 新規フォルダ
  F9                     : 現在のフォルダをエクスプローラーで開く
  Ctrl+L                 : アドレスバーにフォーカス
  Tab                    : 次の画面へ
  Ctrl+A                 : 全選択
  Ctrl+,                 : 設定
"""
import faulthandler
import json
import os
import queue
import shutil
import string
import subprocess
import sys
import threading
import time
import tkinter as tk
import traceback
from tkinter import font as tkfont
from tkinter import messagebox, simpledialog, ttk

APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(APP_DIR, "folder_mover_config.json")
MAX_PANES = 4
DEFAULT_SETTINGS = {
    "show_hidden": False,     # 不可視ファイルを表示
    "font_size": 10,          # 文字の大きさ
    "view_mode": "details",   # "details"=エクスプローラー風 / "list"=リスト(名前のみ)
    "show_icons": True,       # 左側のアイコン
}
FILE_ATTRIBUTE_HIDDEN = 0x2

# 拡張子 → (種類グループ)
EXT_GROUPS = {
    "image": {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".tif", ".tiff", ".heic", ".svg", ".ico"},
    "video": {".mp4", ".mov", ".avi", ".mkv", ".wmv", ".webm", ".m4v"},
    "audio": {".mp3", ".wav", ".flac", ".aac", ".m4a", ".ogg", ".wma"},
    "pdf": {".pdf"},
    "doc": {".doc", ".docx", ".txt", ".md", ".rtf", ".odt", ".xls", ".xlsx", ".csv", ".ppt", ".pptx"},
    "archive": {".zip", ".rar", ".7z", ".tar", ".gz", ".bz2", ".xz", ".lzh"},
    "exe": {".exe", ".msi", ".bat", ".cmd", ".com", ".lnk", ".ps1"},
    "code": {".py", ".js", ".ts", ".html", ".css", ".json", ".xml", ".c", ".cpp", ".h", ".java", ".cs", ".go", ".rs", ".sh", ".yml", ".yaml", ".ini"},
}
GROUP_COLORS = {
    "image": "#2e9d4f", "video": "#7b4fc9", "audio": "#e07b1f", "pdf": "#d23c3c",
    "doc": "#2f6fd1", "archive": "#9a6b3c", "exe": "#4a4f57", "code": "#1a9aa0", "other": "#9aa0a6",
}


def file_group(name):
    ext = os.path.splitext(name)[1].lower()
    for g, exts in EXT_GROUPS.items():
        if ext in exts:
            return g
    return "other"


def type_label(name, is_dir):
    if is_dir:
        return "ファイル フォルダー"
    ext = os.path.splitext(name)[1]
    return f"{ext[1:].upper()} ファイル" if ext else "ファイル"


def is_hidden_entry(entry, st):
    attrs = getattr(st, "st_file_attributes", None)
    if attrs is not None:  # Windows: 隠し属性で判定
        return bool(attrs & FILE_ATTRIBUTE_HIDDEN)
    return entry.name.startswith(".")


def make_icons(size):
    """軽量な自前アイコン (OSからアイコンを読まないので速い)。"""
    s = max(12, size)
    pad = max(6, s // 2)   # アイコン右側の余白 (透明)
    w = s + pad
    icons = {}
    # フォルダ
    img = tk.PhotoImage(width=w, height=s)
    t = max(2, s // 6)
    img.put("#d9a400", to=(1, t, s // 2, t * 2))
    img.put("#f2c230", to=(1, t * 2 - 1, s - 1, s - 2))
    img.put("#d9a400", to=(1, s - 3, s - 1, s - 2))
    icons["dir"] = img
    # ファイル(グループごとに色帯)
    for g, color in GROUP_COLORS.items():
        img = tk.PhotoImage(width=w, height=s)
        l, r = s // 6, s - s // 6
        img.put("#8a8f96", to=(l, 0, r, s))
        img.put("#ffffff", to=(l + 1, 1, r - 1, s - 1))
        img.put(color, to=(l + 1, s - s // 3, r - 1, s - 1))
        icons[g] = img
    return icons
LOG_PATH = os.path.join(APP_DIR, "folder_mover_error.log")


def log_error(text):
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(time.strftime("[%Y-%m-%d %H:%M:%S] ") + text + "\n")
    except OSError:
        pass


def _excepthook(etype, value, tb):
    log_error("".join(traceback.format_exception(etype, value, tb)))


sys.excepthook = _excepthook
try:
    _fault_file = open(LOG_PATH, "a", encoding="utf-8")
    faulthandler.enable(_fault_file)  # アプリごと落ちた場合も記録
except OSError:
    pass


# ---------------------------------------------------------------- utilities
def fmt_size(n):
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024 or unit == "TB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024


def fmt_time(t):
    try:
        return time.strftime("%Y-%m-%d %H:%M", time.localtime(t))
    except (OSError, ValueError, OverflowError):
        return ""


def unique_path(dst):
    """既に存在する場合は 'name (1).ext' のように重複しない名前にする。"""
    if not os.path.exists(dst):
        return dst
    base, ext = os.path.splitext(dst)
    i = 1
    while True:
        cand = f"{base} ({i}){ext}"
        if not os.path.exists(cand):
            return cand
        i += 1


def open_in_explorer(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except OSError as e:
        messagebox.showerror("開けません", str(e))


def list_drives():
    if not sys.platform.startswith("win"):
        return ["/"]
    return [f"{c}:\\" for c in string.ascii_uppercase if os.path.exists(f"{c}:\\")]


# ---------------------------------------------------------------- one pane
class Pane(ttk.Frame):
    def __init__(self, master, app, start_path):
        super().__init__(master, borderwidth=2, relief="solid")
        self.app = app
        self.history = []
        self.hpos = -1
        self.path = ""
        self.sort_key = "name"
        self.sort_rev = False
        self._drag_items = None
        self._drag_started = False

        # --- address row
        top = ttk.Frame(self)
        top.pack(fill="x")
        ttk.Button(top, text="◀", width=3, command=self.back).pack(side="left")
        ttk.Button(top, text="▶", width=3, command=self.forward).pack(side="left")
        ttk.Button(top, text="▲", width=3, command=self.up).pack(side="left")
        self.addr = tk.StringVar()
        self.entry = ttk.Entry(top, textvariable=self.addr)
        self.entry.pack(side="left", fill="x", expand=True, padx=2)
        self.entry.bind("<Return>", lambda e: self.go(self.addr.get().strip().strip('"')))
        ttk.Button(top, text="★", width=3, command=lambda: app.add_favorite(self.path)).pack(side="left")

        # --- file list
        mid = ttk.Frame(self)
        mid.pack(fill="both", expand=True)
        cols = ("mtime", "type", "size")
        self.tree = ttk.Treeview(mid, columns=cols, show="tree headings", selectmode="extended")
        self.tree.heading("#0", text="名前", anchor="w", command=lambda: self.set_sort("name"))
        self.tree.heading("mtime", text="更新日時", anchor="w", command=lambda: self.set_sort("mtime"))
        self.tree.heading("type", text="種類", anchor="w", command=lambda: self.set_sort("type"))
        self.tree.heading("size", text="サイズ", anchor="e", command=lambda: self.set_sort("size"))
        self.tree.column("#0", width=260, anchor="w", stretch=True)
        self.tree.column("mtime", width=130, anchor="w", stretch=False)
        self.tree.column("type", width=110, anchor="w", stretch=False)
        self.tree.column("size", width=80, anchor="e", stretch=False)
        self.apply_view()
        self.tree.tag_configure("dir", foreground="#0b5cad")
        sb = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        self.status = tk.StringVar()
        ttk.Label(self, textvariable=self.status, anchor="w").pack(fill="x")

        # --- bindings
        t = self.tree
        t.bind("<Double-1>", self.on_double)
        t.bind("<Return>", self.on_open_selected)
        t.bind("<BackSpace>", lambda e: self.up())
        t.bind("<Alt-Left>", lambda e: self.back())
        t.bind("<Alt-Right>", lambda e: self.forward())
        t.bind("<Control-a>", self.select_all)
        t.bind("<Button-3>", self.on_context)
        t.bind("<ButtonPress-1>", self.on_press, add="+")
        t.bind("<B1-Motion>", self.on_motion)
        t.bind("<ButtonRelease-1>", self.on_release)
        for w in (t, self.entry, top):
            w.bind("<FocusIn>", lambda e: app.set_active(self), add="+")
        t.bind("<Button-1>", lambda e: app.set_active(self), add="+")

        self.go(start_path, push=True)

    # ------------------------------------------------ navigation
    def go(self, path, push=True):
        path = os.path.normpath(os.path.expanduser(path)) if path else self.path
        if not os.path.isdir(path):
            messagebox.showwarning("フォルダがありません", path)
            self.addr.set(self.path)
            return
        if push:
            self.history = self.history[: self.hpos + 1]
            if not self.history or self.history[-1] != path:
                self.history.append(path)
            self.hpos = len(self.history) - 1
        self.path = path
        self.addr.set(path)
        self.refresh()
        self.app.save_config()

    def back(self):
        if self.hpos > 0:
            self.hpos -= 1
            self.go(self.history[self.hpos], push=False)

    def forward(self):
        if self.hpos < len(self.history) - 1:
            self.hpos += 1
            self.go(self.history[self.hpos], push=False)

    def up(self):
        parent = os.path.dirname(self.path.rstrip("\\/"))
        if parent and parent != self.path:
            prev = os.path.basename(self.path)
            self.go(parent)
            self.select_name(prev)

    def set_sort(self, key):
        if self.sort_key == key:
            self.sort_rev = not self.sort_rev
        else:
            self.sort_key, self.sort_rev = key, False
        self.refresh()

    # ------------------------------------------------ listing (名前/サイズ/日時のみ)
    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        rows = []
        cfg = self.app.settings
        hidden_count = 0
        try:
            with os.scandir(self.path) as it:
                for e in it:
                    try:
                        is_dir = e.is_dir()
                        st = e.stat()
                        if not cfg["show_hidden"] and is_hidden_entry(e, st):
                            hidden_count += 1
                            continue
                        rows.append((e.name, is_dir, 0 if is_dir else st.st_size, st.st_mtime))
                    except OSError:
                        rows.append((e.name, False, 0, 0))
        except OSError as ex:
            self.status.set(f"読み込みエラー: {ex}")
            return

        k = self.sort_key
        keyf = {
            "name": lambda r: r[0].lower(),
            "size": lambda r: r[2],
            "mtime": lambda r: r[3],
            "type": lambda r: (os.path.splitext(r[0])[1].lower(), r[0].lower()),
        }[k]
        dirs = sorted((r for r in rows if r[1]), key=keyf, reverse=self.sort_rev)
        files = sorted((r for r in rows if not r[1]), key=keyf, reverse=self.sort_rev)
        icons = self.app.icons if cfg["show_icons"] else None
        for name, is_dir, size, mt in dirs + files:
            kw = {}
            if icons:
                kw["image"] = icons["dir"] if is_dir else icons[file_group(name)]
            self.tree.insert(
                "", "end", iid=name, text=name,
                values=(fmt_time(mt), type_label(name, is_dir), "" if is_dir else fmt_size(size)),
                tags=("dir",) if is_dir else (),
                **kw,
            )
        msg = f"{len(dirs)} フォルダ / {len(files)} ファイル"
        if hidden_count:
            msg += f"  (不可視 {hidden_count} 件を非表示)"
        self.status.set(msg)

    def apply_view(self):
        if self.app.settings["view_mode"] == "list":
            self.tree["displaycolumns"] = ()
            self.tree.column("#0", width=max(400, self.tree.winfo_width() - 4))
        else:
            self.tree["displaycolumns"] = ("mtime", "type", "size")
            self.tree.column("#0", width=260)

    def select_name(self, name):
        if self.tree.exists(name):
            self.tree.selection_set(name)
            self.tree.see(name)
            self.tree.focus(name)

    def select_all(self, _e=None):
        self.tree.selection_set(self.tree.get_children())
        return "break"

    def selected_paths(self):
        return [os.path.join(self.path, iid) for iid in self.tree.selection()]

    # ------------------------------------------------ open
    def on_double(self, e):
        if self.tree.identify_region(e.x, e.y) not in ("cell", "tree"):
            return
        self.on_open_selected()

    def on_open_selected(self, _e=None):
        sel = self.selected_paths()
        if not sel:
            return
        p = sel[0]
        if os.path.isdir(p):
            self.go(p)
        else:
            open_in_explorer(p)

    # ------------------------------------------------ context menu
    def on_context(self, e):
        row = self.tree.identify_row(e.y)
        if row and row not in self.tree.selection():
            self.tree.selection_set(row)
        self.app.set_active(self)
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="開く", command=self.on_open_selected)
        m.add_command(label="他の画面へコピー (F5)", command=lambda: self.app.transfer(self, copy=True))
        m.add_command(label="他の画面へ移動 (F6)", command=lambda: self.app.transfer(self, copy=False))
        m.add_separator()
        m.add_command(label="名前の変更 (F2)", command=self.rename)
        m.add_command(label="新規フォルダ (F7)", command=self.new_folder)
        m.add_command(label="お気に入りに追加 (選択がフォルダならそれを)", command=self.fav_selected)
        m.add_command(label="エクスプローラーで開く (F9)", command=lambda: open_in_explorer(self.path))
        m.tk_popup(e.x_root, e.y_root)

    def fav_selected(self):
        sel = self.selected_paths()
        target = sel[0] if sel and os.path.isdir(sel[0]) else self.path
        self.app.add_favorite(target)

    def rename(self):
        sel = self.selected_paths()
        if len(sel) != 1:
            return
        old = sel[0]
        new = simpledialog.askstring("名前の変更", "新しい名前:", initialvalue=os.path.basename(old), parent=self)
        if new and new != os.path.basename(old):
            try:
                os.rename(old, os.path.join(self.path, new))
            except OSError as ex:
                messagebox.showerror("失敗", str(ex))
            self.refresh()
            self.select_name(new)

    def new_folder(self):
        name = simpledialog.askstring("新規フォルダ", "フォルダ名:", parent=self)
        if name:
            try:
                os.makedirs(os.path.join(self.path, name), exist_ok=False)
            except OSError as ex:
                messagebox.showerror("失敗", str(ex))
            self.refresh()
            self.select_name(name)

    # ------------------------------------------------ drag & drop
    def on_press(self, e):
        row = self.tree.identify_row(e.y)
        self._drag_items = None
        self._drag_started = False
        if row and self.tree.identify_region(e.x, e.y) in ("cell", "tree"):
            # 既に選択済みの行を押したときは選択を保ったままドラッグ可能にする
            if row in self.tree.selection():
                self._drag_items = self.selected_paths()
                return "break" if len(self.tree.selection()) > 1 else None
            self._drag_items = [os.path.join(self.path, row)]

    def on_motion(self, e):
        if self._drag_items:
            self._drag_started = True
            self.tree.configure(cursor="hand2")

    def on_release(self, e):
        self.tree.configure(cursor="")
        items, started = self._drag_items, self._drag_started
        self._drag_items = None
        self._drag_started = False
        if not items or not started:
            return
        w = self.winfo_containing(e.x_root, e.y_root)
        target_pane = self.app.pane_of_widget(w)
        copy = bool(e.state & 0x0004)  # Ctrl
        if target_pane is not None and target_pane is not self:
            # ドロップ先ペイン内のフォルダ上ならその中へ、それ以外はペインの現在フォルダへ
            dest = target_pane.path
            try:
                y = e.y_root - target_pane.tree.winfo_rooty()
                row = target_pane.tree.identify_row(y)
                if row and os.path.isdir(os.path.join(target_pane.path, row)):
                    dest = os.path.join(target_pane.path, row)
            except tk.TclError:
                pass
            self.app.run_transfer(items, dest, copy, [self, target_pane])
        elif target_pane is None and self.app.is_favorites_widget(w):
            # お気に入りの上にドロップ → そのフォルダへ転送
            dest = self.app.favorite_at(e.x_root, e.y_root)
            if dest:
                self.app.run_transfer(items, dest, copy, [self])
        elif target_pane is self:
            row = self.tree.identify_row(e.y_root - self.tree.winfo_rooty())
            if row:
                d = os.path.join(self.path, row)
                if os.path.isdir(d) and d not in items:
                    self.app.run_transfer(items, d, copy, [self])


# ---------------------------------------------------------------- main app
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Folder Mover")
        self.geometry("1280x760")
        self.panes = []
        self.active = None
        self.favorites = []
        cfg = self.load_config()
        self.favorites = [p for p in cfg.get("favorites", []) if isinstance(p, str)]
        self.n_panes = min(max(int(cfg.get("panes", 2)), 1), MAX_PANES)
        self.start_paths = cfg.get("paths", [])
        self.settings = dict(DEFAULT_SETTINGS)
        self.settings.update({k: v for k, v in cfg.get("settings", {}).items() if k in DEFAULT_SETTINGS})
        self.style = ttk.Style(self)
        self.icons = {}
        self.apply_appearance()

        self.build_ui()
        self.apply_layout(self.n_panes)
        self.bind_all("<F5>", lambda e: self.transfer(self.active, copy=True))
        self.bind_all("<F6>", lambda e: self.transfer(self.active, copy=False))
        self.bind_all("<F2>", lambda e: self.active and self.active.rename())
        self.bind_all("<F7>", lambda e: self.active and self.active.new_folder())
        self.bind_all("<F9>", lambda e: self.active and open_in_explorer(self.active.path))
        self.bind_all("<Control-d>", lambda e: self.active and self.add_favorite(self.active.path))
        self.bind_all("<Control-l>", lambda e: self.active and self.active.entry.focus_set())
        self.bind_all("<Tab>", self.next_pane)
        self.bind_all("<Control-comma>", lambda e: self.open_settings())
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self._jobs = queue.Queue()
        self.after(100, self._poll_jobs)

    def report_callback_exception(self, etype, value, tb):
        detail = "".join(traceback.format_exception(etype, value, tb))
        log_error(detail)
        messagebox.showerror("エラー", f"{value}\n\n詳細は folder_mover_error.log に記録しました。")

    def _poll_jobs(self):
        # 裏側の処理の完了通知はここ(画面側のスレッド)で受け取る
        try:
            while True:
                fn = self._jobs.get_nowait()
                fn()
        except queue.Empty:
            pass
        self.after(100, self._poll_jobs)

    # ------------------------------------------------ config
    def load_config(self):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                return json.load(f)
        except (OSError, ValueError):
            return {}

    def save_config(self):
        try:
            data = {
                "favorites": self.favorites,
                "panes": self.n_panes,
                "paths": [p.path for p in self.panes],
                "settings": self.settings,
            }
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except OSError:
            pass

    # ------------------------------------------------ UI
    def build_ui(self):
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=4, pady=3)
        ttk.Label(bar, text="分割:").pack(side="left")
        self.split_var = tk.IntVar(value=self.n_panes)
        for n in range(1, MAX_PANES + 1):
            ttk.Radiobutton(bar, text=f"{n}画面", value=n, variable=self.split_var,
                            command=lambda: self.apply_layout(self.split_var.get())).pack(side="left", padx=2)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(bar, text="コピー F5", command=lambda: self.transfer(self.active, True)).pack(side="left", padx=2)
        ttk.Button(bar, text="移動 F6", command=lambda: self.transfer(self.active, False)).pack(side="left", padx=2)
        ttk.Button(bar, text="新規フォルダ F7", command=lambda: self.active and self.active.new_folder()).pack(side="left", padx=2)
        ttk.Button(bar, text="⚙ 設定", command=self.open_settings).pack(side="left", padx=(12, 2))
        self.msg = tk.StringVar(value="ドラッグ&ドロップで移動 / Ctrlを押しながらでコピー")
        ttk.Label(bar, textvariable=self.msg, foreground="#555").pack(side="right")

        body = ttk.PanedWindow(self, orient="horizontal")
        body.pack(fill="both", expand=True)

        # favorites sidebar
        side = ttk.Frame(body, width=190)
        body.add(side, weight=0)
        ttk.Label(side, text="ドライブ").pack(anchor="w", padx=4)
        drv = ttk.Frame(side)
        drv.pack(fill="x", padx=4)
        for i, d in enumerate(list_drives()):
            ttk.Button(drv, text=d.rstrip("\\"), width=4,
                       command=lambda d=d: self.open_in_active(d)).grid(row=i // 4, column=i % 4, padx=1, pady=1)
        ttk.Label(side, text="★ お気に入り (ダブルクリックで開く)").pack(anchor="w", padx=4, pady=(8, 0))
        self.fav_list = tk.Listbox(side, activestyle="none", exportselection=False)
        self.fav_list.pack(fill="both", expand=True, padx=4, pady=2)
        self.fav_list.bind("<Double-1>", self.on_fav_open)
        self.fav_list.bind("<Return>", self.on_fav_open)
        self.fav_list.bind("<Button-3>", self.on_fav_context)
        self.fav_list.bind("<Delete>", lambda e: self.remove_favorite())
        fb = ttk.Frame(side)
        fb.pack(fill="x", padx=4, pady=3)
        ttk.Button(fb, text="＋追加", command=lambda: self.active and self.add_favorite(self.active.path)).pack(side="left")
        ttk.Button(fb, text="－削除", command=self.remove_favorite).pack(side="left", padx=3)
        ttk.Button(fb, text="↑", width=2, command=lambda: self.move_fav(-1)).pack(side="left")
        ttk.Button(fb, text="↓", width=2, command=lambda: self.move_fav(1)).pack(side="left")

        # pane area
        self.area = ttk.Frame(body)
        body.add(self.area, weight=1)
        self.refresh_fav_list()

    def apply_layout(self, n):
        n = min(max(n, 1), MAX_PANES)
        self.n_panes = n
        self.split_var.set(n)
        old_paths = [p.path for p in self.panes] or list(self.start_paths)
        for p in self.panes:
            p.destroy()
        self.panes = []
        for w in self.area.winfo_children():
            w.destroy()
        home = os.path.expanduser("~")
        cols = n if n <= 3 else 2
        rows = 1 if n <= 3 else 2
        for c in range(cols):
            self.area.columnconfigure(c, weight=1, uniform="c")
        for r in range(rows):
            self.area.rowconfigure(r, weight=1, uniform="r")
        for i in range(n):
            start = old_paths[i] if i < len(old_paths) and os.path.isdir(old_paths[i]) else home
            pane = Pane(self.area, self, start)
            pane.grid(row=i // cols, column=i % cols, sticky="nsew", padx=1, pady=1)
            self.panes.append(pane)
        self.set_active(self.panes[0])
        self.save_config()

    def set_active(self, pane):
        self.active = pane
        for p in self.panes:
            p.configure(relief="solid", borderwidth=2)
            try:
                p.configure(style="TFrame")
            except tk.TclError:
                pass
        # アクティブなペインを太枠で示す
        for p in self.panes:
            p.configure(borderwidth=4 if p is pane else 1)

    def next_pane(self, e):
        if not self.panes or not self.active:
            return
        if isinstance(e.widget, (tk.Entry, ttk.Entry)):
            return
        i = (self.panes.index(self.active) + 1) % len(self.panes)
        self.set_active(self.panes[i])
        self.panes[i].tree.focus_set()
        return "break"

    def pane_of_widget(self, w):
        while w is not None:
            if isinstance(w, Pane):
                return w
            w = getattr(w, "master", None)
        return None

    def is_favorites_widget(self, w):
        return w is self.fav_list

    def favorite_at(self, x_root, y_root):
        y = y_root - self.fav_list.winfo_rooty()
        i = self.fav_list.nearest(y)
        if 0 <= i < len(self.favorites):
            return self.favorites[i]
        return None

    # ------------------------------------------------ favorites
    def refresh_fav_list(self):
        self.fav_list.delete(0, "end")
        for p in self.favorites:
            name = os.path.basename(p.rstrip("\\/")) or p
            self.fav_list.insert("end", f"{name}   ({p})")

    def add_favorite(self, path):
        if path and os.path.isdir(path) and path not in self.favorites:
            self.favorites.append(path)
            self.refresh_fav_list()
            self.save_config()
            self.msg.set(f"お気に入りに追加: {path}")

    def remove_favorite(self):
        sel = self.fav_list.curselection()
        if sel:
            del self.favorites[sel[0]]
            self.refresh_fav_list()
            self.save_config()

    def move_fav(self, d):
        sel = self.fav_list.curselection()
        if not sel:
            return
        i, j = sel[0], sel[0] + d
        if 0 <= j < len(self.favorites):
            self.favorites[i], self.favorites[j] = self.favorites[j], self.favorites[i]
            self.refresh_fav_list()
            self.fav_list.selection_set(j)
            self.save_config()

    def on_fav_open(self, _e=None):
        sel = self.fav_list.curselection()
        if sel:
            self.open_in_active(self.favorites[sel[0]])

    def on_fav_context(self, e):
        i = self.fav_list.nearest(e.y)
        if i < 0:
            return
        self.fav_list.selection_clear(0, "end")
        self.fav_list.selection_set(i)
        m = tk.Menu(self, tearoff=0)
        for n, p in enumerate(self.panes, 1):
            m.add_command(label=f"画面{n}で開く", command=lambda p=p, i=i: p.go(self.favorites[i]))
        m.add_separator()
        m.add_command(label="お気に入りから削除", command=self.remove_favorite)
        m.tk_popup(e.x_root, e.y_root)

    def open_in_active(self, path):
        if self.active:
            self.active.go(path)
            self.active.tree.focus_set()

    # ------------------------------------------------ copy / move
    def transfer(self, src_pane, copy):
        if not src_pane or len(self.panes) < 2:
            messagebox.showinfo("画面が1つです", "コピー/移動先として使う画面を増やしてください (2画面以上)。")
            return
        items = src_pane.selected_paths()
        if not items:
            return
        i = (self.panes.index(src_pane) + 1) % len(self.panes)
        dst = self.panes[i]
        self.run_transfer(items, dst.path, copy, [src_pane, dst])

    def run_transfer(self, items, dest_dir, copy, panes_to_refresh):
        items = [p for p in items if os.path.exists(p)]
        if not items:
            return
        verb = "コピー" if copy else "移動"
        # 自分自身/子孫への移動を防ぐ
        for p in items:
            ap, ad = os.path.abspath(p), os.path.abspath(dest_dir)
            if os.path.isdir(p) and (ad == ap or ad.startswith(ap + os.sep)):
                messagebox.showwarning("できません", f"フォルダ自身の中へは{verb}できません:\n{p}")
                return
            if os.path.dirname(ap) == ad and not copy:
                return  # 同じ場所への移動は何もしない
        if len(items) > 20 or (not copy and len(items) > 1):
            if not messagebox.askyesno(f"{verb}の確認", f"{len(items)} 件を\n{dest_dir}\nへ{verb}しますか？"):
                return
        self.msg.set(f"{verb}中...")
        errors = []

        def work():
            for src in items:
                dst = unique_path(os.path.join(dest_dir, os.path.basename(src)))
                try:
                    if copy:
                        if os.path.isdir(src):
                            shutil.copytree(src, dst)
                        else:
                            shutil.copy2(src, dst)
                    else:
                        shutil.move(src, dst)
                except Exception as ex:  # noqa: BLE001
                    errors.append(f"{os.path.basename(src)}: {ex}")
                    log_error(traceback.format_exc())
            self._jobs.put(done)

        def done():
            for p in panes_to_refresh:
                try:
                    p.refresh()
                except tk.TclError:
                    pass
            if errors:
                self.msg.set(f"{verb}: 一部失敗")
                messagebox.showerror("エラー", "\n".join(errors[:10]))
            else:
                self.msg.set(f"{len(items)} 件を{verb}しました → {dest_dir}")

        threading.Thread(target=work, daemon=True).start()

    # ------------------------------------------------ appearance / settings
    def apply_appearance(self):
        size = int(self.settings["font_size"])
        for name in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont", "TkFixedFont"):
            try:
                tkfont.nametofont(name).configure(size=size)
            except tk.TclError:
                pass
        f = tkfont.nametofont("TkDefaultFont")
        line = f.metrics("linespace")
        icon_px = max(16, int(line * 1.05))
        self.style.configure("Treeview", font=f, rowheight=max(line, icon_px) + 6)
        self.style.configure("Treeview.Heading", font=tkfont.nametofont("TkHeadingFont"))
        self.icons = make_icons(icon_px)
        if hasattr(self, "fav_list"):
            self.fav_list.configure(font=f)

    def apply_settings(self, new):
        self.settings.update(new)
        self.apply_appearance()
        for p in self.panes:
            p.apply_view()
            p.refresh()
        self.save_config()

    def open_settings(self):
        if getattr(self, "_settings_win", None) and self._settings_win.winfo_exists():
            self._settings_win.lift()
            return
        win = tk.Toplevel(self)
        self._settings_win = win
        win.title("設定")
        win.transient(self)
        win.resizable(False, False)
        frm = ttk.Frame(win, padding=14)
        frm.pack(fill="both", expand=True)

        v_hidden = tk.BooleanVar(value=self.settings["show_hidden"])
        v_size = tk.IntVar(value=self.settings["font_size"])
        v_view = tk.StringVar(value=self.settings["view_mode"])
        v_icons = tk.BooleanVar(value=self.settings["show_icons"])

        r = 0
        ttk.Label(frm, text="表示", font=("", self.settings["font_size"], "bold")).grid(row=r, column=0, sticky="w")
        r += 1
        ttk.Checkbutton(frm, text="不可視ファイル (隠しファイル) を表示する", variable=v_hidden).grid(
            row=r, column=0, columnspan=3, sticky="w", pady=2)
        r += 1
        ttk.Checkbutton(frm, text="ファイル左側のアイコンを表示する", variable=v_icons).grid(
            row=r, column=0, columnspan=3, sticky="w", pady=2)
        r += 1
        ttk.Separator(frm).grid(row=r, column=0, columnspan=3, sticky="ew", pady=8)
        r += 1
        ttk.Label(frm, text="文字の大きさ").grid(row=r, column=0, sticky="w")
        size_lbl = ttk.Label(frm, width=4)
        scale = ttk.Scale(frm, from_=8, to=24, orient="horizontal", length=200,
                          command=lambda v: (v_size.set(int(float(v))), size_lbl.configure(text=f"{v_size.get()} pt")))
        scale.set(v_size.get())
        scale.grid(row=r, column=1, sticky="w", padx=6)
        size_lbl.configure(text=f"{v_size.get()} pt")
        size_lbl.grid(row=r, column=2, sticky="w")
        r += 1
        ttk.Separator(frm).grid(row=r, column=0, columnspan=3, sticky="ew", pady=8)
        r += 1
        ttk.Label(frm, text="リストの並べ方").grid(row=r, column=0, sticky="nw")
        vf = ttk.Frame(frm)
        vf.grid(row=r, column=1, columnspan=2, sticky="w", padx=6)
        ttk.Radiobutton(vf, text="エクスプローラー風 (名前・更新日時・種類・サイズ)", value="details",
                        variable=v_view).pack(anchor="w")
        ttk.Radiobutton(vf, text="リスト (名前のみ)", value="list", variable=v_view).pack(anchor="w")
        r += 1

        def collect():
            return {"show_hidden": v_hidden.get(), "font_size": v_size.get(),
                    "view_mode": v_view.get(), "show_icons": v_icons.get()}

        def reset():
            v_hidden.set(DEFAULT_SETTINGS["show_hidden"])
            v_icons.set(DEFAULT_SETTINGS["show_icons"])
            v_view.set(DEFAULT_SETTINGS["view_mode"])
            scale.set(DEFAULT_SETTINGS["font_size"])

        btns = ttk.Frame(frm)
        btns.grid(row=r, column=0, columnspan=3, sticky="e", pady=(14, 0))
        ttk.Button(btns, text="初期値に戻す", command=reset).pack(side="left", padx=(0, 20))
        ttk.Button(btns, text="OK", command=lambda: (self.apply_settings(collect()), win.destroy())).pack(side="left", padx=2)
        ttk.Button(btns, text="適用", command=lambda: self.apply_settings(collect())).pack(side="left", padx=2)
        ttk.Button(btns, text="キャンセル", command=win.destroy).pack(side="left", padx=2)
        win.bind("<Escape>", lambda e: win.destroy())

    def on_close(self):
        self.save_config()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
