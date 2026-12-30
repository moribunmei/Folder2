"""
Folder2 - 軽量・分割表示ファイラー (Python / Tkinter, 標準ライブラリのみ)

特徴
  - OSのアイコン/サムネイル/メタデータを読み込まない = フォルダ移動が速い
  - タイル表示では画像のプレビューを裏で読み込み (Pillow があれば JPEG 等も対応)
  - 1〜4画面の分割表示 (ツールバーで切替)
  - お気に入りフォルダ (左サイドバー)
  - コピー / 移動: ドラッグ&ドロップ (Ctrl押しながらでコピー) または F6 / Ctrl+F6
  - フォルダの中身が変わると自動で一覧に反映 (設定で切替)

操作
  Enter / ダブルクリック : 開く (フォルダ) / 既定アプリで開く (ファイル)
  Backspace              : 上のフォルダへ
  Alt+←  / Alt+→         : 戻る / 進む
  Ctrl+D                 : 現在のフォルダをお気に入りに追加
  F5 / Ctrl+R            : 最新の情報に更新
  F6 / Ctrl+F6           : 選択項目を「隣の画面」へ移動 / コピー
  F2                     : 名前の変更
  F7                     : 新規フォルダ
  F9                     : 現在のフォルダをエクスプローラーで開く
  Ctrl+L                 : アドレスバーにフォーカス
  Tab                    : 次の画面へ
  Ctrl+A                 : 全選択
  Ctrl+,                 : 設定
  (表示の切替 リスト/タイル は上部のボタン)
"""
import faulthandler
import hashlib
import json
import math
import os
import queue
import shutil
import string
import subprocess
import sys
import threading
import time


def _relaunch_without_console():
    """folder2.py をダブルクリックして python.exe (黒い画面つき) で起動されたら、
    黒い画面の出ない pythonw.exe で起動し直す。成功したら True。
    黒い画面のまま使いたいとき (エラーを見たいときなど) は --console を付けて起動する。"""
    if os.name != "nt" or getattr(sys, "frozen", False) or "--console" in sys.argv:
        return False
    if os.path.basename(sys.executable).lower() != "python.exe":
        return False
    try:
        import ctypes
        if not ctypes.windll.kernel32.GetConsoleWindow():
            return False
    except Exception:  # noqa: BLE001
        return False
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if not os.path.isfile(pyw):
        return False
    try:
        DETACHED_PROCESS, CREATE_NEW_PROCESS_GROUP = 0x00000008, 0x00000200
        subprocess.Popen([pyw, os.path.abspath(__file__)] + sys.argv[1:],
                         cwd=os.path.dirname(os.path.abspath(__file__)),
                         creationflags=DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP, close_fds=True)
    except OSError:
        return False
    return True


if __name__ == "__main__" and _relaunch_without_console():
    sys.exit(0)

import tkinter as tk  # noqa: E402
import traceback  # noqa: E402
from collections import OrderedDict, deque  # noqa: E402
from tkinter import font as tkfont  # noqa: E402
from tkinter import filedialog, messagebox, simpledialog, ttk  # noqa: E402

# ---- アプリの外 (チャット・メール等) へのドラッグ用 (任意: pywin32 が必要。Windows のみ)
OLE_DRAG = False
if sys.platform.startswith("win"):
    try:
        import struct

        import pythoncom
        import win32clipboard
        import win32con
        import winerror
        from win32com.server.exception import COMException
        from win32com.server.util import NewEnum, wrap
        OLE_DRAG = hasattr(pythoncom, "DoDragDrop") and hasattr(pythoncom, "IID_IDropSource")
    except Exception:  # noqa: BLE001
        OLE_DRAG = False

if OLE_DRAG:
    DROPEFFECT_COPY = 1
    _CF_PREFERRED_EFFECT = win32clipboard.RegisterClipboardFormat("Preferred DropEffect")

    class FileDataObject:
        """ドラッグで渡す「ファイルの一覧」(CF_HDROP)。エクスプローラーでファイルをつかんだときと同じ形式。"""
        _com_interfaces_ = [pythoncom.IID_IDataObject]
        _public_methods_ = ["GetData", "GetDataHere", "QueryGetData", "GetCanonicalFormatEtc", "SetData",
                            "EnumFormatEtc", "DAdvise", "DUnadvise", "EnumDAdvise"]

        def __init__(self, paths):
            files = "\0".join(os.path.abspath(p) for p in paths) + "\0\0"
            # DROPFILES 構造体: pFiles=20, pt=(0,0), fNC=0, fWide=1 (UTF-16)
            self.hdrop = struct.pack("<Iiiii", 20, 0, 0, 0, 1) + files.encode("utf-16-le")
            self.effect = struct.pack("<I", DROPEFFECT_COPY)   # 「コピー」として渡す
            self.formats = [
                (win32con.CF_HDROP, None, pythoncom.DVASPECT_CONTENT, -1, pythoncom.TYMED_HGLOBAL),
                (_CF_PREFERRED_EFFECT, None, pythoncom.DVASPECT_CONTENT, -1, pythoncom.TYMED_HGLOBAL),
            ]

        def _payload(self, fe):
            cf, _target, aspect, _index, tymed = fe
            if not (aspect & pythoncom.DVASPECT_CONTENT):
                raise COMException(hresult=winerror.DV_E_DVASPECT)
            if not (tymed & pythoncom.TYMED_HGLOBAL):
                raise COMException(hresult=winerror.DV_E_TYMED)
            if cf == win32con.CF_HDROP:
                return self.hdrop
            if cf == _CF_PREFERRED_EFFECT:
                return self.effect
            raise COMException(hresult=winerror.DV_E_FORMATETC)

        def _query_interface_(self, iid):
            if iid == pythoncom.IID_IEnumFORMATETC:
                return NewEnum(self.formats, iid=iid)

        def GetData(self, fe):
            stg = pythoncom.STGMEDIUM()
            stg.set(pythoncom.TYMED_HGLOBAL, self._payload(fe))
            return stg

        def GetDataHere(self, fe):
            raise COMException(hresult=winerror.E_NOTIMPL)

        def QueryGetData(self, fe):
            self._payload(fe)
            return None

        def GetCanonicalFormatEtc(self, fe):
            raise COMException(hresult=winerror.DATA_S_SAMEFORMATETC)

        def SetData(self, *args):
            raise COMException(hresult=winerror.E_NOTIMPL)

        def EnumFormatEtc(self, direction):
            if direction != pythoncom.DATADIR_GET:
                raise COMException(hresult=winerror.E_NOTIMPL)
            return NewEnum(self.formats, iid=pythoncom.IID_IEnumFORMATETC)

        def DAdvise(self, *args):
            raise COMException(hresult=winerror.OLE_E_ADVISENOTSUPPORTED)

        def DUnadvise(self, *args):
            raise COMException(hresult=winerror.OLE_E_ADVISENOTSUPPORTED)

        def EnumDAdvise(self, *args):
            raise COMException(hresult=winerror.OLE_E_ADVISENOTSUPPORTED)

    class FileDropSource:
        """ドラッグ元。Esc で中止、マウスのボタンを離したらドロップ。"""
        _com_interfaces_ = [pythoncom.IID_IDropSource]
        _public_methods_ = ["QueryContinueDrag", "GiveFeedback"]

        def QueryContinueDrag(self, escape_pressed, key_state):
            if escape_pressed:
                return winerror.DRAGDROP_S_CANCEL
            if not (key_state & win32con.MK_LBUTTON):
                return winerror.DRAGDROP_S_DROP
            return winerror.S_OK

        def GiveFeedback(self, effect):
            return winerror.DRAGDROP_S_USEDEFAULTCURSORS

if OLE_DRAG:
    DROPEFFECT_NONE, DROPEFFECT_MOVE = 0, 2
    MK_CONTROL = 0x0008

    def parse_hdrop(raw):
        """CF_HDROP (DROPFILES 構造体 + ファイル名の並び) からパスの一覧を取り出す。"""
        try:
            p_files, _x, _y, _nc, wide = struct.unpack_from("<Iiiii", raw)
            body = bytes(raw[p_files:])
            text = body.decode("utf-16-le", errors="ignore") if wide else body.decode("mbcs", errors="ignore")
        except Exception:  # noqa: BLE001
            return []
        out = []
        for part in text.split("\0"):
            if not part:
                break
            out.append(os.path.normpath(part))
        return out

    class FileDropTarget:
        """エクスプローラーなどから、このアプリへのドロップを受け取る。"""
        _com_interfaces_ = [pythoncom.IID_IDropTarget]
        _public_methods_ = ["DragEnter", "DragOver", "DragLeave", "Drop"]

        def __init__(self, app):
            self.app = app
            self.paths = []

        def _read(self, data):
            try:
                stg = data.GetData((win32con.CF_HDROP, None, pythoncom.DVASPECT_CONTENT, -1,
                                    pythoncom.TYMED_HGLOBAL))
                return [p for p in parse_hdrop(stg.data) if os.path.exists(p)]
            except Exception:  # noqa: BLE001  ファイル以外 (文字や画像データ) のドラッグ
                return []

        def DragEnter(self, data, key_state, pt, effect):
            self.paths = self._read(data)
            return self.app.os_drop_over(self.paths, key_state, pt, effect)

        def DragOver(self, key_state, pt, effect):
            return self.app.os_drop_over(self.paths, key_state, pt, effect)

        def DragLeave(self):
            self.paths = []
            self.app.clear_drop_hint()

        def Drop(self, data, key_state, pt, effect):
            paths = self._read(data) or self.paths
            self.paths = []
            return self.app.os_drop(paths, key_state, pt, effect)

try:  # 画像プレビュー用 (任意)。無ければ PNG/GIF のみプレビュー
    from PIL import Image, ImageOps, ImageTk
    HAS_PIL = True
except Exception:  # noqa: BLE001
    HAS_PIL = False

APP_VERSION = "1.2.1"


def _app_data_dir():
    """設定・ログ・サムネイルの保存先。
    Python 版: このファイルと同じフォルダ。
    exe 版: exe と同じフォルダ (書き込めない場所なら %APPDATA%\\Folder2)。"""
    if getattr(sys, "frozen", False):
        base = os.path.dirname(os.path.abspath(sys.executable))
        try:
            probe = os.path.join(base, ".folder2_write_test")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("x")
            os.remove(probe)
            return base
        except OSError:
            alt = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "Folder2")
            os.makedirs(alt, exist_ok=True)
            return alt
    return os.path.dirname(os.path.abspath(__file__))


APP_DIR = _app_data_dir()
CONFIG_PATH = os.path.join(APP_DIR, "folder2_config.json")
MAX_PANES = 4
PANE_BORDER = 2   # 画面の枠の太さ。選択中かどうかで変えない (変えると中の列数がずれるため)

# ---- 言語 (日本語 / English)
LANG = "ja"
EN = {
    # 一覧
    "名前": "Name", "更新日時": "Date modified", "種類": "Type", "サイズ": "Size",
    "ファイル フォルダー": "File folder", "ファイル": "File", "{ext} ファイル": "{ext} File",
    "{d} フォルダ / {f} ファイル": "Folders: {d} / Files: {f}",
    "  (不可視 {n} 件を非表示)": "  (Hidden: {n})",
    "読み込みエラー: {ex}": "Cannot read folder: {ex}",
    "フォルダがありません": "Folder not found",
    "開けません": "Cannot open",
    # 上部・サイドバー
    "{n}画面": "{n}-pane", "リスト": "List", "タイル": "Tiles",
    "小": "S", "中": "M", "大": "L", "⚙ 設定": "⚙ Settings",
    "ドライブ": "Drives", "お気に入り": "Favorites", "＋ 追加": "＋ Add", "削除": "Remove",
    # 右クリック
    "開く": "Open", "他の画面へコピー (Ctrl+F6)": "Copy to next pane (Ctrl+F6)", "他の画面へ移動 (F6)": "Move to next pane (F6)",
    "最新の情報に更新 (F5)": "Refresh (F5)",
    "フォルダの中身が変わったら自動で一覧に反映する": "Update the list automatically when a folder changes",
    "名前の変更 (F2)": "Rename (F2)", "新規フォルダ (F7)": "New folder (F7)",
    "お気に入りに追加 (選択がフォルダならそれを)": "Add to favorites",
    "エクスプローラーで開く (F9)": "Open in Explorer (F9)",
    "画面{n}で開く": "Open in pane {n}", "お気に入りから削除": "Remove from favorites",
    "表示名を変更 (F2)": "Rename (F2)", "お気に入りの表示名": "Favorite name",
    "表示名 (空欄でフォルダ名に戻す):": "Name (leave empty to use the folder name):",
    # ダイアログ
    "名前の変更": "Rename", "新しい名前:": "New name:", "新規フォルダ": "New folder", "フォルダ名:": "Folder name:",
    "失敗": "Failed", "エラー": "Error", "できません": "Not allowed",
    "\n\n詳細は folder2_error.log に記録しました。": "\n\nDetails were written to folder2_error.log.",
    "画面が1つです": "Only one pane",
    "コピー/移動先として使う画面を増やしてください (2画面以上)。": "Open two or more panes to copy or move between them.",
    "コピー": "Copy", "移動": "Move",
    "フォルダ自身の中へは{verb}できません:\n{p}": "A folder cannot be put inside itself ({verb}):\n{p}",
    "{verb}の確認": "Confirm {verb}",
    "{n} 件を\n{dest}\nへ{verb}しますか？": "{verb} {n} item(s) to\n{dest}?",
    # 設定
    "設定": "Settings", "表示": "Display",
    "不可視ファイル (隠しファイル) を表示する": "Show hidden files",
    "文字の大きさ": "Font size", "言語": "Language",
    "起動時・画面を増やしたときに開くフォルダ": "Folder to open at startup or when adding a pane",
    "空欄の場合は前回終了時のフォルダ (無ければ {home}) を開きます":
        "If empty, the folder open at last exit is used (or {home})",
    "画面{n}": "Pane {n}", "画面{n}で開くフォルダ": "Folder for pane {n}",
    "参照…": "Browse…", "今のフォルダ": "Current", "画面{n}はまだフォルダを開いたことがありません": "Pane {n} has not opened a folder yet", "フォルダが見つかりません": "Folder not found",
    "次のフォルダが見つかりません:\n": "These folders were not found:\n",
    "\n\n見つからない場合は前回終了時のフォルダ (無ければユーザーフォルダ) を開きます。このまま保存しますか？":
        "\n\nThe folder open at last exit (or your user folder) will be used instead. Save anyway?",
    "ほか {n} 件": "+ {n} more",
    "移動先のフォルダが見つかりません": "Destination folder not found",
    "移動先のフォルダが見つかりません:\n{p}\n\n名前が変わったか、削除された可能性があります。":
        "Destination folder not found:\n{p}\n\nIt may have been renamed or deleted.",
    "初期値に戻す": "Reset to defaults", "適用": "Apply", "キャンセル": "Cancel",
}


def _(text):
    """画面に出す文言。英語設定なら英訳を返す。"""
    if LANG == "en":
        return EN.get(text, text)
    return text
DEFAULT_SETTINGS = {
    "show_hidden": False,     # 不可視ファイルを表示
    "font_size": 10,          # 文字の大きさ
    "view_mode": "details",   # "details"=リスト表示 / "tiles"=タイル
    "tile_size": "medium",    # タイルの大きさ small / medium / large
    "start_paths": ["", "", "", ""],  # 画面1〜4の起動時フォルダ (空欄=前回終了時のフォルダ)
    "language": "ja",         # 表示言語 ja / en
    "auto_refresh": True,     # フォルダの中身が変わったら自動で一覧に反映
}
FILE_ATTRIBUTE_HIDDEN = 0x2
# OneDrive 等の「クラウドのみ」ファイル (読むとダウンロードが始まる) の属性
CLOUD_ATTRS = 0x1000 | 0x40000 | 0x400000   # OFFLINE | RECALL_ON_OPEN | RECALL_ON_DATA_ACCESS

# ---- タイル表示 / プレビュー
THUMB_SIZES = {"small": 96, "medium": 144, "large": 208}
PREVIEW_EXTS_PIL = {".jpg", ".jpeg", ".jfif", ".png", ".gif", ".bmp", ".webp", ".tif", ".tiff", ".ico"}
PREVIEW_EXTS_TK = {".png", ".gif"}
PREVIEW_MAX_BYTES = 50 * 1024 * 1024      # これより大きいファイルはプレビューしない
PREVIEW_MAX_BYTES_TK = 8 * 1024 * 1024    # Pillow 無しの場合の上限
THUMB_MEM_LIMIT = 800                     # メモリに置くサムネイルの最大枚数
THUMB_DISK_LIMIT = 300 * 1024 * 1024      # サムネイル保存の上限 (超えたら古い順に削除)

# ---- 配色 (温かみのあるクリーム + ブルー)
C = {
    "bg": "#FAF9F5",        # 全体の背景
    "side": "#F0EEE6",      # サイドバー・見出し
    "card": "#FFFFFF",      # 一覧の背景
    "border": "#E3E1D8",    # 境界線
    "text": "#3D3929",      # 文字
    "muted": "#83827D",     # 補足の文字
    "accent": "#5A7A9C",    # アクセント (くすんだブルー)
    "accent_hover": "#4C6A8A",
    "select": "#E9EEF2",    # 選択行
    "hover": "#ECE9E0",     # ボタンのホバー
    "drop": "#D5E0EA",      # ドロップ先のフォルダ
}
UI_FONTS = ("Yu Gothic UI", "Meiryo UI", "Segoe UI", "Hiragino Sans", "Noto Sans CJK JP", "DejaVu Sans")


def setup_theme(root):
    st = ttk.Style(root)
    try:
        st.theme_use("clam")
    except tk.TclError:
        pass
    root.configure(bg=C["bg"])
    root.option_add("*Menu.background", C["card"])
    root.option_add("*Menu.foreground", C["text"])
    root.option_add("*Menu.activeBackground", C["select"])
    root.option_add("*Menu.activeForeground", C["text"])
    root.option_add("*Menu.relief", "flat")
    root.option_add("*Menu.borderWidth", 1)

    flat = dict(bordercolor=C["border"], lightcolor=C["border"], darkcolor=C["border"])
    st.configure(".", background=C["bg"], foreground=C["text"], troughcolor=C["side"],
                 focuscolor=C["accent"], selectbackground=C["select"], selectforeground=C["text"], **flat)
    st.configure("TFrame", background=C["bg"])
    st.configure("Side.TFrame", background=C["side"])
    st.configure("TLabel", background=C["bg"], foreground=C["text"])
    st.configure("Side.TLabel", background=C["side"], foreground=C["muted"])
    st.configure("Muted.TLabel", background=C["bg"], foreground=C["muted"])
    st.configure("Status.TLabel", background=C["card"], foreground=C["muted"], padding=(10, 4))
    st.configure("Title.TLabel", background=C["bg"], foreground=C["text"])

    # ボタン: 枠なし・ホバーで薄く色づく
    st.configure("TButton", background=C["bg"], foreground=C["text"], padding=(10, 5),
                 relief="flat", borderwidth=0, focusthickness=0, **flat)
    st.map("TButton",
           background=[("pressed", C["border"]), ("active", C["hover"])],
           bordercolor=[("active", C["hover"])], lightcolor=[("active", C["hover"])],
           darkcolor=[("active", C["hover"])])
    st.configure("Outline.TButton", background=C["card"], padding=(12, 5),
                 bordercolor=C["border"], lightcolor=C["card"], darkcolor=C["card"], borderwidth=1)
    st.map("Outline.TButton", background=[("pressed", C["border"]), ("active", C["hover"])])
    st.configure("Accent.TButton", background=C["accent"], foreground="#FFFFFF", padding=(14, 5),
                 bordercolor=C["accent"], lightcolor=C["accent"], darkcolor=C["accent"])
    st.map("Accent.TButton",
           background=[("pressed", C["accent_hover"]), ("active", C["accent_hover"])],
           bordercolor=[("active", C["accent_hover"])], lightcolor=[("active", C["accent_hover"])],
           darkcolor=[("active", C["accent_hover"])])
    st.configure("Side.TButton", background=C["side"], padding=(6, 4))
    st.map("Side.TButton", background=[("pressed", C["border"]), ("active", C["hover"])])
    st.configure("Icon.TButton", background=C["card"], padding=(6, 3), foreground=C["muted"],
                 bordercolor=C["card"], lightcolor=C["card"], darkcolor=C["card"])
    st.map("Icon.TButton", background=[("pressed", C["border"]), ("active", C["hover"])],
           foreground=[("active", C["text"])])

    # 分割切替 (セグメント風)
    st.configure("Seg.Toolbutton", background=C["side"], foreground=C["muted"], padding=(12, 5),
                 relief="flat", borderwidth=0, **flat)
    st.map("Seg.Toolbutton",
           background=[("selected", C["card"]), ("active", C["hover"])],
           foreground=[("selected", C["text"]), ("active", C["text"])],
           bordercolor=[("selected", C["border"])])

    st.configure("TEntry", fieldbackground=C["bg"], foreground=C["text"], padding=(8, 4),
                 insertcolor=C["text"], **flat)
    st.map("TEntry", bordercolor=[("focus", C["accent"])], lightcolor=[("focus", C["accent"])],
           darkcolor=[("focus", C["accent"])])

    st.configure("TCheckbutton", background=C["bg"], foreground=C["text"], indicatorbackground=C["card"],
                 indicatorforeground=C["accent"], focusthickness=0)
    st.map("TCheckbutton", background=[("active", C["bg"])],
           indicatorbackground=[("selected", C["accent"])], indicatorforeground=[("selected", "#FFFFFF")])
    st.configure("TRadiobutton", background=C["bg"], foreground=C["text"], indicatorbackground=C["card"],
                 indicatorforeground=C["accent"], focusthickness=0)
    st.map("TRadiobutton", background=[("active", C["bg"])],
           indicatorbackground=[("selected", C["card"])], indicatorforeground=[("selected", C["accent"])])

    st.configure("TCombobox", fieldbackground=C["card"], background=C["card"], foreground=C["text"],
                 arrowcolor=C["muted"], padding=(8, 4), selectbackground=C["card"], selectforeground=C["text"],
                 **flat)
    st.map("TCombobox", fieldbackground=[("readonly", C["card"])], background=[("active", C["hover"])],
           bordercolor=[("focus", C["accent"])], lightcolor=[("focus", C["accent"])],
           darkcolor=[("focus", C["accent"])], selectbackground=[("readonly", C["card"])],
           selectforeground=[("readonly", C["text"])])
    root.option_add("*TCombobox*Listbox.background", C["card"])
    root.option_add("*TCombobox*Listbox.foreground", C["text"])
    root.option_add("*TCombobox*Listbox.selectBackground", C["select"])
    root.option_add("*TCombobox*Listbox.selectForeground", C["text"])
    st.configure("Horizontal.TScale", background=C["accent"], troughcolor=C["border"], gripcount=0,
                 sliderlength=14, sliderthickness=14, bordercolor=C["accent"], lightcolor=C["accent"],
                 darkcolor=C["accent"])
    st.map("Horizontal.TScale", background=[("active", C["accent_hover"])])
    st.configure("TSeparator", background=C["border"])
    st.configure("TPanedwindow", background=C["border"])
    st.configure("Sash", sashthickness=1, gripcount=0, background=C["border"])

    # 一覧
    st.configure("Treeview", background=C["card"], fieldbackground=C["card"], foreground=C["text"],
                 borderwidth=0, relief="flat", **flat)
    st.map("Treeview", background=[("selected", C["select"])], foreground=[("selected", C["text"])])
    st.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])  # 外枠を消す
    st.configure("Treeview.Heading", background=C["card"], foreground=C["muted"], relief="flat",
                 borderwidth=0, padding=(8, 5), bordercolor=C["card"], lightcolor=C["card"], darkcolor=C["card"])
    st.map("Treeview.Heading", background=[("active", C["hover"])], foreground=[("active", C["text"])])

    # スクロールバー (細く・控えめ)
    st.configure("Vertical.TScrollbar", background=C["border"], troughcolor=C["card"], arrowsize=0,
                 borderwidth=0, relief="flat", bordercolor=C["card"], lightcolor=C["border"],
                 darkcolor=C["border"], gripcount=0)
    st.map("Vertical.TScrollbar", background=[("active", "#CFCCC1")])
    st.layout("Vertical.TScrollbar", [("Vertical.Scrollbar.trough", {"sticky": "ns", "children": [
        ("Vertical.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])

    # ペイン (アクティブはアクセント色の枠)
    st.configure("Pane.TFrame", background=C["card"], borderwidth=1, relief="solid", **flat)
    st.configure("ActivePane.TFrame", background=C["card"], borderwidth=2, relief="solid",
                 bordercolor=C["accent"], lightcolor=C["accent"], darkcolor=C["accent"])
    st.configure("Card.TFrame", background=C["card"])
    return st

# 拡張子 → (種類グループ)
EXT_GROUPS = {
    "image": {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".tif", ".tiff", ".heic", ".svg", ".ico"},
    "video": {".mp4", ".mov", ".avi", ".mkv", ".wmv", ".webm", ".m4v"},
    "audio": {".mp3", ".wav", ".flac", ".aac", ".m4a", ".ogg", ".wma"},
    "pdf": {".pdf"},
    "excel": {".xls", ".xlsx", ".xlsm", ".xlsb", ".csv"},
    "ppt": {".ppt", ".pptx", ".pptm"},
    "doc": {".doc", ".docx", ".txt", ".md", ".rtf", ".odt"},
    "archive": {".zip", ".rar", ".7z", ".tar", ".gz", ".bz2", ".xz", ".lzh"},
    "exe": {".exe", ".msi", ".bat", ".cmd", ".com", ".lnk", ".ps1"},
    "code": {".py", ".js", ".ts", ".html", ".css", ".json", ".xml", ".c", ".cpp", ".h", ".java", ".cs", ".go", ".rs", ".sh", ".yml", ".yaml", ".ini"},
}
GROUP_COLORS = {
    "image": "#2e9d4f", "video": "#7b4fc9", "audio": "#e07b1f", "pdf": "#d23c3c",
    "excel": "#1D6F42",   # Excel の緑
    "ppt": "#C43E1C",     # PowerPoint の赤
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
        return _("ファイル フォルダー")
    ext = os.path.splitext(name)[1]
    return _("{ext} ファイル").format(ext=ext[1:].upper()) if ext else _("ファイル")


def is_hidden_entry(entry, st):
    attrs = getattr(st, "st_file_attributes", None)
    if attrs is not None:  # Windows: 隠し属性で判定
        return bool(attrs & FILE_ATTRIBUTE_HIDDEN)
    return entry.name.startswith(".")


def make_icons(size, pad=True):
    """軽量な自前アイコン (OSからアイコンを読まないので速い)。"""
    s = max(12, int(size))
    pad = max(6, s // 2) if pad else 0   # アイコン右側の余白 (透明)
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
LOG_PATH = os.path.join(APP_DIR, "folder2_error.log")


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
        messagebox.showerror(_("開けません"), str(e))


def win_key_down(vk):
    """Windows でキー (Ctrl=0x11, Shift=0x10) が押されているか。"""
    if not sys.platform.startswith("win"):
        return False
    try:
        import ctypes
        return bool(ctypes.windll.user32.GetAsyncKeyState(vk) & 0x8000)
    except Exception:  # noqa: BLE001
        return False


def list_drives():
    if not sys.platform.startswith("win"):
        return ["/"]
    return [f"{c}:\\" for c in string.ascii_uppercase if os.path.exists(f"{c}:\\")]


# ---------------------------------------------------------------- previews
THUMB_DIR = os.path.join(APP_DIR, "thumb_cache")


def can_preview(name, size, attrs):
    if attrs & CLOUD_ATTRS:
        return False  # クラウドのみのファイルは読まない (ダウンロード防止)
    ext = os.path.splitext(name)[1].lower()
    if HAS_PIL:
        return ext in PREVIEW_EXTS_PIL and 0 < size <= PREVIEW_MAX_BYTES
    return ext in PREVIEW_EXTS_TK and 0 < size <= PREVIEW_MAX_BYTES_TK


class ThumbService:
    """サムネイルを裏で作る。見えているものを新しい順(LIFO)に処理し、見えなくなったものは捨てる。"""

    def __init__(self, app, workers=2):
        self.app = app
        self.mem = OrderedDict()   # key -> PhotoImage (画面側スレッドのみ触る)
        self.pending = set()
        self.failed = set()
        self.reqs = deque()
        self.cv = threading.Condition()
        if HAS_PIL:
            for _ in range(workers):
                threading.Thread(target=self._worker, daemon=True).start()
            threading.Thread(target=self._prune_disk, daemon=True).start()

    @staticmethod
    def key(path, mtime, size, px):
        return (path, int(mtime), int(size), int(px))

    def get(self, key):
        img = self.mem.get(key)
        if img is not None:
            self.mem.move_to_end(key)
        return img

    def _store(self, key, img):
        self.mem[key] = img
        self.mem.move_to_end(key)
        while len(self.mem) > THUMB_MEM_LIMIT:
            self.mem.popitem(last=False)

    def request(self, key, wanted, done):
        if key in self.mem or key in self.pending or key in self.failed:
            return
        self.pending.add(key)
        if HAS_PIL:
            with self.cv:
                self.reqs.appendleft((key, wanted, done))
                self.cv.notify()
        else:
            self.app._jobs.put(lambda: self._load_tk(key, wanted, done))

    # ---- Pillow あり: 作業スレッドで縮小
    def _worker(self):
        while True:
            with self.cv:
                while not self.reqs:
                    self.cv.wait()
                key, wanted, done = self.reqs.popleft()
            if not wanted():
                self.app._jobs.put(lambda k=key: self.pending.discard(k))
                continue
            try:
                im = self._make_pil(key)
            except Exception:  # noqa: BLE001  壊れた画像など
                im = None

            def finish(key=key, im=im, done=done):
                self.pending.discard(key)
                if im is None:
                    self.failed.add(key)
                    return
                try:
                    photo = ImageTk.PhotoImage(im)
                except Exception:  # noqa: BLE001
                    self.failed.add(key)
                    return
                self._store(key, photo)
                done()

            self.app._jobs.put(finish)

    def _cache_file(self, key):
        h = hashlib.sha1(repr(key).encode("utf-8")).hexdigest()
        return os.path.join(THUMB_DIR, h[:2], h + ".jpg")

    def _make_pil(self, key):
        path, _, _, px = key
        cf = self._cache_file(key)
        if os.path.exists(cf):  # 2回目以降は保存済みのものを使う
            try:
                im = Image.open(cf)
                im.load()
                try:
                    os.utime(cf, None)
                except OSError:
                    pass
                return im
            except Exception:  # noqa: BLE001
                pass
        im = Image.open(path)
        try:
            im.draft("RGB", (px * 2, px * 2))  # JPEG は縮小しながら読む (高速)
        except Exception:  # noqa: BLE001
            pass
        try:
            im = ImageOps.exif_transpose(im)  # スマホ写真の向きを補正
        except Exception:  # noqa: BLE001
            pass
        resample = getattr(getattr(Image, "Resampling", Image), "BICUBIC")
        im.thumbnail((px, px), resample)
        if im.mode in ("RGBA", "LA", "P", "PA"):
            im = im.convert("RGBA")
            bg = Image.new("RGB", im.size, (255, 255, 255))
            bg.paste(im, mask=im.split()[-1])
            im = bg
        elif im.mode != "RGB":
            im = im.convert("RGB")
        try:
            os.makedirs(os.path.dirname(cf), exist_ok=True)
            tmp = cf + ".tmp"
            im.save(tmp, "JPEG", quality=85)
            os.replace(tmp, cf)
        except OSError:
            pass
        return im

    def _prune_disk(self):
        """サムネイル保存の合計が上限を超えたら、古いものから消す (このアプリの保存分のみ)。"""
        try:
            files, total = [], 0
            for root, _dirs, names in os.walk(THUMB_DIR):
                for n in names:
                    fp = os.path.join(root, n)
                    try:
                        st = os.stat(fp)
                    except OSError:
                        continue
                    files.append((st.st_mtime, st.st_size, fp))
                    total += st.st_size
            if total <= THUMB_DISK_LIMIT:
                return
            files.sort()
            for _mt, size, fp in files:
                try:
                    os.remove(fp)
                    total -= size
                except OSError:
                    pass
                if total <= THUMB_DISK_LIMIT * 0.8:
                    break
        except Exception:  # noqa: BLE001
            log_error(traceback.format_exc())

    # ---- Pillow なし: PNG/GIF を Tk で読み、整数倍で縮小 (画面側で1枚ずつ)
    def _load_tk(self, key, wanted, done):
        self.pending.discard(key)
        if not wanted():
            return
        path, _, _, px = key
        try:
            img = tk.PhotoImage(file=path)
            f = math.ceil(max(img.width(), img.height()) / px)
            if f > 1:
                img = img.subsample(f, f)
        except tk.TclError:
            self.failed.add(key)
            return
        self._store(key, img)
        done()


class TileView(tk.Frame):
    """タイル表示。画面に見えている範囲だけを描画するので、ファイル数が多くても軽い。"""
    MARGIN = 8

    def __init__(self, master, pane):
        super().__init__(master, bg=C["card"])
        self.pane = pane
        self.app = pane.app
        self.canvas = c = tk.Canvas(self, bg=C["card"], highlightthickness=0, borderwidth=0, takefocus=1)
        self.sb = ttk.Scrollbar(self, orient="vertical", command=c.yview)
        c.configure(yscrollcommand=self._on_yscroll)
        c.pack(side="left", fill="both", expand=True)
        self.sb.pack(side="right", fill="y")
        self.items = []
        self.index = {}
        self.selection = set()
        self.anchor = None
        self.focus_idx = None
        self.visible_keys = set()
        self.version = 0
        self.cols = 1
        self.geom = (self.MARGIN, self.MARGIN, 100, 100)
        self._sig = None
        self._render_pending = False
        self._pending_toggle = None
        self._pending_only = None
        self._labels = {}
        self.drop_name = None   # ドラッグ中、落とし先として強調するフォルダ
        self.ph_count = 0       # ドラッグ中、「ここに入る」点線タイルの数

        c.bind("<Configure>", lambda e: self.schedule_render())
        c.bind("<MouseWheel>", self._on_wheel)
        c.bind("<Button-4>", lambda e: c.yview_scroll(-3, "units"))
        c.bind("<Button-5>", lambda e: c.yview_scroll(3, "units"))
        c.bind("<ButtonPress-1>", self._on_press)
        c.bind("<ButtonRelease-1>", self._on_release)
        c.bind("<B1-Motion>", pane.on_motion)
        c.bind("<Double-1>", self._on_double)
        for key, (dr, dc) in {"<Left>": (0, -1), "<Right>": (0, 1), "<Up>": (-1, 0), "<Down>": (1, 0)}.items():
            c.bind(key, lambda e, dr=dr, dc=dc: self._move(dr, dc))
        c.bind("<Home>", lambda e: self._goto(0))
        c.bind("<End>", lambda e: self._goto(len(self.items) - 1))
        c.bind("<FocusIn>", lambda e: self.schedule_render(force=True), add="+")
        c.bind("<FocusOut>", lambda e: self.schedule_render(force=True), add="+")

    # ---- data
    def set_items(self, rows, reset_scroll):
        self.items = rows
        self.index = {r[0]: i for i, r in enumerate(rows)}
        self.selection = {n for n in self.selection if n in self.index}
        if reset_scroll:
            self.selection.clear()
            self.focus_idx = None
            self.anchor = None
            self.canvas.yview_moveto(0)
        self.version += 1
        self.schedule_render()

    def selected_names(self):
        return sorted(self.selection, key=lambda n: self.index.get(n, 0))

    def select_only(self, name, see=True):
        if name not in self.index:
            return
        i = self.index[name]
        self.selection = {name}
        self.focus_idx = self.anchor = i
        if see:
            self.see(i)
        self.version += 1
        self.schedule_render()

    def select_all(self):
        self.selection = {r[0] for r in self.items}
        self.version += 1
        self.schedule_render()

    # ---- geometry
    def metrics(self):
        px = THUMB_SIZES.get(self.app.settings.get("tile_size"), 144)
        f = tkfont.nametofont("TkDefaultFont")
        lh = f.metrics("linespace")
        tw = px + 28
        th = px + 18 + lh * 2 + 10
        return px, tw, th, lh, f

    def index_at(self, x, y):
        x0, y0, tw, th = self.geom
        cy = self.canvas.canvasy(y)
        if x < x0 or cy < y0:
            return None
        col = int((x - x0) // tw)
        row = int((cy - y0) // th)
        if col >= self.cols:
            return None
        i = row * self.cols + col
        return i if 0 <= i < len(self.items) else None

    def item_at_root(self, x_root, y_root):
        i = self.index_at(x_root - self.canvas.winfo_rootx(), y_root - self.canvas.winfo_rooty())
        return self.items[i][0] if i is not None else None

    def see(self, i):
        x0, y0, tw, th = self.geom
        total = max(1, getattr(self, "_total", 1))
        r = i // max(1, self.cols)
        top = self.canvas.canvasy(0)
        h = self.canvas.winfo_height()
        y = y0 + r * th
        if y < top:
            self.canvas.yview_moveto(max(0, y - y0) / total)
        elif y + th > top + h:
            self.canvas.yview_moveto((y + th - h + y0) / total)

    # ---- drawing
    def schedule_render(self, force=False):
        if force:
            self._sig = None
        if not self._render_pending:
            try:
                self.after(15, self.render)
                self._render_pending = True
            except tk.TclError:  # 画面を閉じた後
                pass

    def _on_yscroll(self, first, last):
        self.sb.set(first, last)
        self.schedule_render()

    def _label(self, name, width, f):
        k = (name, width, str(f.actual()))
        lab = self._labels.get(k)
        if lab is not None:
            return lab
        limit = width * 2 - f.measure("…") - 6   # 2行に収める
        if f.measure(name) <= limit:
            lab = name
        else:
            base, ext = os.path.splitext(name)
            tail = ext if len(ext) <= 8 else ""
            lo, hi = 0, len(base)
            while lo < hi:  # 末尾(拡張子)を残して真ん中を省略
                mid = (lo + hi + 1) // 2
                if f.measure(base[:mid] + "…" + tail) <= limit:
                    lo = mid
                else:
                    hi = mid - 1
            lab = base[:lo] + "…" + tail
        if len(self._labels) > 5000:
            self._labels.clear()
        self._labels[k] = lab
        return lab

    def render(self):
        self._render_pending = False
        c = self.canvas
        try:
            W, H = c.winfo_width(), c.winfo_height()
        except tk.TclError:
            return
        if W <= 1 or not self.winfo_ismapped():
            return
        px, tw, th, lh, f = self.metrics()
        m = self.MARGIN
        cols = max(1, (W - m * 2) // tw)
        n = len(self.items)
        rows = (n + self.ph_count + cols - 1) // cols
        total = max(rows * th + m * 2, H)
        top = c.canvasy(0)
        r0 = max(0, int((top - m) // th) - 1)
        r1 = min(rows, int((top + H - m) // th) + 2)
        has_focus = self.focus_get() is c
        sig = (W, H, cols, r0, r1, self.version, px, has_focus, str(f.actual()))
        if sig == self._sig:
            return
        self._sig = sig
        self.cols = cols
        mx = max(m, (W - cols * tw) // 2)  # 左右中央にそろえる
        self.geom = (mx, m, tw, th)
        self._total = total
        c.configure(scrollregion=(0, 0, W, total), yscrollincrement=max(1, th // 4))
        c.delete("tile")
        vis = set()
        self.visible_keys = vis
        svc = self.app.thumbs
        icons = self.app.big_icons
        for i in range(r0 * cols, min(n, r1 * cols)):
            name, is_dir, size, mt, attrs = self.items[i]
            r, col = divmod(i, cols)
            x, y = mx + col * tw, m + r * th
            sel = name in self.selection
            if name == self.drop_name:
                c.create_rectangle(x + 3, y + 3, x + tw - 3, y + th - 3, fill=C["drop"],
                                   outline=C["accent"], width=2, tags="tile")
            elif sel or (has_focus and i == self.focus_idx):
                c.create_rectangle(x + 3, y + 3, x + tw - 3, y + th - 3,
                                   fill=C["select"] if sel else "",
                                   outline=C["accent"] if (has_focus and i == self.focus_idx) else C["select"],
                                   width=1, tags="tile")
            cx, cy = x + tw // 2, y + 10 + px // 2
            img = None
            if not is_dir and can_preview(name, size, attrs):
                key = ThumbService.key(os.path.join(self.pane.path, name), mt, size, px)
                vis.add(key)
                img = svc.get(key)
                if img is None:
                    svc.request(key, lambda k=key, v=vis: k in v and v is self.visible_keys, self.app.on_thumb_ready)
            if img is not None:
                iw, ih = img.width(), img.height()
                c.create_image(cx, cy, image=img, tags="tile")
                c.create_rectangle(cx - iw // 2 - 1, cy - ih // 2 - 1, cx + (iw + 1) // 2, cy + (ih + 1) // 2,
                                   outline=C["border"], tags="tile")
            else:
                icon = icons["dir"] if is_dir else icons[file_group(name)]
                c.create_image(cx, cy, image=icon, tags="tile")
                if not is_dir:
                    self._draw_ext(cx, cy, icon.width(), name)
            c.create_text(x + tw // 2, y + 18 + px, text=self._label(name, tw - 12, f), width=tw - 12,
                          anchor="n", justify="center", font=f, fill=C["text"], tags="tile")
        # ドラッグ中: 次の空き位置に「ここに入る」点線タイル
        for k in range(self.ph_count):
            i = n + k
            r, col = divmod(i, cols)
            if r < r0 or r >= r1 + 1:
                continue
            x, y = mx + col * tw, m + r * th
            c.create_rectangle(x + 6, y + 6, x + tw - 6, y + th - 6, outline=C["accent"],
                               dash=(6, 4), width=1, tags="tile")

    def _ext_font(self, px_size):
        """拡張子ラベル用の太字フォント (ピクセル指定、サイズごとに使い回す)。"""
        cache = self.__dict__.setdefault("_ext_fonts", {})
        f = cache.get(px_size)
        if f is None:
            base = tkfont.nametofont("TkDefaultFont").actual("family")
            f = tkfont.Font(family=base, size=-px_size, weight="bold")
            cache[px_size] = f
        return f

    def _draw_ext(self, cx, cy, s, name, canvas=None):
        """アイコンの色帯に拡張子 (PDF / XLSX など) を白文字で描く。"""
        ext = os.path.splitext(name)[1][1:].upper()
        if not ext:
            return
        if len(ext) > 5:
            ext = ext[:4]
        band_w = s - 2 * (s // 6) - 4           # 色帯の幅 (make_icons と同じ寸法)
        band_h = s // 3
        band_y = cy - s // 2 + s - s // 6       # 色帯の中心
        size = max(7, int(band_h * 0.62))
        f = self._ext_font(size)
        while size > 7 and f.measure(ext) > band_w:  # 帯に収まるまで小さく
            size -= 1
            f = self._ext_font(size)
        (canvas or self.canvas).create_text(cx, band_y, text=ext, font=f, fill="#FFFFFF", tags="tile")

    def set_placeholder(self, k):
        if k != self.ph_count:
            self.ph_count = k
            self.version += 1
            self.schedule_render()

    def set_drop_name(self, name):
        if name != self.drop_name:
            self.drop_name = name
            self.version += 1
            self.schedule_render()

    def on_thumb(self):
        try:
            if not self.winfo_exists():
                return
        except tk.TclError:
            return
        self.version += 1
        self.schedule_render()

    # ---- mouse / keys
    def _on_wheel(self, e):
        self.canvas.yview_scroll(int(-e.delta / 120) * 3, "units")
        return "break"

    def _on_press(self, e):
        c = self.canvas
        c.focus_set()
        self.app.set_active(self.pane)
        i = self.index_at(e.x, e.y)
        self._pending_toggle = self._pending_only = None
        ctrl, shift = bool(e.state & 0x0004), bool(e.state & 0x0001)
        if i is None:
            if not ctrl and not shift:
                self.selection.clear()
            self.pane._drag_items = None
        else:
            name = self.items[i][0]
            if shift and self.anchor is not None:
                a, b = sorted((self.anchor, i))
                rng = {self.items[k][0] for k in range(a, b + 1)}
                self.selection = (self.selection | rng) if ctrl else rng
            elif ctrl:
                if name in self.selection:
                    self._pending_toggle = name   # ドラッグしなければ離したときに解除
                else:
                    self.selection.add(name)
                self.anchor = i
            else:
                if name in self.selection and len(self.selection) > 1:
                    self._pending_only = name     # 複数選択のままドラッグできるように
                else:
                    self.selection = {name}
                self.anchor = i
            self.focus_idx = i
            self.pane._drag_items = [os.path.join(self.pane.path, n) for n in self.selected_names()]
        self.pane._drag_started = False
        self.pane._press_xy = (e.x_root, e.y_root)
        self.pane._press_name = self.items[i][0] if i is not None else None
        self.version += 1
        self.schedule_render()

    def _on_release(self, e):
        dragged = self.pane.on_release(e)
        if not dragged:
            if self._pending_toggle:
                self.selection.discard(self._pending_toggle)
            elif self._pending_only:
                self.selection = {self._pending_only}
        self._pending_toggle = self._pending_only = None
        self.version += 1
        self.schedule_render()

    def _on_double(self, e):
        i = self.index_at(e.x, e.y)
        if i is not None:
            self.pane.open_name(self.items[i][0])

    def _goto(self, i):
        if not self.items:
            return "break"
        i = max(0, min(len(self.items) - 1, i))
        self.select_only(self.items[i][0])
        return "break"

    def _move(self, dr, dc):
        if not self.items:
            return "break"
        if self.focus_idx is None:
            return self._goto(0)
        return self._goto(self.focus_idx + dr * self.cols + dc)


# ---------------------------------------------------------------- favorites list
class FavList(ttk.Treeview):
    """お気に入り一覧。行の高さを指定できるよう Treeview を使い、Listbox と同じ呼び方に合わせる。"""

    def __init__(self, master):
        super().__init__(master, show="tree", selectmode="browse", style="Fav.Treeview", takefocus=1)
        self.column("#0", stretch=True, width=160)
        self.tag_configure("drophint", background=C["drop"])

    def _ids(self):
        return list(self.get_children())

    def delete(self, first, last=None):  # noqa: D401 - Listbox 互換 (全削除のみ使用)
        items = self._ids()
        if items:
            super().delete(*items)

    def insert(self, _where, text):  # Listbox 互換: 末尾に追加
        return super().insert("", "end", text=text)

    def curselection(self):
        ids = self._ids()
        return tuple(ids.index(i) for i in self.selection() if i in ids)

    def selection_set(self, i):
        ids = self._ids()
        if 0 <= i < len(ids):
            super().selection_set(ids[i])
            self.see(ids[i])

    def selection_clear(self, *_a):
        super().selection_set(())

    def set_drop_index(self, i):
        for iid in self._ids():
            self.item(iid, tags=())
        ids = self._ids()
        if i is not None and 0 <= i < len(ids):
            self.item(ids[i], tags=("drophint",))

    def nearest(self, y):
        """y の位置にある項目の番号。項目の無い余白なら -1。"""
        row = self.identify_row(int(y))
        ids = self._ids()
        return ids.index(row) if row in ids else -1


# ---------------------------------------------------------------- one pane
class Pane(tk.Frame):
    def __init__(self, master, app, start_path):
        super().__init__(master, bg=C["card"], highlightthickness=PANE_BORDER,
                         highlightbackground=C["border"], highlightcolor=C["border"])
        self.app = app
        self.history = []
        self.hpos = -1
        self.path = ""
        self.sort_key = "name"
        self.sort_rev = False
        self._drag_items = None
        self._drag_started = False
        self._press_xy = (0, 0)
        self._listed_path = None
        self.is_tiles = False

        # --- address row
        top = ttk.Frame(self, style="Card.TFrame", padding=(6, 6, 6, 4))
        top.pack(fill="x")
        ttk.Button(top, text="←", width=2, style="Icon.TButton", command=self.back).pack(side="left")
        ttk.Button(top, text="→", width=2, style="Icon.TButton", command=self.forward).pack(side="left")
        ttk.Button(top, text="↑", width=2, style="Icon.TButton", command=self.up).pack(side="left", padx=(0, 4))
        self.addr = tk.StringVar()
        self.entry = ttk.Entry(top, textvariable=self.addr)
        self.entry.pack(side="left", fill="x", expand=True, padx=2)
        self.entry.bind("<Return>", lambda e: self.go(self.addr.get().strip().strip('"')))
        ttk.Button(top, text="☆", width=2, style="Icon.TButton", command=lambda: app.add_favorite(self.path)).pack(side="left", padx=(4, 0))
        tk.Frame(self, height=1, bg=C["border"]).pack(fill="x")

        # --- file list
        mid = ttk.Frame(self, style="Card.TFrame")
        mid.pack(fill="both", expand=True)
        self.tree_frame = ttk.Frame(mid, style="Card.TFrame")
        self.tiles = TileView(mid, self)
        cols = ("mtime", "type", "size")
        self.tree = ttk.Treeview(self.tree_frame, columns=cols, show="tree headings", selectmode="extended")
        self.tree.heading("#0", text=_("名前"), anchor="w", command=lambda: self.set_sort("name"))
        self.tree.heading("mtime", text=_("更新日時"), anchor="w", command=lambda: self.set_sort("mtime"))
        self.tree.heading("type", text=_("種類"), anchor="w", command=lambda: self.set_sort("type"))
        self.tree.heading("size", text=_("サイズ"), anchor="e", command=lambda: self.set_sort("size"))
        self.tree.column("#0", width=260, anchor="w", stretch=True)
        self.tree.column("mtime", width=130, anchor="w", stretch=False)
        self.tree.column("type", width=110, anchor="w", stretch=False)
        self.tree.column("size", width=80, anchor="e", stretch=False)
        self.tree.tag_configure("dir", foreground=C["text"])
        self.tree.tag_configure("drophint", background=C["drop"])
        sb = ttk.Scrollbar(self.tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        self.status = tk.StringVar()
        self._hint_row = None
        self._ph_canvas = None   # 一覧表示で「ここに入る」点線を描く重ね板
        # ステータス行は小さくしても消えないよう下に固定
        ttk.Label(self, textvariable=self.status, anchor="w", style="Status.TLabel").pack(
            side="bottom", fill="x", before=mid)
        tk.Frame(self, height=1, bg=C["border"]).pack(side="bottom", fill="x", before=mid)

        # --- bindings
        t = self.tree
        t.bind("<Double-1>", self.on_double)
        t.bind("<Configure>", self.schedule_fit, add="+")
        t.bind("<ButtonPress-1>", self.on_press, add="+")
        t.bind("<B1-Motion>", self.on_motion)
        t.bind("<ButtonRelease-1>", self.on_release)
        t.bind("<Button-1>", lambda e: app.set_active(self), add="+")
        tc = self.tiles.canvas
        for w in (t, tc):  # 一覧・タイル共通のキー操作
            w.bind("<Return>", self.on_open_selected)
            w.bind("<BackSpace>", lambda e: self.up())
            w.bind("<Alt-Left>", lambda e: self.back())
            w.bind("<Alt-Right>", lambda e: self.forward())
            w.bind("<Control-a>", self.select_all)
            w.bind("<Button-3>", self.on_context)
        for w in (t, tc, self.entry, top):
            w.bind("<FocusIn>", lambda e: app.set_active(self), add="+")

        self.apply_view(refresh=False)
        self._press_name = None

        self.go(start_path, push=True)

    # ------------------------------------------------ navigation
    def go(self, path, push=True):
        path = os.path.normpath(os.path.expanduser(path)) if path else self.path
        if not os.path.isdir(path):
            messagebox.showwarning(_("フォルダがありません"), path)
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
        new_folder = self._listed_path != self.path
        keep_sel, keep_focus, keep_y = [], "", None
        if not new_folder and not self.is_tiles:
            # 同じフォルダの読み直しでは、選択とスクロール位置をそのまま残す
            keep_sel = list(self.tree.selection())
            keep_focus = self.tree.focus()
            keep_y = self.tree.yview()[0]
        tile_focus = None
        if not new_folder and self.is_tiles and self.tiles.focus_idx is not None \
                and 0 <= self.tiles.focus_idx < len(self.tiles.items):
            tile_focus = self.tiles.items[self.tiles.focus_idx][0]
        self.tree.delete(*self.tree.get_children())
        self._listed_path = self.path
        try:
            self._listed_stamp = os.stat(self.path).st_mtime_ns   # 自動更新の比較用
        except OSError:
            self._listed_stamp = None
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
                        attrs = getattr(st, "st_file_attributes", 0) or 0
                        rows.append((e.name, is_dir, 0 if is_dir else st.st_size, st.st_mtime, attrs))
                    except OSError:
                        rows.append((e.name, False, 0, 0, 0))
        except OSError as ex:
            self.status.set(_("読み込みエラー: {ex}").format(ex=ex))
            self.tiles.set_items([], True)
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
        icons = self.app.icons
        if self.is_tiles:
            self.tiles.set_items(dirs + files, new_folder)
            if tile_focus is not None:
                i = self.tiles.index.get(tile_focus)
                self.tiles.focus_idx = self.tiles.anchor = i
        for name, is_dir, size, mt, _attrs in ([] if self.is_tiles else dirs + files):
            kw = {}
            if icons:
                kw["image"] = icons["dir"] if is_dir else icons[file_group(name)]
            self.tree.insert(
                "", "end", iid=name, text=name,
                values=(fmt_time(mt), type_label(name, is_dir), "" if is_dir else fmt_size(size)),
                tags=("dir",) if is_dir else (),
                **kw,
            )
        if keep_y is not None:
            sel = [n for n in keep_sel if self.tree.exists(n)]
            if sel:
                self.tree.selection_set(sel)
            if keep_focus and self.tree.exists(keep_focus):
                self.tree.focus(keep_focus)
            self.tree.yview_moveto(keep_y)
        msg = _("{d} フォルダ / {f} ファイル").format(d=len(dirs), f=len(files))
        if hidden_count:
            msg += _("  (不可視 {n} 件を非表示)").format(n=hidden_count)
        self.status.set(msg)

    def apply_view(self, refresh=True):
        tiles = self.app.settings.get("view_mode") == "tiles"
        changed = tiles != self.is_tiles or not (self.tree_frame.winfo_manager() or self.tiles.winfo_manager())
        self.is_tiles = tiles
        if changed:
            if tiles:
                self.tree_frame.pack_forget()
                self.tiles.pack(fill="both", expand=True)
            else:
                self.tiles.pack_forget()
                self.tree_frame.pack(fill="both", expand=True)
            if refresh:
                self._listed_path = None
        self._fit_width = None
        if not tiles:
            self.fit_columns()
        else:
            self.tiles.schedule_render(force=True)

    def schedule_fit(self, e=None):
        # サイズ変更イベントはまとめて1回だけ処理する (無限ループ防止)
        w = e.width if e is not None else self.tree.winfo_width()
        if w == getattr(self, "_fit_width", None) or getattr(self, "_fit_pending", False):
            return
        self._fit_pending = True
        self.after(50, self._do_scheduled_fit)

    def _do_scheduled_fit(self):
        self._fit_pending = False
        try:
            if self.tree.winfo_width() != getattr(self, "_fit_width", None):
                self.fit_columns()
        except tk.TclError:
            pass

    def fit_columns(self, _e=None):
        """画面の幅に合わせて列幅を調整。狭いときは重要度の低い列から隠す。"""
        if self.is_tiles:
            return
        width = self.tree.winfo_width()
        if width <= 1:
            width = 600
        self._fit_width = self.tree.winfo_width()
        f = tkfont.nametofont("TkDefaultFont")
        cw = f.measure("0")
        want = {  # 文字幅を基準にした列の幅
            "mtime": f.measure("2026-12-16 08:00") + cw * 3,
            "size": f.measure("999.9 MB") + cw * 3,
            "type": f.measure(_("ファイル フォルダー")) + cw * 2,
        }
        min_name = cw * 18
        shown = []
        rest = width - 2
        for col in ("mtime", "size", "type"):  # 優先度順
            if rest - want[col] >= min_name:
                shown.append(col)
                rest -= want[col]
        order = [c for c in ("mtime", "type", "size") if c in shown]
        if tuple(self.tree["displaycolumns"]) != tuple(order):
            self.tree["displaycolumns"] = order or ()
        for c in order:
            self.tree.column(c, width=want[c], minwidth=want[c])
        self.tree.column("#0", width=max(min_name, rest - 6), stretch=True)

    def select_name(self, name):
        if self.is_tiles:
            self.tiles.select_only(name)
        elif self.tree.exists(name):
            self.tree.selection_set(name)
            self.tree.see(name)
            self.tree.focus(name)

    def select_all(self, _e=None):
        if self.is_tiles:
            self.tiles.select_all()
        else:
            self.tree.selection_set(self.tree.get_children())
        return "break"

    def selected_names(self):
        return self.tiles.selected_names() if self.is_tiles else list(self.tree.selection())

    def selected_paths(self):
        return [os.path.join(self.path, n) for n in self.selected_names()]

    def view_widget(self):
        return self.tiles.canvas if self.is_tiles else self.tree

    def focus_view(self):
        self.view_widget().focus_set()

    def item_at(self, x_root, y_root):
        """画面上の座標にある項目名 (なければ None)。"""
        try:
            if self.is_tiles:
                return self.tiles.item_at_root(x_root, y_root)
            row = self.tree.identify_row(y_root - self.tree.winfo_rooty())
            return row or None
        except tk.TclError:
            return None

    def open_name(self, name):
        p = os.path.join(self.path, name)
        if os.path.isdir(p):
            self.go(p)
        else:
            open_in_explorer(p)

    # ------------------------------------------------ open
    def on_double(self, e):
        if self.tree.identify_region(e.x, e.y) not in ("cell", "tree"):
            return
        self.on_open_selected()

    def on_open_selected(self, _e=None):
        sel = self.selected_names()
        if sel:
            self.open_name(sel[0])

    # ------------------------------------------------ context menu
    def on_context(self, e):
        name = self.item_at(e.x_root, e.y_root)
        if name and name not in self.selected_names():
            self.select_name(name)
        self.app.set_active(self)
        m = tk.Menu(self, tearoff=0)
        m.add_command(label=_("開く"), command=self.on_open_selected)
        m.add_command(label=_("他の画面へ移動 (F6)"), command=lambda: self.app.transfer(self, copy=False))
        m.add_command(label=_("他の画面へコピー (Ctrl+F6)"), command=lambda: self.app.transfer(self, copy=True))
        m.add_separator()
        m.add_command(label=_("名前の変更 (F2)"), command=self.rename)
        m.add_command(label=_("新規フォルダ (F7)"), command=self.new_folder)
        m.add_command(label=_("お気に入りに追加 (選択がフォルダならそれを)"), command=self.fav_selected)
        m.add_command(label=_("エクスプローラーで開く (F9)"), command=lambda: open_in_explorer(self.path))
        m.add_separator()
        m.add_command(label=_("最新の情報に更新 (F5)"), command=self.refresh)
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
        new = simpledialog.askstring(_("名前の変更"), _("新しい名前:"), initialvalue=os.path.basename(old), parent=self)
        if new and new != os.path.basename(old):
            try:
                os.rename(old, os.path.join(self.path, new))
            except OSError as ex:
                messagebox.showerror(_("失敗"), str(ex))
            self.refresh()
            self.select_name(new)

    def new_folder(self):
        name = simpledialog.askstring(_("新規フォルダ"), _("フォルダ名:"), parent=self)
        if name:
            try:
                os.makedirs(os.path.join(self.path, name), exist_ok=False)
            except OSError as ex:
                messagebox.showerror(_("失敗"), str(ex))
            self.refresh()
            self.select_name(name)

    # ---- ドラッグ中の「ここに落とせます」表示
    def show_drop_hint(self, folder_name, count=1):
        """この画面を落とし先として強調。
        フォルダの上ならそのフォルダを、空いている所なら「ここに入る」点線ブロックを表示。"""
        try:
            self.configure(highlightbackground=C["accent"], highlightcolor=C["accent"])
            if self.is_tiles:
                self.tiles.set_drop_name(folder_name)
                self.tiles.set_placeholder(0 if folder_name else min(count, 12))
            else:
                if folder_name:
                    self._hide_row_placeholder()
                else:
                    self._show_row_placeholder(min(count, 4))
                if self._hint_row != folder_name:
                    self._clear_row_hint()
                    if folder_name and self.tree.exists(folder_name):
                        tags = tuple(t for t in self.tree.item(folder_name, "tags") if t != "drophint")
                        self.tree.item(folder_name, tags=tags + ("drophint",))
                        self._hint_row = folder_name
        except tk.TclError:
            pass

    def _show_row_placeholder(self, k):
        """一覧の最後の行の下に、入る件数分の点線の行を描く。"""
        t = self.tree
        row_h = int(self.app.style.lookup("Treeview", "rowheight") or 24)
        items = t.get_children()
        y = None
        if items:
            bb = t.bbox(items[-1])
            if bb:
                y = bb[1] + bb[3]
        if y is None:
            if items:   # 最後の行が見えていない: 見えている範囲の一番下
                y = t.winfo_height() - row_h * k - 4
            else:       # 空のフォルダ: 見出しのすぐ下
                y = tkfont.nametofont("TkHeadingFont").metrics("linespace") + 12
        h = row_h * k
        y = max(0, min(y, t.winfo_height() - h - 2))
        w = t.winfo_width()
        if w <= 1 or h <= 0:
            return
        if self._ph_canvas is None:
            self._ph_canvas = tk.Canvas(self.tree_frame, bg=C["card"], highlightthickness=0, borderwidth=0)
        c = self._ph_canvas
        sig = (y, w, h, k)
        if getattr(self, "_ph_sig", None) != sig:
            self._ph_sig = sig
            c.delete("all")
            for i in range(k):
                c.create_rectangle(6, i * row_h + 3, w - 6, (i + 1) * row_h - 3,
                                   outline=C["accent"], dash=(6, 4), width=1)
            c.place(in_=t, x=0, y=y, width=w, height=h)
            c.lift()

    def _hide_row_placeholder(self):
        self._ph_sig = None
        if self._ph_canvas is not None:
            try:
                self._ph_canvas.place_forget()
            except tk.TclError:
                pass

    def _clear_row_hint(self):
        if self._hint_row and self.tree.exists(self._hint_row):
            tags = tuple(t for t in self.tree.item(self._hint_row, "tags") if t != "drophint")
            self.tree.item(self._hint_row, tags=tags)
        self._hint_row = None

    def clear_drop_hint(self):
        try:
            self._clear_row_hint()
            self._hide_row_placeholder()
            self.tiles.set_drop_name(None)
            self.tiles.set_placeholder(0)
        except tk.TclError:
            pass

    # ------------------------------------------------ drag & drop
    def on_press(self, e):
        row = self.tree.identify_row(e.y)
        self._drag_items = None
        self._drag_started = False
        self._press_xy = (e.x_root, e.y_root)
        on_item = bool(row) and self.tree.identify_region(e.x, e.y) in ("cell", "tree")
        self._press_name = row if on_item else None
        if on_item:
            # 既に選択済みの行を押したときは選択を保ったままドラッグ可能にする
            if row in self.tree.selection():
                self._drag_items = self.selected_paths()
                if len(self.tree.selection()) > 1:
                    return "break"
                return None
            self._drag_items = [os.path.join(self.path, row)]

    def on_motion(self, e):
        if self._drag_items and not self._drag_started:
            dx, dy = e.x_root - self._press_xy[0], e.y_root - self._press_xy[1]
            if abs(dx) + abs(dy) >= 6:  # 少し動かしたらドラッグ開始
                self._drag_started = True
        if self._drag_items and self._drag_started and OLE_DRAG and self.app.ole_ready \
                and self.app.pointer_outside(e.x_root, e.y_root):
            # ウィンドウの外に出たら Windows 標準のドラッグに切り替える (チャット・メール等に落とせる)
            items = [p for p in self._drag_items if os.path.exists(p)]
            self._drag_items = None
            self._drag_started = False
            self.app.clear_drop_hint()
            self.app.end_ghost()
            try:
                self.view_widget().configure(cursor="")
            except tk.TclError:
                pass
            self.app.start_os_drag(items)
            return
        if self._drag_items and self._drag_started:
            self.app.move_ghost(self, self._drag_items, e.x_root, e.y_root)
            ok = self.app.update_drag_hint(self, e.x_root, e.y_root, getattr(e, "state", 0))
            try:
                self.view_widget().configure(cursor="hand2" if ok else "circle")
            except tk.TclError:
                pass

    def on_release(self, e):
        """ドラッグ&ドロップを処理。ドラッグだった場合 True を返す。"""
        try:
            self.view_widget().configure(cursor="")
        except tk.TclError:
            pass
        items, started = self._drag_items, self._drag_started
        self._drag_items = None
        self._drag_started = False
        self.app.clear_drop_hint()
        self.app.end_ghost()
        if not items or not started:
            return False
        # 表示していた落とし先と同じ判定で実行する
        target = self.app.drag_target(self, items, e.x_root, e.y_root, getattr(e, "state", 0))
        if target:
            dest, move, panes = target
            self.app.run_transfer(items, dest, not move, panes)
        return True


# ---------------------------------------------------------------- main app
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Folder2")
        self.geometry("1280x760")
        self.panes = []
        self.active = None
        self.favorites = []
        cfg = self.load_config()
        self.favorites = [p for p in cfg.get("favorites", []) if isinstance(p, str)]
        # お気に入りの表示名 {フォルダのパス: 表示名}。フォルダ自体の名前は変えない
        fn = cfg.get("fav_names", {})
        self.fav_names = {k: v for k, v in fn.items() if isinstance(k, str) and isinstance(v, str) and v.strip()} \
            if isinstance(fn, dict) else {}
        self.n_panes = min(max(int(cfg.get("panes", 2)), 1), MAX_PANES)
        # 画面1〜4が最後に開いていたフォルダ (終了時に保存し、次回の起動で使う)
        lp = cfg.get("paths", [])
        lp = [x if isinstance(x, str) else "" for x in lp] if isinstance(lp, list) else []
        self.last_paths = (lp + [""] * MAX_PANES)[:MAX_PANES]
        self.settings = dict(DEFAULT_SETTINGS)
        self.settings.update({k: v for k, v in cfg.get("settings", {}).items() if k in DEFAULT_SETTINGS})
        sp = self.settings.get("start_paths")
        sp = [x if isinstance(x, str) else "" for x in sp] if isinstance(sp, list) else []
        self.settings["start_paths"] = (sp + [""] * MAX_PANES)[:MAX_PANES]
        if self.settings.get("language") not in ("ja", "en"):
            self.settings["language"] = "ja"
        global LANG
        LANG = self.settings["language"]
        if self.settings.get("view_mode") not in ("details", "tiles"):
            self.settings["view_mode"] = "details"
        if self.settings.get("tile_size") not in THUMB_SIZES:
            self.settings["tile_size"] = "medium"
        self._jobs = queue.Queue()
        self.ole_ready = False
        self._own_os_drag = None
        self._drop_hwnd = None
        if OLE_DRAG:
            try:
                pythoncom.OleInitialize()
                self.ole_ready = True
            except Exception:  # noqa: BLE001
                log_error("OLE の初期化に失敗 (外とのドラッグは無効):\n" + traceback.format_exc())
            self.after(300, self._register_drop_target)
        self.thumbs = ThumbService(self)
        self.style = setup_theme(self)
        self.icons = {}
        self.big_icons = {}
        self.apply_appearance()

        self.build_ui()
        self.apply_layout(self.n_panes)
        self.bind_all("<F5>", lambda e: self.refresh_active())
        self.bind_all("<Control-r>", lambda e: self.refresh_active())
        self.bind_all("<F6>", lambda e: self.transfer(self.active, copy=False))
        self.bind_all("<Control-F6>", lambda e: self.transfer(self.active, copy=True))
        self.bind_all("<F2>", lambda e: self.active and self.active.rename())
        self.bind_all("<F7>", lambda e: self.active and self.active.new_folder())
        self.bind_all("<F9>", lambda e: self.active and open_in_explorer(self.active.path))
        self.bind_all("<Control-d>", lambda e: self.active and self.add_favorite(self.active.path))
        self.bind_all("<Control-l>", lambda e: self.active and self.active.entry.focus_set())
        self.bind_all("<Tab>", self.next_pane)
        self.bind_all("<Control-comma>", lambda e: self.open_settings())
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(30, self._poll_jobs)
        self._beat = time.time()
        self.after(1000, self._heartbeat)
        threading.Thread(target=self._watchdog, daemon=True).start()
        # フォルダの変化の見張り (ネットワークのフォルダで待たされても画面が固まらないよう別スレッド)
        self._watch_paths = []
        self._watch_stamp = {}
        threading.Thread(target=self._folder_watcher, daemon=True).start()
        self.after(500, self._update_watch_paths)

    def _heartbeat(self):
        self._beat = time.time()
        self.after(1000, self._heartbeat)

    def _watchdog(self):
        # 画面が5秒以上応答しないとき、どこで止まっているかをログに残す
        dumped = False
        while True:
            time.sleep(1)
            stale = time.time() - self._beat > 5
            if stale and not dumped:
                try:
                    with open(LOG_PATH, "a", encoding="utf-8") as f:
                        f.write(time.strftime("[%Y-%m-%d %H:%M:%S] 応答なしを検出:\n"))
                        f.flush()
                        faulthandler.dump_traceback(file=f, all_threads=True)
                except OSError:
                    pass
                dumped = True
            elif not stale:
                dumped = False

    def report_callback_exception(self, etype, value, tb):
        detail = "".join(traceback.format_exception(etype, value, tb))
        log_error(detail)
        messagebox.showerror(_("エラー"), f"{value}" + _("\n\n詳細は folder2_error.log に記録しました。"))

    # ------------------------------------------------ 更新
    def refresh_active(self):
        if self.active:
            self.active.refresh()
        return "break"

    def _update_watch_paths(self):
        # 見張る対象 (今の各画面のフォルダ) を見張り役のスレッドに渡す
        try:
            self._watch_paths = [p.path for p in self.panes if p.path] if self.settings.get("auto_refresh", True) else []
        except Exception:  # noqa: BLE001
            self._watch_paths = []
        self.after(500, self._update_watch_paths)

    def _folder_watcher(self):
        # フォルダの「更新日時」だけを 1.5 秒おきに見る。ファイルが増えた・消えた・名前が変わったときに変わる。
        # 中身は読まないので、ほとんど負荷はかからない。
        while True:
            time.sleep(1.5)
            paths = list(self._watch_paths)
            for path in set(paths):
                try:
                    stamp = os.stat(path).st_mtime_ns
                except OSError:
                    continue
                if self._watch_stamp.get(path) != stamp:
                    self._watch_stamp[path] = stamp
                    self._jobs.put(lambda path=path, stamp=stamp: self._folder_changed(path, stamp))
            for k in list(self._watch_stamp):
                if k not in paths:
                    self._watch_stamp.pop(k, None)

    def _busy_for_refresh(self):
        if self._own_os_drag:
            return True
        if getattr(self, "_os_drop_active", False):
            # 外へ出ていった (DragLeave) 場合に備えて、しばらく動きがなければ解除
            if time.time() - getattr(self, "_os_drop_seen", 0) < 1.0:
                return True
            self._os_drop_active = False
        if any(getattr(p, "_drag_started", False) for p in self.panes):
            return True
        try:
            return self.grab_current() is not None   # 名前の変更などの画面を開いている間
        except Exception:  # noqa: BLE001
            return False

    def _folder_changed(self, path, stamp=None, settle=False):
        if not self.settings.get("auto_refresh", True):
            return
        if self._busy_for_refresh():
            self.after(700, lambda: self._folder_changed(path, stamp, settle))
            return
        done = False
        for p in self.panes:
            if p.path == path and (settle or getattr(p, "_listed_stamp", None) != stamp):
                p.refresh()
                done = True
        if done and not settle:
            # 書き込み中のファイル (スクリーンショットの保存直後など) のサイズやプレビューを追いかけて直す
            self.after(2000, lambda: self._folder_changed(path, None, settle=True))

    def _poll_jobs(self):
        # 裏側の処理の完了通知はここ(画面側のスレッド)で受け取る。
        # 1回あたりの処理時間を区切って、画面が固まらないようにする。
        start = time.perf_counter()
        try:
            while time.perf_counter() - start < 0.025:
                fn = self._jobs.get_nowait()
                try:
                    fn()
                except Exception:  # noqa: BLE001
                    log_error(traceback.format_exc())
        except queue.Empty:
            pass
        self.after(30, self._poll_jobs)

    # ------------------------------------------------ config
    def load_config(self):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                return json.load(f)
        except (OSError, ValueError):
            return {}

    def _current_last_paths(self):
        # 開いている画面は今のフォルダ、閉じた画面 (画面数を減らした分) は最後のフォルダを覚えておく
        for i, p in enumerate(self.panes):
            if i < MAX_PANES and getattr(p, "path", ""):
                self.last_paths[i] = p.path
        return list(self.last_paths)

    def save_config(self):
        try:
            data = {
                "favorites": self.favorites,
                "fav_names": {p: n for p, n in self.fav_names.items() if p in self.favorites},
                "panes": self.n_panes,
                "paths": self._current_last_paths(),
                "settings": self.settings,
            }
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except OSError:
            pass

    # ------------------------------------------------ UI
    def build_ui(self):
        bar = ttk.Frame(self, padding=(12, 8))
        bar.pack(fill="x")
        seg = ttk.Frame(bar, style="Side.TFrame", padding=2)
        seg.pack(side="left")
        self.split_var = tk.IntVar(value=self.n_panes)
        for n in range(1, MAX_PANES + 1):
            ttk.Radiobutton(seg, text=_("{n}画面").format(n=n), value=n, variable=self.split_var, style="Seg.Toolbutton",
                            command=lambda: self.apply_layout(self.split_var.get())).pack(side="left")

        # リストの並べ方 (表示切替)
        vseg = ttk.Frame(bar, style="Side.TFrame", padding=2)
        vseg.pack(side="left", padx=(16, 0))
        self.view_var = tk.StringVar(value=self.settings["view_mode"])
        for val, lab in (("details", "リスト"), ("tiles", "タイル")):
            ttk.Radiobutton(vseg, text=_(lab), value=val, variable=self.view_var, style="Seg.Toolbutton",
                            command=lambda: self.set_view(self.view_var.get())).pack(side="left")
        # タイルの大きさ (タイル表示のときだけ表示)
        self.tile_seg = ttk.Frame(bar, style="Side.TFrame", padding=2)
        self.tile_var = tk.StringVar(value=self.settings["tile_size"])
        for val, lab in (("small", "小"), ("medium", "中"), ("large", "大")):
            ttk.Radiobutton(self.tile_seg, text=_(lab), value=val, variable=self.tile_var, style="Seg.Toolbutton",
                            command=lambda: self.set_view(tile_size=self.tile_var.get())).pack(side="left")
        self._update_tile_seg()

        ttk.Button(bar, text=_("⚙ 設定"), command=self.open_settings).pack(side="right")
        # 操作の記録 (画面には表示しない。内部の状態保持のみ)
        self.msg = tk.StringVar(value="")
        tk.Frame(self, height=1, bg=C["border"]).pack(fill="x")

        body = ttk.PanedWindow(self, orient="horizontal")
        body.pack(fill="both", expand=True)

        # favorites sidebar
        side = ttk.Frame(body, width=210, style="Side.TFrame", padding=(10, 12, 10, 10))
        body.add(side, weight=0)
        ttk.Label(side, text=_("ドライブ"), style="Side.TLabel").pack(anchor="w", pady=(0, 4))
        drv = ttk.Frame(side, style="Side.TFrame")
        drv.pack(fill="x")
        for i, d in enumerate(list_drives()):
            ttk.Button(drv, text=d.rstrip("\\"), width=3, style="Side.TButton",
                       command=lambda d=d: self.open_in_active(d)).grid(row=i // 4, column=i % 4, padx=(0, 2), pady=1)
        ttk.Label(side, text=_("お気に入り"), style="Side.TLabel").pack(anchor="w", pady=(16, 4))
        self.fav_list = FavList(side)
        self.fav_list.pack(fill="both", expand=True)
        self.fav_list.bind("<Double-1>", self.on_fav_open)
        self.fav_list.bind("<Return>", self.on_fav_open)
        self.fav_list.bind("<Button-3>", self.on_fav_context)
        self.fav_list.bind("<Delete>", lambda e: self.remove_favorite())
        self.fav_list.bind("<F2>", self.rename_favorite)
        fb = ttk.Frame(side, style="Side.TFrame")
        fb.pack(fill="x", pady=(6, 0))
        ttk.Button(fb, text=_("＋ 追加"), style="Side.TButton",
                   command=lambda: self.active and self.add_favorite(self.active.path)).pack(side="left")
        ttk.Button(fb, text=_("削除"), style="Side.TButton", command=self.remove_favorite).pack(side="left", padx=2)
        ttk.Button(fb, text="↓", width=2, style="Side.TButton", command=lambda: self.move_fav(1)).pack(side="right")
        ttk.Button(fb, text="↑", width=2, style="Side.TButton", command=lambda: self.move_fav(-1)).pack(side="right")

        # pane area
        self.area = ttk.Frame(body, padding=8)
        body.add(self.area, weight=1)
        self.refresh_fav_list()

    def apply_layout(self, n, paths=None):
        n = min(max(n, 1), MAX_PANES)
        self.n_panes = n
        self.split_var.set(n)
        # 開いている画面はそのまま、新しく増えた画面と起動時は「設定」の起動フォルダを使う
        old_paths = list(paths) if paths is not None else [p.path for p in self.panes]
        for p in self.panes:
            p.destroy()
        self.panes = []
        for w in self.area.winfo_children():
            w.destroy()
        home = os.path.expanduser("~")
        cols = n if n <= 3 else 2
        rows = 1 if n <= 3 else 2
        for i in range(MAX_PANES):  # 前の配置の行・列設定をリセット
            self.area.columnconfigure(i, weight=0, uniform="")
            self.area.rowconfigure(i, weight=0, uniform="")
        for c in range(cols):
            self.area.columnconfigure(c, weight=1, uniform="c")
        for r in range(rows):
            self.area.rowconfigure(r, weight=1, uniform="r")
        for i in range(n):
            if i < len(old_paths) and os.path.isdir(old_paths[i]):
                start = old_paths[i]
            else:
                start = self.default_path(i)
            pane = Pane(self.area, self, start)
            pane.grid(row=i // cols, column=i % cols, sticky="nsew", padx=4, pady=4)
            self.panes.append(pane)
        self.set_active(self.panes[0])
        self.save_config()

    def on_thumb_ready(self):
        # 同じ画像を複数の画面で表示している場合もあるので、タイル表示の画面すべてを更新
        for p in self.panes:
            if p.is_tiles:
                p.tiles.on_thumb()

    def set_view(self, mode=None, tile_size=None):
        new = {}
        if mode and mode != self.settings["view_mode"]:
            new["view_mode"] = mode
        if tile_size and tile_size != self.settings["tile_size"]:
            new["tile_size"] = tile_size
        if new:
            self.apply_settings(new)
        self.view_var.set(self.settings["view_mode"])
        self.tile_var.set(self.settings["tile_size"])
        self._update_tile_seg()

    def _update_tile_seg(self):
        if self.settings["view_mode"] == "tiles":
            if not self.tile_seg.winfo_ismapped():
                self.tile_seg.pack(side="left", padx=(8, 0))
        else:
            self.tile_seg.pack_forget()

    def default_path(self, i):
        """画面 i (0始まり) で開くフォルダ。
        1) 設定の起動フォルダ  2) 前回終了時に開いていたフォルダ  3) ユーザーフォルダ"""
        home = os.path.expanduser("~")
        try:
            p = self.settings["start_paths"][i].strip().strip('"')
        except (IndexError, KeyError, AttributeError):
            p = ""
        if p:
            p = os.path.normpath(os.path.expanduser(p))
            if os.path.isdir(p):
                return p
        try:
            last = self.last_paths[i]
        except (IndexError, AttributeError):
            last = ""
        if last and os.path.isdir(last):
            return last
        return home

    def set_active(self, pane):
        self.active = pane
        # アクティブなペインをアクセント色の枠で示す
        for p in self.panes:
            col = C["accent"] if p is pane else C["border"]
            p.configure(highlightthickness=PANE_BORDER,
                        highlightbackground=col, highlightcolor=col)

    def next_pane(self, e):
        if not self.panes or not self.active:
            return
        if isinstance(e.widget, (tk.Entry, ttk.Entry)):
            return
        i = (self.panes.index(self.active) + 1) % len(self.panes)
        self.set_active(self.panes[i])
        self.panes[i].focus_view()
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
            self.fav_list.insert("end", f"  {self.fav_display_name(p)}")

    def fav_display_name(self, path):
        return self.fav_names.get(path) or os.path.basename(path.rstrip("\\/")) or path

    def rename_favorite(self, _e=None):
        sel = self.fav_list.curselection()
        if not sel:
            return "break"
        i = sel[0]
        path = self.favorites[i]
        new = simpledialog.askstring(_("お気に入りの表示名"), _("表示名 (空欄でフォルダ名に戻す):"),
                                     initialvalue=self.fav_display_name(path), parent=self)
        if new is None:          # キャンセル
            return "break"
        new = new.strip()
        folder_name = os.path.basename(path.rstrip("\\/")) or path
        if new and new != folder_name:
            self.fav_names[path] = new
        else:
            self.fav_names.pop(path, None)
        self.refresh_fav_list()
        self.fav_list.selection_set(i)
        self.save_config()
        return "break"

    def add_favorite(self, path):
        if path and os.path.isdir(path) and path not in self.favorites:
            self.favorites.append(path)
            self.refresh_fav_list()
            self.save_config()
            self.msg.set(f"お気に入りに追加: {path}")

    def remove_favorite(self):
        sel = self.fav_list.curselection()
        if sel:
            self.fav_names.pop(self.favorites[sel[0]], None)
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
            m.add_command(label=_("画面{n}で開く").format(n=n), command=lambda p=p, i=i: p.go(self.favorites[i]))
        m.add_separator()
        m.add_command(label=_("表示名を変更 (F2)"), command=self.rename_favorite)
        m.add_command(label=_("お気に入りから削除"), command=self.remove_favorite)
        m.tk_popup(e.x_root, e.y_root)

    def open_in_active(self, path):
        if self.active:
            self.active.go(path)
            self.active.focus_view()

    # ------------------------------------------------ copy / move
    # ---- アプリ内ドラッグの落とし先と表示
    def drag_target(self, src, items, x_root, y_root, state):
        """(落とし先フォルダ, 移動か, 更新する画面[, 強調用情報]) を返す。落とせない場所なら None。"""
        w = self.winfo_containing(x_root, y_root)
        tp = self.pane_of_widget(w)
        dest, folder, fav_i = None, None, None
        if tp is not None:
            name = tp.item_at(x_root, y_root)
            p = os.path.join(tp.path, name) if name else None
            if p and os.path.isdir(p) and p not in items:
                dest, folder = p, name
            elif tp is not src:
                dest = tp.path
        elif self.is_favorites_widget(w):
            y = y_root - self.fav_list.winfo_rooty()
            i = self.fav_list.nearest(y)
            if 0 <= i < len(self.favorites):
                dest, fav_i = self.favorites[i], i
        if not dest:
            return None
        nd = os.path.normpath(dest)
        for p in items:  # 自分自身の中 / 同じ場所 は不可
            ap = os.path.normpath(p)
            if os.path.isdir(ap) and (nd == ap or nd.startswith(ap + os.sep)):
                return None
        if all(os.path.dirname(os.path.normpath(p)) == nd for p in items):
            return None
        ctrl = bool(state & 0x0004) or win_key_down(0x11)
        move = not ctrl   # ドラッグ&ドロップは常に移動 (Ctrl を押したときだけコピー)
        panes = ([src] if src is not None else []) + ([tp] if tp is not None and tp is not src else [])
        panes += [p for p in self.panes if p not in panes and os.path.normpath(p.path) == nd]
        self._last_target_info = (tp, folder, fav_i)
        return dest, move, panes

    # ---- アプリの外へのドラッグ (Windows 標準のドラッグ&ドロップ)
    def pointer_outside(self, x_root, y_root):
        """カーソルがこのアプリのウィンドウ (タイトルバー含む) の外にあるか。"""
        try:
            x0, y0 = self.winfo_rootx(), self.winfo_rooty()
            w, h = self.winfo_width(), self.winfo_height()
        except tk.TclError:
            return False
        return not (x0 - 8 <= x_root <= x0 + w + 8 and y0 - 40 <= y_root <= y0 + h + 8)

    def start_os_drag(self, paths):
        """選んだファイルを、エクスプローラーと同じ形式でほかのアプリへドラッグする。
        常に「コピー」として渡すので、受け取る側が元のファイルを移動・削除することはない。"""
        if not paths:
            return
        try:
            data = wrap(FileDataObject(paths), iid=pythoncom.IID_IDataObject, useDispatcher=0)
            source = wrap(FileDropSource(), iid=pythoncom.IID_IDropSource, useDispatcher=0)
            self._own_os_drag = paths   # 自分のウィンドウに戻ってきて落とした場合の判定用
            pythoncom.DoDragDrop(data, source, DROPEFFECT_COPY)   # ドロップされるまでここで待つ
        except Exception:  # noqa: BLE001
            log_error("外へのドラッグに失敗:\n" + traceback.format_exc())
        finally:
            self._own_os_drag = None
            self.clear_drop_hint()

    # ---- エクスプローラー等からこのアプリへのドロップ
    def _register_drop_target(self):
        if not (OLE_DRAG and self.ole_ready):
            return
        try:
            self._drop_hwnd = int(self.wm_frame(), 16)
            self._drop_target = wrap(FileDropTarget(self), iid=pythoncom.IID_IDropTarget, useDispatcher=0)
            pythoncom.RegisterDragDrop(self._drop_hwnd, self._drop_target)
        except Exception:  # noqa: BLE001
            self._drop_hwnd = None
            log_error("ドロップ受け付けの登録に失敗:\n" + traceback.format_exc())

    def _os_target(self, paths, key_state, pt, effect):
        """外部からのドラッグの落とし先 (dest, move, panes) と表示用の情報。落とせなければ None。"""
        if not paths:
            return None
        try:
            x, y = int(pt[0]), int(pt[1])
        except (TypeError, ValueError, IndexError):
            return None
        state = 0x0004 if key_state & MK_CONTROL else 0   # Ctrl = コピー
        t = self.drag_target(None, paths, x, y, state)
        if not t:
            return None
        dest, move, panes = t
        if move and not (effect & DROPEFFECT_MOVE) and not getattr(self, "_own_os_drag", None):
            move = False   # 元の場所が移動を許していない (読み取り専用など) → コピー
        return dest, move, panes

    def os_drop_over(self, paths, key_state, pt, effect):
        self._os_drop_active = True     # 外からドラッグ中は自動更新を待つ
        self._os_drop_seen = time.time()
        t = self._os_target(paths, key_state, pt, effect)
        if not t:
            self.clear_drop_hint()
            return DROPEFFECT_NONE
        dest, move, _panes = t
        tp, folder, fav_i = self._last_target_info
        if tp is not None:
            self.set_drop_hint(tp, folder, dest, move, len(paths))
        else:
            self.set_fav_drop_hint(fav_i, dest, move)
        return DROPEFFECT_MOVE if move else DROPEFFECT_COPY

    def os_drop(self, paths, key_state, pt, effect):
        self._os_drop_active = False
        t = self._os_target(paths, key_state, pt, effect)
        self.clear_drop_hint()
        if not t:
            return DROPEFFECT_NONE
        dest, move, panes = t
        # 確認ダイアログ等はドロップ処理が終わってから (相手のアプリを待たせない)
        self.after(10, lambda: self.run_transfer(paths, dest, not move, panes))
        # 相手には「コピー」と返す = 相手側は元ファイルを消さない。移動 (キリトリ) はこのアプリが行う
        return DROPEFFECT_COPY

    # ---- ドラッグ中にマウスに付いてくる半透明の像
    GHOST_OFFSET = (18, 14)   # カーソルの右下にずらす (真下に置くと落とし先の判定を邪魔するため)

    def move_ghost(self, src, items, x_root, y_root):
        x, y = x_root + self.GHOST_OFFSET[0], y_root + self.GHOST_OFFSET[1]
        g = getattr(self, "_ghost", None)
        if g is not None:
            try:
                g.geometry(f"+{x}+{y}")   # 動かすだけ (描き直しはしない)
                return
            except tk.TclError:
                self._ghost = None
        if not items:
            return
        try:
            g = tk.Toplevel(self)
            g.overrideredirect(True)        # 枠・タイトルなし
            g.configure(bg=C["card"])
            try:
                g.attributes("-alpha", 0.65)  # 半透明
                g.attributes("-topmost", True)
            except tk.TclError:
                pass
            self._ghost_refs = []           # 画像が消えないよう参照を持つ
            if src.is_tiles:
                self._build_tile_ghost(g, src, items)
            else:
                self._build_row_ghost(g, items)
            g.geometry(f"+{x}+{y}")
            self._ghost = g
        except tk.TclError:
            log_error(traceback.format_exc())
            self._ghost = None

    def _build_row_ghost(self, g, items):
        """詳細・リスト表示と同じ見た目の行 (選択中の色) を最大4行並べる。"""
        f = tkfont.nametofont("TkDefaultFont")
        row_h = int(self.style.lookup("Treeview", "rowheight") or 24)
        shown = items[:4]
        names = [os.path.basename(os.path.normpath(p)) for p in shown]
        width = min(380, max(180, max(f.measure(n) for n in names) + 64))
        for p, name in zip(shown, names):
            row = tk.Frame(g, bg=C["select"], width=width, height=row_h)
            row.pack_propagate(False)
            row.pack(fill="x")
            icon = self.icons["dir"] if os.path.isdir(p) else self.icons[file_group(name)]
            self._ghost_refs.append(icon)
            kw = {"image": icon, "compound": "left"}
            tk.Label(row, text=name, bg=C["select"], fg=C["text"], font=f, anchor="w",
                     padx=10, **kw).pack(fill="both", expand=True)
        if len(items) > len(shown):
            more = tk.Frame(g, bg=C["card"], width=width, height=row_h)
            more.pack_propagate(False)
            more.pack(fill="x")
            tk.Label(more, text=_("ほか {n} 件").format(n=len(items) - len(shown)), bg=C["card"],
                     fg=C["muted"], font=f, anchor="w", padx=10).pack(fill="both", expand=True)

    def _build_tile_ghost(self, g, src, items):
        """タイル表示と同じ見た目のタイル (選択中の色) を1枚。複数なら右上に件数。"""
        tv = src.tiles
        px, tw, th, lh, f = tv.metrics()
        c = tk.Canvas(g, width=tw, height=th, bg=C["card"], highlightthickness=0, borderwidth=0)
        c.pack()
        c.create_rectangle(3, 3, tw - 3, th - 3, fill=C["select"], outline=C["select"])
        path = items[0]
        name = os.path.basename(os.path.normpath(path))
        cx, cy = tw // 2, 10 + px // 2
        img = None
        is_dir = os.path.isdir(path)
        if not is_dir:
            try:
                st = os.stat(path)
                img = self.thumbs.get(ThumbService.key(path, st.st_mtime, st.st_size, px))
            except OSError:
                img = None
        if img is not None:
            self._ghost_refs.append(img)
            iw, ih = img.width(), img.height()
            c.create_image(cx, cy, image=img)
            c.create_rectangle(cx - iw // 2 - 1, cy - ih // 2 - 1, cx + (iw + 1) // 2, cy + (ih + 1) // 2,
                               outline=C["border"])
        else:
            icon = self.big_icons["dir"] if is_dir else self.big_icons[file_group(name)]
            self._ghost_refs.append(icon)
            c.create_image(cx, cy, image=icon)
            if not is_dir:
                tv._draw_ext(cx, cy, icon.width(), name, canvas=c)
        c.create_text(tw // 2, 18 + px, text=tv._label(name, tw - 12, f), width=tw - 12, anchor="n",
                      justify="center", font=f, fill=C["text"])
        if len(items) > 1:  # 件数バッジ
            txt = str(len(items))
            r = max(11, (f.measure(txt) + 12) // 2)
            bx, by = tw - r - 6, r + 6
            c.create_oval(bx - r, by - r, bx + r, by + r, fill=C["accent"], outline=C["accent"])
            c.create_text(bx, by, text=txt, fill="#FFFFFF", font=f)

    def end_ghost(self):
        g = getattr(self, "_ghost", None)
        self._ghost = None
        self._ghost_refs = []
        if g is not None:
            try:
                g.destroy()
            except tk.TclError:
                pass

    def update_drag_hint(self, src, x_root, y_root, state):
        t = self.drag_target(src, src._drag_items or [], x_root, y_root, state)
        if not t:
            self.clear_drop_hint()
            return False
        dest, move, _panes = t
        tp, folder, fav_i = self._last_target_info
        if tp is not None:
            self.set_drop_hint(tp, folder, dest, move, len(src._drag_items or []))
        else:
            self.set_fav_drop_hint(fav_i, dest, move)
        return True

    def set_drop_hint(self, pane, folder, dest, move, count=1):
        for p in self.panes:
            if p is not pane:
                p.clear_drop_hint()
        self.fav_list.set_drop_index(None)
        self._neutral_borders()   # ドラッグ中は落とし先だけを色付きの枠に
        pane.show_drop_hint(folder, count)

    def set_fav_drop_hint(self, i, dest, move):
        for p in self.panes:
            p.clear_drop_hint()
        self._neutral_borders()
        self.fav_list.set_drop_index(i)

    def _neutral_borders(self):
        for p in self.panes:
            try:
                p.configure(highlightbackground=C["border"], highlightcolor=C["border"])
            except tk.TclError:
                pass

    def clear_drop_hint(self):
        for p in self.panes:
            p.clear_drop_hint()
        try:
            self.fav_list.set_drop_index(None)
        except (tk.TclError, AttributeError):
            pass
        if self.active is not None:
            self.set_active(self.active)

    def transfer(self, src_pane, copy):
        if not src_pane or len(self.panes) < 2:
            messagebox.showinfo(_("画面が1つです"), _("コピー/移動先として使う画面を増やしてください (2画面以上)。"))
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
        if not os.path.isdir(dest_dir):
            # 開いていたフォルダが別の場所で名前変更・削除された場合など
            messagebox.showwarning(_("移動先のフォルダが見つかりません"),
                                   _("移動先のフォルダが見つかりません:\n{p}\n\n名前が変わったか、削除された可能性があります。").format(p=dest_dir))
            for p in panes_to_refresh:
                try:
                    p.refresh()
                except tk.TclError:
                    pass
            return
        verb = "コピー" if copy else "移動"
        verb_t = _(verb)
        # 自分自身/子孫への移動を防ぐ
        for p in items:
            ap, ad = os.path.abspath(p), os.path.abspath(dest_dir)
            if os.path.isdir(p) and (ad == ap or ad.startswith(ap + os.sep)):
                messagebox.showwarning(_("できません"), _("フォルダ自身の中へは{verb}できません:\n{p}").format(verb=verb_t.lower() if LANG == "en" else verb_t, p=p))
                return
            if os.path.dirname(ap) == ad and not copy:
                return  # 同じ場所への移動は何もしない
        if len(items) > 20 or (not copy and len(items) > 1):
            if not messagebox.askyesno(_("{verb}の確認").format(verb=verb_t),
                                       _("{n} 件を\n{dest}\nへ{verb}しますか？").format(n=len(items), dest=dest_dir, verb=verb_t)):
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
                messagebox.showerror(_("エラー"), "\n".join(errors[:10]))
            else:
                self.msg.set(f"{len(items)} 件を{verb}しました → {dest_dir}")

        threading.Thread(target=work, daemon=True).start()

    # ------------------------------------------------ appearance / settings
    def apply_appearance(self):
        size = int(self.settings["font_size"])
        families = set(tkfont.families(self))
        family = next((f for f in UI_FONTS if f in families), None)
        for name in ("TkDefaultFont", "TkTextFont", "TkHeadingFont", "TkMenuFont", "TkFixedFont"):
            try:
                kw = {"size": size}
                if family and name != "TkFixedFont":
                    kw["family"] = family
                if name == "TkHeadingFont":
                    kw["weight"] = "normal"
                tkfont.nametofont(name).configure(**kw)
            except tk.TclError:
                pass
        f = tkfont.nametofont("TkDefaultFont")
        line = f.metrics("linespace")
        icon_px = max(16, int(line * 1.05))
        row_h = max(line, icon_px) + 10   # 一覧の行の高さ (お気に入りも同じ)
        self.style.configure("Treeview", font=f, rowheight=row_h)
        self.style.configure("Treeview.Heading", font=tkfont.nametofont("TkHeadingFont"))
        self.icons = make_icons(icon_px)
        tpx = THUMB_SIZES.get(self.settings.get("tile_size"), 144)
        self.big_icons = make_icons(int(tpx * 0.55), pad=False)
        # お気に入り: ファイル一覧と同じ行の高さ
        self.style.configure("Fav.Treeview", font=f, rowheight=row_h, background=C["side"],
                             fieldbackground=C["side"], foreground=C["text"], borderwidth=0, indent=0)
        self.style.map("Fav.Treeview", background=[("selected", C["select"])],
                       foreground=[("selected", C["text"])])
        try:
            self.option_add("*Menu.font", f)
        except tk.TclError:
            pass

    def apply_settings(self, new):
        global LANG
        lang_changed = "language" in new and new["language"] != self.settings.get("language")
        self.settings.update(new)
        LANG = self.settings.get("language", "ja")
        self.apply_appearance()
        if lang_changed:
            self.rebuild_ui()   # 文言を切り替えるため画面を作り直す (開いているフォルダはそのまま)
        else:
            for p in self.panes:
                p.apply_view()
                p.refresh()
        self.save_config()

    def rebuild_ui(self):
        paths = [p.path for p in self.panes]
        active_i = self.panes.index(self.active) if self.active in self.panes else 0
        for w in self.winfo_children():
            w.destroy()
        self.panes = []
        self.active = None
        self.build_ui()
        self.apply_layout(self.n_panes, paths=paths)
        if 0 <= active_i < len(self.panes):
            self.set_active(self.panes[active_i])

    def open_settings(self):
        if getattr(self, "_settings_win", None) and self._settings_win.winfo_exists():
            self._settings_win.lift()
            return
        win = tk.Toplevel(self)
        self._settings_win = win
        win.title(_("設定"))
        win.transient(self)
        win.resizable(False, False)
        win.configure(bg=C["bg"])
        frm = ttk.Frame(win, padding=(24, 20))
        frm.pack(fill="both", expand=True)

        v_hidden = tk.BooleanVar(value=self.settings["show_hidden"])
        v_auto = tk.BooleanVar(value=self.settings.get("auto_refresh", True))
        v_size = tk.StringVar(value=str(self.settings["font_size"]))
        langs = (("ja", "日本語"), ("en", "English"))
        v_lang = tk.StringVar(value=dict(langs).get(self.settings.get("language", "ja"), "日本語"))

        r = 0
        title_font = tkfont.nametofont("TkDefaultFont").copy()
        title_font.configure(size=int(self.settings["font_size"]) + 5)
        ttk.Label(frm, text=_("設定"), font=title_font).grid(row=r, column=0, sticky="w", pady=(0, 12))
        r += 1
        ttk.Label(frm, text=_("表示"), style="Muted.TLabel").grid(row=r, column=0, sticky="w", pady=(0, 4))
        r += 1
        ttk.Checkbutton(frm, text=_("不可視ファイル (隠しファイル) を表示する"), variable=v_hidden).grid(
            row=r, column=0, columnspan=3, sticky="w", pady=2)
        r += 1
        ttk.Checkbutton(frm, text=_("フォルダの中身が変わったら自動で一覧に反映する"), variable=v_auto).grid(
            row=r, column=0, columnspan=3, sticky="w", pady=2)
        r += 1
        ttk.Separator(frm).grid(row=r, column=0, columnspan=3, sticky="ew", pady=14)
        r += 1
        # 文字の大きさ (プルダウン)
        ttk.Label(frm, text=_("文字の大きさ")).grid(row=r, column=0, sticky="w", pady=4)
        sf = ttk.Frame(frm)
        sf.grid(row=r, column=1, columnspan=2, sticky="w", padx=6)
        size_box = ttk.Combobox(sf, textvariable=v_size, values=[str(n) for n in range(8, 25)],
                                state="readonly", width=5)
        size_box.pack(side="left")
        ttk.Label(sf, text="pt", style="Muted.TLabel").pack(side="left", padx=(6, 0))
        r += 1
        # 言語 (プルダウン)
        ttk.Label(frm, text=_("言語")).grid(row=r, column=0, sticky="w", pady=4)
        lang_box = ttk.Combobox(frm, textvariable=v_lang, values=[lab for _k, lab in langs],
                                state="readonly", width=12)
        lang_box.grid(row=r, column=1, sticky="w", padx=6)
        r += 1
        ttk.Separator(frm).grid(row=r, column=0, columnspan=3, sticky="ew", pady=14)
        r += 1
        ttk.Label(frm, text=_("起動時・画面を増やしたときに開くフォルダ"), style="Muted.TLabel").grid(
            row=r, column=0, columnspan=3, sticky="w", pady=(0, 2))
        r += 1
        home = os.path.expanduser("~")
        ttk.Label(frm, text=_("空欄の場合は前回終了時のフォルダ (無ければ {home}) を開きます").format(home=home),
                  style="Muted.TLabel").grid(row=r, column=0, columnspan=3, sticky="w", pady=(0, 6))
        r += 1
        v_starts = []
        for i in range(MAX_PANES):
            v = tk.StringVar(value=self.settings["start_paths"][i])
            v_starts.append(v)
            ttk.Label(frm, text=_("画面{n}").format(n=i + 1)).grid(row=r, column=0, sticky="w", pady=2)
            ttk.Entry(frm, textvariable=v, width=42).grid(row=r, column=1, sticky="ew", padx=6, pady=2)
            rowf = ttk.Frame(frm)
            rowf.grid(row=r, column=2, sticky="w")

            def browse(v=v, i=i):
                init = v.get().strip() or (self.panes[i].path if i < len(self.panes) else home)
                d = filedialog.askdirectory(parent=win, initialdir=init if os.path.isdir(init) else home,
                                            title=_("画面{n}で開くフォルダ").format(n=i + 1))
                if d:
                    v.set(os.path.normpath(d))

            def use_current(v=v, i=i):
                # その行の画面 (画面1なら画面1) で今開いているフォルダを入れる。
                # 画面数を減らして閉じている画面は、最後に開いていたフォルダを入れる
                path = self.panes[i].path if i < len(self.panes) else self._current_last_paths()[i]
                if path:
                    v.set(path)
                else:
                    messagebox.showinfo(_("今のフォルダ"), _("画面{n}はまだフォルダを開いたことがありません").format(n=i + 1),
                                        parent=win)

            ttk.Button(rowf, text=_("参照…"), style="Outline.TButton", command=browse).pack(side="left")
            ttk.Button(rowf, text=_("今のフォルダ"), command=use_current).pack(side="left", padx=2)
            ttk.Button(rowf, text="×", width=2, command=lambda v=v: v.set("")).pack(side="left")
            r += 1

        def collect():
            lang = next((k for k, lab in langs if lab == v_lang.get()), "ja")
            try:
                size = min(24, max(8, int(v_size.get())))
            except ValueError:
                size = DEFAULT_SETTINGS["font_size"]
            return {"show_hidden": v_hidden.get(), "auto_refresh": v_auto.get(), "font_size": size,
                    "language": lang, "start_paths": [v.get().strip().strip('"') for v in v_starts]}

        def validate():
            bad = [_("画面{n}").format(n=i + 1) + f": {v.get().strip()}" for i, v in enumerate(v_starts)
                   if v.get().strip() and not os.path.isdir(os.path.expanduser(v.get().strip().strip('"')))]
            if bad:
                return messagebox.askyesno(
                    _("フォルダが見つかりません"),
                    _("次のフォルダが見つかりません:\n") + "\n".join(bad)
                    + _("\n\n見つからない場合は前回終了時のフォルダ (無ければユーザーフォルダ) を開きます。このまま保存しますか？"),
                    parent=win)
            return True

        def ok():
            if validate():
                win.destroy()
                self.apply_settings(collect())

        def apply_only():
            if validate():
                new = collect()
                if new["language"] != self.settings.get("language"):
                    win.destroy()                 # 言語が変わると画面を作り直すので開き直す
                    self.apply_settings(new)
                    self.after(50, self.open_settings)
                else:
                    self.apply_settings(new)

        def reset():
            v_hidden.set(DEFAULT_SETTINGS["show_hidden"])
            v_auto.set(DEFAULT_SETTINGS["auto_refresh"])
            v_size.set(str(DEFAULT_SETTINGS["font_size"]))
            for v in v_starts:
                v.set("")

        btns = ttk.Frame(frm)
        btns.grid(row=r, column=0, columnspan=3, sticky="ew", pady=(22, 0))
        ttk.Button(btns, text=_("初期値に戻す"), command=reset).pack(side="left")
        ttk.Button(btns, text="OK", style="Accent.TButton", command=ok).pack(side="right", padx=(4, 0))
        ttk.Button(btns, text=_("適用"), style="Outline.TButton", command=apply_only).pack(side="right", padx=4)
        ttk.Button(btns, text=_("キャンセル"), style="Outline.TButton", command=win.destroy).pack(side="right", padx=4)
        win.bind("<Escape>", lambda e: win.destroy())

    def on_close(self):
        self.save_config()
        if OLE_DRAG and self._drop_hwnd:
            try:
                pythoncom.RevokeDragDrop(self._drop_hwnd)
            except Exception:  # noqa: BLE001
                pass
        self.destroy()


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        # ビルド確認用: 部品が同梱されているかを書き出して終了 (画面は出さない)
        i = sys.argv.index("--selftest")
        out = sys.argv[i + 1] if len(sys.argv) > i + 1 else os.path.join(APP_DIR, "selftest.txt")
        with open(out, "w", encoding="utf-8") as f:
            f.write(f"ok version={APP_VERSION} pil={HAS_PIL} ole={OLE_DRAG} frozen={getattr(sys, 'frozen', False)}\n")
        sys.exit(0)
    App().mainloop()
