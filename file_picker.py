"""Local file paths from desktop file managers and a searchable Tk file chooser."""
import ctypes
import os
import queue
import re
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import ttk
from urllib.parse import unquote, urlsplit


def local_path(value):
    value = value.strip().strip('"')
    if value.lower().startswith("file:"):
        uri = urlsplit(value)
        value = unquote(uri.path)
        if uri.netloc and uri.netloc.lower() != "localhost":
            if os.name != "nt":
                return None
            value = "//" + uri.netloc + value
        elif os.name == "nt" and len(value) > 2 and value[0] == "/" and value[2] == ":":
            value = value[1:]
    if not value or "\x00" in value or "://" in value:
        return None
    return Path(value).expanduser()


def clipboard_files(widget):
    if sys.platform == "win32":
        from ctypes import wintypes
        user, shell = ctypes.windll.user32, ctypes.windll.shell32
        user.GetClipboardData.argtypes = [wintypes.UINT]
        user.GetClipboardData.restype = wintypes.HANDLE
        query = shell.DragQueryFileW
        query.argtypes = [wintypes.HANDLE, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
        query.restype = wintypes.UINT
        if user.IsClipboardFormatAvailable(15) and user.OpenClipboard(None):
            try:
                handle = user.GetClipboardData(15)  # CF_HDROP from Explorer
                if handle:
                    paths = []
                    for i in range(query(handle, 0xffffffff, None, 0)):
                        buf = ctypes.create_unicode_buffer(query(handle, i, None, 0) + 1)
                        query(handle, i, buf, len(buf))
                        paths.append(Path(buf.value))
                    if paths:
                        return paths
            finally:
                user.CloseClipboard()
    else:
        for mime in ("text/uri-list", "x-special/gnome-copied-files",
                     "x-special/mate-copied-files", "x-special/peony-copied-files"):
            try:
                data = widget.selection_get(selection="CLIPBOARD", type=mime)
            except tk.TclError:
                continue
            # Tk 8.6 can expose non-text X11 targets as a Tcl list of hex bytes.
            if re.fullmatch(r"(?:0x[0-9a-fA-F]{1,2}\s*)+", data):
                data = bytes(int(v, 16) for v in data.split()).decode("utf-8", "replace")
            uris = [v for v in data.splitlines() if v.lower().startswith("file:")]
            if uris:
                return [p for uri in uris if (p := local_path(uri))]
    try:
        text = widget.clipboard_get()
    except tk.TclError:
        return []
    try:
        return [p for line in text.splitlines() if (p := local_path(line)) and p.exists()]
    except (OSError, ValueError, RuntimeError):
        return []


class FilePicker(tk.Toplevel):
    def __init__(self, parent, initial, save=False):
        super().__init__(parent)
        self.save = save
        self.result = None
        self.pending = None
        self.stop = threading.Event()
        self.directory = initial if initial.is_dir() else initial.parent
        self.directory = self.directory.resolve() if self.directory.is_dir() else Path.home()
        self.title("保存 Word 文档" if save else "打开 PDF")
        self.geometry("690x465")
        self.minsize(440, 330)
        self.transient(parent)
        self.columnconfigure(1, weight=1)
        self.rowconfigure(2, weight=1)
        self.address = tk.StringVar(value=str(self.directory))
        self.keyword = tk.StringVar()
        self.filename = tk.StringVar(value=initial.name if save else "")
        self.status = tk.StringVar()
        ttk.Button(self, text="上一级", command=lambda: self.navigate(self.directory.parent)).grid(row=0, column=0, padx=6, pady=8)
        address = ttk.Entry(self, textvariable=self.address)
        address.grid(row=0, column=1, sticky="ew")
        address.bind("<Return>", self.go)
        address.bind("<Control-v>", self.paste_address)
        address.bind("<Control-l>", self.focus_address)
        self.address_entry = address
        self.bind("<Control-l>", self.focus_address)
        ttk.Button(self, text="前往", command=self.go).grid(row=0, column=2, padx=6)
        ttk.Label(self, text="搜索文件").grid(row=1, column=0)
        search = ttk.Entry(self, textvariable=self.keyword)
        search.grid(row=1, column=1, columnspan=2, padx=(0, 6), sticky="ew")
        self.tree = ttk.Treeview(self, columns=("kind",), selectmode="browse")
        self.tree.heading("#0", text="文件名 / 相对路径")
        self.tree.heading("kind", text="类型")
        self.tree.column("kind", width=70, stretch=False)
        self.tree.grid(row=2, column=0, columnspan=3, sticky="nsew", padx=(6, 20), pady=6)
        scroll = ttk.Scrollbar(self, command=self.tree.yview)
        scroll.grid(row=2, column=2, sticky="nse", padx=4, pady=6)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.bind("<Double-1>", self.activate)
        self.tree.bind("<Return>", self.activate)
        if save:
            ttk.Label(self, text="文件名").grid(row=3, column=0)
            name = ttk.Entry(self, textvariable=self.filename)
            name.grid(row=3, column=1, columnspan=2, sticky="ew", padx=(0,6))
            name.bind("<Return>", lambda event: self.accept())
            self.tree.bind("<<TreeviewSelect>>", self.selected_name)
        ttk.Label(self, textvariable=self.status).grid(row=4, column=0, columnspan=2, sticky="w", padx=8)
        ttk.Button(self, text="保存" if save else "打开", command=self.accept).grid(row=4, column=2, padx=6, pady=6)
        self.keyword.trace_add("write", self.refresh)
        self.bind("<Escape>", lambda e: self.destroy())
        self.refresh()
        search.focus_set()
        self.grab_set()

    def focus_address(self, event):
        self.address_entry.focus_set()
        self.address_entry.select_range(0, "end")
        return "break"

    def paste_address(self, event):
        paths = clipboard_files(self)
        if len(paths) == 1:
            self.address.set(str(paths[0]))
            return "break"

    def go(self, event=None):
        path = local_path(self.address.get())
        if path:
            self.navigate(self.directory / path)
        return "break"

    def navigate(self, path):
        if path.is_dir():
            self.directory = path.resolve()
            self.address.set(str(self.directory))
            self.keyword.set("")
        elif path.is_file() and not self.save and path.suffix.lower() == ".pdf":
            self.finish(path)
        elif self.save and path.parent.is_dir() and path.suffix.lower() == ".docx":
            self.navigate(path.parent)
            self.filename.set(path.name)
        else:
            self.status.set("路径无效，请检查文件夹地址。")

    def refresh(self, *_):
        self.stop.set()
        if self.pending is not None:
            self.after_cancel(self.pending)
        self.tree.delete(*self.tree.get_children())
        self.stop = threading.Event()
        self.status.set("正在读取文件…" if not self.keyword.get() else "正在搜索当前文件夹及其子文件夹…")
        self.pending = self.after(160, self.list_files)

    def list_files(self):
        directory, term = self.directory, self.keyword.get().strip().casefold()
        suffix = ".docx" if self.save else ".pdf"
        stop, results = self.stop, queue.Queue()

        def scan():
            try:
                if term:
                    count = 0
                    for folder, _, files in os.walk(directory):
                        if stop.is_set():
                            return
                        for name in sorted(files):
                            if name.casefold().endswith(suffix) and term in name.casefold():
                                results.put((Path(folder)/name, False))
                                count += 1
                                if count == 500:
                                    results.put("已显示前 500 项，可继续输入以缩小范围。")
                                    return
                else:
                    entries = [(p, p.is_dir()) for p in directory.iterdir()]
                    for p, is_dir in sorted(entries, key=lambda v: (not v[1], v[0].name.casefold())):
                        if stop.is_set():
                            return
                        if is_dir or p.suffix.casefold() == suffix:
                            results.put((p, is_dir))
                results.put("没有匹配的文件" if term else "可在地址栏粘贴文件夹路径后按回车")
            except OSError as exc:
                results.put(str(exc))

        def display():
            if stop.is_set():
                return
            for _ in range(100):
                try:
                    item = results.get_nowait()
                except queue.Empty:
                    break
                if isinstance(item, str):
                    count = len(self.tree.get_children())
                    self.status.set(f"找到 {count} 个文件" if term and count and item == "没有匹配的文件" else item)
                    self.pending = None
                    return
                p, is_dir = item
                self.tree.insert("", "end", iid=str(p), text=str(p.relative_to(directory)),
                                 values=("文件夹" if is_dir else suffix[1:].upper(),))
            self.pending = self.after(35, display)
        threading.Thread(target=scan, daemon=True).start()
        display()

    def selected_name(self, event):
        if self.tree.selection():
            path = Path(self.tree.selection()[0])
            if path.is_file():
                self.filename.set(str(path.relative_to(self.directory)))

    def activate(self, event=None):
        if self.tree.selection():
            path = Path(self.tree.selection()[0])
            if path.is_dir():
                self.navigate(path)
            else:
                self.finish(path)
        return "break"

    def accept(self):
        if self.address.get() != str(self.directory):
            self.go()
            return
        if self.save:
            name = self.filename.get().strip()
            if not name:
                self.status.set("请输入文件名")
                return
            path = self.directory / name
            if path.parent.is_dir():
                self.finish(path if path.suffix.lower() == ".docx" else Path(str(path) + ".docx"))
            else:
                self.status.set("保存文件夹不存在")
        else:
            self.activate()

    def finish(self, path):
        self.result = path
        self.destroy()

    def destroy(self):
        self.stop.set()
        if self.pending is not None:
            self.after_cancel(self.pending)
        super().destroy()
