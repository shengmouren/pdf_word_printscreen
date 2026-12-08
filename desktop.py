import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk
from tkinterdnd2 import COPY, DND_FILES, REFUSE_DROP, TkinterDnD

from file_picker import FilePicker, clipboard_files, local_path
from screenshot_tools import CaptureTools


AUTO_KAI = "自动匹配"
BODY_SCOPE = "仅正文"
ALL_KAI = "全篇楷体"
PICK_FONT = "选择本机字体"


class Window:
    def __init__(self, root):
        self.root = root
        root.title("本地 PDF 转 Word")
        root.minsize(660, 550)
        root.configure(bg="#f1f4f6")
        root.protocol("WM_DELETE_WINDOW", self.close)
        self.events = queue.Queue()
        self.busy = False
        self.source = tk.StringVar()
        self.output = tk.StringVar()
        self.mode = tk.StringVar(value="editable")
        self.force = tk.BooleanVar()
        self.kai = tk.BooleanVar()
        self.font_scope = tk.StringVar(value=BODY_SCOPE)
        self.kai_font = tk.StringVar(value=PICK_FONT)
        self.source.trace_add("write", self.reset_kai)
        self.status = tk.StringVar(value="请选择 PDF 文件")
        self.last_file = None
        self.font = "Microsoft YaHei UI" if sys.platform == "win32" else "Noto Sans CJK SC"
        root.option_add("*Font", (self.font, 10))
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TButton", padding=(14, 7), font=(self.font, 10))
        style.configure("Accent.TButton", background="#155c56", foreground="white", borderwidth=0)
        style.map("Accent.TButton", background=[("disabled", "#697e7a"), ("active", "#124d48")])
        style.configure("TProgressbar", troughcolor="#e4eae9", background="#228477", borderwidth=0)
        hero = tk.Frame(root, bg="#173d3b", padx=28, pady=18)
        hero.pack(fill="x")
        tk.Label(hero, text="PDF 转 Word", font=(self.font, 22, "bold"), bg="#173d3b",
                 fg="white").pack(anchor="w")
        tk.Label(hero, text="将 PDF 拖入窗口，或复制文件后按 Ctrl+V", fg="#d3e6e2",
                 bg="#173d3b").pack(anchor="w")
        body = tk.Frame(root, bg="white", padx=20, pady=12)
        body.pack(fill="both", expand=True, padx=20, pady=(14, 0))
        body.columnconfigure(0, weight=1)
        self.controls = []
        for i, (label, var, action) in enumerate([("源 PDF", self.source, self.browse_pdf),
                                                  ("保存为", self.output, self.browse_output)]):
            tk.Label(body, text=label, bg="white", fg="#233d3b",
                     font=(self.font, 10, "bold")).grid(row=i*2, column=0, sticky="w")
            entry = ttk.Entry(body, textvariable=var, width=42)
            entry.bind("<Control-v>", self.paste)
            if i == 1:
                self.output_entry = entry
            entry.grid(row=i*2+1, column=0, sticky="ew", padx=(0, 8), ipady=4, pady=(2, 8))
            button = ttk.Button(body, text="选择 / 搜索…" if i == 0 else "更改位置…", command=action)
            button.grid(row=i*2+1, column=1, pady=(2, 8))
            self.controls.extend([entry, button])
        tk.Label(body, text="转换方式", bg="white", fg="#233d3b",
                 font=(self.font, 10, "bold")).grid(row=4, column=0, sticky="w")
        for idx, (value, label) in enumerate([("editable", "连续正文  ·  可编辑段落、图片和表格"),
                                              ("visual", "保留原貌  ·  每页作为整图放入 Word")]):
            radio = tk.Radiobutton(body, text=label, value=value, variable=self.mode, bg="white",
                                   activebackground="white", anchor="w")
            radio.grid(row=5+idx, column=0, columnspan=2, sticky="w")
            self.controls.append(radio)
        check = tk.Checkbutton(body, text="强制所有页面使用 OCR", variable=self.force,
                               bg="white", activebackground="white")
        check.grid(row=7, column=0, sticky="w", pady=(5, 0))
        self.controls.append(check)
        font_row = tk.Frame(body, bg="white")
        font_row.grid(row=8,column=0,columnspan=2,sticky="w")
        self.kai_check = tk.Checkbutton(font_row,text="指定中文字体",
                                        variable=self.kai,bg="white",activebackground="white")
        self.kai_check.pack(side="left")
        self.scope_list = ttk.Combobox(font_row,textvariable=self.font_scope,values=[BODY_SCOPE,ALL_KAI],width=9,state="disabled")
        self.scope_list.pack(side="left",padx=(6,0))
        self.font_scope.trace_add("write",lambda *_: self.kai_font.set(PICK_FONT if self.font_scope.get()==BODY_SCOPE else AUTO_KAI))
        self.kai_list = ttk.Combobox(font_row, textvariable=self.kai_font, width=17, state="disabled",
                                     values=[AUTO_KAI], postcommand=self.list_kai_fonts)
        self.kai_list.pack(side="left", padx=8)
        self.mode.trace_add("write",lambda *_: self.font_control())
        self.kai.trace_add("write",lambda *_: self.font_control())
        tk.Label(body, text="连续正文会合并自然段。修改文字时，图片和表格随正文重新分页。",
                 bg="white", fg="#516763", font=(self.font, 9)).grid(row=9, column=0,
                                                                  columnspan=2, sticky="w")
        self.capture_tools=CaptureTools(root)
        buttons=ttk.Frame(body)
        buttons.grid(row=10,column=0,columnspan=2,sticky="w",pady=(8,0))
        shortcut="Ctrl+Alt+S" if self.capture_tools.hotkey.available else "窗口内 Ctrl+Alt+S"
        ttk.Button(buttons,text=f"区域截图 ({shortcut})",command=self.capture_tools.capture).pack(side="left")
        ttk.Button(buttons,text="图片文件取字…",command=self.capture_tools.open_image).pack(side="left",padx=6)
        ttk.Button(buttons,text="剪贴板图片取字",command=self.capture_tools.paste_image).pack(side="left")
        footer = tk.Frame(root, bg="#f1f4f6")
        footer.pack(fill="x", padx=20, pady=14)
        tk.Label(footer, textvariable=self.status, bg="#f1f4f6", fg="#233d3b",
                 anchor="w").pack(fill="x")
        self.bar = ttk.Progressbar(footer, maximum=100)
        self.bar.pack(fill="x", pady=(4, 10))
        self.start_button = ttk.Button(footer, text="转换为 Word", command=self.start, style="Accent.TButton")
        self.start_button.pack(side="right")
        self.open_button = ttk.Button(footer, text="打开结果", command=self.open_file, state="disabled")
        self.open_button.pack(side="right", padx=8)
        self.folder_button = ttk.Button(footer, text="打开输出文件夹", command=lambda: self.open_file(folder=True), state="disabled")
        self.folder_button.pack(side="left")
        root.drop_target_register(DND_FILES)
        root.dnd_bind("<<Drop>>", self.drop)
        root.bind("<Control-v>", self.paste)

    def font_control(self):
        enabled = self.mode.get()=="editable" and not self.busy
        self.kai_check.configure(state="normal" if enabled else "disabled")
        self.kai_list.configure(state="readonly" if enabled and self.kai.get() else "disabled")
        self.scope_list.configure(state="readonly" if enabled and self.kai.get() else "disabled")

    def reset_kai(self, *_):
        self.kai.set(False)
        self.font_scope.set(BODY_SCOPE)

    def list_kai_fonts(self):
        from font_match import KAI_NAMES, catalog, ordinary
        catalog.cache_clear()
        if self.font_scope.get()==BODY_SCOPE:
            installed = {f.name for f in catalog() if f.cjk and ordinary(f)}
            values = [PICK_FONT,*sorted(installed)]
        else:
            installed = {face.kai for face in catalog()}
            values = [AUTO_KAI, *(name for name in KAI_NAMES if name in installed)]
        self.kai_list.configure(values=values)
        if self.kai_font.get() not in values:
            self.kai_font.set(values[0])

    def choose(self, initial, save=False):
        picker = FilePicker(self.root, initial, save)
        self.root.wait_window(picker)
        return picker.result

    def use_pdf(self, path):
        self.source.set(str(path))
        self.output.set(str(path.with_suffix(".docx")))
        self.status.set("文件已就绪")

    def receive(self, paths):
        if self.busy:
            return False
        if len(paths) == 1 and paths[0].is_dir():
            selected = self.choose(paths[0])
            if selected:
                self.use_pdf(selected)
            return True
        if len(paths) != 1 or not paths[0].is_file() or paths[0].suffix.casefold() != ".pdf":
            self.status.set("请一次选择一个 PDF 文件")
            return False
        self.use_pdf(paths[0].resolve())
        return True

    def drop(self, event):
        paths = [p for item in self.root.tk.splitlist(event.data) if (p := local_path(item))]
        return COPY if self.receive(paths) else REFUSE_DROP

    def paste(self, event):
        if self.busy or event.widget.winfo_toplevel() != self.root:
            return
        paths = clipboard_files(self.root)
        if not paths:
            return
        if event.widget == self.output_entry and len(paths) == 1 and paths[0].suffix.lower() == ".docx":
            self.output.set(str(paths[0]))
        elif event.widget == self.output_entry and len(paths) == 1 and paths[0].is_dir():
            name = Path(self.output.get()).name
            if not name and self.source.get():
                name = Path(self.source.get()).with_suffix(".docx").name
            self.output.set(str(paths[0] / name))
        else:
            self.receive(paths)
        return "break"

    def browse_pdf(self):
        path = self.choose(Path(self.source.get()) if self.source.get() else Path.home())
        if path:
            self.use_pdf(path)

    def browse_output(self):
        path = self.choose(Path(self.output.get()) if self.output.get() else Path.home() / "文档.docx", save=True)
        if path:
            self.output.set(path)

    def start(self):
        source = local_path(self.source.get())
        if source is None or not source.is_file() or source.suffix.lower() != ".pdf":
            messagebox.showerror("检查路径", "请选择一个 PDF 文件。")
            return
        output = local_path(self.output.get()) or source.with_suffix(".docx")
        if output.is_dir():
            output /= source.with_suffix(".docx").name
        output = output.absolute()
        self.output.set(str(output))
        if output.suffix.lower() != ".docx" or not output.parent.is_dir():
            messagebox.showerror("检查路径", "请选择 PDF 文件和有效的 .docx 保存位置。")
            return
        override = self.mode.get()=="editable" and self.kai.get()
        body = override and self.font_scope.get()==BODY_SCOPE
        if body and self.kai_font.get()==PICK_FONT:
            messagebox.showinfo("正文字体","请从下拉列表选择本机已安装的正文字体。")
            return
        replace = output.exists()
        if replace and not messagebox.askyesno("替换文件", f"替换已有文件 {output.name}？"):
            return
        self.busy = True
        self.font_control()
        for widget in [*self.controls, self.start_button, self.open_button, self.folder_button]:
            widget.configure(state="disabled")
        self.status.set("正在打开 PDF…")
        self.bar["value"] = 0
        all_kai = override and not body
        preferred = self.kai_font.get() if all_kai and self.kai_font.get()!=AUTO_KAI else None
        args = source, output, self.mode.get(), self.force.get(), replace, all_kai, preferred, self.kai_font.get() if body else None
        threading.Thread(target=self.worker, args=args, daemon=True).start()
        self.root.after(100, self.poll)

    def worker(self, source, output, mode, force, replace, kai, preferred, body_font):
        try:
            from converter import convert
            def progress(n, total, label):
                self.events.put(("progress", (100*n/total, label)))
            result = convert(source, output, mode=mode, force_ocr=force, overwrite=replace,
                             kai=kai, kai_font=preferred, body_font=body_font, progress=progress)
            self.events.put(("done", (output, result)))
        except Exception as exc:
            self.events.put(("error", str(exc)))

    def poll(self):
        while not self.events.empty():
            event, data = self.events.get_nowait()
            if event == "progress":
                self.bar["value"], label = data
                self.status.set(label)
                continue
            self.busy = False
            self.font_control()
            for widget in [*self.controls, self.start_button]:
                widget.configure(state="normal")
            if event == "error":
                self.bar["value"] = 0
                self.status.set("转换失败")
                messagebox.showerror("转换失败", data)
            else:
                self.last_file, result = data
                self.bar["value"] = 100
                status = f"已保存 · 已处理原 PDF {result.pages} 页，其中 {result.scans} 页使用 OCR"
                if result.unmatched_fonts:
                    status += " · 部分原稿字形未能匹配，已用本机字体替代"
                self.status.set(status)
                self.open_button.configure(state="normal")
                self.folder_button.configure(state="normal")
                if result.unreadable:
                    pages = "、".join(map(str, result.unreadable))
                    messagebox.showinfo("OCR 结果", f"第 {pages} 页未识别到文字，原页图像已保留。")
        if self.busy:
            self.root.after(100, self.poll)

    def open_file(self, folder=False):
        path = self.last_file.parent if folder else self.last_file
        try:
            if sys.platform == "win32":
                os.startfile(path)
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except OSError as exc:
            messagebox.showerror("无法打开文档", str(exc))

    def close(self):
        if self.busy:
            messagebox.showinfo("转换中", "请在当前文件保存完成后关闭窗口。")
        else:
            self.root.destroy()


def launch():
    root = TkinterDnD.Tk()
    Window(root)
    root.mainloop()


if __name__ == "__main__":
    launch()
