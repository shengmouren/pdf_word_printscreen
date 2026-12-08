"""Region screenshots and editable, local OCR results for the desktop app."""
from datetime import datetime
from io import BytesIO
import math
import os
from pathlib import Path
import queue
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from PIL import Image, ImageGrab, ImageOps
from screen_capture import ScreenHotkey, capture_desktop


def save_export(path, *, image=None, text=None):
    path=Path(path)
    fd,tmp=tempfile.mkstemp(dir=path.parent,prefix=".pdfword-",suffix=".tmp")
    try:
        with os.fdopen(fd,"wb") as stream:
            if image is not None:
                image.save(stream,format="PNG")
            else:
                stream.write(text.encode("utf-8"))
        os.replace(tmp,path)
    finally:
        Path(tmp).unlink(missing_ok=True)


def load_picture(path):
    with Image.open(path) as im:
        im=ImageOps.exif_transpose(im)
        return im.convert("RGBA" if "A" in im.getbands() or "transparency" in im.info else "RGB")


def tk_preview(master, image):
    """Feed Tk its native image formats, including alpha for transparent previews."""
    stream = BytesIO()
    image_format = "PNG" if "A" in image.getbands() else "PPM"
    image.save(stream, format=image_format)
    return tk.PhotoImage(master=master, data=stream.getvalue(), format=image_format)


class LocalImageOCR:
    def __init__(self):
        self.lock=threading.Lock()
        self.engine=None

    def read(self,image):
        from rapidocr_onnxruntime import RapidOCR
        if image.mode=="RGBA":
            white=Image.new("RGB",image.size,"white")
            white.paste(image,mask=image.getchannel("A"))
            image=white
        with self.lock:
            if self.engine is None:
                self.engine=RapidOCR(intra_op_num_threads=2,inter_op_num_threads=1)
            rows,_=self.engine(image)
        return "\n".join(text for _,text,_ in rows or [] if text.strip())


class RegionPicker(tk.Toplevel):
    def __init__(self,root,image,done):
        super().__init__(root)
        self.image,self.done=image,done
        self.start=None
        self.rect=None
        self.title("框选截图")
        self.geometry(f"{self.winfo_screenwidth()}x{self.winfo_screenheight()}+0+0")
        self.attributes("-fullscreen",True)
        self.attributes("-topmost",True)
        self.canvas=tk.Canvas(self,bg="#15201f",cursor="crosshair",highlightthickness=0)
        self.canvas.pack(fill="both",expand=True)
        self.image_item=self.canvas.create_image(0,0,anchor="nw")
        self.canvas.bind("<Configure>",self.resize)
        self.canvas.bind("<ButtonPress-1>",self.press)
        self.canvas.bind("<B1-Motion>",self.drag)
        self.canvas.bind("<ButtonRelease-1>",self.release)
        self.bind("<Escape>",lambda e:self.finish(None))
        self.canvas.bind("<Button-3>",lambda e:self.finish(None))
        self.protocol("WM_DELETE_WINDOW",lambda:self.finish(None))
        tk.Label(self,text="拖动框选截图   ·   Esc 取消",bg="#173d3b",fg="white",padx=12,pady=5).place(relx=.5,y=8,anchor="n")
        self.focus_force()
        self.grab_set()

    def resize(self,event):
        scale=min(event.width/self.image.width,event.height/self.image.height)
        w,h=max(1,round(self.image.width*scale)),max(1,round(self.image.height*scale))
        self.left,self.top=(event.width-w)//2,(event.height-h)//2
        self.sx,self.sy=w/self.image.width,h/self.image.height
        visible = self.image if self.image.size==(w,h) else self.image.resize((w,h),Image.Resampling.BILINEAR)
        self.photo=tk_preview(self,visible)
        self.canvas.coords(self.image_item,self.left,self.top)
        self.canvas.itemconfigure(self.image_item,image=self.photo)

    def press(self,event):
        if not hasattr(self,"sx"):
            return
        self.start=(event.x,event.y)
        if self.rect:
            self.canvas.delete(self.rect)
        self.rect=self.canvas.create_rectangle(*self.start,*self.start,outline="#16ad97",width=2)

    def drag(self,event):
        if self.start:
            self.canvas.coords(self.rect,*self.start,event.x,event.y)

    def release(self,event):
        if not self.start:
            return
        x0,x1=sorted((self.start[0],event.x))
        y0,y1=sorted((self.start[1],event.y))
        self.start=None
        box=(max(0,math.floor((x0-self.left)/self.sx)),max(0,math.floor((y0-self.top)/self.sy)),
             min(self.image.width,math.ceil((x1-self.left)/self.sx)),min(self.image.height,math.ceil((y1-self.top)/self.sy)))
        if box[2]-box[0]>=2 and box[3]-box[1]>=2:
            self.finish(self.image.crop(box))

    def finish(self,image):
        self.grab_release()
        self.destroy()
        self.done(image)


class ImageResult(tk.Toplevel):
    def __init__(self,tools,image,stem,*,recognize=False):
        super().__init__(tools.root)
        self.tools,self.image,self.stem=tools,image,stem
        self.title("截图与文字提取")
        self.minsize(520,390)
        pane=ttk.Frame(self,padding=12)
        pane.pack(fill="both",expand=True)
        thumb=image.copy()
        thumb.thumbnail((650,215),Image.Resampling.LANCZOS)
        self.preview=tk_preview(self,thumb.convert("RGBA") if thumb.mode not in ("RGB","RGBA") else thumb)
        ttk.Label(pane,image=self.preview,anchor="center").pack(fill="x")
        actions=ttk.Frame(pane)
        actions.pack(fill="x",pady=(8,6))
        ttk.Button(actions,text="保存图片…",command=self.save_image).pack(side="left")
        self.ocr_button=ttk.Button(actions,text="提取文字",command=self.recognize)
        self.ocr_button.pack(side="left",padx=6)
        self.status=tk.StringVar(value=f"{image.width} × {image.height} 像素")
        ttk.Label(actions,textvariable=self.status).pack(side="right")
        self.text=ScrolledText(pane,width=65,height=8,wrap="word",undo=True)
        self.text.pack(fill="both",expand=True)
        bottom=ttk.Frame(pane)
        bottom.pack(fill="x",pady=(8,0))
        self.copy_button=ttk.Button(bottom,text="复制文字",command=self.copy_text,state="disabled")
        self.copy_button.pack(side="left")
        self.save_button=ttk.Button(bottom,text="保存文字…",command=self.save_text,state="disabled")
        self.save_button.pack(side="right")
        self.text.bind("<<Modified>>",self.text_changed)
        self.busy=False
        self.lift()
        if recognize:
            self.recognize()

    def text_changed(self,event=None):
        if self.text.edit_modified():
            self.text.edit_modified(False)
        state="normal" if self.text.get("1.0","end-1c").strip() and not self.busy else "disabled"
        self.copy_button.configure(state=state)
        self.save_button.configure(state=state)

    def recognize(self):
        if self.busy:
            return
        if self.text.get("1.0","end-1c").strip() and not messagebox.askyesno(
                "重新识别","用新的识别结果替换当前文字？",parent=self):
            return
        self.busy=True
        self.text.configure(state="disabled")
        self.ocr_button.configure(state="disabled")
        self.text_changed()
        self.status.set("正在本机识别…")
        self.tools.work(lambda:self.tools.ocr.read(self.image),self.recognized)

    def recognized(self,text,error):
        if not self.winfo_exists():
            return
        self.busy=False
        self.text.configure(state="normal")
        self.ocr_button.configure(state="normal")
        if error:
            self.status.set("文字识别失败")
            messagebox.showerror("文字识别失败",str(error),parent=self)
        else:
            self.text.delete("1.0","end")
            self.text.insert("1.0",text)
            self.status.set("可编辑识别结果" if text else "没有识别到文字")
        self.text_changed()

    def save_image(self):
        path=filedialog.asksaveasfilename(parent=self,title="保存截图",initialfile=self.stem+".png",
                                          defaultextension=".png",filetypes=[("PNG 图片","*.png")])
        if path:
            self.write(path,image=self.image)

    def save_text(self):
        path=filedialog.asksaveasfilename(parent=self,title="保存提取的文字",initialfile=self.stem+".txt",
                                          defaultextension=".txt",filetypes=[("UTF-8 文本","*.txt")])
        if path:
            self.write(path,text=self.text.get("1.0","end-1c"))

    def write(self,path,**values):
        try:
            save_export(path,**values)
            self.status.set("已保存 "+Path(path).name)
        except (OSError,ValueError) as exc:
            messagebox.showerror("保存失败",str(exc),parent=self)

    def copy_text(self):
        self.clipboard_clear()
        self.clipboard_append(self.text.get("1.0","end-1c"))
        self.status.set("文字已复制")


class CaptureTools:
    def __init__(self,root):
        self.root=root
        self.queue=queue.SimpleQueue()
        self.ocr=LocalImageOCR()
        self.hotkey=ScreenHotkey()
        self.capturing=False
        self.previous=[]
        self.closed=False
        self.timer=root.after(80,self.poll)
        if not self.hotkey.available:
            root.bind_all("<Control-Alt-s>",lambda e:self.capture(),add="+")
        root.bind("<Destroy>",self.close,add="+")

    def work(self,action,callback):
        def run():
            try:
                result=action()
            except Exception as exc:
                self.queue.put((callback,None,exc))
            else:
                self.queue.put((callback,result,None))
        threading.Thread(target=run,daemon=True).start()

    def poll(self):
        try:
            while not self.queue.empty():
                callback,value,error=self.queue.get_nowait()
                callback(value,error)
            if self.hotkey.pressed():
                self.capture()
        finally:
            if not self.closed:
                self.timer=self.root.after(80,self.poll)

    def capture(self):
        if self.capturing or self.root.grab_current():
            return
        self.capturing=True
        windows=[self.root,*[w for w in self.root.winfo_children() if isinstance(w,ImageResult)]]
        self.previous=[(w,w.state()) for w in windows if w.state() in ("normal","zoomed")]
        for window,_ in reversed(self.previous):
            window.withdraw()
        self.root.after(180,lambda:self.work(capture_desktop,self.choose_region))

    def choose_region(self,image,error):
        if error or image is None:
            self.finish_capture(None)
            if error:
                messagebox.showerror("无法截图",str(error),parent=self.root)
            return
        try:
            RegionPicker(self.root,image,self.finish_capture)
        except (tk.TclError, OSError, ValueError) as exc:
            self.finish_capture(None)
            messagebox.showerror("无法框选截图",str(exc),parent=self.root)

    def finish_capture(self,image):
        for window,state in self.previous:
            if window.winfo_exists():
                window.state(state)
        self.previous=[]
        self.capturing=False
        if image is not None:
            ImageResult(self,image,datetime.now().strftime("截图-%Y%m%d-%H%M%S"))

    def open_image(self):
        path=filedialog.askopenfilename(parent=self.root,title="选择取字图片",
                            filetypes=[("图片","*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.webp"),("所有文件","*")])
        if path:
            try:
                image=load_picture(path)
            except (OSError,ValueError) as exc:
                messagebox.showerror("无法打开图片",str(exc),parent=self.root)
                return
            ImageResult(self,image,Path(path).stem,recognize=True)

    def paste_image(self):
        try:
            try:
                image=ImageGrab.grabclipboard()
            except (OSError,NotImplementedError):
                image=None
            if isinstance(image,list) and image:
                image=load_picture(image[0])
            if not isinstance(image,Image.Image) and self.root.tk.call("tk","windowingsystem")=="x11":
                for target in ("image/png","image/jpeg"):
                    try:
                        data=self.root.tk.call("selection","get","-selection","CLIPBOARD","-type",target)
                        raw=data if isinstance(data,bytes) else str(data).encode("latin1")
                        with Image.open(BytesIO(raw)) as source:
                            image=source.copy()
                        break
                    except (tk.TclError,OSError,ValueError):
                        continue
            if not isinstance(image,Image.Image):
                messagebox.showinfo("剪贴板取字","剪贴板中没有可读取的图片。",parent=self.root)
                return
            ImageResult(self,image,"剪贴板图片",recognize=True)
        except (OSError,ValueError,RuntimeError) as exc:
            messagebox.showerror("无法读取图片",str(exc),parent=self.root)

    def close(self,event):
        if event.widget==self.root and not self.closed:
            self.closed=True
            self.root.after_cancel(self.timer)
            self.hotkey.close()
