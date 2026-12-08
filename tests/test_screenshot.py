from io import BytesIO
import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import time
import tkinter as tk
import unittest
from unittest.mock import patch

from PIL import Image
import pymupdf as fitz

from screen_capture import capture_desktop
from screenshot_tools import CaptureTools, ImageResult, RegionPicker, load_picture


def screenshot_fixture():
    with fitz.open() as pdf:
        page=pdf.new_page(width=430,height=120)
        page.insert_text((20,53),"本地截图测试",fontname="china-s",fontsize=29)
        page.insert_text((20,95),"Invoice 12345",fontsize=25)
        return Image.open(BytesIO(page.get_pixmap().tobytes("png"))).convert("RGB")


@unittest.skipUnless(sys.platform=="win32" or os.environ.get("DISPLAY"),"需要图形会话")
class ScreenshotTest(unittest.TestCase):
    def test_select_region_save_image_then_recognize_edit_and_save_text(self):
        root=tk.Tk()
        self.addCleanup(root.destroy)
        root.withdraw()
        tools=CaptureTools(root)
        picture=screenshot_fixture()
        cropped=[]
        picker=RegionPicker(root,picture,cropped.append)
        root.update()
        x,y=picker.left,picker.top
        # Select from bottom-right to top-left, as users can drag either way.
        picker.canvas.event_generate("<ButtonPress-1>",x=x+round(picture.width*picker.sx),y=y+round(picture.height*picker.sy))
        picker.canvas.event_generate("<ButtonRelease-1>",x=x,y=y)
        root.update()
        self.assertEqual(cropped[0].size,picture.size)
        result=ImageResult(tools,cropped[0],"截图")
        result.withdraw()
        with TemporaryDirectory() as temp:
            target=Path(temp)/"截图.png"
            with patch("screenshot_tools.filedialog.asksaveasfilename",return_value=str(target)):
                result.save_image()
            self.assertEqual(load_picture(target).tobytes(),picture.tobytes())
            result.recognize()
            deadline=time.monotonic()+45
            while result.busy and time.monotonic()<deadline:
                root.update()
                time.sleep(.02)
            recognized=result.text.get("1.0","end-1c")
            self.assertIn("截图",recognized)
            self.assertIn("12345",recognized)
            result.text.insert("end","\n已核对")
            txt=Path(temp)/"核对结果.txt"
            root.update()
            with patch("screenshot_tools.filedialog.asksaveasfilename",return_value=str(txt)):
                result.save_text()
            self.assertEqual(txt.read_text(encoding="utf-8"),recognized+"\n已核对")

    @unittest.skipUnless(sys.platform=="linux" and os.environ.get("PDFWORD_TEST_X11"),"仅在隔离的 X11 显示器中测试全局快捷键")
    def test_x11_capture_and_shortcut_from_another_window(self):
        import subprocess
        root=tk.Tk()
        self.addCleanup(root.destroy)
        root.configure(bg="#207090")
        root.geometry("270x140+30+40")
        root.update()
        screen=capture_desktop()
        self.assertEqual(screen.getpixel((root.winfo_rootx()+20,root.winfo_rooty()+20)),(32,112,144))
        tools=CaptureTools(root)
        self.assertTrue(tools.hotkey.available)
        other=tk.Toplevel(root)
        other.focus_force()
        root.update()
        with patch.object(tools,"capture") as capture:
            subprocess.run(["xdotool","key","ctrl+alt+s"],check=True)
            deadline=time.monotonic()+2
            while not capture.called and time.monotonic()<deadline:
                root.update()
                time.sleep(.02)
            capture.assert_called_once()
