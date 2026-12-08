import os
from pathlib import Path
import sys
import tempfile
import time
import unittest
from types import SimpleNamespace
from unittest.mock import patch

from tkinterdnd2 import TkinterDnD
from desktop import ALL_KAI, AUTO_KAI, PICK_FONT, Window
from file_picker import FilePicker


@unittest.skipUnless(sys.platform == "win32" or os.environ.get("DISPLAY"), "需要图形会话")
class DesktopTest(unittest.TestCase):
    def test_file_paths_search_and_output_folder(self):
        root = TkinterDnD.Tk()
        self.addCleanup(root.destroy)
        root.withdraw()
        window = Window(root)
        with tempfile.TemporaryDirectory() as tmp:
            directory = Path(tmp).resolve()
            sub = directory/"项目 A"
            sub.mkdir()
            pdf = sub/"合同 {2026}.PDF"
            pdf.touch()
            data = root.tk.call("format", "%s", root.tk.call("list", str(pdf)))
            self.assertEqual(window.drop(SimpleNamespace(data=data)), "copy")
            self.assertEqual(Path(window.output.get()), pdf.with_suffix(".docx"))
            with patch("desktop.clipboard_files", return_value=[pdf]):
                window.kai.set(True)
                window.font_scope.set(ALL_KAI)
                with patch("font_match.catalog",return_value=[SimpleNamespace(kai="方正楷体_GBK")]):
                    window.list_kai_fonts()
                self.assertEqual(window.kai_list["values"],(AUTO_KAI,"方正楷体_GBK"))
                window.kai_font.set("方正楷体_GBK")
                window.source.set("")
                self.assertEqual(window.paste(SimpleNamespace(widget=root)), "break")
                self.assertEqual(Path(window.source.get()), pdf)
                self.assertFalse(window.kai.get())
                self.assertEqual(window.kai_font.get(),PICK_FONT)
            picker = FilePicker(root, directory)
            picker.keyword.set("合同")
            deadline = time.monotonic() + 4
            while not picker.tree.exists(str(pdf)) and time.monotonic() < deadline:
                root.update()
                time.sleep(.02)
            self.assertTrue(picker.tree.exists(str(pdf)))
            picker.address.set(str(sub))
            picker.go()
            self.assertEqual(picker.directory, sub)
            picker.destroy()
            window.last_file = pdf.with_suffix(".docx")
            if sys.platform == "win32":
                with patch("os.startfile") as launch:
                    window.open_file(folder=True)
                    launch.assert_called_once_with(sub)
            else:
                with patch("subprocess.Popen") as launch:
                    window.open_file(folder=True)
                    launch.assert_called_once_with(["xdg-open", str(sub)])
