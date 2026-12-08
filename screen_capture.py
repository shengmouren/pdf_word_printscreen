"""Desktop capture and registration of the one screenshot shortcut."""
import asyncio
import ctypes
import os
from pathlib import Path
import queue
import sys
import threading
from urllib.parse import unquote, urlsplit
from uuid import uuid4

from PIL import Image


def wayland_session():
    return sys.platform=="linux" and (os.environ.get("XDG_SESSION_TYPE")=="wayland"
                                      or bool(os.environ.get("WAYLAND_DISPLAY")))


async def portal_screenshot():
    from dbus_next import Message, MessageType, Variant
    from dbus_next.aio import MessageBus
    bus = await MessageBus().connect()
    destination = "org.freedesktop.portal.Desktop"
    token = "pdfword_"+uuid4().hex
    sender = bus.unique_name.lstrip(":").replace(".","_")
    handle = f"/org/freedesktop/portal/desktop/request/{sender}/{token}"
    reply = asyncio.get_running_loop().create_future()
    def response(msg):
        if (msg.message_type==MessageType.SIGNAL and msg.path==handle
                and msg.interface=="org.freedesktop.portal.Request" and msg.member=="Response" and not reply.done()):
            reply.set_result(msg.body)
    async def call(**kwargs):
        msg = await bus.call(Message(**kwargs))
        if msg.message_type==MessageType.ERROR:
            raise RuntimeError(str(msg.body[0] if msg.body else msg.error_name))
        return msg.body
    try:
        bus.add_message_handler(response)
        await call(destination="org.freedesktop.DBus",path="/org/freedesktop/DBus",interface="org.freedesktop.DBus",
                   member="AddMatch",signature="s",body=[f"type='signal',sender='{destination}',interface='org.freedesktop.portal.Request',member='Response'"])
        handle, = await call(destination=destination,path="/org/freedesktop/portal/desktop",
                             interface="org.freedesktop.portal.Screenshot",member="Screenshot",signature="sa{sv}",
                             body=["",{"handle_token":Variant("s",token),"interactive":Variant("b",False)}])
        try:
            status, data = await asyncio.wait_for(reply,120)
        except asyncio.TimeoutError:
            await call(destination=destination,path=handle,interface="org.freedesktop.portal.Request",member="Close")
            raise RuntimeError("等待桌面截图授权超时。") from None
        if status==1:
            return None
        if status!=0 or "uri" not in data:
            raise RuntimeError("桌面未提供截图，请检查系统截图权限。")
        uri = urlsplit(data["uri"].value)
        if uri.scheme!="file" or uri.netloc not in ("","localhost"):
            raise ValueError("系统未返回本地截图。")
        with Image.open(Path(unquote(uri.path))) as im:
            return im.convert("RGB")
    finally:
        bus.disconnect()


def capture_desktop():
    if wayland_session():
        return asyncio.run(portal_screenshot())
    import mss
    with mss.mss() as screen:
        frame=screen.grab(screen.monitors[0])
        return Image.frombytes("RGB",frame.size,frame.bgra,"raw","BGRX")


class ScreenHotkey:
    """Register Ctrl+Alt+S and report presses without observing other keystrokes."""
    def __init__(self):
        self.events=queue.SimpleQueue()
        self.stop=threading.Event()
        self.display=None
        self.available=False
        if sys.platform=="win32":
            ready=threading.Event()
            self.thread=threading.Thread(target=self._windows,args=(ready,),daemon=True)
            self.thread.start()
            ready.wait(1)
        elif sys.platform=="linux" and not wayland_session() and os.environ.get("DISPLAY"):
            try:
                self._x11()
            except (ImportError,OSError,RuntimeError):
                self.close()

    def _windows(self,ready):
        from ctypes import wintypes
        user=ctypes.windll.user32
        self.available=bool(user.RegisterHotKey(None,1,0x4003,ord("S")))
        ready.set()
        if not self.available:
            return
        msg=wintypes.MSG()
        try:
            while not self.stop.wait(.05):
                if user.PeekMessageW(ctypes.byref(msg),None,0x312,0x312,1):
                    self.events.put(True)
        finally:
            user.UnregisterHotKey(None,1)

    def _x11(self):
        from Xlib import X, XK, display, error
        try:
            self.display=display.Display()
            d=self.display
            root=d.screen().root
            key=d.keysym_to_keycode(XK.string_to_keysym("s"))
            if not key:
                self.close()
                return
            locks={0,X.LockMask}
            codes={d.keysym_to_keycode(XK.string_to_keysym(name)) for name in ("Num_Lock","Scroll_Lock")}-{0}
            for i,mapping in enumerate(d.get_modifier_mapping()):
                if codes.intersection(mapping):
                    locks.update(v | (1<<i) for v in list(locks))
            errors=[]
            def failed(err,request):
                errors.append(err)
                return 1
            for lock in locks:
                root.grab_key(key,X.ControlMask|X.Mod1Mask|lock,False,X.GrabModeAsync,X.GrabModeAsync,onerror=failed)
            d.sync()
            self.available=not errors
            if errors:
                self.close()
        except (error.DisplayError,error.XError,error.ConnectionClosedError):
            self.close()

    def pressed(self):
        if self.display is not None:
            from Xlib import X
            pressed=False
            while self.display.pending_events():
                if self.display.next_event().type==X.KeyPress:
                    pressed=True
            return pressed
        try:
            self.events.get_nowait()
            return True
        except queue.Empty:
            return False

    def close(self):
        self.stop.set()
        if self.display is not None:
            self.display.close()
            self.display=None
        if getattr(self,"thread",None):
            self.thread.join(timeout=.3)
        self.available=False
