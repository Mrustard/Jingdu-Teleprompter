#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""镜读录课提词器 Python 版 2.3 — Mrustard

Python 3.9+，无第三方包。直接运行 python Jingdu.py，或传入 .docx 路径。
本机端口只服务本程序，页面、试读稿和空白模板均内嵌在这个文件中。
可用 --no-browser 在终端中显示本机地址。关闭页面后约四分钟自动退出。
"""
import argparse
import base64
import datetime
import json
import os
from pathlib import Path
import secrets
import shutil
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

WORD_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
MAX_DOC = 120 * 1024**2
MAX_META = 8 * 1024**2
ON_WINDOWS = sys.platform == "win32"
HIDDEN = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def default_folder():
    if ON_WINDOWS:
        import ctypes
        buf = ctypes.create_unicode_buffer(32768)
        if ctypes.windll.shell32.SHGetFolderPathW(None,5,None,0,buf)==0 and buf.value:
            return Path(buf.value) / "镜读讲稿"
    return Path.home() / "Documents" / "镜读讲稿"


def windows_program(relative):
    for env in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        if not os.environ.get(env):
            continue
        program = Path(os.environ[env]) / relative
        if program.is_file():
            return program
    return None


def start_ui(url):
    candidates = []
    if ON_WINDOWS:
        candidates = [windows_program("Microsoft/Edge/Application/msedge.exe"),
                      windows_program("Google/Chrome/Application/chrome.exe")]
    elif sys.platform == "darwin":
        candidates = [Path("/Applications") / (browser+".app") / "Contents/MacOS" / browser
                      for browser in ("Google Chrome","Microsoft Edge")]
    else:
        candidates = [shutil.which(name) for name in ("google-chrome","chromium","microsoft-edge")]
    for path in candidates:
        if path and Path(path).is_file():
            try:
                subprocess.Popen([str(path), "--app="+url, "--start-maximized"])
                return
            except OSError:
                pass
    webbrowser.open(url)


def open_local(path, folder=False):
    """Open an existing script in the local editor without executing embedded objects."""
    if ON_WINDOWS:
        if not folder:
            word = windows_program("Microsoft Office/root/Office16/WINWORD.EXE")
            if word:
                subprocess.Popen([str(word), str(path)], cwd=str(word.parent))
                return
        os.startfile(str(path))
    elif sys.platform == "darwin":
        if not folder and subprocess.run(["/usr/bin/open", "-b", "com.microsoft.Word", str(path)]).returncode==0:
            return
        subprocess.run(["/usr/bin/open", str(path)],check=True)
    else:
        subprocess.Popen(["xdg-open", str(path)])


class Scripts:
    """Read only the file selected at launch or created by New script."""
    def __init__(self, folder, initial_path=None):
        self.lock = threading.RLock()
        self.folder = folder
        self.path = initial_path
        self.ident = secrets.token_hex(16) if initial_path else ""
        self.initial = ""

    def stamp(self):
        if self.path is None or self.path.is_symlink():
            return ""
        try:
            info = self.path.stat()
        except OSError:
            return ""
        return f"{info.st_mtime_ns}-{info.st_size}-{info.st_ino}"

    def create(self):
        self.folder.mkdir(mode=0o700,parents=True,exist_ok=True)
        name = datetime.datetime.now().strftime("专用讲稿_%Y%m%d_%H%M%S_") + secrets.token_hex(3) + ".docx"
        path = self.folder / name
        with path.open("xb") as output:
            output.write(base64.b64decode(BLANK_DOC))
        new = Scripts(self.folder,path)
        new.initial = new.stamp()
        open_local(path)
        self.path,self.ident,self.initial = path,new.ident,new.initial

    def state(self):
        return dict(id=self.ident, name=self.path.name if self.path else None,
                    initial=self.initial, stamp=self.stamp())

    def contents(self):
        if not self.stamp():
            raise ValueError("当前讲稿不在原位置，请用「载入 Word」重新选择。")
        with self.path.open("rb") as stream:
            size=os.fstat(stream.fileno()).st_size
            if size>MAX_DOC:
                raise ValueError("稿件超过 120 MB，请分段保存。")
            data=stream.read(size+1)
            if len(data)!=size:
                raise ValueError("文件正在写入，或文件未保存为普通 .docx。")
        if not data.startswith(b"PK"):
            raise ValueError("文件正在写入，或文件未保存为普通 .docx。")
        return data


# Optional Windows graphics fallback. Decode only the preview, never the OLE object.
def rasterize(data):
    import ctypes as C
    import struct
    import zlib

    if sys.platform != "win32" or not 44 <= len(data) <= 8 * 1024**2:
        raise ValueError("Invalid metafile")
    if data[40:44] == b" EMF" and data[:4] == b"\x01\0\0\0":
        p = 0
        while p + 8 <= len(data):
            op, length = struct.unpack_from("<II", data, p)
            if length < 8 or length % 4 or p + length > len(data) or op in (105,106,110):
                raise ValueError("Invalid or unsupported EMF record")
            p += length
            if op == 14:
                break
        if op != 14 or p != len(data):
            raise ValueError("Incomplete EMF")
    elif data[:4] == b"\xd7\xcd\xc6\x9a" and data[24:26] == b"\x09\x00":
        p = 40
        while p + 6 <= len(data):
            count, op = struct.unpack_from("<IH", data, p)
            if count < 3 or p + count * 2 > len(data):
                raise ValueError("Invalid WMF record")
            if op == 0x626 and data[p+6:p+8] != b"\x0f\0":
                raise ValueError("Unsupported WMF escape")
            p += 2 * count
            if op == 0:
                break
        if op != 0:
            raise ValueError("Incomplete WMF")
    else:
        raise ValueError("Not a supported Windows metafile")

    ptr, u32, integer = C.c_void_p, C.c_uint32, C.c_int
    class Startup(C.Structure):
        _fields_ = [("version",u32),("callback",ptr),("background",integer),("codecs",integer)]
    gdip = C.WinDLL("gdiplus.dll")
    shell = C.WinDLL("shlwapi.dll")
    shell.SHCreateMemStream.restype = ptr
    shell.SHCreateMemStream.argtypes = [C.c_char_p,u32]
    def call(name, *args):
        rc = getattr(gdip, name)(*args)
        if rc:
            raise ValueError(name + " failed: " + str(rc))
    token, src, target, graphics = ptr(), ptr(), ptr(), ptr()
    stream = ptr(shell.SHCreateMemStream(data,len(data)))
    if not stream:
        raise MemoryError
    try:
        call("GdiplusStartup", C.byref(token), C.byref(Startup(1,None,0,1)), None)
        call("GdipLoadImageFromStream",stream,C.byref(src))
        w,h = u32(),u32()
        call("GdipGetImageWidth",src,C.byref(w))
        call("GdipGetImageHeight",src,C.byref(h))
        if not w.value or not h.value:
            raise ValueError("Empty image")
        scale = min(1800/max(w.value,h.value), max(4,128/min(w.value,h.value)))
        width, height = [max(1,round(v*scale)) for v in (w.value,h.value)]
        stride = ((width*3+3)//4)*4
        pixels = C.create_string_buffer(stride*height)
        call("GdipCreateBitmapFromScan0",width,height,stride,0x21808,pixels,C.byref(target))
        call("GdipGetImageGraphicsContext",target,C.byref(graphics))
        call("GdipGraphicsClear",graphics,u32(0xffffffff))
        call("GdipSetSmoothingMode",graphics,4)
        call("GdipSetTextRenderingHint",graphics,4)
        call("GdipDrawImageRectI",graphics,src,0,0,width,height)
        call("GdipFlush",graphics,1)
        raw = pixels.raw
        if all(raw[y*stride:y*stride+3*width].count(b"\xff")==3*width for y in range(height)):
            raise ValueError("Empty preview")
        buf = bytearray()
        for y in range(height):
            row = raw[y*stride:y*stride+3*width]
            line = bytearray(len(row))
            line[::3],line[1::3],line[2::3] = row[2::3],row[1::3],row[::3]
            buf.extend(b"\0"+line)
        def chunk(tag, payload):
            return struct.pack(">I",len(payload))+tag+payload+struct.pack(">I",zlib.crc32(tag+payload))
        hdr=struct.pack(">IIBBBBB",width,height,8,2,0,0,0)
        return b"\x89PNG\r\n\x1a\n"+chunk(b"IHDR",hdr)+chunk(b"IDAT",zlib.compress(buf,4))+chunk(b"IEND",b"")
    finally:
        if graphics: gdip.GdipDeleteGraphics(graphics)
        if target: gdip.GdipDisposeImage(target)
        if src: gdip.GdipDisposeImage(src)
        if token: gdip.GdiplusShutdown(token)
        release=C.cast(stream,C.POINTER(C.POINTER(ptr))).contents[2]
        C.WINFUNCTYPE(u32,ptr)(release)(stream)




class JingduServer(ThreadingHTTPServer):
    allow_reuse_address=False
    daemon_threads=True
    def __init__(self, port, scripts):
        self.scripts = scripts
        self.base = "/" + secrets.token_urlsafe(24) + "/"
        self.last_seen = time.monotonic()
        self.render_slot = threading.Semaphore(2)
        super().__init__(("127.0.0.1",port),JingduHandler)
        self.origin = "http://127.0.0.1:" + str(self.server_port)
        self.timeout = 1
        self.page = UI.replace("@@WINDOWS@@", "true" if ON_WINDOWS else "false").encode("utf-8")

    def get_request(self):
        conn,addr=super().get_request()
        conn.settimeout(15)
        return conn,addr


class JingduHandler(BaseHTTPRequestHandler):
    def log_message(self,*args):
        pass

    def reply(self,status,content=b"",mime="text/plain; charset=utf-8"):
        if isinstance(content,str):
            content=content.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type",mime)
        self.send_header("Content-Length",str(len(content)))
        self.send_header("Referrer-Policy","same-origin")
        self.send_header("X-Content-Type-Options","nosniff")
        self.send_header("X-Frame-Options","DENY")
        self.send_header("Cache-Control","no-store")
        self.end_headers()
        try:
            self.wfile.write(content)
        except (ConnectionError,TimeoutError):
            pass

    def allowed(self):
        return (self.headers.get("Host") == self.server.origin[7:]
                and self.path.startswith(self.server.base))

    def do_GET(self):
        if not self.allowed() or self.path!=self.server.base:
            return self.reply(404)
        self.server.last_seen=time.monotonic()
        self.reply(200,self.server.page,"text/html; charset=utf-8")

    def convert(self):
        size=int(self.headers.get("Content-Length","0"))
        if not ON_WINDOWS or not 44<=size<=MAX_META:
            return self.reply(415)
        data=self.rfile.read(size)
        if len(data)!=size:
            return self.reply(400)
        # Keep the platform graphics decoder out of the serving process.
        with self.server.render_slot:
            try:
                worker=subprocess.run([sys.executable,"-I",str(Path(__file__).resolve()),"--render-preview"],
                                      input=data,stdout=subprocess.PIPE,stderr=subprocess.DEVNULL,
                                      timeout=8,creationflags=HIDDEN)
            except (OSError,subprocess.TimeoutExpired):
                return self.reply(422)
        if worker.returncode or not worker.stdout.startswith(b"\x89PNG"):
            return self.reply(422)
        return self.reply(200,worker.stdout,"image/png")

    def do_POST(self):
        app=self.server
        if (not self.allowed() or self.headers.get("Origin")!=app.origin
                or self.headers.get("X-Jingdu")!="1"):
            return self.reply(403)
        app.last_seen=time.monotonic()
        action=self.path[len(app.base):]
        scripts=app.scripts
        try:
            if action=="preview":
                return self.convert()
            with scripts.lock:
                if action=="read":
                    if not scripts.ident or self.headers.get("X-Draft")!=scripts.ident:
                        return self.reply(409)
                    data=scripts.contents()
                elif action=="new":
                    scripts.create()
                elif action=="edit" and scripts.stamp():
                    open_local(scripts.path)
                elif action=="folder" and scripts.path:
                    open_local(scripts.path.parent,True)
                elif action not in ("state","ping"):
                    return self.reply(404)
                state=scripts.state()
            if action=="read":
                return self.reply(200,data,WORD_MIME)
            return self.reply(200,json.dumps(state),"application/json; charset=utf-8")
        except ValueError as err:
            return self.reply(400,str(err))
        except (OSError,subprocess.SubprocessError):
            if action=="folder":
                return self.reply(400,"无法打开文件夹。")
            if action=="read":
                return self.reply(409,"文件正在写入，或文件未保存为普通 .docx。")
            return self.reply(400,"请检查 Word 安装和讲稿目录的写入权限。")


def main():
    parser=argparse.ArgumentParser(description="镜读录课提词器 | Jingdu by Mrustard")
    parser.add_argument("script",type=Path,nargs="?",help="启动时载入并跟踪这个 .docx 文件")
    parser.add_argument("--folder",type=Path,help="新建讲稿的保存目录")
    parser.add_argument("--no-browser",action="store_true",help="只输出本机地址，不启动浏览器")
    args=parser.parse_args()
    path=args.script.expanduser().resolve() if args.script else None
    if path and (path.suffix.lower()!=".docx" or not path.is_file()):
        parser.error("请传入存在的 .docx 文件。")
    drafts=Scripts((args.folder or default_folder()).expanduser().resolve(),path)
    try:
        server=JingduServer(48745,drafts)
    except OSError:
        server=JingduServer(0,drafts)
    with server:
        url=server.origin+server.base
        if sys.stdout:
            print(url,flush=True)
        if not args.no_browser:
            start_ui(url)
        try:
            while time.monotonic()-server.last_seen<240:
                server.handle_request()
        except KeyboardInterrupt:
            pass


# Built-in Word template and local UI. No CDN or third-party Python modules.
BLANK_DOC = (
    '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'
    'Az8/llhMIRvO7cViwukUaKNNIRApkCkEIgcwhUDEgFiMvCBiMV1hMRSZ7URmXSAgdzBT9siuPrMYcnQDHJ1YjL4nPjbFYvQ6'
    'c1BLFlM8+o7HYuAH4BGLKWTDaTCZzTk1HQdtCoFIAR04CZADOYESIAbEYuQFEYvpCouhyGwnMusCAbmTJbJnjvSZxZCjG+Do'
    'xGL0PbKqqRVleh2apCWLKZ7dw2Mx8BN8iMUU19dOFgPPYWfDEdoUApECWpQMkANZlAwQA9sXIy2IWExXWAxFZjuRWdu+mGxr'
    '7GzT9D6zGHJ0AxydWIy+Z240xWL0OvVBSxZTPHyAx2LgRxAQiyl2nJvOB2NONnTRphCIFFC3P4AcSPs/gBjYMQbSgojFdIXF'
    'UGS2E5l1gYBcb89s19c+sxhydAMcnViMvk3Dm0pgerWt1orFVO7qh2/md/pLWrinFV0eH3jYUertCSwbBZYFPCINDa5JQclN'
    'chN0LtNQO9u8m2QcI/WpmvBjh02fi6qz6YtBhYfMmorqq8I6ZzLkaG3LVky7dEWxUsc16acJbxL9LckK6TsRAF1H30HnILo9'
    '724dwSWlE286Ay/kFPfpqjjWDE7Qrm1yKdoA21JvgE1sk9gmsc2upSSZxVbmNSEmvollfOKbxpkMPV6JcdaiWuKcxDm7DTKI'
    'c+qne2XOWf3Dpnq7cuKcxDmJc3YtJUlM1ga2jCbOiWV84pzGmQw9Xolz1qJa4pzEObsNMohz6qd7Zc5Z2VzeUm8uT5yTOCdx'
    'zq6lJInJ2sAG38Q5sYxPnNM4k6HHK3HOWlRLnJM4Z7dBBnFO/XSvzDkrjwKw1I8CIM5JnJM4Z9dSksRkbWA7duKcWMYnzmmc'
    'ydDjlThnLaolzkmcs9sggzinfrpX5pyVBzdY6gc3EOckzkmcs2spSWYTk3nN84lzYhmfOKdxJkOPV+KctaiWOCdxzm6DDOKc'
    '+ulemXNWHrNhqR+zQZyTOCdxzq6lJBnaYd5RB8Q50YxPnNM4k2HHK3HOWlRLnJM4Z7dBBnFO/XQvzzm/3hz5zWqjmwoNakfN'
    'kEuWQ+U6kCcOlW5BnnYlzZgpz6MqXgp2CFa1pjrIYhPjH4L97nSM/O642my+j97/3f3L8k/7w5ezMAojiesQIs2Om2X6pp9c'
    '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'
    'ZCtkGinAt0ISUiCkUCdSUNss1B5SqP+Ye/2QQv3vrBFSGLtTyxZ52S4ghQZeFu94Vs/zZuJe2CZSQH1URaRQshMyjRTgOyEJ'
    'KRBSqBUpKO0Vag8p1H+ctH5Iof531ggpjAJnOmbvRmH2uDAaKTTwsnhHBtZ+OrqeB7krIoWSjZBppADfCElIgZBCnUhBbatQ'
    'e0ih/iNO9UMK9b+zRkjBHk6cKftnMeZmFKORQgMvi7dOofYTe/U8XFgRKZTsg0wjBfg+SEIKhBTqRApqO4XaQwr1H7unH1Ko'
    '/501Qgq+7S5kOlwYjRQaeFnEAy/rPkVSzwMv+Uhh9bw8LFfhrBs/yNsxzO3xt6I5LY0f/vN//q+//uV//P9/+X//8U//p4Ab'
    'Mjc5aCBZ7vgPQYQZTg98v41zUco5sZ79b//6j/xnT26qPnv09Oxnv/zX8Tf/BVBLAwQUAAAACACTnY9dYHmC0zk1AABzrwYA'
    'GgAAAHdvcmQvc3R5bGVzV2l0aEVmZmVjdHMueG1s7X1dl6NGsu37+RW16sVPnpYAIcnLfc4SAsZey+Pxmfb4Pqur1F2arpLq'
    'Siq37V9/QJ+AEsiPSMiE7X6YKUAZkLkzc8cOiPj+f/54eb77fbndrTbr998M/zb45m65ftg8rtaf33/z71/jbyff3O32i/Xj'
    '4nmzXr7/5s/l7pv/+e//+v7rd7v9n8/L3V3y+/Xuu6+vD+/vn/b71+/evds9PC1fFru/vawetpvd5tP+bw+bl3ebT59WD8t3'
    'Xzfbx3fOYDg4/L/X7eZhudslxuaL9e+L3f2puZcNX2svi4fz/3UGg0ny92p9aeP2jjavy3Vy8tNm+7LYJ39uPye/2H55e/02'
    'afN1sV99XD2v9n+mbfmXZn5/f/+2XX93auPby32kv/kuuYHvfn95Pl+8qbr2eKOn/zn/Ystzk8efhJuHt5flen+4vXfb5XNy'
    'w5v17mn1eu032daSk0/nRiofOPOwX1+Hntqgh9vF1+R/rg3y3P7j8Ucvz8c7r25xOOAYkbSJyy94biFv83wnWfB9leuabOd+'
    'Vuvbv283b6/X1lZqrf24/nJpK1kGRNo6jVH20XZqN/PhafGaTKCXh+9+/LzebBcfn5M7Snr8LkXk/X//191dsjw9bh7C5afF'
    '2/N+lx45HNv+sj0dOx46Hzz/dfw73qz3u7uv3y12D6vVr8n9Ja2/rBJDP8zWu9V9cma52O1nu9UiezI6HUvPP6UXMn/5sNtn'
    'Dgerx9X9u5z13V/JVb8vnt/fO87Nqfmu9OTzYv35fHK5/vbfH7L3mTn0MTH5/n6x/fbD7NrC9+8y3XD6I9dRiYFXVt+9Fvpu'
    '97p4WB1uZPFpv0zWtmT4U6vPqxQ0ztg///Gvt3TMFm/7Tf4uXrN3kTeZHikM6uG598ki9uG4FyUXLD/9tHn4snz8sE9OvL8/'
    'WE8O/vvHX7arzTZZ3N/fT6engx+WL6sfVo+Py/X7++H5wvXT6nH5/56W63/vlo/X4/8bH+b/qcWHzdt6f3ygSwc97x6jPx6W'
    'r+minFyyXqTD/HP6q+f0J7uMsUMbb6vrLR0PFEwfDv7/s93huaPKTD0tF+mufTestTYltOYwGxdvxyVqxyNqZ0TUjk/Uzpio'
    'nQlRO1PFdvabhyNSs224U56f3UCO72c3COP72Q2g+H52gx++n93Ahe9nN+jg+9kNGPh+djP29T97WBz+vvnhSAw1v672z8va'
    '9W1IsZye9pm7Xxbbxeft4vXpLuUFN6bqmvnw9nHPd9NDgpv+sN9uUvZbY8txCGxFL69Pi91qV2+NYjh+TVne3d+3q8dae6OS'
    '/a3Gwi/Pi4fl0+b5cbm9+3X5x16qkZ83dx+OHKh+wAl65afV56f9XcKHH3ks+iUDwWXkp9VuX2+h5KG4LHANrl8C3RoL/1g+'
    'rt5ezj3FwZF8l8KOU2/HU7GTDgrPw4yUjXA8ia9iJB18nicZKxvheJKJshG33ojcKhUutl/45uJYbrbPN8+b7ae3Z+5VZSw3'
    '5y92+B5GbtpfjHCtLWO5OZ9bhO9mDw+JQ8oDZdXVWMCU6rIsYIpmfRYwSLNQCxgkWLEFrMkt3f9a/r7anQm3+LjvMry39hbd'
    'kg4RYjL/+7bZ15Nkh0K6+HG9X653yzs+ky4Fe83tpAKDT7ClClgj2FsFrBFssgLWFHdbfktE266AQYL9V8AawUYsYI1wR+bg'
    'fVQ7Mocpqh2ZwxTtjsxhkHZHbsaHErBG4EwJWCPcAjisEW4BzfhZAtaItoB6S8RbAIdBwi2AwxrhFsBhjXAL4PDKqbYADlNU'
    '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'
)

UI = r'''<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; img-src blob: data:; connect-src 'self'; base-uri 'none'; form-action 'none'">
<title>镜读 · 录课提词器 Mrustard</title>
<style>
*{box-sizing:border-box} :root{color-scheme:dark;--bg:#101317;--panel:#191d23;--line:#30353d;--mute:#a1abb8;--accent:#60e4c3;--text:#edf1f6}
body{margin:0;background:var(--bg);color:var(--text);font:14px/1.5 "Segoe UI","Microsoft YaHei UI","Microsoft YaHei",sans-serif;overflow:hidden}
button,input,select{font:inherit;color:inherit}
button,select{background:#242931;border:1px solid #383f48;border-radius:8px;height:37px;padding:0 13px;display:inline-flex;gap:8px;align-items:center;justify-content:center;cursor:pointer;white-space:nowrap}
button:hover,select:hover{background:#343b46;border-color:#596573}button:active{transform:translateY(1px)}:focus-visible{outline:2px solid var(--accent);outline-offset:2px}
svg{width:18px;height:18px;flex:none;stroke:currentColor;fill:none;stroke-width:1.7;stroke-linecap:round;stroke-linejoin:round}
header,.row,footer,.bar,.brand,.brand div,.file,.control,.meter{display:flex;align-items:center;gap:12px}
header{height:69px;padding:0 22px;border-bottom:1px solid var(--line);background:#15191e}
.brand{font-size:20px;letter-spacing:1.5px;font-weight:650;gap:10px}
.brand svg{width:34px;height:34px;color:var(--accent)}
.brand small{font-size:13px;letter-spacing:1px;color:#a8b3be;font-weight:400;border-left:1px solid #424951;margin-left:5px;padding-left:15px}
.fill{flex:1;min-width:0}
.primary{background:var(--accent);border-color:transparent;color:#082e27;font-weight:650}
.primary:hover{background:#89f7da;color:#0c352d}
.quiet{background:none;border-color:transparent;color:#bdc6d1;padding:0 8px}
main{display:grid;grid-template-columns:minmax(0,1fr) 312px;height:calc(100dvh - 69px);gap:16px;padding:16px 20px 20px}
section,aside,dialog{border:1px solid var(--line);border-radius:14px;background:var(--panel);overflow:hidden}
section{display:flex;flex-direction:column;min-height:0}
.bar{height:54px;padding:0 18px;flex:none;gap:10px}
.file{overflow:hidden;gap:9px;white-space:nowrap;font-weight:550}.file svg{color:#83b8ff}
#filename{overflow:hidden;text-overflow:ellipsis}#info,.muted{font-size:12px;color:var(--mute);white-space:nowrap}
#state{display:flex;align-items:center;gap:7px;color:#c1cbd7;font-size:13px;white-space:nowrap}
#state:before{content:"";width:7px;height:7px;border-radius:50%;background:currentColor}
#state.live{color:var(--accent)}
#stage{position:relative;flex:1;overflow:hidden;background:black;user-select:none;touch-action:none;cursor:grab}
#stage:active{cursor:grabbing}
#stage:fullscreen,body.screen #stage{position:fixed;inset:0;cursor:none;width:100%;height:100%;border:0}
#plane,#flip,#scroll,#copy{position:absolute;top:0;left:0;width:100%;height:100%;transform-origin:0 0}
#plane{overflow:hidden}#flip{transform-origin:50% 50%}#scroll{will-change:transform;height:auto}
#copy{position:relative;width:auto;display:flow-root;overflow-wrap:anywhere;height:auto;font-family:"Microsoft YaHei", "Segoe UI Symbol","Cambria Math",sans-serif;text-rendering:optimizeLegibility}
#copy p{margin:0 0 .32em;white-space:pre-wrap;tab-size:3;min-height:1em}
#copy .heading{font-weight:700;font-size:1.1em}
#copy .mtEq{display:inline-block;max-width:100%;white-space:normal;line-height:0;margin:0 .04em;overflow:visible;vertical-align:middle}
#copy .mtEq svg{max-width:100%;text-decoration:none;letter-spacing:normal;word-spacing:normal}
#stage[data-theme="light"] .lightInk{background-color:#202530}
#stage:not([data-theme="light"]) .darkInk{background-color:#eff2f6}
.brand em{color:var(--accent);font:500 14px "Segoe UI",sans-serif;letter-spacing:.4px;margin-left:3px}
#refresh{height:30px;font-size:12px;flex:none;gap:5px;color:#c5d9dc}
#refresh svg{width:15px}
#refresh[hidden]{display:none}
#blank::backdrop{background:#05070ac9}
main.wide{grid-template-columns:minmax(0,1fr)}
main.wide aside{display:none}
main.wide section{height:100%}
#panel,#monitor{font-size:13px;height:32px;gap:6px;padding:0 9px}
#panel{color:#c5d9dc}
#monitor[aria-pressed="true"]{background:#133a34;color:#81f2d4;border-color:#337e6e}
#monitor:disabled{opacity:.52;cursor:default}
#mini{position:absolute;border-radius:6px;box-shadow:0 0 0 1px #536274;overflow:hidden;touch-action:none;cursor:move;z-index:3}
#miniView{position:absolute;transform-origin:top left;pointer-events:none;overflow:hidden}
#miniTools{position:absolute;right:10px;top:10px;padding:3px;display:flex;gap:3px;background:#191d23eb;border-radius:6px;opacity:0;pointer-events:none;transition:opacity .15s}
#mini.resizing,#mini.edge{box-shadow:0 0 0 2px var(--accent)}
#mini.resizing #miniTools{opacity:0;pointer-events:none}
#mini.tools #miniTools,#mini:focus-within #miniTools{opacity:1;pointer-events:auto}
#miniTools button{width:28px;height:25px;padding:0;border-radius:5px;color:white;font-size:17px}
body.screen #mini{display:none}
@media(max-width:1220px){#info{display:none}.bar{gap:6px}}
@media(max-width:900px){#panel svg,#monitor svg,#state{display:none}}
@media(max-width:800px){main.wide{height:calc(100dvh - 68px)}main.wide section{flex:1}}
@media(max-width:570px){.bar{flex-wrap:wrap;height:auto!important;padding:5px 8px!important}.file{max-width:45%}.bar .fill{display:none}#panel,#monitor{font-size:12px;padding:0 6px}#full{padding:0 3px}header{gap:4px!important}header button{padding:0 4px!important}}
@media(max-width:930px){#info{display:none}}
@media(max-width:690px){header{flex-wrap:wrap;height:auto!important;padding-block:8px!important}.brand{flex-basis:100%}.brand small{display:inline!important}header .fill{display:none}}
#copy img{background:#fff;vertical-align:middle;max-width:100%;object-fit:contain;border-radius:.08em}
#copy sub,#copy sup{font-size:.62em;line-height:0}
#copy table{border-collapse:collapse;width:100%;table-layout:fixed;font-size:.76em;margin-bottom:.65em}
#copy td{border:1px solid currentColor;padding:.12em .25em}#copy td p{margin:0}
#copy math{font-family:"Cambria Math",math;white-space:nowrap;line-height:normal;margin:.06em 0}#copy math[display=block]{margin:.32em auto;display:block;width:fit-content}
#copy .warn{color:#b44d05;background:#ffe8c8;font-size:.6em;padding:.1em}
#marks{position:absolute;left:0;right:0;height:0;pointer-events:none}
#marks:before,#marks:after{position:absolute;content:"";top:0;transform:translateY(-50%);border:var(--mark) solid transparent}
#marks:before{left:0;border-left:calc(var(--mark)*1.32) solid #ffbf49}
#marks:after{right:0;border-right:calc(var(--mark)*1.32) solid #ffbf49}
footer{flex-direction:column;padding:14px 20px 17px;gap:11px}
.meter,.control{width:100%}.meter{font:13px Consolas,monospace;color:#bfccd8}.meter span{min-width:43px}
#remaining{font:14px Consolas;color:var(--text);min-width:55px}
.control{gap:8px}.control .quiet:not(#screenBtn){width:36px;padding:0}
#play{min-width:108px;height:43px;font-size:15px}
#play svg{fill:currentColor;stroke:none}
aside{padding:0 19px 10px;overflow:auto;scrollbar-width:thin;scrollbar-color:#48515b transparent}
h2,h3{margin:0;font-weight:600;font-size:15px;display:flex;align-items:center;gap:8px}
h2 svg{color:var(--accent)}.group{padding:18px 0;border-bottom:1px solid var(--line)}
.group:last-child{border:0;padding-bottom:8px}
#reset{font-size:12px;height:25px;padding:0 4px}
.slider{display:block;margin:13px 0 0}
.slider .row{font-size:13px;justify-content:space-between;color:#d6dce3}
output{color:var(--accent);font:14px Consolas,"Microsoft YaHei";display:flex;align-items:center;gap:5px}
output small{color:var(--mute);font:12px "Microsoft YaHei"}
input[type=range]{display:block;appearance:none;cursor:pointer;margin:2px 0 0;padding:0;width:100%;height:18px;background:linear-gradient(to right,var(--accent) var(--v),#3c444f var(--v)) center/100% 4px no-repeat}
input[type=range]::-webkit-slider-thumb{appearance:none;width:13px;height:13px;border-radius:50%;background:#f5ffff;box-shadow:0 0 0 1px #0b151a}
input[type=range]::-moz-range-thumb{width:13px;height:13px;background:#fff;border:0;border-radius:50%}
#seek{margin:0;flex:1}
.switches{display:grid;grid-template-columns:1fr 1fr;gap:15px 14px;margin-top:16px}
.toggle{display:flex;align-items:center;gap:8px;font-size:13px;color:#d6dce3;cursor:pointer;white-space:nowrap}
input[type=checkbox]{appearance:none;width:30px;height:18px;background:#48505a;border-radius:20px;margin:0;cursor:pointer;padding:3px}
input[type=checkbox]:checked{background:var(--accent)}
input[type=checkbox]:before{display:block;content:"";width:12px;height:12px;background:white;border-radius:50%;transition:.13s}
input[type=checkbox]:checked:before{transform:translateX(12px);background:#103f36}
select{height:32px;font-size:13px;padding:0 7px;max-width:58%}
.scheme{margin-top:16px;font-size:13px}
#notice{position:fixed;bottom:22px;left:50%;transform:translateX(-50%);max-width:min(92%,660px);background:#263d39;border:1px solid #47766b;color:#edfffb;border-radius:9px;box-shadow:0 8px 24px #0006;padding:12px 22px;z-index:20}
dialog{color:var(--text);max-width:min(560px,96vw);padding:24px;line-height:1.85;overflow:auto}
dialog::backdrop{background:#05070ac9}dialog p{color:#ced6de;margin:8px 0 14px}dialog h2{font-size:19px}dialog h3{color:var(--accent);font-size:14px}
kbd{font-size:12px;color:#cdd4df;border:1px solid #49525c;padding:2px 5px;border-radius:4px}
#drag{position:fixed;inset:15px;z-index:10;background:#0f2026f5;border:2px dashed var(--accent);border-radius:16px;pointer-events:none;place-content:center;font-size:22px;color:var(--accent)}
#drag:not([hidden]){display:grid}
@media(max-height:810px){.group{padding:12px 0}.slider{margin-top:9px}.switches{gap:12px}.scheme,.switches{margin-top:12px}header{height:58px}main{height:calc(100dvh - 58px);padding:12px;gap:12px}footer{padding:10px 16px 12px}.bar{height:46px}}
@media(max-width:1100px){main{grid-template-columns:minmax(0,1fr) 278px;padding:10px;gap:10px}aside{padding:0 15px}.optional{display:none}header{gap:6px;padding:0 12px}.brand small{display:none}.bar{padding:0 10px}.control{gap:4px}}
@media(max-width:800px){body{overflow:auto}main{display:flex;flex-direction:column;height:auto}section{height:70dvh;min-height:380px}aside{overflow:visible}.bar{height:44px}#info,.shortcut,.helptext{display:none}header button{padding:0 7px;font-size:13px}header button svg{display:none}.brand{font-size:17px;gap:5px}.brand svg{width:25px}footer{padding:10px;gap:6px}.control{gap:2px}#play{min-width:74px;padding:0 6px}.timeLabel{display:none}#remaining{min-width:44px}}
@media(max-height:715px) and (min-width:801px){.slider{margin-top:6px}.group{padding:9px 0}.scheme,.switches{margin-top:9px}.slider input{height:15px}} 
#editDraft[hidden],#draftFolder[hidden]{display:none}
#editDraft,#draftFolder{font-size:12px;padding:0 7px;height:30px;flex:none;gap:4px}
#editDraft{color:var(--accent)}
#editDraft svg,#draftFolder svg{width:15px}
#template:disabled{opacity:.6}
.file{min-width:0}
.bar:has(#editDraft:not([hidden])) #info{display:none}
@media(max-width:1080px){.bar:has(#editDraft:not([hidden])) #state{display:none}}
@media(max-width:1000px){#draftFolder{display:none}}
.language{display:flex;position:relative;align-items:center;flex:none}
.language svg{pointer-events:none;position:absolute;left:10px;width:16px;color:var(--accent)}
#language{padding:0 6px 0 31px;max-width:none;height:37px;min-width:112px;color:var(--text)}
#copy{font-family:"Microsoft YaHei","PingFang SC","Segoe UI Symbol","Cambria Math",sans-serif}
#copy math{font-family:"Cambria Math","STIX Two Math","STIXGeneral",math}
body{font-family:"Segoe UI","Microsoft YaHei UI","Microsoft YaHei","PingFang SC",-apple-system,sans-serif}
input[type=range],input[type=checkbox]{-webkit-appearance:none}
html[lang=en] .brand{letter-spacing:.1px}
html[lang=en] .toggle{font-size:12.5px;gap:6px}
html[lang=en] .switches{gap:14px 8px}
html[lang=en] .file{min-width:0}
html[lang=en] #panel,html[lang=en] #monitor{font-size:12px}
html[lang=en] .scheme select{max-width:64%;font-size:12px}
@media(max-width:1320px){html[lang=en] .brand small,html[lang=en] #info{display:none}}
@media(max-width:1170px){header{gap:7px;padding:0 13px}.brand small{display:none}header button{padding:0 9px}.shortcut{display:none}}
@media(max-width:1040px){.helptext{display:none}header button{font-size:13px}html[lang=en] .brand em{font-size:12px}html[lang=en] .toggle{font-size:12px}}
@media(max-width:910px){header button svg{display:none}#language{font-size:12px;min-width:98px;padding-left:26px}.language svg{left:7px;width:14px}header{gap:5px;padding:0 8px}.brand{gap:5px;font-size:17px}.brand svg{width:28px}header button{padding:0 7px}}
@media(max-width:815px){#help svg{display:block}#help span{display:none}.brand{flex-wrap:nowrap}header{flex-wrap:wrap}}
@media(max-width:760px){header{height:auto!important;padding:8px 10px;justify-content:center}.brand{flex-basis:100%;justify-content:center}.brand small{display:inline!important}header .fill{display:none}main.wide{height:calc(100dvh - 105px)}}
@media(max-width:570px){#help svg{display:none}#help span{display:inline}#help .helptext{display:none}.brand{flex-basis:auto}header .fill{display:block;flex:1}.brand small{display:none!important}header button{flex:1}header #help{flex:none}header{display:grid;grid-template-columns:minmax(0,1.2fr) auto auto;align-items:center}header .fill{display:none}.brand{justify-content:flex-start}.brand em{font-size:11px}.language{justify-self:end}header button,#language{font-size:12px}#language{height:31px}.brand svg{display:none}.bar .file{max-width:44%}.control .quiet:not(#screenBtn){width:29px}#screenBtn{font-size:12px;padding:0 5px}}



.edition{font:600 11px "Segoe UI",sans-serif;letter-spacing:0;color:#9cadbc;border:1px solid #374854;border-radius:4px;padding:2px 5px}
@media(max-width:1320px){.edition{display:none}}
#copy .nativeEq{border-radius:0;max-width:100%;object-fit:contain;vertical-align:middle;margin:0 .04em}
#stage:not([data-theme=light]) .nativeEq{filter:invert(1) hue-rotate(180deg)}
</style></head>
<body>
<header>
<div class="brand"><svg viewBox="0 0 36 36" stroke-width="2.6"><path d="M12 4H7a3 3 0 0 0-3 3v7M24 4h5a3 3 0 0 1 3 3v7M4 22v7q0 3 3 3h5M32 22v7q0 3-3 3h-5M11 12h14M11 18h14M11 24h8"/></svg>镜读<small>录课提词器</small><em>Mrustard</em><span class="edition">Python</span></div>
<div class="fill"></div><button id="help" class="quiet" data-i="help"><span>帮助<span class="helptext">与快捷键</span></span></button>
<label class="language"><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="9.5"/><ellipse cx="12" cy="12" rx="4.2" ry="9.5"/><path d="M2.5 12h19"/></svg><select id="language" aria-label="界面语言" title="切换语言"><option value="zh-CN" lang="zh-CN">简体中文</option><option value="en" lang="en">English</option></select></label>
<button id="template" title="新建并打开一个单独的空白 Word 讲稿" data-i="file">专用讲稿</button>
<button id="open" class="primary" data-i="folder">载入 Word</button>
<button id="second" data-i="screen">教师窗口</button>
<input hidden type="file" id="file" accept=".docx,.doc,.txt">
</header>
<main><section>
<div class="bar"><div class="file"><span data-i="file" style="display:flex"></span><span id="filename">加载讲稿…</span></div><button id="refresh" hidden class="quiet" data-i="reset" title="读取 Word 中已保存的修改">刷新讲稿</button><button hidden id="editDraft" class="quiet" data-i="file" title="在 Word 中重新打开当前专用讲稿">编辑本稿</button><button hidden id="draftFolder" class="quiet" data-i="folder" title="打开专用讲稿所在文件夹" aria-label="打开讲稿文件夹"></button><span id="info"></span><div class="fill"></div><span id="state">待播放</span>
<button id="monitor" aria-pressed="false" title="同屏显示正向字幕（P）" data-i="screen">复制屏小窗</button>
<button id="panel" aria-controls="settings" aria-expanded="true" title="收起或展开右侧设置（S）" data-i="tune">收起设置</button>
<button id="full" class="quiet" data-i="full" title="全屏提词（F）" aria-label="全屏提词"></button></div>
<div id="stage" title=""><div id="plane"><div id="flip"><div id="scroll"><article id="copy"></article></div></div><div id="marks"></div></div>
<div id="mini" hidden aria-label="操作员正向跟读小窗"><div id="miniView"></div><div id="miniTools"><button id="smaller" title="缩小">−</button><button id="larger" title="放大">+</button><button id="hideMini" title="关闭小窗（P）">×</button></div></div></div>
<footer>
<div class="meter"><span id="percent">0.0%</span><input id="seek" type="range" min="0" max="100000" value="0" aria-label="讲稿进度"><div class="muted timeLabel">预计剩余</div><div id="remaining">00:00</div></div>
<div class="control"><button aria-label="回到开头" id="home" class="quiet" data-i="home" title="回到开头（Home）"></button><button aria-label="跳到结尾" id="end" class="quiet" data-i="end" title="跳到结尾（End）"></button><button aria-label="上一段" id="prev" class="quiet" data-i="up" title="上一段（Page Up）"></button>
<button id="play" class="primary">播放</button><button aria-label="下一段" id="next" class="quiet" data-i="down" title="下一段（Page Down）"></button>
<div class="fill"></div><span class="muted shortcut"><kbd>空格</kbd> 播放 / 暂停　 按住 <kbd>↑</kbd> <kbd>↓</kbd> 快滚</span>
<button class="quiet" id="screenBtn" data-i="full" title="全屏提词（F）">全屏</button></div>
</footer></section>
<aside id="settings">
<div class="group"><div class="row"><h2 data-i="tune">提词设置</h2><div class="fill"></div><button class="quiet" id="reset" data-i="reset">恢复默认</button></div>
<div id="sliders"></div></div>
<div class="group"><h2 data-i="view">画面与方向</h2><div class="switches">
<label class="toggle"><input type="checkbox" id="mx">左右镜像</label>
<label class="toggle"><input type="checkbox" id="my">上下翻转</label>
<label class="toggle"><input type="checkbox" id="rev">反向滚动</label>
<label class="toggle"><input type="checkbox" id="cue">视线标记</label>
</div>
<div class="row scheme">画面配色<div class="fill"></div><select id="theme"><option value="dark">黑底白字</option><option value="light">白底黑字</option><option value="warm">黑底黄字</option></select></div>
<div class="row scheme">翻转范围<div class="fill"></div><select id="target" title="单屏时，翻转始终作用于当前画面"><option value="teacher">仅教师屏</option><option value="both">双屏同步</option></select></div>
</div>
<div class="group"><div class="row"><h2 data-i="eye">阅读位置</h2></div><div id="guides"></div></div>
</aside></main>
<div hidden id="drag">松开鼠标，载入 Word 讲稿</div><div hidden id="notice" role="status"></div>
<dialog id="guide"><div class="row"><h2>使用镜读</h2><div class="fill"></div><button id="close">关闭</button></div>
<h3>新建专用讲稿</h3><p>点击「专用讲稿」，电脑会直接打开一份空白 Word。粘贴老师的稿子时选择「保留源格式」，按 Ctrl+S 保存，提词画面会自动更新。更新后按空格播放。</p>
<h3>继续修改</h3><p>点击「编辑本稿」回到当前 Word。每次保存，提词器都会重新读取同一个文件。文件夹图标可打开「文档」里的「镜读讲稿」。再次点击「专用讲稿」会另外新建一份，旧稿会保留。</p>
<h3>其他文件</h3><p>如果另存、改名或移动了文件，请点「载入 Word」选择新文件。手动载入的 .docx 或 TXT 可以用「刷新讲稿」重新读取。讲稿只在本机处理。</p>
<h3>颜色与视线</h3><p>保留 Word 字体颜色和突出显示颜色，黑字和自动颜色随配色切换。过浅或过深的彩字会在相应背景上加衬底。「视线高度」只移动三角标记。</p>
<h3>单屏录课</h3><p>滚轮或拖动画面定位，点击「全屏」隐藏面板。按空格开始或暂停，Esc 退出全屏。黄色箭头指向当前阅读位置。</p>
<h3>复制屏与操作员小窗</h3><p>显示模式为「复制」时，保持教师窗口关闭。按提词镜需要设置左右镜像或上下翻转，再点「复制屏小窗」或按 P。小窗始终正向跟读，两块屏幕都能看到它。拖动四边或四角可缩放，拖动中间可移动并停靠在上方或下方。鼠标移入后也可点击加减号调整大小。全屏时按 P 也能切换小窗。按 S 收起或展开侧栏。</p>
<h3>双屏和提词镜</h3><p>将系统显示模式设为「扩展」。点击「教师窗口」，把新窗口拖到提词屏，双击画面全屏。控制台保持打开。打开「左右镜像」后，默认只翻转教师屏，单屏时直接翻转当前画面。「上下翻转」用于倒装屏幕，「反向滚动」让讲稿从当前位置往回走。停在开头时反向播放会从末尾开始。</p>
<h3>键盘控制</h3><p>按住 ↑ 稿子向下快滚，按住 ↓ 稿子向上快滚。松开后按原速度和方向继续播放，原先暂停的则停在新位置。常规速度用「滚动速度」滑块设置。</p><p>空格 播放或暂停　 ← / → 退进一行<br>Page Up / Page Down 上一段或下一段　 Home / End 首尾<br>加号 / 减号 调整字号　 F 全屏<br>M 左右镜像　 V 上下翻转　 R 反向滚动</p>
<h3>Word 显示范围</h3><p>Windows 版会对未能直接识别的 WMF 和 EMF 预览尝试调用本机图形组件。支持 Word 内置公式和带常见 WMF 矢量预览的 MathType 公式，保留图片、上下标和简单表格。字号变化时公式随正文缩放。录制前请核对图文，缺少预览的对象、特殊字体和复杂图形可能显示不全。页眉、页脚、批注和原分页不显示。</p>
<button id="demo" data-i="file">重新打开试读稿</button></dialog>
<script>
'use strict';
const $=id=>document.getElementById(id);
const icons={folder:'M3 18V5h7l2 3h9v3M3 19l2-8h17l-2 8Z',screen:'M2 4h20v13H2zM12 17v4m-5 0h10',file:'M5 2h9l5 5v15H5zM14 2v6h5M9 12h6m-6 4h6',help:'M22 12a10 10 0 1 1-20 0 10 10 0 0 1 20 0M9 9a3 3 0 1 1 5 2l-2 2v1m0 3h.1',full:'M3 9V3h6m6 0h6v6M3 15v6h6m6 0h6v-6',home:'M5 5v14M19 5 9 12l10 7Z',up:'M5 6h14M5 17l7-7 7 7',down:'M5 18h14M5 7l7 7 7-7',play:'M6 3v18l15-9Z',pause:'M5 4h5v16H5zM14 4h5v16h-5z',reset:'M3 4v6h6M3 10a9 9 0 1 1 1 7',tune:'M3 6h8m4 0h6M3 12h4m4 0h10M3 18h11m4 0h3M11 4v4m-4 2v4m7 2v4',view:'M12 2v20M8 5 2 18h6zM16 5l6 13h-6z',eye:'M2 12q10-15 20 0-10 15-20 0M15 12a3 3 0 1 1-6 0 3 3 0 1 1 6 0'};
icons.end='M19 5v14M5 5l10 7-10 7Z';
const icon=k=>'<svg aria-hidden="true" viewBox="0 0 24 24"><path d="'+icons[k]+'"/></svg>';
document.querySelectorAll('[data-i]').forEach(b=>b.insertAdjacentHTML('afterbegin',icon(b.dataset.i)));
let timeout;
function note(msg,ms=4500){clearTimeout(timeout);$('notice').dataset.message=msg;$('notice').textContent=tr(msg);$('notice').hidden=false;timeout=setTimeout(()=>$('notice').hidden=true,ms)}





// Resolve Word direct formatting, character and paragraph styles, and theme colours.
function wordPaint(styles,theme,settings){
 const rgb=t=>/^[0-9a-f]{6}$/i.test(t||'')?t.toUpperCase():'';
 const scheme=new Map(), index=new Map(),cached=new Map(),defaults={};
 const alias=new Map(Object.entries({dark1:'dk1',dark2:'dk2',light1:'lt1',light2:'lt2',text1:'dk1',text2:'dk2',background1:'lt1',background2:'lt2',hyperlink:'hlink',followedHyperlink:'folHlink'}));
 const map=all(settings,'clrSchemeMapping')[0];
 for(const [n,k] of Object.entries({text1:'t1',text2:'t2',background1:'bg1',background2:'bg2'})){
  const v=attr(map,k);if(v)alias.set(n,alias.get(v)||v)
 }
 for(const x of kids(all(theme,'clrScheme')[0])){
  const c=x.firstElementChild;scheme.set(x.localName,rgb(attr(c))||rgb(attr(c,'lastClr')))
 }
 for(const s of all(styles,'style')){
  const id=attr(s,'styleId');index.set(id,s);
  if(['1','true','on'].includes(attr(s,'default')))defaults[attr(s,'type')]=id;
 }
 const markers=new Map(Object.entries({black:'000000',white:'FFFFFF',yellow:'FFFF00',red:'FF0000',green:'00FF00',blue:'0000FF',cyan:'00FFFF',magenta:'FF00FF',darkBlue:'000080',darkCyan:'008080',darkGreen:'008000',darkMagenta:'800080',darkRed:'800000',darkYellow:'808000',darkGray:'808080',lightGray:'C0C0C0'}));
 function resolve(c,fill=false){
  const base=rgb(attr(c,fill?'fill':'val')),key=attr(c,fill?'themeFill':'themeColor');
  const col=scheme.get(alias.get(key)||key);
  if(!col)return base;
  const prefix=fill?'themeFill':'theme',tint=attr(c,prefix+'Tint'),shade=attr(c,prefix+'Shade');
  if(!tint&&!shade)return col;
  const amount=parseInt(tint||shade,16)/255;
  if(!Number.isFinite(amount))return base||col;
  const [r,g,b]=col.match(/../g).map(x=>parseInt(x,16)/255);
  const hi=Math.max(r,g,b),lo=Math.min(r,g,b),l=(hi+lo)/2,light=tint?1-(1-l)*amount:l*amount;
  const scale=(l===1||l===0)?0:Math.min(light,1-light)/Math.min(l,1-l);
  const out=[r,g,b].map(v=>clamp(Math.round((light+(v-l)*scale)*255),0,255).toString(16).padStart(2,'0')).join('').toUpperCase();
  if(base&&out.match(/../g).every((v,i)=>Math.abs(parseInt(v,16)-parseInt(base.slice(2*i,2*i+2),16))<=2))return base;
  return out
 }
 function props(pr){
  let q={};if(!pr)return q;
  const c=child(pr,'color'),h=child(pr,'highlight'),s=child(pr,'shd');
  if(c)q.fg=resolve(c);
  if(h)q.hl=markers.get(attr(h))||'';
  if(s)q.bg=resolve(s,true);
  return q
 }
 function style(key,depth=0){
  if(!key||depth>25||!index.has(key))return {};
  if(!cached.has(key)){
   const s=index.get(key);
   cached.set(key,{...style(val(s,'basedOn'),depth+1),...props(child(s,'rPr'))})
  }
  return cached.get(key)
 }
 const fallback=props(child(all(styles,'rPrDefault')[0],'rPr'));
 const luminance=c=>c.match(/../g).map(h=>parseInt(h,16)/255).reduce((sum,x,i)=>sum+[.2126,.7152,.0722][i]*(x<.04045?x/12.92:((x+.055)/1.055)**2.4),0);
 function paint(out,pr,par){
  const q={...fallback,...style(par||defaults.paragraph),...style(val(pr,'rStyle')||defaults.character),...props(pr)};
  const fg=q.fg,bg=q.hl||q.bg;
  if(bg){
   out.style.backgroundColor='#'+bg;
   out.style.color=fg?'#'+fg:luminance(bg)>.18?'black':'white';
   if(fg&&Math.abs(luminance(fg)-luminance(bg))<.1)out.style.textShadow='0 0 .07em '+(luminance(fg)>.18?'black':'white');
  }else if(fg&&fg!=='000000'){
   out.style.color='#'+fg;
   const lum=luminance(fg);
   if(lum>.4)out.classList.add('lightInk');
   if(lum<.085)out.classList.add('darkInk')
  }
 }
 return paint
}

// Read a MathType or Equation Editor WMF preview as inert vector drawing records.
// The embedded OLE binary and WMF escape payloads are never executed.
function equationPreview(bytes){
 const sv=(tag,props={})=>{const e=document.createElementNS('http://www.w3.org/2000/svg',tag);for(const [a,b] of Object.entries(props))e.setAttribute(a,String(b));return e};
 if(bytes.length<28||bytes.length>8000000)return null;
 const b=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);
 const u=p=>b.getUint16(p,true),s=p=>b.getInt16(p,true),d=p=>b.getUint32(p,true);
 const placeable=d(0)===0x9ac6cdd7;
 let at=placeable?22:0;
 if(u(at+2)!==9||![1,2].includes(u(at)))return null;
 let X=placeable?s(6):0,Y=placeable?s(8):0,W=placeable?s(10)-X:0,H=placeable?s(12)-Y:0;
 at+=18;
 const vector=sv('svg',{'aria-hidden':'true',preserveAspectRatio:'xMidYMid meet'});
 vector.style.cssText='width:100%;height:auto;display:block;fill:currentColor;stroke:none;overflow:visible';
 let state={x:0,y:0,align:0,fg:'currentColor',font:null,pen:{color:'currentColor',width:1},brush:'none'};
 const objects=[],saved=[],decoder=new TextDecoder('windows-1252');
 const add=obj=>{let i=objects.indexOf(null);if(i<0)i=objects.length;if(i>4096)throw Error('对象过多');objects[i]=obj};
 const color=p=>{
  const rgb=Array.from(bytes.subarray(p,p+3),c=>c.toString(16).padStart(2,'0')).join('');
  return rgb==='000000'?'currentColor':'#'+rgb
 };
 function select(o){
  if(!o)return;
  if(o.kind==='font')state.font=o;
  if(o.kind==='pen')state.pen=o;
  if(o.kind==='brush')state.brush=o.color
 }
 const symbols={32:' ',34:'∀',36:'∃',39:'∋',42:'∗',45:'−',64:'≅',92:'∴',94:'⊥',126:'∼',160:'€',161:'ϒ',162:'′',163:'≤',164:'⁄',165:'∞',166:'ƒ',167:'♣',168:'♦',169:'♥',170:'♠',171:'↔',172:'←',173:'↑',174:'→',175:'↓',176:'°',177:'±',178:'″',179:'≥',180:'×',181:'∝',182:'∂',183:'•',184:'÷',185:'≠',186:'≡',187:'≈',188:'…',191:'↵',192:'ℵ',193:'ℑ',194:'ℜ',195:'℘',196:'⊗',197:'⊕',198:'∅',199:'∩',200:'∪',201:'⊃',202:'⊇',203:'⊄',204:'⊂',205:'⊆',206:'∈',207:'∉',208:'∠',209:'∇',213:'∏',214:'√',215:'⋅',216:'¬',217:'∧',218:'∨',219:'⇔',220:'⇐',221:'⇑',222:'⇒',223:'⇓',224:'◊',225:'⟨',229:'∑',241:'⟩',242:'∫'};
 function glyph(code,font){
  if(font.symbol){
   if(code>=65&&code<=90)return 'ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ'[code-65];
   if(code>=97&&code<=122)return 'αβχδεφγηιϕκλμνοπθρστυϖωξψζ'[code-97];
   if(symbols[code])return symbols[code];
   if(code>=230)return String.fromCharCode(0xf000+code)
  }
  if(font.extra){
   if(code===76)return '⋯';
   if(code===77)return '⋮';
   if(code===79)return '⋱';
   return String.fromCharCode(0xf000+code)
  }
  return code>=32?decoder.decode(Uint8Array.of(code)):''
 }
 let elements=0,largest=0,baseline=0,chars=0,records=0;
 const baselines=new Map();
 function path(tag,properties,fill=false){
  const pen=state.pen;
  vector.append(sv(tag,{...properties,fill:fill?state.brush:'none',stroke:pen.color,'stroke-width':pen.width||Math.max(1,W/800),'stroke-linejoin':'round','stroke-linecap':'butt'}));elements++
 }
 function textRun(pos,count,left,top,limit,flags){
  const font=state.font;
  if(!font||!count)return;
  if(pos+count>limit||count>8192||chars+count>32000||flags&16)throw Error('无法识别字体记录');
  const offset=pos+count+(count%2);
  const spacing=offset+2*count<=limit;
  const xList=[];let content='';
  let x=(state.align&1)?state.x:left,y=(state.align&1)?state.y:top;
  if((state.align&24)!==24)y+=(state.align&8)?-font.em*.2:font.em*.86;
  let advance=0;
  for(let i=0;i<count;i++){
   let ch=glyph(bytes[pos+i],font);
   if(ch){xList.push(x+advance);content+=ch}
   if(spacing)advance+=s(offset+i*2)
  }
  if(!content)return;
  if(font.em>largest){largest=font.em;baselines.clear()}
  if(font.em===largest)baselines.set(y,(baselines.get(y)||0)+count);
  chars+=count;
  const family=font.extra&&content!=='⋯'?'MT Extra, Cambria Math, serif':font.symbol&&/[\uf000-\uf0ff]/u.test(content)?'Symbol, Cambria Math, serif':font.sans?'Arial, sans-serif':'Times New Roman, Cambria Math, serif';
  const e=sv('text',{x:spacing?xList.join(' '):x,y,'font-family':family,'font-size':font.em,'font-style':font.italic?'italic':'normal','font-weight':font.weight>=600?700:400,fill:state.fg,stroke:'none','text-anchor':(state.align&6)===6?'middle':(state.align&2)?'end':'start'});
  e.style.whiteSpace='pre';e.style.fontKerning='none';e.style.fontVariantLigatures='none';
  if(font.angle)e.setAttribute('transform','rotate('+(-font.angle/10)+' '+x+' '+y+')');
  e.textContent=content;vector.append(e);elements++;
  if(state.align&1)state.x=x+advance
 }
 while(at+6<=bytes.length){
  const length=d(at)*2,cmd=u(at+4),p=at+6,end=at+length;
  if(length<6||end>bytes.length||++records>50000||elements>10000)return null;
  if(cmd===0)break;
  switch(cmd){
   case 0x20b:Y=s(p);X=s(p+2);break;
   case 0x20c:H=s(p);W=s(p+2);break;
   case 0x209:state.fg=color(p);break;
   case 0x12e:state.align=u(p);break;
   case 0x1e:saved.push({...state});break;
   case 0x127:if(saved.length)state=saved.pop();break;
   case 0x2fb:{
    const name=decoder.decode(bytes.subarray(p+18,Math.min(p+50,end))).split('\0')[0].trim();
    const em=Math.abs(s(p));
    add({kind:'font',em:em||12,angle:s(p+4),weight:s(p+8),italic:!!bytes[p+10],symbol:/^symbol$/i.test(name),extra:/^mt extra$/i.test(name),sans:/arial|calibri|helvetica/i.test(name)});break
   }
   case 0x2fa:add({kind:'pen',width:Math.abs(s(p+2)),color:(u(p)&15)===5?'none':color(p+6)});break;
   case 0x2fc:add({kind:'brush',color:u(p)===1?'none':color(p+2)});break;
   case 0x12d:select(objects[u(p)]);break;
   case 0x1f0:if(u(p)<objects.length)objects[u(p)]=null;break;
   case 0x214:state.x=s(p+2);state.y=s(p);break;
   case 0x213:{
    const x=s(p+2),y=s(p);path('line',{x1:state.x,y1:state.y,x2:x,y2:y});state.x=x;state.y=y;break
   }
   case 0x324:case 0x325:{
    let points=[],num=u(p);
    if(p+2+num*4>end||num>16000)return null;
    for(let i=0;i<num;i++)points.push(s(p+2+i*4)+','+s(p+4+i*4));
    path(cmd===0x324?'polygon':'polyline',{points:points.join(' ')},cmd===0x324);break
   }
   case 0x41b:case 0x418:{
    const x=s(p+6),y=s(p+4),width=s(p+2)-x,height=s(p)-y;
    if(cmd===0x41b)path('rect',{x,y,width,height},true);
    else path('ellipse',{cx:x+width/2,cy:y+height/2,rx:width/2,ry:height/2},true);break
   }
   case 0xa32:{const flags=u(p+6);textRun(p+8+((flags&6)?8:0),u(p+4),s(p+2),s(p),end,flags);break}
   case 0x521:{const n=u(p),q=p+2+n+(n%2);textRun(p+2,n,s(q+2),s(q),q,0);break}
   case 0x626:break;
   case 0x102:case 0x201:case 0x103:case 0x104:case 0x106:case 0x107:case 0x108:case 0x20d:case 0x20e:case 0x231:break;
   default:return null;
  }
  at=end
 }
 if(!elements||!largest||W<=0||H<=0||W/largest>250||H/largest>250)return null;
 baseline=[...baselines].sort((a,b)=>b[1]-a[1]||Math.abs(a[0]-Y-H*.62)-Math.abs(b[0]-Y-H*.62))[0][0];
 const pad=largest*.028;
 const ratio=(W+2*pad)/largest;
 vector.setAttribute('viewBox',[X-pad,Y-pad,W+2*pad,H+2*pad].join(' '));
 const box=el('span');box.className='mtEq';box.setAttribute('role','img');box.setAttribute('aria-label','MathType 公式');
 box.style.width=ratio+'em';
 if(ratio>11){box.style.display='block';box.style.margin='.16em auto'}
 else box.style.verticalAlign=(-(H+Y+pad-baseline)/largest)+'em';
 box.append(vector);
 return box
}

// Read only the required parts of the local OPC package.
const kids=(n,k)=>Array.from(n?.children||[]).filter(e=>!k||e.localName===k);
const child=(n,k)=>kids(n,k)[0], all=(n,k)=>Array.from(n?.getElementsByTagNameNS('*',k)||[]);
const attr=(n,k='val')=>Array.from(n?.attributes||[]).find(a=>a.localName===k)?.value;
const val=(n,k,d='')=>attr(child(n,k))??d;
const on=(n,k)=>!!child(n,k)&&!['0','false','off','none'].includes(val(n,k));
const el=(k,t)=>{const e=document.createElement(k);if(t!=null)e.textContent=t;return e};
const clamp=(v,min,max)=>Math.max(min,Math.min(max,v));
// Bounded raw DEFLATE reader for local browsers without deflate-raw streams.
function expandRaw(bytes,size){
 const out=new Uint8Array(size);
 let pos=0,index=0,acc=0,have=0;
 function bad(){throw Error('文档内容异常。')}
 function bits(n){
  while(have<n){if(index>=bytes.length)bad();acc|=bytes[index++]<<have;have+=8}
  let value=acc&((1<<n)-1);acc>>>=n;have-=n;return value
 }
 function tree(lengths){
  const groups=Array.from({length:16},()=>new Map());let code=0;
  for(let n=1;n<16;n++){code<<=1;for(let k=0;k<lengths.length;k++)if(lengths[k]===n){
   if(code>=1<<n)bad();groups[n].set(code++,k)
  }}
  return ()=>{
   let k=0;for(let n=1;n<16;n++){k=2*k+bits(1);let v=groups[n].get(k);if(v!==undefined)return v}
   bad()
  }
 }
 let fixed=null,last=false,blocks=0;
 const lengths=[3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258];
 while(!last){
  if(++blocks>100000)bad();
  last=bits(1);const mode=bits(2);
  if(mode===3)bad();
  if(mode===0){
   acc=have=0;const n=bits(16);if(bits(16)!==(n^65535)||pos+n>size||index+n>bytes.length)bad();
   out.set(bytes.subarray(index,index+n),pos);index+=n;pos+=n;continue
  }
  let token,distance;
  if(mode===1){
   if(!fixed)fixed=[tree(Array.from({length:288},(_,i)=>i<144?8:i<256?9:i<280?7:8)),tree(Array(32).fill(5))];
   [token,distance]=fixed
  }else{
   const a=bits(5)+257,b=bits(5)+1,c=bits(4)+4,order=[16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15];
   const meta=Array(19).fill(0);for(let i=0;i<c;i++)meta[order[i]]=bits(3);
   const next=tree(meta),lens=[];
   while(lens.length<a+b){
    let k=next();if(k===16&&!lens.length)bad();
    if(k<=15)lens.push(k);
    else{const repeat=k===16?3+bits(2):k===17?3+bits(3):11+bits(7);lens.push(...Array(repeat).fill(k===16?lens[lens.length-1]:0))}
   }
   if(lens.length!==a+b||!lens[256])bad();token=tree(lens.slice(0,a));distance=tree(lens.slice(a))
  }
  for(;;){
   const k=token();if(k===256)break;
   if(k<256){if(pos>=size)bad();out[pos++]=k;continue}
   const li=k-257;if(li>28)bad();
   const n=lengths[li]+bits(li<8||li===28?0:(li>>2)-1),dt=distance();
   if(dt>=30)bad();const ex=(dt>>1)-1;
   const dist=dt<4?dt+1:1+((2+(dt&1))<<ex)+bits(ex);
   if(dist>pos||pos+n>size)bad();
   for(let i=0;i<n;i++){out[pos]=out[pos-dist];pos++}
  }
 }
 if(pos!==size)bad();return out
}
const rawStreams=(()=>{try{new DecompressionStream('deflate-raw');return true}catch{return false}})();


async function unzip(buf){
 const v=new DataView(buf),u=i=>v.getUint16(i,true),l=i=>v.getUint32(i,true),bytes=new Uint8Array(buf),dec=new TextDecoder();
 let end=bytes.length-22;
 while(end>=Math.max(0,bytes.length-65557)&&l(end)!==0x06054b50)end--;
 if(end<0||l(end)!==0x06054b50)throw Error('无法读取文档。请用 Word 另存为未加密的 .docx。');
 const map=new Map();let total=0,p=l(end+16);
 for(let i=0;i<u(end+10);i++){
  if(l(p)!==0x02014b50)throw Error('文档压缩目录损坏。');
  let name=dec.decode(bytes.subarray(p+46,p+46+u(p+28)));
  map.set(name,{pos:l(p+42),mode:u(p+10),c:l(p+20),n:l(p+24)});p+=46+u(p+28)+u(p+30)+u(p+32)
 }
 return async function read(name,xml=false){
  if(!map.has(name))return null;
  const {pos,mode,c,n}=map.get(name);
  if(n>80*1024*1024||(total+=n)>260*1024*1024)throw Error('图文数据过大，请拆分讲稿后再试。');
  const start=pos+30+u(pos+26)+u(pos+28),data=bytes.subarray(start,start+c);
  if(![0,8].includes(mode))throw Error('压缩方式不支持，请用 Word 重新保存。');
  let out=data;
  if(mode===8&&!rawStreams)out=expandRaw(data,n);
  else if(mode===8){
   const stream=new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
   out=new Uint8Array(n);let offset=0;
   for(;;){let {value,done}=await stream.read();if(done)break;if(offset+value.length>n){await stream.cancel();throw Error('文档内容异常。')}out.set(value,offset);offset+=value.length}
   if(offset!==n)throw Error('文件不完整，请重新保存。');
  }
  if(!xml)return out;
  const raw=new TextDecoder(out[0]===255?'utf-16le':'utf-8').decode(out);
  if(/<!DOCTYPE/i.test(raw))throw Error('不支持含外部声明的文档。');
  const x=new DOMParser().parseFromString(raw,'application/xml');
  if(x.querySelector('parsererror'))throw Error('Word 文档结构不完整。');
  return x;
 }
}
// Convert native Office Math structures to browser MathML.
function M(tag,...nodes){const n=document.createElementNS('http://www.w3.org/1998/Math/MathML',tag);n.append(...nodes.filter(x=>x!=null));return n}
function formula(root,warn,paint,par){
 const mo=s=>M('mo',s);
 function cv(n){
  if(!n)return M('mrow');
  const t=n.localName,pr=child(n,t+'Pr'),at=k=>cv(child(n,k)),group=()=>M('mrow',...kids(n).filter(x=>!x.localName.endsWith('Pr')).map(cv));
  switch(t){
   case 'r':{
    const text=kids(n,'t').map(x=>x.textContent).join('');
    const run=on(pr,'nor')||on(pr,'lit')?M('mtext',text):M('mrow',...(text.match(/\d+(?:\.\d+)?|sin|cos|tan|cot|log|lim|exp|ln|[\s\S]/gu)||[]).map(s=>/^\d/.test(s)?M('mn',s):/\s|[\u4e00-\u9fff]/u.test(s)?M('mtext',s===' '?'\u00a0':s):/\p{L}/u.test(s)?M('mi',s):mo(s)));
    paint(run,kids(n,'rPr').find(v=>v.namespaceURI!==n.namespaceURI)||pr,par);return run
   }
   case 'f':{let f=M('mfrac',at('num'),at('den'));if(val(pr,'type')==='noBar')f.setAttribute('linethickness','0');return f}
   case 'rad':return on(pr,'degHide')||!child(n,'deg')?.textContent?M('msqrt',at('e')):M('mroot',at('e'),at('deg'));
   case 'sSup':return M('msup',at('e'),at('sup'));
   case 'sSub':return M('msub',at('e'),at('sub'));
   case 'sSubSup':return M('msubsup',at('e'),at('sub'),at('sup'));
   case 'sPre':return M('mmultiscripts',at('e'),M('mprescripts'),at('sub'),at('sup'));
   case 'func':return M('mrow',at('fName'),at('e'));
   case 'limLow':case 'limUpp':return M(t==='limLow'?'munder':'mover',at('e'),at('lim'));
   case 'nary':{
    let op=mo(val(pr,'chr','∫')),low=!on(pr,'subHide'),hi=!on(pr,'supHide'),above=val(pr,'limLoc')==='undOvr';
    if(low||hi)op=M(above?(low&&hi?'munderover':low?'munder':'mover'):(low&&hi?'msubsup':low?'msub':'msup'),op,low?at('sub'):null,hi?at('sup'):null);
    return M('mrow',op,at('e'))
   }
   case 'd':{let row=M('mrow'),a=val(pr,'begChr','('),b=val(pr,'endChr',')');if(a)row.append(mo(a));kids(n,'e').forEach((v,i)=>{if(i)row.append(mo(val(pr,'sepChr','|')));row.append(cv(v))});if(b)row.append(mo(b));return row}
   case 'bar':case 'acc':case 'groupChr':{
    let under=val(pr,'pos',t==='acc'?'top':'bot')==='bot',c=val(pr,'chr',t==='bar'?'¯':t==='acc'?'^':'⏟');
    c=({'̂':'^','̅':'¯','⃗':'→','̇':'˙','̈':'¨','̃':'~'})[c]||c;
    return M(under?'munder':'mover',at('e'),mo(c))
   }
   case 'eqArr':return M('mtable',...kids(n,'e').map(v=>M('mtr',M('mtd',cv(v)))));
   case 'm':return M('mtable',...kids(n,'mr').map(v=>M('mtr',...kids(v,'e').map(e=>M('mtd',cv(e))))));
   case 'borderBox':case 'box':return at('e');
   case 'phant':return M('mphantom',at('e'));
   case 'oMath':case 'num':case 'den':case 'e':case 'sub':case 'sup':case 'deg':case 'lim':case 'fName':case 'ins':return group();
   default:warn();return group()
  }
 }
 const math=M('math',cv(root));if(root.parentElement?.localName==='oMathPara')math.setAttribute('display','block');
 return math;
}
function numbering(x,styles){
 const levels=new Map(),ids=new Map(),counters=new Map(),links=new Map();
 for(let a of all(x,'abstractNum'))for(let lv of kids(a,'lvl'))levels.set(attr(a,'abstractNumId')+'-'+attr(lv,'ilvl'),lv);
 for(let id of all(x,'num'))ids.set(attr(id,'numId'),id);
 for(let s of all(styles,'style'))links.set(attr(s,'styleId'),child(child(s,'pPr'),'numPr'));
 return pr=>{
  let q=child(pr,'numPr')||links.get(val(pr,'pStyle')),i=val(q,'numId'),k=clamp(+val(q,'ilvl',0),0,8),src=ids.get(i);if(!src||i==='0')return '';
  const lv=z=>levels.get(val(src,'abstractNumId')+'-'+z),level=lv(k);
  if(!level)return '';
  let seq=counters.get(i)||[];seq.length=k+1;let ov=kids(src,'lvlOverride').find(o=>+attr(o,'ilvl')===k);
  seq[k]=(seq[k]??(+val(ov,'startOverride',val(level,'start','1'))-1))+1;counters.set(i,seq);
  if(val(level,'numFmt')==='bullet')return '• ';
  return val(level,'lvlText','%1.').replace(/%(\d)/g,(_,j)=>{
   let v=seq[j-1]||1,f=val(lv(j-1),'numFmt');
   return /Letter/.test(f)&&v<=26?String.fromCharCode((f==='upperLetter'?64:96)+v):String(v)
  })+' '
 }
}
async function readWord(buf,urls){
 const read=await unzip(buf),doc=await read('word/document.xml',true),body=all(doc,'body')[0];
 if(!body)throw Error('找不到 Word 正文，请检查文件格式。');
 const rels=await read('word/_rels/document.xml.rels',true),styles=await read('word/styles.xml',true);
 const number=numbering(await read('word/numbering.xml',true),styles);
 const themePath=attr(all(rels,'Relationship').find(r=>attr(r,'Type')?.endsWith('/theme')),'Target')||'theme/theme1.xml';
 const paint=wordPaint(styles,await read(themePath.startsWith('/')?themePath.slice(1):'word/'+themePath,true),await read('word/settings.xml',true));
 const media=new Map(),cache=new Map(),vectors=new Map(),frag=document.createDocumentFragment();let misses=0,complex=false;
 for(const r of all(rels,'Relationship')){
  if(attr(r,'TargetMode')==='External'||!attr(r,'Type')?.endsWith('/image'))continue;
  let file=attr(r,'Target');if(!file)continue;
  try{media.set(attr(r,'Id'),decodeURIComponent(new URL(file,'https://local.invalid/word/document.xml').pathname.slice(1)))}catch{}
 }
 
 async function systemPreview(data,node){
  if(!@@WINDOWS@@||!data||data.byteLength>8388608)return null;
  const response=await fetch('./preview',{method:'POST',body:data,headers:{'X-Jingdu':'1'},signal:AbortSignal.timeout(12000)});
  if(!response.ok)return null;
  const url=URL.createObjectURL(await response.blob());urls.push(url);
  const im=el('img');im.className='nativeEq';im.src=url;im.alt='MathType';im.draggable=false;
  await im.decode();
  const style=attr(all(node,'shape')[0],'style')||'';
  const points=Number(style.match(/(?:^|;)\s*width\s*:\s*([\d.]+)pt/i)?.[1]);
  const w=points/12||Number(attr(node,'dxaOrig'))/240||Number(attr(all(node,'extent')[0],'cx'))/152400||im.naturalWidth/im.naturalHeight*1.35;
  im.style.width=clamp(w,.52,29)+'em';
  if(w>11){im.style.display='block';im.style.margin='.2em auto'}
  return im
 }
 const missing=(parent,label='图形或旧式公式')=>{misses++;let w=el('span',missingText(label));w.dataset.missing=label;w.className='warn';parent.append(w)};
 async function picture(n,parent){
  let img=all(n,'blip')[0]||all(n,'imagedata')[0],ref=attr(img,'embed')||attr(img,'id'),file=media.get(ref);
  if(!file){let box=all(n,'txbxContent')[0];if(box){for(const p of kids(box,'p')){await walk(p,parent);parent.append(el('br'))}return}return missing(parent)}
  let type=file.split('.').pop().toLowerCase(),mime=({png:'png',jpg:'jpeg',jpeg:'jpeg',gif:'gif',webp:'webp',bmp:'bmp',svg:'svg+xml'})[type];
  if(type==='wmf'||type==='emf'){
   if(!vectors.has(file)){
    let rendered=null;
    
    let data;try{data=await read(file)}catch{}
    if(type==='wmf'&&data){try{rendered=equationPreview(data)}catch{}}
    if(!rendered){try{rendered=await systemPreview(data,n)}catch{}}

    vectors.set(file,rendered)
   }
   const eq=vectors.get(file);
   if(eq){parent.append(eq.cloneNode(true));return}
   return missing(parent,'矢量公式')
  }
  if(!mime)return missing(parent,'图片或旧式公式');
  if(!cache.has(file)){
   const bytes=await read(file);if(!bytes)return missing(parent,'图片');
   let url=URL.createObjectURL(new Blob([bytes],{type:'image/'+mime}));urls.push(url);cache.set(file,url);
  }
  const im=el('img');im.src=cache.get(file);im.draggable=false;im.alt=attr(all(n,'docPr')[0],'descr')||'插图';
  let ext=all(n,'extent')[0],w=+attr(ext,'cx');
  try{await im.decode()}catch{return missing(parent,'图片')}
  const em=w?w/152400:im.naturalWidth/17;
  im.style.width=clamp(em,.5,22)+'em';
  if(em>5){im.style.display='block';im.style.margin='.22em auto'}
  else if(em<2)im.style.verticalAlign='-.12em';
  parent.append(im)
 }
 async function walk(node,parent,par=''){
  for(const n of kids(node)){
   const t=n.localName;
   if(t.endsWith('Pr')||['del','moveFrom','instrText','commentRangeStart','commentRangeEnd','proofErr','bookmarkStart','bookmarkEnd'].includes(t))continue;
   if(t==='p'){
    let pr=child(n,'pPr'),p=el('p'),align=val(pr,'jc'),style=val(pr,'pStyle');
    if(/^(heading[1-6]|title|标题[1-6]?|副标题)$/i.test(style))p.className='heading';
    if(['center','right','end'].includes(align))p.style.textAlign=align;
    const label=number(pr);if(label){let mark=el('span',label);paint(mark,null,style);p.append(mark)}
    await walk(n,p,style);if(!p.childNodes.length)p.append(el('br'));parent.append(p)
   }else if(t==='r'){
    const pr=child(n,'rPr');if(on(pr,'vanish'))continue;
    const vert=val(pr,'vertAlign'),s=el(vert==='superscript'?'sup':vert==='subscript'?'sub':'span');
    if(on(pr,'b'))s.style.fontWeight='bold';if(on(pr,'i'))s.style.fontStyle='italic';
    if(on(pr,'u'))s.style.textDecoration='underline';if(on(pr,'strike'))s.style.textDecoration='line-through';
    paint(s,pr,par);
    const font=attr(child(pr,'rFonts'),'ascii');
    if(/^(symbol|wingdings( [23])?|webdings|cambria math|segoe ui symbol)$/i.test(font||''))s.style.fontFamily=font;
    await walk(n,s,par);if(s.childNodes.length)parent.append(s)
   }else if(t==='t')parent.append(n.textContent);
   else if(t==='sym'){
    const s=el('span'),font=attr(n,'font')||'Symbol',code=parseInt(attr(n,'char'),16);
    if(Number.isFinite(code)&&code>=0&&code<=0x10ffff){s.style.fontFamily=font;s.textContent=String.fromCodePoint(code);parent.append(s)}
   }else if(t==='tab')parent.append('\t');
   else if(t==='br'||t==='cr')parent.append(el('br'));
   else if(t==='noBreakHyphen')parent.append('‑');
   else if(t==='oMath')parent.append(formula(n,()=>complex=true,paint,par));
   else if(['drawing','pict','object'].includes(t))await picture(n,parent);
   else if(t==='AlternateContent'){const a=child(n,'Choice'),b=child(n,'Fallback');await walk(all(a,'blip').length||all(a,'oMath').length||all(a,'txbxContent').length?a:b||a,parent,par)}
   else if(['tbl','tr','tc'].includes(t)){
    let item=el(({tbl:'table',tr:'tr',tc:'td'})[t]);
    if(t==='tc')item.colSpan=clamp(+val(child(n,'tcPr'),'gridSpan',1),1,40);
    await walk(n,item);parent.append(item)
   }else if(t==='altChunk')missing(parent,'外部内容');
   else if(['sdt','sdtContent','hyperlink','ins','smartTag','customXml','fldSimple','oMathPara','moveTo','dir','bdo'].includes(t))await walk(n,parent,par)
  }
 }
 await walk(body,frag);
 return {frag,misses,complex}
}


// A local, unflipped copy shares the same text layout and animation clock.
// Only interface strings are translated. Script text and file names stay untouched.
const macMode=!!document.querySelector('meta[name="jingdu-mac"]')||/Mac|iPhone|iPad/.test(navigator.platform);
const dictionary={
 '请检查 Word 安装和讲稿目录的写入权限。':'Check the Word installation and access to the scripts folder.',
 '镜读':'Jingdu','录课提词器':'Teleprompter','帮助':'Help','与快捷键':' & shortcuts','界面语言':'Interface language','切换语言':'Change language',
 '专用讲稿':'New script','载入 Word':'Open Word','教师窗口':'Teacher window','关闭教师窗':'Close teacher window',
 '新建并打开一个单独的空白 Word 讲稿':'Create a blank script in Microsoft Word',
 '编辑本稿':'Edit in Word','在 Word 中重新打开当前专用讲稿':'Reopen this script in Word','打开专用讲稿所在文件夹':'Show the scripts folder','打开讲稿文件夹':'Open scripts folder',
 '刷新讲稿':'Reload','读取 Word 中已保存的修改':'Load saved changes from Word','加载讲稿…':'Loading…',
 '待播放':'Ready','已暂停':'Paused','播放中':'Playing','反向播放':'Reversing','已到末尾':'End','向下快滚':'Scrolling down','向上快滚':'Scrolling up',
 '复制屏小窗':'Operator view','同屏显示正向字幕（P）':'Show an unmirrored inset (P)','请先关闭教师窗口':'Close the teacher window first',
 '收起设置':'Hide settings','展开设置':'Show settings','收起或展开右侧设置（S）':'Toggle settings (S)','全屏提词':'Full screen','全屏提词（F）':'Full screen (F)',
 '操作员正向跟读小窗':'Operator view','缩小':'Shrink','放大':'Enlarge','关闭小窗（P）':'Close operator view (P)','讲稿进度':'Script progress','预计剩余':'Time left',
 '回到开头':'Start','跳到结尾':'End','上一段':'Previous paragraph','下一段':'Next paragraph','回到开头（Home）':'Jump to start (Home)','跳到结尾（End）':'Jump to end (End)','上一段（Page Up）':'Previous paragraph (Page Up)','下一段（Page Down）':'Next paragraph (Page Down)',
 '播放':'Play','暂停':'Pause','空格':'Space','播放 / 暂停　 按住':'Play / pause　 Hold','快滚':'to scroll','全屏':'Full screen',
 '提词设置':'Script settings','恢复默认':'Reset','滚动速度':'Scroll speed','文字大小':'Text size','行间距':'Line spacing','左右边距':'Side margins','上下边距':'Top and bottom margins','像素/秒':'px/s','倍':'×',
 '画面与方向':'Display & direction','左右镜像':'Mirror','上下翻转':'Flip vertically','反向滚动':'Reverse','视线标记':'Markers',
 '画面配色':'Colors','黑底白字':'White on black','白底黑字':'Black on white','黑底黄字':'Yellow on black',
 '翻转范围':'Apply flips to','单屏时，翻转始终作用于当前画面':'On a single screen, flips apply to the main view.','仅教师屏':'Teacher only','双屏同步':'Both screens',
 '阅读位置':'Reading guide','视线高度':'Marker height','标记大小':'Marker size','松开鼠标，载入 Word 讲稿':'Drop your Word script here',
 '关闭':'Close','使用镜读':'Using Jingdu','提词器专用讲稿':'New Word script','把教师原稿复制到专用讲稿':'Copy the original into your script','载入和更新':'Load and update','下载空白副本':'Download a blank copy',
 '准备讲稿':'Prepare your script','新建专用讲稿':'Create a Word script','继续修改':'Edit a script','其他文件':'Other files',
 '颜色与视线':'Colors and markers','单屏录课':'Single screen','复制屏与操作员小窗':'Mirrored displays and operator view','双屏和提词镜':'Extended displays and teleprompter glass','键盘控制':'Keyboard shortcuts','Word 显示范围':'Word compatibility','重新打开试读稿':'Open the sample again',
 '等待 Word 保存':'Waiting for Word','等待保存':'Waiting for save','请在新开的 Word 中粘贴讲稿，按 Ctrl+S 保存即可自动显示。':'Paste the script into Word and press Ctrl+S. The prompter will update automatically.',
 'Word 已同步，按空格播放。':'Word synced. Press Space to play.',
 '本机连接已断开，请重新启动「Jingdu.py」，再载入已保存的讲稿。':'Connection lost. Restart Jingdu and open your saved script.',
 '无法访问当前专用讲稿，请重新载入。':'Cannot access this script. Open it again.',
 '当前专用稿已切换，请重新载入需要的文件。':'The active Word script changed. Reopen the file you need.',
 '未找到当前讲稿。如已另存或移动，请用「载入 Word」选择新文件。':'File not found. If you moved or renamed it, use Open Word to select the new file.',
 '请在提词画面中双击进入全屏。':'Double-click the script to go full screen.',
 '教师窗口被拦截，请允许此页面弹出窗口。':'Allow pop-ups for this page to open the teacher window.',
 '镜读 · 教师屏（双击全屏）':'Jingdu · Teacher view (double-click for full screen)',
 '把教师窗口移到提词屏，双击画面全屏。':'Move the teacher window to the second screen and double-click for full screen.',
 '请先关闭教师窗口，再打开复制屏小窗。':'Close the teacher window before using operator view.',
 '旧版 .doc 请先在 Word 中另存为「Word 文档（.docx）」，再拖入这里。':'Save the .doc file as a Word document (.docx) before opening it here.',
 '文件较大，请按章节拆分为 120 MB 以内的讲稿。':'Split the script into files smaller than 120 MB.',
 '正在读取讲稿…':'Loading script…','请打开 .docx 格式的 Word 文档或 .txt 讲稿。':'Choose a .docx or .txt file.',
 '讲稿正文是空的。请在 Word 中粘贴老师的讲稿并保存，再载入文件。':'The script is empty. Paste the text into Word, save it, then open it again.',
 '有对象无法完整还原，请核对原稿。可在 Word 中将其粘贴为 PNG 图片。':'Some objects may not display correctly. Check the original or paste the affected items as PNG images in Word.',
 '已刷新讲稿，按空格继续播放。':'Reloaded. Press Space to resume.','请用新版 Microsoft Edge 或 Chrome 打开本程序。':'Open Jingdu in a recent version of Edge or Chrome.',
 '文件读取失败，请另存为 .docx 后再试。':'Could not read the file. Save it as .docx and try again.',
 'Word 讲稿和文本':'Word scripts and text','请重新选择刚保存的讲稿。':'Select your saved script again.',
 '无法重新读取。请确认 Word 已保存，点击「载入 Word」重新选择文件。':'Save the script in Word and use Open Word to select it again.',
 '无法读取文档。请用 Word 另存为未加密的 .docx。':'Save an unencrypted .docx copy in Word and try again.',
 '文档压缩目录损坏。':'The Word archive is damaged.','图文数据过大，请拆分讲稿后再试。':'This document is too large. Split it into smaller files.',
 '压缩方式不支持，请用 Word 重新保存。':'Unsupported compression. Save the document again in Word.',
 '文档内容异常。':'Invalid document data.','文件不完整，请重新保存。':'Incomplete file. Save it again.',
 '不支持含外部声明的文档。':'Documents with external declarations are unsupported.','Word 文档结构不完整。':'Invalid Word document structure.',
 '找不到 Word 正文，请检查文件格式。':'The Word document body is missing.','图形或旧式公式':'Drawing or legacy equation','矢量公式':'Vector equation','图片或旧式公式':'Picture or legacy equation','图片':'Picture','插图':'Illustration','外部内容':'External content','MathType 公式':'MathType equation',
 '找不到 Microsoft Word，请检查 Office 安装。':'Microsoft Word was not found. Check your Office installation.',
 '请先安装 Microsoft Word，再使用专用讲稿。':'Install Microsoft Word to create a new script.',
 '当前讲稿不在原位置，请用「载入 Word」重新选择。':'The file has moved. Use Open Word to select it again.',
 '稿件超过 120 MB，请分段保存。':'Script exceeds 120 MB. Split it into sections.',
 '文件正在写入，或文件未保存为普通 .docx。':'The file is being saved or is not a standard .docx.',
 '无法创建讲稿，请检查「文档」文件夹权限。':'Could not create a script. Check access to your Documents folder.',
 '无法打开文件夹。':'Could not open the folder.'
};
const panes={
 '提词器专用讲稿':'Open the separate Word template. Download a blank copy below if you do not have one.',
 '把教师原稿复制到专用讲稿':'In the template, press Ctrl+A and paste using Keep Source Formatting. You can mark cues in red or yellow. Press Ctrl+S to save without changing the original.',
 '载入和更新':'Choose Open Word and select your saved script. After further edits, save in Word and click Reload. If the browser asks, select the saved file again.',
 '准备讲稿':'Use New script to download a blank Word file. Drag in a .docx or .txt file or choose Open Word. After saving edits, click Reload. Files stay on your device.',
 '新建专用讲稿':'Click New script to open a blank document in Microsoft Word. Paste using Keep Source Formatting and press Ctrl+S. The prompter refreshes automatically. Press Space to play.',
 '继续修改':'Click Edit in Word to reopen the current file. Each save refreshes the prompter. The folder button opens the 镜读讲稿 folder in Documents. New script creates a separate file each time.',
 '其他文件':'If you renamed or moved the file, use Open Word to locate it. For .docx or .txt files opened manually, click Reload after saving. Files stay on this computer.',
 '颜色与视线':'Word text colors and highlighting are preserved. Black and automatic text follow the display colors. Light or dark text gets a contrasting background when needed. Marker height moves only the arrows.',
 '单屏录课':'Scroll or drag to find your place. Full screen hides the controls. Press Space to play or pause and Esc to exit full screen. The yellow arrows mark the reading line.',
 '复制屏与操作员小窗':'When displays are mirrored, close the teacher window. Set the flips for your glass, then click Operator view or press P. Both displays show the upright inset. Drag its edges or corners to resize it, or drag the center to dock it above or below the script. Hover for zoom controls. P also works in full screen. S toggles settings.',
 '双屏和提词镜':'Extend the desktop, open Teacher window, move it to the second display and double-click for full screen. Keep the controller open. Mirror flips only the teacher view by default, or the main view on one display. Flip vertically works with inverted monitors. Reverse plays back from the current position, or starts at the end if you are at the beginning.',
 '键盘控制':'Hold ↑ to move text down quickly or ↓ to move it up. Release to return to the previous speed and direction, or stay paused. Adjust playback speed with Scroll speed.',
 'Word 显示范围':'On Windows, unrecognized WMF and EMF previews are retried with the system renderer. Supports Word equations, MathType formulas with common WMF previews, pictures, superscripts, subscripts and simple tables. Check unusual fonts and drawings before recording. Headers, footers, comments and page breaks are omitted.'
};
let lang='zh-CN';
try{if(localStorage.getItem('jingdu-language')==='en')lang='en'}catch{}
const tr=key=>{
 let v=lang==='en'?(dictionary[key]??key):key;
 if(macMode)v=v.replaceAll('Ctrl+','⌘').replaceAll('Jingdu.py','Jingdu.app');
 return v
};
let stats=null;
function showStats(){
 if(!stats)return;
 let {chars,eqs,imgs,misses,complex}=stats;
 const counts=lang==='en'?[chars+' chars',eqs+(eqs===1?' equation':' equations'),imgs+(imgs===1?' image':' images')]:[chars+' 字',eqs+' 个公式',imgs+' 张图'];
 $('info').textContent=counts.filter(c=>c[0]!=='0').join('　')+(misses?'　'+misses+(lang==='en'?' missing':' 处未显示'):'')+(complex?(lang==='en'?'　Check equations':'　请核对公式'):'')
}
function missingText(label){return lang==='en'?'['+tr(label)+' unavailable. Paste as PNG in Word.]':'〔'+label+'未显示，请在 Word 中转为 PNG〕'}
function initLanguage(){
 const language=$('language'),change=[],fixed=new Set(['state','info','play','panel','second','filename','notice']);
 for(const elem of document.querySelectorAll('header,header *,main,main *,dialog,dialog *,#drag')){
  if(elem.closest('#copy,#language,output,svg')||fixed.has(elem.id))continue;
  for(const key of ['aria-label','title']){
   const original=elem.getAttribute(key);
   if(original&&elem.id!=='monitor')change.push(()=>elem.setAttribute(key,tr(original)))
  }
  if(elem.matches('dialog p')){
   const html=elem.innerHTML;
   let heading=elem.previousElementSibling;
   const english=heading.tagName==='P'?'Space　Play / pause　 ← / →　One line back / forward<br>Page Up / Page Down　Previous / next paragraph<br>Home / End　Start / end　 + / −　Text size<br>F　Full screen　 M　Mirror　 V　Flip vertically<br>R　Reverse　 P　Operator view　 S　Toggle settings':panes[heading.tagName==='H3'?heading.textContent:elem.closest('dialog').querySelector('h2').textContent];
   change.push(()=>elem.innerHTML=tr(lang==='en'&&english?english:html));continue
  }
  for(const node of [...elem.childNodes])if(node.nodeType===3){
   const original=node.data,key=original.trim();if(!key||!Object.hasOwn(dictionary,key))continue;
   change.push(()=>node.data=original.replace(key,tr(key)))
  }
 }
 function apply(){
  document.documentElement.lang=lang;
  document.title=lang==='en'?'Jingdu · Teleprompter by Mrustard':'镜读 · 录课提词器 Mrustard';
  language.value=lang;language.title=tr('切换语言');language.setAttribute('aria-label',tr('界面语言'));
  for(const fn of change)fn();
  for(const [key,,,,,,unit] of ranges){
   const target=$('out'+key).querySelector('small');if(target)target.textContent=tr(unit)
  }
  $('second').innerHTML=icon('screen')+tr(second()?'关闭教师窗':'教师窗口');
  $('monitor').title=tr(second()?'请先关闭教师窗口':'同屏显示正向字幕（P）');
  if(second()){screenWin.document.title=tr('镜读 · 教师屏（双击全屏）');screenWin.document.documentElement.lang=lang}
  if(!$('notice').hidden)$('notice').textContent=tr($('notice').dataset.message||'');
  panel();status();showStats();
  if(!stats&&$('info').dataset.wait==='yes'){$('info').textContent=tr('等待 Word 保存');$('state').textContent=tr('等待保存')}
  if($('filename').dataset.sample==='yes')$('filename').textContent=lang==='en'?'Sample script.docx':'试读讲稿.docx';
  for(const el of $('copy').querySelectorAll('[data-missing]'))el.textContent=missingText(el.dataset.missing);
  if($('copy').querySelector('[data-missing]'))layout()
 }
 language.onchange=()=>{lang=language.value;try{localStorage.setItem('jingdu-language',lang)}catch{}apply();language.blur()};
 apply()
}

const main=document.querySelector('main');
const limitRatio=value=>clamp(value,.18,.78);
let view={ratio:.36,x:.97,top:false,wide:false,mini:false};
try{const cached=JSON.parse(localStorage.getItem('jingdu-view-1'));if(cached){
 view.x=clamp(Number(cached.x)||0,0,1);view.ratio=limitRatio(Number(cached.ratio)||.36);
 for(const key of ['top','wide','mini'])view[key]=!!cached[key];
}}catch{}
function remember(){try{localStorage.setItem('jingdu-view-1',JSON.stringify(view))}catch{}}
function panel(){
 main.classList.toggle('wide',view.wide);
 $('panel').setAttribute('aria-expanded',String(!view.wide));
 $('panel').innerHTML=icon('tune')+tr(view.wide?'展开设置':'收起设置')
}
panel();
$('panel').onclick=()=>{view.wide=!view.wide;panel();remember()};
const mini=$('mini'),miniView=$('miniView'),shadow=miniView.attachShadow({mode:'open'});
const miniStyle=document.createElement('style');miniStyle.textContent=document.querySelector('style').textContent;
const scene=el('div');scene.id='stage';scene.style.cssText='position:absolute;inset:0;display:block';
shadow.append(miniStyle,scene);
let miniScroll=null,miniMarks=null,toolsTimer,hold=null;
function showTools(){
 clearTimeout(toolsTimer);mini.classList.add('tools');
 toolsTimer=setTimeout(()=>mini.classList.remove('tools'),1800)
}
function toggleMini(){
 if(second()){note('请先关闭教师窗口，再打开复制屏小窗。');return}
 view.mini=!view.mini;remember();layout();
 if(view.mini)showTools()
}
function reserveScreen(w,h,dual){
 const use=view.mini&&!dual;
 $('monitor').disabled=!!dual;
 $('monitor').title=tr(dual?'请先关闭教师窗口':'同屏显示正向字幕（P）');
 $('monitor').setAttribute('aria-pressed',String(use));mini.hidden=!use;
 $('plane').style.top='0px';
 if(!use){miniScroll=miniMarks=null;scene.replaceChildren();return h}
 const height=Math.floor((h-16)/(1+view.ratio));
 mini.style.width=(view.ratio*w)+'px';mini.style.height=(view.ratio*height)+'px';
 mini.style.left=(6+view.x*Math.max(0,w*(1-view.ratio)-12))+'px';
 mini.style.top=(view.top?6:h-height*view.ratio-6)+'px';
 miniView.style.width=w+'px';miniView.style.height=height+'px';
 miniView.style.transform='scale('+view.ratio+')';
 if(view.top)$('plane').style.top=h-height+'px';
 return height
}
function buildMini(){
 if(mini.hidden)return;
 const replica=$('plane').cloneNode(true);
 replica.style.top='0';replica.style.transform='none';
 replica.querySelector('#flip').style.transform='none';
 scene.replaceChildren(replica);
 miniScroll=shadow.getElementById('scroll');miniMarks=shadow.getElementById('marks')
}
function orientMini(){
 if(!miniScroll||mini.hidden)return;
 scene.dataset.theme=opts.theme;scene.style.color=$('stage').style.color;scene.style.background=$('stage').style.background;
 miniMarks.hidden=!opts.cue;miniMarks.style.top=opts.eye+'%';miniMarks.style.setProperty('--mark',opts.mark+'px');
 shadow.getElementById('flip').style.clipPath='inset('+opts.edge+'% 0)'
}
$('monitor').onclick=toggleMini;$('hideMini').onclick=toggleMini;
function scaleMini(v){view.ratio=limitRatio(Math.round((view.ratio+v)*100)/100);layout();remember();showTools();document.activeElement?.blur()}
$('larger').onclick=()=>scaleMini(.05);$('smaller').onclick=()=>scaleMini(-.05);
mini.ondblclick=e=>e.stopPropagation();
function miniEdge(e,box){
 const pad=e.pointerType==='touch'?15:9;
 const dx=e.clientX-box.left,dy=e.clientY-box.top;
 const x=dx<=pad?-1:dx>=box.width-pad?1:0;
 const y=dy<=pad?-1:dy>=box.height-pad?1:0;
 const cursor=x&&y?(x===y?'nwse':'nesw'):x?'ew':y?'ns':'';
 mini.style.cursor=cursor?cursor+'-resize':'move';
 mini.classList.toggle('edge',!!cursor);
 return {x,y}
}
function resizeMini(e){
 const h=hold,edge=h.edge,w=h.width;
 const dx=(e.clientX-h.px)*edge.x,dy=(e.clientY-h.py)*edge.y;
 const newHeight=clamp(h.box.height+dy,1,h.height*.49);
 const vertical=newHeight/(h.height-16-newHeight);
 const horizontal=h.ratio+dx/w;
 view.ratio=limitRatio(edge.x&&edge.y?
  (Math.abs(dx)>=Math.abs(dy)?horizontal:vertical):edge.x?horizontal:vertical);
 const newWidth=view.ratio*w;
 const left=h.left+(h.box.width-newWidth)*(edge.x<0?1:edge.x>0?0:.5);
 view.x=clamp((left-6)/Math.max(1,w-newWidth-12),0,1);
 // Resize both viewports without cloning a long Word document on every mouse move.
 const height=reserveScreen(w,h.height,false);
 start+=(height-stageHeight)*clamp(34,opts.edge+3,97-opts.edge)/100;
 stageHeight=height;
 $('plane').style.height=height+'px';
 shadow.getElementById('plane').style.height=height+'px';
 draw()
}
mini.onpointerdown=e=>{
 e.stopPropagation();if(hold||e.button!==0||e.target.closest('button'))return;
 const box=mini.getBoundingClientRect(),area=$('stage').getBoundingClientRect();
 const edge=miniEdge(e,box),resizing=!!(edge.x||edge.y);
 hold={x:e.clientX-box.left,y:e.clientY-box.top,id:e.pointerId,edge,resizing,
  px:e.clientX,py:e.clientY,width:area.width,height:area.height,box,ratio:view.ratio,left:box.left-area.left};
 mini.classList.toggle('resizing',resizing);mini.setPointerCapture(e.pointerId)
};
mini.onpointermove=e=>{
 e.stopPropagation();
 if(!hold){showTools();miniEdge(e,mini.getBoundingClientRect());return}
 if(hold.id!==e.pointerId)return;
 if(hold.resizing){resizeMini(e);return}
 const rect=$('stage').getBoundingClientRect();
 mini.style.left=clamp(e.clientX-rect.left-hold.x,6,rect.width-mini.offsetWidth-6)+'px';
 mini.style.top=clamp(e.clientY-rect.top-hold.y,6,rect.height-mini.offsetHeight-6)+'px'
};
mini.onpointerup=mini.onpointercancel=mini.onlostpointercapture=e=>{
 if(!hold||hold.id!==e.pointerId)return;
 if(hold.resizing&&e.type==='pointerup')resizeMini(e);
 if(!hold.resizing){
  const stage=$('stage');view.x=clamp((mini.offsetLeft-6)/Math.max(1,stage.clientWidth-mini.offsetWidth-12),0,1);
  view.top=(mini.offsetTop+mini.offsetHeight/2)<stage.clientHeight/2;
 }
 hold=null;e.stopPropagation();mini.classList.remove('resizing','edge');mini.style.cursor='';
 layout();remember()
};
mini.onpointerleave=()=>{if(!hold){mini.classList.remove('tools','edge');mini.style.cursor=''}};


const ranges=[
 ['speed','滚动速度',2,180,1,42,'像素/秒'],
 ['size','文字大小',20,180,1,52,'px'],
 ['line','行间距',1,2.6,.05,1.55,'倍'],
 ['margin','左右边距',0,38,1,8,'%'],
 ['edge','上下边距',0,32,1,3,'%'],
 ['eye','视线高度',10,90,1,34,'%'],
 ['mark','标记大小',5,40,1,15,'px']
];
const toggles=['mx','my','cue','rev'],prefs=['theme','target'];
let saved={};try{saved=JSON.parse(localStorage.getItem('jingdu-settings-1'))||{}}catch{}
for(const [key,label,min,max,step,def,unit] of ranges){
 $(['eye','mark'].includes(key)?'guides':'sliders').insertAdjacentHTML('beforeend','<label class="slider"><div class="row">'+label+'<output id="out'+key+'"></output></div><input type="range" aria-label="'+label+'" id="'+key+'" min="'+min+'" max="'+max+'" step="'+step+'" value="'+def+'"></label>');
 if(Number.isFinite(saved[key]))$(key).value=saved[key]
}
for(let k of toggles)$(k).checked=k==='rev'?false:saved[k]??(k==='cue');
for(let k of prefs)if([...$(k).options].some(o=>o.value===saved[k]))$(k).value=saved[k];
let opts={},screenWin=null,pos=0,total=1,stops=[],start=0,playing=false,last=0,frame=0,provider=window,version=0,activeURLs=[],stageWidth=0,stageHeight=0,previewScale=1;
const second=()=>screenWin&&!screenWin.closed;
const paintRange=n=>n.style.setProperty('--v',100*(+n.value-n.min)/(n.max-n.min)+'%');
function settings(){
 for(let [key,label,min,max,step,def,unit] of ranges){
  const n=$(key);opts[key]=+n.value;paintRange(n);
  $('out'+key).innerHTML=(key==='line'?opts[key].toFixed(2):n.value)+' <small>'+tr(unit)+'</small>';
 }
 for(let k of toggles)opts[k]=$(k).checked;
 for(let k of prefs)opts[k]=$(k).value;
 try{localStorage.setItem('jingdu-settings-1',JSON.stringify(opts))}catch{}
}
function orientation(){
 const dual=second();
 for(let d of dual?[document,screenWin.document]:[document]){
  const g=id=>d.getElementById(id),apply=!dual||d!==document||opts.target==='both';
  const sy=opts.my&&apply?-1:1;
  g('flip').style.transform='scale('+(opts.mx&&apply?-1:1)+','+sy+')';
  const eye=opts.eye;
  const marks=g('marks');marks.hidden=!opts.cue;marks.style.top=(sy<0?100-eye:eye)+'%';marks.style.setProperty('--mark',opts.mark+'px');
  let stage=g('stage');stage.dataset.theme=opts.theme;stage.style.background=opts.theme==='light'?'#fff':'#000';
  stage.style.color=opts.theme==='light'?'#101011':opts.theme==='warm'?'#ffe288':'white';
  g('flip').style.clipPath='inset('+opts.edge+'% 0)';
 }
 orientMini()
}
function currentAnchor(){
 if(!stops.length)return [0,0];
 let i=stops.findLastIndex(p=>p<=pos+.001);i=Math.max(0,i);
 const bottom=stops[i+1]??total;
 return [i,clamp((pos-stops[i])/Math.max(.1,bottom-stops[i]),0,1)]
}
function layout(fresh=false){
 const copy=$('copy'),stage=$('stage'),dual=second(),[i,f]=fresh?[0,0]:currentAnchor();
 const w=stageWidth=dual?screenWin.innerWidth:stage.clientWidth,h=stageHeight=reserveScreen(w,dual?screenWin.innerHeight:stage.clientHeight,dual);
 if(w<1||h<1)return;
 previewScale=dual?Math.min(stage.clientWidth/w,stage.clientHeight/h):1;
 const plane=$('plane');
 plane.style.width=w+'px';plane.style.height=h+'px';
 plane.style.transform=dual?'translate('+((stage.clientWidth-w*previewScale)/2)+'px,'+((stage.clientHeight-h*previewScale)/2)+'px) scale('+previewScale+')':'none';
 let gutter=Math.min(w*.4,Math.max(w*opts.margin/100,opts.cue?opts.mark*1.4+4:0));
 let size=Math.min(opts.size,(w-2*gutter)/2.1);
 copy.style.cssText='margin:0 '+gutter+'px;font-size:'+size+'px;line-height:'+opts.line;
 const eqs=[...copy.querySelectorAll('math')];for(let m of eqs)m.style.fontSize='';
 for(let im of copy.querySelectorAll('img'))im.style.maxHeight=h*(1-opts.edge/50)*.93+'px';
 for(let table of copy.querySelectorAll('table')){
  const cols=Math.max(1,...Array.from(table.rows,r=>Array.from(r.cells).reduce((a,c)=>a+c.colSpan,0)));
  table.style.fontSize=Math.min(size*.8,(w-2*gutter)/cols/2.6)+'px'
 }
 let fit=eqs.map(m=>[m,m.closest('td,p')?.clientWidth||copy.clientWidth,m.getBoundingClientRect().width/previewScale]);
 for(let [m,room,actual] of fit)if(actual>room-2)m.style.fontSize=Math.max(.025,(room-3)/actual)+'em';
 const first=copy.firstElementChild;
 const center=Math.min(first?.offsetHeight/2||0,size*opts.line*(first?.classList.contains('heading') ? 0.55 : 0.5));
 start=h*clamp(34,opts.edge+3,97-opts.edge)/100-center;
 stops=[...copy.children].map(p=>p.offsetTop);
 total=Math.max(1,copy.offsetHeight-center);
 pos=clamp((stops[i]||0)+f*((stops[i+1]??total)-(stops[i]||0)),0,total);
 if(dual){
  let d=screenWin.document;
  d.getElementById('copy').replaceWith(d.importNode(copy,true));
 }
 buildMini();orientation();draw();
}
function draw(){
 pos=clamp(pos,0,total);
 let transform='translate3d(0,'+(start-pos).toFixed(3)+'px,0)';
 $('scroll').style.transform=transform;
 if(miniScroll)miniScroll.style.transform=transform;
 if(second())screenWin.document.getElementById('scroll').style.transform=transform;
 $('seek').value=100000*pos/total;paintRange($('seek'));
 $('percent').textContent=(100*pos/total).toFixed(1)+'%';
 let secs=Math.ceil((opts.rev?pos:total-pos)/opts.speed);
 const pad=v=>String(v).padStart(2,'0');$('remaining').textContent=(secs>=3600?pad(Math.floor(secs/3600))+':':'')+pad(Math.floor(secs/60)%60)+':'+pad(secs%60)
}
let fast=null;
function status(){
 $('state').textContent=tr(fast?(fast.code==='ArrowUp'?'向下快滚':'向上快滚'):playing?(opts.rev?'反向播放':'播放中'):pos===0?'待播放':pos>=total?'已到末尾':'已暂停');
 $('state').classList.toggle('live',playing||!!fast);
 $('play').innerHTML=icon(playing?'pause':'play')+tr(playing?'暂停':'播放')
}
function run(t){
 if(!playing&&!fast)return;
 const velocity=fast?fast.velocity:(opts.rev?-1:1)*opts.speed;
 if(last)pos+=velocity*Math.min(.15,Math.max(0,t-last)/1000);
 last=t; draw();
 if(!fast&&(opts.rev?pos<=0:pos>=total)){pause();return}
 frame=provider.requestAnimationFrame(run)
}
function fastStart(w,code,line){
 if(!importantContent())return;
 const flipped=new DOMMatrix(w.document.getElementById('flip').style.transform).d<0;
 const dir=(code==='ArrowUp'?-1:1)*(flipped?-1:1);
 if(!playing&&!fast){
  provider=second()?screenWin:window;
  frame=provider.requestAnimationFrame(run)
 }
 fast={w,code,velocity:dir*Math.max(300,line*5,opts.speed*4)};
 last=0;pos+=dir*line*.18;draw();status()
}
function fastEnd(w,code){
 if(!fast||fast.w!==w||(code&&code!==fast.code))return;
 fast=null;last=0;
 if(!playing|| (opts.rev?pos<=0:pos>=total))pause();
 else status()
}
function pause(){fast=null;playing=false;last=0;if(!provider.closed)provider.cancelAnimationFrame(frame);status()}
function play(){
 if(fast)fastEnd(fast.w);
 if(playing)return pause();
 if(!importantContent())return;
 if(opts.rev&&pos<=0)pos=total;
 else if(!opts.rev&&pos>=total)pos=0;
 playing=true;provider=second()?screenWin:window;last=0;status();draw();frame=provider.requestAnimationFrame(run)
}
function importantContent(){return !!$('copy').children.length}
function jump(v){pause();pos=v;draw();status()}
function para(direction){
 jump(direction>0?stops.find(p=>p>pos+2)??total:stops.findLast(p=>p<pos-2)??0)
}
function update(k){
 settings();
 if(k==='speed'||k==='rev')draw();
 else if(['mx','my','target','theme','eye'].includes(k))orientation();
 else layout();
 status()
}
for(let k of [...ranges.map(x=>x[0]),...toggles,...prefs])$(k).oninput=()=>update(k);
$('reset').onclick=()=>{
 view={ratio:.36,x:.97,top:false,wide:false,mini:false};panel();remember();
 pause();for(const [k,,,,,v] of ranges)$(k).value=v;
 for(let k of toggles)$(k).checked=k==='cue';
 for(let k of prefs)$(k).selectedIndex=0;
 update('all')
};
$('seek').oninput=()=>jump(total*$('seek').value/100000);
$('play').onclick=play;$('home').onclick=()=>jump(0);$('end').onclick=()=>jump(total);$('prev').onclick=()=>para(-1);$('next').onclick=()=>para(1);
$('help').onclick=()=>{pause();$('guide').showModal()};$('close').onclick=()=>$('guide').close();
async function fullscreen(w){
 const d=w.document;
 try{if(d.fullscreenElement)await d.exitFullscreen();else await d.getElementById('stage').requestFullscreen()}catch{note('请在提词画面中双击进入全屏。')}
}
$('full').onclick=$('screenBtn').onclick=()=>fullscreen(window);
for(let key of prefs)$(key).onchange=()=>$(key).blur();
function adjust(k,delta){$(k).value=+$(k).value+delta;update(k)}
function bind(w){
 const d=w.document,stage=d.getElementById('stage');
 d.addEventListener('keydown',e=>{
  if(e.ctrlKey||e.altKey||e.metaKey||$('guide').open)return;
  if(e.target.tagName==='SELECT'&&e.code!=='Space'&&e.code.startsWith('Arrow'))return;
  if(e.code==='KeyP'||e.code==='KeyS'){
   e.preventDefault();if(!e.repeat){if(e.code==='KeyP')toggleMini();else $('panel').click()}return
  }
  let line=parseFloat(getComputedStyle($('copy')).lineHeight)||opts.size*opts.line;
  if(e.code==='ArrowUp'||e.code==='ArrowDown'){
   e.preventDefault();if(!e.repeat)fastStart(w,e.code,line);return
  }
  const fn={Space:play,ArrowRight:()=>jump(pos+line),ArrowLeft:()=>jump(pos-line),Home:()=>jump(0),End:()=>jump(total),PageUp:()=>para(-1),PageDown:()=>para(1),KeyM:()=>$('mx').click(),KeyV:()=>$('my').click(),KeyR:()=>$('rev').click(),KeyF:()=>fullscreen(w),Equal:()=>adjust('size',2),Minus:()=>adjust('size',-2)}[e.code];
  if(fn){e.preventDefault();if(!e.repeat||!['Space','KeyM','KeyV','KeyR','KeyF'].includes(e.code))fn()}
 });
 d.addEventListener('keyup',e=>fastEnd(w,e.code));
 w.addEventListener('blur',()=>fastEnd(w));
 d.addEventListener('visibilitychange',()=>{if(d.hidden)fastEnd(w)});
 stage.ondblclick=()=>fullscreen(w);
 stage.addEventListener('wheel',e=>{e.preventDefault();jump(pos+e.deltaY*(e.deltaMode===1?16:1))},{passive:false});
 let drag=null;
 stage.onpointerdown=e=>{if(e.button!==0)return;drag={y:e.clientY,p:pos};stage.setPointerCapture(e.pointerId)};
 stage.onpointermove=e=>{if(drag&&Math.abs(e.clientY-drag.y)>3)jump(drag.p+(drag.y-e.clientY)/(w===window?previewScale:1)*(new DOMMatrix(stage.querySelector('#flip').style.transform).d<0?-1:1))};
 stage.onlostpointercapture=stage.onpointercancel=stage.onpointerup=()=>drag=null;
 d.addEventListener('fullscreenchange',()=>layout());
}
bind(window);
new ResizeObserver(()=>layout()).observe($('stage'));
$('second').onclick=()=>{
 if(second()){screenWin.close();closeSecond();return}
 pause();screenWin=window.open('','_blank','popup,width=1100,height=700,resizable=yes,scrollbars=no');
 if(!screenWin){note('教师窗口被拦截，请允许此页面弹出窗口。');return}
 const d=screenWin.document;d.title=tr('镜读 · 教师屏（双击全屏）');d.documentElement.lang=lang;
 d.head.append(d.importNode(document.querySelector('style'),true));d.body.className='screen';d.body.style.overflow='hidden';
 d.body.replaceChildren(d.importNode($('stage'),true));d.getElementById('mini')?.remove();let plane=d.getElementById('plane');plane.removeAttribute('style');
 bind(screenWin);screenWin.addEventListener('resize',()=>layout());
 $('second').innerHTML=icon('screen')+tr('关闭教师窗');layout();
 note('把教师窗口移到提词屏，双击画面全屏。')
};
function closeSecond(){pause();screenWin=null;provider=window;$('second').innerHTML=icon('screen')+tr('教师窗口');layout()}
setInterval(()=>{if(screenWin&&screenWin.closed)closeSecond()},300);
window.addEventListener('pagehide',()=>{if(second())screenWin.close()});
let currentHandle=null;
async function loadFile(file,demo=false,handle=null,refresh=false){
 if(!file)return;
 const live=!!handle&&handle===linked;
 pause();const ticket=++version,urls=[];
 const clean=list=>list.forEach(x=>URL.revokeObjectURL(x));
 try{
  if(/\.doc$/i.test(file.name))throw Error('旧版 .doc 请先在 Word 中另存为「Word 文档（.docx）」，再拖入这里。');
  if(file.size>120*1024*1024)throw Error('文件较大，请按章节拆分为 120 MB 以内的讲稿。');
  if(!demo&&!live)note('正在读取讲稿…',30000);
  const buf=await file.arrayBuffer();let result;
  if(/\.txt$/i.test(file.name)){
   let frag=document.createDocumentFragment(),text;
   try{text=new TextDecoder('utf-8',{fatal:true}).decode(buf)}catch{text=new TextDecoder(new Uint8Array(buf)[0]===255?'utf-16le':'gb18030').decode(buf)}
   for(let s of text.split(/\r\n?|\n/))frag.append(el('p',s||' '));result={frag}
  }else if(/\.docx$/i.test(file.name))result=await readWord(buf,urls);
  else throw Error('请打开 .docx 格式的 Word 文档或 .txt 讲稿。');
  const {frag,misses,complex}=result;
  if(ticket!==version){clean(urls);return}
  if(live&&!frag.textContent.trim()&&!frag.querySelector('img,math')){clean(urls);showEmpty(handle);return 'empty'}
  if(!frag.textContent.trim()&&!frag.querySelector('img,math'))throw Error('讲稿正文是空的。请在 Word 中粘贴老师的讲稿并保存，再载入文件。');
  if(ticket!==version){clean(urls);return}
  while(frag.firstElementChild&&!frag.firstElementChild.textContent.trim()&&!frag.firstElementChild.querySelector('img,math'))frag.firstElementChild.remove();
  while(frag.lastElementChild&&!frag.lastElementChild.textContent.trim()&&!frag.lastElementChild.querySelector('img,math'))frag.lastElementChild.remove();
  pause();if(!refresh)$('rev').checked=false;settings();$('copy').replaceChildren(frag);
  if(!live)unlink();currentHandle=live?null:handle;$('refresh').hidden=demo;
  $('filename').dataset.sample=demo?'yes':'no';
  $('filename').textContent=demo&&lang==='en'?'Sample script.docx':file.name;$('filename').title=file.name;
  const info=$('info');info.dataset.wait='no';
  stats={chars:$('copy').textContent.replace(/\s+/g,'').length,eqs:$('copy').querySelectorAll('math,.mtEq,.nativeEq').length,imgs:$('copy').querySelectorAll('img:not(.nativeEq)').length,misses,complex};
  showStats();
  info.style.color='';$('notice').hidden=true;
  if(misses||complex){info.style.color='#ffca6a';note('有对象无法完整还原，请核对原稿。可在 Word 中将其粘贴为 PNG 图片。',9500)}
  layout(!refresh);status();clean(activeURLs);activeURLs=urls;
  if(live)linkButtons();
  if(live&&!misses&&!complex)note('Word 已同步，按空格播放。',1800);
  if(!live&&refresh&&!misses&&!complex)note('已刷新讲稿，按空格继续播放。',2200);
  return true;
 }catch(e){clean(urls);if(ticket===version&&(!live||handle.fail>=3))note(e.message?.includes('DecompressionStream')?'请用新版 Microsoft Edge 或 Chrome 打开本程序。':e.message||'文件读取失败，请另存为 .docx 后再试。',8000)}
}
async function pickFile(){
 pause();
 if(typeof window.showOpenFilePicker==='function'){
  try{
   const [h]=await window.showOpenFilePicker({id:'jingdu',types:[{description:tr('Word 讲稿和文本'),accept:{'application/vnd.openxmlformats-officedocument.wordprocessingml.document':['.docx'],'text/plain':['.txt'],'application/msword':['.doc']}}]});
   await loadFile(await h.getFile(),false,h);return
  }catch(e){if(e.name==='AbortError')return}
 }
 $('file').click()
}
$('open').onclick=pickFile;
$('refresh').onclick=async()=>{
 pause();const h=currentHandle;
 if(!h){note('请重新选择刚保存的讲稿。');return pickFile()}
 try{const file=await h.getFile();if(currentHandle===h)await loadFile(file,false,h,true)}
 catch{note('无法重新读取。请确认 Word 已保存，点击「载入 Word」重新选择文件。',6500)}
};
$('file').onchange=e=>{loadFile(e.target.files[0]);e.target.value=''};
window.ondragover=e=>{e.preventDefault();$('drag').hidden=false};
window.ondragleave=e=>{if(!e.relatedTarget)$('drag').hidden=true};
window.ondrop=async e=>{
 e.preventDefault();$('drag').hidden=true;
 const f=e.dataTransfer.files[0],entry=e.dataTransfer.items[0];let h=null;
 try{h=await entry?.getAsFileSystemHandle?.()}catch{}
 
 loadFile(f,false,h?.kind==='file'?h:null)
};
function demo(){if($('guide').open)$('guide').close();loadFile(new File([Uint8Array.from(atob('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'),c=>c.charCodeAt(0))],'试读讲稿.docx'),true)}
$('demo').onclick=demo;initLanguage();settings();status();
let linked=null,polling=false,creating=false,lastPing=0;
const newDraft=$('template'),editor=$('editDraft'),folderButton=$('draftFolder');
async function local(action,id=''){
 const headers={'X-Jingdu':'1'};
 if(id)headers['X-Draft']=id;
 let r;
 try{r=await fetch('./'+action,{method:'POST',headers,cache:'no-store',signal:AbortSignal.timeout(20000)})}
 catch{throw Error('本机连接已断开，请重新启动「Jingdu.py」，再载入已保存的讲稿。')}
 if(!r.ok)throw Error((await r.text())||'无法访问当前专用讲稿，请重新载入。');
 lastPing=Date.now();return r
}
function linkButtons(){
 editor.hidden=folderButton.hidden=!linked;
 $('refresh').hidden=!!linked||$('filename').dataset.sample==='yes';
}
function unlink(){
 linked=null;sessionStorage.removeItem('draftId');linkButtons()
}
function showEmpty(d){
 ++version;pause();$('copy').replaceChildren();currentHandle=null;
 $('filename').dataset.sample='no';$('filename').textContent=d.name;$('filename').title=d.name;
 stats=null;$('info').dataset.wait='yes';$('info').style.color='';$('info').textContent=tr('等待 Word 保存');$('rev').checked=false;settings();layout(true);status();
 $('state').textContent=tr('等待保存');$('remaining').textContent='00:00';linkButtons();
 activeURLs.forEach(x=>URL.revokeObjectURL(x));activeURLs=[];
}
function attach(d){
 linked={id:d.id,name:d.name,stamp:d.initial,seen:'',fail:0,loaded:false};
 sessionStorage.setItem('draftId',d.id);showEmpty(linked)
}
async function syncDraft(){
 if(polling||creating)return;
 if(!linked&&Date.now()-lastPing<15000)return;
 const target=linked;polling=true;
 try{
  if(!target){await local('ping');return}
  const state=await (await local('state')).json();
  if(target!==linked||creating)return;
  if(state.id!==target.id){unlink();note('当前专用稿已切换，请重新载入需要的文件。');return}
  const stamp=state.stamp;
  if(!stamp){if(++target.fail===6)note('未找到当前讲稿。如已另存或移动，请用「载入 Word」选择新文件。',7000);return}
  if(stamp===target.stamp){target.seen='';target.fail=0;return}
  if(target.seen!==stamp){target.seen=stamp;target.fail=0;return}
  const blob=await (await local('read',target.id)).blob();
  if(target!==linked||creating)return;
  const file=new File([blob],target.name,{type:blob.type});
  const ok=await loadFile(file,false,target,target.loaded);
  if(target!==linked)return;
  if(ok){
   target.stamp=stamp;target.loaded=ok!=='empty';target.fail=0;linkButtons()
  }else if(++target.fail>4)target.stamp=stamp;
 }catch(e){
  if(target===linked&&target&&++target.fail===4)note(e.message,7500)
 }finally{polling=false}
}
newDraft.onclick=async()=>{
 if(creating)return;
 pause();creating=true;newDraft.disabled=true;
 try{
  const d=await (await local('new')).json();
  attach(d);note('请在新开的 Word 中粘贴讲稿，按 Ctrl+S 保存即可自动显示。',7000)
 }catch(e){note(e.message,8500)}
 finally{creating=false;newDraft.disabled=false}
};
editor.onclick=async()=>{pause();try{await local('edit')}catch(e){note(e.message,6500)}};
folderButton.onclick=async()=>{try{await local('folder')}catch(e){note(e.message,6500)}};
window.addEventListener('focus',syncDraft);
document.addEventListener('visibilitychange',()=>{if(!document.hidden)syncDraft()});
async function startup(){
 const previous=sessionStorage.getItem('draftId');
 if(!previous){
  try{
   const d=await (await local('state')).json();
   if(d.id&&d.initial===''){attach(d);linked.seen=d.stamp;await syncDraft();return}
  }catch{}
 }
 if(previous){
  try{
   const d=await (await local('state')).json();
   if(previous===d.id){attach(d);linked.seen=d.stamp;await syncDraft();return}
  }catch{}
 }
 demo()
}
setInterval(syncDraft,540);
startup();

</script></body></html>



'''

if __name__=="__main__":
    if sys.argv[1:]==["--render-preview"]:
        try:
            sys.stdout.buffer.write(rasterize(sys.stdin.buffer.read(MAX_META+1)))
        except Exception:
            sys.exit(1)
    else:
        main()

