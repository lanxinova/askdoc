# -*- coding: utf-8 -*-
"""
askdoc_web.py —— ask_doc 的网页版界面(Chatbox 风格, 深色气泡, 流式)
后端用 Python 标准库 http.server, 只绑定 127.0.0.1(不联网/不暴露局域网),
复用 ask_doc.py 全部后端逻辑。数据一个字节都不出本机。

启动:  双击 askdoc_web.bat  或  python askdoc_web.py
浏览器会自动打开 http://127.0.0.1:8765
"""

import os
import io
import sys
import json
import time
import threading
import webbrowser
import urllib.request
import urllib.error
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler


# pythonw 启动时没有控制台, sys.stdout/stderr 是 None, 任何 print 都会崩。先兜底。
class _NullWriter(io.TextIOBase):
    def write(self, s):
        return len(s)

    def flush(self):
        pass


if sys.stdout is None:
    sys.stdout = _NullWriter()
if sys.stderr is None:
    sys.stderr = _NullWriter()

import ask_doc as A

HERE = os.path.dirname(os.path.abspath(__file__))
HOST = "127.0.0.1"
PORT = 8765

# 自由对话(未加载文档)时的设定
FREE_SYS = "你是一个乐于助人的 AI 助手, 请用简洁、准确的中文回答用户的问题。"
FREE_CTX = 8192            # 纯聊天的上下文窗口
FREE_HISTORY = 16          # 纯聊天保留的最近消息条数

# 会话状态(单用户本地, 一份全局即可)。kind=None 表示纯聊天模式; 'text'/'vision' 为文档模式。
SESSION = {
    "path": None, "kind": None, "text": None, "images": None,
    "ctx": 0, "model": None, "history": [], "first": True,
}
GEN_LOCK = threading.Lock()   # 同一时刻只跑一次生成(GPU 单卡)

# ---------------- 设置(持久化到 askdoc_settings.json) ----------------
SETTINGS_FILE = os.path.join(HERE, "askdoc_settings.json")
DEFAULT_SETTINGS = {
    "defaultModel": "",     # 空 = 自动按优先级挑(pick_text_model)
    "theme": "system",      # system / light / dark
    "maxTokens": 2048,      # 回答最大生成 token 数
    "warmup": True,         # 启动时是否预热默认模型进显存
}


def load_settings():
    s = dict(DEFAULT_SETTINGS)
    try:
        with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
            s.update(json.load(f))
    except Exception:
        pass
    return s


def save_settings(d):
    cur = load_settings()
    for k in DEFAULT_SETTINGS:
        if k in d:
            cur[k] = d[k]
    try:
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(cur, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return cur


SETTINGS = load_settings()


def effective_default_model():
    """设置里的默认模型(若已安装), 否则自动优选。"""
    m = (SETTINGS.get("defaultModel") or "").strip()
    if m and m in A.list_installed_models():
        return m
    return A.pick_text_model()


def warmup_model():
    """启动时把默认模型加载进显存(keep_alive 30m), 首次对话不再等冷启动。"""
    if not SETTINGS.get("warmup", True):
        return
    try:
        A.ensure_ollama()
        model = effective_default_model()
        print("[预热] 正在加载模型进显存: %s …" % model)
        payload = {"model": model, "prompt": "hi", "stream": False,
                   "keep_alive": "30m", "options": {"num_predict": 1}}
        if A.supports_think(model):
            payload["think"] = False
        req = urllib.request.Request(
            A.OLLAMA + "/api/generate",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"})
        urllib.request.urlopen(req, timeout=600)
        print("[预热] 模型已就绪 ✅: %s" % model)
    except Exception as e:
        print("[预热] 跳过(%s)" % e)


# ---------------- 复用 ask_doc 的流式(带回调) ----------------

def stream_chat(model, messages, num_ctx, on_token):
    payload = {
        "model": model, "messages": messages, "stream": True,
        "keep_alive": "30m",
        "options": {"num_ctx": num_ctx,
                    "num_predict": int(SETTINGS.get("maxTokens") or A.NUM_PREDICT)},
    }
    if A.supports_think(model):
        payload["think"] = False
    req = urllib.request.Request(
        A.OLLAMA + "/api/chat",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"})
    try:
        resp = urllib.request.urlopen(req, timeout=600)
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", "ignore")
        on_token("\n[错误] Ollama 拒绝请求 (HTTP %d): %s" % (e.code, body[:200]))
        return "", "error"
    except Exception as e:
        on_token("\n[错误] 连不上 Ollama: %s" % e)
        return "", "error"
    reply, status = [], "ok"
    try:
        for line in resp:
            line = line.strip()
            if not line:
                continue
            obj = json.loads(line)
            if obj.get("error"):
                on_token("\n[错误] %s" % obj["error"])
                status = "error"
                break
            c = obj.get("message", {}).get("content")
            if c:
                on_token(c)
                reply.append(c)
            if obj.get("done"):
                if obj.get("done_reason") == "length":
                    status = "length"
                break
    except Exception as e:
        on_token("\n[错误] 生成中断(显存不足或崩溃): %s" % e)
        status = "interrupted"
    return "".join(reply), status


class _Capture(io.TextIOBase):
    """收集 ask_doc 后端的 print 到列表。"""
    def __init__(self):
        self.buf = []

    def write(self, s):
        if s:
            self.buf.append(s)
        return len(s)

    def text(self):
        return "".join(self.buf)


class _StreamOut(io.TextIOBase):
    """把 ask_doc 的 print 实时推到 HTTP 流(用于通读)。"""
    def __init__(self, on_token):
        self.on = on_token

    def write(self, s):
        if s:
            self.on(s)
        return len(s)


# ---------------- HTTP 处理 ----------------

class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass  # 静默, 不刷屏

    # ---- 工具 ----
    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _file(self, path, ctype):
        with open(path, "rb") as f:
            body = f.read()
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_body(self):
        n = int(self.headers.get("Content-Length", 0))
        if n <= 0:
            return {}
        try:
            return json.loads(self.rfile.read(n).decode("utf-8"))
        except Exception:
            return {}

    def _begin_stream(self):
        self.send_response(200)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Transfer-Encoding", "chunked")
        self.send_header("Cache-Control", "no-cache")
        self.end_headers()

    def _chunk(self, s):
        if not s:
            return
        b = s.encode("utf-8")
        try:
            self.wfile.write(b"%x\r\n" % len(b) + b + b"\r\n")
            self.wfile.flush()
        except Exception:
            pass

    def _end_stream(self):
        try:
            self.wfile.write(b"0\r\n\r\n")
            self.wfile.flush()
        except Exception:
            pass

    # ---- 路由 ----
    def do_GET(self):
        if self.path == "/" or self.path.startswith("/index"):
            self._file(os.path.join(HERE, "askdoc_ui.html"), "text/html; charset=utf-8")
        elif self.path == "/models":
            try:
                A.ensure_ollama()
                models = A.list_installed_models()
            except Exception:
                models = []
            self._json({"models": models, "default": effective_default_model()})
        elif self.path == "/settings":
            self._json({"settings": SETTINGS,
                        "models": A.list_installed_models()})
        elif self.path == "/pick":
            self._json({"path": self._pick_file()})
        elif self.path == "/reset":
            self._reset()
        else:
            self.send_response(404)
            self.end_headers()

    def do_POST(self):
        if self.path == "/load":
            self._load()
        elif self.path == "/settings":
            self._save_settings()
        elif self.path == "/chat":
            self._chat()
        elif self.path == "/digest":
            self._digest()
        else:
            self.send_response(404)
            self.end_headers()

    # ---- 选文件: 服务端弹原生对话框(本地同机) ----
    def _pick_file(self):
        result = {"p": ""}

        def dlg():
            try:
                import tkinter as tk
                from tkinter import filedialog
                root = tk.Tk()
                root.withdraw()
                root.attributes("-topmost", True)
                result["p"] = filedialog.askopenfilename(
                    title="选择文档",
                    filetypes=[("支持的文档",
                                "*.pdf *.docx *.doc *.xlsx *.xlsm *.txt *.md "
                                "*.csv *.log *.png *.jpg *.jpeg *.bmp *.webp *.gif"),
                               ("所有文件", "*.*")])
                root.destroy()
            except Exception:
                result["p"] = ""
        t = threading.Thread(target=dlg)
        t.start()
        t.join()
        return result["p"]

    # ---- 加载文档 ----
    def _load(self):
        data = self._read_body()
        path = (data.get("path") or "").strip().strip('"')
        model = (data.get("model") or "").strip()
        pages = (data.get("pages") or "").strip() or None
        if not path or not os.path.isfile(path):
            self._json({"ok": False, "log": "文件不存在: %s" % path})
            return
        cap = _Capture()
        old = sys.stdout
        sys.stdout = cap
        try:
            A.ensure_ollama()
            A.TEXT_MODEL = model or A.pick_text_model()
            kind, text, images, ctx = A.load_document(path, pages)
            used = A.VISION_MODEL if kind == "vision" else A.TEXT_MODEL
            SESSION.update(path=path, kind=kind, text=text, images=images,
                           ctx=ctx, model=used, history=[], first=True)
            ok, log = True, cap.text()
            mode = "视觉模式(看页面图片)" if kind == "vision" else "文本模式"
        except SystemExit as e:
            ok, log, kind, used, mode = False, cap.text() + ("\n%s" % e), None, "", ""
        except Exception as e:
            ok, log, kind, used, mode = False, cap.text() + ("\n%r" % e), None, "", ""
        finally:
            sys.stdout = old
        self._json({"ok": ok, "log": log, "kind": kind,
                    "model": used, "mode": mode,
                    "name": os.path.basename(path)})

    # ---- 保存设置 ----
    def _save_settings(self):
        global SETTINGS
        data = self._read_body()
        if "maxTokens" in data:
            try:
                data["maxTokens"] = max(256, min(8192, int(data["maxTokens"])))
            except Exception:
                data.pop("maxTokens", None)
        SETTINGS = save_settings(data)
        self._json({"ok": True, "settings": SETTINGS})

    # ---- 重置: 清空会话, 回到纯聊天模式 ----
    def _reset(self):
        SESSION.update(path=None, kind=None, text=None, images=None,
                       ctx=0, model=None, history=[], first=True)
        self._json({"ok": True})

    # ---- 多轮对话(流式): 无文档=纯聊天, 有文档=本地读取问答 ----
    def _chat(self):
        data = self._read_body()
        q = (data.get("q") or "").strip()
        self._begin_stream()
        if not q:
            self._end_stream()
            return

        free = SESSION["kind"] is None
        try:
            A.ensure_ollama()
        except Exception:
            pass

        if free:
            # 纯聊天: 用下拉选的模型, 不带文档 system
            model = (data.get("model") or "").strip() or A.pick_text_model()
            SESSION["model"] = model
            SESSION["history"].append({"role": "user", "content": q})
            if len(SESSION["history"]) > FREE_HISTORY:
                SESSION["history"] = SESSION["history"][-FREE_HISTORY:]
            messages = ([{"role": "system", "content": FREE_SYS}]
                        + list(SESSION["history"]))
            ctx = FREE_CTX
        else:
            # 文档模式: 沿用加载时确定的模型/上下文
            model = SESSION["model"]
            ctx = SESSION["ctx"]
            user_msg = {"role": "user", "content": q}
            if SESSION["kind"] == "vision" and SESSION["first"] and SESSION["images"]:
                user_msg["images"] = SESSION["images"]
            SESSION["history"].append(user_msg)
            h = SESSION["history"]
            if len(h) > A.MAX_HISTORY_MSGS:
                head = h[:1] if SESSION["kind"] == "vision" else []
                SESSION["history"] = head + h[-(A.MAX_HISTORY_MSGS - len(head)):]
            sysmsg = ({"role": "system", "content": A.SYS_DOC % SESSION["text"]}
                      if SESSION["kind"] == "text" else None)
            messages = ([sysmsg] if sysmsg else []) + list(SESSION["history"])

        with GEN_LOCK:
            reply, status = stream_chat(model, messages, ctx, on_token=self._chunk)
        if not reply and status == "ok":
            self._chunk("\n[警告] 模型未返回内容。")
        elif status == "length":
            self._chunk("\n\n[提示] 回答被长度上限截断, 可输入“继续”。")
        if reply:
            SESSION["history"].append({"role": "assistant", "content": reply})
            SESSION["first"] = False
        elif SESSION["history"]:
            SESSION["history"].pop()
        self._end_stream()

    # ---- 通读全文(流式日志 + 结果) ----
    def _digest(self):
        data = self._read_body()
        path = (data.get("path") or SESSION["path"] or "").strip().strip('"')
        goal = (data.get("goal") or "").strip() or None
        pages = (data.get("pages") or "").strip() or None
        model = (data.get("model") or "").strip()
        self._begin_stream()
        if not path or not os.path.isfile(path):
            self._chunk("[提示] 请先选择有效文件。")
            self._end_stream()
            return
        old = sys.stdout
        sys.stdout = _StreamOut(self._chunk)
        try:
            with GEN_LOCK:
                A.ensure_ollama()
                A.TEXT_MODEL = model or A.pick_text_model()
                A.digest(path, pages, goal)
        except SystemExit as e:
            self._chunk("\n[错误] %s" % (str(e) or "通读失败"))
        except Exception as e:
            self._chunk("\n[错误] %r" % e)
        finally:
            sys.stdout = old
        self._end_stream()


def main():
    global PORT
    server = None
    for p in range(PORT, PORT + 10):
        try:
            server = ThreadingHTTPServer((HOST, p), Handler)
            PORT = p
            break
        except OSError:
            continue
    if server is None:
        print("端口被占用, 无法启动")
        return
    url = "http://%s:%d/" % (HOST, PORT)
    print("askdoc 网页版已启动: %s  (Ctrl+C 退出)" % url)
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    # 启动即在后台预热默认模型, 双击 bat 时就开始加载, 首次对话不再等冷启动
    threading.Thread(target=warmup_model, daemon=True).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n已退出。")


if __name__ == "__main__":
    main()
