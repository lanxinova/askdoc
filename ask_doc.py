# -*- coding: utf-8 -*-
"""
ask_doc.py —— 本地离线文档问答
用本机 Ollama 模型分析 PDF / Word / Excel / 文本 / 图片，数据一个字节都不出本机。

用法:
    多轮对话:  askdoc <文件>                  (默认; 进入对话, 可反复追问)
    单次问答:  askdoc <文件> -p "<你的问题>"   (-p 给一句话提问, 问完即退出)
    指定页码:  askdoc <扫描PDF> --pages 50-60  (仅视觉模式有效, 默认前6页, 最多11页)
    通读全文:  askdoc <文件> -digest           (分批读完整篇->提取->汇总, 长文档全文提取)

    例:
        askdoc "C:\\合同.docx"                 (进入对话模式)
        askdoc "C:\\报告.pdf" -p "总结三个关键结论"
        askdoc "C:\\扫描件.pdf" --pages 8-16 -p "第12页讲了什么"
        askdoc "C:\\厚报告.pdf" -digest -p "整理所有不符合项"  (通读全篇)

说明:
    - 数字版 PDF / docx / xlsx / txt -> 抽内容, 交给文本模型 qwen3:14b
    - 扫描件 / 图片型 PDF            -> 自动渲染成图片, 交给视觉模型 qwen2.5vl:7b
    - 单张图片(png/jpg)              -> 直接走视觉模型
全程调用 http://localhost:11434 的本地 Ollama, 不联网。
"""

import sys
import os
import io
import time
import shutil
import base64
import json
import argparse
import subprocess
import urllib.request
import urllib.error

# Windows 控制台中文输出: 强制 UTF-8 + write_through, 保证逐字实时显示不卡顿
try:
    sys.stdout.reconfigure(encoding="utf-8", write_through=True)
    sys.stderr.reconfigure(encoding="utf-8", write_through=True)
except Exception:
    pass

OLLAMA = "http://localhost:11434"
# 文本模型按优先级自动选已安装的(可用 --model 覆盖); 运行时在 main() 解析
TEXT_MODEL_PREFS = [
    "qwen3:30b-a3b-instruct-2507-q4_K_M",  # MoE, 质量好(18G借内存, 约10 tok/s)
    "qwen3:14b",                           # 稠密, 显存内更快(小文档优选)
    "qwen2.5:14b-instruct",
]
TEXT_MODEL = "qwen3:14b"   # 占位, main() 里按实际安装情况覆盖
VISION_MODEL = "qwen2.5vl:7b"

# 扫描件判定: 平均每页可抽取字符数低于此值, 视为图片型, 转视觉
SCAN_CHARS_PER_PAGE = 40
# 视觉模式: 每页 2x 渲染约 2600 token; 默认前 6 页, 可用 --pages 指定页码/范围
DEFAULT_VISION_PAGES = 6
VISION_MAX_PAGES = 11          # 2x 分辨率下约 11 页就到 32K 上下文上限
VISION_CTX_CAP = 32768         # 借内存可到此; 再高超模型训练长度会降质
VISION_TOKENS_PER_PAGE = 2600
# 文本上下文上限: 放开到 32K, 超出显存的部分 Ollama 会自动借内存用 CPU 跑(慢但能处理长文档)
MAX_CTX = 32768
# Excel 每个工作表最多读多少行(防止大表撑爆上下文)
MAX_EXCEL_ROWS = 500
# 回答最多生成多少 token
NUM_PREDICT = 2048
# 通读模式(--digest): 文本每段字数; 每段提取要点的最大 token; 每批最多等待秒数
DIGEST_CHUNK_CHARS = 10000
DIGEST_MAP_PREDICT = 1024
DIGEST_BATCH_TIMEOUT = 300
# 对话模式保留的最近消息条数(不含文档 system 消息)
MAX_HISTORY_MSGS = 8

SYS_DOC = (
    "你是文档问答助手。下面是一份文档的内容，请仔细阅读，"
    "之后基于这份文档回答用户的问题；文档中没有的信息要如实说明，不要编造。\n\n"
    "===== 文档开始 =====\n%s\n===== 文档结束 ====="
)


def die(msg):
    print("[错误] " + msg)
    sys.exit(1)


# ---------------- 文档抽取 ----------------

def extract_docx(path):
    try:
        from docx import Document
    except ImportError:
        die("缺少 python-docx, 请运行: python -m pip install python-docx")
    doc = Document(path)
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    # 表格内容也抽出来
    for t in doc.tables:
        for row in t.rows:
            cells = [c.text.strip() for c in row.cells]
            if any(cells):
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def extract_doc(path):
    """老 .doc 二进制格式: 调用已装的 MS Word 后台转成 .docx 再读(能保留表格)。"""
    try:
        import win32com.client
        import pythoncom
    except ImportError:
        die(".doc 需要 pywin32(用本机 Word 读老格式): python -m pip install pywin32")
    import tempfile
    pythoncom.CoInitialize()
    tmp = os.path.join(tempfile.gettempdir(), "_askdoc_conv.docx")
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        d = word.Documents.Open(os.path.abspath(path), ReadOnly=True)
        d.SaveAs2(tmp, FileFormat=16)  # 16 = wdFormatDocumentDefault(.docx)
        d.Close(False)
    except Exception as e:
        die("用 Word 打开 .doc 失败(%s)。可手动在 Word 里另存为 .docx 再试。" % e)
    finally:
        if word is not None:
            word.Quit()
    try:
        return extract_docx(tmp)
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


def extract_excel(path):
    try:
        import openpyxl
    except ImportError:
        die("缺少 openpyxl, 请运行: python -m pip install openpyxl")
    # data_only=True: 读公式算出来的值, 而不是公式本身
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    out = []
    truncated = False
    for ws in wb.worksheets:
        if ws.max_row is None or ws.max_row == 0:
            continue
        out.append("【工作表: %s】" % ws.title)
        rows_done = 0
        for row in ws.iter_rows(values_only=True):
            if rows_done >= MAX_EXCEL_ROWS:
                truncated = True
                break
            cells = ["" if c is None else str(c) for c in row]
            while cells and cells[-1] == "":  # 去掉行尾空单元格
                cells.pop()
            if not cells:  # 整行为空
                continue
            out.append(" | ".join(cells))
            rows_done += 1
        out.append("")  # 表之间空行
    wb.close()
    if truncated:
        out.append("[提示] 部分工作表超过 %d 行, 已截断" % MAX_EXCEL_ROWS)
    return "\n".join(out)


def open_pdf(path):
    try:
        import fitz  # PyMuPDF
    except ImportError:
        die("缺少 PyMuPDF, 请运行: python -m pip install pymupdf")
    return fitz.open(path)


def pdf_text(path):
    doc = open_pdf(path)
    pages = [pg.get_text() for pg in doc]
    txt = "\n".join(pages)
    n = max(len(doc), 1)
    avg = len(txt.strip()) / n
    return txt, avg, doc


_GOOD = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789")


def looks_like_garbage(text):
    """检测 PDF 抽取是否为乱码(无 ToUnicode 字体映射导致)。
    两个信号: ①控制字符占比高(正常文本几乎没有); ②有意义字符(中文/ASCII字母数字)占比极低
    —— 注意乱码常映射成拉丁文重音字母(ÀÁÂ), 会骗过 isalpha, 所以只认中文和 ASCII。"""
    sample = text[:8000]
    if len(sample) < 100:
        return False
    ctrl = sum(1 for c in sample if ord(c) < 32 and c not in "\t\n\r")
    if ctrl / len(sample) > 0.05:
        return True
    non_space = [c for c in sample if not c.isspace()]
    if not non_space:
        return False
    good = sum(1 for c in non_space if c in _GOOD or "一" <= c <= "鿿")
    return (good / len(non_space)) < 0.30


def select_pages(spec, total):
    """解析 --pages 参数, 返回要看的 0-based 页码列表。
    spec: None=前 DEFAULT 页; '12'=前12页; '50-60'=第50~60页(1-based)。"""
    if not spec:
        idx = list(range(min(total, DEFAULT_VISION_PAGES)))
    elif "-" in spec:
        a, b = spec.split("-", 1)
        a = max(1, int(a))
        b = min(total, int(b))
        idx = list(range(a - 1, b))
    else:
        idx = list(range(min(total, int(spec))))
    if not idx:
        idx = [0]
    if len(idx) > VISION_MAX_PAGES:
        print("[提示] 视觉一次最多 %d 页(上下文上限), 已只取其中前 %d 页" %
              (VISION_MAX_PAGES, VISION_MAX_PAGES))
        idx = idx[:VISION_MAX_PAGES]
    return idx


def vision_ctx_for(n_images):
    """按图片数量动态决定视觉上下文(借内存, 上限 32K)。"""
    return max(8192, min(VISION_CTX_CAP, n_images * VISION_TOKENS_PER_PAGE + 3072))


def pdf_to_images(doc, page_indices):
    """把指定页码(0-based)渲染成 PNG 的 base64, 用于视觉模型。"""
    import fitz
    mat = fitz.Matrix(2.0, 2.0)  # ~150 DPI, 够认中文
    imgs = []
    for i in page_indices:
        pix = doc[i].get_pixmap(matrix=mat)
        imgs.append(base64.b64encode(pix.tobytes("png")).decode())
    return imgs


def image_file_b64(path):
    with open(path, "rb") as f:
        return base64.b64encode(f.read()).decode()


def count_prompt_tokens(text):
    """问 Ollama 要这段文档的精确 prompt token 数。
    字符→token 比例因中文/数字/英文差异很大(0.5~0.9), 估算屡屡翻车, 故直接测真值。失败返回 0。"""
    messages = [{"role": "system", "content": SYS_DOC % text},
                {"role": "user", "content": "好"}]
    payload = {"model": TEXT_MODEL, "messages": messages, "stream": False,
               "keep_alive": "30m",
               "options": {"num_ctx": MAX_CTX, "num_predict": 1}}
    if supports_think(TEXT_MODEL):
        payload["think"] = False
    req = urllib.request.Request(
        OLLAMA + "/api/chat",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"})
    try:
        resp = urllib.request.urlopen(req, timeout=600)
        return json.loads(resp.read().decode("utf-8")).get("prompt_eval_count", 0)
    except Exception:
        return 0


def plan_context(text):
    """决定 num_ctx 并按需截断, 始终给回答留出空间。返回 (num_ctx, text)。
    用真实 token 计数, 不靠脆弱的字符估算。"""
    answer_room = NUM_PREDICT + 1536          # 回答 + 问题 + 少量历史预留
    budget = MAX_CTX - answer_room            # 留给文档的最大 token
    # 先按最坏情况(1 token/字)粗截, 确保能放进 MAX_CTX 去精确测量
    if len(text) > budget:
        print("[提示] 文档较大(%d字), 本次只取前 %d 字作答。" % (len(text), budget))
        print("  >> 要读完整篇并汇总重点, 请加 -digest 通读全文(或用 AnythingLLM 知识库)。")
        text = text[:budget]
    # 小文档: 最坏情况也在显存快车道内, 不必探测
    worst = len(text) + answer_room
    if worst <= 12000:
        return max(4096, worst), text
    # 中大文档: 精确测量真实 token 数, 既保证留出回答空间, 又不过度分配拖慢速度
    print("[计算] 测量文档 token 数(稍候)…")
    doc_tokens = count_prompt_tokens(text)
    if doc_tokens <= 0:
        doc_tokens = len(text)                # 探测失败 → 退回最坏估算
    if doc_tokens > budget:                   # 极端高密度: 实测仍超, 按比例再砍
        text = text[:int(len(text) * budget / doc_tokens * 0.95)]
        d2 = count_prompt_tokens(text)
        doc_tokens = d2 if d2 > 0 else budget
    num_ctx = max(4096, min(MAX_CTX, doc_tokens + answer_room))
    return num_ctx, text


# ---------------- 调用 Ollama ----------------

def ollama_alive():
    try:
        urllib.request.urlopen(OLLAMA + "/api/version", timeout=2)
        return True
    except Exception:
        return False


def list_installed_models():
    try:
        resp = urllib.request.urlopen(OLLAMA + "/api/tags", timeout=10)
        data = json.loads(resp.read().decode("utf-8"))
        return [m.get("name", "") for m in data.get("models", [])]
    except Exception:
        return []


def pick_text_model():
    """从已安装模型里按优先级挑文本模型。"""
    installed = list_installed_models()
    for m in TEXT_MODEL_PREFS:
        if m in installed:
            return m
    for m in installed:  # 兜底: 任意非嵌入的 qwen3
        if "qwen3" in m and "embed" not in m:
            return m
    return TEXT_MODEL_PREFS[1]


def supports_think(model):
    """只有 qwen3 的思考型(非 instruct)才接受 think 参数; instruct/视觉模型不发。"""
    return "qwen3" in model and "instruct" not in model


def find_ollama_exe():
    p = shutil.which("ollama")
    if p:
        return p
    cand = os.path.join(os.environ.get("LOCALAPPDATA", ""),
                        "Programs", "Ollama", "ollama.exe")
    return cand if os.path.isfile(cand) else None


def ensure_ollama():
    """Ollama 服务没开就自动拉起来, 等它就绪。"""
    if ollama_alive():
        return
    exe = find_ollama_exe()
    if not exe:
        die("Ollama 未运行, 且找不到 ollama 程序, 请先手动启动 Ollama。")
    print("[Ollama] 服务未运行, 正在自动启动…")
    flags = 0x00000008 if os.name == "nt" else 0  # DETACHED_PROCESS: 后台运行不弹窗
    try:
        subprocess.Popen(
            [exe, "serve"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            stdin=subprocess.DEVNULL, creationflags=flags,
        )
    except Exception as e:
        die("启动 Ollama 失败: %s" % e)
    for _ in range(30):  # 最多等 30 秒
        if ollama_alive():
            print("[Ollama] 已就绪 ✅")
            return
        time.sleep(1)
    die("Ollama 启动超时, 请手动检查: ollama serve")


def post_chat_stream(model, messages, num_ctx, think=False):
    """发送整段对话, 流式打印助手回复。
    返回 (回复文本, 是否只输出了思考, 状态)。状态: ok / length / error / interrupted。"""
    payload = {
        "model": model,
        "messages": messages,
        "stream": True,
        "keep_alive": "30m",       # 模型常驻 30 分钟, 减少反复加载与崩溃
        "options": {"num_ctx": num_ctx, "num_predict": NUM_PREDICT},
    }
    if supports_think(model):
        payload["think"] = think   # 关掉思考: 文档问答直接出答案, 不浪费上下文
    req = urllib.request.Request(
        OLLAMA + "/api/chat",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
    )
    try:
        resp = urllib.request.urlopen(req, timeout=600)
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", "ignore")
        if "context size" in body or "exceed" in body:
            print("\n[错误] 内容超出上下文(图片/文档过多)。请减少页数或换更具体的问题。")
        else:
            print("\n[错误] Ollama 拒绝请求 (HTTP %d): %s" % (e.code, body[:200]))
        return "", False, "error"
    except Exception as e:
        die("连不上 Ollama (%s)。先确认服务在跑: ollama serve" % e)
    reply = []
    thinking_seen = False
    status = "ok"
    try:
        for line in resp:
            line = line.strip()
            if not line:
                continue
            obj = json.loads(line)
            if obj.get("error"):  # Ollama 在流里返回的错误
                print("\n[错误] Ollama 返回: %s" % obj["error"])
                status = "error"
                break
            m = obj.get("message", {})
            if m.get("thinking"):
                thinking_seen = True
            content = m.get("content")
            if content:
                sys.stdout.write(content)
                sys.stdout.flush()
                reply.append(content)
            if obj.get("done"):
                if obj.get("done_reason") == "length":
                    status = "length"
                break
    except Exception as e:
        # 连接中途断开 = 运行器崩溃/显存不足等; 不再静默吞掉
        print("\n[错误] 生成中断(Ollama 可能崩溃或显存不足): %s" % e)
        status = "interrupted"
    return "".join(reply), thinking_seen, status


def ask_once(model, user_content, images, num_ctx):
    """单次问答。"""
    msg = {"role": "user", "content": user_content}
    if images:
        msg["images"] = images
    print("\n" + "=" * 60)
    reply, thinking_seen, status = post_chat_stream(model, [msg], num_ctx)
    print("\n" + "=" * 60)
    if not reply and status == "ok":
        extra = " (模型只输出了思考没给正文)" if thinking_seen else ""
        print("[警告] 模型未返回正文内容%s" % extra)
    elif status == "length":
        print("[提示] 回答达到长度上限被截断。")


def chat_loop(model, kind, text, images, num_ctx):
    """多轮对话模式: 文档只加载一次, 可反复追问, 记住前面的对话。"""
    print("\n" + "-" * 60)
    print("进入对话模式 — 直接输入问题回车; 输入 exit / quit / 退出 结束。")
    print("-" * 60)
    sysmsg = {"role": "system", "content": SYS_DOC % text} if kind == "text" else None
    history = []  # 用户/助手的多轮消息
    first = True
    while True:
        try:
            q = input("\n你 > ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n已退出对话。")
            break
        if q == "":
            continue
        if q.lower() in ("exit", "quit", "q") or q in ("退出", "结束", "bye"):
            print("已退出对话。")
            break
        user_msg = {"role": "user", "content": q}
        if kind == "vision" and first and images:
            user_msg["images"] = images  # 图片附在首轮, 后续靠历史保持上下文
        history.append(user_msg)
        # 控制历史长度防止上下文撑爆; 视觉模式首条(带图)始终保留
        if len(history) > MAX_HISTORY_MSGS:
            head = history[:1] if kind == "vision" else []
            history = head + history[-(MAX_HISTORY_MSGS - len(head)):]
        messages = ([sysmsg] if sysmsg else []) + history
        print("\n模型 > ", end="")
        reply, thinking_seen, status = post_chat_stream(model, messages, num_ctx)
        if not reply and status == "ok":
            extra = " (只输出了思考)" if thinking_seen else ""
            print("[警告] 模型未返回内容%s" % extra)
        elif status == "length":
            print("\n[提示] 回答达到长度上限被截断, 可输入“继续”让它接着写。")
        elif status in ("error", "interrupted"):
            print("[提示] 这轮没成功, 可重试一次(模型可能刚崩溃重启)。")
        # 失败时不把空回复塞进历史, 免得污染上下文
        if reply:
            history.append({"role": "assistant", "content": reply})
            first = False
        else:
            history.pop()  # 移除刚加入的这条 user 消息(视觉模式下次会重新带图)


# ---------------- 通读全文(map-reduce) ----------------

def ask_collect(model, content, images, num_ctx, num_predict=DIGEST_MAP_PREDICT):
    """流式提取一批/一段并实时显示(证明没卡死), 带超时与崩溃自动重启。返回文本。"""
    for attempt in (1, 2):
        msg = {"role": "user", "content": content}
        if images:
            msg["images"] = images
        payload = {"model": model, "messages": [msg], "stream": True,
                   "keep_alive": "30m",
                   "options": {"num_ctx": num_ctx, "num_predict": num_predict}}
        if supports_think(model):
            payload["think"] = False
        req = urllib.request.Request(
            OLLAMA + "/api/chat",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"})
        reply = []
        try:
            resp = urllib.request.urlopen(req, timeout=DIGEST_BATCH_TIMEOUT)
            for line in resp:
                line = line.strip()
                if not line:
                    continue
                obj = json.loads(line)
                if obj.get("error"):
                    raise RuntimeError(obj["error"])
                c = obj.get("message", {}).get("content")
                if c:
                    sys.stdout.write(c)
                    sys.stdout.flush()
                    reply.append(c)
                if obj.get("done"):
                    break
            return "".join(reply)
        except Exception as e:
            print("\n    [本批出错: %s]" % str(e)[:120])
            if attempt == 1 and not reply:
                print("    [重启 Ollama 后重试本批…]")
                ensure_ollama()
            else:
                return "".join(reply)  # 已有部分内容或第二次失败, 用现有的
    return ""


def extract_text_any(path, ext):
    if ext == ".pdf":
        return pdf_text(path)[0]
    if ext == ".docx":
        return extract_docx(path)
    if ext == ".doc":
        return extract_doc(path)
    if ext in (".xlsx", ".xlsm"):
        return extract_excel(path)
    if ext in (".txt", ".md", ".csv", ".log"):
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read()
    return ""


def digest_page_range(spec, total):
    """通读模式的页码范围(不像 select_pages 那样限制 11 页)。"""
    if not spec:
        return list(range(total))
    if "-" in spec:
        a, b = spec.split("-", 1)
        return list(range(max(1, int(a)) - 1, min(total, int(b))))
    return list(range(min(total, int(spec))))


def digest(path, pages_spec, question):
    """通读全文: 分批读取 -> 每批提取要点(实时显示) -> 汇总整合 -> 输出。
    全程不写任何文件: 各批要点只在内存累积, 最终汇总只流式显示。"""
    goal = question or "提取并整理这份文档的重点内容"
    ext = os.path.splitext(path)[1].lower()
    partials = []

    use_vision = False
    txt = None
    if ext == ".pdf":
        txt, avg, doc = pdf_text(path)
        use_vision = (avg < SCAN_CHARS_PER_PAGE) or looks_like_garbage(txt)

    try:
        if ext == ".pdf" and use_vision:
            pages = digest_page_range(pages_spec, len(doc))
            batches = [pages[i:i + DEFAULT_VISION_PAGES]
                       for i in range(0, len(pages), DEFAULT_VISION_PAGES)]
            print("[通读] 视觉模式: 共 %d 页, 分 %d 批(每批 %d 页)。" %
                  (len(pages), len(batches), DEFAULT_VISION_PAGES))
            print("[预计] 每批约 1-3 分钟, 全程可能 %d~%d 分钟。可随时 Ctrl+C 中断, "
                  "已读部分会照常汇总(全程不落盘)。" %
                  (len(batches), len(batches) * 3))
            for bi, batch in enumerate(batches, 1):
                t0 = time.time()
                print("\n  [%d/%d] 读第 %d-%d 页 …" %
                      (bi, len(batches), batch[0] + 1, batch[-1] + 1))
                imgs = pdf_to_images(doc, batch)
                prompt = ("这是文档第 %d-%d 页。请提取这几页的关键信息/要点, 简明分条列出, "
                          "不要写引言和客套。" % (batch[0] + 1, batch[-1] + 1))
                part = ask_collect(VISION_MODEL, prompt, imgs, vision_ctx_for(len(imgs)))
                print("  (本批 %.0f 秒)" % (time.time() - t0))
                if part.strip():
                    partials.append("【第%d-%d页】\n%s" % (batch[0] + 1, batch[-1] + 1, part.strip()))
        else:
            text = txt if txt is not None else extract_text_any(path, ext)
            if not text or not text.strip():
                die("没读到文本内容")
            chunks = [text[i:i + DIGEST_CHUNK_CHARS]
                      for i in range(0, len(text), DIGEST_CHUNK_CHARS)]
            print("[通读] 文本模式: 共 %d 字, 分 %d 段。可随时 Ctrl+C 中断(全程不落盘)。"
                  % (len(text), len(chunks)))
            for ci, ch in enumerate(chunks, 1):
                t0 = time.time()
                print("\n  [%d/%d] 处理第 %d 段 …" % (ci, len(chunks), ci))
                prompt = ("以下是长文档的第 %d 段(共 %d 段)。请提取这一段的关键信息/要点, "
                          "简明分条列出, 不要写引言:\n\n%s" % (ci, len(chunks), ch))
                part = ask_collect(TEXT_MODEL, prompt, None,
                                   max(4096, min(MAX_CTX, len(ch) + 3072)))
                print("  (本段 %.0f 秒)" % (time.time() - t0))
                if part.strip():
                    partials.append("【第%d段】\n%s" % (ci, part.strip()))
    except KeyboardInterrupt:
        print("\n[已中断] 用已读到的 %d 部分继续汇总…" % len(partials))

    if not partials:
        die("没提取到任何内容")

    print("\n[汇总] 整合 %d 个部分的要点…" % len(partials))
    combined = "\n\n".join(partials)
    ctx, combined = plan_context(combined)
    reduce_prompt = ("下面是一份长文档各部分分别提取的要点。请去重、合并、按主题条理化, "
                     "整合成一份完整、不重复的重点总结。\n\n%s\n\n整理要求: %s" % (combined, goal))
    print("\n" + "=" * 60)
    reply, thinking_seen, status = post_chat_stream(
        TEXT_MODEL, [{"role": "user", "content": reduce_prompt}], ctx)
    print("\n" + "=" * 60)
    if reply:
        print("[完成] 以上为通读重点(未保存到文件)。")
    elif status == "ok":
        print("[警告] 汇总未产出内容。")


# ---------------- 装载与分发 ----------------

def pdf_vision(doc, pages_spec):
    """把 PDF 选定页渲染成图, 返回 (kind, text, images, num_ctx) 供视觉模型用。"""
    idx = select_pages(pages_spec, len(doc))
    print("[提示] 文档共 %d 页, 视觉处理第 %d-%d 页(共 %d 页)" %
          (len(doc), idx[0] + 1, idx[-1] + 1, len(idx)))
    if len(idx) < len(doc):
        print("  >> 这只读了 %d/%d 页。要自动读完整篇并汇总重点, 请加 -digest;"
              " 要翻到其它页用 --pages(如 --pages 50-60)。" % (len(idx), len(doc)))
    imgs = pdf_to_images(doc, idx)
    return "vision", None, imgs, vision_ctx_for(len(imgs))


def load_document(path, pages_spec=None):
    """读取文档, 返回 (kind, text, images, num_ctx)。kind = 'text' | 'vision'。"""
    ext = os.path.splitext(path)[1].lower()

    if ext in (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".gif"):
        print("[模式] 图片 -> 视觉模型 %s" % VISION_MODEL)
        return "vision", None, [image_file_b64(path)], vision_ctx_for(1)

    if ext == ".pdf":
        txt, avg, doc = pdf_text(path)
        if avg < SCAN_CHARS_PER_PAGE:
            print("[模式] 扫描/图片型 PDF (平均每页仅 %d 字) -> 视觉模型 %s" % (avg, VISION_MODEL))
            return pdf_vision(doc, pages_spec)
        if looks_like_garbage(txt):
            print("[模式] PDF 文字抽取为乱码(字体编码异常) -> 改用视觉模型 %s 看页面图片" % VISION_MODEL)
            return pdf_vision(doc, pages_spec)
        print("[模式] 数字版 PDF -> 文本模型 %s" % TEXT_MODEL)
        ctx, txt = plan_context(txt)
        print("[上下文] num_ctx=%d" % ctx)
        return "text", txt, None, ctx

    if ext == ".docx":
        print("[模式] Word -> 文本模型 %s" % TEXT_MODEL)
        txt = extract_docx(path)
        ctx, txt = plan_context(txt)
        print("[上下文] num_ctx=%d" % ctx)
        return "text", txt, None, ctx

    if ext == ".doc":
        print("[模式] 老 .doc(经 Word 转换) -> 文本模型 %s" % TEXT_MODEL)
        txt = extract_doc(path)
        ctx, txt = plan_context(txt)
        print("[上下文] num_ctx=%d" % ctx)
        return "text", txt, None, ctx

    if ext in (".xlsx", ".xlsm"):
        print("[模式] Excel -> 文本模型 %s" % TEXT_MODEL)
        txt = extract_excel(path)
        if not txt.strip():
            die("Excel 没读到内容(可能是空表)")
        ctx, txt = plan_context(txt)
        print("[上下文] num_ctx=%d" % ctx)
        return "text", txt, None, ctx

    if ext == ".xls":
        die(".xls 旧格式不支持, 请先在 Excel 里另存为 .xlsx")

    if ext in (".txt", ".md", ".csv", ".log"):
        print("[模式] 文本 -> 文本模型 %s" % TEXT_MODEL)
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            txt = f.read()
        ctx, txt = plan_context(txt)
        print("[上下文] num_ctx=%d" % ctx)
        return "text", txt, None, ctx

    die("暂不支持的文件类型: " + ext)


def build_user_content(kind, text, question):
    """单次问答时, 把文档内容和问题拼成一条 user 消息。"""
    if kind == "vision":
        return "下面是一份文档的页面图片，请仔细阅读后回答：\n%s" % question
    return "以下是文档内容：\n\n%s\n\n---\n请基于以上内容回答：%s" % (text, question)


def main():
    if sys.argv[1:2] == ["clauses"]:
        from clause_store import main as clause_main
        return clause_main(sys.argv[2:])

    parser = argparse.ArgumentParser(
        prog="askdoc",
        description="本地离线文档问答 (PDF/Word/Excel/文本/图片), 全程走本地 Ollama。",
        epilog="版本化条款库：askdoc clauses --help",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("file", help="要分析的文件路径")
    parser.add_argument(
        "-p", "--prompt",
        help="一句话提问(单次问答, 问完即退出); 不加 -p 则进入多轮对话模式",
    )
    parser.add_argument(
        "--pages",
        help="仅视觉模式(扫描/乱码 PDF、图片)有效: 看哪些页。"
             "如 '12'=前12页, '50-60'=第50~60页; 默认前6页, 一次最多11页",
    )
    parser.add_argument(
        "-digest", "--digest", dest="digest", action="store_true",
        help="通读全文: 自动分批读完整篇 -> 每批提取要点 -> 汇总整合输出。"
             "用于超长文档/扫描件全文提取(较慢); 可配 -p 指定整理目标、--pages 限定范围",
    )
    parser.add_argument(
        "--model",
        help="指定文本模型(覆盖自动选择), 如 qwen3:14b(快) 或 "
             "qwen3:30b-a3b-instruct-2507-q4_K_M(质量好但慢)",
    )
    args = parser.parse_args()

    path = args.file
    if not os.path.isfile(path):
        die("文件不存在: " + path)
    print("[文件] %s" % path)

    ensure_ollama()  # 服务没开就自动拉起

    global TEXT_MODEL
    TEXT_MODEL = args.model or pick_text_model()
    print("[文本模型] %s" % TEXT_MODEL)

    if args.digest:
        # 通读全文模式: 分批 -> 提取 -> 汇总
        digest(path, args.pages, args.prompt)
        return

    kind, text, images, ctx = load_document(path, args.pages)
    model = VISION_MODEL if kind == "vision" else TEXT_MODEL

    if args.prompt:
        # 单次问答: askdoc "文件" -p "问题"
        ask_once(model, build_user_content(kind, text, args.prompt), images, ctx)
    else:
        # 没给 -p -> 多轮对话: askdoc "文件"
        chat_loop(model, kind, text, images, ctx)


if __name__ == "__main__":
    main()
