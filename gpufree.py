# -*- coding: utf-8 -*-
"""一键卸载所有常驻的 Ollama 模型, 立刻释放显存(打游戏前用)。"""
import sys, os, json, subprocess, urllib.request

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

OLLAMA = "http://localhost:11434"
EXE = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Ollama", "ollama.exe")

try:
    data = json.load(urllib.request.urlopen(OLLAMA + "/api/ps", timeout=5))
except Exception:
    print("Ollama 没在运行，显存本来就没被它占用，可以直接开游戏。")
    raise SystemExit

models = [m.get("name", "") for m in data.get("models", []) if m.get("name")]
if not models:
    print("✅ 当前没有模型常驻，显存是空的，直接开游戏吧。")
else:
    for n in models:
        print("卸载 %s …" % n)
        subprocess.run([EXE, "stop", n])
    print("✅ 已释放显存（卸载了：%s）。现在可以全力开游戏。" % "、".join(models))
