# askdoc · 纯本地离线文档问答

> 用本机大模型（Ollama）读你的 PDF / Word / Excel / 图片并对话，**数据一个字节都不出本机**。
> 既是普通的本地 ChatGPT，也是能"读文件"的文档助手。

把文件交给在线 AI 总有顾虑——合同、报告、化验单、身份证扫描件，谁也不想上传到别人服务器。
askdoc 全程调用本机 `http://localhost:11434` 的 Ollama，不联网、不暴露局域网，关掉网线也能用。

## ✨ 能做什么

- 💬 **直接对话**：不选文件就是一个本地 LLM 聊天端
- 📄 **文档问答**：选中文件后，针对这份文档多轮追问
- 🖼️ **看得懂扫描件**：数字版走文本模型；扫描件 / 图片型 PDF / 乱码 PDF 自动转视觉模型看页面图
- 📖 **通读全文**：超长文档 / 几百页扫描件，分批读完整篇 → 提取要点 → 汇总（map-reduce），全程不落盘
- 🎨 **ChatGPT 风格网页界面**：深 / 浅色、Markdown 渲染、流式逐字、设置面板
- ⚡ **启动预热**：打开即把默认模型载入显存，首次回答不等冷启动

支持格式：`pdf` · `docx` · `doc` · `xlsx/xlsm` · `txt/md/csv/log` · `png/jpg/jpeg/bmp/webp/gif`

## 🚀 快速开始

### 1. 装 Ollama 并拉模型

到 [ollama.com](https://ollama.com) 安装后，按需拉取：

```bash
ollama pull qwen3:14b          # 文本主力（小显存优选，加载快）
ollama pull qwen2.5vl:7b       # 视觉模型（扫描件 / 图片型 PDF 必需）
# 可选：质量更好但更吃显存
ollama pull qwen3:30b-a3b-instruct-2507-q4_K_M
```

### 2. 装 Python 依赖

需要 Python 3.9+：

```bash
pip install -r requirements.txt
```

### 3. 启动

- **网页版（推荐）**：双击 `askdoc_web.bat`，或 `python askdoc_web.py`
  浏览器会自动打开 `http://127.0.0.1:8765`，直接开聊；点「📂 选择文档」加载文件即切到文档问答模式。
- **命令行版**：

  ```bash
  askdoc "报告.pdf" -p "总结三个关键结论"     # 单次问答
  askdoc "合同.docx"                          # 多轮对话
  askdoc "扫描件.pdf" --pages 50-60           # 视觉模式指定页码
  askdoc "厚报告.pdf" -digest                 # 通读全文并汇总
  askdoc "文件" --model qwen3:14b             # 指定模型
  ```

## 版本化条款库（命令行）

条款库以本地 SQLite 保存人工核对的 UTF-8 JSON 快照，只需 Python 标准库。
每次导入一个文档版本。输入含 `document_id`、`version` 和非空的 `clauses` 数组。每条含版本内唯一的 `clause_id`、从 1 开始的整数页码 `page` 和原文 `text`。编号与版本均使用字符串。页码和原文由导入者对照原件核实。

以下使用虚构的演示条款。请从仓库目录运行：

```bash
python ask_doc.py clauses import examples/clauses/demo-v1.json
python ask_doc.py clauses import examples/clauses/demo-v2.json
python ask_doc.py clauses search DEMO-REG v1 "批次编号"
python ask_doc.py clauses cite DEMO-REG v1 1.1
python ask_doc.py clauses diff DEMO-REG v1 v2
```

`cite` 输出可直接重定向到 JSON 文件。示例结果：

```json
{"document_id":"DEMO-REG","version":"v1","clause_id":"1.1","page":1,"text":"示例入厂记录须填写批次编号。"}
```

相同版本重复导入可安全重试，原文或页码变化时须新建版本。版本比较按条款编号列出新增、删除和修改，修改项保留前后两份引用。数据库默认为当前目录的 `askdoc_clauses.sqlite3`，在子命令前传入 `--db 路径` 可更换位置。

检索限定文档和版本，默认按条款号、短语和词项匹配。安装好本地 Ollama 嵌入模型并启动服务后，可使用 `search DEMO-REG v1 "到货登记" --embed-model nomic-embed-text`，将余弦相似度加入词项得分。仅凭语义命中的候选须达到 0.80 的余弦相似度，否则忽略；该经验阈值尚未针对具体模型与语料校准。嵌入仅发送至本机，每次查询重新计算，适用于小规模快照。检索命中是候选引用，使用者需核对适用性。回归测试命令为 `python -m unittest discover -v`。

## ⚙️ 设置面板（网页版）

点右上角 ⚙：

- **主题**：跟随系统 / 浅色 / 深色
- **默认模型**：新对话默认用它，也是启动预热的目标
- **回答最大长度**：生成 token 上限
- **启动预热开关**：不想占显存时可关

设置保存在本地 `askdoc_settings.json`（已在 `.gitignore`，不入库）。

## 🧠 一些工程细节

- **真实 token 计数**：字符估算 token 在中英混排下极不准，改为直接问 Ollama 要 `prompt_eval_count`，据此决定上下文窗口并始终给回答留足空间
- **乱码 PDF 自检**：部分 PDF 缺字体映射，抽出来全是控制字符 / 拉丁乱码 → 自动判定并转视觉模型看页面图
- **关思考模式**：qwen3 思考型会吃光上下文导致空回答，文档问答场景按模型适配关闭 `think`
- **健壮性**：`keep_alive` 保活、流式实时显示防假死、每批超时自动重启重试、`Ctrl+C` 中断仍用已读部分汇总

## 🔒 隐私

- 仅与本机 `127.0.0.1` 通信，**不联网**；网页服务只绑回环地址，不暴露到局域网
- 仅只读问答，不修改原文件；通读全程不在磁盘留任何中间文件

## 📂 文件说明

| 文件 | 作用 |
|---|---|
| `askdoc_web.py` / `askdoc_ui.html` | 网页版后端 + 界面（Python 标准库，零额外 Web 依赖）|
| `ask_doc.py` | 核心逻辑 + 命令行入口 |
| `gpufree.py` | 一键卸载常驻模型释放显存（打游戏前用）|
| `*.bat` | Windows 启动器 |

## 📝 License

MIT
