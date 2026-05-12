# 论文智能格式化系统

基于 Flask、`python-docx` 和豆包兼容 OpenAI SDK 的论文格式化工具。系统支持上传 `.docx` 论文，通过网页面板自定义标题、正文、摘要、关键词、图注、表注和参考文献格式，然后输出新的规范化文档。

## 功能概览

- 按文档真实顺序扫描段落、图片、表格、空行等物理元素
- 调用豆包大模型识别标题层级、摘要、关键词、图注、表注、参考文献
- 支持本地启发式兜底，未配置 API 时也可跑通完整流程
- 通过网页可视化选择字体、字号、加粗、对齐、行距、缩进、悬挂缩进
- 保留原文图片和表格位置，仅格式化可编辑段落内容

## 项目结构

```text
thesis_format/
├── main.py
├── log_utils.py
├── docx_parser.py
├── ai_request.py
├── format_engine.py
├── requirements.txt
├── .env.example
├── logs/
├── templates/
│   └── index.html
├── uploads/
└── output/
```

## 环境准备

```bash
cd thesis_format
python -m venv .venv
.venv\\Scripts\\activate
pip install -r requirements.txt
copy .env.example .env
```

在 `.env` 中填入你的火山引擎豆包配置：

```env
ARK_API_KEY=your-ark-api-key
ARK_BASE_URL=https://ark.cn-beijing.volces.com/api/v3
ARK_MODEL_ID=doubao-1-5-lite-32k-250115
REQUEST_TIMEOUT=60
AI_MAX_BLOCKS_PER_CHUNK=40
AI_MAX_CHARS_PER_CHUNK=2800
AI_MAX_OUTPUT_TOKENS=1800
```

如果暂时不配置 `ARK_API_KEY`，系统会自动切换到本地启发式分析模式，方便演示和调试。

## 启动方式

```bash
.\.venv\Scripts\python.exe main.py
```

浏览器打开 `http://127.0.0.1:5000`。

如果你在 IDE 中运行项目，也请确认解释器选择的是 `thesis_format\.venv\Scripts\python.exe`，否则即使 `.env` 已经写入 `ARK_API_KEY`，系统也可能因为当前环境缺少 `openai` 而回退到本地启发式模式。

启动后日志会写入：

```text
thesis_format/logs/thesis_format.log
```

你可以直接用 IDE 打开这个文件，查看每次上传、AI 调用、回退原因和异常堆栈。

每次格式化请求还会额外生成调试产物：

```text
thesis_format/logs/artifacts/<request_id>_ai_responses.json
thesis_format/logs/artifacts/<request_id>_final_blocks.json
thesis_format/logs/artifacts/<request_id>_final_blocks.txt
```

- `*_ai_responses.json`：保存豆包每个分片、每次重试的原始返回内容。
- `*_final_blocks.json`：保存最终块判断结果，包含块内容、物理类型、最终类型、层级、来源等字段。
- `*_final_blocks.txt`：保存便于人工查看的文本版块判断报告。

## 使用流程

1. 上传一个 `.docx` 论文文件。
2. 在右侧面板里调整各类块的格式规则。
3. 点击“开始格式化”。
4. 等待处理完成后点击“下载格式化结果”。

## 说明

- 当前版本主要格式化段落级内容，不会重绘图片和表格本体。
- 空白段落会被删除。
- 图片、表格通过占位方式参与顺序校验，语义分类重点仍在文本块和图表注释上。
- 如果你刚修改过 `.env`，需要重启 Flask 服务，新的环境变量才会生效。
- 日志文件采用滚动写入，默认单文件 2MB，最多保留 3 个历史文件。
- 大文档默认会自动分片调用 AI；如果仍然不稳定，可以适当调小 `AI_MAX_BLOCKS_PER_CHUNK` 或 `AI_MAX_CHARS_PER_CHUNK`。
