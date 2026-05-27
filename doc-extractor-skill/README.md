# 文献指标提取器 (doc-extractor)

从 PDF/Word/Excel 文献中自动提取表格和正文中的各类指标数据（专利指标、人才评价指标、政策指标等），按文献实际层级结构输出结构化 Excel。

## 功能

- **自动提取** — 识别文献中的指标表格和文本，提取完整的指标层级结构
- **中英文通用** — 自动判断文献语言，中文文献用 GB/T 7714 引用格式，英文文献用 APA
- **动态层级适配** — 自动适配 1/2/3 级指标层级结构
- **完整追溯** — 每条指标标注来源文献、引用格式、DOI、作者、年份
- **多线程加速** — 支持并发处理多篇文献
- **多维度统计** — 自动生成指标频次、维度分布、论文丰富度等统计报表

## 快速使用

```bash
pip install pdfplumber python-docx openpyxl pandas tqdm anthropic openai

# 交互式模式
python scripts/doc_extractor.py

# 命令行模式
python scripts/doc_extractor.py \
  --doc-dir "D:\文献目录" \
  --api-type deepseek \
  --model deepseek-chat \
  --domain "人才评价"
```

## 支持的 API

- DeepSeek（推荐，性价比高）
- Claude
- OpenAI
- 阿里千问 Qwen

## 输出

生成包含以下工作表的 Excel：
- 指标明细
- 指标频次统计
- 维度分组统计
- 一级分类统计
- 论文丰富度排名
- 各维度 TOP5 指标
- 文献来源清单
- 失败论文列表
