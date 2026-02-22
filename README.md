# AI PRD Copilot

> 本地化、可定制的 AI 产品需求文档生成工具  
> A locally-deployed AI assistant for writing structured, customizable PRDs

---

## 为什么做这个 / Why I Built This

写 PRD 有一个被低估的痛点：**市面上的 AI 写作工具能生成内容，但生成的是"通用 PRD"**——不了解你的公司模板，不记得你上一份文档的风格，切换中英文要重新来过，更无法沉淀团队的历史 PRD 作为参考。

这个工具的目标是：让 AI 在生成 PRD 时，能读懂你的意图、参考你的知识库、输出符合你团队规范的文档。

---

## 核心功能 / Features

### 🧭 意图路由（Intent Router）
用户输入不会被直接"喂给"模型。系统先对输入进行 **5 类意图分类**，再匹配对应的 prompt 模板执行：

| 意图 | 说明 |
|------|------|
| `new_prd` | 全新生成 PRD |
| `partial_edit` | 修改现有 PRD 的某个部分 |
| `full_view` | 合并所有修改，输出完整文档 |
| `rewrite` | 大幅重写 |
| `discussion` | 产品相关问题的自由讨论 |

### 📚 本地 RAG 知识库
- 支持上传 PDF / Word / PPT / Excel / CSV 等格式
- 自动切块，写入本地 FAISS 向量索引
- 生成 PRD 时检索相关片段作为参考上下文
- **完全本地化**，企业敏感文档零数据外传

### 🔒 Prompt 安全净化
- 覆盖 40+ 泄露特征词（中英文）
- 自动检测并清除模型输出中意外暴露的 prompt 内容
- RAG 内容通过 `<reference_only>` 标签隔离，防止模型原文复述

### 📝 结构化 PRD 模板
内置 9 节标准结构，包含功能规格表、数据埋点方案、风险依赖等 PM 常用模块，支持 Markdown / Word (.docx) 导出。

### 💾 会话持久化
- SQLite 本地存储对话历史和 PRD 版本
- 支持加载历史会话继续编辑
- 自动生成会话标题

---

## RAG 效果评估 / Evaluation

基于 4 篇行业 PRD（电商、外卖调度、金融、通用）构建知识库，设计四维评估体系，通过 **4 组 A/B 对比实验**量化 RAG 效果。

**评估维度**：结构完整性 / 内容具体度 / 可执行度 / 专业规范性（满分 15 分）

| 测试场景 | 知识库相关性 | 无 RAG | 有 RAG | 提升 |
|----------|------------|--------|--------|------|
| T1 商家入驻系统 | 强相关 | 14.0 | 16.5 | +17.9% |
| T2 外卖派单系统 | 中等相关 | 14.0 | 17.0 | +21.4% |
| T3 基金定投产品 | 弱相关 | 13.5 | 17.0 | +25.9% |
| T4 宠物医院问诊 | 无关 | 15.5 | 16.5 | +6.5% |
| **平均** | | **14.25** | **16.75** | **+17.5%** |

**分维度提升最显著的是内容具体度（+41%）**，验证了 RAG 对小参数模型在领域知识补充上的核心价值。

**一个反直觉发现**：T3 噪音率最高（67%），但质量提升反而最大（+25.9%）。推断原因是弱相关 chunk 中的金融产品指标框架对模型有正向迁移效应，而非语义精确匹配。

**已识别局限**：RAG 收益在强相关场景成立（命中率 100%），弱相关场景存在召回漂移，系统瓶颈在检索质量而非生成能力。

---

## 快速开始 / Quickstart

### 前置要求
- Python 3.9+
- [Ollama](https://ollama.ai) 已安装并运行
- 本地已拉取模型（默认 `qwen2.5:7b`）

```bash
# 拉取模型
ollama pull qwen2.5:7b

# 安装依赖
pip install -r requirements.txt

# 启动
streamlit run app.py
```

### 云端模式（使用 OpenAI API）
在 `.streamlit/secrets.toml` 中配置：
```toml
MODE = "cloud"
CLOUD_MODEL = "gpt-4o-mini"
OPENAI_API_KEY = "your-key"
```

或直接在界面侧边栏输入 API Key（仅当前会话有效，不写入数据库）。

---

## 技术架构 / Tech Stack

```
用户输入
   ↓
意图分类器（Intent Classifier）
   ↓
prompt 路由 → 对应 prompt 模板
   ↓
RAG 检索（FAISS 向量索引）← 本地知识库
   ↓
LLM 生成（Ollama 本地 / OpenAI API）
   ↓
输出净化（Prompt Leak Detection）
   ↓
结果展示 + SQLite 持久化
```

**核心依赖**：Streamlit · FAISS · Ollama · SQLite · python-docx

---

## 项目背景 / Context

这是一个个人独立开发项目，开发周期约 1 个月（2026.01–02）。

作为非技术背景的 PM，借助 AI 工具（Claude Code / Codex）完成前后端开发，采用本地模型（Ollama + Qwen2.5 7B）+ 向量库（FAISS）实现零成本、零数据外传的本地化方案。

项目的核心目标不只是"做一个能用的工具"，而是通过完整的产品设计、用户测试和效果评估，理解 AI 产品从 0 到 1 的完整链路——包括技术边界在哪里、用户体验的矛盾点在哪里、评测结论在什么条件下成立。

---

## 已知局限与下一步 / Known Limitations

- 测试样本量小（4 个任务），评估结论仅作方向性参考
- 人工评分存在主观偏差，下一步引入 LLM-as-Judge 做交叉验证
- RAG 冷启动依赖用户先上传企业 PRD，初次使用门槛较高
- 本地 7B 模型能力上限低于 GPT-4，复杂需求输出质量有差距

---

*Built by [Iris Zhou](https://carpediemzzsssww-cpu.github.io/Iris/) · Wuhan University · 2026*
