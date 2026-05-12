---
name: document-reformatter
license: MIT
metadata:
  version: "3.5.7"
  category: document-processing
  author: 文档转换工具组
  status: active
  sources:
    - "多格式文档转换与排版系统"
    - "Marker PDF解析引擎"
    - "Docling DOCX解析引擎"
    - "pandoc文档转换工具"
description: >
  多格式文档自动排版与格式转换技能。支持 PDF、DOCX、DOC、ODT、RTF、EPUB、HTML、PPTX、XLSX 等多种输入格式，
  可转换为 DOCX、PDF、ODT、HTML、Markdown、EPUB、LaTeX、PPTX 等输出格式。
  内置三个专业模板：技术方案排版模板、机关公文排版模板、专硕论文排版模板。
  支持智能引擎转换（DOCX用Docling、PDF用Marker）、Markdown清洗、图片处理、样式推断、用户可配置的样式映射。
  v3.5 新增方案C：按XML锚点精准定位图片插入位置，彻底解决 markitdown 漏提图片导致顺序错乱问题。
  v3.5.7 集成 Docling 作为 DOCX 主要解析器，支持 Visio 对象、SmartArt 对象等复杂元素。
triggers:
  - 文档转换
  - 格式转换
  - 排版
  - 文档排版
  - PDF转Word
  - Word转PDF
  - 套模板
  - 文档重新排版
  - 多格式转换
  - 技术方案排版
  - 机关公文排版
  - 专硕论文排版
  - PDF转DOCX
  - DOC转DOCX
  - Markdown清洗
---

# document-reformatter - 多格式文档自动排版与转换工具

## 核心功能

| 功能 | 说明 |
|------|------|
| **多格式输入** | PDF、DOCX、DOC、ODT、RTF、EPUB、HTML、PPTX、XLSX |
| **多格式输出** | DOCX、PDF、ODT、HTML、Markdown、EPUB、LaTeX、PPTX |
| **智能引擎选择** | DOCX 用 Docling（优先）→ markitdown → pandoc；PDF 用 Marker → markitdown → pandoc |
| **专业模板** | 技术方案、机关公文、专硕论文三个内置模板 |
| **标题级别推断** | 自动识别标题编号格式（如 1 → Heading 1、2.1 → Heading 2、3.3.2 → Heading 3） |
| **图片处理** | Docling提取（支持Visio/SmartArt）、ZIP直接提取，按文档顺序 |
| **图片锚点定位** | 方案C：解析 document.xml 提取图片锚点，按文字匹配精准插入 |
| **样式后处理** | 纯 lxml+zipfile，不依赖 python-docx |
| **表格格式化** | 全边框（表格级+单元格级）、autofit、100%页面宽度 |
| **样式映射** | 用户可确认/修改映射关系后再生成最终文档 |
| **SmartArt处理** | 自动检测并注入SmartArt图形 |

## 转换流程（v3.5.7 最终版）

```
DOCX → Docling → MD + 图片 → 清洗+标题推断 → 表格清洗 → pandoc + --reference-doc → 后处理 → 输出
                    ↓(降级)
              markitdown → MD → 清洗+方案C锚点图片插入 → 表格清洗 → pandoc → 后处理 → 输出
```

### 智能引擎选择

| 输入格式 | 首选引擎 | 降级引擎 | 最终降级 |
|----------|----------|----------|----------|
| DOCX | **Docling** | markitdown | pandoc |
| PDF | **Marker** | markitdown | pandoc |
| 其他 | **markitdown** | pandoc | - |

### Docling 集成（v3.5.7 新增）

**核心优势**：
- 支持 Visio 对象图片、SmartArt 对象等复杂元素
- 按文档顺序提取图片，避免顺序错误
- 自动处理 DrawingML 元素
- 生成标准 Markdown，无需复杂的图片位置校正

**处理流程**：
1. Docling 转换 DOCX 为 Markdown，同时提取所有图片
2. 图片引用直接插入到正确位置（无需后续校正）
3. 标题推断流程正常执行
4. 表格清洗和样式后处理正常执行

### 方案C 图片锚点定位（v3.5 新增）

*（仅在使用 markitdown 时启用）*

- **问题**：markitdown 漏提图片（如第3张）导致后续所有图片顺序错乱
- **方案**：直接解析 `document.xml.rels` + `document.xml`，提取每张图片所在的段落锚点文字
- **插入**：用锚点文字匹配 MD 内容，在正确位置插入图片引用
- **效果**：彻底规避 markitdown 的图片提取 bug，100% 按XML文档顺序定位

### 各阶段说明

1. **DOC→DOCX**（按需）：Windows 用 Word COM，其他用 LibreOffice
2. **提取图片**：ZIP 直接提取（按文档顺序），支持 PNG/JPG/EMF/WMF
3. **MD 转换**：markitdown（非PDF）或 Marker（PDF），失败降级 pandoc
4. **Markdown 清洗**：clean_md（标题推断、标点转换）+ table_cleaner
5. **图片引用替换**：data:image → images/image_X.ext
6. **pandoc 输出**：+ `--reference-doc` 直接生成最终 DOCX（无二次复制）
7. **后处理**（一次读写）：
   - 表格合并保留：从源 DOCX 提取 w:tbl XML（含 vMerge/gridSpan），替换 pandoc 输出的表格
   - 段落样式映射：非标题/非列表/非表格 → "段落"；图片段落 → "图中"
   - 表格格式化：全边框 + 标题行加粗灰底 + autofit + 左对齐垂直居中

### 关键改进（v3.1）

- **表格合并单元格保留**：后处理阶段从源 DOCX 的 document.xml 深度复制表格 XML，替换 pandoc 输出的无合并表格，完整保留 vMerge（垂直合并）和 gridSpan（水平合并）

### 关键改进（v3.0）

- **删除 `copy_content_and_images` 二次复制**：之前图片顺序错、多空段落的根因
- **纯 lxml+zipfile 后处理**：不依赖 python-docx，无文件锁问题
- **样式映射规则简化**：所有非标题/列表/表格的正文段落 → "段落"

## 模板文件

| 模板 | 文件 | 适用场景 |
|------|------|----------|
| 技术方案排版模板 | `references/技术方案排版模板.docx` | 技术方案、商务报告、投标文件 |
| 机关公文排版模板 | `references/机关公文排版模板.docx` | 通知、请示、函、报告 |
| 专硕论文排版模板 | `references/专硕论文排版模板.docx` | 学位论文、学术论文 |

## 使用方式

### Python API

```python
from scripts.core_converter import convert_document

# 基本用法
result = convert_document(
    input_path="input.doc",
    output_format="docx",
    template_name="技术方案排版模板",
    progress_callback=print
)
# 返回: 输出文件路径
```

### 命令行

```bash
python core_converter.py input.pdf docx 技术方案排版模板
```

## 样式映射规则

### 默认映射

| 特征 | 目标样式 | 说明 |
|------|----------|------|
| 标题（heading 1-9） | 不映射 | 保持原样 |
| 图片段落 | 图中 | 居中 |
| 有编号定义（numPr） | 不映射 | 列表保持原样 |
| 列表样式（List Paragraph等） | 不映射 | 保持原样 |
| 表格内段落 | 不映射 | 表格单元格内 |
| **其他所有正文段落** | **段落** | 首行缩进2字符 |

### 表格处理

| 属性 | 设置 |
|------|------|
| 边框 | 全边框（表格级 + 单元格级），single 1pt 黑色 |
| 列宽 | autofit（按内容自动调整） |
| 表格宽度 | 100% 页面宽度 |
| 标题行 | 加粗 + 浅灰背景（#D9D9D9） |
| 对齐 | 全部左对齐 |
| 垂直对齐 | 全部垂直居中 |

### 标题级别推断

| 编号格式 | 推断级别 | 示例 |
|----------|----------|------|
| 第X章/第X节 | 1 | 第三章 详细设计 |
| X. | 2 | 3. 功能设计 |
| X.X. | 3 | 3.3 功能设计 |
| X.X.X. | 4 | 3.3.1 实时数据监控 |
| （一） | 3（TECH模板） | （一）概述 |

## 目录结构

```
document-reformatter/
├── SKILL.md
├── scripts/
│   ├── core_converter.py          # 核心转换（主入口）
│   ├── style_mapper.py            # 样式映射引擎
│   ├── clean_md.py                # Markdown 清洗
│   ├── table_cleaner.py           # 表格清洗
│   ├── image_handler.py           # 图片提取（ZIP/XML/兜底）
│   ├── infer_style_from_text.py   # 标题级别推断
│   ├── document_handler.py        # DOC 转 DOCX、文件名生成
│   ├── cache_handler.py           # 缓存处理
│   └── convert_doc_to_docx.py     # DOC 转 DOCX
├── references/
│   ├── 技术方案排版模板.docx
│   ├── 机关公文排版模板.docx
│   └── 专硕论文排版模板.docx
└── requirements.txt
```

## 依赖

- `pypandoc` + pandoc（系统安装）
- `markitdown`
- `lxml`
- `Pillow`
- `pywin32`（仅 Windows，DOC 转 DOCX）
- `marker-pdf`（可选，PDF 解析）

**不再依赖 python-docx**（v3.0 移除，纯 lxml+zipfile 替代）

## 版本历史

### v3.5.7（当前）
- **Docling 集成**：将 Docling 作为 DOCX 文件的主要解析器
  - 支持 Visio 对象图片、SmartArt 对象等复杂元素
  - 按文档顺序提取图片，避免顺序错误
  - 自动处理 DrawingML 元素
- **标题推断优化**：
  - 支持 "1 项目背景" 格式为一级标题
  - 处理重复编号（如 "1.1.1 2.1 xxx"）使用后面编号的级别
  - 保留原始标题层级，仅在校正时进行调整
- **图片重复插入修复**：检测标准图片引用，避免在文档末尾重复插入
- **空格清理优化**：处理中文标点前后的多余空格
- **路径长度优化**：输出目录使用短路径 `D:\docx_out\`，避免 Windows 260 字符限制
- **SmartArt 处理**：自动检测并注入 SmartArt 图形

### v3.5.6（方案F - 最终修复）
- **核心思路**：接受markitdown的提取结果，不重排，只补漏
- **流程**：
  1. 先把MD中的 `data:image` 引用替换为 `images/image_X.jpg` 标准格式（保持原位）
  2. 扫描MD中已有的图片引用
  3. 从XML锚点映射中，找出MD中没有的图片
  4. 把漏掉的图片追加到文档末尾
- **优点**：
  - markitdown提取的图片顺序和位置100%保持不变
  - 漏掉的图片按XML顺序追加到末尾
  - 不引入任何排序或位置修正逻辑，逻辑最简单
- **解决的问题**：
  - MD行号顺序 ≠ XML段落顺序导致的图片错位
  - markitdown漏提图片导致的后续图片缺失

### v3.0.0
- 删除 `copy_content_and_images` 二次复制步骤（图片顺序错、多空段落的根因）
- pandoc + `--reference-doc` 直接输出最终 DOCX
- 纯 lxml+zipfile 后处理（无 python-docx 依赖）
- 表格格式化：全边框（表格级+单元格级）、autofit、100%宽度、标题行加粗灰底
- 段落样式映射：所有非标题/列表/表格的正文段落 → "段落"
- 图片段落自动映射为 "图中"
- 列表段落（numPr/有序编号/无序编号等）正确跳过
- 标题级别推断修复：支持 3.3.2 格式、上游重复编号容错

### v2.2.0
- 重构图片提取引擎，三重提取策略（ZIP→XML→兜底）
- 修复 EMF/WMF 转换后递归调用 bug

### v2.1.0
- 新增边界条件处理、用户确认检查点、调用架构流程图

### v2.0.0
- 新增 `convert_document` 统一入口

### v1.0.0
- 初始版本
