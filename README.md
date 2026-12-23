# academic-rewrite-zh · 中文学术论文降重改写

根据查重报告或手动标记，修改中文论文中指定的段落。支持 Word 文档和纯文本，适用于学位论文、课程论文和研究报告。

使用 Word 时，你会收到一份带颜色标记的改稿和简短的检查摘要。原稿保留不变，打开改稿就能看到哪些是目标段落的改写，哪些是为衔接上下文做的调整。

**当前版本 v0.2.0** · [下载新版](https://github.com/Yanci1205/academic-jiangchong-zh/archive/refs/tags/v0.2.0.zip) · [查看初版 v0.1.0](https://github.com/Yanci1205/academic-jiangchong-zh/tree/v0.1.0)

## 需要准备什么

| 你的材料 | 使用方式 |
|---|---|
| 论文原稿和查重报告 | 提供同一版本的 `.docx` 原稿和报告。无法准确定位的片段会先请你确认。 |
| 已标红的 Word 原稿 | 上传可编辑的 `.docx`，说明各颜色的含义即可。旧版 `.doc` 请先另存为 `.docx`。 |
| 一段文字 | 直接粘贴并指定修改范围，无需查重报告。纯文本结果不含 Word 标色和批注。 |

启用 Skill 后，可用 `$academic-rewrite-zh` 调用。处理 Word 前会集中确认改写强度、修改范围、篇幅和批注偏好。也可以回复“按默认处理”。

有导师批注、术语表、上一轮改稿或学校格式要求时，可以一并提供。

## 选择改写强度

| 模式 | 适合的情况 | 改写方式 |
|---|---|---|
| 微调型 | 希望尽量保留自己的写法 | 调整措辞和局部语序，保留原句结构 |
| 平衡型（默认） | 部分句子表述雷同，段落逻辑清楚 | 拆分或合并句子，调整重复部分的表达顺序 |
| 强处理型 | 多个句子的结构和论述顺序都很相似 | 重新安排论述起点和信息顺序，保留必要的因果关系和操作步骤 |

三种模式都保护研究数据、专业术语、引文归属和结论边界。改写强度与修改范围可以分别选择，例如使用强处理型，同时锁定未标红的正文。

默认尽量保持各段篇幅，参考范围为原文的 98%—105%。如有严格的字数限制，请在开始前说明。

## 如何查看 Word 改稿

- **蓝色**标出查重目标中实际改写的文字。
- **紫色**标出为修复语病、明确指代或衔接前后句而微调的正文。也可以选择将改动统一标蓝。
- **Word 批注**标出建议保留、需要复核或由你决定的位置。

详细修改记录和验证报告保存在本地，按需提供。拿到新一轮查重报告后，可以继续核对上次修改的段落，也可以指定新增范围。

## 使用限制

连续字串检查比对的是提供的文本，无法预测学校查重系统的最终结果。改写后仍需核对引用来源、研究事实和学校的学术规范。

<details>
<summary>技术说明 · Word 处理流程、验证命令与脚本索引</summary>

## 工作流程

### 1. 检查文档结构和颜色

正式改写前，先检查 DOCX 中的段落、颜色、批注和可定位文本，确认哪些内容是改写目标，哪些内容只作为上下文或需要保护。

```powershell
python scripts/inspect_docx.py input.docx --output inspection.json
```

### 2. 建立处理索引

AI 会整理 `rewrite-targets.json`，把原始文件和查重报告对齐，记录标红、橙红、黄色目标句、段落索引、必要上下文和查重依据。索引自动生成，供后续各轮修改复用。

每个目标位置会区分状态，例如待处理、已改写、已验证、建议保护、范围外风险或需人工确认。这样可以在多轮查重、多轮修改时避免重复覆盖已经验证通过的安全改写。

中途提供新查重报告时，默认只做范围内补充：检查原处理索引已有目标或已改写单元中仍未解决的位置。若希望把新报告中的新增重复也纳入处理，需要明确选择扩展补充、替代模式或复核模式。

如果查重报告无法稳定定位到 DOCX 段落，AI 会先整理候选范围并请用户确认，不直接改写。

### 3. 建立事实账本

对每个改写范围先提取必须保留的信息，包括研究对象、样本、地区、年份、数据、步骤、方法、政策文件、因果关系、判断强度和结论边界。

```powershell
python scripts/build_fact_ledger.py input.docx --paragraphs 131-139 --output facts.json
```

复核时核对主体和数值、时间、单位、判断强度及引文归属。账本中的排列顺序不限制行文顺序。事实账本用于防止改写过程中出现遗漏、移花接木、增加未被原文支持的新事实，或把原文的条件判断改成绝对判断。

### 4. 分类型改写

不同段落采用不同策略，而不是统一套用同义替换。当前支持的段落类型包括：

- 问题与现状诊断；
- 价值、意义和作用论证；
- 概念、理论和机制说明；
- 案例、地区、机构、项目、样本等实体描述；
- 方法、指标、模型和评价体系；
- 政策、法规、标准和规范；
- 文献综述；
- 建议、对策和结论。

改写时会改变句子功能分配、判断起点、承接方式和信息组织顺序，但不改变事实归属、数据、专名、引用和论证方向。

### 5. 检查连续重复和语义重复

改写后先检查与原文之间的连续重复，再复核是否只是换词后重复同一事实链或句群结构。

```powershell
python scripts/detect_repeated_spans.py output.docx source.docx --min-length 7 --protected protected.json --output overlaps.json
```

重复内容会被分类为必须保留、可以打断、需要重组或需人工确认。引用、术语、数字、图表号、政策名称等受保护内容不会为了清除重复而被不规范替换。

### 6. 写回 DOCX

确认改写内容后，通过 revisions JSON 写回新文件。流程始终另存新版本，不覆盖原始文件。

```powershell
python scripts/apply_revisions.py input.docx revisions.json output.docx
```

默认将目标改写标蓝，必要的上下文微调标紫。选择统一标蓝时仍记录微调原因。存在事实边界、引用边界、查重风险或需要用户决定的位置，应写入 Word 原生批注。

### 7. 验证交付

交付前执行结构、颜色、字数、事实和风险批注验证：

```powershell
python scripts/validate_output.py input.docx output.docx ^
  --revisions revisions.json ^
  --facts facts.json ^
  --protected protected.json ^
  --minimum-character-ratio 0.98 ^
  --maximum-character-ratio 1.05 ^
  --report validation.json
```

默认篇幅偏差列入 `warnings`。如需严格限制比例，运行验证命令时加 `--strict-character-budget`，并按约定设置上下限。

验证失败时应回到改写阶段继续处理，不能通过降低阈值、扩大改写范围、删除事实或制造空泛文字来绕过问题。

## 脚本说明

- `scripts/inspect_docx.py`：检查 DOCX 段落、runs、颜色和文本结构，生成可定位的检查结果。
- `scripts/build_fact_ledger.py`：从指定段落范围提取事实保护清单，辅助后续改写和验证。
- `scripts/apply_revisions.py`：根据 revisions JSON 把改写写回 DOCX，并按选定方式标色。
- `scripts/detect_repeated_spans.py`：检测输出文档与原文之间的连续重复片段。
- `scripts/validate_output.py`：验证字数比例、颜色边界、事实保留、未处理红字、批注和重复复核结果。
- `scripts/validate_comments.py`：检查风险批注标签、锚定范围和结构是否符合要求。
- `scripts/common.py`：提供多个脚本共享的 DOCX 读取、颜色识别和文本处理工具。

## 参考文件

- `references/boundaries.md`：颜色边界、上下文边界和可扩展范围规则。
- `references/paragraph-types.md`：段落类型定义和识别方法。
- `references/rewrite-strategies.md`：不同段落类型的具体改写策略。
- `references/citation-and-terms.md`：引用、术语、政策名称和保护词处理规则。
- `references/docx-workflow.md`：DOCX 写回、颜色标注和文档处理流程。
- `references/risk-review.md`：风险识别、批注标签和人工确认规则。
- `references/punctuation-and-style.md`：中文论文表达、标点和风格要求。
- `references/examples.md`：典型改写场景和处理示例。

</details>
