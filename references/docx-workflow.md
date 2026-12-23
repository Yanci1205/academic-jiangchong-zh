# DOCX 工作流

## 1. 检查原文

```powershell
python scripts/inspect_docx.py input.docx --output inspection.json
```

确认段落索引、文字颜色、红色目标、绿色引用、图片和标题位置。

## 2. 定义改写单元

修订清单必须包含 `units`，使字数验证针对局部范围，而不是整篇文档：

```json
{
  "units": [
    {
      "name": "第六部分-评价方法",
      "paragraph_indexes": [164, 165, 166],
      "paragraph_type": "method_or_evaluation",
      "minimum_ratio": 0.98,
      "maximum_ratio": 1.05
    }
  ],
  "paragraphs": []
}
```

不得为凑字数扩大修改范围。若因语义衔接需要调整同一小节的相邻段落，应将这些段落全部纳入同一 unit，并在 `paragraphs` 中登记实际修改。

## 3. 建立事实账本

```powershell
python scripts/build_fact_ledger.py input.docx --paragraphs 164-166 --output facts.json
```

脚本自动提取数字、图号和引号内名称。执行者必须补充 `must_preserve`：

```json
{
  "must_preserve": [
    "KMO检验法",
    "指标权重",
    "适用于变量间相关性检验"
  ],
  "allowed_added_numbers": [],
  "allowed_missing_numbers": []
}
```

事实账本是改写前置条件，不是交付后的补充检查。

## 4. 编写修订清单

```json
{
  "units": [
    {
      "name": "第三章-案例分析",
      "paragraph_indexes": [131, 132, 133, 136, 139],
      "paragraph_type": "case_or_entity",
      "minimum_ratio": 0.98,
      "maximum_ratio": 1.05
    }
  ],
  "paragraphs": [
    {
      "index": 131,
      "segments": [
        {"text": "保留文字", "color": "black"},
        {"text": "实际改写文字", "color": "blue"},
        {"text": "受保护引文", "color": "preserve"}
      ],
      "requires_comment": true,
      "comment": {
        "label": "高风险复查",
        "text": "固定术语与事实链较密集，建议结合下一轮查重结果复核。",
        "anchor_text": "实际改写文字"
      }
    }
  ]
}
```

`preserve` 文字必须与原文一致。禁止将未实质改写的红字直接转蓝。

仅将必要微调的最小片段单列为 segment，例如：

```json
{"text":"该村落","color":"purple","context_reason":"指代衔接","before":"其"}
```

按[黑字牵动条件](boundaries.md)选用“句法不可拆分”“修复语病”“指代衔接”“标点调整”。保留原片段 before，未改文字另列。统一标蓝时改用 blue 并保留两个记录字段。涉及相邻段落时也要列入 paragraphs 和所属单元。本地验证报告 context_changes 保留明细，默认不逐条展示，不计为错误。脚本检查原片段、原因类别和写回位置及颜色，是否确有必要仍须结合原文复核。

风险项必须提供 `comment`，标签仅限“建议保留”“高风险复查”“可继续降重”“需人工确认”。`anchor_text` 应是段落内最小相关文字；省略时才锚定该次新写入的全部文字。不得以整段通用批注代替精确锚点。

修订清单还必须登记模型语义复查结果：

```json
{
  "semantic_review": {
    "completed": true,
    "passed": true,
    "issues": []
  }
}
```

## 5. 写回

```powershell
python scripts/apply_revisions.py input.docx revisions.json output.docx
```

始终另存新版本，不覆盖源文件。未登记段落、图片、图题、表格、页眉页脚和标题保持不动。

写回脚本会同时生成 `output.comments.json` 批注清单。禁止使用不支持批注的旁路脚本；自定义写回流程也必须复用同样的批注校验并输出清单。

## 6. 重复扫描

```powershell
python scripts/detect_repeated_spans.py output.docx source.docx --min-length 7 --protected protected.json --output overlaps.json
```

保护项保留；普通表达继续改写；句群同构时按所选改写强度复核；继续处理会破坏事实时标记人工确认。

## 7. 强制验证

```powershell
python scripts/validate_output.py input.docx output.docx `
  --revisions revisions.json `
  --facts facts.json `
  --protected protected.json `
  --minimum-character-ratio 0.98 `
  --maximum-character-ratio 1.05 `
  --report validation.json
```

默认篇幅偏差仅提醒复核。用户明确要求严格控制比例时，在验证命令加 `--strict-character-budget`。验证失败时不得交付，也不得降低阈值。应自动返回改写循环，继续修改目标单元，直到事实、颜色和降重效果通过复核，并满足用户明确的硬性要求；只有事实边界需要用户判断、缺少必要材料或权限时才暂停。

另可单独检查批注结构：

```powershell
python scripts/validate_comments.py output.docx --revisions revisions.json --report comments-validation.json
```

验证包括 `comments.xml`、关系文件、内容类型声明、批注起止锚点、引用、数量与四类标签；预期批注数大于零而实际为零时直接失败。

## 8. 页面验证

使用文档处理流程渲染 DOCX 并检查页面。如果缺少 LibreOffice 等渲染环境，只能报告结构验证结果，不能声称页面验证通过。
