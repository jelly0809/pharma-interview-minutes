# 药企访谈纪要 Skill

把药企、医药行业、KOL 专家和内部管理层访谈整理成一份 Word 文档：

- 前半部分是访谈纪要。
- 后半部分是整理后逐字稿，从新页开始。
- 纪要采用“大话题 → 分支结论 → 分点事实”的结构。
- 支持专家原有 `1/2/3/4/5` 结构和多层级分类。
- 标题必须直接表达结论，不能只放主题词。
- 自动生成符合指定版式的 DOCX。

## 适用场景

- 药企管理层、市场、医学、商业化和渠道团队访谈。
- KOL、医院、渠道商和患者组织访谈。
- 管线、商业化、DTP、双通道、下沉市场和患者项目调研。
- 已有 ASR 或人工逐字稿的访谈整理。
- 需要同时保留正式纪要和逐字稿的 Word 交付。

## 不适用

- 只需要简单行动项的内部例会。
- 只需要纯录音转写的任务。
- 没有原始材料的自由生成。
- 把参考纪要中的事实和判断直接复制到新访谈。

## 核心规则

1. 先按时间和语义划分大话题。
2. 专家给出分点、分类或层级时，保留原顺序、数量和结构。
3. 一个独立点对应一个 bullet point。
4. 所有加粗标题写成结论式动态标题。
5. 标题要能说明具体主体、动作或机制、结果或判断。
6. 保留事实、数字、条件、例子、反例、风险和分歧。
7. 不按字数机械切段。
8. 不写“受访者称”“专家表示”“项目组认为”等角色归因。
9. 不写“待核实”“待确认”等交付提示。
10. 专名优先查官方公众号、新闻稿或官网；查不到时保留 ASR 写法。
11. 参考优秀纪要学习结构和 insight，不复制事实与原句。
12. 最终必须检查 Word 的字体、字号、加粗、颜色、行距、页脚、页码和分页。

## 文件结构

```text
pharma-interview-minutes/
├── SKILL.md
├── README.md
├── LICENSE
├── requirements.txt
├── agents/
│   └── openai.yaml
├── assets/
│   └── 会议纪要模板.docx
├── references/
│   ├── content-schema.md
│   ├── generation-prompt.md
│   ├── quality-gates.md
│   ├── runtime-playbook.md
│   ├── style-and-language.md
│   ├── verification.md
│   └── word-format.md
└── scripts/
    ├── build_memo_docx.py
    ├── docx_memo_audit.py
    ├── render_docx_word.ps1
    └── render_docx_windows.py
```

## 安装

将仓库克隆到 Codex 支持的 Skills 目录：

```bash
git clone https://github.com/jelly0809/pharma-interview-minutes.git
```

安装 Python 依赖：

```bash
python -m pip install -r requirements.txt
```

## 调用示例

```text
使用 $pharma-interview-minutes 整理这份药企访谈逐字稿。
先核对专名，按大话题和专家原有分点组织。
每个标题写出一句话结论，每个独立点单独列 bullet。
最终输出 Word：前半是访谈纪要，后半是整理后逐字稿。
```

## 生成流程

1. 清点音频、逐字稿、笔记、PPT、模板和参考纪要。
2. 修正专名，不能公开核实时保留 ASR 名称。
3. 建立话题地图和标题树。
4. 整理逐字稿，删除口语赘词但不删除实质信息。
5. 生成结构化 JSON。
6. 运行 `build_memo_docx.py` 生成 Word。
7. 运行 `docx_memo_audit.py` 检查结构和禁用表达。
8. 渲染 Word 为 PDF/PNG，逐页检查版式。

## 生成 Word

```bash
python scripts/build_memo_docx.py \
  --content "content.json" \
  --output "访谈纪要.docx"
```

内容 JSON 格式见 [references/content-schema.md](references/content-schema.md)。

## 审查 Word

```bash
python scripts/docx_memo_audit.py \
  --docx "访谈纪要.docx" \
  --source "source.docx"
```

审查结果中：

- `issues` 表示硬性检查失败。
- `warnings` 表示需要人工判断的线索。
- `pass: true` 只表示已启用的机器检查通过。

## 渲染检查

Windows + Microsoft Word：

```powershell
.\scripts\render_docx_word.ps1 `
  -Docx "访谈纪要.docx" `
  -OutputDir "rendered"
```

也可以使用 [references/runtime-playbook.md](references/runtime-playbook.md) 中的 LibreOffice 方案。

## Word 模板

默认模板来自用户提供的访谈纪要样板。公开发布的模板已经移除真实访谈正文、人名、项目事实和逐字稿，只保留：

- A4 页面设置。
- 两个蓝色分区标题。
- 华文楷体 10.5 磅正文。
- 结论式标题和加点层级。
- 1.25 倍纪要行距。
- 1.32 倍逐字稿行距。
- 页脚和 PAGE 页码字段。

如果你计划公开发布该模板，请自行确认是否有权再分发其中可能属于第三方的品牌页脚或标识。

## 发布前检查

- 更新 `agents/openai.yaml` 中的展示信息。
- 运行 Skill frontmatter 校验。
- 用一份无敏感信息的样例生成 DOCX。
- 运行审查脚本。
- 用 Word 渲染并逐页检查。
- 确认 `assets/`、`references/` 和示例中不含真实访谈内容或秘密。

## License

MIT License，详见 [LICENSE](LICENSE)。
