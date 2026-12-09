# 运行手册

## 依赖

- Python 3.10+。
- `python-docx>=1.1.2,<2`。
- Microsoft Word 或 WPS，用于人工查看最终 DOCX。

安装：

```bash
python -m pip install -r requirements.txt
```

## 生成 Word

```bash
python scripts/build_memo_docx.py \
  --content "content.json" \
  --output "访谈纪要.docx"
```

指定自定义模板：

```bash
python scripts/build_memo_docx.py \
  --content "content.json" \
  --template "模板.docx" \
  --output "访谈纪要.docx"
```

输出必须是 `.docx`。

## 审查 Word

```bash
python scripts/docx_memo_audit.py \
  --docx "访谈纪要.docx" \
  --source "source.docx"
```

追加关键术语检查：

```bash
python scripts/docx_memo_audit.py \
  --docx "访谈纪要.docx" \
  --source "source.docx" \
  --required-term "阿斯利康E学同行"
```

审查脚本检查：

- A4 页面和参考页边距。
- 两个分区标题、顺序和逐字稿分页。
- 标题字体、字号、颜色和加粗。
- 禁止的角色归因与交付提示。
- 旧稿或来源稿中数字、英文词元的丢失。
- 标题过短和 bullet 缺少加粗引导语等线索。

审查不证明语义完整或版式正确。

## 最终检查

1. 运行审查脚本。
2. 在 Word 或 WPS 中打开最终 DOCX。
3. 检查分页、页脚、页码、字体、行距和标题层级。
4. 关闭文件后交付。

不要导出或保存 PDF。PDF 不是本 Skill 的交付格式。

## 中文路径

- 使用 UTF-8 读写 JSON。
- 文件路径使用引号。
- 若 Windows 编码异常，设置 `PYTHONUTF8=1`。

## 失败处理

- Word 被占用时，关闭已打开的目标文件后重试。
- PAGE 字段显示旧页码时，在 Word 中更新域并保存。
- 字体缺失时，安装华文楷体或使用可用楷体兼容字体，并在交付消息中说明。
