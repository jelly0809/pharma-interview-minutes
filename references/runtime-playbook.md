# 运行手册

## 依赖

- Python 3.10+。
- `python-docx>=1.1.2,<2`。
- 生成 Word：仅需 `python-docx`。
- PDF/PNG 检查：Microsoft Word 或 LibreOffice，以及 Poppler 的 `pdftoppm`。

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

审查不证明语义完整或页面正确。

## 使用 Microsoft Word 渲染

Windows 安装 Microsoft Word 时，执行：

```powershell
.\scripts\render_docx_word.ps1 `
  -Docx "访谈纪要.docx" `
  -OutputDir "rendered"
```

脚本会：

1. 用 Word 导出 PDF。
2. 用 `pdftoppm` 生成逐页 PNG。
3. 输出 PDF 和页面图片路径。

脚本要求 `pdftoppm` 可执行。Codex 运行环境可使用 bundled runtime；普通 Windows 环境可从 Poppler 安装。

## 使用 LibreOffice 渲染

跨平台环境可执行：

```bash
python scripts/render_docx_windows.py \
  --docx "访谈纪要.docx" \
  --output-dir "rendered"
```

需要 LibreOffice 和 Poppler。可通过 `--soffice`、`--pdftoppm` 或环境变量指定路径。

## 中文路径

- 使用 UTF-8 读写 JSON。
- 文件路径使用引号。
- 若 Windows 编码异常，设置 `PYTHONUTF8=1`。
- Word COM 脚本先复制到独立的 ASCII 临时文件，再导出 PDF，避免中文路径造成编码问题。

## 失败处理

- Word 被占用时，关闭已打开的目标文件后重试。
- PAGE 字段显示旧页码时，打开 Word 更新域，保存后重新导出。
- 字体缺失时，安装华文楷体或使用可用楷体兼容字体，并在交付消息中说明。
- `pdftoppm` 缺失时，保留 PDF 并说明未完成逐页 PNG 检查。
- 渲染失败不能视为视觉检查通过。
