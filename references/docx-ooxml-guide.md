# `.docx`（OOXML）原格式无损改写与验收指南

处理学术 `.docx` 时，禁止抽取纯文本后重新生成 Word（会丢失样式、页眉页脚、目录域、图表编号、书签、斜体、上下标和批注）。必须基于原始 `.docx` 副本，在 OOXML 层级定点替换目标段落。

---

## 一、标准编辑流程

1. **列段定位**：先对原稿运行 `--list-paras`，获取每个段落的 0 起始索引与自动保护状态（脚本会同步解析 `word/styles.xml`，自动识别中英文 Word 标题、目录、题注、表格与参考文献）：
   ```bash
   node scripts/verify_academic_docx.mjs --list-paras "原稿.docx"
   ```
2. **安全解压副本**：将原 `.docx` 解压至临时目录（如 `scratch/docx_orig/`），并完整复制一份作为工作目录（`scratch/docx_work/`）。**除 `word/document.xml` 外，不要修改包内任何其他文件**（`verify_academic_docx.mjs` 会对其余全部文件做 SHA-256 逐字节比对）。
3. **定点替换授权段落**：仅改写授权列表内的普通正文 `<w:p>`，并且必须原样保留：
   - `<w:p ...>` 起始标签与完整的 `<w:pPr>...</w:pPr>`（缩进、行距、对齐、样式）；
   - 原段落内所有 `<w:bookmarkStart .../>` 与 `<w:bookmarkEnd .../>`（保护目录跳转与交叉引用）；
   - 从原段落提取普通正文的 `<w:rPr>` 作为 `baseRPr`（保持原有中英文字体与字号）。
4. **允许干净重建 `<w:r>` 以支持句式重构**：与锁死每个 `<w:r>` 节点位置的保守脚本不同，本工作流允许在授权段落内干净重建 `<w:r>` 序列，以便对包含斜体术语、上下标和 Word 分片 `<w:r>` 的复杂学术段落执行真正有效的句序重组和松散拆词。推荐使用轻量内联标记渲染标准 `<w:r>`：
   - `{i:in situ}` → 在 `baseRPr` 合法 schema 位置插入 `<w:i/>`；
   - `{sup:[1]}` / `{sup:2}` / `{sup:*}` → 插入 `<w:vertAlign w:val="superscript"/>`；
   - `{sub:2}` / `{sub:max}` / `{sub:0}` → 插入 `<w:vertAlign w:val="subscript"/>`；
   - 文本首尾含空格或连续空格时，`<w:t>` 须带 `xml:space="preserve"`；XML 特殊字符 `& < >` 须转义。
5. **高亮版 vs 干净提交版**：
   - 提交检测或终稿交付默认生成**零高亮干净版**（0 `<w:highlight>`）。
   - 仅在用户要求审阅修改痕迹时，另存一份在改写 `<w:rPr>` 中添加 `<w:highlight w:val="yellow"/>` 的对照版（校验时传 `--allow-highlight`）。

---

## 二、安全打包 `.docx`

打包 `.docx`（标准 ZIP）时必须保证：
1. ZIP 根目录直接包含 `[Content_Types].xml`、`_rels/`、`word/`，**不能多套一层外层文件夹**；
2. ZIP 内路径统一使用正斜杠 `/`（禁止 Windows 反斜杠 `\`），且不能有重复条目。

Windows PowerShell 标准打包片段：

```powershell
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
if (Test-Path $outDocx) { Remove-Item $outDocx -Force }
$zip = [System.IO.Compression.ZipFile]::Open($outDocx, 'Create')
$root = (Resolve-Path $srcDir).Path.TrimEnd('\')
Get-ChildItem -Path $root -Recurse -File | ForEach-Object {
  $rel = $_.FullName.Substring($root.Length + 1).Replace('\', '/')
  [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $_.FullName, $rel, [System.IO.Compression.CompressionLevel]::Optimal) | Out-Null
}
$zip.Dispose()
```

---

## 三、严格自动验收与人工复核

打包后必须运行严格白名单校验（仅放行授权修改的段落索引，支持逗号与区间写法）：

```bash
node scripts/verify_academic_docx.mjs \
  --orig "原稿.docx" \
  --new  "原稿_降AI终稿版.docx" \
  --allow-paras 10,12-15,20
```

常用附加选项：
- `--protect-paras 18,22`：额外锁死上一轮已判绿通过的段落；
- `--allow-num-reorder`：同段内数值与单位多重集完全一致、仅因句序调整重排时放行；
- `--allow-cit-move`：已人工确认同段引文重排无误时放行；
- `--allow-highlight`：校验黄色高亮审阅版时放行 `<w:highlight>`。

**自动校验边界与交付前必查**：
- 脚本可确定性拦截：ZIP/XML 损坏、非正文部件变动、越界修改、表格（含表宽/网格）改动、中英文标题/目录/题注/参考文献改动、`<w:pPr>` 与书签丢失、引文错号/跨段挪动/同段错挂、数值与负号/比较符/单位篡改、斜体删除或去斜体、上下标丢失或方向互翻。
- 脚本无法替代、须在交付前人工确认：细微语义与限定强度偏移、作者年份引用绑定，以及用 Word 或兼容渲染器打开检查修改页的换行、分页、目录和图表位置。

## 四、文件命名原则

- 绝不覆盖原稿或上一轮有效版本；多轮复测按序号递增（如 `原文件名_降AI终稿版.docx`、`原文件名_降AI终稿版2.docx`），同时避免 Word 已打开旧文件引发写入锁冲突。
