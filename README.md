# academic-de-aigc

面向中文学术论文、开题报告与硕博学位论文的**无损降 AI（AIGC）改写与严格 OOXML 校验 Skill**（兼容 Antigravity、Claude Code、Codex、Cursor 等支持 `SKILL.md` 规范的 AI 编程/写作代理）。

## 核心特性

1. **双层无损降 AI 改写策略**
   - **结构层降模**：清除伞状总起句、元话语路标、相邻编号条目克隆骨架与高危表面机械句式。
   - **词汇与虚词层稀释**：通过受控的双字连词替换、自然虚词补入与不改变限定强度的平实表达，打破大模型高频紧凑搭配，同时严守 13 条语义红线、拒绝制造语病。
   - **多轮迭代保护**：支持锁定上一轮已过检的绿段，仅对残余标红段定点深化。

2. **零第三方依赖的严格 `.docx` 验收脚本（`scripts/verify_academic_docx.mjs`）**
   - 仅依赖 Node.js（18+）内置模块（`fs` / `path` / `zlib` / `crypto`），无需安装 `python-docx` 或任何 npm 包。
   - **全包级防护**：严格 XML 1.0 良构性校验（覆盖 ZIP 内全部 `.xml` / `.rels`）+ ZIP 路径穿越防护 + 除 `word/document.xml` 外全部部件 SHA-256 逐字节比对。
   - **白名单与中英文 Word 样式自动锁**：自带 `--list-paras` 列段与 `--allow-paras` 白名单模式；自动解析 `word/styles.xml`，精准保护中英文 Word 标题、目录、题注、表格整块（含表宽/网格/单元格样式）、页面版式 `<w:sectPr>`、参考文献列表，以及改写段内的 `<w:pPr>` 与书签 ID。
   - **学术保真确定性阻断**：
     - 数值连带**比较符、负号、科学计数法与物理化学单位**整体比对（拦住 `25 ℃→65 ℃`、`10 mg→10 kg`、`−20 ℃→20 ℃`、`>0.05→<0.05`）；
     - 逐段引文编号多重集、顺序及**所在句重合度**校验（阻断 `[2]→[3]`、跨段挪动及同段错挂），并对**句内跨逗号滑移**给出 `REVIEW CIT_CLAUSE_ANCHOR` 精确片段提示；
     - 逐段斜体术语计数与斜体属性校验（拦住去斜体或整处删除）；
     - 逐段上下标计数与精确方向校验（拦住退化正体、缺失及 `sub`↔`sup` 互翻）。
   - **支持复杂段落真正重构**：不同于锁死每个 `<w:r>` 节点位置的保守脚本，本工具允许在授权段落内干净重建 `<w:r>`，从而支持对包含拉丁学名、基因斜体与上下标的段落进行大幅句序重组，同时仍严格保真。

## 目录结构

```text
academic-de-aigc/
├── LICENSE
├── README.md
├── SKILL.md                          # 主工作流与触发指令
├── references/
│   ├── rewrite-patterns.md           # 结构降模、无损稀释对照表与 13 条语义避坑红线
│   └── docx-ooxml-guide.md           # .docx OOXML 无损编辑、打包与验收指南
└── scripts/
    ├── verify_academic_docx.mjs      # 零依赖严格校验脚本
    └── test_verifier.mjs             # 自包含 22 项对抗与回归测试套件
```

## 安装方法

将整个 `academic-de-aigc` 目录复制到你所用工具的全局或项目技能目录中即可自动发现：

- **Antigravity / Gemini**：`~/.gemini/config/skills/academic-de-aigc/`
- **Codex**：`~/.codex/skills/academic-de-aigc/`
- **Claude Code**：`~/.claude/skills/academic-de-aigc/`
- **项目级共享（通用）**：`<你的项目>/.agents/skills/academic-de-aigc/`

## 校验脚本命令行用法

```bash
# 1. 列出文档段落索引与自动保护状态
node scripts/verify_academic_docx.mjs --list-paras paper.docx

# 2. 白名单模式严格比对原稿与改稿
node scripts/verify_academic_docx.mjs \
  --orig paper.docx \
  --new  paper_revised.docx \
  --allow-paras 10,12-15,20

# 3. 运行内置 22 项对抗自测（使用系统临时目录，测完自动清理）
node scripts/test_verifier.mjs
```

## 边界说明

- 不同 AIGC 检测平台（PaperMomo、知网、维普、格子达等）底层模型与阈值不同，实际降幅请以目标平台复测结果为准。
- 校验脚本可确定性拦截封装、结构、数据/单位、引文、斜体与上下标错误，但无法替代人工对细微限定强度偏移、作者年份引用归属以及 Word 实际分页排版的最终核查。

## License

MIT License. See [LICENSE](./LICENSE).
