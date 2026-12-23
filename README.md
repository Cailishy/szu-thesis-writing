# SZU Graduate Thesis & Defense PPT Skill (`szu-thesis-writing`)

面向**深圳大学（Shenzhen University）研究生学位论文（`.docx`）**与**答辩 PPT（`.pptx`）**的端到端 AI Agent Skill。

基于数据驱动的 OOXML 构建流水线，实现从开题报告、已发表论文/专利与真实实验数据出发，自动生成**原生 Word OMML 公式、GB/T 7714-2015 顺序引文、混合矢量+透明图标学术配图、原生 PowerPoint 上浮动画**，并通过 Word / PowerPoint COM 自动化导出 PDF 逐页视觉核验。

---

## 核心特性

- **论文与答辩双轨同步**：覆盖硕士/博士学位论文（`.docx`）与 15–18 页答辩演示文稿（`.pptx`），核心叙事、符号体系、真实数据与概念框架图双向一致。
- **内置脱敏标准模板**：
  - [szu-thesis-template.docx](./assets/templates/szu-thesis-template.docx)：深圳大学研究生学位论文空白模板（23 页、零空白页、样式/页眉/分节符完整、自动目录校验通过）。
  - [szu-defense-template.pptx](./assets/templates/szu-defense-template.pptx)：深圳大学单校徽极简答辩 PPT 模板（5 页：对齐封面、5 章目录、方法与 PMS 架构页、指标优先三线实验表页、致谢页，含原生“上浮”动画）。
- **零原始 LaTeX 残留**：
  - `.docx` 全部行内符号、独立公式与主要符号表均采用 Word 原生 OMML（`Cambria Math`）。
  - `.pptx` 行内公式采用 `Cambria Math` + 原生上下标，独立公式采用高 DPI 纯黑透明 PNG。
- **GB/T 7714-2015 自动化引文审计**：附带 [audit_docx_cites.js](./scripts/audit_docx_cites.js) 自动检查首次出现顺序编号、悬空引用与格式规范。
- **反“AI 味”学术极简视觉规范**：统一深大深蓝（`#083C88`）单色克制体系、拒绝花哨色块与冗余副标题、表格“先按指标分组、再列数据集”、结构化原生 PowerPoint“上浮（Float In）”动画。
- **全流程自动化质检脚本**：内置打包、Word 自动更新目录并导出 PDF、PowerPoint 动画校验与 PDF 导出、WinRT 高清 PDF 转 PNG 逐页视觉核查脚本。

---

## 目录结构

```text
szu-thesis-writing/
├── SKILL.md                              # 核心工作流与规范说明（Agent Skills 标准入口）
├── assets/
│   └── templates/
│       ├── szu-thesis-template.docx      # 深圳大学学位论文脱敏模板
│       └── szu-defense-template.pptx     # 深圳大学答辩 PPT 脱敏模板（5 页示范）
├── references/
│   ├── ooxml-and-omml.md                 # Word OOXML 结构、分节符避坑与 OMML 数学指南
│   ├── citations-gbt7714.md              # GB/T 7714-2015 顺序编码引文规范
│   ├── defense-pptx-guide.md             # 答辩 PPT 提炼原则、视觉规范与动画设计指南
│   └── visual-and-qa-checklist.md        # 学术配图与视觉核查清单
└── scripts/
    ├── omml_helpers.js                   # Word 原生 OMML 公式构造器
    ├── audit_docx_cites.js               # 论文引文顺序与完整性审计脚本
    ├── pack_docx.ps1                     # OOXML (.docx / .pptx) 标准打包脚本
    ├── update_toc_and_export.ps1         # Word COM 更新目录/域并导出 PDF
    ├── pptx_anim_helper.js               # PowerPoint 原生“上浮”动画 XML 生成器
    ├── verify_pptx_anim.ps1              # PowerPoint COM 完整性与动画校验脚本
    ├── export_pptx_pdf.ps1               # PowerPoint COM 导出 PDF 脚本
    └── render_pdf_pages.ps1              # Windows WinRT 高清 PDF 转 PNG 渲染脚本
```

---

## 安装与使用

### 方式一：使用 `skills` CLI 一键安装（推荐）

支持 Antigravity、Claude Code、Codex、Cursor、Gemini CLI 等兼容 `SKILL.md` 规范的 AI Agent：

```bash
npx skills add Cailishy/szu-thesis-writing
```

### 方式二：手动克隆到全局 Skills 目录

- **Antigravity**：克隆至 `~/.gemini/config/skills/szu-thesis-writing`
- **Claude Code**：克隆至 `~/.claude/skills/szu-thesis-writing`
- **Cursor**：克隆至 `~/.cursor/skills/szu-thesis-writing`

```bash
git clone https://github.com/Cailishy/szu-thesis-writing.git ~/.gemini/config/skills/szu-thesis-writing
```

---

## 环境要求

- **基础运行**：Node.js 18+（生成 OOXML / OMML / 动画 XML 与引文审计）
- **自动化目录更新与 PDF 视觉核验**：Windows + Microsoft Office（Word / PowerPoint COM）+ PowerShell 5.1

---

## License

MIT License
