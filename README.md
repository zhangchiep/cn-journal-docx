# cn-journal-docx

中文学术论文与研究计划书多格式（`.md` / `.docx` / `.doc` / `.txt` / `.tex`）转**中文核心期刊规范 Word（`.docx`）**的开源 Agent Skill。

打通 **「旧稿无损换版 → Zotero 原生动态活引用 → 原生 OOXML 学术精排 → WPS/Word 静默导 PDF → WinRT 逐页视觉验收 → 期刊标准持续沉淀」** 全链路工作流。

> 首次使用请先阅读 **[操作文档（环境配置、Zotero MCP、CSL 样式与实战教程）](./操作文档.md)**。

---

## 核心特性

- **多格式分流 & 无损换刊**：支持 Markdown、Word（`.docx`/`.doc`）、纯文本与 LaTeX 输入；已有 `.docx` 换期刊版式时直接解包解析 XML，无损保留原稿三线表、插图、原生 OMML 数学公式、脚注与引文域，且**永远输出新文件，严禁覆盖原稿**。
- **转换前五项确认门禁**：生成脚本前先扫描源稿，一次性与作者确认目标期刊、缺失章节补齐策略、Zotero 活域模式、局部加粗/公式处理口径以及双盲审稿匿名脱敏（自动清空 `docProps/core.xml` 作者元数据）。
- **Zotero Word/WPS 原生动态活引用**：联动 Zotero MCP 自动按论文题目建立专属分录、全库对账并联网补齐缺失书目元数据、调用中文 CSL 试渲染校验，直接写入可在 Word / WPS 中点击 `Refresh` 联动的原生 `ZOTERO_PREF` / `ZOTERO_ITEM` / `ZOTERO_BIBL` 域代码。
- **原生 OOXML 学术级精排**：
  - 标准三线表（顶/底线 1.5 pt、栏目线 0.75 pt、无竖线、严控表宽 ≤ 版心、开启 `tblHeader` 跨页重复表头与 `cantSplit` 行内不断行）；
  - 原生 Word OMML 公式（数字与运算符正体防斜体、固定行距内行内分式自动线性化防上下裁切、独立编号公式居中 + 右对齐制表位）；
  - 中文双轨字体（宋体/黑体/仿宋 + Times New Roman）、原生多级自动编号（支持“引言不排序号”及章号联动）、圈码脚注每页重排（`decimalEnclosedCircle` + `eachPage`）。
- **自动化校验 + 逐页视觉验收闭环**：
  - `scripts/verify_and_export_wps.py` 自动校验全部 XML 合法性、域代码闭合、唯一引文数核对、脚注配对、零 Markdown/LaTeX 残留与正文无违规加粗，并调用本地 WPS / Word 静默导出 PDF；
  - `scripts/render_pdf_winrt.ps1` 基于 Windows 原生 WinRT（`Windows.Data.Pdf`，零第三方依赖）将 PDF 逐页渲染为 PNG，供多模态 Agent 逐页目检修复孤字换行、表格折行与尾页孤段。
- **可扩展期刊模板库与版本备份**：内置范文格式自动拆解工具 `scripts/inspect_docx_format.py`、期刊总台账与历史版本备份机制，方便个人与社区持续积累更多中文期刊标准。

---

## 当前内置期刊标准

| 序号 | 期刊名称 | 规范文件 | 配套 Zotero CSL ID | 核心版式速览 |
| :---: | :--- | :--- | :--- | :--- |
| 1 | **《金融研究》** | [journal_jinrongyanjiu.md](./references/journals/journal_jinrongyanjiu.md) | `https://zotero-chinese.com/styles/金融研究` | A4（版心 14.05 cm），无页眉页码；正标题黑体 20 pt、副标题仿宋 14 pt；三级自动编号 `一、`→`（一）`→`1. `；正文宋体 12 pt 固定 20 pt；圈码脚注每页重排；著者—出版年制，8 pt 参考文献带 `[n]` 悬挂缩进 |
| 2 | **《现代金融研究》** | [journal_xiandaijinrongyanjiu.md](./references/journals/journal_xiandaijinrongyanjiu.md) | `https://zotero-chinese.com/styles/现代金融研究` | A4（版心 14.66 cm），无页眉页码；首页单设 13 项作者信息页、第 2 页起匿名；**引言不排序号**，后接四级自动编号；正文宋体五号 10.5 pt、小五 9 pt 圈码脚注每页重排；序号与图表题空 1 字；9 pt 参考文献无序号悬挂缩进 |

> 欢迎通过 PR 贡献《经济研究》《管理世界》《中国工业经济》《财贸经济》《经济学（季刊）》等更多中文核心期刊规范！

---

## 目录结构

```text
cn-journal-docx/
├── SKILL.md                                         # Skill 主指令（7步标准工作流）
├── README.md                                        # 项目说明文档
├── 操作文档.md                                       # 环境配置、Zotero MCP、CSL 与使用手册
├── LICENSE                                          # MIT 开源协议
├── references/
│   ├── journals_index.md                            # 已入库期刊总台账与变更日志
│   ├── ooxml_zotero_omml.md                         # OOXML / Zotero 原生活域 / OMML 技术速查
│   ├── journals/
│   │   ├── journal_jinrongyanjiu.md                 # 《金融研究》格式规范
│   │   └── journal_xiandaijinrongyanjiu.md          # 《现代金融研究》格式规范
│   └── backups/                                     # 期刊规范历史版本基线备份
└── scripts/
    ├── inspect_docx_format.py                       # 范文 .docx 底层格式参数自动拆解脚本
    ├── verify_and_export_wps.py                     # OOXML/Zotero 校验 + WPS/Word 静默导 PDF
    └── render_pdf_winrt.ps1                         # Windows WinRT 零依赖 PDF 逐页转 PNG
```

---

## 安装方式

本仓库采用标准 Agent Skill 目录结构（根目录即包含 `SKILL.md`），兼容支持 Agent Skills 规范的主流 AI 编程/办公客户端（Antigravity、Claude Code、Codex、Cursor、OpenClaw 等）：

### 方式一：直接克隆到全局 Skills 目录（推荐）

```bash
# Antigravity / 通用 .agents 目录
git clone https://github.com/zhangchiep/cn-journal-docx.git ~/.agents/skills/cn-journal-docx

# Claude Code
git clone https://github.com/zhangchiep/cn-journal-docx.git ~/.claude/skills/cn-journal-docx
```

Windows PowerShell 示例：

```powershell
git clone https://github.com/zhangchiep/cn-journal-docx.git "$env:USERPROFILE\.agents\skills\cn-journal-docx"
```

### 方式二：使用 `skills` CLI 安装

```bash
npx skills add zhangchiep/cn-journal-docx
```

---

## 环境依赖

- **基础转换**：Python 3.9+（仅依赖标准库，零额外第三方包即可生成原生 OOXML `.docx`）
- **WPS / Word 静默导 PDF（Windows）**：本地已安装 WPS Office 或 Microsoft Word，且 Python 环境安装 `pywin32`（`pip install pywin32`）
- **逐页渲染 PNG（Windows）**：Windows 10/11 原生 PowerShell + WinRT（零额外依赖）
- **Zotero 动态活引用（可选，强烈推荐）**：本地运行 Zotero 7+、配置 Zotero MCP Server，并在 Zotero 中安装对应中文期刊 CSL 样式（可从 [zotero-chinese/styles](https://github.com/zotero-chinese/styles) 获取）

---

## 快速上手示例

安装完成后，在对话中直接提出需求即可触发本 Skill：

```text
请使用 cn-journal-docx 技能，把我的论文《xxx.docx》转换为《金融研究》投稿格式，
启用 Zotero 动态活引用，保留所有图表和公式，做好双盲审稿脱敏并逐页导出检查版式。
```

**拆解并沉淀新期刊模板示例**：

```text
我准备投稿《经济研究》，这是官方范文《sample.docx》和对应 CSL 链接。
请使用 cn-journal-docx 拆解范文底层格式参数，沉淀为新的期刊预设并留存备份，然后转换我的稿件。
```

---

## 模型适配说明

- **多模态大模型（如 Gemini / Claude / GPT-4o 等）**：可完整跑通全部 **7 步闭环**（含第 6 步逐页查看渲染 PNG 完成视觉纠偏）。
- **纯文本模型（如 DeepSeek-V3 / R1 API 等）**：可顺畅跑通 **第 1–5 步与第 7 步**（原稿解析、Zotero 建库与 CSL 校验、原生 OOXML 生成、结构校验与导 PDF、期刊标准沉淀）；第 6 步逐页看图验收可由作者在 WPS/Word 中直接翻阅导出的 PDF 替代，建议在参考文献较多时提示模型将文献映射表拆分为独立 JSON 文件以防长脚本截断。

---

## 贡献新期刊标准

1. 使用 `python scripts/inspect_docx_format.py --docx <范文.docx>` 自动提取目标期刊范文的页边距、样式、编号、表格与脚注参数；
2. 参照 `references/journals/journal_jinrongyanjiu.md` 的结构新建 `references/journals/journal_<期刊拼音>.md`（**注意去除个人未发表论文题目及敏感信息**）；
3. 在 `references/backups/` 留存带日期的基线备份，并在 `references/journals_index.md` 中登记总台账与变更日志；
4. 提交 Pull Request！

---

## License

[MIT License](./LICENSE)
