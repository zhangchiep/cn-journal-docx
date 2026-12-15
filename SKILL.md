---
name: cn-journal-docx
description: >-
  中文学术论文与研究计划书多格式（Markdown/.docx/.doc/.txt/.tex）转期刊规范 Word（.docx）可复用工作流。内置《金融研究》完整版式与引文标准，支持通过总台账与备份机制持续积累其他中文期刊范文模板；转换前强制确认目标期刊标准、缺失章节补齐、匿名脱敏及引文/公式口径；生成原生 OOXML 文档（含三线表、插图、原生 OMML 公式、每页重置圈码脚注与 Zotero Word/WPS 动态活引用域），并通过本地 WPS/Word 导出 PDF 与 WinRT 转图完成逐页视觉验收。当用户要求把论文或研究计划转为中文期刊格式 Word、旧 Word 换期刊版式、TXT/MD 排学术格式、写入 Zotero 活引用，或拆解/保存新期刊 Word 模板时激活本技能。
---

# 中文期刊规范 Word 转换与 Zotero 活引用工作流

## 一、输入文件分流与安全红线

- **安全红线**：**永远输出新 `.docx` 文件**（如 `<原名>_<期刊名>版.docx`），严禁覆盖用户原稿。
- **按源格式分流解析**：
  - **`.md` / `.tex`**：直接解析标题层级、正文、脚注、表格、图片路径、公式与引文；
  - **已有 `.docx`（换格式/重排）**：解包解析原 XML，**完整保留**图片（`word/media/*`）、表格内容、已有原生 OMML 公式、脚注与已有 Zotero 域（仅替换 `ZOTERO_PREF` 与样式，严禁抽纯文本重写导致丢图丢表丢域）；同时检测并剥离原稿手工编号（防出现 `一、一、`）、多余空行及 MathType/图片公式（提前告知用户确认处理方式）；
  - **旧版 `.doc`**：先用本地 WPS/Word COM 静默另存为临时 `.docx`，再按 `.docx` 流程处理；
  - **`.txt`**：先自动切分推测标题层级、段落、引文、疑似公式与文末参考文献表，将解析出的大纲与边界点一并放入第二步请用户确认后再转换。

## 二、强制转换前确认门禁（动手生成前必须先问用户）

快速扫描源文件结构后，一次性向用户确认以下五项，**未确认前不得直接写生成脚本**：

1. **目标期刊与格式标准**：
   - 先读取 [journals_index.md](./references/journals_index.md)，向用户列出**当前已积累的全部期刊格式预设**（首批内置 [《金融研究》](./references/journals/journal_jinrongyanjiu.md)）；
   - 若用户投向**新期刊/高校模板**（如《经济研究》《管理世界》《中国工业经济》等），请用户提供范文 `.docx` 或格式要求，运行 [inspect_docx_format.py](./scripts/inspect_docx_format.py) 拆解参数并按“第七步：新增/修订期刊标准的积累与备份”沉淀留档后再转换。
2. **章节完整性（是否补齐缺失章节）**：
   - 对照目标期刊完整结构（正/副标题、中文摘要、关键词、JEL 分类号、正文各章、参考文献、英文标题、Abstract、Keywords），**明确列出源文件当前缺失的部分**；
   - 询问用户选择：**“仅按现有内容原样转换（不补齐）”**，还是**“先补齐指定缺失章节后再转换”**。
3. **参考文献与 Zotero 引文模式**：
   - 默认推荐 **Zotero Word/WPS 原生动态活引用域**（按下方第三步默认路径 A 归集至 `文献引用/<项目题目>` 分录），或按需选纯静态文本；若旧 `.docx` 已有 Zotero 域，询问是否原样继承并仅切换 CSL 样式。
4. **正文与公式细节口径**：
   - 正文段落局部加粗（Markdown `**...**`）是否统一去粗（保留期刊明确要求加粗的区域，如英文标题/Abstract、关键词标签）；
   - 哪些公式保留为独立编号公式，其余行内符号统一转为原生 OMML；若旧 `.docx` 含 MathType OLE 或图片公式，确认重绘原生 OMML 还是原样保留。
5. **是否需要匿名审稿脱敏**：
   - 双盲审稿送审稿须确认是否隐去正文作者姓名/单位/基金致谢，并清空 `docProps/core.xml` 中的 `dc:creator`。

## 三、Zotero 项目分录建库与元数据清洗（默认路径 A）

若启用 Zotero 动态域引用，默认执行 **路径 A（自动归集到 `文献引用/<项目题目>` 分录）**：

1. **按项目题目创建/定位分录**：先检索 Zotero 顶级目录 **`文献引用`**（通过 `zotero_search_collections(query="文献引用")` 按名定位；若尚未建立该顶级目录可先调用 `zotero_create_collection(name="文献引用")` 创建），若其下尚未建立当前项目子集合，调用 `zotero_create_collection(name="<项目题目>", parent_collection="<文献引用Key>")` 创建专属分录。
2. **全库对账与分流处理**：逐条核对正文引文与 Zotero 现有文库：
   - **Zotero 原先已有的文献**：收集全部 `item_key`，通过增量接口 `zotero_set_item_collections(item_keys=[...], add_to=[<分录Key>])` **批量挂入该分录**（严禁覆盖原有所属目录，保留原有分类不变）；若条目缺卷/期/页码/语种或工作论文类型错误，先核实修正；
   - **Zotero 中没有的文献**：联网检索核实准确书目（英文查 Crossref/DOI/NBER/BIS，中文查期刊官网/知网/出版社 ISBN，**严禁编造**；查无确切信息者标明待核实并询问用户），核验后用 `zotero_add_item(..., collections=[<分录Key>])` 补录至该分录；
   - *备选路径*（仅当用户主动要求时切换）：路径 B（不改 Zotero 库，以文档内嵌 `itemData` 写入活域）或路径 C（暂停待用户用浏览器 Zotero 插件批量抓取 PDF 完毕后再继续）。
3. **整分录 CSL 预渲染校验**：对建好的 `文献引用/<项目题目>` 分录调用 `zotero_export_bibliography(collection_key=<分录Key>, style=<目标期刊完整CSL_ID>)` 试渲染全表（中文第三方 CSL 须传完整 URL ID，如 `https://zotero-chinese.com/styles/金融研究`；中文条目设 `language="zh"`/`"zh-CN"`，英文设 `"en"`，工作论文设 `report` + `institution`/`reportType`/`reportNumber`），并对齐正文叙述式作者名（第一作者）、连接词（`and`/`和`）及同作者同年多篇（`2020a, 2020b`）。

## 四、原生 OOXML 生成 `.docx`

将生成逻辑写入独立 `.py` 文件执行（避免 Windows PowerShell 内联 `python -c` 引号转义问题），直接构建合法 OOXML 包。完整 XML/JSON 模板与参数速查见 [ooxml_zotero_omml.md](./references/ooxml_zotero_omml.md)，核心避坑铁律如下：

- **Zotero 活域**：`docProps/custom.xml` 按 ≤180–200 字符切分 `ZOTERO_PREF_1/2...`（绕开 255 字符上限）；双语 CSL 省略 `<style>` 上的 `locale`；叙述式引注作者留在域外、仅把 `（年份）` 放入域内并设 `"suppress-author": true`；在 `styles.xml` 中定义标准 `Bibliography` 样式（固定行距、统一悬挂缩进与同位制表位、`<w:keepLines/>`），确保用户点击 Zotero Refresh 后版式不变形。
- **原生 OMML 公式**：固定行距正文中的行内分式须用线性形式 `<m:type m:val="lin"/>` 防裁切；独立公式段用 `atLeast 24 pt` 堆叠分式 + 居中/右对齐制表位排 `(n)`；`settings.xml` 保留 `<m:mathFont m:val="Cambria Math"/>` 支撑排版引擎，可见符号设 `Times New Roman` 12 pt（`∈` 等扩展符号回退 `Cambria Math`）；变量斜体，文字下标/大写希腊字母（`sys`/`lease`/`Δ`）用 `<m:nor/>`，**数字与运算符（`0`/`1`/`=`/`+`/`−`/`<`/`>`/`∈`）必须用 `<m:rPr><m:sty m:val="p"/></m:rPr>`**（既保正体又保标准数学间距）。
- **三线表与插图**：顶/底线 1.5 pt（`sz=12`）、栏目线 0.75 pt（`sz=6`）、无竖线与内部横线，表宽严控 ≤ 版心宽，开启 `<w:tblHeader/>`（跨页重复表头）与 `<w:cantSplit/>`（行内不断行）；表题在表上、图题在图下且与表/图通过 `keepNext` 绑定防分离；图片嵌入居中、等比缩放 ≤ 版心宽。
- **中文版式与脚注**：全样式显式绑定双轨字体（`ascii`/`hAnsi`=`Times New Roman` + `eastAsia`=`宋体/仿宋/黑体`）；清理手工编号、多余中英空格与去粗后的句号后空格，交由 `<w:autoSpaceDE/>`/`<w:autoSpaceDN/>` 微调；`numbering.xml` 严守 XSD 顺序（`<w:lvlRestart>` 位于 `<w:pStyle>` 之前），中文一二级编号设 `<w:suff w:val="nothing"/>`；脚注圈码每页重置（`decimalEnclosedCircle` + `eachPage`）同时写入 `sectPr` 与 `settings.xml`，并给 `FootnoteText` 加 `<w:keepLines/>`。

## 五、结构校验与 WPS/Word 静默导出 PDF

运行 [verify_and_export_wps.py](./scripts/verify_and_export_wps.py)：
```powershell
python "<SKILL_DIR>/scripts/verify_and_export_wps.py" --docx "<输出.docx路径>" --pdf "<临时preview.pdf路径>" --check-body-no-bold
```
- 自动检查全部 XML 合法、`fldChar` 成对闭合、Zotero JSON 可解析与唯一引文数一致、脚注引用与定义一致、零 Markdown/LaTeX 残留符号、正文段落（`BodyPara`）无违规局部加粗（放行英文摘要等合法加粗区）；
- 优先调用本机 WPS（`Kwps.Application`）静默导出 PDF，异常时自动回退 `Word.Application` 并确保退出进程。

## 六、WinRT 逐页渲染与视觉验收闭环

1. 运行 [render_pdf_winrt.ps1](./scripts/render_pdf_winrt.ps1)（基于 Windows 原生 `Windows.Data.Pdf`，零第三方依赖）将 PDF 逐页导出为 PNG：
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<SKILL_DIR>/scripts/render_pdf_winrt.ps1" -PdfPath "<临时preview.pdf>" -OutDir "<临时pages目录>"
   ```
2. 使用 `read_file` **逐页查看全部页面**，重点排查并修复：
   - 标题末字孤字换行（可微调字符间距如 `w:spacing w:val="-6"` 无感收进单行）；
   - 脚注、单条参考文献、表题/图题与表/图跨页拆散；
   - 公式数字正体、运算符间距、行内分式裁切、长公式与右编号 `(n)` 重叠；
   - 三线表宽溢出右页边距、参考文献悬挂缩进统一、英文刊名斜体。
3. 修正后重跑第四至六步复检修改页，确认零瑕疵再交付，并提醒用户在 WPS/Word 打开前先启动 Zotero 客户端。

## 七、新增/修订期刊格式标准的积累与备份规范

每当用户新增其他期刊格式要求或修订已有期刊标准时，**必须执行留档、备份与台账登记**：
1. **拆解与独立存盘**：若有范文 `.docx`，先运行 [inspect_docx_format.py](./scripts/inspect_docx_format.py) 自动提取底层格式参数并整理成规范文档，经用户确认后存为 `references/journals/journal_<期刊拼音>.md`（结构对齐 [journal_jinrongyanjiu.md](./references/journals/journal_jinrongyanjiu.md)，注明来源范文与 Zotero CSL ID）。
2. **强制版本备份**：
   - 新增期刊时，同步在 `references/backups/journal_<期刊拼音>_YYYYMMDD.md` 存一份初始基线备份；
   - 修订任何已有期刊标准前，**必须先将修改前的旧文件复制到 `references/backups/journal_<期刊拼音>_YYYYMMDD_HHMMSS.md`**，绝不覆盖丢失历史版本。
3. **更新总台账**：在 [journals_index.md](./references/journals_index.md) 的“已入库期刊总表”中新增/更新条目，并在“变更与备份日志”追加一条带时间戳、来源与改动摘要的记录。
