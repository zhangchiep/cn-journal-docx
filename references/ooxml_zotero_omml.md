# OOXML、Zotero 原生动态域与 OMML 公式技术速查

本文档为 `cn-journal-docx` 工作流的底层 XML/JSON 实现手册，涵盖已通过 WPS Office 与 Word 实测验证的全部核心模板。

---

## 一、Zotero Word/WPS 原生动态域代码规范

### 1. 文档级偏好设置：`docProps/custom.xml`
- 须在 `_rels/.rels` 注册 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties`，并在 `[Content_Types].xml` 注册 `application/vnd.openxmlformats-officedocument.custom-properties+xml`。
- **255 字符分片铁律**：将 `<data ...>` 按 ≤180 字符切片写入 `ZOTERO_PREF_1`（`pid="2"`）、`ZOTERO_PREF_2`（`pid="3"`）…。
- **双语 CSL 不锁 `locale`**：双语模板（如《金融研究》）在 `<style>` 标签中省略 `locale`，让 CSL 自己的 `default-locale` 与各条目 `language` 字段协同分流中英文。

```xml
<!-- 拼接前的原始 XML 字符串（需 XML 转义后切片填入 vt:lpwstr） -->
<data data-version="3" zotero-version="7.0.15">
  <session id="zSession01"/>
  <style id="https://zotero-chinese.com/styles/金融研究" hasBibliography="1" bibliographyStyleHasBeenSet="1"/>
  <prefs><pref name="fieldType" value="Field"/></prefs>
</data>
```

### 2. 文中动态引注：`ADDIN ZOTERO_ITEM CSL_CITATION`
- 用 `<w:fldChar w:fldCharType="begin"/>` → `<w:instrText xml:space="preserve">`（长 JSON 按 ≤400 字符拆成多个 `instrText` run）→ `<w:fldChar w:fldCharType="separate"/>` → 预渲染正文 run → `<w:fldChar w:fldCharType="end"/>` 包裹。
- **叙述式引注（防 Refresh 重名）**：作者放域外，仅 `（年份）` 放域内，并在 `citationItems[i]` 加 `"suppress-author": true`。
- **并列多篇与前缀**：如 `（如 Eisfeldt and Rampini，2009；赵娜等，2021）` 在首条加 `"prefix": "如 "`，需保序时在 `properties` 加 `"unsorted": true`。
- **同一文献全篇共享同一数字 `id`**（如 `1001`–`1023`），确保自动去重；同作者同年不同文献分配不同 `id`。
- **CSL-JSON `itemData` 关键映射**：
  - 中文单字段作者：`{"literal": "陈琼"}`
  - 英文双字段作者：`{"family": "Van Nieuwerburgh", "given": "Stijn"}`
  - 期刊论文：`type: "article-journal"`，`container-title`，`volume`，`issue`，`page`
  - 专著：`type: "book"`，`publisher`，`publisher-place`，`edition`，`ISBN`
  - 工作论文（NBER/BIS）：`type: "report"`，`publisher`（institution），`genre`（reportType），`number`（reportNumber）
  - 语种必写：中文 `"language": "zh-CN"` 或 `"zh"`，英文 `"language": "en"`。

### 3. 文末动态参考文献表：`ADDIN ZOTERO_BIBL ... CSL_BIBLIOGRAPHY`
- 整个参考文献表包裹在**同一个跨段落复合域**中：
  - 第 1 条段落开头放 `begin` + ` ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY ` + `separate`，随后放 `[1]` + `<w:tab/>` + 预渲染正文；
  - 第 2 至倒数第 2 条正常排 `[n]` + `<w:tab/>` + 正文；
  - 最后一条末尾追加 `end`。
- 在 `styles.xml` 中定义标准名 `Bibliography` 样式（`<w:name w:val="Bibliography"/>`），内置统一悬挂缩进（如 `left="348" hanging="348"` + `<w:tab w:val="left" w:pos="348"/>`）、固定行距与 `<w:keepLines/>`。这样点击 Zotero Refresh 后新生成的文献段仍自动套用该样式。
- 英文文献的弯引号与正文 run 设 `w:hint="default"`（避免变全角宋体引号），英文期刊名 run 设 `<w:i/><w:iCs/>`。

---

## 二、原生 Word OMML 数学公式模板（Times New Roman 12 pt）

### 1. `settings.xml` 数学引擎配置
`<m:mathFont m:val="Cambria Math"/>` 负责分数线、伸缩括号与数学间距引擎；可见字符则由每个 `<m:r>` 的 `<w:rPr>` 指定 `Times New Roman 12 pt`。

### 2. 正斜体与运算符间距核心辅助函数（Python）

```python
def _m_rpr(nor=False, italic=True, plain_math=False, sz=24, font="Times New Roman"):
    if nor:
        m_pr = "<m:rPr><m:nor/></m:rPr>"
    elif plain_math:
        m_pr = '<m:rPr><m:sty m:val="p"/></m:rPr>'
    else:
        m_pr = ""
    w_pr = (
        f'<w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" '
        f'w:eastAsia="宋体" w:cs="{font}"/>'
        + ("<w:i/><w:iCs/>" if italic else "")
        + f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
    )
    return m_pr + w_pr

# 1) 变量（斜体）或文字下标/大写希腊字母（nor=True 正体，如 sys、lease、Δ）
def mr(text, nor=False, sz=24):
    return f'<m:r>{_m_rpr(nor=nor, italic=(not nor), sz=sz)}<m:t xml:space="preserve">{text}</m:t></m:r>'

# 2) 数学运算符（= + − < > ∈ , *）：用 <m:sty m:val="p"/>，既正体又保留标准数学间距！
def mop(sym, sz=24):
    font = "Cambria Math" if sym in ("\u2208", "\u2264", "\u2265", "\u2260", "\u2211") else "Times New Roman"
    return f'<m:r>{_m_rpr(nor=False, italic=False, plain_math=True, sz=sz, font=font)}<m:t xml:space="preserve">{sym}</m:t></m:r>'

# 3) 数学数字（0, 1, 2...）：必须用 <m:sty m:val="p"/>，防止 WPS 将其渲染为斜体！
def mnum(val, sz=24):
    return f'<m:r>{_m_rpr(nor=False, italic=False, plain_math=True, sz=sz)}<m:t xml:space="preserve">{val}</m:t></m:r>'
```

### 3. 行内分式 vs 独立编号公式
- **固定行距正文（如 20 pt exact）内的行内分式**：必须用线性分式 `<m:fPr><m:type m:val="lin"/></m:fPr>`，防上下截断。
- **独立编号公式（`DisplayEquation`）**：段落 `jc="left"`、`line="480" lineRule="atLeast"`，设置居中制表位 `pos="3982"` 与右对齐制表位 `pos="7965"`，内容为 `[Tab] <m:oMath> [Tab] (1)`，内部使用堆叠分式 `<m:type m:val="bar"/>`。

---

## 三、OOXML 关键结构顺序与三线表/插图规范

### 1. `numbering.xml` 严格 XSD 顺序（`CT_Lvl`）
顺序错位会导致 Word 提示文件损坏：
`start` → `numFmt` → **`lvlRestart`** → **`pStyle`** → `suff` → `lvlText` → `lvlJc` → `pPr` → `rPr`。
- 中文一/二级自动编号设 `<w:suff w:val="nothing"/>`（避免多余制表符跳格）；
- 三级编号 `1. ` 设 `<w:suff w:val="space"/>`。

### 2. 脚注每页圈码重置
同时在 `document.xml` 的 `<w:sectPr>` 与 `settings.xml` 写入：
```xml
<w:footnotePr>
  <w:numFmt w:val="decimalEnclosedCircle"/>
  <w:numStart w:val="1"/>
  <w:numRestart w:val="eachPage"/>
</w:footnotePr>
```
`FootnoteText` 样式须加 `<w:keepLines/>` 防止单条脚注跨页断裂。

### 3. 三线表核心 XML 片段（以版心 7965 twips 为例）
```xml
<w:tblPr>
  <w:tblW w:w="7965" w:type="dxa"/>
  <w:jc w:val="center"/>
  <w:tblBorders>
    <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>      <!-- 1.5 pt 顶线 -->
    <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>   <!-- 1.5 pt 底线 -->
    <w:left w:val="none"/><w:right w:val="none"/>
    <w:insideH w:val="none"/><w:insideV w:val="none"/>
  </w:tblBorders>
  <w:tblLayout w:type="fixed"/>
</w:tblPr>
<!-- 表头末行每个单元格下边框加 0.75 pt 栏目线: <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/> -->
<!-- 表头行 <w:trPr> 加 <w:tblHeader/><w:cantSplit/>；所有数据行 <w:trPr> 加 <w:cantSplit/> -->
```
- **表题 / 图题防分离**：表题在表上加 `<w:keepNext/>`；插图段在图题上加 `<w:keepNext/>`，图片宽 ≤ 版心宽（14.0 cm）并严格锁定纵横比。
