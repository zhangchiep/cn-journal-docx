# -*- coding: utf-8 -*-
"""
Inspect a sample journal .docx and dump its page setup, fonts, paragraph styles,
multi-level numbering, footnote rules, equations, tables, images, and Zotero fields
into a structured Markdown summary for building a new journal preset.

Usage:
    python inspect_docx_format.py --docx <sample.docx> [--out <report.md>]
"""

import argparse
import os
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
CP = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"


def twips_to_cm(val):
    return round(int(val) / 566.929133858, 2)


def attr(el, name, default="-"):
    if el is None:
        return default
    return el.attrib.get(f"{{{W}}}{name}", default)


def inspect_docx(docx_path):
    lines = [f"# 范文格式自动拆解报告：`{os.path.basename(docx_path)}`", ""]
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        doc = ET.fromstring(zf.read("word/document.xml"))
        styles = ET.fromstring(zf.read("word/styles.xml")) if "word/styles.xml" in names else None
        numbering = ET.fromstring(zf.read("word/numbering.xml")) if "word/numbering.xml" in names else None
        settings = ET.fromstring(zf.read("word/settings.xml")) if "word/settings.xml" in names else None
        custom = ET.fromstring(zf.read("docProps/custom.xml")) if "docProps/custom.xml" in names else None

        # 1. Overview & Page Setup
        paras = doc.findall(f".//{{{W}}}body/{{{W}}}p")
        tables = doc.findall(f".//{{{W}}}body/{{{W}}}tbl")
        omaths = list(doc.iter(f"{{{M}}}oMath"))
        ole_objs = list(doc.iter(f"{{{W}}}object"))
        media_files = [n for n in names if n.startswith("word/media/")]
        fn_refs = list(doc.iter(f"{{{W}}}footnoteReference"))
        headers = [n for n in names if n.startswith("word/header")]
        footers = [n for n in names if n.startswith("word/footer")]

        lines.append("## 1. 文档概况与页面设置")
        lines.append(
            f"- 段落数：{len(paras)} | 表格数：{len(tables)} | 图片数：{len(media_files)} | "
            f"OMML 公式：{len(omaths)} | OLE 对象（疑似 MathType）：{len(ole_objs)} | 脚注引用：{len(fn_refs)}"
        )
        lines.append(f"- 页眉文件：{headers or '无'} | 页脚文件：{footers or '无'}")

        sect = doc.find(f".//{{{W}}}sectPr")
        if sect is not None:
            pgsz = sect.find(f"{{{W}}}pgSz")
            pgmar = sect.find(f"{{{W}}}pgMar")
            fnpr = sect.find(f"{{{W}}}footnotePr")
            if pgsz is not None:
                w, h = int(attr(pgsz, "w", 0)), int(attr(pgsz, "h", 0))
                lines.append(f"- 纸张：`w={w}` ({twips_to_cm(w)} cm) × `h={h}` ({twips_to_cm(h)} cm)")
            if pgmar is not None:
                t, b = int(attr(pgmar, "top", 0)), int(attr(pgmar, "bottom", 0))
                l, r = int(attr(pgmar, "left", 0)), int(attr(pgmar, "right", 0))
                hd, ft = int(attr(pgmar, "header", 0)), int(attr(pgmar, "footer", 0))
                text_w = (int(attr(pgsz, "w", 0)) - l - r) if pgsz is not None else 0
                lines.append(
                    f"- 页边距：上 {twips_to_cm(t)} cm (`{t}`)、下 {twips_to_cm(b)} cm (`{b}`)、"
                    f"左 {twips_to_cm(l)} cm (`{l}`)、右 {twips_to_cm(r)} cm (`{r}`)；"
                    f"页眉 {twips_to_cm(hd)} cm (`{hd}`)、页脚 {twips_to_cm(ft)} cm (`{ft}`)"
                )
                lines.append(f"- 版心宽：{twips_to_cm(text_w)} cm (`{text_w}` twips)")
            if fnpr is not None:
                nf = attr(fnpr.find(f"{{{W}}}numFmt"), "val")
                nr = attr(fnpr.find(f"{{{W}}}numRestart"), "val")
                lines.append(f"- 脚注编号格式：`{nf}`，重排方式：`{nr}`")

        if settings is not None:
            mfont = settings.find(f".//{{{M}}}mathFont")
            if mfont is not None:
                lines.append(f"- 数学引擎字体：`{mfont.attrib.get(f'{{{M}}}val', '-')}`")

        # 2. Styles Summary
        lines.append("\n## 2. 段落样式定义（`styles.xml`）")
        if styles is not None:
            lines.append("| styleId | 名称 | 中文字体 | 西文字体 | 字号(pt) | 加粗 | 对齐 | 行距 | 段前/后 | 缩进 |")
            lines.append("|---|---|---|---|---|---|---|---|---|---|")
            for st in styles.findall(f"{{{W}}}style"):
                if st.attrib.get(f"{{{W}}}type") != "paragraph":
                    continue
                sid = st.attrib.get(f"{{{W}}}styleId", "-")
                nm = attr(st.find(f"{{{W}}}name"), "val")
                ppr = st.find(f"{{{W}}}pPr")
                rpr = st.find(f"{{{W}}}rPr")
                rf = rpr.find(f"{{{W}}}rFonts") if rpr is not None else None
                ea = attr(rf, "eastAsia")
                asc = attr(rf, "ascii")
                sz_el = rpr.find(f"{{{W}}}sz") if rpr is not None else None
                sz_pt = f"{int(attr(sz_el, 'val'))/2:g}" if sz_el is not None else "-"
                bold = "是" if (rpr is not None and rpr.find(f"{{{W}}}b") is not None) else "否"
                jc = attr(ppr.find(f"{{{W}}}jc"), "val") if ppr is not None else "-"
                sp = ppr.find(f"{{{W}}}spacing") if ppr is not None else None
                line_desc = f"{attr(sp, 'line')}({attr(sp, 'lineRule')})" if sp is not None else "-"
                ba_desc = f"{attr(sp, 'before')}/{attr(sp, 'after')}" if sp is not None else "-"
                ind = ppr.find(f"{{{W}}}ind") if ppr is not None else None
                ind_desc = (
                    f"L={attr(ind,'left')},FL={attr(ind,'firstLine')},H={attr(ind,'hanging')}"
                    if ind is not None
                    else "-"
                )
                lines.append(
                    f"| `{sid}` | {nm} | {ea} | {asc} | {sz_pt} | {bold} | {jc} | {line_desc} | {ba_desc} | {ind_desc} |"
                )

        # 3. Multi-level Numbering
        lines.append("\n## 3. 多级自动编号（`numbering.xml`）")
        if numbering is not None:
            for ab in numbering.findall(f"{{{W}}}abstractNum"):
                aid = ab.attrib.get(f"{{{W}}}abstractNumId")
                lines.append(f"- `abstractNumId={aid}`:")
                for lvl in ab.findall(f"{{{W}}}lvl"):
                    ilvl = lvl.attrib.get(f"{{{W}}}ilvl")
                    fmt = attr(lvl.find(f"{{{W}}}numFmt"), "val")
                    txt = attr(lvl.find(f"{{{W}}}lvlText"), "val")
                    ps = attr(lvl.find(f"{{{W}}}pStyle"), "val")
                    suff = attr(lvl.find(f"{{{W}}}suff"), "val")
                    rst = attr(lvl.find(f"{{{W}}}lvlRestart"), "val")
                    lines.append(
                        f"  - Level {ilvl}: fmt=`{fmt}`, text=`{txt}`, pStyle=`{ps}`, suff=`{suff}`, restart=`{rst}`"
                    )
        else:
            lines.append("- 无 `numbering.xml`（源文档可能使用手工编号）。")

        # 4. Tables
        lines.append("\n## 4. 表格概览")
        if tables:
            for ti, tbl in enumerate(tables, start=1):
                rows = tbl.findall(f"{{{W}}}tr")
                tblw = tbl.find(f"{{{W}}}tblPr/{{{W}}}tblW")
                w_desc = f"{attr(tblw, 'w')} ({attr(tblw, 'type')})" if tblw is not None else "-"
                bdr = tbl.find(f"{{{W}}}tblPr/{{{W}}}tblBorders")
                top_sz = attr(bdr.find(f"{{{W}}}top"), "sz") if bdr is not None else "-"
                bot_sz = attr(bdr.find(f"{{{W}}}bottom"), "sz") if bdr is not None else "-"
                lines.append(f"- 表 {ti}: {len(rows)} 行, 宽=`{w_desc}`, 顶/底线 sz=`{top_sz}/{bot_sz}`")
        else:
            lines.append("- 无表格。")

        # 5. Zotero Fields & Custom Properties
        lines.append("\n## 5. Zotero 域代码与自定义属性")
        z_prefs = []
        if custom is not None:
            for prop in custom.findall(f"{{{CP}}}property"):
                nm = prop.attrib.get("name", "")
                if nm.startswith("ZOTERO_PREF_"):
                    val = prop.findtext(f"{{{VT}}}lpwstr", default="")
                    z_prefs.append((int(nm.split("_")[-1]), val))
        if z_prefs:
            z_prefs.sort()
            lines.append(f"- ZOTERO_PREF: `{''.join(v for _, v in z_prefs)}`")
        else:
            lines.append("- 未检测到 `ZOTERO_PREF_*`。")

        instr_all = "".join(el.text or "" for el in doc.iter(f"{{{W}}}instrText"))
        lines.append(
            f"- `ZOTERO_ITEM` 出现次数：{instr_all.count('ZOTERO_ITEM')} | "
            f"`ZOTERO_BIBL` 出现次数：{instr_all.count('ZOTERO_BIBL')}"
        )

        # 6. Paragraph Style Usage Frequency
        style_counts = Counter()
        for p in paras:
            ps = p.find(f"{{{W}}}pPr/{{{W}}}pStyle")
            style_counts[attr(ps, "val", "(Normal/None)")] += 1
        lines.append("\n## 6. 正文段落样式使用分布")
        for s_name, cnt in style_counts.most_common():
            lines.append(f"- `{s_name}`: {cnt} 段")

    return "\n".join(lines) + "\n"


def main():
    parser = argparse.ArgumentParser(description="Inspect a sample .docx file's formatting parameters.")
    parser.add_argument("--docx", required=True, help="Path to sample .docx")
    parser.add_argument("--out", default="", help="Optional output Markdown report path")
    args = parser.parse_args()

    report = inspect_docx(args.docx)
    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(report)
        print("Saved report to:", args.out)
    else:
        print(report)


if __name__ == "__main__":
    main()
