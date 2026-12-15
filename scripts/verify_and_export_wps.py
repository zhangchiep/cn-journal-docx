# -*- coding: utf-8 -*-
"""
OOXML structural validator & WPS/Word silent PDF exporter for cn-journal-docx.

Usage:
    python verify_and_export_wps.py --docx <input.docx> [--pdf <out.pdf>]
        [--expected-unique-citations N] [--check-body-no-bold] [--skip-pdf]
"""

import argparse
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "cp": "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
    "vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
}


def validate_ooxml(docx_path, expected_unique_citations=None, check_body_no_bold=False):
    print("=== 1. OOXML & Zotero Field Structural Validation ===")
    if not os.path.isfile(docx_path):
        raise FileNotFoundError(f"DOCX not found: {docx_path}")

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = zf.namelist()
        print(f"ZIP parts ({len(names)}): {', '.join(names)}")
        parsed = {}
        for name in names:
            if name.endswith(".xml") or name.endswith(".rels"):
                raw = zf.read(name)
                try:
                    parsed[name] = ET.fromstring(raw)
                except ET.ParseError as e:
                    raise RuntimeError(f"XML parse error in {name}: {e}")
        print("All XML/RELS parts are well-formed UTF-8 XML.")

        # Check ZOTERO_PREF_* if custom.xml exists
        if "docProps/custom.xml" in parsed:
            custom_root = parsed["docProps/custom.xml"]
            prefs = []
            for prop in custom_root.findall("cp:property", NS):
                nm = prop.attrib.get("name", "")
                val = prop.findtext("vt:lpwstr", default="", namespaces=NS)
                if nm.startswith("ZOTERO_PREF_"):
                    if len(val) > 255:
                        raise AssertionError(f"Custom prop {nm} exceeds 255 chars ({len(val)})!")
                    prefs.append((int(nm.split("_")[-1]), val))
            if prefs:
                prefs.sort()
                joined_pref = "".join(v for _, v in prefs)
                ET.fromstring(joined_pref)
                print(f"ZOTERO_PREF chunks ({len(prefs)}) valid: {joined_pref}")

        # Check field char balance & Zotero JSON validity in word/document.xml
        doc_root = parsed["word/document.xml"]
        fld_stack = 0
        csl_citations = 0
        csl_bibs = 0
        cur_instr = []
        in_instr = False
        cited_item_ids = set()

        for elem in doc_root.iter():
            tag = elem.tag
            if tag == f"{{{NS['w']}}}fldChar":
                ft = elem.attrib.get(f"{{{NS['w']}}}fldCharType")
                if ft == "begin":
                    fld_stack += 1
                    cur_instr = []
                    in_instr = True
                elif ft == "separate":
                    in_instr = False
                    full_instr = "".join(cur_instr).strip()
                    if full_instr.startswith("ADDIN ZOTERO_ITEM CSL_CITATION "):
                        csl_citations += 1
                        jstr = full_instr[len("ADDIN ZOTERO_ITEM CSL_CITATION ") :]
                        obj = json.loads(jstr)
                        for ci in obj.get("citationItems", []):
                            cited_item_ids.add(ci.get("id"))
                    elif full_instr.startswith("ADDIN ZOTERO_BIBL "):
                        csl_bibs += 1
                        m = re.match(r"ADDIN ZOTERO_BIBL (\{.*\}) CSL_BIBLIOGRAPHY$", full_instr)
                        if not m:
                            raise AssertionError(f"Invalid ZOTERO_BIBL instruction: {full_instr}")
                        json.loads(m.group(1))
                elif ft == "end":
                    fld_stack -= 1
                    if fld_stack < 0:
                        raise AssertionError("Unmatched fldChar end!")
            elif tag == f"{{{NS['w']}}}instrText" and in_instr:
                cur_instr.append(elem.text or "")

        if fld_stack != 0:
            raise AssertionError(f"Unclosed fldChar count: {fld_stack}")
        print(
            f"Fields balanced! ZOTERO_ITEM={csl_citations}, "
            f"unique_cited_items={len(cited_item_ids)}, ZOTERO_BIBL={csl_bibs}"
        )
        if expected_unique_citations is not None and len(cited_item_ids) != expected_unique_citations:
            raise AssertionError(
                f"Expected {expected_unique_citations} unique cited items, got {len(cited_item_ids)}"
            )

        # Check footnotes match
        fn_refs = [
            el.attrib[f"{{{NS['w']}}}id"]
            for el in doc_root.iter(f"{{{NS['w']}}}footnoteReference")
        ]
        if fn_refs:
            if "word/footnotes.xml" not in parsed:
                raise AssertionError("Document has footnoteReference but word/footnotes.xml is missing!")
            fn_root = parsed["word/footnotes.xml"]
            fn_defs = [
                el.attrib[f"{{{NS['w']}}}id"]
                for el in fn_root.findall(f"{{{NS['w']}}}footnote")
                if el.attrib.get(f"{{{NS['w']}}}type") not in ("separator", "continuationSeparator")
            ]
            if sorted(fn_refs) != sorted(fn_defs):
                raise AssertionError(f"Footnote mismatch: refs={fn_refs}, defs={fn_defs}")
            print(f"Footnotes verified ({len(fn_refs)}): {fn_refs}")

        # Check OMML math & stray Markdown/LaTeX tokens
        omaths = list(doc_root.iter(f"{{{NS['m']}}}oMath"))
        tables = list(doc_root.iter(f"{{{NS['w']}}}tbl"))
        print(f"OMML <m:oMath>={len(omaths)}, Tables={len(tables)}")

        all_t = "".join(el.text or "" for el in doc_root.iter(f"{{{NS['w']}}}t"))
        for p in doc_root.findall(f".//{{{NS['w']}}}body/{{{NS['w']}}}p"):
            pt = "".join(el.text or "" for el in p.iter(f"{{{NS['w']}}}t"))
            pt_clean = re.sub(r"\*、\*\*和\*\*\*|\*、\*\*、\*\*\*", "", pt)
            if re.search(r"(?<!\*)\*\*[^\s*][^*]*\*\*(?!\*)", pt_clean):
                raise AssertionError(f"Stray Markdown bold token (**...**) found in paragraph: {pt[:40]}")
        for bad in ["$", "[^", "\\frac", "\\lambda", "\\zeta", "\\delta", "\\text{"]:
            if bad in all_t:
                raise AssertionError(f"Stray Markdown/LaTeX token found in text: {bad}")
        print("Zero stray Markdown/LaTeX tokens in visible text!")

        # Scoped no-bold check on BodyPara paragraphs only (allows bold English Abstract / keyword labels)
        if check_body_no_bold:
            bold_body_paras = []
            for idx, p in enumerate(doc_root.findall(f".//{{{NS['w']}}}body/{{{NS['w']}}}p"), start=1):
                pstyle = p.find(f"{{{NS['w']}}}pPr/{{{NS['w']}}}pStyle")
                style_val = pstyle.attrib.get(f"{{{NS['w']}}}val", "") if pstyle is not None else ""
                if style_val in ("BodyPara", "Normal", ""):
                    has_active_bold = any(
                        b.attrib.get(f"{{{NS['w']}}}val", "1").lower() not in ("0", "false")
                        for b in p.findall(f".//{{{NS['w']}}}b")
                    )
                    if has_active_bold:
                        snippet = "".join(t.text or "" for t in p.iter(f"{{{NS['w']}}}t"))[:30]
                        bold_body_paras.append((idx, snippet))
            if bold_body_paras:
                raise AssertionError(f"Unexpected bold runs in body paragraphs: {bold_body_paras}")
            print("BodyPara no-bold check passed (non-body styles untouched)!")

        # Check table widths against page text width
        sect = doc_root.find(f".//{{{NS['w']}}}sectPr")
        if sect is not None and tables:
            pgsz = sect.find(f"{{{NS['w']}}}pgSz")
            pgmar = sect.find(f"{{{NS['w']}}}pgMar")
            if pgsz is not None and pgmar is not None:
                text_w = (
                    int(pgsz.attrib.get(f"{{{NS['w']}}}w", 11906))
                    - int(pgmar.attrib.get(f"{{{NS['w']}}}left", 1440))
                    - int(pgmar.attrib.get(f"{{{NS['w']}}}right", 1440))
                )
                for ti, tbl in enumerate(tables, start=1):
                    tblw = tbl.find(f"{{{NS['w']}}}tblPr/{{{NS['w']}}}tblW")
                    if tblw is not None and tblw.attrib.get(f"{{{NS['w']}}}type") == "dxa":
                        w_val = int(tblw.attrib.get(f"{{{NS['w']}}}w", 0))
                        if w_val > text_w:
                            print(f"WARNING: Table {ti} width ({w_val}) exceeds text width ({text_w})!")


def export_pdf(docx_path, pdf_path):
    print("\n=== 2. Exporting PDF via local WPS (fallback: MS Word) ===")
    import win32com.client

    os.makedirs(os.path.dirname(os.path.abspath(pdf_path)), exist_ok=True)
    if os.path.exists(pdf_path):
        try:
            os.remove(pdf_path)
        except PermissionError as e:
            raise RuntimeError(f"PDF target is locked by another program: {pdf_path}") from e

    last_err = None
    for prog_id in ("Kwps.Application", "Word.Application"):
        app = None
        doc = None
        try:
            app = win32com.client.DispatchEx(prog_id)
            app.Visible = False
            try:
                app.DisplayAlerts = 0
            except Exception:
                pass
            doc = app.Documents.Open(os.path.abspath(docx_path), ReadOnly=True)
            doc.ExportAsFixedFormat(os.path.abspath(pdf_path), 17)
            print(f"{prog_id} ExportAsFixedFormat PDF succeeded: {pdf_path}")
            last_err = None
            break
        except Exception as e:
            last_err = e
            print(f"{prog_id} export attempt failed: {e}")
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if app is not None:
                try:
                    app.Quit()
                except Exception:
                    pass

    if last_err is not None:
        raise RuntimeError(f"Both WPS and Word PDF export failed. Last error: {last_err}")

    if not (os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 1000):
        raise RuntimeError("Exported PDF is missing or empty!")
    print(f"PDF size: {os.path.getsize(pdf_path):,} bytes")


def main():
    parser = argparse.ArgumentParser(description="Validate OOXML .docx and export PDF via WPS/Word.")
    parser.add_argument("--docx", required=True, help="Path to target .docx file.")
    parser.add_argument("--pdf", default="", help="Output PDF path (required unless --skip-pdf).")
    parser.add_argument("--expected-unique-citations", type=int, default=None)
    parser.add_argument("--check-body-no-bold", action="store_true")
    parser.add_argument("--skip-pdf", action="store_true")
    args = parser.parse_args()

    validate_ooxml(
        args.docx,
        expected_unique_citations=args.expected_unique_citations,
        check_body_no_bold=args.check_body_no_bold,
    )
    if not args.skip_pdf:
        if not args.pdf:
            raise ValueError("Provide --pdf <output.pdf> or pass --skip-pdf.")
        export_pdf(args.docx, args.pdf)


if __name__ == "__main__":
    main()
