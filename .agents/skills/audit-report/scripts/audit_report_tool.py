#!/usr/bin/env python3
"""
Audit Report Inspector & Verifier (Stdlib-only).

Subcommands:
  inspect : Parse a Word report template (.docx) and Excel workbook (.xlsx),
            displaying paragraph/table structure, color markers, Excel sheets,
            and auto-classified audit items (single-price cut, qty cut, both,
            increases, and missing-submission items).
  verify  : Verify an output Word report (.docx) against an Excel workbook (.xlsx),
            checking XML well-formedness, residual marker colors/highlights,
            and key numerical totals.
"""

import argparse
import sys
import zipfile
import xml.etree.ElementTree as ET
from decimal import Decimal, ROUND_HALF_UP

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
S_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def wtag(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def stag(local: str) -> str:
    return f"{{{S_NS}}}{local}"


def parse_decimal(val):
    if val is None or str(val).strip() == "":
        return None
    try:
        return Decimal(str(val).strip().replace(",", ""))
    except Exception:
        return None


def inspect_docx(docx_path: str):
    print(f"=== DOCX: {docx_path} ===")
    with zipfile.ZipFile(docx_path, "r") as z:
        doc = ET.fromstring(z.read("word/document.xml"))
        num = ET.fromstring(z.read("word/numbering.xml"))
        nums = [
            (n.attrib.get(wtag("numId")), n.find(wtag("abstractNumId")).attrib.get(wtag("val")))
            for n in num.findall(wtag("num"))
        ]
        print("Numbering numIds:", nums)
        body = doc.find(wtag("body"))
        for i, ch in enumerate(list(body)):
            if ch.tag == wtag("p"):
                pPr = ch.find(wtag("pPr"))
                nid = None
                if pPr is not None and pPr.find(wtag("numPr")) is not None:
                    nid_el = pPr.find(wtag("numPr")).find(wtag("numId"))
                    if nid_el is not None:
                        nid = nid_el.attrib.get(wtag("val"))
                cols, hls = set(), set()
                for r in ch.findall(f".//{wtag('r')}"):
                    rPr = r.find(wtag("rPr"))
                    if rPr is not None:
                        c = rPr.find(wtag("color"))
                        if c is not None:
                            cols.add(c.attrib.get(wtag("val")))
                        h = rPr.find(wtag("highlight"))
                        if h is not None:
                            hls.add(h.attrib.get(wtag("val")))
                txt = "".join(t.text or "" for t in ch.findall(f".//{wtag('t')}"))
                if txt.strip() or cols or hls:
                    print(f"  [P {i}] numId={nid} cols={sorted(x for x in cols if x)} hls={sorted(x for x in hls if x)} | {txt}")
            elif ch.tag == wtag("tbl"):
                trs = ch.findall(wtag("tr"))
                print(f"  [TBL {i}] rows={len(trs)}")
                for ri, tr in enumerate(trs):
                    cells = ["".join(t.text or "" for t in tc.findall(f".//{wtag('t')}")) for tc in tr.findall(wtag("tc"))]
                    print(f"    Row {ri}: {cells}")


def read_xlsx_sheets(xlsx_path: str):
    with zipfile.ZipFile(xlsx_path, "r") as z:
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            ss = ["".join(t.text or "" for t in si.iter(stag("t"))) for si in ss_root]
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
        sheets = []
        for sh in wb.iter(stag("sheet")):
            name = sh.attrib["name"]
            rid = sh.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = "xl/" + rel_map[rid].lstrip("/")
            if target.startswith("xl/xl/"):
                target = target[3:]
            root = ET.fromstring(z.read(target))
            rows = {}
            for row in root.findall(f".//{stag('row')}"):
                rn = int(row.attrib["r"])
                d = {}
                for c in row.findall(stag("c")):
                    col = "".join(ch for ch in c.attrib["r"] if ch.isalpha())
                    tp = c.attrib.get("t")
                    v = c.find(stag("v"))
                    val = v.text if v is not None else None
                    if tp == "s" and val is not None:
                        val = ss[int(val)]
                    elif tp == "inlineStr":
                        val = "".join(x.text or "" for x in c.iter(stag("t")))
                    if val is not None:
                        d[col] = val
                if d:
                    rows[rn] = d
            sheets.append((name, rows))
        return sheets


def inspect_xlsx(xlsx_path: str):
    print(f"\n=== XLSX: {xlsx_path} ===")
    for name, rows in read_xlsx_sheets(xlsx_path):
        header_a1 = rows.get(1, {}).get("A", "")
        proj_a2 = rows.get(2, {}).get("A", "")
        print(f"--- Sheet: {repr(name)} | A1={repr(header_a1)} | A2={repr(proj_a2)} ---")
        # Detect standard comparison sheet (Row 3/4 header with 送审/审定)
        r3 = rows.get(3, {})
        if r3.get("E") == "送审" and r3.get("H") == "审定":
            price_only, qty_only, both_cut, increases, missing_sent = [], [], [], [], []
            for rn in sorted(rows):
                if rn < 5:
                    continue
                r = rows[rn]
                if str(r.get("A", "")).strip() in ("合计", "总计"):
                    continue
                q1, p1, a1 = parse_decimal(r.get("E")), parse_decimal(r.get("F")), parse_decimal(r.get("G"))
                q2, p2, a2 = parse_decimal(r.get("H")), parse_decimal(r.get("I")), parse_decimal(r.get("J"))
                diff = parse_decimal(r.get("K"))
                item_name = str(r.get("B", "")).strip()
                if a1 is None and a2 is not None and a2 > 0:
                    missing_sent.append((rn, item_name, a2))
                    continue
                if diff is None or q1 is None or p1 is None or q2 is None or p2 is None:
                    continue
                if diff > 0:
                    increases.append((rn, item_name, diff))
                elif diff < 0:
                    cut = -diff
                    if q1 > q2 and p1 > p2:
                        both_cut.append((rn, item_name, cut))
                    elif q1 > q2:
                        qty_only.append((rn, item_name, cut))
                    elif p1 > p2:
                        price_only.append((rn, item_name, cut))
            print(
                f"  Classified -> 单价偏高:{len(price_only)} (cut={sum(x[2] for x in price_only):,.2f}), "
                f"工程量多计:{len(qty_only)} (cut={sum(x[2] for x in qty_only):,.2f}), "
                f"工程量多计且单价偏高:{len(both_cut)} (cut={sum(x[2] for x in both_cut):,.2f})"
            )
            if increases:
                print(f"  [WARN] 审增项 (不写入明细): {increases}")
            if missing_sent:
                print(f"  [ALERT] 送审漏项补计 (需先向用户确认): {missing_sent}")


def verify_docx(docx_path: str, xlsx_path: str = None):
    print(f"=== VERIFY DOCX: {docx_path} ===")
    with zipfile.ZipFile(docx_path, "r") as z:
        for name in z.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                ET.fromstring(z.read(name))
        doc_bytes = z.read("word/document.xml")
        doc_str = doc_bytes.decode("utf-8")
    print("XML well-formed: OK")
    for col in ("FF0000", "92D050", "0000FF"):
        print(f"Color {col} occurrences in document.xml: {doc_str.count(col)}")
    print(f"Yellow highlight occurrences in document.xml: {doc_str.count('yellow')}")

    if xlsx_path:
        sheets = read_xlsx_sheets(xlsx_path)
        for name, rows in sheets:
            if "汇总" in name:
                r4 = rows.get(4, {})
                for col in ("C", "D", "E"):
                    val = parse_decimal(r4.get(col))
                    if val is not None:
                        formatted = f"{abs(val):,.2f}"
                        found = formatted in doc_str
                        print(f"Check 汇总表 R4{col} ({formatted}) present in document: {found}")


def main():
    parser = argparse.ArgumentParser(description="Inspect and verify audit report Word/Excel files.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_ins = sub.add_parser("inspect", help="Inspect Word template and Excel contrast table")
    p_ins.add_argument("--docx", help="Path to Word .docx file")
    p_ins.add_argument("--xlsx", help="Path to Excel .xlsx file")

    p_ver = sub.add_parser("verify", help="Verify generated Word report")
    p_ver.add_argument("--docx", required=True, help="Path to output Word .docx file")
    p_ver.add_argument("--xlsx", help="Optional path to Excel .xlsx file for amount cross-check")

    args = parser.parse_args()
    if args.cmd == "inspect":
        if args.docx:
            inspect_docx(args.docx)
        if args.xlsx:
            inspect_xlsx(args.xlsx)
    elif args.cmd == "verify":
        verify_docx(args.docx, args.xlsx)


if __name__ == "__main__":
    main()
