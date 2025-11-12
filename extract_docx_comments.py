#!/usr/bin/env python3
# ruff: noqa
"""
extract_docx_comments.py  (PyMuPDF-enhanced)

Usage:
  python extract_docx_comments.py in/manuscript-with-comments.docx --out out/comments-table.csv
  python extract_docx_comments.py in/manuscript-with-comments.docx --pdf in/manuscript.pdf --out out/comments-to-paste.txt

TXT mode:
  If --out ends with .txt, writes ONLY CommentText lines, prefixed as:
    "Page %d, Paragraph %d (Line %d): %s\n\n"
  Unknowns printed as '?'. Paragraph index is 1-based in the output.

Notes:
- Page/line mapping uses PyMuPDF search quads for robust location.
- Handles hyphenation, NBSPs, ligatures, and whitespace differences.
"""

import argparse
import csv
import os
import re
import sys
import zipfile
from bisect import bisect_right
from collections import defaultdict

from lxml import etree

# --------------------------
# DOCX XML helpers
# --------------------------
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NSMAP = {"w": W_NS}

def get_xml_from_docx(zf: zipfile.ZipFile, path: str):
    with zf.open(path) as f:
        return etree.parse(f)

def extract_comments_dict(zf):
    path = "word/comments.xml"
    try:
        tree = get_xml_from_docx(zf, path)
    except KeyError:
        return {}
    out = {}
    for c in tree.findall(".//w:comment", namespaces=NSMAP):
        cid = c.get(f"{{{W_NS}}}id")
        author = c.get(f"{{{W_NS}}}author", "") or c.get("author", "")
        date = c.get(f"{{{W_NS}}}date", "") or c.get("date", "")
        texts = c.findall(".//w:t", namespaces=NSMAP)
        ctext = "".join(t.text or "" for t in texts)
        out[cid] = {"author": author, "date": date, "text": ctext}
    return out

def paragraph_text(p):
    return "".join((t.text or "") for t in p.findall(".//w:t", namespaces=NSMAP))

def run_texts_between(start_node, end_node):
    texts = []
    node = start_node
    while node is not None and node is not end_node:
        node = node.getnext() if node is not None else None
        if node is None or node is end_node:
            break
        for t in node.findall(".//w:t", namespaces=NSMAP):
            texts.append(t.text or "")
    return "".join(texts)

def nearest_heading_context(paragraphs, idx):
    for j in range(idx, -1, -1):
        p = paragraphs[j]
        pStyle = p.find("./w:pPr/w:pStyle", namespaces=NSMAP)
        if pStyle is not None:
            val = pStyle.get(f"{{{W_NS}}}val", "")
            if val and val.lower().startswith("heading"):
                return paragraph_text(p).strip()
    return ""

def extract_doc_structure_and_comment_spans(zf):
    doc = get_xml_from_docx(zf, "word/document.xml")
    paragraphs = doc.findall(".//w:body//w:p", namespaces=NSMAP)

    starts = defaultdict(list)
    ends = defaultdict(list)
    for el in doc.findall(".//w:commentRangeStart", namespaces=NSMAP):
        cid = el.get(f"{{{W_NS}}}id")
        starts[cid].append(el)
    for el in doc.findall(".//w:commentRangeEnd", namespaces=NSMAP):
        cid = el.get(f"{{{W_NS}}}id")
        ends[cid].append(el)

    para_pos_by_element = {}
    for i, p in enumerate(paragraphs):
        for node in p.iter():
            para_pos_by_element[id(node)] = i

    spans_by_comment_id = defaultdict(list)
    for cid, s_list in starts.items():
        e_list = ends.get(cid, [])
        n = min(len(s_list), len(e_list))
        for k in range(n):
            s_el, e_el = s_list[k], e_list[k]
            span_text = run_texts_between(s_el, e_el).strip()
            pidx = para_pos_by_element.get(id(s_el), None)
            if pidx is None:
                pidx = para_pos_by_element.get(id(e_el), -1)
            ptxt = paragraph_text(paragraphs[pidx]) if (pidx is not None and pidx >= 0) else ""
            spans_by_comment_id[cid].append(
                {"span": span_text, "para_index": pidx, "para_text": ptxt}
            )
    return paragraphs, spans_by_comment_id

# --------------------------
# Normalization helpers
# --------------------------
def normalize_ligatures(s: str) -> str:
    return (s.replace("ﬁ", "fi")
             .replace("ﬂ", "fl")
             .replace("ﬀ", "ff")
             .replace("ﬃ", "ffi")
             .replace("ﬄ", "ffl"))

def normalize_ws(s: str) -> str:
    # unify NBSP and collapse space
    s = s.replace("\u00A0", " ").replace("\r", "\n")
    return re.sub(r"\s+", " ", s).strip()

def dehyphenate_soft(text: str) -> str:
    # remove soft hyphen and join hyphenated linebreaks: "inter-\nface" -> "interface"
    text = text.replace("\u00AD", "")
    text = re.sub(r"-\s*\n\s*", "", text)
    return text

def prep_for_pdf_search(s: str) -> str:
    return normalize_ws(normalize_ligatures(dehyphenate_soft(s)))

# --------------------------
# PDF mapping (PyMuPDF first; pdfminer fallback)
# --------------------------
def locate_with_pymupdf(pdf_path, span_text, para_text):
    """
    Return (page_number, line_number) using PyMuPDF search quads.
    - Tries multiple candidate strings (span, para snippets)
    - Computes line by grouping words by y-coordinate proximity
    """
    try:
        import fitz  # PyMuPDF
    except Exception:
        return None, None

    doc = fitz.open(pdf_path)

    # Build candidates
    span = prep_for_pdf_search(span_text or "")
    para = prep_for_pdf_search(para_text or "")
    candidates = []
    if span:
        candidates.append(span)
        # shorter heads to increase chances
        for k in (160, 120, 100, 80, 60, 40):
            if len(span) > k:
                candidates.append(span[:k])
    if para:
        L = len(para)
        if L > 0:
            candidates.extend([
                para[:160],
                para[max(0, L//2 - 80):max(0, L//2 - 80)+160],
                para[-160:]
            ])

    # Function: compute line number from hit rectangle
    def line_number_for_rect(page, rect):
        # Use words with coordinates; group by y within a tolerance
        words = page.get_text("words")  # [x0, y0, x1, y1, "word", block_no, line_no, word_no]
        if not words:
            return None
        # sort by y0, then x0
        words.sort(key=lambda w: (round(w[1], 1), w[0]))
        lines = []
        tol = 2.0  # points tolerance for y grouping
        current_y = None
        line_idx = -1
        for w in words:
            y0 = w[1]
            if current_y is None or abs(y0 - current_y) > tol:
                lines.append([])
                line_idx += 1
                current_y = y0
            lines[line_idx].append(w)
        # Find which line intersects rect center
        cy = (rect.y0 + rect.y1) / 2.0
        best = None
        best_dy = 1e9
        for i, line_words in enumerate(lines):
            ly = sum(w[1] for w in line_words) / len(line_words)
            dy = abs(ly - cy)
            if dy < best_dy:
                best_dy = dy
                best = i
        return (best + 1) if best is not None else None  # 1-based

    # Try candidates
    for text in candidates:
        if not text:
            continue
        # PyMuPDF search_for is literal; we try both the raw text and relaxed spaces version
        probe_texts = {text}
        if " " in text:
            probe_texts.add(" ".join(text.split()))  # collapse spaces

        for pno in range(len(doc)):
            page = doc[pno]
            # Search ignoring case; small quirk: use quads to get rectangles
            # flags: 1=case-insensitive, 2=whole-words, 4=ignore diacritics (if build supports)
            try:
                rects = []
                for probe in probe_texts:
                    rects.extend(page.search_for(probe, flags=1))
            except Exception:
                rects = []
            if rects:
                # take first hit as anchor
                rect = rects[0]
                line_num = line_number_for_rect(page, rect)
                return pno + 1, line_num

    return None, None

def locate_with_pdfminer(pdf_path, span_text, para_text):
    # Fallback: approximate, regex-based
    try:
        from pdfminer.high_level import extract_pages
        from pdfminer.layout import LTTextContainer
    except Exception:
        return None, None

    def build_pages(pdf_path):
        pages = []
        for page_num, layout in enumerate(extract_pages(pdf_path), start=1):
            buf = []
            for el in layout:
                if isinstance(el, LTTextContainer):
                    buf.append(el.get_text())
            raw = "".join(buf)
            raw = normalize_ws(normalize_ligatures(dehyphenate_soft(raw.replace("\r", "\n"))))
            lines = raw.splitlines()
            line_starts, pos = [], 0
            for ln in lines:
                line_starts.append(pos)
                pos += len(ln) + 1
            pages.append({"page_num": page_num, "raw": raw, "lines": lines, "line_starts": line_starts})
        return pages

    def regex_for(s):
        parts = re.split(r"\s+", s.strip())
        patt = r"\s+".join(re.escape(p) for p in parts if p)
        return re.compile(patt, re.IGNORECASE | re.MULTILINE)

    def estimate_line(page, pos):
        idx = bisect_right(page["line_starts"], pos) - 1
        return idx + 1 if idx >= 0 else None

    pages = build_pages(pdf_path)

    span = prep_for_pdf_search(span_text or "")
    para = prep_for_pdf_search(para_text or "")
    candidates = []
    if span:
        candidates.append(span)
        for k in (160, 120, 100, 80, 60, 40):
            if len(span) > k:
                candidates.append(span[:k])
    if para:
        L = len(para)
        if L > 0:
            candidates.extend([
                para[:160],
                para[max(0, L//2 - 80):max(0, L//2 - 80)+160],
                para[-160:]
            ])

    for patt in (regex_for(c) for c in candidates if c):
        for page in pages:
            m = patt.search(page["raw"])
            if m:
                return page["page_num"], estimate_line(page, m.start())
    return None, None

def locate_span_in_pdf(pdf_path, span_text, para_text):
    p, l = locate_with_pymupdf(pdf_path, span_text, para_text)
    if p is not None:
        return p, l
    return locate_with_pdfminer(pdf_path, span_text, para_text)

# --------------------------
# Main
# --------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("docx", help="Input .docx file (e.g. ""in/manuscript-with-my-comments.docx"")")
    ap.add_argument("--pdf", help="Matching PDF of the same revision (optional)")
    ap.add_argument("--out", default="out/comments.csv", help="Output path (.txt or .csv, e.g. ""out/comments-table.csv"")")
    ap.add_argument("--context", type=int, default=0, help="Include +/- N paragraphs of context in CSV (default 0)")
    args = ap.parse_args()

    with zipfile.ZipFile(args.docx, "r") as zf:
        comments = extract_comments_dict(zf)
        paragraphs, spans_by_cid = extract_doc_structure_and_comment_spans(zf)

    rows = []
    ridx = 1
    for cid, meta in comments.items():
        spans = spans_by_cid.get(cid, [{"span": "", "para_index": -1, "para_text": ""}])
        for item in spans:
            span = item["span"]
            pidx = item["para_index"] if item["para_index"] is not None else -1
            ptxt = item.get("para_text", "")
            heading = nearest_heading_context(paragraphs, pidx) if pidx >= 0 else ""

            page_num = line_num = ""
            if args.pdf:
                try:
                    p, l = locate_span_in_pdf(args.pdf, span, ptxt)
                    if p is not None:
                        page_num = str(p)
                    if l is not None:
                        line_num = str(l)
                except Exception as e:
                    print(f"[warn] PDF mapping disabled: {e}", file=sys.stderr)

            ctx_before = ctx_after = ""
            if args.context > 0 and pidx >= 0:
                bstart = max(0, pidx - args.context)
                bend = pidx
                astart = pidx + 1
                aend = min(len(paragraphs), pidx + 1 + args.context)
                ctx_before = "\n".join(paragraph_text(paragraphs[i]) for i in range(bstart, bend))
                ctx_after = "\n".join(paragraph_text(paragraphs[i]) for i in range(astart, aend))

            rows.append({
                "#": ridx,
                "CommentId": cid,
                "Author": meta.get("author", ""),
                "Date": meta.get("date", ""),
                "CommentText": (meta.get("text", "") or "").strip(),
                "QuotedSpan": span,
                "ParaIndex": pidx,
                "HeadingContext": heading,
                "Page": page_num,
                "LineWithinPage": line_num,
                "ContextBefore": ctx_before,
                "ContextAfter": ctx_after,
            })
            ridx += 1

    # Output
    _, ext = os.path.splitext(args.out.lower())
    if ext == ".txt":
        with open(args.out, "w", encoding="utf-8") as f:
            for r in rows:
                page_str = r["Page"] if r["Page"] else "?"
                para_num = (r["ParaIndex"] + 1) if isinstance(r["ParaIndex"], int) and r["ParaIndex"] >= 0 else "?"
                line_str = r["LineWithinPage"] if r["LineWithinPage"] else "?"
                comment = r["CommentText"]
                f.write(f"Page {page_str}, Paragraph {para_num} (Line {line_str}): {comment}\n\n")
        print(f"Wrote {len(rows)} entries to {args.out}")
    else:
        fieldnames = ["#", "CommentId", "Author", "Date", "CommentText", "QuotedSpan",
                      "ParaIndex", "HeadingContext", "Page", "LineWithinPage",
                      "ContextBefore", "ContextAfter"]
        with open(args.out, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(rows)
        print(f"Wrote {len(rows)} rows to {args.out}")

    # Console preview
    for r in rows[:10]:
        print(f"[{r['#']}] {r['Author']} | p{r['Page'] or '?'} L{r['LineWithinPage'] or '?'} | para {r['ParaIndex']+1 if r['ParaIndex']>=0 else '?'}")
        print(f"    Span: {r['QuotedSpan']!r}")
        print(f"    Comment: {r['CommentText']}\n")

if __name__ == "__main__":
    main()
