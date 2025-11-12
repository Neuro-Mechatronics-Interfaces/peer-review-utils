#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Exact page/line for Word comments via COM (Windows-only).
TXT format per entry: [Line %d]::[Page %d, Par %d, Row %d] - %s
Also supports section tags at the start of comments: [!MAJOR], [!methods], etc.
"""

import argparse, csv, os, re
import pythoncom
import win32com.client as win32

# Word constants (subset)
wdPrintView = 3
wdActiveEndPageNumber = 3
wdFirstCharacterLineNumber = 10
wdStatisticLines = 1  # for Range.ComputeStatistics

SECTION_TAG_RE = re.compile(r'^\s*\[\!\s*([^\]]+?)\s*\]\s*', flags=re.IGNORECASE)

def normalize_section(name: str) -> str:
    s = (name or "").strip().lower()
    return s[:1].upper() + s[1:] if s else "Minor"

def parse_section_and_strip(text: str):
    """
    If text begins with [!SECTION], return (Section, stripped_text).
    Otherwise, return ("Minor", original_text).
    """
    if not text:
        return "Minor", text
    m = SECTION_TAG_RE.match(text)
    if not m:
        return "Minor", text
    raw = m.group(1).strip()
    # Use the first token before whitespace if multiple words were provided
    token = raw.split()[0] if raw else raw
    section = normalize_section(token)
    stripped = text[m.end():]  # remove the tag + following whitespace
    return section, stripped

def get_paragraph_index(doc, rng_start):
    paras = doc.Paragraphs
    lo, hi = 1, paras.Count
    while lo <= hi:
        mid = (lo + hi) // 2
        p = paras(mid)
        if rng_start < p.Range.Start:
            hi = mid - 1
        elif rng_start > p.Range.End:
            lo = mid + 1
        else:
            return mid
    return None

def extract(docx_path, out_path):
    pythoncom.CoInitialize()
    word = win32.gencache.EnsureDispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0  # wdAlertsNone

    try:
        doc = word.Documents.Open(docx_path, ReadOnly=True)
        if word.ActiveWindow and word.ActiveWindow.View:
            word.ActiveWindow.View.Type = wdPrintView
        doc.Repaginate()

        rows = []
        for i in range(1, doc.Comments.Count + 1):
            c = doc.Comments(i)
            scope = c.Scope  # the annotated range

            # Page / within-page row
            page = scope.Information(wdActiveEndPageNumber)
            row_in_page = scope.Information(wdFirstCharacterLineNumber)

            # Absolute line number (continuous count of rendered lines)
            abs_line = doc.Range(0, scope.Start).ComputeStatistics(wdStatisticLines) + 0  # +0 for clarity

            # Paragraph index (1-based)
            para_idx = get_paragraph_index(doc, scope.Start)

            # Extract and process section tag
            raw_comment = getattr(c.Range, "Text", "") if hasattr(c, "Range") else ""
            section, stripped_comment = parse_section_and_strip((raw_comment or "").strip())

            rows.append({
                "#": i,
                "CommentId": getattr(c, "Index", i),
                "Author": getattr(c, "Author", "") or "",
                "Date": str(getattr(c, "Date", "")) if hasattr(c, "Date") else "",
                "Section": section,
                "CommentText": stripped_comment,
                "QuotedSpan": scope.Text,
                "ParaIndex": para_idx if para_idx is not None else "",
                "Page": page if page is not None else "",
                "RowInPage": row_in_page if row_in_page is not None else "",
                "AbsLine": abs_line if abs_line is not None else "",
            })

        # Write output
        _, ext = os.path.splitext(out_path.lower())
        if ext == ".txt":
            # Group by section; "Major" first, then others alphabetically
            by_section = {}
            for r in rows:
                by_section.setdefault(r["Section"] or "Minor", []).append(r)

            ordered_sections = ["Major"] + sorted(
                [s for s in by_section.keys() if s != "Major"]
            )

            with open(out_path, "w", encoding="utf-8") as f:
                for s in ordered_sections:
                    if s not in by_section:
                        continue
                    f.write(f"===== {s} =====\n")
                    for r in by_section[s]:
                        line_str = r["AbsLine"] if r["AbsLine"] != "" else "?"
                        page_str = r["Page"] if r["Page"] != "" else "?"
                        par_str  = r["ParaIndex"] if r["ParaIndex"] != "" else "?"
                        row_str  = r["RowInPage"] if r["RowInPage"] != "" else "?"
                        comment  = (r["CommentText"] or "").strip()
                        f.write(f"[Line {line_str}]::[Page {page_str}, Par {par_str}, Row {row_str}] - {comment}\n")
                    f.write("\n")
            print(f"Wrote {sum(len(v) for v in by_section.values())} entries to {out_path}")

        else:
            # CSV mode: include Section column
            fieldnames = ["#", "CommentId", "Author", "Date", "Section", "CommentText",
                          "QuotedSpan", "ParaIndex", "Page", "RowInPage", "AbsLine"]
            with open(out_path, "w", newline="", encoding="utf-8") as f:
                w = csv.DictWriter(f, fieldnames=fieldnames)
                w.writeheader()
                w.writerows(rows)
            print(f"Wrote {len(rows)} rows to {out_path}")

    finally:
        try:
            doc.Close(False)
        except Exception:
            pass
        try:
            word.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("docx", help="Input .docx file (e.g. ""in/manuscript-with-my-comments.docx"")")
    ap.add_argument("--out", default="out/my-comments.txt", help="Output path (.txt or .csv)")
    args = ap.parse_args()

    extract(os.path.abspath(args.docx), os.path.abspath(args.out))
