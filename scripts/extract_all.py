#!/usr/bin/env python3
"""提取已下载文件全文 -> work/text/<nodeId>.txt,并生成 work/extract_summary.json"""
import json, os, zipfile, traceback

nodes = json.load(open("work/tree.json", encoding="utf-8"))
files = {n["nodeId"]: n for n in nodes if n["nodeType"] == "file"}
os.makedirs("work/text", exist_ok=True)

def extract_docx(p):
    import docx
    d = docx.Document(p)
    parts = []
    for para in d.paragraphs:
        if para.text.strip(): parts.append(para.text)
    for t in d.tables:
        for row in t.rows:
            cells = [c.text.replace("\n", " / ").strip() for c in row.cells]
            if any(cells): parts.append(" | ".join(cells))
    return "\n".join(parts)

def extract_pptx(p):
    from pptx import Presentation
    prs = Presentation(p)
    parts = []
    for i, slide in enumerate(prs.slides, 1):
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                tx = shape.text_frame.text.strip()
                if tx: texts.append(tx)
            if shape.has_table:
                for row in shape.table.rows:
                    cells = [c.text.strip() for c in row.cells]
                    if any(cells): texts.append(" | ".join(cells))
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            texts.append("[备注] " + slide.notes_slide.notes_text_frame.text.strip())
        parts.append(f"--- 第{i}页 ---\n" + "\n".join(texts))
    return "\n".join(parts)

def extract_xlsx(p):
    import openpyxl
    wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
    parts = []
    for ws in wb.worksheets:
        rows = []
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v).replace("\n", " / ") for v in row]
            if any(v.strip() for v in vals): rows.append(" | ".join(vals))
        if rows:
            parts.append(f"--- SHEET: {ws.title} ---\n" + "\n".join(rows))
    wb.close()
    return "\n".join(parts)

def extract_pdf(p):
    from pypdf import PdfReader
    r = PdfReader(p)
    parts = []
    for i, page in enumerate(r.pages, 1):
        tx = (page.extract_text() or "").strip()
        if tx: parts.append(f"--- 第{i}页 ---\n{tx}")
    return "\n".join(parts)

def extract_zip(p):
    with zipfile.ZipFile(p) as z:
        names = z.namelist()
        return "ZIP内容清单:\n" + "\n".join(names)

summary = []
for nid, n in files.items():
    ext = n.get("extension") or "bin"
    if ext in ("mp4", "mov", "png", "jpg"):
        continue
    src = f"work/files/{nid}.{ext}"
    if not os.path.exists(src):
        summary.append({"nodeId": nid, "path": n["path"], "ext": ext, "status": "not_downloaded"})
        continue
    try:
        if ext == "docx": text = extract_docx(src)
        elif ext == "pptx": text = extract_pptx(src)
        elif ext == "xlsx": text = extract_xlsx(src)
        elif ext == "pdf": text = extract_pdf(src)
        elif ext == "zip": text = extract_zip(src)
        else:
            summary.append({"nodeId": nid, "path": n["path"], "ext": ext, "status": "unknown_ext"})
            continue
        with open(f"work/text/{nid}.txt", "w", encoding="utf-8") as f:
            f.write(text)
        summary.append({"nodeId": nid, "path": n["path"], "ext": ext, "status": "ok", "chars": len(text)})
    except Exception as e:
        summary.append({"nodeId": nid, "path": n["path"], "ext": ext, "status": "error", "error": str(e)[:200]})

# 本地3个案例文件
import shutil
locals_map = {
    "local_ryan": "/Users/yangwei/Downloads/261203瑞安五中宿舍报价.xlsx",
    "local_zhsz": "/Users/yangwei/Downloads/综合素质评价产品报价(渠道价).xlsx",
    "local_fjsx": "/Users/yangwei/Downloads/福建实验小学报价清单(1).xlsx",
}
for key, p in locals_map.items():
    try:
        text = extract_xlsx(p)
        with open(f"work/text/{key}.txt", "w", encoding="utf-8") as f:
            f.write(text)
        summary.append({"nodeId": key, "path": p, "ext": "xlsx", "status": "ok", "chars": len(text)})
    except Exception as e:
        summary.append({"nodeId": key, "path": p, "status": "error", "error": str(e)[:200]})

json.dump(summary, open("work/extract_summary.json", "w"), ensure_ascii=False, indent=1)
from collections import Counter
print(Counter(s["status"] for s in summary))
for s in summary:
    if s["status"] not in ("ok",):
        print(s["status"], s.get("ext"), s["path"], s.get("error", ""))
print("total chars:", sum(s.get("chars", 0) for s in summary))