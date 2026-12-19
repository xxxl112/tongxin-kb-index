#!/usr/bin/env python3
"""把已提取的文件全文切块入库:SQLite全文检索库 + Excel内容定位索引"""
import json, os, re, sqlite3
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

nodes = json.load(open("work/tree.json", encoding="utf-8"))
byid = {n["nodeId"]: n for n in nodes if n["nodeType"] == "file"}
ocr = json.load(open("work/text/image_ocr.json", encoding="utf-8"))

# 从文件总索引取分类元数据
wb0 = openpyxl.load_workbook("outputs/同心共育知识库_分类与数据索引.xlsx", read_only=True)
ws0 = wb0["文件总索引"]
hdr = [c.value for c in next(ws0.iter_rows(min_row=1, max_row=1))]
meta = {}
for row in ws0.iter_rows(min_row=2, values_only=True):
    d = dict(zip(hdr, row))
    meta[d["nodeId"]] = d
wb0.close()

DB = "outputs/同心共育_全文检索库.db"
if os.path.exists(DB): os.remove(DB)
con = sqlite3.connect(DB)
con.execute("CREATE TABLE files(nodeId TEXT PRIMARY KEY, name TEXT, path TEXT, sector TEXT, module TEXT, cat TEXT, ext TEXT, url TEXT, summary TEXT)")
con.execute("CREATE TABLE chunks(id INTEGER PRIMARY KEY, nodeId TEXT, loc TEXT, text TEXT)")
con.execute("CREATE INDEX idx_chunks_node ON chunks(nodeId)")

for nid, n in byid.items():
    m = meta.get(nid, {})
    con.execute("INSERT INTO files VALUES(?,?,?,?,?,?,?,?,?)",
                (nid, n["name"], n["path"], m.get("板块",""), m.get("模块",""), m.get("用途分类",""),
                 n.get("extension") or "", n.get("docUrl") or n.get("url",""), m.get("内容摘要","")))

chunks = []  # (nid, loc, text)
def add(nid, loc, text):
    text = text.strip()
    if text: chunks.append((nid, loc, text))

for nid, n in byid.items():
    ext = n.get("extension") or ""
    if ext in ("mp4", "mov"):
        add(nid, "视频", f'{n["name"]}(视频文件,未转写音频;所属模块:{meta.get(nid,{}).get("模块","")})')
        continue
    if ext in ("png", "jpg") or nid in ocr:
        if nid in ocr:
            add(nid, "图片OCR", f'【{ocr[nid]["type"]}】{ocr[nid]["summary"]}')
        continue
    p = f"work/text/{nid}.txt"
    if not os.path.exists(p): continue
    t = open(p, encoding="utf-8").read()
    if ext in ("pptx", "pdf"):
        parts = re.split(r"--- (第\d+页) ---", t)
        # parts: [前言, 页码, 内容, 页码, 内容...]
        if len(parts) >= 3:
            for i in range(1, len(parts)-1, 2):
                add(nid, parts[i], parts[i+1])
        else:
            add(nid, "全文", t)
    elif ext == "xlsx":
        sheets = re.split(r"--- SHEET: (.*?) ---", t)
        if len(sheets) >= 3:
            for i in range(1, len(sheets)-1, 2):
                sname = sheets[i]
                for ri, line in enumerate(sheets[i+1].split("\n"), 1):
                    if line.strip():
                        add(nid, f"{sname}!行{ri}", line)
        else:
            for ri, line in enumerate(t.split("\n"), 1):
                if line.strip(): add(nid, f"行{ri}", line)
    elif ext == "docx":
        buf, start, group = [], 1, 1
        lines = [l for l in t.split("\n") if l.strip()]
        for ri, line in enumerate(lines, 1):
            buf.append(line)
            if sum(len(x) for x in buf) > 600:
                add(nid, f"段落组{group}(行{start}-{ri})", "\n".join(buf))
                buf, start, group = [], ri+1, group+1
        if buf: add(nid, f"段落组{group}(行{start}-{len(lines)})", "\n".join(buf))
    else:
        add(nid, "全文", t)

con.executemany("INSERT INTO chunks(nodeId, loc, text) VALUES(?,?,?)", chunks)
con.commit()
print("files:", con.execute("SELECT COUNT(*) FROM files").fetchone()[0],
      "chunks:", con.execute("SELECT COUNT(*) FROM chunks").fetchone()[0],
      "total chars:", con.execute("SELECT SUM(LENGTH(text)) FROM chunks").fetchone()[0])
con.close()

# ---------- Excel 内容定位索引 ----------
XLSX = "outputs/同心共育知识库_分类与数据索引.xlsx"
wb = openpyxl.load_workbook(XLSX)
if "内容定位索引" in wb.sheetnames: del wb["内容定位索引"]
ws = wb.create_sheet("内容定位索引")
headers = ["序号", "文件名", "板块", "模块", "用途分类", "位置(页/表/行/段落)", "内容摘录(前220字)", "nodeId", "链接"]
ws.append(headers)
HF = PatternFill("solid", fgColor="1F4E79"); HFont = Font(color="FFFFFF", bold=True)
for c in ws[1]: c.fill = HF; c.font = HFont
thin = Border(*[Side(style="thin", color="BFBFBF")]*4)
def excerpt(t, kw=None):
    t = re.sub(r"\s+", " ", t)
    return t[:220] + ("..." if len(t) > 220 else "")
for i, (nid, loc, text) in enumerate(chunks, 1):
    m = meta.get(nid, {})
    ws.append([i, m.get("文件名", byid[nid]["name"]), m.get("板块",""), m.get("模块",""),
               m.get("用途分类",""), loc, excerpt(text), nid, m.get("链接","")])
for i, w in enumerate([7, 36, 16, 18, 14, 20, 100, 36, 50], 1):
    ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = Alignment(wrap_text=True, vertical="top")
ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions

ws = wb["查询指南"]
if not any(row[0].value == "十一、全文精确检索" for row in ws.iter_rows(min_row=2)):
    ws.append(["十一、全文精确检索", "文件内部内容已切块入库:1Excel“内容定位索引”表(每个PPT页/Excel行/文档段落组一条,含位置与摘录,可筛选);2同心共育_全文检索库.db(SQLite,含全部原文);3全文搜索.py 工具:python3 全文搜索.py 关键词1 关键词2 [--module 模块] [--cat 用途分类] [--limit N],多关键词默认AND,返回命中文件+位置+上下文片段+原文链接。视频仅按名称索引。"])
    ws.cell(ws.max_row, 2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[ws.max_row].height = 100
wb.save(XLSX)
print("内容定位索引 rows:", len(chunks))

# ---------- MD ----------
MDF = "outputs/同心共育知识库_分类说明.md"
md = open(MDF, encoding="utf-8").read()
add = """
### 全文精确检索(第三批增强)
- **内容定位索引**(Excel新表):文件内部按 PPT页 / Excel工作表行 / 文档段落组 / PDF页 切块,每块含位置、内容摘录、链接,共数千条,可直接筛选定位到"哪一页哪一行"。
- **同心共育_全文检索库.db**:SQLite 数据库,files表(456文件元数据)+ chunks表(全部原文切块),保存完整原文。
- **全文搜索.py**:命令行精确搜索工具。用法:`python3 全文搜索.py 关键词1 关键词2 [--module 模块名] [--cat 用途分类] [--limit 20]`;多关键词默认AND(同块命中),按命中次数与文件名相关度排序,输出文件路径、位置、上下文片段、原文链接。
- 检索链路升级:别名归一 → 意图路由 → **全文搜索定位原文位置** → 报价明细取价 → 场景版本校验。
"""
if "### 全文精确检索" not in md:
    md = md.replace("## 四、覆盖与局限", add + "\n## 四、覆盖与局限")
open(MDF, "w").write(md)
print("done")