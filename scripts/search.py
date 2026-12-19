#!/usr/bin/env python3
"""同心共育知识库全文精确搜索工具
用法: python3 全文搜索.py 关键词1 [关键词2 ...] [--module 模块] [--cat 用途分类] [--limit N] [--or]
多关键词默认 AND(同一内容块内全部命中);--or 改为任一命中。
输出: 命中文件 / 位置 / 上下文片段 / 原文链接。
"""
import sqlite3, os, sys, re, argparse

_HERE = os.path.dirname(os.path.abspath(__file__))
_CANDS = [
    os.path.join(_HERE, "同心共育_全文检索库.db"),
    os.path.join(_HERE, "..", "data", "同心共育_全文检索库.db"),
    os.path.join(os.getcwd(), "data", "同心共育_全文检索库.db"),
]
DB = next((p for p in _CANDS if os.path.exists(p)), _CANDS[1])
DB = os.path.normpath(DB)

def snippet(text, kws, width=70):
    pos = []
    for kw in kws:
        i = text.find(kw)
        if i >= 0: pos.append(i)
    if not pos: return re.sub(r"\s+", " ", text)[:width*2]
    c = min(pos)
    s = max(0, c - width//2)
    out = re.sub(r"\s+", " ", text[s:s+width*2])
    return ("..." if s > 0 else "") + out + "..."

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("keywords", nargs="+")
    ap.add_argument("--module", default=None)
    ap.add_argument("--cat", default=None)
    ap.add_argument("--limit", type=int, default=15)
    ap.add_argument("--or", dest="or_mode", action="store_true")
    a = ap.parse_args()
    if not os.path.exists(DB):
        print("未找到检索库:", DB); sys.exit(1)
    con = sqlite3.connect(DB)
    sql = "SELECT c.nodeId, c.loc, c.text, f.name, f.path, f.module, f.cat, f.url FROM chunks c JOIN files f ON c.nodeId=f.nodeId WHERE 1=1"
    params = []
    if a.module:
        sql += " AND (f.module LIKE ? OR f.path LIKE ?)"; params += [f"%{a.module}%", f"%{a.module}%"]
    if a.cat:
        sql += " AND f.cat LIKE ?"; params.append(f"%{a.cat}%")
    rows = con.execute(sql, params).fetchall()
    kws = a.keywords
    results = []
    for nid, loc, text, name, path, mod, cat, url in rows:
        hits = [text.count(kw) for kw in kws]
        namehits = [name.count(kw) + path.count(kw) for kw in kws]
        if a.or_mode:
            if sum(hits) + sum(namehits) == 0: continue
        else:
            if any(h == 0 and nh == 0 for h, nh in zip(hits, namehits)): continue
        score = sum(hits) * 2 + sum(namehits) * 5 + (3 if any(kw in name for kw in kws) else 0)
        results.append((score, name, path, mod, cat, loc, text, url))
    results.sort(key=lambda r: -r[0])
    if not results:
        print("无命中。建议:换别名(见索引Excel别名同义词表)、减少关键词、或用 --or。")
        return
    print(f"命中 {len(results)} 个内容块,显示前 {min(a.limit, len(results))} 条(关键词: {' '.join(kws)})\n")
    for i, (score, name, path, mod, cat, loc, text, url) in enumerate(results[:a.limit], 1):
        print(f"[{i}] {path}  | {loc} | {cat} | 相关度{score}")
        print(f"    {snippet(text, kws)}")
        print(f"    原文: {url}\n")

if __name__ == "__main__":
    main()