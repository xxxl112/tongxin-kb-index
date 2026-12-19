#!/usr/bin/env python3
"""解析所有报价xlsx -> work/quotes.json"""
import json, re, openpyxl, os

nodes = json.load(open("work/tree.json", encoding="utf-8"))
files = [n for n in nodes if n["nodeType"] == "file" and n.get("extension") == "xlsx"
         and ("报价" in n["name"] or "销售包" in n["name"])]
LOCAL = {
    "local_ryan": "/Users/yangwei/Downloads/261203瑞安五中宿舍报价.xlsx",
    "local_zhsz": "/Users/yangwei/Downloads/综合素质评价产品报价(渠道价).xlsx",
    "local_fjsx": "/Users/yangwei/Downloads/福建实验小学报价清单(1).xlsx",
}

def norm(s):
    return re.sub(r"[\s()()]", "", str(s)) if s is not None else ""

COLMAP = [
    ("module", ["应用模块", "模块", "内容", "套餐"]),
    ("product", ["应用名称", "产品名称", "物料名称", "产品", "名称"]),
    ("func", ["功能参数", "功能简述", "功能参数简介", "产品参数", "参数", "功能描述", "功能"]),
    ("qty", ["数量"]),
    ("unit", ["单位"]),
    ("market_annual", ["市场价年付费", "市场年付费"]),
    ("market_buyout", ["市场价买断价", "市场买断价"]),
    ("channel_annual", ["渠道价年付费", "渠道年付费"]),
    ("channel_buyout", ["渠道价买断价", "渠道买断价"]),
    ("market_unit", ["市场单价", "软件市场价", "市场价", "建议市场单价", "建议市场价"]),
    ("market_total", ["市场总价", "软件市场总价", "市场总价元", "市场金额"]),
    ("channel_unit", ["渠道单价", "软件渠道价", "渠道价", "内部渠道价", "套餐价"]),
    ("channel_total", ["渠道总价", "软件渠道总价", "渠道金额"]),
    ("remark", ["备注", "说明"]),
    ("subtotal", ["小计"]),
    ("seq", ["序号"]),
]

def map_header(row):
    m = {}
    used = set()
    norms = [norm(c) for c in row]
    for field, keys in COLMAP:
        for i, h in enumerate(norms):
            if i in used or not h:
                continue
            if any(h == k or h.startswith(k) for k in keys):
                # 产品名称重复列:第一列归module(若module未定),第二列归product
                if field == "product" and "product" in m:
                    continue
                m[field] = i; used.add(i); break
    return m

def cell(row, i):
    if i is None or i >= len(row): return ""
    v = row[i]
    return "" if v is None else str(v).strip()

def num(s):
    s = s.replace(",", "").replace(",", "")
    try:
        f = float(s)
        return int(f) if f == int(f) else f
    except Exception:
        return s if s else ""

records = []
problems = []

def parse_book(nid, path, src, read_only=True):
    wb = openpyxl.load_workbook(src, data_only=True, read_only=read_only)
    got = 0
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        rows = [r for r in rows if any(v is not None and str(v).strip() for v in r)]
        if not rows: continue
        # find header row: max keyword hits within first 8 rows
        best, bestscore = None, 0
        for ri, r in enumerate(rows[:8]):
            m = map_header(r)
            score = len(m) + (3 if "func" in m else 0) + (3 if ("market_unit" in m or "channel_unit" in m) else 0)
            if score > bestscore:
                best, bestscore = ri, score
        if best is None or bestscore < 4:
            continue
        header0 = rows[best]
        header = header0
        data_start = best + 1
        # 双行表头合并(如“渠道价”下分“渠道单价/渠道总价”)
        if data_start < len(rows):
            nxt = [norm(c) for c in rows[data_start]]
            if any(h in ("渠道单价", "渠道总价", "市场单价", "市场总价") for h in nxt) or any("年付费" in h or "买断价" in h for h in nxt):
                def gv(r, i): return r[i] if i < len(r) and r[i] is not None else None
                header = []
                for i in range(max(len(header0), len(rows[data_start]))):
                    a, b = gv(header0, i), gv(rows[data_start], i)
                    if a is not None and str(a).strip() and b is not None and str(b).strip():
                        header.append(str(a) + str(b))
                    else:
                        header.append(a if a is not None and str(a).strip() else b)
                data_start += 1
        m = map_header(header)
        def fix_buyout(m, hdr):
            ns = [norm(c) for c in hdr]
            for pre, fld in (("market_annual", "market_buyout"), ("channel_annual", "channel_buyout")):
                if pre in m and fld not in m:
                    i = m[pre] + 1
                    if i < len(ns) and "买断价" in ns[i]:
                        m[fld] = i
        fix_buyout(m, header)
        last_mod, last_prod = "", ""
        for r in rows[data_start:]:
            first = cell(r, 0)
            mod = cell(r, m.get("module"))
            prod = cell(r, m.get("product"))
            func = cell(r, m.get("func"))
            mu = num(cell(r, m.get("market_unit")))
            mt = num(cell(r, m.get("market_total")))
            cu = num(cell(r, m.get("channel_unit")))
            ct = num(cell(r, m.get("channel_total")))
            qty = num(cell(r, m.get("qty")))
            unit = cell(r, m.get("unit"))
            rem = cell(r, m.get("remark"))
            if prod in ("软件价格", "硬件价格") or prod.startswith("备注"):
                continue
            if prod in ("产品名称", "物料名称", "应用名称") or mod in ("套餐", "应用模块"):
                nm = map_header(r)
                if len(nm) >= 3:
                    m = nm
                last_mod, last_prod = "", ""
                continue
            label = mod or prod or first
            if re.match(r"^(合计|小计|总计|软件小计|硬件小计|硬件件小计|软件合计|硬件合计)", label):
                records.append(dict(source=nid, path=path, sheet=ws.title, row_type="total",
                                    module=label, product="", func=func, qty=qty, unit=unit,
                                    market_unit=mu, market_total=mt, channel_unit=cu, channel_total=ct, remark=rem))
                got += 1
                continue
            if label.startswith("说明") or (not mod and not prod and not func and mu == "" and cu == "" and mt == "" and ct == ""):
                if label.startswith("说明"):
                    records.append(dict(source=nid, path=path, sheet=ws.title, row_type="note",
                                        module="说明", product="", func=" / ".join(str(v) for v in r if v is not None and str(v).strip()),
                                        qty="", unit="", market_unit="", market_total="", channel_unit="", channel_total="", remark=""))
                continue
            if mod: last_mod = mod
            else: mod = last_mod
            if prod: last_prod = prod
            else: prod = last_prod
            if not prod and not func and mu == "" and cu == "":
                continue
            records.append(dict(source=nid, path=path, sheet=ws.title, row_type="item",
                                module=mod, product=prod or mod, func=func, qty=qty, unit=unit,
                                market_unit=mu, market_total=mt, channel_unit=cu, channel_total=ct, remark=rem,
                                subtotal=num(cell(r, m.get("subtotal"))),
                                channel_annual=num(cell(r, m.get("channel_annual"))),
                                channel_buyout=num(cell(r, m.get("channel_buyout"))),
                                market_annual=num(cell(r, m.get("market_annual"))),
                                market_buyout=num(cell(r, m.get("market_buyout")))))
            got += 1
    wb.close()
    if got == 0:
        problems.append(path)

for n in files:
    src = f'work/files/{n["nodeId"]}.xlsx'
    if os.path.exists(src):
        try:
            before = len(records)
            parse_book(n["nodeId"], n["path"], src)
            if len(records) == before:
                parse_book(n["nodeId"], n["path"], src, read_only=False)
        except Exception as e: problems.append(n["path"] + " ERR:" + str(e)[:100])
for nid, p in LOCAL.items():
    try:
        before = len(records)
        parse_book(nid, p, p)
        if len(records) == before:
            parse_book(nid, p, p, read_only=False)
    except Exception as e: problems.append(p + " ERR:" + str(e)[:100])

json.dump(records, open("work/quotes.json", "w"), ensure_ascii=False, indent=1)
items = [r for r in records if r["row_type"] == "item"]
print(f"records={len(records)} items={len(items)} totals={sum(1 for r in records if r['row_type']=='total')}")
print("no-parse files:", len(problems))
for p in problems: print(" -", p)