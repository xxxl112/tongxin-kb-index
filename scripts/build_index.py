#!/usr/bin/env python3
"""生成最终交付物:分类说明.md + 数据索引.xlsx + 索引.json"""
import json, os, re, hashlib
from collections import defaultdict, Counter
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

OUT = "outputs"
os.makedirs(OUT, exist_ok=True)
nodes = json.load(open("work/tree.json", encoding="utf-8"))
quotes = json.load(open("work/quotes.json", encoding="utf-8"))
ocr = json.load(open("work/text/image_ocr.json", encoding="utf-8"))
files = [n for n in nodes if n["nodeType"] == "file"]
folders = [n for n in nodes if n["nodeType"] == "folder"]

def text_of(nid):
    p = f"work/text/{nid}.txt"
    return open(p, encoding="utf-8").read() if os.path.exists(p) else ""

def clean(t, limit=160):
    t = re.sub(r"--- (SHEET|第\d+页).*?---", "", t)
    t = re.sub(r"\s+", " ", t).strip()
    return t[:limit] + ("..." if len(t) > limit else "")

# ---------- 用途分类 ----------
HARDWARE_WORDS = ["服务器", "闸机", "道闸", "摄像头", "支架", "防雨罩", "读头", "报警终端", "接警", "主机",
                  "硬件", "车牌识别", "人脸前比", "跳绳箱", "柜"]
def classify(n):
    name, ext, path = n["name"], n.get("extension") or "", n["path"]
    if ext in ("mp4", "mov"): return "视频"
    if "二维码" in name or name == "家长操作手册二维码": return "二维码"
    if "一纸禅" in name: return "销售一纸禅"
    if "报价" in name or "销售包" in name:
        if "渠道" in name: return "报价-渠道价"
        if "市场" in name: return "报价-市场价"
        return "报价-综合"
    if "模块清单" in name: return "模块清单"
    if "操作手册" in name: return "操作手册"
    if "建设方案" in name or "解决方案" in name or ("方案" in name and ext in ("docx", "pdf", "pptx")): return "方案"
    if "客户案例" in name or name == "案例": return "客户案例"
    if ext in ("png", "jpg"):
        parent = path.split("/")[-2] if path.count("/") >= 2 else ""
        if parent == "奖卡评价": return "奖卡卡面"
        if any(w in name for w in HARDWARE_WORDS): return "硬件图"
        if "介绍" in name: return "产品介绍图"
        if "报道" in name: return "媒体报道"
        return "图片资料"
    if "介绍" in name or "一纸禅" in name: return "产品介绍"
    if ext == "zip": return "设计素材包"
    if "汇报" in name: return "项目汇报"
    if "告家长书" in name or "说明" in name or "报道链接" in name: return "材料文档"
    return "其他资料"

def sector_of(path):
    parts = path.strip("/").split("/")
    top = parts[0]
    if top.startswith(("01", "02", "03", "04", "05", "06", "07", "08", "09", "10")):
        return top
    if len(parts) == 1: return "00综合总览"
    return top

def module_of(path):
    parts = path.strip("/").split("/")
    if len(parts) >= 3: return parts[-2]
    if len(parts) == 2: return parts[0]
    return "(根目录)"

# ---------- 重复副本检测 ----------
hashmap = defaultdict(list)
for n in files:
    ext = n.get("extension") or "bin"
    if ext in ("mp4", "mov"): continue
    p = f'work/files/{n["nodeId"]}.{ext}'
    if os.path.exists(p):
        h = hashlib.md5(open(p, "rb").read()).hexdigest()
        hashmap[h].append(n["nodeId"])
dup_primary = {}
for h, ids in hashmap.items():
    if len(ids) > 1:
        for i in ids: dup_primary[i] = ids[0]

# ---------- 文件摘要 ----------
quote_count = Counter(r["source"] for r in quotes if r["row_type"] == "item")
def summary_of(n):
    nid, name, ext = n["nodeId"], n["name"], n.get("extension") or ""
    cat = classify(n)
    if nid in ocr: return ocr[nid]["summary"]
    if ext in ("mp4", "mov"): return "视频资料(未转写音频,按名称与所属模块索引)"
    if cat.startswith("报价"):
        return f"报价表,含{quote_count.get(nid,0)}个报价条目(详见报价明细表)"
    if ext == "zip": return clean(text_of(nid), 120)
    t = text_of(nid)
    if not t: return "(无文本内容)"
    return clean(t)

# ---------- 组装文件索引 ----------
file_rows = []
for i, n in enumerate(sorted(files, key=lambda x: x["path"]), 1):
    cat = classify(n)
    dup = dup_primary.get(n["nodeId"])
    dup_note = ""
    if dup:
        primary = next(x for x in files if x["nodeId"] == dup)
        dup_note = "重复副本" if dup != n["nodeId"] else "主副本"
        if dup != n["nodeId"]: dup_note += f"(同{primary['path']})"
    file_rows.append({
        "序号": i, "板块": sector_of(n["path"]), "模块": module_of(n["path"]),
        "文件名": n["name"], "格式": n.get("extension") or "未知", "用途分类": cat,
        "内容摘要": summary_of(n), "副本标记": dup_note,
        "知识库路径": n["path"], "nodeId": n["nodeId"],
        "链接": n.get("docUrl") or n.get("url"),
    })

# ---------- 模块索引 ----------
mod_files = defaultdict(list)
for n in files:
    key = (sector_of(n["path"]), module_of(n["path"]))
    mod_files[key].append(n)
mod_rows = []
for (sec, mod), ns in sorted(mod_files.items()):
    cats = defaultdict(list)
    for n in ns: cats[classify(n)].append(n["name"])
    def join(k): return ";".join(cats.get(k, []))
    mod_rows.append({
        "板块": sec, "模块": mod, "文件数": len(ns),
        "产品介绍/方案": join("产品介绍") + (";" + join("方案") if cats.get("方案") else "") + (";" + join("产品介绍图") if cats.get("产品介绍图") else ""),
        "报价-市场价": join("报价-市场价"), "报价-渠道价": join("报价-渠道价"), "报价-综合": join("报价-综合"),
        "销售一纸禅": join("销售一纸禅"), "客户案例": join("客户案例"),
        "视频": join("视频"), "操作手册": join("操作手册"),
        "其他": ";".join(sum([cats.get(k, []) for k in ("硬件图", "奖卡卡面", "二维码", "图片资料", "设计素材包", "项目汇报", "材料文档", "媒体报道", "模块清单", "其他资料")], [])),
    })

# ---------- 报价明细 ----------
src_node = {n["nodeId"]: n for n in files}
def price_rows(rtype):
    rows = []
    for r in quotes:
        if r["row_type"] != rtype: continue
        src = r["source"]
        if src in src_node:
            sec, mod = sector_of(r["path"]), module_of(r["path"])
            fname = src_node[src]["name"]
            link = src_node[src].get("docUrl", "")
        else:
            sec, mod = "本地案例", os.path.basename(r["path"])
            fname = os.path.basename(r["path"]); link = ""
        rows.append({
            "来源文件": fname, "板块": sec, "目录模块": mod, "工作表": r["sheet"],
            "应用模块": r["module"], "产品/应用": r["product"],
            "功能摘要": clean(r["func"], 200),
            "数量": r["qty"], "单位": r["unit"],
            "市场单价": r["market_unit"], "市场总价": r["market_total"],
            "渠道单价": r["channel_unit"], "渠道总价": r["channel_total"],
            "市场年付费": r.get("market_annual", ""), "市场买断价": r.get("market_buyout", ""),
            "渠道年付费": r.get("channel_annual", ""), "渠道买断价": r.get("channel_buyout", ""),
            "套餐小计": r.get("subtotal", ""), "备注": r["remark"], "来源链接": link,
        })
    return rows
item_rows = price_rows("item")
total_rows = price_rows("total")
note_rows = [r for r in quotes if r["row_type"] == "note"]

# ---------- 写 Excel ----------
wb = openpyxl.Workbook()
HDR_FILL = PatternFill("solid", fgColor="1F4E79")
HDR_FONT = Font(color="FFFFFF", bold=True, size=11)
def write_sheet(ws, headers, rows, widths):
    ws.append(headers)
    for c in ws[1]:
        c.fill = HDR_FILL; c.font = HDR_FONT
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for row in rows:
        ws.append([row.get(h, "") for h in headers])
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

guide = [
    ["一、知识库概况", "钉钉知识库「同心共育产品介绍」(workspaceId: R2PmK0oDnLO9WGvp),共567个节点:456个文件、111个文件夹。文件构成:pptx 128、xlsx 156、docx 11、pdf 19、png 86、jpg 3、mp4 46、mov 4、zip 2、其他1。"],
    ["二、要清单给清单", "最新模块清单→根目录《20261204模块清单.docx》;全量应用+功能+价格汇总→《1117AI数智校园销售包(报价).xlsx》的“1.应用清单(汇总)”表;中学职教版整体清单→《智慧校园报价清单(中学、职教版)》市场价/渠道价两个文件;十大板块总览→根目录《十大模块.png》。"],
    ["三、要方案给方案", "整体建设方案→《智慧校园(中学、职校版)/智慧校园建设方案(中学、职教版).docx》;单模块方案→各模块文件夹内“产品介绍.pptx”;局端/区域方案→“局端PPT”文件夹(单位006、单位012区电子校徽考勤&安防、足球建设项目等);电子校徽专项方案→《【同心共育】AI智能校徽方案0521》docx/pdf;AI情绪识别部署方案→04身心健康/AI心理健康/AI情绪识别。"],
    ["四、要报价给报价", "单模块报价→各模块文件夹内“XX产品报价(市场价)/(渠道价).xlsx”,本索引“报价明细”表已结构化全部1407条报价;综合套餐→《综合素质评价产品报价(市场价/渠道价)》(含套餐1-4)、《1117AI数智校园销售包(报价)》、《智慧校园报价清单(中学、职教版)》;AI体育分普惠版/旗舰版/全产品多套报价;电子校徽有单品报价+套餐内部渠道报价。"],
    ["五、价格口径", "1.软件多为年付费(元/年),部分支持5年买断(买断价≈5×年价,备注会标明);2.渠道价约为市场价6折(个别例外,以表内实际值为准);3.硬件为一次性单价(元/台/个);4.钉钉接口费:市场2980/渠道1000,不使用钉钉平台则免收,不支持买断;5.综合素质评价说明:软件批量选购可单独申请套餐优惠,校端最高配置29800元/年/校区;6.特色五育卡:市场0.1元/张,10000张起订;7.系统对接费(海康/大华)8000元为预估价。"],
    ["六、查询规则", "1.按“模块索引”表定位模块→找到对应报价/方案/介绍文件;2.按“报价明细”表筛选模块或产品名直接取价(注意区分市场/渠道、年付/买断、工作表套餐);3.同名文件在多个文件夹出现时为同一内容副本(见文件总索引“副本标记”),报价一致,任取其一;4.所有文件链接可直接打开钉钉原文核对。"],
    ["七、覆盖说明", "319个文档(docx/xlsx/pptx/pdf/zip)已全文提取;90张图片已OCR识别入索引;50个视频(mp4/mov)未转写音频,仅按名称与模块索引;“12.4培训内容”文件夹下全部为空目录;“05教务管理/周行事历”为空文件夹。3个本地案例文件(瑞安五中宿舍、综合素质评价渠道价、福建实验小学)已并入报价明细,板块标记为“本地案例”。"],
    ["八、本地案例要点", "瑞安五中宿舍报价:学生考勤请假5980/2980+宿舍管理7800/3120+海康大华对接费8000(预估)+钉钉接口费2980/1000,合计市场24760/渠道15100。福建实验小学:低代码平台9980/6986+物品采购1000/700+设备报修2000/1400+功能室申请2000/1400+教师发展9800/5880+家访2980/1788+钉钉接口费2980/1000,合计市场20760/渠道12168。综合素质评价(渠道价)本地版含套餐1-4及配置应用汇总,软件小计渠道38688.07/市场67160.1(5年),硬件选配积分兑换柜20860/29800、电子班牌2436/3480、扫码读头490/700。"],
]
ws = wb.active; ws.title = "查询指南"
ws.append(["条目", "说明"])
for c in ws[1]: c.fill = HDR_FILL; c.font = HDR_FONT
for r in guide: ws.append(r)
ws.column_dimensions["A"].width = 22; ws.column_dimensions["B"].width = 130
for row in ws.iter_rows(min_row=2):
    row[1].alignment = Alignment(wrap_text=True, vertical="top")
    row[0].alignment = Alignment(vertical="top")
    ws.row_dimensions[row[0].row].height = 90

write_sheet(wb.create_sheet("文件总索引"),
    ["序号", "板块", "模块", "文件名", "格式", "用途分类", "内容摘要", "副本标记", "知识库路径", "nodeId", "链接"],
    file_rows, [6, 16, 18, 38, 8, 14, 70, 24, 50, 36, 55])
write_sheet(wb.create_sheet("模块索引"),
    ["板块", "模块", "文件数", "产品介绍/方案", "报价-市场价", "报价-渠道价", "报价-综合", "销售一纸禅", "客户案例", "视频", "操作手册", "其他"],
    mod_rows, [16, 20, 8, 45, 32, 32, 30, 28, 30, 26, 22, 45])
write_sheet(wb.create_sheet("报价明细"),
    ["来源文件", "板块", "目录模块", "工作表", "应用模块", "产品/应用", "功能摘要", "数量", "单位",
     "市场单价", "市场总价", "渠道单价", "渠道总价", "市场年付费", "市场买断价", "渠道年付费", "渠道买断价", "套餐小计", "备注", "来源链接"],
    item_rows, [34, 16, 18, 14, 20, 22, 60, 7, 7, 11, 11, 11, 11, 11, 11, 11, 11, 10, 30, 50])
write_sheet(wb.create_sheet("报价合计与说明"),
    ["来源文件", "板块", "目录模块", "工作表", "应用模块", "产品/应用", "功能摘要", "数量", "单位",
     "市场单价", "市场总价", "渠道单价", "渠道总价", "市场年付费", "市场买断价", "渠道年付费", "渠道买断价", "套餐小计", "备注", "来源链接"],
    total_rows, [34, 16, 18, 14, 20, 22, 60, 7, 7, 11, 11, 11, 11, 11, 11, 11, 11, 10, 30, 50])
ws = wb.create_sheet("报价表说明行")
ws.append(["来源文件", "说明原文"])
for c in ws[1]: c.fill = HDR_FILL; c.font = HDR_FONT
for r in note_rows:
    ws.append([os.path.basename(r["path"]), r["func"]])
ws.column_dimensions["A"].width = 45; ws.column_dimensions["B"].width = 120
for row in ws.iter_rows(min_row=2): row[1].alignment = Alignment(wrap_text=True, vertical="top")

local_rows = [r for r in item_rows if r["板块"] == "本地案例"]
write_sheet(wb.create_sheet("本地案例报价"),
    ["来源文件", "板块", "目录模块", "工作表", "应用模块", "产品/应用", "功能摘要", "数量", "单位",
     "市场单价", "市场总价", "渠道单价", "渠道总价", "市场年付费", "市场买断价", "渠道年付费", "渠道买断价", "套餐小计", "备注", "来源链接"],
    local_rows, [34, 16, 18, 14, 20, 22, 60, 7, 7, 11, 11, 11, 11, 11, 11, 11, 11, 10, 30, 50])

xlsx_path = f"{OUT}/同心共育知识库_分类与数据索引.xlsx"
wb.save(xlsx_path)

# ---------- JSON 索引 ----------
index = {
    "meta": {"知识库": "同心共育产品介绍", "workspaceId": "R2PmK0oDnLO9WGvp",
             "空间链接": "https://alidocs.dingtalk.com/i/spaces/R2PmK0oDnLO9WGvp/overview",
             "节点总数": len(nodes), "文件数": len(files), "文件夹数": len(folders),
             "报价条目数": len(item_rows), "生成日期": "2026-12-19"},
    "files": file_rows, "modules": mod_rows,
    "quotes": item_rows, "quote_totals": total_rows,
    "quote_notes": [{"来源": os.path.basename(r["path"]), "说明": r["func"]} for r in note_rows],
    "image_ocr": ocr,
}
json.dump(index, open(f"{OUT}/同心共育知识库_索引.json", "w"), ensure_ascii=False, indent=1)

# ---------- 分类说明 MD ----------
sec_count = Counter(r["板块"] for r in file_rows)
cat_count = Counter(r["用途分类"] for r in file_rows)
md = []
md.append("# 同心共育知识库 · 分类体系与数据索引说明\n")
md.append(f"> 知识库:[同心共育产品介绍](https://alidocs.dingtalk.com/i/spaces/R2PmK0oDnLO9WGvp/overview) | 盘点日期:2026-12-19 | 节点 {len(nodes)} 个(文件 {len(files)}、文件夹 {len(folders)})\n")
md.append("## 一、分类体系(两级)\n")
md.append("**第一级:业务板块(12个)**\n")
md.append("| 板块 | 文件数 | 说明 |")
md.append("|---|---|---|")
sec_desc = {
 "00综合总览": "根目录:模块清单、销售包报价、操作手册链接、十大模块图、开通指引、教师助手/AI落地/数智校园总介绍PPT",
 "01校园大脑": "学生档案、教师发展系统、校园大脑(驾驶舱/画像)",
 "02平安校园": "AI行为分析、AI防欺凌、场馆预约、学生接送、学生考勤请假、安心接、放学管理、晨午检、智慧访客",
 "03德育成长(综合评价)": "点评学生、奖卡评价、值周管理、学生争章、学生荣誉、电子奖状、综合素质报告单、成长档案、问卷调研、成绩管理/分析、体质健康、综合实践活动、电子班牌、积分商城/兑换柜等",
 "04身心健康": "笑脸墙、AI体育(普惠/旗舰)、AI心理健康(测评/情绪识别)、AI成长分析",
 "05教务管理": "课表调代课、选课系统、点名系统、值日巡视、教师巡课、教师档案/考勤/积分、奖项登记、教育百问、电子签、评价管理系统",
 "06教学教研": "AI循证教研、AI作业批改、AI作文批改、云上课堂、项目化学习、听评课、成绩分析、无纸化测评、课堂笔记、课业检查",
 "07家校共育": "家有读书郎、新劳动教育、练习比拼(慧问慧答)",
 "08行政办公": "大事记、空间管理",
 "09后勤服务": "宿舍管理/点评、智慧食堂(套餐制/AB餐)、校园付阳光餐费、校园活动室、每日食谱、膳食配送、校服订购、车辆管理(停车)",
 "10智慧物联": "亲情通话、体育用品柜、双面智能柜、总务柜、手机柜、电子校徽、电子班牌、积分兑换柜、蓝牙跳绳及跳绳柜",
 "智慧校园(中学、职校版)": "中学职教版整体:产品介绍PPT+建设方案docx+报价清单(市场/渠道)",
 "局端PPT": "教育局/区域级方案:单位014区区域平台、单位012区校徽考勤&安防、课表调代课、新劳动、校服、足球项目",
 "出入人员管理": "出入人员管理产品介绍+报价(市场/渠道)",
 "案例": "案例合集PPT+PDF",
 "12.4培训内容": "培训目录骨架(当前全部为空文件夹)",
 "本地案例": "3个本地报价案例文件(瑞安五中宿舍、综合素质评价渠道价、福建实验小学)",
}
for sec, cnt in sorted(sec_count.items()):
    md.append(f"| {sec} | {cnt} | {sec_desc.get(sec,'')} |")
md.append("\n**第二级:资料用途(每个模块文件夹内按用途归类)**\n")
md.append("| 用途 | 数量 | 查询场景 |")
md.append("|---|---|---|")
cat_use = {"报价-市场价": "对外报价", "报价-渠道价": "渠道/内部报价", "报价-综合": "销售包/套餐/全产品报价",
 "产品介绍": "要方案/讲产品", "方案": "建设方案/解决方案", "销售一纸禅": "快速销售话术", "客户案例": "案例佐证",
 "视频": "宣传/演示(未转写)", "操作手册": "实施/使用指引", "硬件图": "硬件选型", "奖卡卡面": "定制卡面参考",
 "模块清单": "要清单", "产品介绍图": "图片版介绍", "二维码": "入口", "图片资料": "其他图片", "设计素材包": "成长档案设计素材",
 "项目汇报": "项目汇报PPT", "材料文档": "告家长书/说明/报道链接", "媒体报道": "媒体佐证", "其他资料": "其他"}
for cat, cnt in sorted(cat_count.items(), key=lambda x: -x[1]):
    md.append(f"| {cat} | {cnt} | {cat_use.get(cat,'')} |")
md.append("\n## 二、数据索引使用方法\n")
md.append("1. **要清单** → 《20261204模块清单.docx》(最新)、《1117AI数智校园销售包(报价).xlsx》应用清单汇总表、《智慧校园报价清单(中学、职教版)》。")
md.append("2. **要方案** → 整体《智慧校园建设方案(中学、职教版).docx》;单模块看各文件夹“产品介绍”PPT;局端看“局端PPT”文件夹。")
md.append("3. **要报价** → 直接查索引Excel“报价明细”表(1407条,含市场/渠道、年付/买断、数量单位、备注、来源链接),或按“模块索引”定位原始报价文件。")
md.append("4. **核价口径** → 渠道价≈市场价6折;软件年付为主、部分支持5年买断;钉钉接口费不用钉钉则免收;综合素质评价校端最高配置29800元/年/校区;五育卡0.1元/张、10000张起订。")
md.append("5. **去重** → 同一文件常出现在多个模块文件夹(如学生考勤请假同时在02平安校园与03德育成长),内容完全一致,文件总索引已标注主副本/重复副本。")
md.append("\n## 三、交付文件\n")
md.append("| 文件 | 内容 |")
md.append("|---|---|")
md.append("| 同心共育知识库_分类与数据索引.xlsx | 查询指南 / 文件总索引(456) / 模块索引 / 报价明细(1407) / 报价合计与说明 / 报价表说明行 / 本地案例报价 |")
md.append("| 同心共育知识库_索引.json | 机器可读完整索引(文件+模块+报价+图片OCR),供后续自动查询 |")
md.append("| 同心共育知识库_分类说明.md | 本说明 |")
md.append("\n## 四、覆盖与局限\n")
md.append("- 319个文档(docx/xlsx/pptx/pdf/zip)已全文提取;5个超大PPT(内嵌视频,0.5–1.2GB)已用临时链接下载并提取全部幻灯片文字。")
md.append("- 90张图片已OCR识别(含销售一纸禅、客户案例长图、奖卡卡面、硬件图)。")
md.append("- 50个视频(mp4/mov)未转写音频,仅按名称与所属模块索引;如需视频内容摘要可另行处理。")
md.append("- “12.4培训内容”下全部为空文件夹;“05教务管理/周行事历”为空文件夹。")
md.append("- 报价以知识库原始文件为准,索引生成后若原文件更新需重新同步。")
open(f"{OUT}/同心共育知识库_分类说明.md", "w").write("\n".join(md))

print("files:", len(file_rows), "modules:", len(mod_rows), "quote items:", len(item_rows), "totals:", len(total_rows), "notes:", len(note_rows))
print("dup groups:", sum(1 for v in hashmap.values() if len(v) > 1))
print("saved:", xlsx_path)