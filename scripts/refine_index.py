#!/usr/bin/env python3
"""细化增强索引:功能关键词索引/模块价格速查/学校案例反查/模块关联/别名扩充"""
import json, os, re
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

XLSX = "outputs/同心共育知识库_分类与数据索引.xlsx"
JSONF = "outputs/同心共育知识库_索引.json"
MDF = "outputs/同心共育知识库_分类说明.md"

nodes = json.load(open("work/tree.json", encoding="utf-8"))
byid = {n["nodeId"]: n for n in nodes if n["nodeType"] == "file"}
ocr = json.load(open("work/text/image_ocr.json", encoding="utf-8"))
idx = json.load(open(JSONF, encoding="utf-8"))
raw = json.load(open("work/quotes.json", encoding="utf-8"))

corpus = {}
for nid in byid:
    p = f"work/text/{nid}.txt"
    if os.path.exists(p):
        corpus[nid] = open(p, encoding="utf-8").read()

def module_of(path):
    parts = path.strip("/").split("/")
    if len(parts) >= 3: return parts[-2]
    if len(parts) == 2: return parts[0]
    return "(根目录)"

# ---------- A. 功能关键词索引 ----------
FEATURES = [
 ("AI评语/期末评语批量生成", "综合素质报告单(含期末评价AI评语)"),
 ("宠物孵化/领养宠物/徽章", "点评学生"),
 ("安静小森林/早读小树/监考时钟", "教师助手"),
 ("远程喊话/掌上看班/留言板", "教师助手"),
 ("接龙抽选/随机抽选/计时器", "点评学生/教师助手/点名系统"),
 ("流动红旗/值周大屏/值周周报", "值周管理"),
 ("五育卡/扫码加分/卡片重置", "奖卡评价"),
 ("区块链积分卡", "奖卡评价"),
 ("奖章配额/手动颁章/争章活动", "学生争章"),
 ("荣誉审批/家长提交荣誉", "学生荣誉"),
 ("电子证书/签章/证书模板库", "电子奖状"),
 ("问卷/民主评议/学生互评", "问卷调研"),
 ("成长档案/校长寄语/五育雷达图", "成长档案手册/综合素质评价"),
 ("体测数据/肺活量/坐位体前屈", "体质健康"),
 ("联考/校考/成绩等级配置", "成绩管理"),
 ("成绩走势/排名走势图", "成绩管理/成绩分析"),
 ("打卡任务/成果广场/精华展示", "综合实践活动/新劳动教育"),
 ("劳动清单/劳动打卡", "新劳动教育"),
 ("周界入侵/人群聚集/重点人员布控", "AI行为分析(校园安防)"),
 ("可疑徘徊/奔跑追逐/猫鼠检测", "AI行为分析(校园安防)"),
 ("轨迹追踪/历史轨迹查询", "AI行为分析(校园安防)"),
 ("呼救声识别/SOS一键报警/双向对讲", "AI防欺凌"),
 ("报警地图定位/联动视频监控", "AI防欺凌"),
 ("访客码/黑名单提醒/被访人审批", "智慧访客"),
 ("场馆预约/闸机联动/黑名单", "场馆预约"),
 ("延迟接送/等候教室", "安心接"),
 ("分批放学/留堂通知", "放学管理"),
 ("接送请求/车辆入校/人脸验证", "学生接送系统"),
 ("晨午检/健康上报/异常自动统计", "晨午检"),
 ("刷脸考勤/考勤标语/带照片通知", "学生考勤请假"),
 ("门禁权限组/请假OA审批", "学生考勤请假"),
 ("无感考勤/人脸前比/算法盒子", "学生考勤请假/宿舍管理"),
 ("归离寝/晚出晚归/床位可视化", "宿舍管理"),
 ("宿舍评比/流动红旗宿舍", "宿舍点评"),
 ("调代课/无课教师筛选/课前提醒", "课表调代课"),
 ("课表一键导入/冲突处理/课时统计", "课表调代课"),
 ("走班选课/沿用上学期数据", "选课系统"),
 ("课堂点名/自定义点名册/研学点名", "点名系统"),
 ("值日巡视/值日区域", "值日巡视"),
 ("教师巡课", "教师巡课"),
 ("教师PK/考核聚类诊断/专业标准评估", "教师发展系统"),
 ("教师档案/字段自定义/审核流程", "教师发展系统/教师档案"),
 ("教师积分/积分排名考核", "教师积分系统"),
 ("教师考勤请假", "教师考勤"),
 ("奖项登记/获奖统计", "奖项登记"),
 ("教育百问/操作指引问答", "教育百问"),
 ("电子签/签署流程", "电子签"),
 ("评价管理系统", "评价管理系统"),
 ("AI循证教研/课堂观察数据", "AI循证教研"),
 ("听评课/听课记录", "听评课"),
 ("AI作业批改", "AI作业批改"),
 ("作文批改/能力画像/分层指导", "AI作文批改"),
 ("作文讲评/大屏讲评", "AI作文批改/教师助手"),
 ("双师课堂/同步课堂/云上备课", "云上课堂"),
 ("项目化学习/PBL", "项目化学习"),
 ("无纸化测评", "无纸化测评"),
 ("课堂笔记/A1听记/会议纪要", "课堂笔记"),
 ("课业检查/作业提交统计", "课业检查"),
 ("心理测评/预警/心理档案", "AI心理健康"),
 ("情绪识别/情绪看板/情感树洞", "AI心理健康"),
 ("孤独预警/社交力/成长报告", "AI成长分析"),
 ("跳绳计数/跳绳比赛/引体向上", "AI体育"),
 ("阳光跑圈/检录点/体锻屏", "AI体育"),
 ("体测小站/体质测试套装", "AI体育"),
 ("笑脸墙/3D模式/动态模式", "笑脸墙"),
 ("刷脸取餐/在线选餐/营养分析", "智慧食堂(套餐制)"),
 ("贫困生无感补贴/备餐浪费", "智慧食堂(套餐制)"),
 ("AB餐/套餐制", "智慧食堂(套餐制)"),
 ("阳光餐费/亲子小荷包/吃一顿扣一顿", "校园付阳光餐食材料"),
 ("取消餐费预缴/缴费升级", "校园付阳光餐食材料"),
 ("每日食谱/从业人员健康证", "每日食谱"),
 ("膳食配送/中央厨房", "膳食配送"),
 ("校服订购", "校服订购"),
 ("车牌识别/道闸/余位显示", "车辆管理(停车系统)"),
 ("功能室申请/场地冲突检测", "校园活动室/低代码应用"),
 ("物品采购/设备报修/工单流转", "低代码应用(福建实验小学案例)"),
 ("家访邀约/电子签字/家访统计", "家访(福建实验小学案例)"),
 ("亲子阅读/读书郎", "家有读书郎"),
 ("在线答题/慧答/排行榜", "练习比拼(慧问慧答)"),
 ("公文流转/用章管理/会议管理", "OA办公/低代码平台"),
 ("驾驶舱/学校画像/教师画像/学生画像", "校园大脑"),
 ("学生档案/人脸录入/班级数据下载", "学生档案/成长档案手册"),
 ("大事记/存档画册/事件上报", "大事记"),
 ("空间管理", "空间管理"),
 ("校徽考勤/减速带/地感天线/读卡器", "电子校徽"),
 ("话机班牌/放学LED屏/语音模块", "电子校徽/电子班牌"),
 ("班牌/刷卡/NFC/班级课表展示", "电子班牌"),
 ("亲情通话/可视电话", "亲情通话"),
 ("手机存放/手机柜", "手机柜"),
 ("体育用品借还/篮球柜", "体育用品柜"),
 ("失物招领/智能储物", "总务柜/双面智能柜"),
 ("积分兑换/刷脸兑换/货道", "积分兑换柜"),
 ("商品兑换/积分订单/支付宝支付", "积分商城"),
 ("智能体市场/深度思考/token用量", "AI智能体"),
 ("统一认证/钉钉人脸库/组织同步", "智能管理中枢"),
 ("语音点评/语音请假/AI助理", "AI助理"),
 ("低代码/表单设计/拖拽搭建", "低代码平台"),
 ("出入人员管理", "出入人员管理"),
]
feat_rows = []
for kw, mod in FEATURES:
    terms = re.split(r"[/、]", kw)
    hits = []
    for nid, t in corpus.items():
        if any(term in t for term in terms if len(term) >= 2):
            hits.append(nid)
    # 优先期望模块下的文件
    def score(nid):
        p = byid[nid]["path"]
        return 0 if any(m in p for m in re.split(r"[/、]", mod)) else 1
    hits.sort(key=lambda nid: (score(nid), byid[nid]["path"]))
    primary = ";".join(byid[h]["path"] for h in hits[:2]) if hits else "(语料未命中,按模块目录定位)"
    others = len(hits)
    feat_rows.append([kw, mod, primary, f"共{others}个文件命中"])

# ---------- B. 模块价格速查卡 ----------
SECTORS = {"平安校园","德育成长","校园安全","教务管理","OA办公","平台底座","AI智能安防","校园大脑","身心健康","教学教研","家校共育","行政办公","后勤服务","智慧物联","综合素质评价"}
srcpath = {n["nodeId"]: n["path"] for n in byid.values()}
price_map = defaultdict(dict)
for r in raw:
    if r["row_type"] != "item": continue
    mod, prod = r["module"], r["product"]
    if prod == "综合素质评价": key = mod
    elif mod in SECTORS or not mod: key = prod
    else: key = mod or prod
    if not key or key in ("硬件价格","软件价格") or key.startswith("备注"): continue
    path = srcpath.get(r["source"], r["path"])
    fname = os.path.basename(path)
    def add(ptype, mu, cu, unit, note=""):
        if mu in ("", None) and cu in ("", None): return
        k = (ptype, mu, cu, unit)
        if k not in price_map[key]:
            price_map[key][k] = {"sources": set(), "note": note}
        price_map[key][k]["sources"].add(fname)
    if r.get("market_annual") not in ("", None) or r.get("channel_annual") not in ("", None):
        add("软件年付", r.get("market_annual"), r.get("channel_annual"), "年")
        add("软件买断", r.get("market_buyout"), r.get("channel_buyout"), "套")
    elif r["unit"] == "年":
        add("软件年付", r["market_unit"], r["channel_unit"], "年")
    elif r["unit"] == "路":
        add("软件按路", r["market_unit"], r["channel_unit"], "路")
    elif r["unit"] in ("台","个","套","张","块","组","米","项"):
        add("硬件/一次性", r["market_unit"], r["channel_unit"], r["unit"])
    else:
        add("其他", r["market_unit"], r["channel_unit"], r["unit"])
price_rows = []
for key in sorted(price_map):
    for (ptype, mu, cu, unit), v in sorted(price_map[key].items(), key=lambda kv: (kv[0][0], str(kv[0][1]), str(kv[0][2]), kv[0][3])):
        srcs = sorted(v["sources"])
        price_rows.append([key, ptype, mu if mu != "" else "—", cu if cu != "" else "—", unit,
                           ";".join(srcs[:3]) + ("等" if len(srcs) > 3 else "")])

# ---------- C. 学校案例反查表 ----------
SCHOOL_RE = re.compile(r"[\u4e00-\u9fa5A-Za-z0-9()()·]{2,22}?(?:小学|中学|学校|幼儿园|教育局|中等专业学校|学校074|教育集团)")
case_sources = {}
for nid, n in byid.items():
    if "案例" in n["name"] or "案例" in n["path"] or "汇报" in n["name"] or "报告单" in n["path"]:
        if nid in corpus: case_sources[nid] = corpus[nid]
school_map = defaultdict(lambda: {"mods": set(), "files": set(), "facts": []})
def add_school(name, mod, fname, fact=""):
    name = name.strip(":: ,,。、()() ")
    if len(name) < 4 or len(name) > 30: return
    if any(b in name for b in ["智慧校园","未来智慧","同心共育","数智校园","学校名称","展示学校","应用学校","学校:"]): return
    if re.match(r"^(上传|不同|中小|各|该|本|全|每|所|相关|目标|示范|试点|合作|入驻|项目|基地|成员|联盟|农村|城市|薄弱|优质|品牌|集团|特色|实验|智慧|未来|同心|数智|部分|多数|少数|其他|更多|许多|很多|所有|一切|广大|各级|各类|各种|为|让|使|帮|给|对|向|从|到|在|了解|孩子|家长|学生|老师|教师)", name): return
    if name in ("学校","小学校","中学校","大学校","幼儿园学校"): return
    s = school_map[name]
    s["mods"].add(mod); s["files"].add(fname)
    if fact and len(s["facts"]) < 2: s["facts"].append(fact)
for nid, summ in ocr.items():
    if nid not in byid: continue
    n = byid[nid]
    if summ["type"] in ("客户案例","客户案例长图","报告单样例","媒体报道","公告文件"):
        for m in SCHOOL_RE.finditer(summ["summary"]):
            add_school(m.group(0), module_of(n["path"]), n["name"], summ["summary"][:100])
for nid, t in case_sources.items():
    n = byid[nid]
    for m in SCHOOL_RE.finditer(t):
        add_school(m.group(0), module_of(n["path"]), n["name"])
school_rows = []
for name in sorted(school_map):
    s = school_map[name]
    school_rows.append([name, "、".join(sorted(s["mods"]))[:80], ";".join(sorted(s["files"]))[:120],
                        " / ".join(s["facts"])[:160]])

# ---------- D. 模块关联关系 ----------
RELATIONS = [
 ("教师助手", "内置应用(另行付费)", "点评学生、奖卡点评、校园值周、智慧食堂、积分商城、作文讲评、课业检查、慧答、点名系统", "教师助手产品介绍.pptx第9页"),
 ("学生考勤请假", "关联", "笑脸墙(刷脸照片自动上墙)、门禁权限组、值周管理(迟到自动扣分需考勤设备)", "学生考勤报价功能参数/值周管理报价"),
 ("点评学生", "积分下游", "积分商城(分值换算成长积分)、积分兑换柜(线下兑换)", "积分商城/兑换柜产品介绍"),
 ("奖卡评价", "积分同源", "点评学生(五育积分体系)、特色五育卡(实体卡扫码加分)", "奖卡评价报价/综合素质评价报价"),
 ("综合素质报告单", "数据上游", "点评学生、问卷调研、体质健康、成绩管理(期末数据采集)", "综合素质报告单报价功能参数"),
 ("成长档案手册", "数据汇聚", "五育得分看板、问卷、教师评价记录、学生发展综合报告", "成长档案手册报价(综评配置应用汇总)"),
 ("智慧食堂", "硬件联动", "电子班牌(课间查餐)、刷脸取餐设备、LED屏发布", "智慧食堂产品介绍/学校133案例"),
 ("电子校徽", "系统集成", "考勤、校园安防、放学LED屏、话机班牌、减速带地感天线", "电子校徽套餐清单/单位012区方案PPT"),
 ("AI行为分析", "硬件依赖", "24路盒子不带轨迹;轨迹追踪需30路及以上+按路软件费;利旧摄像头", "AI行为分析报价/中学职教版PPT备注"),
 ("AI心理健康", "硬件部署", "情绪算法盒子、人脸门禁、人脸前比摄像头、班牌话机(除盒子外可利旧)", "学生心理健康平台PPT第18页"),
 ("无感考勤", "两种部署", "方案1:带算法摄像机(人脸前比);方案2:利旧摄像头+算法盒子(24路)", "宿舍管理报价备注原文"),
 ("积分商城", "订单打通", "积分兑换柜订单交易记录接入、支付宝支付", "积分商城报价功能参数"),
 ("家校共育", "应用集合", "家访、家有读书郎、新劳动教育、练习比拼(慧问慧答)", "07家校共育目录/福建案例"),
 ("校园大脑", "取数来源", "教师发展(教职工数据)、钉钉(学生数据)、三方应用外链、食堂菜单", "1117销售包综合驾驶舱功能参数"),
 ("值周管理", "消息通道", "钉钉酷应用值周群推送、值周提醒、今日统计、每周红旗推送", "值周管理报价功能参数"),
]

# ---------- E. 别名扩充 ----------
EXTRA_ALIASES = [
 ("教师助手", "大屏助手、课堂助手、一体机应用", "模块", "与电子班牌区分:教师助手是教师课堂工具,班牌是班级展示屏"),
 ("校园大脑", "驾驶舱、cockpit、数据大屏、校情看板", "模块", ""),
 ("学生档案", "学生画像、成长档案", "模块", ""),
 ("教师发展系统", "教师考核、教师评价、师资管理", "模块", ""),
 ("校园付阳光餐食材料", "小荷包、餐费预缴、吃一顿扣一顿、教育缴费", "模块", ""),
 ("智慧食堂(套餐制)", "刷脸取餐、暖心选餐、订餐系统", "模块", ""),
 ("AI防欺凌", "防霸凌、霸凌预警、SOS报警柱", "模块", ""),
 ("学生接送系统", "智慧接送、接送流程", "模块", ""),
 ("安心接", "晚接、延迟放学、等候室", "模块", ""),
 ("电子校徽", "智能校徽、AI校徽、校徽2.0", "模块", ""),
 ("蓝牙跳绳及跳绳柜", "跳绳箱、智慧跳绳、跳绳测试", "模块", ""),
 ("双面智能柜", "储物柜、寄存柜、智能存包柜", "模块", ""),
 ("总务柜", "失物招领柜、总务管理柜", "模块", ""),
 ("积分兑换柜", "礼品柜、自助兑换机、售货机式兑换", "模块", ""),
 ("AI成长分析", "孤独预警、社交分析、成长印记", "模块", ""),
 ("课堂笔记", "A1、AI听记、录音转写、会议纪要", "模块", "含A1硬件组合购买素材"),
 ("低代码平台", "宜搭、零代码、表单搭建", "应用", ""),
 ("智能管理中枢", "平台底座、统一身份、组织同步", "应用", ""),
 ("24路盒子", "AIBox、边缘计算、算法服务器、SE7", "硬件", ""),
 ("无感考勤摄像头", "人脸前比、算法摄像机、抓拍摄像头", "硬件", ""),
 ("人脸识别设备(D2)", "D2、刷脸打卡机、人脸门禁机", "硬件", ""),
 ("钉钉接口费", "接口费用、平台接口费", "费用", ""),
 ("轨迹追踪", "轨迹查询、轨迹回放、历史轨迹", "软件按路", ""),
 ("五育卡", "奖卡、积分卡、奖励卡、特色卡", "耗材", ""),
]

# ---------- 写入 Excel ----------
wb = openpyxl.load_workbook(XLSX)
thin = Border(*[Side(style="thin", color="BFBFBF")]*4)
HF = PatternFill("solid", fgColor="1F4E79"); HFont = Font(color="FFFFFF", bold=True)
def new_sheet(name, headers, rows, widths):
    if name in wb.sheetnames: del wb[name]
    ws = wb.create_sheet(name)
    ws.append(headers)
    for c in ws[1]: c.fill = HF; c.font = HFont; c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in rows: ws.append(r)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row: c.border = thin; c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    return ws

new_sheet("功能关键词索引", ["功能关键词", "所属模块", "命中文件(优先模块内)", "命中数"], feat_rows, [36, 34, 80, 14])
new_sheet("模块价格速查", ["模块/产品", "价格类型", "市场价(元)", "渠道价(元)", "单位", "来源文件"], price_rows, [30, 14, 14, 14, 8, 70])
new_sheet("学校案例反查", ["学校/单位", "涉及模块", "证据文件", "关键信息"], school_rows, [30, 40, 60, 70])
new_sheet("模块关联关系", ["模块", "关系类型", "关联模块/硬件", "依据"], RELATIONS, [22, 16, 70, 44])

ws = wb["别名同义词表"]
existing = {(row[0].value, row[1].value) for row in ws.iter_rows(min_row=2)}
for r in EXTRA_ALIASES:
    if (r[0], r[1]) not in existing:
        ws.append(list(r)); existing.add((r[0], r[1]))
ws.auto_filter.ref = ws.dimensions

ws = wb["查询指南"]
if not any(row[0].value == "十、细化检索维度" for row in ws.iter_rows(min_row=2)):
    ws.append(["十、细化检索维度", "新增4个表:1功能关键词索引(100项功能→模块→命中文件,支持“哪个产品有XX功能”);2模块价格速查(按模块聚合年付/买断/硬件/按路各档价格);3学校案例反查(学校名→模块→证据文件,支持按客户名反查);4模块关联关系(内置应用/数据上下游/硬件依赖,避免漏配)。别名表扩充至108条。"])
    ws.cell(ws.max_row, 2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[ws.max_row].height = 90
wb.save(XLSX)

# ---------- JSON ----------
idx["feature_index"] = [{"功能": a, "模块": b, "命中文件": c, "命中数": d} for a, b, c, d in feat_rows]
idx["price_quick"] = [{"模块": a, "类型": b, "市场": c, "渠道": d, "单位": e, "来源": f} for a, b, c, d, e, f in price_rows]
idx["school_cases"] = [{"学校": a, "模块": b, "证据": c, "信息": d} for a, b, c, d in school_rows]
idx["relations"] = [{"模块": a, "关系": b, "关联": c, "依据": d} for a, b, c, d in RELATIONS]
seen_al = {(a["标准名称"], a["别名"]) for a in idx["aliases"]}
for a, b, c, d in EXTRA_ALIASES:
    if (a, b) not in seen_al:
        idx["aliases"].append({"标准名称": a, "别名": b, "类别": c, "提示": d}); seen_al.add((a, b))
json.dump(idx, open(JSONF, "w"), ensure_ascii=False, indent=1)

# ---------- MD ----------
md = open(MDF, encoding="utf-8").read()
add = """
### 细化维度(第二批增强)
- **功能关键词索引**(100项):按功能找模块,如"AI评语"→综合素质报告单、"宠物孵化"→点评学生、"轨迹追踪"→AI行为分析,附语料命中文件。
- **模块价格速查**:按模块聚合软件年付/买断、硬件一次性、按路计费各档价格,一屏看全。
- **学校案例反查**:学校/单位名→涉及模块→证据文件,支持"XX学校用了什么"反查。
- **模块关联关系**(15组):内置应用、数据上下游、硬件依赖(如教师助手内置9应用、无感考勤两种部署、轨迹需30路以上),避免方案漏配。
- **别名表扩充至108条**:新增D2、AIBox、小荷包、驾驶舱等俗称。
"""
if "### 细化维度" not in md:
    md = md.replace("## 四、覆盖与局限", add + "\n## 四、覆盖与局限")
open(MDF, "w").write(md)

print("功能索引:", len(feat_rows), "| 价格速查:", len(price_rows), "| 学校反查:", len(school_rows), "| 关联:", len(RELATIONS), "| 别名总数:", len(idx["aliases"]))
print("sheets:", wb.sheetnames)