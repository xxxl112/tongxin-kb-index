# tongxin-kb-index

同心共育知识库(钉钉)分类索引与精确检索 Skill。

> 本仓库为**脱敏版**:客户学校名已编号化处理,可直接分享安装;仍含商业报价口径,请勿转发到公开媒体。

## 安装（一条命令，macOS）

```bash
python3 -c "import urllib.request,zipfile,io,os;d=os.path.expanduser('~/Library/Application Support/Doubao/Default/.doubao/agent_mode/workspace/.user_skills/tongxin-kb-index');os.makedirs(d,exist_ok=True);zipfile.ZipFile(io.BytesIO(urllib.request.urlopen('https://cdn.jsdelivr.net/gh/xxxl112/tongxin-kb-index@v1.0.1/tongxin-kb-index.skill',timeout=180).read())).extractall(d);print('已安装到',d)"
```

装完重启豆包(或新开一个对话)即可使用。也可以直接把 `tongxin-kb-index.skill` 下载下来,在 QwenWork 里导入安装。

- 压缩包直链:`https://cdn.jsdelivr.net/gh/xxxl112/tongxin-kb-index@v1.0.1/tongxin-kb-index.skill`
- 仓库克隆:`git clone https://github.com/xxxl112/tongxin-kb-index.git`

## 内容

- `SKILL.md` — Skill 主文件:查询工作流、报价口径、索引重建流程、注意事项
- `scripts/` — 索引构建全链路脚本(枚举→下载→提取→报价解析→索引→增强→全文库)+ `search.py` 全文搜索工具
- `references/` — 意图路由与报价口径、别名同义词表(108条)
- `data/` — 索引数据资产:
  - 分类与数据索引.xlsx(15个表:文件总索引456 / 报价明细1407 / 模块价格速查889 / 学校案例反查157 / 内容定位索引5189 等)
  - 索引.json(机器可读完整索引)
  - 全文检索库.db(SQLite,5189内容块约100万字原文)
  - 分类说明.md

## 快速使用

```bash
# 全文精确搜索(多关键词默认AND,返回位置+上下文+原文链接)
python3 scripts/search.py 酷应用 值周
python3 scripts/search.py 宠物孵化 --module 点评学生 --limit 10
```

查询规则与报价口径见 `SKILL.md` 与 `references/routing.md`。

## 作为 QwenWork Skill 安装

在 QwenWork 中导入 `tongxin-kb-index.skill` 即可;或直接将本目录放入个人 skills 目录。

## 数据来源

钉钉知识库「同心共育产品介绍」:https://alidocs.dingtalk.com/i/spaces/R2PmK0oDnLO9WGvp/overview
索引快照日期:2026-12-19。知识库更新后按 SKILL.md 重建流程刷新。