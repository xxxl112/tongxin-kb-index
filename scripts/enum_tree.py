#!/usr/bin/env python3
"""递归列出知识库全部节点,保存 tree.json"""
import json, subprocess, sys, time

WS = "R2PmK0oDnLO9WGvp"

def list_folder(folder=None):
    cmd = ["dws", "wiki", "+node-list", "--workspace", WS, "--page-all", "--format", "json"]
    if folder:
        cmd += ["--folder", folder]
    for attempt in range(3):
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        try:
            data = json.loads(r.stdout)
        except Exception:
            time.sleep(2); continue
        if data.get("ok") and data.get("data", {}).get("autoPageComplete"):
            return data["data"]["nodes"]
        time.sleep(2)
    raise RuntimeError(f"list failed: {folder} {r.stdout[:300]} {r.stderr[:300]}")

all_nodes = []

def walk(folder, path):
    nodes = list_folder(folder)
    for n in nodes:
        n["path"] = path + "/" + n["name"]
        all_nodes.append(n)
        if n.get("nodeType") == "folder" and n.get("hasChildren"):
            walk(n["nodeId"], n["path"])
        elif n.get("nodeType") == "folder":
            pass  # empty folder
    return nodes

walk(None, "")
with open("work/tree.json", "w", encoding="utf-8") as f:
    json.dump(all_nodes, f, ensure_ascii=False, indent=1)

files = [n for n in all_nodes if n["nodeType"] == "file"]
folders = [n for n in all_nodes if n["nodeType"] == "folder"]
print(f"TOTAL nodes={len(all_nodes)} files={len(files)} folders={len(folders)}")
from collections import Counter
print("ext:", dict(Counter(n.get("extension") for n in files)))
for n in files:
    print(f'{n.get("extension")}\t{n["path"]}\t{n["nodeId"]}')