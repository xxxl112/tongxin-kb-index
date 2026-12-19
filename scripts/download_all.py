#!/usr/bin/env python3
"""批量下载知识库文件(除视频外),保存到 work/files/<nodeId>.<ext>"""
import json, subprocess, os, time
from concurrent.futures import ThreadPoolExecutor, as_completed

nodes = json.load(open("work/tree.json", encoding="utf-8"))
files = [n for n in nodes if n["nodeType"] == "file"]
SKIP_EXT = {"mp4", "mov"}
targets = [n for n in files if (n.get("extension") or "") not in SKIP_EXT]
os.makedirs("work/files", exist_ok=True)

def dl(n):
    ext = n.get("extension") or "bin"
    out = f'work/files/{n["nodeId"]}.{ext}'
    if os.path.exists(out) and os.path.getsize(out) > 0:
        return (n["nodeId"], "cached", os.path.getsize(out))
    for attempt in range(3):
        r = subprocess.run(["dws", "drive", "+download", "--node", n["nodeId"],
                            "--output", out, "--format", "json"],
                           capture_output=True, text=True, timeout=300)
        try:
            data = json.loads(r.stdout)
        except Exception:
            time.sleep(2); continue
        if data.get("ok") and os.path.exists(out) and os.path.getsize(out) > 0:
            return (n["nodeId"], "ok", os.path.getsize(out))
        time.sleep(2)
    return (n["nodeId"], "FAIL", (r.stdout or r.stderr)[:200])

results = []
with ThreadPoolExecutor(max_workers=4) as ex:
    futs = {ex.submit(dl, n): n for n in targets}
    done = 0
    for f in as_completed(futs):
        res = f.result(); results.append(res); done += 1
        if res[1] == "FAIL":
            print("FAIL", futs[f]["path"], res[2], flush=True)
        if done % 40 == 0:
            print(f"progress {done}/{len(targets)}", flush=True)

fails = [r for r in results if r[1] == "FAIL"]
json.dump(fails, open("work/download_failures.json", "w"), ensure_ascii=False, indent=1)
ok = sum(1 for r in results if r[1] in ("ok", "cached"))
print(f"DONE total={len(targets)} ok={ok} fail={len(fails)}")