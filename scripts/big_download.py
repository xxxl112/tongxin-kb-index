#!/usr/bin/env python3
"""下载5个超大pptx(url-only+curl),用zipfile仅提取幻灯片XML文本"""
import json, subprocess, os, zipfile, re
import xml.etree.ElementTree as ET

BIG = [
    "Qnp9zOoBVBZZaZXaslLPAnxdV1DK0g6l",  # 261120数智校园产品介绍
    "dQPGYqjpJYggjgEjCKwM52GvWakx1Z5N",  # K12智慧体育解决方案
    "Qnp9zOoBVBZZaZXaseKb7eo1V1DK0g6l",  # AI体育(旗舰版)0514
    "o14dA3GK8g55b5pbiEOXR3GYV9ekBD76",  # AI体育(旗舰版)
    "lyQod3RxJK33y3RyTlxrAExbJkb4Mw9r",  # 0521电子校徽2.0
]
NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}

def slide_text(xmlbytes):
    root = ET.fromstring(xmlbytes)
    return "\n".join(t.text for t in root.iter("{%s}t" % NS["a"]) if t.text and t.text.strip())

for nid in BIG:
    out = f"work/files/{nid}.pptx"
    r = subprocess.run(["dws", "drive", "download", "--node", nid, "--url-only", "--format", "json"],
                       capture_output=True, text=True, timeout=120)
    d = json.loads(r.stdout)
    if not d.get("success"):
        print("URL FAIL", nid, str(d)[:150]); continue
    url, size = d["downloadUrl"], d["fileSize"]
    if not (os.path.exists(out) and os.path.getsize(out) == size):
        c = subprocess.run(["curl", "-sS", "-L", "-o", out, url], capture_output=True, text=True, timeout=1500)
        if c.returncode != 0 or not os.path.exists(out):
            print("CURL FAIL", nid, c.stderr[:150]); continue
    actual = os.path.getsize(out)
    if actual != size:
        print("SIZE MISMATCH", nid, actual, size); continue
    try:
        with zipfile.ZipFile(out) as z:
            slides = sorted([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                            key=lambda n: int(re.search(r"(\d+)", n).group(1)))
            parts = []
            for i, s in enumerate(slides, 1):
                tx = slide_text(z.read(s))
                note = f"ppt/notesSlides/notesSlide{i}.xml"
                ntx = ""
                if note in z.namelist():
                    ntx = slide_text(z.read(note))
                block = f"--- 第{i}页 ---\n{tx}"
                if ntx.strip(): block += "\n[备注] " + ntx
                parts.append(block)
        text = "\n".join(parts)
        with open(f"work/text/{nid}.txt", "w", encoding="utf-8") as f:
            f.write(text)
        print("OK", nid, f"slides={len(slides)} chars={len(text)} size={actual}")
    except Exception as e:
        print("EXTRACT FAIL", nid, str(e)[:200])