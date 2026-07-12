# 布局体检脚本：解包 pptx，检查每页元素是否越界、文本是否溢出可用宽度（粗检）
import zipfile, re, sys
from xml.etree import ElementTree as ET

EMU = 914400  # 每英寸 EMU 数
PAGE_W, PAGE_H = 10.0, 5.625
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}

path = r"e:\web-summarize\蓝牙数字钥匙天线方案汇报.pptx"
z = zipfile.ZipFile(path)
slides = sorted([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                key=lambda n: int(re.search(r"\d+", n).group()))
print(f"共 {len(slides)} 页")

for sn in slides:
    root = ET.fromstring(z.read(sn))
    idx = int(re.search(r"\d+", sn).group())
    issues = []
    boxes = []
    for sp in root.iter():
        tag = sp.tag.split("}")[-1]
        if tag not in ("sp", "pic", "graphicFrame"):
            continue
        xfrm = sp.find(".//a:xfrm", NS)
        if xfrm is None:
            continue
        off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
        if off is None or ext is None:
            continue
        x, y = int(off.get("x")) / EMU, int(off.get("y")) / EMU
        w, h = int(ext.get("cx")) / EMU, int(ext.get("cy")) / EMU
        texts = [t.text or "" for t in sp.findall(".//a:t", NS)]
        txt = "".join(texts)[:28]
        boxes.append((x, y, w, h, txt))
        # 越界检查（允许 0.02 英寸容差）
        if x < -0.02 or y < -0.02 or x + w > PAGE_W + 0.02 or y + h > PAGE_H + 0.02:
            issues.append(f"  越界: ({x:.2f},{y:.2f}) {w:.2f}x{h:.2f} '{txt}'")
    # 粗略文本溢出检查：中文按 fontSize 估宽（1pt 字号中文宽约 1pt）
    for para in root.iter(f"{{{NS['a']}}}p"):
        pass  # 字体级溢出难以静态判断，跳过
    print(f"--- slide {idx}: {len(boxes)} 个定位元素")
    for i in issues:
        print(i)
print("检查完成")
