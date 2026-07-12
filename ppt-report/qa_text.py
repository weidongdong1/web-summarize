# 文本溢出估算：按字号估算每段文字的渲染宽高，与文本框尺寸对比
# 中文字符宽 ≈ fontSize pt，ASCII ≈ 0.55 × fontSize pt（微软雅黑经验值）
import zipfile, re
from xml.etree import ElementTree as ET

EMU = 914400
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}

def run_width_pt(text, size_pt):
    w = 0.0
    for ch in text:
        w += size_pt * (1.0 if ord(ch) > 0x2E7F else 0.56)
    return w

path = r"e:\web-summarize\蓝牙数字钥匙天线方案汇报.pptx"
z = zipfile.ZipFile(path)
slides = sorted([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                key=lambda n: int(re.search(r"\d+", n).group()))

for sn in slides:
    idx = int(re.search(r"\d+", sn).group())
    root = ET.fromstring(z.read(sn))
    warns = []
    for sp in root.iter(f"{{{NS['p']}}}sp"):
        xfrm = sp.find(".//a:xfrm", NS)
        tx = sp.find(".//p:txBody", NS)
        if xfrm is None or tx is None:
            continue
        off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
        if off is None or ext is None:
            continue
        bw = int(ext.get("cx")) / EMU
        bh = int(ext.get("cy")) / EMU
        # 内边距：脚本里大多 margin:0；保守取 0.02"
        avail_w_pt = (bw - 0.04) * 72
        total_lines = 0
        first_txt = ""
        max_size = 0
        for p_el in tx.findall("a:p", NS):
            # 段内按显式 breakLine（<a:br/>）分行，同段 runs 拼接
            segs, cur = [], []
            for child in p_el:
                t = child.tag.split("}")[-1]
                if t == "r":
                    rpr = child.find("a:rPr", NS)
                    size = int(rpr.get("sz")) / 100 if rpr is not None and rpr.get("sz") else 18
                    txt = child.findtext("a:t", "", NS)
                    cur.append((txt, size))
                elif t == "br":
                    segs.append(cur); cur = []
            segs.append(cur)
            for seg in segs:
                text = "".join(t for t, _ in seg)
                if not first_txt and text.strip():
                    first_txt = text[:24]
                if not text:
                    total_lines += 1
                    continue
                size = max(s for _, s in seg)
                max_size = max(max_size, size)
                wpt = sum(run_width_pt(t, s) for t, s in seg)
                total_lines += max(1, -(-int(wpt) // max(1, int(avail_w_pt))))
        if max_size == 0:
            continue
        line_h = max_size * 1.32 / 72  # 行高约 1.32 倍字号
        need_h = total_lines * line_h
        if need_h > bh + 0.06:
            warns.append(f"  可能溢出: 需~{need_h:.2f}\" 框高{bh:.2f}\" ({total_lines}行 {max_size}pt) '{first_txt}'")
    if warns:
        print(f"--- slide {idx}")
        for w in warns:
            print(w)
print("done")
