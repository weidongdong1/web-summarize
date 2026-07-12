# 近似渲染器：解析 pptx 的 slide XML，用 Pillow 画出形状与文字预览图
# 用途：在无 PowerPoint/LibreOffice 环境下做视觉 QA（元素重叠、文字溢出、错位）
import zipfile, re, os
from xml.etree import ElementTree as ET
from PIL import Image, ImageDraw, ImageFont

EMU = 914400
DPI = 150
PAGE_W, PAGE_H = 10.0, 5.625
IMG_W, IMG_H = int(PAGE_W * DPI), int(PAGE_H * DPI)
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
FONT_PATH = r"C:\Windows\Fonts\msyh.ttc"
FONT_BOLD = r"C:\Windows\Fonts\msyhbd.ttc"
_font_cache = {}

def get_font(size_pt, bold=False):
    px = max(6, int(size_pt * DPI / 72))
    key = (px, bold)
    if key not in _font_cache:
        path = FONT_BOLD if bold and os.path.exists(FONT_BOLD) else FONT_PATH
        _font_cache[key] = ImageFont.truetype(path, px)
    return _font_cache[key]

def emu2px(v):
    return int(int(v) / EMU * DPI)

def parse_color(el):
    c = el.find(".//a:srgbClr", NS)
    return "#" + c.get("val") if c is not None else None

def solid_fill(spPr):
    for child in spPr:
        tag = child.tag.split("}")[-1]
        if tag == "solidFill":
            return parse_color(child)
        if tag == "noFill":
            return None
    return None

def wrap_text(draw, text, font, max_w):
    # 逐字符换行（中文为主，够用）
    lines, cur = [], ""
    for ch in text:
        if draw.textlength(cur + ch, font=font) <= max_w or not cur:
            cur += ch
        else:
            lines.append(cur); cur = ch
    lines.append(cur)
    return lines

def render_slide(xml_bytes, out_path, bg="#FFFFFF"):
    root = ET.fromstring(xml_bytes)
    # 背景色
    bgel = root.find(".//p:bg//a:srgbClr", NS)
    if bgel is not None:
        bg = "#" + bgel.get("val")
    img = Image.new("RGB", (IMG_W, IMG_H), bg)
    d = ImageDraw.Draw(img)

    spTree = root.find(".//p:cSld/p:spTree", NS)
    for sp in list(spTree):
        tag = sp.tag.split("}")[-1]
        if tag not in ("sp", "cxnSp"):
            continue
        spPr = sp.find(".//p:spPr", NS) or sp.find(".//a:spPr", NS)
        if spPr is None:
            continue
        xfrm = spPr.find("a:xfrm", NS)
        if xfrm is None:
            continue
        off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
        if off is None or ext is None:
            continue
        x, y = emu2px(off.get("x")), emu2px(off.get("y"))
        w, h = emu2px(ext.get("cx")), emu2px(ext.get("cy"))
        flipV = xfrm.get("flipV") == "1"
        geom = spPr.find("a:prstGeom", NS)
        prst = geom.get("prst") if geom is not None else "rect"
        fill = solid_fill(spPr)
        ln = spPr.find("a:ln", NS)
        line_color, line_w = None, 1
        if ln is not None:
            lf = ln.find("a:solidFill", NS)
            if lf is not None:
                line_color = parse_color(ln)
            if ln.get("w"):
                line_w = max(1, int(int(ln.get("w")) / 12700 * DPI / 72))

        if prst == "line":
            if line_color:
                pts = [(x, y + h), (x + w, y)] if flipV else [(x, y), (x + w, y + h)]
                d.line(pts, fill=line_color, width=line_w)
        elif fill is None and line_color is None:
            pass  # 无填充无边框的纯文本框，不绘制矩形（避免伪影）
        elif prst == "ellipse":
            d.ellipse([x, y, x + w, y + h], fill=fill, outline=line_color, width=line_w)
        elif prst == "roundRect":
            d.rounded_rectangle([x, y, x + w, y + h], radius=min(w, h) // 6, fill=fill, outline=line_color, width=line_w)
        else:
            d.rectangle([x, y, x + w, y + h], fill=fill, outline=line_color, width=line_w)

        # 文本
        tx = sp.find(".//p:txBody", NS)
        if tx is None:
            continue
        bodyPr = tx.find("a:bodyPr", NS)
        anchor = bodyPr.get("anchor", "t") if bodyPr is not None else "t"
        # 收集行：(text, size, bold, color, align)
        all_lines = []
        for p_el in tx.findall("a:p", NS):
            pPr = p_el.find("a:pPr", NS)
            algn = pPr.get("algn", "l") if pPr is not None else "l"
            segs, cur = [], []
            for child in p_el:
                t = child.tag.split("}")[-1]
                if t == "r":
                    rpr = child.find("a:rPr", NS)
                    size = int(rpr.get("sz")) / 100 if rpr is not None and rpr.get("sz") else 18
                    bold = rpr is not None and rpr.get("b") == "1"
                    color = None
                    if rpr is not None:
                        cf = rpr.find("a:solidFill", NS)
                        if cf is not None:
                            color = parse_color(cf)
                    cur.append((child.findtext("a:t", "", NS), size, bold, color or "#000000"))
                elif t == "br":
                    segs.append(cur); cur = []
            segs.append(cur)
            for seg in segs:
                if not seg:
                    all_lines.append(("", 12, False, "#000000", algn))
                    continue
                text = "".join(s[0] for s in seg)
                size = max(s[1] for s in seg)
                bold = any(s[2] for s in seg)
                color = seg[0][3]
                all_lines.append((text, size, bold, color, algn))
        # 换行与总高
        pad = int(0.03 * DPI)
        max_w = max(10, w - 2 * pad)
        wrapped = []
        for text, size, bold, color, algn in all_lines:
            font = get_font(size, bold)
            lh = int(size * 1.3 * DPI / 72)
            if not text:
                wrapped.append(("", font, lh, color, algn))
                continue
            for lntxt in wrap_text(d, text, font, max_w):
                wrapped.append((lntxt, font, lh, color, algn))
        total_h = sum(l[2] for l in wrapped)
        ty = y + pad if anchor == "t" else (y + (h - total_h) // 2 if anchor == "ctr" else y + h - total_h - pad)
        for lntxt, font, lh, color, algn in wrapped:
            if lntxt:
                tw = d.textlength(lntxt, font=font)
                tx_x = x + pad if algn == "l" else (x + (w - tw) // 2 if algn == "ctr" else x + w - tw - pad)
                d.text((tx_x, ty), lntxt, font=font, fill=color)
            ty += lh

    img.save(out_path)

path = r"e:\web-summarize\蓝牙数字钥匙天线方案汇报.pptx"
outdir = r"e:\web-summarize\ppt-report\preview"
os.makedirs(outdir, exist_ok=True)
z = zipfile.ZipFile(path)
slides = sorted([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                key=lambda n: int(re.search(r"\d+", n).group()))
for sn in slides:
    idx = int(re.search(r"\d+", sn).group())
    render_slide(z.read(sn), os.path.join(outdir, f"slide-{idx:02d}.png"))
    print("rendered", idx)
print("all done ->", outdir)
