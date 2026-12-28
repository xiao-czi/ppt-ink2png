#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ppt_ink2png —— 把 PPT 里的手写笔迹（墨迹 / 自由曲线）转成 PNG

支持两种笔迹存法：
  A. 墨迹（WPS / PowerPoint 2010+ 的「墨迹」）：slide 里是 mc:AlternateContent +
     p:contentPart，指向 ppt/ink/inkN.xml（InkML），并自带一张 fallback 图片。
     → 直接用这张 fallback 图（WPS 自己渲染好的），100% 和软件里显示的一样，不需要渲染器。
  B. 自由曲线形状（PowerPoint 2016+ 画笔）：无填充、带 custGeom 路径的 p:sp。
     → 复制一份只留笔迹的页，背景刷纯白/纯黑各渲一张，双背景解方程还原真实颜色与透明度。

两种都会：按笔迹外接框裁成透明 PNG；可选把原笔迹替换成这张 PNG，位置/大小/层级不变。

用法：
  python ppt_ink2png.py 你的.pptx                  # 导出 PNG + 生成替换版 pptx
  python ppt_ink2png.py 你的.pptx --mode extract   # 只要 PNG
  python ppt_ink2png.py 你的.pptx --mode replace   # 只要替换版 pptx
  python ppt_ink2png.py 你的.pptx --mode slide     # 整页导出 PNG
  python ppt_ink2png.py 你的.pptx --dpi 300        # 提高清晰度（只影响 B 类）

依赖：lxml、Pillow、numpy；B 类笔迹需要渲染器：PowerPoint(Windows) 或 LibreOffice。
"""

import argparse
import glob
import math
import os
import posixpath
import re
import shutil
import sys
import tempfile
import threading
import zipfile
from pathlib import Path

from lxml import etree

__version__ = "2.0.0"
APP_NAME = "PPT Ink2PNG"
PROJECT_URL = "https://github.com/xiao-czi/ppt-ink2png"

EMU_PER_INCH = 914400

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def qn(tag):
    pre, _, local = tag.partition(":")
    ns = {"p": NS_P, "a": NS_A, "r": NS_R, "ct": NS_CT}.get(pre)
    return "{%s}%s" % (ns, local) if ns else tag


def localname(el):
    return etree.QName(el).localname


NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def rels_map(parts, part):
    name = part.rsplit("/", 1)[0] + "/_rels/" + part.rsplit("/", 1)[-1] + ".rels"
    if name not in parts:
        return {}
    try:
        root = etree.fromstring(parts[name])
    except etree.XMLSyntaxError:
        return {}
    return {r.get("Id"): (r.get("Target") or "") for r in root}


def resolve_target(part, target):
    if not target:
        return ""
    if target.startswith("/"):
        return target[1:]
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def alt_ink(el, rel_map):
    """mc:AlternateContent 里装的是「墨迹」(contentPart -> ppt/ink/*.xml) 时返回信息"""
    choice = el.find("{%s}Choice" % NS_MC)
    if choice is None:
        return None
    cp = None
    for c in choice.iter():
        if localname(c) == "contentPart":
            cp = c
            break
    if cp is None:
        return None
    target = rel_map.get(cp.get(qn("r:id")), "")
    if not target:
        return None
    if "/ink/" not in "/" + target:
        return None

    info = {"el": el, "embed": None, "box": None, "target": target}
    fb = el.find("{%s}Fallback" % NS_MC)
    pic = fb.find(qn("p:pic")) if fb is not None else None
    if pic is not None:
        blip = pic.find(".//" + qn("a:blip"))
        if blip is not None:
            info["embed"] = blip.get(qn("r:embed"))
        xfrm = pic.find(qn("p:spPr") + "/" + qn("a:xfrm"))
        if xfrm is not None:
            off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
            if off is not None and ext is not None:
                info["box"] = (int(off.get("x")), int(off.get("y")),
                               int(ext.get("cx")), int(ext.get("cy")))
    if info["box"] is None:
        xfrm = el.find(".//{%s}xfrm" % NS_P14)
        if xfrm is not None:
            off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
            if off is not None and ext is not None:
                info["box"] = (int(off.get("x")), int(off.get("y")),
                               int(ext.get("cx")), int(ext.get("cy")))
    return info if info["box"] else None


def collect_ink_alts(slide_root, rel_map, slide_part):
    spTree = slide_root.find(qn("p:cSld") + "/" + qn("p:spTree"))
    out = []
    if spTree is None:
        return out
    for child in spTree:
        if localname(child) != "AlternateContent":
            continue
        info = alt_ink(child, rel_map)
        if info:
            if info.get("embed"):
                info["media"] = resolve_target(slide_part, rel_map.get(info["embed"], ""))
            out.append(info)
    return out


# ---------------------------------------------------------------- pptx 读写
def read_deck(path):
    """返回 (part_names, parts{name: bytes})"""
    names, parts = [], {}
    with zipfile.ZipFile(path) as z:
        for info in z.infolist():
            names.append(info.filename)
            parts[info.filename] = z.read(info.filename)
    return names, parts


def write_deck(parts, path):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        # [Content_Types].xml 放最前更稳
        if "[Content_Types].xml" in parts:
            z.writestr("[Content_Types].xml", parts["[Content_Types].xml"])
        for name, data in parts.items():
            if name == "[Content_Types].xml":
                continue
            z.writestr(name, data)


def slide_part_order(parts):
    """按 presentation.xml 里的顺序返回幻灯片 part 名列表"""
    prs = etree.fromstring(parts["ppt/presentation.xml"])
    rels = etree.fromstring(parts["ppt/_rels/presentation.xml.rels"])
    rid2target = {r.get("Id"): r.get("Target") for r in rels}
    order = []
    for sld in prs.iter(qn("p:sldId")):
        rid = sld.get(qn("r:id"))
        target = rid2target.get(rid)
        if not target:
            continue
        if target.startswith("/"):
            name = target[1:]
        elif target.startswith("ppt/"):
            name = target
        else:
            name = "ppt/" + target
        order.append(name)
    if not order:  # 兜底
        order = sorted(
            [n for n in parts if re.match(r"ppt/slides/slide\d+\.xml$", n)],
            key=lambda n: int(re.findall(r"\d+", n)[-1]),
        )
    return order


def slide_size(parts):
    prs = etree.fromstring(parts["ppt/presentation.xml"])
    sz = prs.find(qn("p:sldSz"))
    return int(sz.get("cx")), int(sz.get("cy"))


# ---------------------------------------------------------------- 笔迹识别
FILL_TAGS = ("a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill", "a:grpFill")


def is_ink_shape(sp):
    """判定 p:sp 是否是笔迹：自定义几何 + 多段路径 + 无填充 + 无文字"""
    spPr = sp.find(qn("p:spPr"))
    if spPr is None:
        return None, None
    cust = spPr.find(qn("a:custGeom"))
    if cust is None:
        return None, None
    path_lst = cust.find(qn("a:pathLst"))
    if path_lst is None:
        return None, None

    segments = 0
    for path in path_lst.findall(qn("a:path")):
        for cmd in path:
            if localname(cmd) in ("lnTo", "cubicBezTo", "quadBezTo", "arcTo"):
                segments += 1
    if segments < 1:
        return None, None

    for f in FILL_TAGS:
        if spPr.find(qn(f)) is not None:
            return None, None      # 有填充 → 是普通图形，不是笔迹

    # 有一点颜色的线
    ln = spPr.find(qn("a:ln"))
    visible = False
    if ln is not None:
        for f in ("a:solidFill", "a:gradFill", "a:pattFill"):
            if ln.find(qn(f)) is not None:
                visible = True
        if ln.find(qn("a:noFill")) is not None:
            visible = False
    if not visible:
        # 没有显式线色时看 p:style 的 lnRef（主题色也有颜色）
        style = sp.find(qn("p:style"))
        if style is None:
            return None, None
        if style.find(qn("a:lnRef")) is None:
            return None, None

    # 墨迹不含文字
    for t in sp.iter(qn("a:t")):
        if (t.text or "").strip():
            return None, None

    xfrm = spPr.find(qn("a:xfrm"))
    if xfrm is None:
        return None, None
    off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
    if off is None or ext is None:
        return None, None
    box = (int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy")))
    return box, None


def _group_transform(grp):
    """grpSp 的 子坐标 -> 父坐标 变换：(ox, oy, sx, sy)"""
    grpSpPr = grp.find(qn("p:grpSpPr"))
    if grpSpPr is None:
        return 0.0, 0.0, 1.0, 1.0
    xfrm = grpSpPr.find(qn("a:xfrm"))
    if xfrm is None:
        return 0.0, 0.0, 1.0, 1.0
    off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
    ch_off, ch_ext = xfrm.find(qn("a:chOff")), xfrm.find(qn("a:chExt"))
    ox = oy = 0.0
    sx = sy = 1.0
    if off is not None:
        ox, oy = float(off.get("x")), float(off.get("y"))
    if ext is not None and ch_ext is not None:
        cw, chh = float(ch_ext.get("cx")), float(ch_ext.get("cy"))
        if cw > 0 and chh > 0:
            sx = float(ext.get("cx")) / cw
            sy = float(ext.get("cy")) / chh
    if ch_off is not None:
        ox -= sx * float(ch_off.get("x"))
        oy -= sy * float(ch_off.get("y"))
    return ox, oy, sx, sy


def collect_ink(slide_root):
    """在 slide XML 里标出所有笔迹形状，并把包围盒换算到幻灯片坐标。
    返回 [(element, (x, y, cx, cy) 整数 EMU)]"""
    spTree = slide_root.find(qn("p:cSld") + "/" + qn("p:spTree"))
    found = []

    def walk(el, ox, oy, sx, sy):
        for child in el:
            tag = localname(child)
            if tag == "sp":
                box, _ = is_ink_shape(child)
                if box:
                    x, y, cx, cy = box
                    found.append(
                        (
                            child,
                            (
                                int(round(ox + sx * x)),
                                int(round(oy + sy * y)),
                                int(round(sx * cx)),
                                int(round(sy * cy)),
                            ),
                        )
                    )
            elif tag == "grpSp":
                gox, goy, gsx, gsy = _group_transform(child)
                walk(
                    child,
                    ox + sx * gox,
                    oy + sy * goy,
                    sx * gsx,
                    sy * gsy,
                )

    if spTree is not None:
        walk(spTree, 0.0, 0.0, 1.0, 1.0)
    return found


def prune_to_ink(el, rel_map=None):
    """只保留笔迹（形状或墨迹 contentPart），返回该子树里是否留下了东西"""
    kept = False
    for child in list(el):
        tag = localname(child)
        if tag in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        if tag == "sp":
            box, _ = is_ink_shape(child)
            if box:
                kept = True
            else:
                el.remove(child)
        elif tag == "grpSp":
            if prune_to_ink(child, rel_map):
                kept = True
            else:
                el.remove(child)
        elif tag == "AlternateContent":
            if rel_map and alt_ink(child, rel_map):
                kept = True
            else:
                el.remove(child)
        else:
            el.remove(child)          # pic / graphicFrame / 组合 / 其它一律清掉
    return kept


def set_background(slide_root, hex_color):
    cSld = slide_root.find(qn("p:cSld"))
    if cSld is None:
        return
    for bg in cSld.findall(qn("p:bg")):
        cSld.remove(bg)
    bg = etree.SubElement(cSld, qn("p:bg"))
    bgPr = etree.SubElement(bg, qn("p:bgPr"))
    fill = etree.SubElement(bgPr, qn("a:solidFill"))
    clr = etree.SubElement(fill, qn("a:srgbClr"))
    clr.set("val", hex_color)
    etree.SubElement(bgPr, qn("a:effectLst"))
    cSld.remove(bg)
    cSld.insert(0, bg)


def drop_timing(slide_root):
    """删掉动画时间轴：形状被删掉后，动画目标会变成悬空 id，PowerPoint 会判定文件损坏"""
    for t in slide_root.findall(qn("p:timing")):
        slide_root.remove(t)


def prune_dangling_timing(slide_root):
    """如果动画指向的图形已经不在了，就整个删掉 timing"""
    ids = set()
    for el in slide_root.iter(qn("p:cNvPr")):
        ids.add(str(el.get("id")))
    for tgt in slide_root.iter(qn("p:spTgt")):
        spid = tgt.get("spid")
        if spid and spid not in ids:
            drop_timing(slide_root)
            return True
    return False


# ---------------------------------------------------------------- 渲染后端
class RenderError(RuntimeError):
    pass


def render_with_libreoffice(pptx_path, out_dir, dpi):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise RenderError("找不到 LibreOffice(soffice)")
    profile = Path(tempfile.mkdtemp(prefix="lo_profile_")).as_uri()
    cmd = [
        exe,
        "--headless",
        "--norestore",
        "-env:UserInstallation=" + profile,
        "--convert-to",
        "pdf",
        "--outdir",
        str(out_dir),
        str(pptx_path),
    ]
    import subprocess

    proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    pdf = Path(out_dir) / (Path(pptx_path).stem + ".pdf")
    if not pdf.exists():
        raise RenderError("LibreOffice 转 PDF 失败：%s" % proc.stdout.decode("utf-8", "ignore")[-800:])
    prefix = str(Path(out_dir) / "page")
    subprocess.run(
        ["pdftoppm", "-r", str(dpi), "-png", str(pdf), prefix],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
    )
    imgs = sorted(glob.glob(prefix + "-*.png"), key=lambda p: int(re.findall(r"-(\d+)\.png$", p)[-1]))
    if not imgs:
        raise RenderError("pdftoppm 没有输出图片")
    return [Path(p) for p in imgs]


_PPT = threading.local()


def _ppt_app():
    """每个线程复用一个 PowerPoint 实例（反复启动/退出是最大的耗时来源）"""
    app = getattr(_PPT, "app", None)
    if app is None:
        import pythoncom
        import win32com.client as win32  # noqa

        pythoncom.CoInitialize()
        app = win32.Dispatch("PowerPoint.Application")
        try:
            app.DisplayAlerts = 1
        except Exception:
            pass
        _PPT.app = app
    return app


def close_renderer():
    """整批转换结束后调用，关掉后台 PowerPoint"""
    app = getattr(_PPT, "app", None)
    if app is None:
        return
    _PPT.app = None
    try:
        app.Quit()
    except Exception:
        pass
    try:
        import pythoncom

        pythoncom.CoUninitialize()
    except Exception:
        pass


def render_with_powerpoint(pptx_path, out_dir, dpi, slide_w_emu, slide_h_emu, only=None):
    try:
        import win32com.client as win32  # noqa
    except Exception as exc:  # pragma: no cover
        raise RenderError("pywin32 不可用：%s" % exc)
    app = _ppt_app()
    prs = None
    out = []
    try:
        prs = app.Presentations.Open(
            os.path.abspath(str(pptx_path)), ReadOnly=True, Untitled=False, WithWindow=False
        )
        wpx = int(round(slide_w_emu / EMU_PER_INCH * dpi))
        hpx = int(round(slide_h_emu / EMU_PER_INCH * dpi))
        idxs = list(range(1, prs.Slides.Count + 1)) if only is None else list(only)
        for i in idxs:
            if i < 1 or i > prs.Slides.Count:
                continue
            p = os.path.abspath(str(Path(out_dir) / ("page-%d.png" % i)))
            prs.Slides(i).Export(p, "PNG", wpx, hpx)
            out.append(Path(p))
    finally:
        if prs is not None:
            try:
                prs.Close()
            except Exception:
                pass
    return out


def render(pptx_path, out_dir, dpi, backend, slide_w, slide_h, only=None):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    if backend == "powerpoint" or (backend == "auto" and sys.platform == "win32"):
        try:
            return render_with_powerpoint(pptx_path, out_dir, dpi, slide_w, slide_h, only)
        except Exception as exc:
            if backend == "powerpoint":
                raise
            print("[提示] PowerPoint 渲染不可用（%s），改用 LibreOffice。" % exc)
    return render_with_libreoffice(pptx_path, out_dir, dpi)


# ---------------------------------------------------------------- 抠像
def build_rgba(white_png, black_png, box_px):
    import numpy as np
    from PIL import Image

    w_img = Image.open(white_png).convert("RGB")
    b_img = Image.open(black_png).convert("RGB")
    if w_img.size != b_img.size:
        b_img = b_img.resize(w_img.size)
    box = (
        max(0, box_px[0]),
        max(0, box_px[1]),
        min(w_img.size[0], box_px[2]),
        min(w_img.size[1], box_px[3]),
    )
    if box[2] <= box[0] or box[3] <= box[1]:
        return None
    W = np.asarray(w_img.crop(box)).astype(np.float32)
    B = np.asarray(b_img.crop(box)).astype(np.float32)

    # 白底：W = C*a + 255*(1-a)  黑底：B = C*a  →  a = 1 - (W-B)/255,  C = B/a
    diff = np.clip(W - B, 0, 255)
    alpha = np.clip(1.0 - diff.mean(axis=2) / 255.0, 0.0, 1.0)
    alpha[alpha < 0.004] = 0.0
    alpha[alpha > 0.996] = 1.0

    rgb = np.zeros_like(B)
    np.divide(B, alpha[:, :, None], out=rgb, where=alpha[:, :, None] > 0)
    rgb = np.clip(rgb, 0, 255)

    rgba = np.dstack([rgb, alpha * 255.0]).astype(np.uint8)
    return Image.fromarray(rgba, "RGBA")


# ---------------------------------------------------------------- 替换为图片
def replace_ink_with_picture(slide_root, items, alts, box, png_part_name, rid, new_id):
    spTree = slide_root.find(qn("p:cSld") + "/" + qn("p:spTree"))
    anchor_index = 0
    first_el = None

    def note(el):
        nonlocal anchor_index, first_el
        top = el
        while top.getparent() is not None and localname(top.getparent()) != "spTree":
            top = top.getparent()
        if top.getparent() is None:
            return
        idx = spTree.index(top)
        if first_el is None or idx < anchor_index:
            anchor_index = idx
            first_el = top

    for el, _ in items:
        note(el)
    for a in alts:
        note(a["el"])

    for el, _ in items:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
    for a in alts:
        parent = a["el"].getparent()
        if parent is not None:
            parent.remove(a["el"])

    # 清掉被掏空的组合
    for grp in list(spTree.iter(qn("p:grpSp"))):
        if not any(localname(c) in ("sp", "grpSp", "pic", "graphicFrame", "cxnSp") for c in grp):
            p = grp.getparent()
            if p is not None:
                p.remove(grp)

    pic = etree.Element(qn("p:pic"))
    nv = etree.SubElement(pic, qn("p:nvPicPr"))
    cnv = etree.SubElement(nv, qn("p:cNvPr"))
    cnv.set("id", str(new_id))
    cnv.set("name", "Ink PNG %d" % new_id)
    cnvpic = etree.SubElement(nv, qn("p:cNvPicPr"))
    locks = etree.SubElement(cnvpic, qn("a:picLocks"))
    locks.set("noChangeAspect", "1")
    etree.SubElement(nv, qn("p:nvPr"))

    blipfill = etree.SubElement(pic, qn("p:blipFill"))
    blip = etree.SubElement(blipfill, qn("a:blip"))
    blip.set(qn("r:embed"), rid)
    stretch = etree.SubElement(blipfill, qn("a:stretch"))
    etree.SubElement(stretch, qn("a:fillRect"))

    spPr = etree.SubElement(pic, qn("p:spPr"))
    xfrm = etree.SubElement(spPr, qn("a:xfrm"))
    off = etree.SubElement(xfrm, qn("a:off"))
    off.set("x", str(box[0]))
    off.set("y", str(box[1]))
    ext = etree.SubElement(xfrm, qn("a:ext"))
    ext.set("cx", str(box[2]))
    ext.set("cy", str(box[3]))
    geom = etree.SubElement(spPr, qn("a:prstGeom"))
    geom.set("prst", "rect")
    etree.SubElement(geom, qn("a:avLst"))

    spTree.insert(min(max(anchor_index, 2), len(spTree)), pic)

    # 让笔迹 XML 的残留别影响渲染
    return pic


def next_rid(rels_root):
    used = set()
    for r in rels_root:
        m = re.match(r"rId(\d+)$", r.get("Id") or "")
        if m:
            used.add(int(m.group(1)))
    n = 1
    while n in used:
        n += 1
    return "rId%d" % n


def max_shape_id(slide_root):
    ids = [0]
    for el in slide_root.iter(qn("p:cNvPr")):
        try:
            ids.append(int(el.get("id")))
        except (TypeError, ValueError):
            pass
    return max(ids)


def ensure_png_content_type(parts):
    ct = etree.fromstring(parts["[Content_Types].xml"])
    has_png = False
    for d in ct.findall("{%s}Default" % NS_CT):
        if (d.get("Extension") or "").lower() == "png":
            has_png = True
    if not has_png:
        d = etree.SubElement(ct, "{%s}Default" % NS_CT)
        d.set("Extension", "png")
        d.set("ContentType", "image/png")
        parts["[Content_Types].xml"] = etree.tostring(
            ct, xml_declaration=True, encoding="UTF-8", standalone=True
        )


# ---------------------------------------------------------------- 主流程
def crop_rendered_page(boxes, variants, pos, scale, pad):
    """从「只有笔迹」的渲染图里裁出这一页的笔迹（pos 是渲染图里的序号，从 0 开始）"""
    from PIL import Image

    xs0 = min(b[0] for b in boxes)
    ys0 = min(b[1] for b in boxes)
    xs1 = max(b[0] + b[2] for b in boxes)
    ys1 = max(b[1] + b[3] for b in boxes)
    box_px = (
        int(math.floor(xs0 * scale)) - pad,
        int(math.floor(ys0 * scale)) - pad,
        int(math.ceil(xs1 * scale)) + pad,
        int(math.ceil(ys1 * scale)) + pad,
    )
    img = build_rgba(variants["white"][pos], variants["black"][pos], box_px)
    if img is None:
        return None, None
    left = max(0, box_px[0])
    top = max(0, box_px[1])
    box_emu = (
        int(round(left / scale)),
        int(round(top / scale)),
        int(round(img.size[0] / scale)),
        int(round(img.size[1] / scale)),
    )
    return img, box_emu


def compose_embedded(parts, alts, pad=3):
    """墨迹(contentPart) 直接用文件里自带的 fallback 图拼出来——和 WPS/PPT 显示的一模一样"""
    import io
    from PIL import Image

    pieces = []
    for a in alts:
        data = parts.get(a.get("media") or "")
        if not data:
            continue
        try:
            im = Image.open(io.BytesIO(data))
            im.load()
        except Exception:
            continue
        pieces.append((a["box"], im.convert("RGBA")))
    if not pieces:
        return None, None

    ppi = 96.0
    for b, im in pieces:
        w_in = b[2] / float(EMU_PER_INCH)
        if w_in > 0:
            ppi = max(ppi, im.size[0] / w_in)
    ppi = min(ppi, 600.0)
    sc = ppi / float(EMU_PER_INCH)          # px per EMU

    xs0 = min(b[0] for b, _ in pieces)
    ys0 = min(b[1] for b, _ in pieces)
    xs1 = max(b[0] + b[2] for b, _ in pieces)
    ys1 = max(b[1] + b[3] for b, _ in pieces)

    W = max(1, int(round((xs1 - xs0) * sc)))
    H = max(1, int(round((ys1 - ys0) * sc)))
    canvas = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    for b, im in pieces:
        w = max(1, int(round(b[2] * sc)))
        h = max(1, int(round(b[3] * sc)))
        if im.size != (w, h):
            im = im.resize((w, h), Image.LANCZOS)
        canvas.alpha_composite(im, (int(round((b[0] - xs0) * sc)),
                                    int(round((b[1] - ys0) * sc))))

    bbox = canvas.getchannel("A").getbbox()
    if not bbox:
        return None, None
    bbox = (max(0, bbox[0] - pad), max(0, bbox[1] - pad),
            min(W, bbox[2] + pad), min(H, bbox[3] + pad))
    canvas = canvas.crop(bbox)
    box_emu = (
        int(round(xs0 + bbox[0] / sc)),
        int(round(ys0 + bbox[1] / sc)),
        int(round(canvas.size[0] / sc)),
        int(round(canvas.size[1] / sc)),
    )
    return canvas, box_emu


def process(src, out_dir, dpi, mode, backend, pad=3, out_stem=None, png_prefix=""):
    from PIL import Image

    src = Path(src)
    if not src.exists():
        raise SystemExit("找不到文件：%s" % src)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    names, parts = read_deck(src)
    order = slide_part_order(parts)
    sw, sh = slide_size(parts)

    pages = {}
    for idx, part in enumerate(order, start=1):
        root = etree.fromstring(parts[part])
        rm = rels_map(parts, part)
        shapes = collect_ink(root)
        alts = collect_ink_alts(root, rm, part)
        if shapes or alts:
            pages[idx] = {
                "part": part,
                "shapes": shapes,
                "alts": alts,
                "boxes": [b for _, b in shapes] + [a["box"] for a in alts],
            }

    if not pages:
        print("这个 PPT 里没有找到手写笔迹。")
        print("（支持两种存法：PPT/WPS 的「墨迹」contentPart + InkML，以及自由曲线形状）")
        return []

    print("共 %d 页，其中 %d 页有笔迹：%s" % (len(order), len(pages), sorted(pages)))
    ink_pages = sorted(pages)
    pos_of = {idx: j for j, idx in enumerate(ink_pages)}   # 页号 -> 渲染图序号
    work = Path(tempfile.mkdtemp(prefix="ink2png_"))
    produced = []

    # 先试着用渲染器（PowerPoint / LibreOffice）出高清版；不行就用文件自带图片
    variants = {}
    scale = 0.0
    try:
        def make_variant(bg_hex):
            vparts = dict(parts)
            for idx, page in pages.items():
                vroot = etree.fromstring(parts[page["part"]])
                spTree = vroot.find(qn("p:cSld") + "/" + qn("p:spTree"))
                prune_to_ink(spTree, rels_map(parts, page["part"]))
                set_background(vroot, bg_hex)
                drop_timing(vroot)
                vparts[page["part"]] = etree.tostring(
                    vroot, xml_declaration=True, encoding="UTF-8", standalone=True
                )
            return vparts

        for tag, color in (("white", "FFFFFF"), ("black", "000000")):
            path = work / ("inkonly_%s.pptx" % tag)
            write_deck(make_variant(color), path)
            variants[tag] = render(path, work / tag, dpi, backend, sw, sh, only=ink_pages)
            print("  渲染(%s) %d 页完成" % (tag, len(variants[tag])))
        scale = Image.open(variants["white"][0]).size[0] / float(sw)
        # PowerPoint 只导出带笔迹的页；LibreOffice 会导出整本，这里按实际张数换算
        if len(variants["white"]) != len(ink_pages):
            pos_of = {idx: idx - 1 for idx in pages}
    except RenderError as exc:
        print("  [提示] 没有可用渲染器（%s），改用文件自带图片。" % exc)
        if any(p["shapes"] for p in pages.values()):
            print("  [注意] 本文件含「自由曲线」笔迹，这类笔迹必须有渲染器才能转换。")
        variants, scale = {}, 0.0

    keep_png = mode in ("extract", "both")
    png_dir = out_dir if keep_png else (work / "png")
    png_dir.mkdir(parents=True, exist_ok=True)

    for idx in sorted(pages):
        page = pages[idx]
        img = box_emu = None

        if variants and idx in pos_of and pos_of[idx] < len(variants.get("white", [])):
            img, box_emu = crop_rendered_page(page["boxes"], variants, pos_of[idx], scale, pad)
            if img is not None and img.getchannel("A").getbbox() is None:
                img = box_emu = None      # 渲染器没画出笔迹，退回自带图片

        if img is None and page["alts"]:
            img, box_emu = compose_embedded(parts, page["alts"], pad)

        if img is None:
            if page["shapes"] and not variants:
                print("  [跳过] 第 %d 页是自由曲线笔迹，需要渲染器（PowerPoint 或 LibreOffice）" % idx)
            else:
                print("  [跳过] 第 %d 页没有可输出的笔迹" % idx)
            continue

        png_path = png_dir / ("%sslide%02d_ink.png" % (png_prefix, idx))
        img.save(png_path)
        if keep_png:
            produced.append(png_path)

        if mode in ("replace", "both"):
            src_part = page["part"]
            rels_name = src_part.rsplit("/", 1)[0] + "/_rels/" + src_part.rsplit("/", 1)[-1] + ".rels"
            if rels_name in parts:
                rels_root = etree.fromstring(parts[rels_name])
            else:
                rels_root = etree.Element("{%s}Relationships" % NS_REL)
            rid = next_rid(rels_root)
            media_name = "ppt/media/ink_slide%02d.png" % idx
            media_rel = media_name.replace("ppt/", "", 1)
            rel = etree.SubElement(rels_root, "{%s}Relationship" % NS_REL)
            rel.set("Id", rid)
            rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
            rel.set("Target", "../" + media_rel)
            parts[rels_name] = etree.tostring(
                rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            with open(png_path, "rb") as f:
                parts[media_name] = f.read()
            ensure_png_content_type(parts)

            sroot = etree.fromstring(parts[src_part])
            rm_now = rels_map(parts, src_part)
            new_id = max_shape_id(sroot) + 1
            rep_shapes = collect_ink(sroot)
            rep_alts = collect_ink_alts(sroot, rm_now, src_part)
            replace_ink_with_picture(sroot, rep_shapes, rep_alts, box_emu, media_name, rid, new_id)
            prune_dangling_timing(sroot)
            parts[src_part] = etree.tostring(
                sroot, xml_declaration=True, encoding="UTF-8", standalone=True
            )

        if keep_png:
            print("  \u2713 第 %d 页：%s（%dx%d）" % (idx, png_path.name, img.size[0], img.size[1]))
        else:
            print("  \u2713 第 %d 页笔迹已嵌入 PPT（%dx%d）" % (idx, img.size[0], img.size[1]))

    if mode in ("replace", "both"):
        name = out_stem or src.stem
        out_pptx = out_dir / (name + ".pptx")
        if out_pptx.resolve() == src.resolve():        # 别把原文件覆盖了
            out_pptx = out_dir / (name + " (转换版).pptx")
        write_deck(parts, out_pptx)
        produced.append(out_pptx)
        print("  \u2713 已生成：%s" % out_pptx.name)

    shutil.rmtree(work, ignore_errors=True)
    return produced


def export_slides(src, out_dir, dpi, backend, prefix=""):
    """整页导出 PNG（带笔迹的完整页面）"""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    names, parts = read_deck(src)
    sw, sh = slide_size(parts)
    work = Path(tempfile.mkdtemp(prefix="slidepng_"))
    imgs = render(src, work, dpi, backend, sw, sh)
    for i, p in enumerate(imgs, start=1):
        shutil.copyfile(p, out_dir / ("%sslide%02d.png" % (prefix, i)))
    shutil.rmtree(work, ignore_errors=True)
    print("  已导出 %d 页整页 PNG" % len(imgs))
    return len(imgs)


# ---------------------------------------------------------------- 批量
PPT_SUFFIXES = (".pptx", ".pptm")


def gather_targets(paths, recursive=False):
    """把命令行给的 文件/文件夹 展开成待转换的 pptx 列表"""
    files, seen = [], set()
    for raw in paths:
        p = Path(raw).expanduser()
        if not p.exists():
            print("[跳过] 路径不存在：%s" % p)
            continue
        if p.is_dir():
            if p.name.lower().endswith("_ink"):
                print("[跳过] 这是输出文件夹，不是课件目录：%s" % p)
                continue
            it = p.rglob("*") if recursive else p.glob("*")
            picked = []
            for q in it:
                if not q.is_file() or q.suffix.lower() not in PPT_SUFFIXES:
                    continue
                if q.name.startswith("~$"):
                    continue
                if "_ink" in q.parts:          # 别把上次的输出再吃一遍
                    continue
                picked.append(q)
            picked.sort(key=lambda q: str(q).lower())
            if not picked:
                print("[提示] 文件夹里没有 pptx：%s" % p)
            for q in picked:
                key = str(q.resolve()).lower()
                if key not in seen:
                    seen.add(key)
                    files.append(q)
        else:
            if p.suffix.lower() not in PPT_SUFFIXES:
                print("[跳过] 不是 pptx：%s" % p.name)
                continue
            key = str(p.resolve()).lower()
            if key not in seen:
                seen.add(key)
                files.append(p)
    return files


def out_dir_for(src, out_root, total, mode="both"):
    """输出目录：指定了输出位置就平铺放进去，否则在源文件旁边新建 <文件名>_ink / _png"""
    if out_root:
        return Path(out_root)
    suffix = "_png" if mode == "replace" else "_ink"
    return src.parent / (src.stem + suffix)


def result_marker(src, out_root, total, mode, out_stem=None):
    """已经转换过的标志文件（兼容老版本 <文件名>_png.pptx）"""
    name = out_stem or src.stem
    out_dir = out_dir_for(src, out_root, total, mode)
    if mode in ("replace", "both"):
        cands = [out_dir / (name + ".pptx"), out_dir / (name + "_png.pptx")]
        if not out_root:
            cands.append(src.parent / (src.stem + "_png") / (src.stem + "_png.pptx"))
        # 输出目录就是源目录时，源文件本身不算「已转换」
        return [c for c in cands if c.exists() and c.resolve() != src.resolve()]
    if not out_dir.exists():
        return []
    return list(out_dir.glob("*_ink.png"))


def has_result(src, out_root, total, mode, out_stem=None):
    """这次模式下是否已经有产出，用于批量跳过"""
    return bool(result_marker(src, out_root, total, mode, out_stem))


def unique_stem(stem, used):
    """同一个输出文件夹里避免重名"""
    base, n = stem, 2
    while stem.lower() in used:
        stem = "%s (%d)" % (base, n)
        n += 1
    used.add(stem.lower())
    return stem


def inspect_deck(src):
    """只检查不转换：返回页数、有笔迹的页码、笔迹类型"""
    src = Path(src)
    names, parts = read_deck(src)
    order = slide_part_order(parts)
    sw, sh = slide_size(parts)
    ink_pages, kinds = [], {"ink": 0, "shape": 0}
    for idx, part in enumerate(order, start=1):
        root = etree.fromstring(parts[part])
        rm = rels_map(parts, part)
        shapes = collect_ink(root)
        alts = collect_ink_alts(root, rm, part)
        if shapes or alts:
            ink_pages.append(idx)
            kinds["shape"] += len(shapes)
            kinds["ink"] += len(alts)
    return {
        "file": str(src),
        "ok": True,
        "slides": len(order),
        "ink_pages": ink_pages,
        "ink_kinds": kinds,
        "width_emu": sw,
        "height_emu": sh,
    }


def main(argv=None):
    ap = argparse.ArgumentParser(
        prog="ppt_ink2png",
        description="把 PPT 里的手写笔迹转成透明 PNG，并可生成笔迹已替换为 PNG 的新 PPT（支持批量）。",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="示例：\n"
               "  ppt_ink2png \"E:\\数学\" -o \"D:\\导出\"          # 整个文件夹批量平铺输出到 D:\\导出\n"
               "  ppt_ink2png a.pptx b.pptx --mode extract      # 多个文件，只要透明 PNG\n"
               "  ppt_ink2png \"E:\\数学\" --mode replace          # 只要替换版 pptx\n"
               "  ppt_ink2png \"E:\\数学\" -r --skip-existing      # 含子文件夹，跳过已转换\n"
               "  ppt_ink2png \"E:\\数学\" --list                  # 只检查每份课件有几页笔迹\n",
    )
    ap.add_argument("paths", nargs="*", help="pptx 文件、多个文件或文件夹")
    ap.add_argument("--out", "-o", default=None,
                    help="输出目录（结果平铺在这里；留空则在每个 PPT 旁边建文件夹）")
    ap.add_argument("--dpi", type=int, default=240, help="渲染精度，默认 240（可选 150~600）")
    ap.add_argument("--mode", choices=["extract", "replace", "both", "slide"], default="both",
                    help="extract=只导出笔迹 PNG；replace=只生成替换版 pptx；"
                         "both=PNG + pptx（默认）；slide=整页导出 PNG")
    ap.add_argument("--backend", choices=["auto", "powerpoint", "libreoffice"], default="auto",
                    help="渲染器，默认自动（Windows 优先 PowerPoint）")
    ap.add_argument("-r", "--recursive", action="store_true", help="文件夹模式下含子文件夹")
    ap.add_argument("--skip-existing", action="store_true", help="已经转换过的文件跳过")
    ap.add_argument("--overwrite", action="store_true", help="批量时强制重做已经转换过的文件")
    ap.add_argument("--list", action="store_true", help="只列出每个文件的页数和有笔迹的页码，不转换")
    ap.add_argument("--json", action="store_true", help="输出机器可读的 JSON 结果（日志走 stderr）")
    ap.add_argument("--version", action="version", version="%(prog)s " + __version__)
    args = ap.parse_args(argv)

    if args.json:
        import contextlib
        import io
        import json as _json

        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            data = _run(args)
        sys.stderr.write(buf.getvalue())
        print(_json.dumps(data, ensure_ascii=False, indent=2))
        return 0 if not data.get("failed") else 1
    data = _run(args)
    return 0 if not data.get("failed") else 1


def _run(args):
    if not args.paths:
        print("没有指定文件或文件夹。用 --help 查看用法。")
        return {"failed": ["(no input)"]}

    files = gather_targets(args.paths, args.recursive)
    if not files:
        print("没有找到要转换的 pptx。")
        return {"failed": ["(no pptx)"]}

    if args.list:
        rows = []
        print("=" * 66)
        print("检查 %d 个文件" % len(files))
        print("=" * 66)
        for n, src in enumerate(files, start=1):
            try:
                info = inspect_deck(src)
                rows.append(info)
                pages = info["ink_pages"]
                if pages:
                    print("[%d/%d] %s\n      %d 页，笔迹 %d 页：%s"
                          % (n, len(files), src, info["slides"], len(pages), pages))
                else:
                    print("[%d/%d] %s\n      %d 页，没有笔迹" % (n, len(files), src, info["slides"]))
            except Exception as exc:
                rows.append({"file": str(src), "ok": False, "error": str(exc)})
                print("[%d/%d] %s\n      [读取失败] %s" % (n, len(files), src, exc))
        return {"ok": True, "listed": rows}

    dpi = max(96, min(600, args.dpi))
    total = len(files)
    print("=" * 66)
    print("待转换 %d 个文件，模式=%s，精度=%ddpi" % (total, args.mode, dpi))
    print("=" * 66)

    ok, noink, skipped, failed = [], [], [], []
    used = set()
    try:
        for n, src in enumerate(files, start=1):
            print("\n[%d/%d] %s" % (n, total, src))
            out_dir = out_dir_for(src, args.out, total, args.mode)
            out_stem = unique_stem(src.stem, used)
            done = has_result(src, args.out, total, args.mode, out_stem)
            # 平铺到同一个输出文件夹时，PNG 要带前缀，否则不同课件会互相覆盖
            png_prefix = (out_stem + "_") if (args.out and args.mode != "replace") else ""

            if args.skip_existing and done:
                print("  已转换过，跳过")
                skipped.append(src)
                continue
            # 批量时默认跳过已完成的，避免每次重算；单个文件则总是重新生成
            if total > 1 and not args.overwrite and done and args.mode != "slide":
                print("  已转换过（要重做请加 --overwrite），跳过")
                skipped.append(src)
                continue

            try:
                if args.mode == "slide":
                    export_slides(src, out_dir, dpi, args.backend, prefix=png_prefix)
                    ok.append(src)
                else:
                    produced = process(src, out_dir, dpi, args.mode, args.backend,
                                       out_stem=out_stem, png_prefix=png_prefix)
                    if produced:
                        ok.append(src)
                    elif args.mode in ("replace", "both"):
                        # 没笔迹也照样放进输出文件夹（原样复制，不改内容）
                        dst = out_dir / (out_stem + ".pptx")
                        if dst.resolve() == src.resolve():
                            dst = out_dir / (out_stem + " (转换版).pptx")
                        shutil.copyfile(src, dst)
                        noink.append(src)
                        print("  没有笔迹，已原样复制到：%s" % dst.name)
                    else:
                        noink.append(src)
                        try:
                            if out_dir.exists() and not any(out_dir.iterdir()):
                                out_dir.rmdir()      # 没笔迹就别留空文件夹
                        except OSError:
                            pass
            except RenderError as exc:
                print("  [失败] 渲染失败：%s" % exc)
                print("  请安装 PowerPoint（Windows）或 LibreOffice，或加 --backend 指定。")
                failed.append((src, str(exc)))
            except SystemExit as exc:
                print("  [失败] %s" % exc)
                failed.append((src, str(exc)))
            except Exception as exc:
                print("  [失败] %s: %s" % (type(exc).__name__, exc))
                failed.append((src, str(exc)))
    finally:
        close_renderer()

    print("\n" + "=" * 66)
    print("完成：成功 %d，无笔迹 %d，跳过 %d，失败 %d（共 %d）"
          % (len(ok), len(noink), len(skipped), len(failed), total))
    if noink:
        print("\n没有笔迹的文件（已原样复制到输出目录）：")
        for s in noink:
            print("  - %s" % s)
    if failed:
        print("\n失败的文件：")
        for s, e in failed:
            print("  - %s  (%s)" % (s, e[:80]))
    print("=" * 66)
    return {
        "ok": not failed,
        "total": total,
        "mode": args.mode,
        "dpi": dpi,
        "success": [str(s) for s in ok],
        "no_ink": [str(s) for s in noink],
        "skipped": [str(s) for s in skipped],
        "failed": [{"file": str(s), "error": e} for s, e in failed],
    }


if __name__ == "__main__":
    sys.exit(main())
