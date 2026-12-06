# -*- coding: utf-8 -*-
"""
极简 PPTX 生成器（零依赖，只用标准库）。

只做科研组会够用的东西：白底、标题、要点、图片、页码。
PPTX 本质上就是 ZIP + XML，这里手写最小可用的包结构。

对外只暴露 build(slides, template) -> bytes
    slides 里每项：
      {"kind": "cover",  "title": "...", "sub": "...", "meta": ["...","..."]}
      {"kind": "bullets","title": "...", "sub": "...", "bullets": ["..."]}
      {"kind": "photo",  "title": "...", "sub": "...", "bullets": [...],
                         "image": b"...", "ext": "jpeg"}
"""

import io
import random
import zipfile
from xml.sax.saxutils import escape as _esc

EMU_IN = 914400
SLIDE_W = int(13.333 * EMU_IN)
SLIDE_H = int(7.5 * EMU_IN)

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')

FONT_EA = "Microsoft YaHei"
FONT_LATIN = "Arial"


def E(v):
    return _esc(str(v if v is not None else ""))


def _inch(v):
    return int(round(v * EMU_IN))


# --------------------------------------------------------------------------
# 固定的包结构（内容类型 / rels / master / layout / theme / docProps）
# --------------------------------------------------------------------------

def _content_types(n_slides, has_media):
    over = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ]
    for i in range(1, n_slides + 1):
        over.append('<Override PartName="/ppt/slides/slide%d.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' % i)
    defaults = ('<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>')
    if has_media:
        defaults += ('<Default Extension="jpeg" ContentType="image/jpeg"/>'
                     '<Default Extension="jpg" ContentType="image/jpeg"/>'
                     '<Default Extension="png" ContentType="image/png"/>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            + defaults + "".join(over) + "</Types>")


def _root_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
            '</Relationships>')


def _presentation(n_slides):
    ids = "".join('<p:sldId id="%d" r:id="rId%d"/>' % (256 + i, i + 2) for i in range(n_slides))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation %s>'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:sldIdLst>%s</p:sldIdLst>'
            '<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/>'
            '</p:presentation>' % (NS, ids, SLIDE_W, SLIDE_H))


def _presentation_rels(n_slides):
    rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>']
    for i in range(1, n_slides + 1):
        rels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide%d.xml"/>' % (i + 1, i))
    rels.append("</Relationships>")
    return "".join(rels)


def _slide_master(accent):
    empty_tree = ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
                  '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree>')
    style = '<p:lvl1pPr><a:defRPr sz="2000"/></p:lvl1pPr>'
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldMaster %s><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
            '<a:effectLst/></p:bgPr></p:bg>%s</p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
            'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" '
            'hlink="hlink" folHlink="folHlink"/>'
            '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
            '<p:txStyles><p:titleStyle>%s</p:titleStyle><p:bodyStyle>%s</p:bodyStyle>'
            '<p:otherStyle>%s</p:otherStyle></p:txStyles></p:sldMaster>' % (NS, empty_tree, style, style, style))


def _slide_master_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
            '</Relationships>')


def _slide_layout():
    empty_tree = ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
                  '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sldLayout %s type="blank" preserve="1"><p:cSld name="Blank">%s</p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>' % (NS, empty_tree))


def _slide_layout_rels():
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            '</Relationships>')


def _theme(accent="0F766E"):
    clr = ('<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
           '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
           '<a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>'
           '<a:accent1><a:srgbClr val="%s"/></a:accent1>' % accent +
           ''.join('<a:accent%d><a:srgbClr val="%s"/></a:accent%d>' % (i, c, i)
                   for i, c in ((2, "334155"), (3, "B45309"), (4, "6D28D9"), (5, "BE185D"), (6, "0E7490"))) +
           '<a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>')
    fonts = ('<a:majorFont><a:latin typeface="%s"/><a:ea typeface="%s"/><a:cs typeface=""/></a:majorFont>'
             '<a:minorFont><a:latin typeface="%s"/><a:ea typeface="%s"/><a:cs typeface=""/></a:minorFont>'
             % (FONT_LATIN, FONT_EA, FONT_LATIN, FONT_EA))
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    fmt = ('<a:fmtScheme name="Office">'
           '<a:fillStyleLst>' + fill * 3 + '</a:fillStyleLst>'
           '<a:lnStyleLst>' + ('<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>') * 3 + '</a:lnStyleLst>'
           '<a:effectStyleLst>' + ('<a:effectStyle><a:effectLst/></a:effectStyle>') * 3 + '</a:effectStyleLst>'
           '<a:bgFillStyleLst>' + fill * 3 + '</a:bgFillStyleLst>'
           '</a:fmtScheme>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="LabNote">'
            '<a:themeElements><a:clrScheme name="LabNote">%s</a:clrScheme>'
            '<a:fontScheme name="LabNote">%s</a:fontScheme><a:fmtScheme name="LabNote">%s</a:fmtScheme>'
            '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
            % (clr, fonts, fmt))


def _core_props(title, author):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            '<dc:title>%s</dc:title><dc:creator>%s</dc:creator><cp:lastModifiedBy>%s</cp:lastModifiedBy>'
            '</cp:coreProperties>' % (E(title), E(author), E(author)))


def _app_props(n_slides):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<Application>LabNote</Application><Slides>%d</Slides><PresentationFormat>On-screen Show (16:9)</PresentationFormat>'
            '</Properties>' % n_slides)


# --------------------------------------------------------------------------
# 幻灯片内容
# --------------------------------------------------------------------------

def _sp_tree_open():
    return ('<p:sld %s><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' % NS)


def _sp_tree_close():
    return '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'


def _txbox(sid, name, x, y, w, h, paragraphs, anchor="t", inset=0):
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            '<p:txBody><a:bodyPr wrap="square" lIns="%d" tIns="%d" rIns="%d" bIns="%d" anchor="%s"/>'
            '<a:lstStyle/>%s</p:txBody></p:sp>'
            % (sid, name, x, y, w, h, inset, inset, inset, inset, anchor, "".join(paragraphs)))


def _para(text, sz=1800, bold=False, color="111827", bullet=False,
          space_before=0, align="l", line_spacing=None):
    ppr_attrs = ' algn="%s"' % align
    if space_before:
        ppr_attrs += ' spcBef="%d"' % space_before
    if line_spacing:
        ppr_attrs += ' lnSpc="%d"' % line_spacing
    bu = '<a:buChar char="•"/>' if bullet else '<a:buNone/>'
    return ('<a:p><a:pPr%s>%s</a:pPr>'
            '<a:r><a:rPr lang="zh-CN" sz="%d" b="%s" dirty="0"><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
            '<a:latin typeface="%s"/><a:ea typeface="%s"/></a:rPr><a:t>%s</a:t></a:r></a:p>'
            % (ppr_attrs, bu, sz, "1" if bold else "0", color, FONT_LATIN, FONT_EA, E(text)))


def _line(sid, x, y, w, color="D1D5DB", thickness=12700):
    return ('<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="%d" name="Line"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="0"/></a:xfrm>'
            '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
            '<a:ln w="%d"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'
            % (sid, x, y, w, thickness, color))


def _rect(sid, x, y, w, h, color):
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name="Accent"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
            % (sid, x, y, w, h, color))


def _picture(sid, rid, x, y, w, h):
    return ('<p:pic><p:nvPicPr><p:cNvPr id="%d" name="Picture"/><p:cNvPicPr>'
            '<a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
            % (sid, rid, x, y, w, h))


def _footer(n, total, template, accent):
    color = "9CA3AF"
    left = _txbox(60, "Footer", _inch(0.7), _inch(6.95), _inch(6), _inch(0.35),
                  [_para("LabNote · 组会汇报", sz=1000, color=color)])
    right = _txbox(61, "PageNo", _inch(11.6), _inch(6.95), _inch(1.1), _inch(0.35),
                   [_para("%d / %d" % (n, total), sz=1000, color=color, align="r")])
    return left + right


def _slide_cover(data, template, accent):
    parts = [_sp_tree_open()]
    if template == 1:
        parts.append(_rect(2, 0, 0, _inch(0.22), SLIDE_H, accent))
    parts.append(_txbox(3, "Title", _inch(0.9), _inch(2.2), _inch(11.4), _inch(1.4),
                        [_para(data.get("title", ""), sz=4000, bold=True, color="111827")]))
    sub = data.get("sub") or ""
    if sub:
        parts.append(_txbox(4, "Sub", _inch(0.9), _inch(3.55), _inch(11.4), _inch(0.7),
                            [_para(sub, sz=2000, color="4B5563")]))
    meta = data.get("meta") or []
    if meta:
        paras = [_para(m, sz=1400, color="6B7280", space_before=400) for m in meta]
        parts.append(_txbox(5, "Meta", _inch(0.9), _inch(4.5), _inch(11.4), _inch(1.6), paras))
    parts.append(_line(6, _inch(0.9), _inch(2.1), _inch(3.2), accent, 19050))
    parts.append(_sp_tree_close())
    return "".join(parts)


def _slide_bullets(data, template, accent):
    parts = [_sp_tree_open()]
    if template == 1:
        parts.append(_rect(2, 0, 0, SLIDE_W, _inch(0.14), accent))
    parts.append(_txbox(3, "Title", _inch(0.8), _inch(0.55), _inch(11.7), _inch(0.9),
                        [_para(data.get("title", ""), sz=2800, bold=True, color="111827")]))
    sub = data.get("sub") or ""
    if sub:
        parts.append(_txbox(4, "Sub", _inch(0.8), _inch(1.42), _inch(11.7), _inch(0.45),
                            [_para(sub, sz=1400, color="6B7280")]))
    parts.append(_line(5, _inch(0.8), _inch(1.95), _inch(11.7), "E5E7EB", 9525))
    bullets = [b for b in (data.get("bullets") or []) if str(b).strip()]
    if bullets:
        n = len(bullets)
        sz = 2000 if n <= 4 else (1800 if n <= 6 else (1600 if n <= 8 else 1400))
        paras = []
        for b in bullets[:10]:
            paras.append(_para(b, sz=sz, color="1F2937", bullet=True, space_before=600 if paras else 0))
        parts.append(_txbox(6, "Body", _inch(0.85), _inch(2.25), _inch(11.6), _inch(4.4),
                            paras, anchor="t", inset=45720))
    parts.append(_sp_tree_close())
    return "".join(parts)


def _slide_photo(data, template, accent, rects):
    """rects: 图片在页面上的英寸 (x, y, w, h)，由调用方按比例算好"""
    parts = [_sp_tree_open()]
    if template == 1:
        parts.append(_rect(2, 0, 0, SLIDE_W, _inch(0.14), accent))
    parts.append(_txbox(3, "Title", _inch(0.8), _inch(0.45), _inch(11.7), _inch(0.8),
                        [_para(data.get("title", ""), sz=2400, bold=True, color="111827")]))
    sub = data.get("sub") or ""
    if sub:
        parts.append(_txbox(4, "Sub", _inch(0.8), _inch(1.2), _inch(11.7), _inch(0.4),
                            [_para(sub, sz=1200, color="6B7280")]))
    bullets = [b for b in (data.get("bullets") or []) if str(b).strip()]
    if bullets:
        parts.append(_txbox(5, "Note", _inch(0.8), _inch(5.9), _inch(11.7), _inch(0.9),
                            [_para("；".join(bullets[:2])[:80], sz=1200, color="6B7280")]))
    x, y, w, h = rects
    parts.append(_picture(6, "rId2", _inch(x), _inch(y), _inch(w), _inch(h)))
    parts.append(_sp_tree_close())
    return "".join(parts)


def _fit_rect(img_w, img_h, box_x, box_y, box_w, box_h):
    if not img_w or not img_h:
        img_w, img_h = 4, 3
    scale = min(box_w / img_w, box_h / img_h)
    w = img_w * scale
    h = img_h * scale
    x = box_x + (box_w - w) / 2
    y = box_y + (box_h - h) / 2
    return x, y, w, h


# --------------------------------------------------------------------------
# 对外入口
# --------------------------------------------------------------------------

def build(slides, template=None, title="组会汇报", author="LabNote"):
    """生成 PPTX 字节流。template: 0=纯白极简 1=顶部色带；None 则随机。"""
    if template is None:
        template = random.choice([0, 1])
    accent = "0F766E" if template == 0 else "0F766E"
    total = len(slides)
    media = []          # [(name, bytes, ext)]
    slide_xml = []      # [(xml, [(rid, media_name)])]

    for idx, sl in enumerate(slides, 1):
        kind = sl.get("kind", "bullets")
        if kind == "cover":
            body = _slide_cover(sl, template, accent)
            xml = body[:-len(_sp_tree_close())] + _footer(idx, total, template, accent) + _sp_tree_close()
            slide_xml.append((xml, []))
        elif kind == "photo" and sl.get("image"):
            ext = (sl.get("ext") or "jpeg").lower()
            ext = "png" if ext == "png" else "jpeg"
            name = "image%d.%s" % (len(media) + 1, "png" if ext == "png" else "jpeg")
            media.append((name, sl["image"], ext))
            rects = _fit_rect(sl.get("img_w"), sl.get("img_h"), 1.0, 2.0, 11.3, 3.9)
            body = _slide_photo(sl, template, accent, rects)
            slide_xml.append((body[:-len(_sp_tree_close())] + _footer(idx, total, template, accent) + _sp_tree_close(),
                              [("rId2", name)]))
        else:
            body = _slide_bullets(sl, template, accent)
            slide_xml.append((body[:-len(_sp_tree_close())] + _footer(idx, total, template, accent) + _sp_tree_close(),
                              []))

    has_media = any(sl.get("kind") == "photo" and sl.get("image") for sl in slides)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _content_types(total, has_media))
        z.writestr("_rels/.rels", _root_rels())
        z.writestr("docProps/core.xml", _core_props(title, author))
        z.writestr("docProps/app.xml", _app_props(total))
        z.writestr("ppt/presentation.xml", _presentation(total))
        z.writestr("ppt/_rels/presentation.xml.rels", _presentation_rels(total))
        z.writestr("ppt/slideMasters/slideMaster1.xml", _slide_master(accent))
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", _slide_master_rels())
        z.writestr("ppt/slideLayouts/slideLayout1.xml", _slide_layout())
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", _slide_layout_rels())
        z.writestr("ppt/theme/theme1.xml", _theme(accent))
        for i, (xml, rels) in enumerate(slide_xml, 1):
            z.writestr("ppt/slides/slide%d.xml" % i, xml)
            items = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                     '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
                     '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>']
            for rid, mname in rels:
                items.append('<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/%s"/>' % (rid, mname))
            items.append("</Relationships>")
            z.writestr("ppt/slides/_rels/slide%d.xml.rels" % i, "".join(items))
        for name, data, ext in media:
            z.writestr("ppt/media/" + name, data)
    return buf.getvalue()
