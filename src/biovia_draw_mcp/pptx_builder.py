"""OOXML PowerPoint (.pptx) presentation builder with genuine embedded BIOVIA Draw OLE objects."""

import os
import zipfile
from xml.sax.saxutils import escape

EMU_PER_PT = 12700
# 16:9 widescreen slide (13.333 in x 7.5 in = 12192000 x 6858000 EMU)
SLIDE_W = 12192000
SLIDE_H = 6858000

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _fit_emu(width_px: int, height_px: int, max_w_emu: int, max_h_emu: int):
    w_emu = max(1, int(round(width_px * 0.75 * EMU_PER_PT)))
    h_emu = max(1, int(round(height_px * 0.75 * EMU_PER_PT)))
    scale = min(max_w_emu / w_emu, max_h_emu / h_emu)
    return int(round(w_emu * scale)), int(round(h_emu * scale))


def _text_box_xml(shape_id: int, name: str, x: int, y: int, cx: int, cy: int,
                  lines: list, font_size_pt: int = 18, bold: bool = False, color: str = "1F2937") -> str:
    sz = font_size_pt * 100
    b_attr = ' b="1"' if bold else ""
    paras = []
    for ln in lines:
        paras.append(
            "<a:p>"
            f'<a:r><a:rPr lang="en-US" sz="{sz}"{b_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            '<a:latin typeface="Calibri"/>'
            "</a:rPr>"
            f"<a:t>{escape(str(ln))}</a:t></a:r>"
            "</a:p>"
        )
    if not paras:
        paras.append("<a:p><a:endParaRPr lang=\"en-US\"/></a:p>")
    return (
        "<p:sp>"
        "<p:nvSpPr>"
        f'<p:cNvPr id="{shape_id}" name="{escape(name)}"/>'
        '<p:cNvSpPr txBox="1"/>'
        "<p:nvPr/>"
        "</p:nvSpPr>"
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "<a:noFill/>"
        "</p:spPr>"
        "<p:txBody>"
        '<a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/>'
        "<a:lstStyle/>"
        + "".join(paras)
        + "</p:txBody>"
        "</p:sp>"
    )


def _ole_graphic_frame_xml(shape_id: int, pic_id: int, x: int, y: int, cx: int, cy: int,
                           ole_rid: str, img_rid: str, prog_id: str) -> str:
    return (
        "<p:graphicFrame>"
        "<p:nvGraphicFramePr>"
        f'<p:cNvPr id="{shape_id}" name="BIOVIA Draw Structure {shape_id}"/>'
        '<p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr>'
        "<p:nvPr/>"
        "</p:nvGraphicFramePr>"
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>'
        "<a:graphic>"
        '<a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
        f'<p:oleObj name="BIOVIA Draw Object" imgW="{cx}" imgH="{cy}" '
        f'progId="{escape(prog_id)}" r:id="{ole_rid}">'
        "<p:embed/>"
        "<p:pic>"
        "<p:nvPicPr>"
        f'<p:cNvPr id="{pic_id}" name="Preview {pic_id}"/>'
        "<p:cNvPicPr/>"
        "<p:nvPr/>"
        "</p:nvPicPr>"
        "<p:blipFill>"
        f'<a:blip r:embed="{img_rid}"/>'
        "<a:stretch><a:fillRect/></a:stretch>"
        "</p:blipFill>"
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</p:spPr>"
        "</p:pic>"
        "</p:oleObj>"
        "</a:graphicData>"
        "</a:graphic>"
        "</p:graphicFrame>"
    )


def _plain_pic_xml(pic_id: int, x: int, y: int, cx: int, cy: int, img_rid: str) -> str:
    """Fallback high-DPI picture shape for Linux/macOS (RDKit backend without Windows OLE)."""
    return (
        "<p:pic>"
        "<p:nvPicPr>"
        f'<p:cNvPr id="{pic_id}" name="Chemical Structure {pic_id}"/>'
        "<p:cNvPicPr/>"
        "<p:nvPr/>"
        "</p:nvPicPr>"
        "<p:blipFill>"
        f'<a:blip r:embed="{img_rid}"/>'
        "<a:stretch><a:fillRect/></a:stretch>"
        "</p:blipFill>"
        "<p:spPr>"
        f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</p:spPr>"
        "</p:pic>"
    )


def build_pptx_with_ole(output_pptx_path: str, slides_spec: list, ole_assets: list) -> dict:
    """
    Build a 16:9 PowerPoint (.pptx) presentation where each slide embeds a genuine
    BIOVIA Draw OLE object (MDLDrawOLE.MDLDrawObject.1) alongside title & notes.
    """
    if len(slides_spec) != len(ole_assets):
        raise ValueError("slides_spec and ole_assets must have equal length.")

    out_abs = os.path.abspath(output_pptx_path)
    os.makedirs(os.path.dirname(out_abs), exist_ok=True)

    ct_overrides = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    pres_rels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
    ]
    sld_id_list = []

    slide_xmls = {}
    slide_rels_xmls = {}
    media_files = {}
    ole_files = {}

    for idx, (spec, asset) in enumerate(zip(slides_spec, ole_assets), start=1):
        rid = f"rId{idx + 1}"
        pres_rels.append(
            f'<Relationship Id="{rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
            f'Target="slides/slide{idx}.xml"/>'
        )
        sld_id_list.append(f'<p:sldId id="{255 + idx}" r:id="{rid}"/>')
        ct_overrides.append(
            f'<Override PartName="/ppt/slides/slide{idx}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        )

        img_name = f"image{idx}.png"
        with open(asset["png_path"], "rb") as f:
            media_files[f"ppt/media/{img_name}"] = f.read()

        ole_bin = asset.get("ole_bin_path")
        has_ole = bool(ole_bin and os.path.isfile(ole_bin))
        if has_ole:
            ole_name = f"oleObject{idx}.bin"
            with open(ole_bin, "rb") as f:
                ole_files[f"ppt/embeddings/{ole_name}"] = f.read()
            slide_rels_xmls[f"ppt/slides/_rels/slide{idx}.xml.rels"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="{PKG_REL_NS}">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/{ole_name}"/>'
                f'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{img_name}"/>'
                "</Relationships>"
            )
        else:
            slide_rels_xmls[f"ppt/slides/_rels/slide{idx}.xml.rels"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="{PKG_REL_NS}">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                f'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{img_name}"/>'
                "</Relationships>"
            )

        title = spec.get("title") or f"Structure {idx}"
        subtitle = spec.get("subtitle") or ""
        bullets = spec.get("bullets") or []
        if isinstance(bullets, str):
            bullets = [b.strip() for b in bullets.splitlines() if b.strip()]

        has_notes = bool(bullets)
        # Layout: if bullets present -> formula on left (55%), notes on right (40%); else centered big formula
        if has_notes:
            box_x, box_y, box_w, box_h = 550000, 1550000, 6200000, 4600000
        else:
            box_x, box_y, box_w, box_h = 1100000, 1550000, 10000000, 4700000

        cx, cy = _fit_emu(int(asset.get("width_px", 240)), int(asset.get("height_px", 180)), box_w, box_h)
        off_x = box_x + (box_w - cx) // 2
        off_y = box_y + (box_h - cy) // 2

        shapes = [
            _text_box_xml(2, "Title", 550000, 320000, 11092000, 620000, [title], font_size_pt=28, bold=True, color="0F172A"),
        ]
        if subtitle:
            shapes.append(
                _text_box_xml(3, "Subtitle", 550000, 940000, 11092000, 420000, [subtitle], font_size_pt=16, bold=False, color="475569")
            )
        if has_ole:
            shapes.append(
                _ole_graphic_frame_xml(
                    4, 5, off_x, off_y, cx, cy, "rId2", "rId3",
                    asset.get("prog_id", "MDLDrawOLE.MDLDrawObject.1"),
                )
            )
        else:
            shapes.append(_plain_pic_xml(4, off_x, off_y, cx, cy, "rId3"))
        if has_notes:
            bullet_lines = [f"• {b}" for b in bullets]
            shapes.append(
                _text_box_xml(6, "Notes", 7050000, 1650000, 4600000, 4500000, bullet_lines, font_size_pt=16, bold=False, color="1E293B")
            )

        slide_xmls[f"ppt/slides/slide{idx}.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}" xmlns:mc="{MC_NS}">'
            "<p:cSld>"
            '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            "<p:spTree>"
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            + "".join(shapes)
            + "</p:spTree>"
            "</p:cSld>"
            "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
            "</p:sld>"
        )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Types xmlns="{CT_NS}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>'
        + "".join(ct_overrides)
        + "</Types>"
    )

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        "</Relationships>"
    )

    presentation_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:presentation xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f'<p:sldIdLst>{"".join(sld_id_list)}</p:sldIdLst>'
        f'<p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        "</p:presentation>"
    )

    presentation_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        + "".join(pres_rels)
        + "</Relationships>"
    )

    slide_master_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sldMaster xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        "</p:spTree></p:cSld>"
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
        '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>'
        "</p:sldMaster>"
    )

    slide_master_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        "</Relationships>"
    )

    slide_layout_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sldLayout xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}" type="blank">'
        '<p:cSld name="Blank"><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        "</p:spTree></p:cSld>"
        "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
        "</p:sldLayout>"
    )

    slide_layout_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
        "</Relationships>"
    )

    theme_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<a:theme xmlns:a="{A_NS}" name="Office Theme">'
        "<a:themeElements>"
        '<a:clrScheme name="Office">'
        '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
        '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="1F497D"/></a:dk2>'
        '<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>'
        '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>'
        '<a:accent2><a:srgbClr val="C0504D"/></a:accent2>'
        '<a:accent3><a:srgbClr val="9BBB59"/></a:accent3>'
        '<a:accent4><a:srgbClr val="8064A2"/></a:accent4>'
        '<a:accent5><a:srgbClr val="4BACC6"/></a:accent5>'
        '<a:accent6><a:srgbClr val="F79646"/></a:accent6>'
        '<a:hlink><a:srgbClr val="0000FF"/></a:hlink>'
        '<a:folHlink><a:srgbClr val="800080"/></a:folHlink>'
        "</a:clrScheme>"
        '<a:fontScheme name="Office">'
        '<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
        '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
        "</a:fontScheme>"
        '<a:fmtScheme name="Office">'
        '<a:fillStyleLst>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '</a:fillStyleLst>'
        '<a:lnStyleLst>'
        '<a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
        '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
        '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
        '</a:lnStyleLst>'
        '<a:effectStyleLst>'
        '<a:effectStyle><a:effectLst/></a:effectStyle>'
        '<a:effectStyle><a:effectLst/></a:effectStyle>'
        '<a:effectStyle><a:effectLst/></a:effectStyle>'
        '</a:effectStyleLst>'
        '<a:bgFillStyleLst>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
        '</a:bgFillStyleLst>'
        "</a:fmtScheme>"
        "</a:themeElements>"
        "</a:theme>"
    )

    with zipfile.ZipFile(out_abs, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("ppt/presentation.xml", presentation_xml)
        z.writestr("ppt/_rels/presentation.xml.rels", presentation_rels)
        z.writestr("ppt/slideMasters/slideMaster1.xml", slide_master_xml)
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", slide_master_rels)
        z.writestr("ppt/slideLayouts/slideLayout1.xml", slide_layout_xml)
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", slide_layout_rels)
        z.writestr("ppt/theme/theme1.xml", theme_xml)
        for k, v in slide_xmls.items():
            z.writestr(k, v)
        for k, v in slide_rels_xmls.items():
            z.writestr(k, v)
        for k, v in media_files.items():
            z.writestr(k, v)
        for k, v in ole_files.items():
            z.writestr(k, v)

    return {
        "ok": True,
        "pptx_path": out_abs,
        "pptx_bytes": os.path.getsize(out_abs),
        "slides_count": len(slides_spec),
        "embedded_ole_objects": len(ole_files),
        "embedding_mode": "ole" if ole_files else "image",
    }
