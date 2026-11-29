"""OOXML Word (.docx) builder and in-place BIOVIA Draw OLE object injector."""

import os
import re
import xml.etree.ElementTree as ET
import zipfile
from xml.sax.saxutils import escape

from .chem_utils import validate_non_wikipedia_url

CM_TO_TWIPS = 566.929133858
PT_TO_HALF_PT = 2

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_TYPE_OLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
REL_TYPE_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
REL_TYPE_STYLES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"


def cm_to_twips(cm: float) -> int:
    return int(round(cm * CM_TO_TWIPS))


def _rpr_xml(font_name: str, font_size_pt: float, bold: bool = False, italic: bool = False,
             underline: bool = False, color: str = None, subscript: bool = False, superscript: bool = False) -> str:
    sz = int(round(font_size_pt * PT_TO_HALF_PT))
    parts = [
        f'<w:rFonts w:ascii="{escape(font_name)}" w:hAnsi="{escape(font_name)}" w:cs="{escape(font_name)}"/>'
    ]
    if bold:
        parts.append("<w:b/>")
    if italic:
        parts.append("<w:i/>")
    if color:
        parts.append(f'<w:color w:val="{escape(color)}"/>')
    if underline:
        parts.append('<w:u w:val="single"/>')
    parts.append(f'<w:sz w:val="{sz}"/>')
    parts.append(f'<w:szCs w:val="{sz}"/>')
    if subscript:
        parts.append('<w:vertAlign w:val="subscript"/>')
    elif superscript:
        parts.append('<w:vertAlign w:val="superscript"/>')
    return "<w:rPr>" + "".join(parts) + "</w:rPr>"


def _run_xml(text: str, font_name: str, font_size_pt: float, **kwargs) -> str:
    rpr = _rpr_xml(font_name, font_size_pt, **kwargs)
    return f'<w:r>{rpr}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def _formula_runs_xml(formula: str, font_name: str, font_size_pt: float) -> str:
    """Render chemical formula like C9H8O4 or C15H12N2O2·HCl with proper Word subscripts."""
    if not formula:
        return ""
    sub_map = str.maketrans("₀₁₂₃₄₅₆₇₈₉", "0123456789")
    norm = formula.translate(sub_map)
    runs = []
    token_re = re.compile(r"([A-Za-z)\]])(\d+)")
    pos = 0
    for m in token_re.finditer(norm):
        if m.start() > pos:
            runs.append(_run_xml(norm[pos:m.start()], font_name, font_size_pt))
        runs.append(_run_xml(m.group(1), font_name, font_size_pt))
        runs.append(_run_xml(m.group(2), font_name, font_size_pt, subscript=True))
        pos = m.end()
    if pos < len(norm):
        runs.append(_run_xml(norm[pos:], font_name, font_size_pt))
    return "".join(runs)


def _ppr_xml(line_spacing: float = 1.15, first_line_cm: float = 0.0, align: str = None,
             space_before_pt: float = 0.0, space_after_pt: float = 0.0, keep_next: bool = False) -> str:
    line_val = int(round(line_spacing * 240))
    before_tw = int(round(space_before_pt * 20))
    after_tw = int(round(space_after_pt * 20))
    parts = [f'<w:spacing w:before="{before_tw}" w:after="{after_tw}" w:line="{line_val}" w:lineRule="auto"/>']
    if keep_next:
        parts.append("<w:keepNext/>")
    if first_line_cm and first_line_cm > 0:
        parts.append(f'<w:ind w:firstLine="{cm_to_twips(first_line_cm)}"/>')
    if align:
        parts.append(f'<w:jc w:val="{escape(align)}"/>')
    return "<w:pPr>" + "".join(parts) + "</w:pPr>"


def _paragraph_xml(runs_xml: str, line_spacing: float = 1.15, first_line_cm: float = 0.0,
                   align: str = None, space_before_pt: float = 0.0, space_after_pt: float = 0.0,
                   keep_next: bool = False) -> str:
    ppr = _ppr_xml(line_spacing, first_line_cm, align, space_before_pt, space_after_pt, keep_next=keep_next)
    return f"<w:p>{ppr}{runs_xml}</w:p>"


def _ole_object_xml(shape_id: str, obj_id: str, img_rid: str, ole_rid: str,
                    width_pt: float, height_pt: float, include_shapetype: bool = False,
                    prog_id: str = "MDLDrawOLE.MDLDrawObject.1") -> str:
    dxa_orig = int(round(width_pt * 20))
    dya_orig = int(round(height_pt * 20))
    shapetype_xml = ""
    if include_shapetype:
        shapetype_xml = (
            '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
            'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
            '<v:stroke joinstyle="miter"/>'
            '<v:formulas>'
            '<v:f eqn="if lineDrawn pixelLineWidth 0"/>'
            '<v:f eqn="sum @0 1 0"/>'
            '<v:f eqn="sum 0 0 @1"/>'
            '<v:f eqn="prod @2 1 2"/>'
            '<v:f eqn="prod @3 21600 pixelWidth"/>'
            '<v:f eqn="prod @3 21600 pixelHeight"/>'
            '<v:f eqn="sum @0 0 1"/>'
            '<v:f eqn="prod @6 1 2"/>'
            '<v:f eqn="prod @7 21600 pixelWidth"/>'
            '<v:f eqn="sum @8 21600 0"/>'
            '<v:f eqn="prod @7 21600 pixelHeight"/>'
            '<v:f eqn="sum @10 21600 0"/>'
            '</v:formulas>'
            '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
            '<o:lock v:ext="edit" aspectratio="t"/>'
            '</v:shapetype>'
        )
    return (
        "<w:r>"
        f'<w:object w:dxaOrig="{dxa_orig}" w:dyaOrig="{dya_orig}">'
        f"{shapetype_xml}"
        f'<v:shape id="{shape_id}" type="#_x0000_t75" '
        f'style="width:{width_pt:.2f}pt;height:{height_pt:.2f}pt" o:ole="">'
        f'<v:imagedata r:id="{img_rid}" o:title=""/>'
        "</v:shape>"
        f'<o:OLEObject Type="Embed" ProgID="{escape(prog_id)}" '
        f'ShapeID="{shape_id}" DrawAspect="Content" ObjectID="{obj_id}" r:id="{ole_rid}"/>'
        "</w:object>"
        "</w:r>"
    )


def _inline_image_run_xml(shape_id: str, img_rid: str, width_pt: float, height_pt: float,
                          include_shapetype: bool = False) -> str:
    """Fallback inline image run for Linux/macOS (RDKit backend without Windows OLE storage)."""
    shapetype_xml = ""
    if include_shapetype:
        shapetype_xml = (
            '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
            'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
            '<v:stroke joinstyle="miter"/>'
            '<v:formulas>'
            '<v:f eqn="if lineDrawn pixelLineWidth 0"/>'
            '<v:f eqn="sum @0 1 0"/>'
            '<v:f eqn="sum 0 0 @1"/>'
            '<v:f eqn="prod @2 1 2"/>'
            '<v:f eqn="prod @3 21600 pixelWidth"/>'
            '<v:f eqn="prod @3 21600 pixelHeight"/>'
            '<v:f eqn="sum @0 0 1"/>'
            '<v:f eqn="prod @6 1 2"/>'
            '<v:f eqn="prod @7 21600 pixelWidth"/>'
            '<v:f eqn="sum @8 21600 0"/>'
            '<v:f eqn="prod @7 21600 pixelHeight"/>'
            '<v:f eqn="sum @10 21600 0"/>'
            '</v:formulas>'
            '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
            '<o:lock v:ext="edit" aspectratio="t"/>'
            '</v:shapetype>'
        )
    return (
        "<w:r>"
        "<w:pict>"
        f"{shapetype_xml}"
        f'<v:shape id="{shape_id}" type="#_x0000_t75" '
        f'style="width:{width_pt:.2f}pt;height:{height_pt:.2f}pt">'
        f'<v:imagedata r:id="{img_rid}" o:title=""/>'
        "</v:shape>"
        "</w:pict>"
        "</w:r>"
    )


def fit_dimensions_pt(width_px: int, height_px: int, max_w_pt: float = 99.0, max_h_pt: float = 112.0):
    w_pt = max(20.0, width_px * 0.75)
    h_pt = max(20.0, height_px * 0.75)
    scale = min(max_w_pt / w_pt, max_h_pt / h_pt, 1.0)
    return w_pt * scale, h_pt * scale


def _format_properties_cell(props, font_name: str, font_size_pt: float, line_spacing: float) -> str:
    if isinstance(props, str):
        lines = [ln.strip() for ln in props.splitlines() if ln.strip()]
        paras = []
        for ln in lines:
            if ":" in ln:
                label, val = ln.split(":", 1)
                runs = (
                    _run_xml(label.strip() + ":", font_name, font_size_pt, bold=True)
                    + _run_xml(" " + val.strip(), font_name, font_size_pt)
                )
            else:
                runs = _run_xml(ln, font_name, font_size_pt)
            paras.append(_paragraph_xml(runs, line_spacing=line_spacing))
        return "".join(paras) if paras else _paragraph_xml("", line_spacing=line_spacing)

    if isinstance(props, dict):
        label_map = [
            ("iupac_name", "Название ИЮПАК"),
            ("molar_mass", "Молярная масса"),
            ("melting_point", "Температура плавления"),
            ("density", "Плотность"),
            ("boiling_point", "Температура кипения"),
            ("solubility", "Растворимость"),
            ("appearance", "Внешний вид"),
        ]
        used = set()
        paras = []
        for key, ru_label in label_map:
            val = props.get(key)
            if val is not None and str(val).strip():
                used.add(key)
                runs = (
                    _run_xml(ru_label + ":", font_name, font_size_pt, bold=True)
                    + _run_xml(" " + str(val).strip(), font_name, font_size_pt)
                )
                paras.append(_paragraph_xml(runs, line_spacing=line_spacing))
        for k, v in props.items():
            if k not in used and v is not None and str(v).strip():
                runs = (
                    _run_xml(str(k) + ":", font_name, font_size_pt, bold=True)
                    + _run_xml(" " + str(v).strip(), font_name, font_size_pt)
                )
                paras.append(_paragraph_xml(runs, line_spacing=line_spacing))
        return "".join(paras) if paras else _paragraph_xml("", line_spacing=line_spacing)

    return _paragraph_xml("", line_spacing=line_spacing)


def _wrap_url_display(url: str) -> str:
    return re.sub(r"([/\-_.?&=])", "\\1\u200b", url)


def _cell_xml(inner_xml: str, width_twips: int, valign: str = "top",
              margins_twips: tuple = (55, 50, 55, 50)) -> str:
    top, right, bottom, left = margins_twips
    return (
        "<w:tc>"
        "<w:tcPr>"
        f'<w:tcW w:w="{width_twips}" w:type="dxa"/>'
        f'<w:vAlign w:val="{valign}"/>'
        "<w:tcMar>"
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        "</w:tcMar>"
        "</w:tcPr>"
        f"{inner_xml}"
        "</w:tc>"
    )


def build_drug_report_docx(
    output_docx_path: str,
    compounds: list,
    ole_assets: list,
    assignment_text: str = "",
    search_prompt: str = "",
    title: str = "",
    drug_names_header: str = "",
    page_settings: dict = None,
    allow_wikipedia: bool = False,
) -> dict:
    """
    Create a formatted .docx report with genuine embedded BIOVIA Draw OLE objects in column 3.
    Defaults: A4, 2 cm margins, 0.75 cm indent, 1.15 spacing, Times New Roman 12 pt.
    """
    ps = page_settings or {}
    margin_cm = float(ps.get("margin_cm", 2.0))
    margin_top = cm_to_twips(float(ps.get("margin_top_cm", margin_cm)))
    margin_bottom = cm_to_twips(float(ps.get("margin_bottom_cm", margin_cm)))
    margin_left = cm_to_twips(float(ps.get("margin_left_cm", margin_cm)))
    margin_right = cm_to_twips(float(ps.get("margin_right_cm", margin_cm)))
    first_line_cm = float(ps.get("first_line_indent_cm", 0.75))
    line_spacing = float(ps.get("line_spacing", 1.15))
    font_name = str(ps.get("font_name", "Times New Roman"))
    font_size_pt = float(ps.get("font_size_pt", 12.0))

    if not allow_wikipedia:
        for comp in compounds:
            src = comp.get("source_url") or comp.get("source") or ""
            validate_non_wikipedia_url(src)
            for extra_url in comp.get("extra_source_urls", []) or []:
                validate_non_wikipedia_url(extra_url)

    rels = []
    media_files = {}
    ole_files = {}
    body_parts = []

    if title and title.strip():
        body_parts.append(
            _paragraph_xml(
                _run_xml(title.strip(), font_name, font_size_pt, bold=True),
                line_spacing=line_spacing,
                align="center",
                space_after_pt=6.0,
            )
        )

    if assignment_text and assignment_text.strip():
        lines = assignment_text.strip().splitlines()
        first_runs = (
            _run_xml("Задание: ", font_name, font_size_pt, bold=True)
            + _run_xml(lines[0], font_name, font_size_pt)
        )
        body_parts.append(
            _paragraph_xml(first_runs, line_spacing=line_spacing, first_line_cm=first_line_cm, align="both")
        )
        for extra_ln in lines[1:]:
            body_parts.append(
                _paragraph_xml(
                    _run_xml(extra_ln, font_name, font_size_pt),
                    line_spacing=line_spacing,
                    first_line_cm=first_line_cm,
                    align="both",
                )
            )

    if not drug_names_header:
        names = [str(c.get("name", "")).strip() for c in compounds if str(c.get("name", "")).strip()]
        if names:
            drug_names_header = ", ".join(names)
    if drug_names_header and drug_names_header.strip():
        label = "Название препаратов: " if len(compounds) > 1 else "Название препарата: "
        runs = _run_xml(label, font_name, font_size_pt, bold=True) + _run_xml(
            drug_names_header.strip(), font_name, font_size_pt
        )
        body_parts.append(
            _paragraph_xml(runs, line_spacing=line_spacing, first_line_cm=first_line_cm, align="both", space_before_pt=4.0)
        )

    if search_prompt and search_prompt.strip():
        runs = (
            _run_xml("Промпт для поиска: ", font_name, font_size_pt, bold=True)
            + _run_xml(search_prompt.strip(), font_name, font_size_pt, italic=True)
        )
        body_parts.append(
            _paragraph_xml(
                runs,
                line_spacing=line_spacing,
                first_line_cm=first_line_cm,
                align="both",
                space_before_pt=4.0,
                space_after_pt=6.0,
            )
        )

    col_widths = [910, 1410, 2110, 1980, 1718, 1510]  # sum = 9638 twips (17.0 cm)
    total_w = sum(col_widths)
    headers = [
        "Номер соединения",
        "Название и брутто-формула",
        "Химическая формула",
        "Свойства",
        "Область применения",
        "Ссылка на источник литературы",
    ]
    grid_cols = "".join(f'<w:gridCol w:w="{w}"/>' for w in col_widths)

    header_cells = []
    for h_text, cw in zip(headers, col_widths):
        p = _paragraph_xml(
            _run_xml(h_text, font_name, font_size_pt, bold=True),
            line_spacing=line_spacing,
            align="center",
            keep_next=True,
        )
        header_cells.append(_cell_xml(p, cw, valign="center"))
    header_row = "<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>" + "".join(header_cells) + "</w:tr>"

    data_rows = []
    rel_counter = 1
    for idx, (comp, asset) in enumerate(zip(compounds, ole_assets), start=1):
        num_str = str(comp.get("number", idx))
        name = str(comp.get("name", "")).strip()
        formula = str(comp.get("formula", "")).strip()
        props = comp.get("properties", {})
        application = str(comp.get("application", "")).strip()
        source_url = str(comp.get("source_url") or comp.get("source") or "").strip()
        source_label = str(comp.get("source_label") or source_url).strip()

        c1 = _cell_xml(
            _paragraph_xml(_run_xml(num_str, font_name, font_size_pt), line_spacing=line_spacing, align="center"),
            col_widths[0],
        )

        name_runs = _run_xml(name + ("," if formula else ""), font_name, font_size_pt)
        if formula:
            p2 = (
                _paragraph_xml(name_runs, line_spacing=line_spacing, align="left")
                + _paragraph_xml(_formula_runs_xml(formula, font_name, font_size_pt), line_spacing=line_spacing, align="left")
            )
        else:
            p2 = _paragraph_xml(name_runs, line_spacing=line_spacing, align="left")
        c2 = _cell_xml(p2, col_widths[1])

        img_rid = f"rId{rel_counter}"
        rel_counter += 1
        img_name = f"image{idx}.png"
        with open(asset["png_path"], "rb") as f:
            media_files[f"word/media/{img_name}"] = f.read()
        rels.append(f'<Relationship Id="{img_rid}" Type="{REL_TYPE_IMAGE}" Target="media/{img_name}"/>')

        w_pt, h_pt = fit_dimensions_pt(
            int(asset.get("width_px", 200)),
            int(asset.get("height_px", 150)),
            max_w_pt=99.0,
            max_h_pt=112.0,
        )

        ole_bin = asset.get("ole_bin_path")
        if ole_bin and os.path.isfile(ole_bin):
            ole_rid = f"rId{rel_counter}"
            rel_counter += 1
            ole_name = f"oleObject{idx}.bin"
            with open(ole_bin, "rb") as f:
                ole_files[f"word/embeddings/{ole_name}"] = f.read()
            rels.append(f'<Relationship Id="{ole_rid}" Type="{REL_TYPE_OLE}" Target="embeddings/{ole_name}"/>')
            ole_run = _ole_object_xml(
                shape_id=f"_x0000_i{1024 + idx}",
                obj_id=f"_{1700000000 + idx}",
                img_rid=img_rid,
                ole_rid=ole_rid,
                width_pt=w_pt,
                height_pt=h_pt,
                include_shapetype=(idx == 1),
                prog_id=asset.get("prog_id", "MDLDrawOLE.MDLDrawObject.1"),
            )
        else:
            ole_run = _inline_image_run_xml(
                shape_id=f"_x0000_i{1024 + idx}",
                img_rid=img_rid,
                width_pt=w_pt,
                height_pt=h_pt,
                include_shapetype=(idx == 1),
            )
        c3 = _cell_xml(
            _paragraph_xml(ole_run, line_spacing=1.0, align="center"),
            col_widths[2],
            valign="center",
            margins_twips=(60, 40, 60, 40),
        )

        c4 = _cell_xml(_format_properties_cell(props, font_name, font_size_pt, line_spacing), col_widths[3])

        app_paras = [
            _paragraph_xml(_run_xml(ln.strip(), font_name, font_size_pt), line_spacing=line_spacing, align="left")
            for ln in application.splitlines()
            if ln.strip()
        ] or [_paragraph_xml("", line_spacing=line_spacing)]
        c5 = _cell_xml("".join(app_paras), col_widths[4])

        if source_url.startswith("http://") or source_url.startswith("https://"):
            hl_rid = f"rId{rel_counter}"
            rel_counter += 1
            rels.append(
                f'<Relationship Id="{hl_rid}" Type="{REL_TYPE_HYPERLINK}" '
                f'Target="{escape(source_url)}" TargetMode="External"/>'
            )
            hl_xml = (
                f'<w:hyperlink r:id="{hl_rid}" w:history="1">'
                + _run_xml(_wrap_url_display(source_label), font_name, font_size_pt, underline=True, color="0563C1")
                + "</w:hyperlink>"
            )
            c6 = _cell_xml(_paragraph_xml(hl_xml, line_spacing=line_spacing, align="left"), col_widths[5])
        else:
            c6 = _cell_xml(
                _paragraph_xml(_run_xml(source_label, font_name, font_size_pt), line_spacing=line_spacing, align="left"),
                col_widths[5],
            )

        data_rows.append("<w:tr><w:trPr><w:cantSplit/></w:trPr>" + c1 + c2 + c3 + c4 + c5 + c6 + "</w:tr>")

    table_xml = (
        "<w:tbl>"
        "<w:tblPr>"
        f'<w:tblW w:w="{total_w}" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/>'
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        "</w:tblBorders>"
        "</w:tblPr>"
        f"<w:tblGrid>{grid_cols}</w:tblGrid>"
        f"{header_row}"
        + "".join(data_rows)
        + "</w:tbl>"
    )
    body_parts.append(table_xml)
    body_parts.append(_paragraph_xml("", line_spacing=line_spacing))

    sect_pr = (
        "<w:sectPr>"
        '<w:pgSz w:w="11906" w:h="16838"/>'
        f'<w:pgMar w:top="{margin_top}" w:right="{margin_right}" w:bottom="{margin_bottom}" '
        f'w:left="{margin_left}" w:header="708" w:footer="708" w:gutter="0"/>'
        "</w:sectPr>"
    )

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:v="{V_NS}" xmlns:o="{O_NS}">'
        "<w:body>"
        + "".join(body_parts)
        + sect_pr
        + "</w:body></w:document>"
    )

    sz_half = int(round(font_size_pt * PT_TO_HALF_PT))
    line_val = int(round(line_spacing * 240))
    styles_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W_NS}">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="{escape(font_name)}" w:hAnsi="{escape(font_name)}" w:cs="{escape(font_name)}"/>
        <w:sz w:val="{sz_half}"/>
        <w:szCs w:val="{sz_half}"/>
        <w:lang w:val="ru-RU" w:eastAsia="en-US" w:bidi="ar-SA"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:before="0" w:after="0" w:line="{line_val}" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
</w:styles>
"""

    styles_rid = f"rId{rel_counter}"
    rels.append(f'<Relationship Id="{styles_rid}" Type="{REL_TYPE_STYLES}" Target="styles.xml"/>')

    content_types = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="{CT_NS}">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>
"""

    root_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{PKG_REL_NS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""

    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        + "".join(rels)
        + "</Relationships>"
    )

    out_abs = os.path.abspath(output_docx_path)
    os.makedirs(os.path.dirname(out_abs), exist_ok=True)
    with zipfile.ZipFile(out_abs, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("word/_rels/document.xml.rels", doc_rels)
        z.writestr("word/styles.xml", styles_xml)
        z.writestr("word/document.xml", document_xml)
        for path_in_zip, data in media_files.items():
            z.writestr(path_in_zip, data)
        for path_in_zip, data in ole_files.items():
            z.writestr(path_in_zip, data)

    return {
        "docx_path": out_abs,
        "docx_bytes": os.path.getsize(out_abs),
        "compounds_count": len(compounds),
        "embedded_ole_objects": len(ole_files),
        "embedding_mode": "ole" if ole_files else "image",
    }


def _next_numbered_name(existing_names: set, prefix: str, suffix: str) -> str:
    n = 1
    while f"{prefix}{n}{suffix}" in existing_names:
        n += 1
    name = f"{prefix}{n}{suffix}"
    existing_names.add(name)
    return name


def _next_rid(rels_xml: str) -> int:
    nums = [int(m) for m in re.findall(r'Id="rId(\d+)"', rels_xml)]
    return (max(nums) + 1) if nums else 1


def _ensure_namespaces_on_document(doc_xml: str) -> str:
    m = re.search(r"<w:document\b[^>]*>", doc_xml)
    if not m:
        return doc_xml
    tag = m.group(0)
    additions = []
    if "xmlns:v=" not in tag:
        additions.append(f' xmlns:v="{V_NS}"')
    if "xmlns:o=" not in tag:
        additions.append(f' xmlns:o="{O_NS}"')
    if "xmlns:r=" not in tag:
        additions.append(f' xmlns:r="{R_NS}"')
    if not additions:
        return doc_xml
    new_tag = tag[:-1] + "".join(additions) + ">"
    return doc_xml[: m.start()] + new_tag + doc_xml[m.end():]


def _ensure_content_types(ct_xml: str) -> str:
    additions = []
    if 'Extension="png"' not in ct_xml:
        additions.append('  <Default Extension="png" ContentType="image/png"/>')
    if 'Extension="bin"' not in ct_xml:
        additions.append('  <Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>')
    if not additions:
        return ct_xml
    return ct_xml.replace("</Types>", "\n".join(additions) + "\n</Types>")


def _parse_ole_run_element(ole_run_xml: str) -> ET.Element:
    wrapper = (
        f'<root xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:v="{V_NS}" xmlns:o="{O_NS}">'
        f"{ole_run_xml}</root>"
    )
    return ET.fromstring(wrapper)[0]


def _paragraph_full_text(p_elem: ET.Element) -> str:
    return "".join(t.text or "" for t in p_elem.findall(f".//{{{W_NS}}}t"))


def insert_ole_into_existing_docx(
    input_docx_path: str,
    output_docx_path: str,
    insertions: list,
) -> dict:
    """
    Inject one or more genuine BIOVIA Draw OLE objects into an EXISTING .docx file,
    preserving all existing formatting, styles, headers, footers, and content.

    Each item in `insertions` is a dict:
      - ole_bin_path: path to .bin OLE storage
      - png_path: path to .png preview
      - width_px, height_px: logical dimensions
      - max_width_pt (default 220), max_height_pt (default 180)
      - prog_id (default 'MDLDrawOLE.MDLDrawObject.1')
      - mode: 'placeholder' | 'table_cell' | 'append'
      - placeholder: e.g. '{{biovia:aspirin}}' (for mode='placeholder')
      - table_index, row_index, col_index: 1-based (for mode='table_cell')
      - caption: optional text caption below appended structure
    """
    in_abs = os.path.abspath(input_docx_path)
    out_abs = os.path.abspath(output_docx_path)
    if not os.path.isfile(in_abs):
        raise FileNotFoundError(f"Input DOCX not found: {in_abs}")

    with zipfile.ZipFile(in_abs, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    existing_names = set(entries.keys())
    doc_xml = _ensure_namespaces_on_document(entries["word/document.xml"].decode("utf-8"))
    ct_xml = _ensure_content_types(entries["[Content_Types].xml"].decode("utf-8"))
    rels_key = "word/_rels/document.xml.rels"
    rels_xml = entries.get(
        rels_key,
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{PKG_REL_NS}"></Relationships>'.encode("utf-8"),
    ).decode("utf-8")

    ET.register_namespace("w", W_NS)
    ET.register_namespace("r", R_NS)
    ET.register_namespace("v", V_NS)
    ET.register_namespace("o", O_NS)

    doc_root = ET.fromstring(doc_xml.encode("utf-8"))
    body = doc_root.find(f"{{{W_NS}}}body")
    if body is None:
        raise RuntimeError("Invalid DOCX: missing <w:body>")

    next_rid = _next_rid(rels_xml)
    has_shapetype = "_x0000_t75" in doc_xml
    new_rels = []
    inserted_details = []
    shape_seq = 5000 + len(re.findall(r"oleObject\d+\.bin", "\n".join(existing_names)))

    for idx, item in enumerate(insertions, start=1):
        img_zip = _next_numbered_name(existing_names, "word/media/biovia_img_", ".png")
        with open(item["png_path"], "rb") as f:
            entries[img_zip] = f.read()

        img_rid = f"rId{next_rid}"
        next_rid += 1
        new_rels.append(
            f'  <Relationship Id="{img_rid}" Type="{REL_TYPE_IMAGE}" Target="{img_zip[len("word/"):]}"/>'
        )

        w_pt, h_pt = fit_dimensions_pt(
            int(item.get("width_px", 200)),
            int(item.get("height_px", 150)),
            max_w_pt=float(item.get("max_width_pt", 220.0)),
            max_h_pt=float(item.get("max_height_pt", 180.0)),
        )
        shape_seq += 1

        ole_bin = item.get("ole_bin_path")
        ole_zip = None
        if ole_bin and os.path.isfile(ole_bin):
            ole_zip = _next_numbered_name(existing_names, "word/embeddings/biovia_ole_", ".bin")
            with open(ole_bin, "rb") as f:
                entries[ole_zip] = f.read()
            ole_rid = f"rId{next_rid}"
            next_rid += 1
            new_rels.append(
                f'  <Relationship Id="{ole_rid}" Type="{REL_TYPE_OLE}" Target="{ole_zip[len("word/"):]}"/>'
            )
            ole_run_xml = _ole_object_xml(
                shape_id=f"_x0000_i{shape_seq}",
                obj_id=f"_{1800000000 + shape_seq}",
                img_rid=img_rid,
                ole_rid=ole_rid,
                width_pt=w_pt,
                height_pt=h_pt,
                include_shapetype=(not has_shapetype),
                prog_id=item.get("prog_id", "MDLDrawOLE.MDLDrawObject.1"),
            )
        else:
            ole_run_xml = _inline_image_run_xml(
                shape_id=f"_x0000_i{shape_seq}",
                img_rid=img_rid,
                width_pt=w_pt,
                height_pt=h_pt,
                include_shapetype=(not has_shapetype),
            )
        has_shapetype = True
        ole_run_el = _parse_ole_run_element(ole_run_xml)

        mode = (item.get("mode") or ("placeholder" if item.get("placeholder") else "append")).lower()
        placed = False

        if mode == "placeholder":
            token = item.get("placeholder") or ""
            if not token:
                raise ValueError("mode='placeholder' requires a non-empty 'placeholder' string.")
            for p_elem in doc_root.findall(f".//{{{W_NS}}}p"):
                full_text = _paragraph_full_text(p_elem)
                if token in full_text:
                    before, after = full_text.split(token, 1)
                    # Preserve paragraph properties (<w:pPr>), rebuild runs cleanly
                    ppr = p_elem.find(f"{{{W_NS}}}pPr")
                    first_rpr = p_elem.find(f"{{{W_NS}}}r/{{{W_NS}}}rPr")
                    for child in list(p_elem):
                        if child is not ppr:
                            p_elem.remove(child)
                    if before:
                        r_b = ET.Element(f"{{{W_NS}}}r")
                        if first_rpr is not None:
                            r_b.append(first_rpr)
                        t_b = ET.SubElement(r_b, f"{{{W_NS}}}t")
                        t_b.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        t_b.text = before
                        p_elem.append(r_b)
                    p_elem.append(ole_run_el)
                    if after:
                        r_a = ET.Element(f"{{{W_NS}}}r")
                        t_a = ET.SubElement(r_a, f"{{{W_NS}}}t")
                        t_a.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        t_a.text = after
                        p_elem.append(r_a)
                    placed = True
                    break
            if not placed:
                raise ValueError(f"Placeholder {token!r} not found in {in_abs}")

        elif mode == "table_cell":
            t_idx = int(item.get("table_index", 1)) - 1
            r_idx = int(item.get("row_index", 1)) - 1
            c_idx = int(item.get("col_index", 1)) - 1
            tables = body.findall(f"{{{W_NS}}}tbl")
            if t_idx < 0 or t_idx >= len(tables):
                raise IndexError(f"table_index {t_idx + 1} out of range (document has {len(tables)} tables)")
            rows = tables[t_idx].findall(f"{{{W_NS}}}tr")
            if r_idx < 0 or r_idx >= len(rows):
                raise IndexError(f"row_index {r_idx + 1} out of range (table has {len(rows)} rows)")
            cells = rows[r_idx].findall(f"{{{W_NS}}}tc")
            if c_idx < 0 or c_idx >= len(cells):
                raise IndexError(f"col_index {c_idx + 1} out of range (row has {len(cells)} cells)")
            cell = cells[c_idx]
            p_elem = cell.find(f"{{{W_NS}}}p")
            if p_elem is None:
                p_elem = ET.SubElement(cell, f"{{{W_NS}}}p")
            if item.get("clear_cell", True):
                ppr = p_elem.find(f"{{{W_NS}}}pPr")
                for child in list(p_elem):
                    if child is not ppr:
                        p_elem.remove(child)
            p_elem.append(ole_run_el)
            placed = True

        else:  # append
            p_new = ET.Element(f"{{{W_NS}}}p")
            ppr = ET.SubElement(p_new, f"{{{W_NS}}}pPr")
            jc = ET.SubElement(ppr, f"{{{W_NS}}}jc")
            jc.set(f"{{{W_NS}}}val", "center")
            p_new.append(ole_run_el)

            sect = body.find(f"{{{W_NS}}}sectPr")
            insert_pos = list(body).index(sect) if sect is not None else len(body)
            body.insert(insert_pos, p_new)

            caption = (item.get("caption") or "").strip()
            if caption:
                p_cap = ET.Element(f"{{{W_NS}}}p")
                ppr_c = ET.SubElement(p_cap, f"{{{W_NS}}}pPr")
                jc_c = ET.SubElement(ppr_c, f"{{{W_NS}}}jc")
                jc_c.set(f"{{{W_NS}}}val", "center")
                r_c = ET.SubElement(p_cap, f"{{{W_NS}}}r")
                t_c = ET.SubElement(r_c, f"{{{W_NS}}}t")
                t_c.text = caption
                body.insert(insert_pos + 1, p_cap)
            placed = True

        inserted_details.append({
            "index": idx,
            "mode": mode,
            "placed": placed,
            "ole_part": ole_zip,
            "image_part": img_zip,
            "width_pt": round(w_pt, 1),
            "height_pt": round(h_pt, 1),
        })

    if new_rels:
        rels_xml = rels_xml.replace("</Relationships>", "\n" + "\n".join(new_rels) + "\n</Relationships>")

    entries["word/document.xml"] = ET.tostring(doc_root, encoding="utf-8", xml_declaration=True)
    entries["[Content_Types].xml"] = ct_xml.encode("utf-8")
    entries[rels_key] = rels_xml.encode("utf-8")

    os.makedirs(os.path.dirname(out_abs), exist_ok=True)
    with zipfile.ZipFile(out_abs, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    return {
        "ok": True,
        "input_docx_path": in_abs,
        "output_docx_path": out_abs,
        "inserted_count": len(inserted_details),
        "insertions": inserted_details,
    }
