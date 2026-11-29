"""
BIOVIA Draw MCP Server v2.0 (Stdio JSON-RPC 2.0)

Full-featured unofficial community MCP server bridging locally installed BIOVIA Draw
(.NET/OLE) and Microsoft Office (Word / PowerPoint) for AI assistants.
"""

import json
import os
import shutil
import sys
import tempfile
import traceback

from . import __version__
from .chem_utils import analyze_molfile, parse_sdf, peptide_to_smiles, validate_non_wikipedia_url, write_sdf
from .databases import lookup_chembl, lookup_pubchem
from .docx_builder import build_drug_report_docx, insert_ole_into_existing_docx
from .engine_bridge import REPO_ROOT, log, run_engine
from .pptx_builder import build_pptx_with_ole

SERVER_INFO = {
    "name": "biovia-draw",
    "version": __version__,
}

SUPPORTED_PROTOCOL_VERSION = "2024-11-05"


def _style_payload(args: dict) -> dict:
    out = {}
    if args.get("style_preset"):
        out["style_preset"] = str(args["style_preset"])
    if "color_by_element" in args:
        out["color_by_element"] = bool(args["color_by_element"])
    if args.get("hydrogen_mode"):
        out["hydrogen_mode"] = str(args["hydrogen_mode"])
    if "show_stereo_labels" in args:
        out["show_stereo_labels"] = bool(args["show_stereo_labels"])
    if "write_v3000" in args:
        out["write_v3000"] = bool(args["write_v3000"])
    if "scale" in args:
        out["scale"] = int(args["scale"])
    return out


def _enrich_metrics(res: dict) -> dict:
    molfile = res.get("molfile") or ""
    if molfile and not res.get("is_reaction"):
        metrics = analyze_molfile(molfile)
        res["molecular_formula"] = metrics["molecular_formula"]
        res["molecular_weight"] = metrics["molecular_weight"]
        res["atom_count"] = metrics["atom_count"]
        res["bond_count"] = metrics["bond_count"]
    return res


def tool_biovia_health(args: dict) -> dict:
    return run_engine("health")


def tool_biovia_list_presets(args: dict) -> dict:
    return run_engine("list_presets")


def tool_biovia_create_structure(args: dict) -> dict:
    inputs = ("smiles", "iupac_name", "inchi", "helm", "molfile", "file_path")
    if not any(str(args.get(k) or "").strip() for k in inputs):
        raise ValueError(f"Provide at least one input: {', '.join(inputs)}.")

    output_dir = args.get("output_dir") or os.path.join(REPO_ROOT, "output", "structures")
    payload = {
        "smiles": (args.get("smiles") or "").strip(),
        "iupac_name": (args.get("iupac_name") or "").strip(),
        "inchi": (args.get("inchi") or "").strip(),
        "helm": (args.get("helm") or "").strip(),
        "molfile": args.get("molfile") or "",
        "file_path": os.path.abspath(args["file_path"]) if args.get("file_path") else "",
        "output_dir": os.path.abspath(output_dir),
        "file_stem": args.get("file_stem") or "structure",
        **_style_payload(args),
    }
    res = _enrich_metrics(run_engine("build_structure", payload))
    if not args.get("include_molfile", False):
        res.pop("molfile", None)
    return res


def tool_biovia_create_reaction(args: dict) -> dict:
    output_dir = args.get("output_dir") or os.path.join(REPO_ROOT, "output", "reactions")
    payload = {
        "reaction_smiles": (args.get("reaction_smiles") or "").strip(),
        "rxnfile": args.get("rxnfile") or "",
        "reactants": args.get("reactants") or [],
        "reagents": args.get("reagents") or [],
        "products": args.get("products") or [],
        "title": args.get("title") or "Reaction",
        "output_dir": os.path.abspath(output_dir),
        "file_stem": args.get("file_stem") or "reaction",
        **_style_payload(args),
    }
    res = run_engine("build_reaction", payload)
    if not args.get("include_molfile", False):
        res.pop("molfile", None)
    return res


def tool_biovia_create_sequence(args: dict) -> dict:
    helm = (args.get("helm") or "").strip()
    sequence = (args.get("sequence") or "").strip()
    if not helm and not sequence:
        raise ValueError("Provide 'helm' (e.g. 'PEPTIDE1{A.G.C.K}$$$$') or 'sequence' (e.g. 'AGCK' or 'Ala-Gly-Cys-Lys').")

    base_args = {**args, "file_stem": args.get("file_stem") or "sequence"}
    # Try native BIOVIA Draw HELM engine first when HELM is given
    if helm:
        try:
            res = tool_biovia_create_structure({**base_args, "helm": helm})
            res["sequence_engine"] = "biovia_helm"
            return res
        except Exception:
            pass

    # Seamless stereochemical L-peptide SMILES builder fallback for standalone BIOVIA Draw installs
    spec = helm or sequence
    pep_smiles = peptide_to_smiles(spec)
    res = tool_biovia_create_structure({**base_args, "helm": "", "smiles": pep_smiles})
    res["input_sequence"] = spec
    res["helm"] = helm or f"PEPTIDE1{{{'.'.join(list(sequence.upper()))}}}$$$$"
    res["sequence_engine"] = "peptide_smiles_builder"
    return res


def tool_biovia_open_structure(args: dict) -> dict:
    file_path = args.get("file_path") or ""
    if not file_path:
        if any(args.get(k) for k in ("smiles", "iupac_name", "inchi", "helm", "molfile")):
            created = tool_biovia_create_structure(args)
            file_path = created.get("skc_path") or created.get("mol_path") or created.get("png_path") or ""
        else:
            raise ValueError("Provide 'file_path' (.skc/.mol/.rxn) or a structure input (smiles/iupac_name/inchi/helm).")
    return run_engine("open_in_biovia", {"file_path": os.path.abspath(file_path)})


def tool_biovia_copy_structure_to_clipboard(args: dict) -> dict:
    inputs = ("smiles", "iupac_name", "inchi", "helm", "molfile", "file_path")
    if not any(str(args.get(k) or "").strip() for k in inputs):
        raise ValueError(f"Provide at least one input: {', '.join(inputs)}.")
    payload = {
        "smiles": (args.get("smiles") or "").strip(),
        "iupac_name": (args.get("iupac_name") or "").strip(),
        "inchi": (args.get("inchi") or "").strip(),
        "helm": (args.get("helm") or "").strip(),
        "molfile": args.get("molfile") or "",
        "file_path": os.path.abspath(args["file_path"]) if args.get("file_path") else "",
        **_style_payload(args),
    }
    return run_engine("copy_to_clipboard", payload)


def tool_biovia_read_structure(args: dict) -> dict:
    file_path = args.get("file_path")
    if not file_path:
        raise ValueError("'file_path' is required (.skc, .mol, .rxn, .cdx, or .xml).")
    payload = {
        "file_path": os.path.abspath(file_path),
        "render_png_path": os.path.abspath(args["render_png_path"]) if args.get("render_png_path") else "",
        **_style_payload(args),
    }
    res = _enrich_metrics(run_engine("read_structure", payload))
    if not args.get("include_molfile", False):
        res.pop("molfile", None)
    return res


def tool_biovia_read_clipboard(args: dict) -> dict:
    res = _enrich_metrics(run_engine("read_clipboard", _style_payload(args)))
    if not args.get("include_molfile", False):
        res.pop("molfile", None)
    return res


def tool_biovia_convert_format(args: dict) -> dict:
    target = (args.get("target_format") or "smiles").strip().lower()
    valid_targets = ("smiles", "iupac", "inchi", "inchikey", "helm", "mol", "mol_v3000", "skc", "png", "all")
    if target not in valid_targets:
        raise ValueError(f"target_format must be one of {valid_targets}")

    output_dir = args.get("output_dir") or tempfile.mkdtemp(prefix="biovia_conv_")
    auto_tmp = not bool(args.get("output_dir"))
    try:
        payload = {
            "smiles": (args.get("smiles") or "").strip(),
            "iupac_name": (args.get("iupac_name") or "").strip(),
            "inchi": (args.get("inchi") or "").strip(),
            "helm": (args.get("helm") or "").strip(),
            "molfile": args.get("molfile") or "",
            "file_path": os.path.abspath(args["file_path"]) if args.get("file_path") else "",
            "output_dir": os.path.abspath(output_dir),
            "file_stem": args.get("file_stem") or "converted",
            "write_v3000": (target == "mol_v3000"),
            **_style_payload(args),
        }
        res = _enrich_metrics(run_engine("build_structure", payload))

        out = {
            "ok": True,
            "target_format": target,
            "smiles": res.get("smiles", ""),
            "iupac_name": res.get("iupac_name", ""),
            "inchi": res.get("inchi", ""),
            "inchikey": res.get("inchikey", ""),
            "helm": res.get("helm", ""),
            "molecular_formula": res.get("molecular_formula", ""),
            "molecular_weight": res.get("molecular_weight"),
        }
        if target in ("mol", "mol_v3000", "all"):
            out["molfile"] = res.get("molfile", "")
        if not auto_tmp:
            out["skc_path"] = res.get("skc_path")
            out["mol_path"] = res.get("mol_path")
            out["png_path"] = res.get("png_path")
            out["ole_bin_path"] = res.get("ole_bin_path")
        return out
    finally:
        if auto_tmp and os.path.exists(output_dir):
            shutil.rmtree(output_dir, ignore_errors=True)


def tool_biovia_validate_structure(args: dict) -> dict:
    inputs = ("smiles", "iupac_name", "inchi", "helm", "molfile", "file_path")
    if not any(str(args.get(k) or "").strip() for k in inputs):
        raise ValueError(f"Provide at least one input: {', '.join(inputs)}.")
    payload = {
        "smiles": (args.get("smiles") or "").strip(),
        "iupac_name": (args.get("iupac_name") or "").strip(),
        "inchi": (args.get("inchi") or "").strip(),
        "helm": (args.get("helm") or "").strip(),
        "molfile": args.get("molfile") or "",
        "file_path": os.path.abspath(args["file_path"]) if args.get("file_path") else "",
    }
    return run_engine("validate_structure", payload)


def tool_biovia_sdf_tools(args: dict) -> dict:
    action = (args.get("action") or "inspect").strip().lower()
    if action == "inspect":
        sdf_path = args.get("sdf_path")
        if not sdf_path or not os.path.isfile(sdf_path):
            raise FileNotFoundError(f"SDF file not found: {sdf_path}")
        with open(sdf_path, "r", encoding="utf-8", errors="replace") as f:
            records = parse_sdf(f.read())
        return {
            "ok": True,
            "sdf_path": os.path.abspath(sdf_path),
            "record_count": len(records),
            "records": [
                {
                    "index": r["index"],
                    "title": r["title"],
                    "molecular_formula": r["molecular_formula"],
                    "molecular_weight": r["molecular_weight"],
                    "atom_count": r["atom_count"],
                    "bond_count": r["bond_count"],
                    "properties": r["properties"],
                }
                for r in records
            ],
        }

    if action == "split":
        sdf_path = args.get("sdf_path")
        out_dir = args.get("output_dir")
        if not sdf_path or not os.path.isfile(sdf_path):
            raise FileNotFoundError(f"SDF file not found: {sdf_path}")
        if not out_dir:
            raise ValueError("'output_dir' is required for action='split'.")
        with open(sdf_path, "r", encoding="utf-8", errors="replace") as f:
            records = parse_sdf(f.read())
        items = [
            {"file_stem": f"record_{r['index']:03d}", "molfile": r["molfile"]}
            for r in records
        ]
        res = run_engine(
            "build_batch",
            {"output_dir": os.path.abspath(out_dir), "items": items, **_style_payload(args)},
            timeout=180,
        )
        return {
            "ok": True,
            "output_dir": os.path.abspath(out_dir),
            "record_count": len(records),
            "files": [
                {
                    "index": i + 1,
                    "title": records[i]["title"],
                    "skc_path": r.get("skc_path"),
                    "mol_path": r.get("mol_path"),
                    "png_path": r.get("png_path"),
                    "ole_bin_path": r.get("ole_bin_path"),
                    "smiles": r.get("smiles"),
                }
                for i, r in enumerate(res.get("results", []))
                if r.get("ok")
            ],
        }

    if action == "merge":
        output_sdf_path = args.get("output_sdf_path")
        entries = args.get("entries") or []
        if not output_sdf_path:
            raise ValueError("'output_sdf_path' is required for action='merge'.")
        if not entries:
            raise ValueError("'entries' array is required for action='merge'.")

        tmp_dir = tempfile.mkdtemp(prefix="biovia_sdf_merge_")
        try:
            batch_items = []
            for idx, e in enumerate(entries, start=1):
                batch_items.append({
                    "file_stem": f"m_{idx:03d}",
                    "smiles": e.get("smiles") or "",
                    "iupac_name": e.get("iupac_name") or "",
                    "inchi": e.get("inchi") or "",
                    "molfile": e.get("molfile") or "",
                    "file_path": os.path.abspath(e["file_path"]) if e.get("file_path") else "",
                })
            batch = run_engine("build_batch", {"output_dir": tmp_dir, "items": batch_items}, timeout=180)
            records = []
            for entry, built in zip(entries, batch.get("results", [])):
                if not built.get("ok"):
                    raise RuntimeError(f"Failed to convert entry for SDF merge: {built}")
                records.append({
                    "molfile": built.get("molfile", ""),
                    "properties": entry.get("properties") or {},
                })
            sdf_text = write_sdf(records)
            out_abs = os.path.abspath(output_sdf_path)
            os.makedirs(os.path.dirname(out_abs), exist_ok=True)
            with open(out_abs, "w", encoding="utf-8", newline="\n") as f:
                f.write(sdf_text)
            return {
                "ok": True,
                "output_sdf_path": out_abs,
                "record_count": len(records),
                "bytes": os.path.getsize(out_abs),
            }
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    raise ValueError("action must be 'inspect', 'split', or 'merge'.")


def tool_biovia_lookup_compound(args: dict) -> dict:
    db = (args.get("database") or "pubchem").strip().lower()
    query = args.get("query") or ""
    query_type = args.get("query_type") or "name"
    if db == "chembl":
        return lookup_chembl(query, query_type)
    if db == "both":
        out = {"ok": True, "query": query}
        try:
            out["pubchem"] = lookup_pubchem(query, query_type)
        except Exception as ex:
            out["pubchem_error"] = str(ex)
        try:
            out["chembl"] = lookup_chembl(query, query_type)
        except Exception as ex:
            out["chembl_error"] = str(ex)
        return out
    return lookup_pubchem(query, query_type)


def tool_biovia_insert_ole_into_docx(args: dict) -> dict:
    input_docx = args.get("input_docx_path")
    output_docx = args.get("output_docx_path") or input_docx
    items = args.get("insertions") or []
    if not input_docx:
        raise ValueError("'input_docx_path' is required.")
    if not items:
        raise ValueError("'insertions' must be a non-empty array.")

    tmp_dir = tempfile.mkdtemp(prefix="biovia_docx_inject_")
    try:
        built_insertions = []
        for idx, it in enumerate(items, start=1):
            if it.get("reaction_smiles") or it.get("reactants"):
                asset = run_engine(
                    "build_reaction",
                    {
                        "reaction_smiles": it.get("reaction_smiles") or "",
                        "reactants": it.get("reactants") or [],
                        "reagents": it.get("reagents") or [],
                        "products": it.get("products") or [],
                        "output_dir": tmp_dir,
                        "file_stem": f"ins_{idx:02d}",
                        **_style_payload({**args, **it}),
                    },
                )
            else:
                asset = run_engine(
                    "build_structure",
                    {
                        "smiles": it.get("smiles") or "",
                        "iupac_name": it.get("iupac_name") or "",
                        "inchi": it.get("inchi") or "",
                        "helm": it.get("helm") or "",
                        "molfile": it.get("molfile") or "",
                        "file_path": os.path.abspath(it["file_path"]) if it.get("file_path") else "",
                        "output_dir": tmp_dir,
                        "file_stem": f"ins_{idx:02d}",
                        **_style_payload({**args, **it}),
                    },
                )
            built_insertions.append({**it, **asset})

        res = insert_ole_into_existing_docx(input_docx, output_docx, built_insertions)
        if args.get("export_pdf", False):
            pdf_path = args.get("output_pdf_path") or os.path.splitext(os.path.abspath(output_docx))[0] + ".pdf"
            res["pdf"] = run_engine(
                "convert_docx_to_pdf",
                {"docx_path": os.path.abspath(output_docx), "pdf_path": os.path.abspath(pdf_path)},
                timeout=120,
            )
        return res
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def tool_biovia_create_drug_report(args: dict) -> dict:
    output_docx_path = args.get("output_docx_path")
    if not output_docx_path:
        raise ValueError("'output_docx_path' is required.")
    output_docx_path = os.path.abspath(output_docx_path)

    compounds = args.get("compounds")
    if not isinstance(compounds, list) or len(compounds) == 0:
        raise ValueError("'compounds' must be a non-empty array of compound definitions.")

    allow_wiki = bool(args.get("allow_wikipedia", False))
    if not allow_wiki:
        for idx, comp in enumerate(compounds, start=1):
            src = comp.get("source_url") or comp.get("source") or ""
            validate_non_wikipedia_url(src)

    for idx, comp in enumerate(compounds, start=1):
        if not any(comp.get(k) for k in ("smiles", "iupac_name", "inchi", "helm", "molfile", "file_path")):
            raise ValueError(
                f"Compound #{idx} ({comp.get('name', '?')}) needs smiles, iupac_name, inchi, helm, molfile, or file_path."
            )

    save_skc_dir = args.get("save_structures_dir")
    tmp_dir = None
    try:
        if save_skc_dir:
            work_dir = os.path.abspath(save_skc_dir)
            os.makedirs(work_dir, exist_ok=True)
        else:
            tmp_dir = tempfile.mkdtemp(prefix="biovia_report_")
            work_dir = tmp_dir

        batch_items = [
            {
                "file_stem": f"compound_{idx:02d}",
                "smiles": comp.get("smiles") or "",
                "iupac_name": comp.get("iupac_name") or "",
                "inchi": comp.get("inchi") or "",
                "helm": comp.get("helm") or "",
                "molfile": comp.get("molfile") or "",
                "file_path": os.path.abspath(comp["file_path"]) if comp.get("file_path") else "",
            }
            for idx, comp in enumerate(compounds, start=1)
        ]

        batch_res = run_engine(
            "build_batch",
            {"output_dir": work_dir, "items": batch_items, **_style_payload(args)},
            timeout=180,
        )

        assets = batch_res.get("results", [])
        failed = [a for a in assets if not a.get("ok")]
        if failed:
            raise RuntimeError(f"Failed to build BIOVIA Draw OLE structures: {failed}")

        docx_info = build_drug_report_docx(
            output_docx_path=output_docx_path,
            compounds=compounds,
            ole_assets=assets,
            assignment_text=args.get("assignment_text") or "",
            search_prompt=args.get("search_prompt") or "",
            title=args.get("title") or "",
            drug_names_header=args.get("drug_names_header") or "",
            page_settings=args.get("page_settings") or {},
            allow_wikipedia=allow_wiki,
        )

        result = {
            "ok": True,
            "docx": docx_info,
            "structures": [
                {
                    "index": i + 1,
                    "name": compounds[i].get("name", ""),
                    "prog_id": assets[i].get("prog_id"),
                    "ole_bytes": assets[i].get("ole_bytes"),
                    "skc_bytes": assets[i].get("skc_bytes"),
                    "computed_iupac": assets[i].get("iupac_name", ""),
                    "inchikey": assets[i].get("inchikey", ""),
                    "skc_path": assets[i].get("skc_path") if save_skc_dir else None,
                }
                for i in range(len(compounds))
            ],
        }

        if args.get("export_pdf", True):
            pdf_path = args.get("output_pdf_path") or os.path.splitext(output_docx_path)[0] + ".pdf"
            result["pdf"] = run_engine(
                "convert_docx_to_pdf",
                {"docx_path": output_docx_path, "pdf_path": os.path.abspath(pdf_path)},
                timeout=120,
            )

        return result
    finally:
        if tmp_dir and os.path.exists(tmp_dir):
            shutil.rmtree(tmp_dir, ignore_errors=True)


def tool_biovia_create_pptx_slides(args: dict) -> dict:
    output_pptx = args.get("output_pptx_path")
    slides = args.get("slides") or []
    if not output_pptx:
        raise ValueError("'output_pptx_path' is required.")
    if not slides:
        raise ValueError("'slides' must be a non-empty array.")

    tmp_dir = tempfile.mkdtemp(prefix="biovia_pptx_")
    try:
        assets = []
        for idx, s in enumerate(slides, start=1):
            st = _style_payload({"style_preset": "Presentations", **args, **s})
            if s.get("reaction_smiles") or s.get("reactants"):
                a = run_engine(
                    "build_reaction",
                    {
                        "reaction_smiles": s.get("reaction_smiles") or "",
                        "reactants": s.get("reactants") or [],
                        "reagents": s.get("reagents") or [],
                        "products": s.get("products") or [],
                        "output_dir": tmp_dir,
                        "file_stem": f"slide_{idx:02d}",
                        **st,
                    },
                )
            else:
                a = run_engine(
                    "build_structure",
                    {
                        "smiles": s.get("smiles") or "",
                        "iupac_name": s.get("iupac_name") or "",
                        "inchi": s.get("inchi") or "",
                        "helm": s.get("helm") or "",
                        "molfile": s.get("molfile") or "",
                        "file_path": os.path.abspath(s["file_path"]) if s.get("file_path") else "",
                        "output_dir": tmp_dir,
                        "file_stem": f"slide_{idx:02d}",
                        **st,
                    },
                )
            assets.append(a)

        res = build_pptx_with_ole(output_pptx, slides, assets)
        if args.get("export_pdf", False):
            pdf_path = args.get("output_pdf_path") or os.path.splitext(os.path.abspath(output_pptx))[0] + ".pdf"
            res["pdf"] = run_engine(
                "convert_pptx_to_pdf",
                {"pptx_path": os.path.abspath(output_pptx), "pdf_path": os.path.abspath(pdf_path)},
                timeout=120,
            )
        return res
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def tool_biovia_export_pdf(args: dict) -> dict:
    docx_path = args.get("docx_path")
    pptx_path = args.get("pptx_path")
    if pptx_path:
        payload = {"pptx_path": os.path.abspath(pptx_path)}
        if args.get("pdf_path"):
            payload["pdf_path"] = os.path.abspath(args["pdf_path"])
        return run_engine("convert_pptx_to_pdf", payload, timeout=120)
    if not docx_path:
        raise ValueError("Provide 'docx_path' or 'pptx_path'.")
    payload = {"docx_path": os.path.abspath(docx_path)}
    if args.get("pdf_path"):
        payload["pdf_path"] = os.path.abspath(args["pdf_path"])
    return run_engine("convert_docx_to_pdf", payload, timeout=120)


_STYLE_PROPS = {
    "style_preset": {
        "type": "string",
        "description": "Optional BIOVIA Draw Journal Settings preset name (e.g. 'ACS Document', 'RSC Document', 'Wiley Document', 'Presentations').",
    },
    "color_by_element": {
        "type": "boolean",
        "description": "Color heteroatoms by element (default: false = publication black-and-white).",
    },
    "hydrogen_mode": {
        "type": "string",
        "enum": ["Off", "Hetero", "Terminal", "HeteroOrTerminal", "All"],
        "description": "Implicit hydrogen display mode (default: 'HeteroOrTerminal').",
    },
    "show_stereo_labels": {
        "type": "boolean",
        "description": "Show CIP R/S and E/Z stereochemistry labels on the rendered drawing.",
    },
    "scale": {
        "type": "integer",
        "description": "PNG preview supersampling scale 1..6 (default: 3).",
    },
}

TOOLS = [
    {
        "name": "biovia_health",
        "description": (
            "Check BIOVIA Draw installation, assembly version, OLE handler (MDLDrawOLE.MDLDrawObject), "
            "offline OpenEye IUPAC, PPChemAPI (InChI/HELM), Microsoft Word/PowerPoint COM, and available Journal Settings presets."
        ),
        "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
    },
    {
        "name": "biovia_list_presets",
        "description": "List all BIOVIA Draw Journal Settings rendering presets installed locally (e.g. ACS Document, RSC Document, Wiley Document, Presentations).",
        "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
    },
    {
        "name": "biovia_create_structure",
        "description": (
            "Create a chemical structure natively using BIOVIA Draw from SMILES, IUPAC name, InChI, HELM, Molfile, or an existing file (.skc/.mol/.cdx). "
            "Generates .skc, .mol (V2000/V3000), genuine BIOVIA Draw OLE binary storage (.bin), 300-DPI PNG preview, and computes IUPAC, InChI, InChIKey, formula, and MW."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "smiles": {"type": "string"},
                "iupac_name": {"type": "string"},
                "inchi": {"type": "string"},
                "helm": {"type": "string"},
                "molfile": {"type": "string"},
                "file_path": {"type": "string", "description": "Optional existing .skc/.mol/.cdx file to re-render or convert."},
                "output_dir": {"type": "string"},
                "file_stem": {"type": "string"},
                "write_v3000": {"type": "boolean", "description": "Write V3000 extended Molfile instead of V2000."},
                "include_molfile": {"type": "boolean", "description": "Include full Molfile text in JSON response."},
                **_STYLE_PROPS,
            },
        },
    },
    {
        "name": "biovia_create_reaction",
        "description": (
            "Build a chemical reaction scheme natively in BIOVIA Draw with CleanUpReaction() layout. "
            "Accepts reaction SMILES (e.g. 'CC(=O)O.OCC>>CC(=O)OCC.O'), MDL $RXN text, or structured reactants/reagents/products. "
            "Outputs .rxn, .skc, genuine BIOVIA Draw OLE .bin, and 300-DPI PNG."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "reaction_smiles": {"type": "string", "description": "Reaction SMILES, e.g. 'CC(=O)O.OCC>H2SO4>CC(=O)OCC.O'."},
                "rxnfile": {"type": "string", "description": "Raw MDL $RXN file text."},
                "reactants": {"type": "array", "items": {"type": "string"}, "description": "List of reactant SMILES or IUPAC names."},
                "reagents": {"type": "array", "items": {"type": "string"}, "description": "Optional reagent/catalyst SMILES over the arrow."},
                "products": {"type": "array", "items": {"type": "string"}, "description": "List of product SMILES or IUPAC names."},
                "title": {"type": "string"},
                "output_dir": {"type": "string"},
                "file_stem": {"type": "string"},
                "include_molfile": {"type": "boolean"},
                **_STYLE_PROPS,
            },
        },
    },
    {
        "name": "biovia_create_sequence",
        "description": (
            "Build a biopolymer / peptide structure natively in BIOVIA Draw from HELM notation "
            "(e.g. 'PEPTIDE1{A.G.C.K}$$$$'), 1-letter ('AGCK'), or 3-letter ('Ala-Gly-Cys-Lys') sequence. "
            "Outputs .skc, .mol, OLE .bin, and 300-DPI PNG."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "helm": {"type": "string", "description": "HELM notation string (e.g. 'PEPTIDE1{A.G.C.K}$$$$')."},
                "sequence": {"type": "string", "description": "Optional 1-letter ('AGCK') or 3-letter ('Ala-Gly-Cys-Lys') peptide sequence."},
                "output_dir": {"type": "string"},
                "file_stem": {"type": "string"},
                **_STYLE_PROPS,
            },
        },
    },
    {
        "name": "biovia_open_structure",
        "description": "Open an existing .skc/.mol/.rxn file (or generate from SMILES/IUPAC/InChI/HELM and open) directly inside the BIOVIA Draw GUI window.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {"type": "string"},
                "smiles": {"type": "string"},
                "iupac_name": {"type": "string"},
                "inchi": {"type": "string"},
                "helm": {"type": "string"},
            },
        },
    },
    {
        "name": "biovia_copy_structure_to_clipboard",
        "description": "Render a structure via BIOVIA Draw and place native MDLCT/MDLSK/EMF clipboard formats onto the Windows clipboard for instant Ctrl+V.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "smiles": {"type": "string"},
                "iupac_name": {"type": "string"},
                "inchi": {"type": "string"},
                "helm": {"type": "string"},
                "molfile": {"type": "string"},
                "file_path": {"type": "string"},
                **_STYLE_PROPS,
            },
        },
    },
    {
        "name": "biovia_read_structure",
        "description": (
            "Read any .skc (BIOVIA Draw), .mol (V2000/V3000), .rxn, .cdx (ChemDraw!), or BIOVIA .xml file. "
            "Returns SMILES, offline IUPAC name, InChI, InChIKey, HELM, formula, MW, stereochemistry validation, and optional PNG preview."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "file_path": {"type": "string", "description": "Path to .skc, .mol, .rxn, .cdx, or .xml file."},
                "render_png_path": {"type": "string", "description": "Optional path to save a 300-DPI PNG preview."},
                "include_molfile": {"type": "boolean"},
                **_STYLE_PROPS,
            },
            "required": ["file_path"],
        },
    },
    {
        "name": "biovia_read_clipboard",
        "description": (
            "Read the chemical structure currently copied from BIOVIA Draw (Ctrl+C) on the Windows clipboard (MDLSK/MDLCT). "
            "Returns SMILES, IUPAC name, InChI, InChIKey, formula, MW, and stereo validation."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "include_molfile": {"type": "boolean"},
            },
        },
    },
    {
        "name": "biovia_convert_format",
        "description": "Convert chemical representations offline via BIOVIA Draw between SMILES, IUPAC name, InChI, InChIKey, HELM, Molfile V2000/V3000, SKC, CDX (input), and PNG.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "target_format": {
                    "type": "string",
                    "enum": ["smiles", "iupac", "inchi", "inchikey", "helm", "mol", "mol_v3000", "skc", "png", "all"],
                },
                "smiles": {"type": "string"},
                "iupac_name": {"type": "string"},
                "inchi": {"type": "string"},
                "helm": {"type": "string"},
                "molfile": {"type": "string"},
                "file_path": {"type": "string"},
                "output_dir": {"type": "string"},
                "file_stem": {"type": "string"},
                **_STYLE_PROPS,
            },
            "required": ["target_format"],
        },
    },
    {
        "name": "biovia_validate_structure",
        "description": "Validate a chemical structure using BIOVIA Draw PPChemAPI (stereochemistry errors, bad axial stereo, allenes, atropisomers).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "smiles": {"type": "string"},
                "iupac_name": {"type": "string"},
                "inchi": {"type": "string"},
                "helm": {"type": "string"},
                "molfile": {"type": "string"},
                "file_path": {"type": "string"},
            },
        },
    },
    {
        "name": "biovia_sdf_tools",
        "description": "Inspect, split (to .skc/.mol/.png/OLE), or merge multi-molecule MDL .sdf libraries with associated tag properties.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {"type": "string", "enum": ["inspect", "split", "merge"]},
                "sdf_path": {"type": "string", "description": "Input .sdf file path (for inspect/split)."},
                "output_dir": {"type": "string", "description": "Output directory (for split)."},
                "output_sdf_path": {"type": "string", "description": "Output .sdf file path (for merge)."},
                "entries": {
                    "type": "array",
                    "description": "List of compounds with optional 'properties' dict (for merge).",
                    "items": {
                        "type": "object",
                        "properties": {
                            "smiles": {"type": "string"},
                            "iupac_name": {"type": "string"},
                            "inchi": {"type": "string"},
                            "molfile": {"type": "string"},
                            "file_path": {"type": "string"},
                            "properties": {
                                "type": "object",
                                "description": "Key-value SDF data tags to write with this structure.",
                                "additionalProperties": {"type": "string"},
                            },
                        },
                    },
                },
                **_STYLE_PROPS,
            },
            "required": ["action"],
        },
    },
    {
        "name": "biovia_lookup_compound",
        "description": (
            "Search authoritative non-Wikipedia scientific databases — PubChem (NIH) and/or ChEMBL (EMBL-EBI) — "
            "by name, SMILES, or InChIKey. Returns canonical SMILES, IUPAC, formula, MW, LogP, TPSA, Lipinski Rule of 5, and official URL."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "query": {"type": "string"},
                "query_type": {"type": "string", "enum": ["name", "smiles", "inchikey"]},
                "database": {"type": "string", "enum": ["pubchem", "chembl", "both"]},
            },
            "required": ["query"],
        },
    },
    {
        "name": "biovia_insert_ole_into_docx",
        "description": (
            "Embed genuine editable BIOVIA Draw OLE objects (MDLDrawOLE.MDLDrawObject.1 — NOT plain pictures!) into ANY existing Word (.docx) document. "
            "Supports replacing placeholders like '{{biovia:aspirin}}', inserting into a specific table cell (table_index/row_index/col_index), or appending."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_docx_path": {"type": "string", "description": "Path to existing .docx file."},
                "output_docx_path": {"type": "string", "description": "Optional output .docx path (defaults to overwriting input)."},
                "export_pdf": {"type": "boolean", "description": "Also export updated .docx to .pdf via Word COM."},
                "output_pdf_path": {"type": "string"},
                "insertions": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "mode": {"type": "string", "enum": ["placeholder", "table_cell", "append"]},
                            "placeholder": {"type": "string", "description": "Token to replace, e.g. '{{biovia:aspirin}}'."},
                            "table_index": {"type": "integer", "description": "1-based table index (for table_cell mode)."},
                            "row_index": {"type": "integer", "description": "1-based row index (for table_cell mode)."},
                            "col_index": {"type": "integer", "description": "1-based column index (for table_cell mode)."},
                            "clear_cell": {"type": "boolean"},
                            "caption": {"type": "string", "description": "Optional centered caption (for append mode)."},
                            "max_width_pt": {"type": "number"},
                            "max_height_pt": {"type": "number"},
                            "smiles": {"type": "string"},
                            "iupac_name": {"type": "string"},
                            "inchi": {"type": "string"},
                            "helm": {"type": "string"},
                            "molfile": {"type": "string"},
                            "file_path": {"type": "string"},
                            "reaction_smiles": {"type": "string"},
                            "reactants": {"type": "array", "items": {"type": "string"}},
                            "reagents": {"type": "array", "items": {"type": "string"}},
                            "products": {"type": "array", "items": {"type": "string"}},
                        },
                    },
                },
                **_STYLE_PROPS,
            },
            "required": ["input_docx_path", "insertions"],
        },
    },
    {
        "name": "biovia_create_drug_report",
        "description": (
            "Generate a formatted Word (.docx) chemistry/pharmacology table report where column 3 contains genuine embedded BIOVIA Draw OLE objects "
            "(MDLDrawOLE.MDLDrawObject.1), auto-subscripted formulas, clickable non-Wikipedia links, exact margins/typography, and automatic PDF export."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "output_docx_path": {"type": "string"},
                "output_pdf_path": {"type": "string"},
                "export_pdf": {"type": "boolean"},
                "save_structures_dir": {"type": "string"},
                "allow_wikipedia": {"type": "boolean", "description": "Default false (blocks wikipedia.org/wikimedia.org URLs)."},
                "title": {"type": "string"},
                "assignment_text": {"type": "string"},
                "drug_names_header": {"type": "string"},
                "search_prompt": {"type": "string"},
                "page_settings": {
                    "type": "object",
                    "properties": {
                        "margin_cm": {"type": "number"},
                        "first_line_indent_cm": {"type": "number"},
                        "line_spacing": {"type": "number"},
                        "font_name": {"type": "string"},
                        "font_size_pt": {"type": "number"},
                    },
                },
                "compounds": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "number": {"type": "integer"},
                            "name": {"type": "string"},
                            "formula": {"type": "string"},
                            "smiles": {"type": "string"},
                            "iupac_name": {"type": "string"},
                            "inchi": {"type": "string"},
                            "helm": {"type": "string"},
                            "molfile": {"type": "string"},
                            "file_path": {"type": "string"},
                            "properties": {
                                "type": "object",
                                "description": "Physical/chemical properties (e.g. iupac_name, molar_mass, melting_point, density, boiling_point, solubility, appearance).",
                                "properties": {
                                    "iupac_name": {"type": "string"},
                                    "molar_mass": {"type": "string"},
                                    "melting_point": {"type": "string"},
                                    "density": {"type": "string"},
                                    "boiling_point": {"type": "string"},
                                    "solubility": {"type": "string"},
                                    "appearance": {"type": "string"},
                                },
                                "additionalProperties": {"type": "string"},
                            },
                            "application": {"type": "string"},
                            "source_url": {"type": "string"},
                            "source_label": {"type": "string"},
                        },
                        "required": ["name"],
                    },
                },
                **_STYLE_PROPS,
            },
            "required": ["output_docx_path", "compounds"],
        },
    },
    {
        "name": "biovia_create_pptx_slides",
        "description": (
            "Create a 16:9 PowerPoint (.pptx) presentation where each slide embeds a genuine editable BIOVIA Draw OLE object "
            "(molecule, reaction, or HELM sequence) with title, subtitle, bullet notes, and optional PDF export."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "output_pptx_path": {"type": "string"},
                "export_pdf": {"type": "boolean"},
                "output_pdf_path": {"type": "string"},
                "slides": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "title": {"type": "string"},
                            "subtitle": {"type": "string"},
                            "bullets": {
                                "type": "array",
                                "items": {"type": "string"},
                                "description": "Bullet points shown alongside the structure on the slide.",
                            },
                            "smiles": {"type": "string"},
                            "iupac_name": {"type": "string"},
                            "inchi": {"type": "string"},
                            "helm": {"type": "string"},
                            "molfile": {"type": "string"},
                            "file_path": {"type": "string"},
                            "reaction_smiles": {"type": "string"},
                            "reactants": {"type": "array", "items": {"type": "string"}},
                            "reagents": {"type": "array", "items": {"type": "string"}},
                            "products": {"type": "array", "items": {"type": "string"}},
                        },
                    },
                },
                **_STYLE_PROPS,
            },
            "required": ["output_pptx_path", "slides"],
        },
    },
    {
        "name": "biovia_export_pdf",
        "description": "Convert a Word (.docx) or PowerPoint (.pptx) document to PDF via Microsoft Office COM and verify all embedded BIOVIA Draw OLE objects.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "docx_path": {"type": "string"},
                "pptx_path": {"type": "string"},
                "pdf_path": {"type": "string"},
            },
        },
    },
]

TOOL_HANDLERS = {
    "biovia_health": tool_biovia_health,
    "biovia_list_presets": tool_biovia_list_presets,
    "biovia_create_structure": tool_biovia_create_structure,
    "biovia_create_reaction": tool_biovia_create_reaction,
    "biovia_create_sequence": tool_biovia_create_sequence,
    "biovia_open_structure": tool_biovia_open_structure,
    "biovia_copy_structure_to_clipboard": tool_biovia_copy_structure_to_clipboard,
    "biovia_read_structure": tool_biovia_read_structure,
    "biovia_read_clipboard": tool_biovia_read_clipboard,
    "biovia_convert_format": tool_biovia_convert_format,
    "biovia_validate_structure": tool_biovia_validate_structure,
    "biovia_sdf_tools": tool_biovia_sdf_tools,
    "biovia_lookup_compound": tool_biovia_lookup_compound,
    "biovia_insert_ole_into_docx": tool_biovia_insert_ole_into_docx,
    "biovia_create_drug_report": tool_biovia_create_drug_report,
    "biovia_create_pptx_slides": tool_biovia_create_pptx_slides,
    "biovia_export_pdf": tool_biovia_export_pdf,
}


def handle_rpc_message(req: dict):
    """Process one JSON-RPC 2.0 request dict and return response dict (or None for notifications)."""
    req_id = req.get("id")
    method = req.get("method")
    params = req.get("params") or {}

    if method in ("notifications/initialized", "initialized"):
        return None

    if method == "initialize":
        client_proto = params.get("protocolVersion") or SUPPORTED_PROTOCOL_VERSION
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "protocolVersion": client_proto,
                "capabilities": {"tools": {}},
                "serverInfo": SERVER_INFO,
            },
        }

    if method == "ping":
        return {"jsonrpc": "2.0", "id": req_id, "result": {}}

    if method == "tools/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": TOOLS}}

    if method == "resources/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"resources": []}}

    if method == "resources/templates/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"resourceTemplates": []}}

    if method == "prompts/list":
        return {"jsonrpc": "2.0", "id": req_id, "result": {"prompts": []}}

    if method == "logging/setLevel":
        return {"jsonrpc": "2.0", "id": req_id, "result": {}}

    if method == "tools/call":
        name = params.get("name")
        arguments = params.get("arguments") or {}
        handler = TOOL_HANDLERS.get(name)
        if not handler:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32601, "message": f"Unknown tool: {name}"},
            }
        try:
            result = handler(arguments)
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [{"type": "text", "text": json.dumps(result, ensure_ascii=False, indent=2)}],
                    "isError": False,
                },
            }
        except Exception as ex:
            log(f"Tool '{name}' error: {traceback.format_exc()}")
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [{"type": "text", "text": json.dumps({"ok": False, "error": str(ex)}, ensure_ascii=False, indent=2)}],
                    "isError": True,
                },
            }

    if req_id is None:
        return None

    return {
        "jsonrpc": "2.0",
        "id": req_id,
        "error": {"code": -32601, "message": f"Method not found: {method}"},
    }


def main() -> None:
    if sys.platform == "win32":
        # Pure UTF-8 + LF-only stdout framing for strict stdio MCP clients (e.g. Codex rmcp)
        sys.stdin.reconfigure(encoding="utf-8", errors="replace")
        sys.stdout.reconfigure(encoding="utf-8", errors="replace", newline="\n")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace", newline="\n")

    log(f"Starting biovia-draw MCP server v{__version__} (stdio, {len(TOOLS)} tools)...")
    for raw_line in sys.stdin:
        line = raw_line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except Exception as ex:
            log(f"Invalid JSON input: {ex}")
            continue
        try:
            resp = handle_rpc_message(req)
            if resp is not None:
                sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
                sys.stdout.flush()
        except Exception as ex:
            log(f"Unhandled error: {traceback.format_exc()}")
            if isinstance(req, dict) and req.get("id") is not None:
                sys.stdout.write(
                    json.dumps(
                        {"jsonrpc": "2.0", "id": req["id"], "error": {"code": -32603, "message": str(ex)}},
                        ensure_ascii=False,
                    )
                    + "\n"
                )
                sys.stdout.flush()


if __name__ == "__main__":
    main()
