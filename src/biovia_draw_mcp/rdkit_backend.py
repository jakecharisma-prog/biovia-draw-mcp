"""
Cross-platform RDKit + LibreOffice backend for Linux, macOS, and Windows machines
without BIOVIA Draw installed.

Provides compatible JSON outputs for BioviaEngine commands using RDKit for chemistry
and LibreOffice (`soffice --headless --convert-to pdf`) for Office-to-PDF conversion.
"""

import os
import platform
import shutil
import subprocess
import sys
import tempfile

from .chem_utils import analyze_molfile


def _import_rdkit():
    try:
        from rdkit import Chem
        from rdkit.Chem import AllChem, Descriptors, Draw, rdChemReactions, rdMolDescriptors
        try:
            from rdkit.Chem import inchi as rdinchi
        except Exception:
            rdinchi = None
        return Chem, AllChem, Draw, Descriptors, rdMolDescriptors, rdChemReactions, rdinchi
    except ImportError as ex:
        raise RuntimeError(
            "RDKit is required for the Linux/macOS backend. Install it with: pip install rdkit"
        ) from ex


def _find_soffice() -> str:
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
    ]
    for c in candidates:
        if c and os.path.isfile(c):
            return c
    return ""


def _parse_mol_rdkit(Chem, AllChem, req: dict):
    file_path = (req.get("file_path") or "").strip()
    molfile = req.get("molfile") or ""
    smiles = (req.get("smiles") or "").strip()
    inchi = (req.get("inchi") or "").strip()
    iupac = (req.get("iupac_name") or "").strip()

    mol = None
    if file_path and os.path.isfile(file_path):
        ext = os.path.splitext(file_path)[1].lower()
        if ext in (".skc", ".cdx"):
            raise RuntimeError(
                f"Reading proprietary {ext} files requires the native Windows BIOVIA Draw backend."
            )
        mol = Chem.MolFromMolFile(file_path, sanitize=True)

    if mol is None and molfile.strip():
        mol = Chem.MolFromMolBlock(molfile, sanitize=True)

    if mol is None and inchi:
        try:
            from rdkit.Chem import inchi as rdinchi
            mol = rdinchi.MolFromInchi(inchi)
        except Exception:
            pass

    if mol is None and smiles:
        mol = Chem.MolFromSmiles(smiles)

    if mol is None and iupac:
        # Resolve name -> SMILES via PubChem NIH when running offline without OpenEyeIO
        from .databases import lookup_pubchem
        res = lookup_pubchem(iupac, "name")
        if res.get("smiles"):
            mol = Chem.MolFromSmiles(res["smiles"])

    if mol is not None:
        AllChem.Compute2DCoords(mol)
    return mol


def _draw_mol_png(Draw, mol, png_path: str, req: dict) -> tuple:
    from rdkit.Chem.Draw import rdMolDraw2D

    scale = max(1, min(6, int(req.get("scale", 3))))
    width = 320 * scale
    height = 240 * scale
    color_by_el = bool(req.get("color_by_element", False))
    show_stereo = bool(req.get("show_stereo_labels", False))

    drawer = rdMolDraw2D.MolDraw2DCairo(width, height)
    opts = drawer.drawOptions()
    if not color_by_el:
        opts.useBWAtomPalette()
    if show_stereo:
        opts.addStereoAnnotation = True
    opts.padding = 0.08
    rdMolDraw2D.PrepareAndDrawMolecule(drawer, mol)
    drawer.FinishDrawing()
    png_bytes = drawer.GetDrawingText()
    with open(png_path, "wb") as f:
        f.write(png_bytes)

    # Return logical width/height in ~96 DPI px
    return max(120, width // scale), max(90, height // scale)


def _draw_rxn_png(rxn, png_path: str, req: dict) -> tuple:
    from rdkit.Chem.Draw import rdMolDraw2D

    scale = max(1, min(6, int(req.get("scale", 3))))
    width = 640 * scale
    height = 220 * scale
    drawer = rdMolDraw2D.MolDraw2DCairo(width, height)
    opts = drawer.drawOptions()
    if not bool(req.get("color_by_element", False)):
        opts.useBWAtomPalette()
    drawer.DrawReaction(rxn)
    drawer.FinishDrawing()
    with open(png_path, "wb") as f:
        f.write(drawer.GetDrawingText())
    return max(240, width // scale), max(90, height // scale)


def _health() -> dict:
    rdkit_ok = False
    rdkit_ver = ""
    rdkit_err = None
    try:
        import rdkit
        rdkit_ok = True
        rdkit_ver = getattr(rdkit, "__version__", "")
    except Exception as ex:
        rdkit_err = str(ex)

    soffice = _find_soffice()
    return {
        "ok": rdkit_ok,
        "backend": "rdkit",
        "platform": platform.system(),
        "rdkit_available": rdkit_ok,
        "rdkit_version": rdkit_ver,
        "rdkit_error": rdkit_err,
        "libreoffice_path": soffice,
        "libreoffice_available": bool(soffice),
        "native_biovia_ole": False,
        "journal_presets": ["ACS Document (BW)", "Color by Element"],
        "note": (
            "Running cross-platform RDKit backend (Linux/macOS). "
            "DOCX/PPTX reports embed crisp 300-DPI structure images; "
            "native editable BIOVIA Draw OLE (.skc / MDLDrawOLE.MDLDrawObject.1) requires Windows + BIOVIA Draw."
        ),
    }


def _list_presets() -> dict:
    return {
        "ok": True,
        "backend": "rdkit",
        "presets": ["ACS Document (BW)", "Color by Element"],
    }


def _build_structure(req: dict) -> dict:
    Chem, AllChem, Draw, Descriptors, rdMolDescriptors, _, rdinchi = _import_rdkit()
    out_dir = os.path.abspath(req.get("output_dir") or tempfile.gettempdir())
    os.makedirs(out_dir, exist_ok=True)
    stem = req.get("file_stem") or "structure"
    write_v3000 = bool(req.get("write_v3000", False))

    mol = _parse_mol_rdkit(Chem, AllChem, req)
    if mol is None:
        raise RuntimeError("RDKit could not parse the provided chemical input.")

    mol_block = Chem.MolToV3KMolBlock(mol) if write_v3000 else Chem.MolToMolBlock(mol)
    mol_path = os.path.join(out_dir, stem + ".mol")
    png_path = os.path.join(out_dir, stem + ".png")

    with open(mol_path, "w", encoding="ascii", errors="replace") as f:
        f.write(mol_block)

    w_px, h_px = _draw_mol_png(Draw, mol, png_path, req)
    smiles = Chem.MolToSmiles(mol, isomericSmiles=True)
    inchi_str = ""
    inchikey = ""
    if rdinchi is not None:
        try:
            inchi_str = rdinchi.MolToInchi(mol)
            inchikey = rdinchi.InchiToInchiKey(inchi_str)
        except Exception:
            pass

    return {
        "ok": True,
        "backend": "rdkit",
        "file_stem": stem,
        "skc_path": None,
        "mol_path": mol_path,
        "ole_bin_path": None,
        "png_path": png_path,
        "width_px": w_px,
        "height_px": h_px,
        "ole_bytes": 0,
        "skc_bytes": 0,
        "smiles": smiles,
        "iupac_name": req.get("iupac_name") or "",
        "inchi": inchi_str,
        "inchikey": inchikey,
        "helm": "",
        "is_v3000": write_v3000,
        "is_reaction": False,
        "molfile": mol_block,
        "molecular_formula": rdMolDescriptors.CalcMolFormula(mol),
        "molecular_weight": round(Descriptors.MolWt(mol), 3),
        "atom_count": mol.GetNumAtoms(),
        "bond_count": mol.GetNumBonds(),
        "prog_id": None,
    }


def _build_batch(req: dict) -> dict:
    items = req.get("items") or []
    default_out = req.get("output_dir") or tempfile.gettempdir()
    results = []
    for idx, item in enumerate(items, start=1):
        merged = {
            **{k: v for k, v in req.items() if k != "items"},
            **item,
            "output_dir": item.get("output_dir") or default_out,
            "file_stem": item.get("file_stem") or f"mol_{idx}",
        }
        try:
            results.append(_build_structure(merged))
        except Exception as ex:
            results.append({"ok": False, "index": idx, "error": str(ex)})
    return {"ok": True, "backend": "rdkit", "count": len(results), "results": results}


def _build_reaction(req: dict) -> dict:
    Chem, _, _, _, _, rdChemReactions, _ = _import_rdkit()
    out_dir = os.path.abspath(req.get("output_dir") or tempfile.gettempdir())
    os.makedirs(out_dir, exist_ok=True)
    stem = req.get("file_stem") or "reaction"

    rxn_smiles = (req.get("reaction_smiles") or "").strip()
    rxnfile = req.get("rxnfile") or ""
    reactants = req.get("reactants") or []
    reagents = req.get("reagents") or []
    products = req.get("products") or []

    rxn = None
    if rxnfile and "$RXN" in rxnfile:
        rxn = rdChemReactions.ReactionFromRxnBlock(rxnfile)
    elif rxn_smiles:
        rxn = rdChemReactions.ReactionFromSmarts(rxn_smiles, useSmiles=True)
    elif reactants and products:
        rxn_smiles = f"{'.'.join(reactants)}>{'.'.join(reagents)}>{'.'.join(products)}"
        rxn = rdChemReactions.ReactionFromSmarts(rxn_smiles, useSmiles=True)

    if rxn is None:
        raise RuntimeError("RDKit could not parse the reaction. Provide reaction_smiles, rxnfile, or reactants+products.")

    rxn_block = rdChemReactions.ReactionToRxnBlock(rxn)
    rxn_path = os.path.join(out_dir, stem + ".rxn")
    png_path = os.path.join(out_dir, stem + ".png")
    with open(rxn_path, "w", encoding="ascii", errors="replace") as f:
        f.write(rxn_block)

    w_px, h_px = _draw_rxn_png(rxn, png_path, req)
    out_smiles = rdChemReactions.ReactionToSmiles(rxn)
    return {
        "ok": True,
        "backend": "rdkit",
        "file_stem": stem,
        "skc_path": None,
        "mol_path": rxn_path,
        "ole_bin_path": None,
        "png_path": png_path,
        "width_px": w_px,
        "height_px": h_px,
        "ole_bytes": 0,
        "skc_bytes": 0,
        "smiles": out_smiles,
        "iupac_name": "",
        "inchi": "",
        "inchikey": "",
        "helm": "",
        "is_v3000": False,
        "is_reaction": True,
        "molfile": rxn_block,
        "prog_id": None,
    }


def _read_structure(req: dict) -> dict:
    Chem, AllChem, Draw, Descriptors, rdMolDescriptors, _, rdinchi = _import_rdkit()
    mol = _parse_mol_rdkit(Chem, AllChem, req)
    if mol is None:
        raise RuntimeError("RDKit could not read the provided structure file.")

    mol_block = Chem.MolToMolBlock(mol)
    smiles = Chem.MolToSmiles(mol, isomericSmiles=True)
    inchi_str = ""
    inchikey = ""
    if rdinchi is not None:
        try:
            inchi_str = rdinchi.MolToInchi(mol)
            inchikey = rdinchi.InchiToInchiKey(inchi_str)
        except Exception:
            pass

    png_path = (req.get("render_png_path") or "").strip()
    w_px, h_px = 0, 0
    if png_path:
        os.makedirs(os.path.dirname(os.path.abspath(png_path)), exist_ok=True)
        w_px, h_px = _draw_mol_png(Draw, mol, png_path, req)

    return {
        "ok": True,
        "backend": "rdkit",
        "smiles": smiles,
        "iupac_name": "",
        "inchi": inchi_str,
        "inchikey": inchikey,
        "helm": "",
        "is_v3000": "V3000" in mol_block,
        "is_reaction": False,
        "molfile": mol_block,
        "molecular_formula": rdMolDescriptors.CalcMolFormula(mol),
        "molecular_weight": round(Descriptors.MolWt(mol), 3),
        "atom_count": mol.GetNumAtoms(),
        "bond_count": mol.GetNumBonds(),
        "validation": {"valid_rdkit_sanitize": True, "has_stereo_issues": False},
        "png_path": os.path.abspath(png_path) if png_path else None,
        "width_px": w_px,
        "height_px": h_px,
    }


def _validate_structure(req: dict) -> dict:
    Chem, AllChem, _, _, _, _, rdinchi = _import_rdkit()
    mol = _parse_mol_rdkit(Chem, AllChem, req)
    if mol is None:
        return {"ok": True, "backend": "rdkit", "validation": {"valid": False, "error": "Failed to parse/sanitize molecule"}}

    Chem.AssignStereochemistry(mol, cleanIt=True, force=True)
    chiral = Chem.FindMolChiralCenters(mol, includeUnassigned=True)
    unassigned = [idx for idx, label in chiral if label == "?"]
    inchikey = ""
    if rdinchi is not None:
        try:
            inchikey = rdinchi.InchiToInchiKey(rdinchi.MolToInchi(mol))
        except Exception:
            pass

    return {
        "ok": True,
        "backend": "rdkit",
        "smiles": Chem.MolToSmiles(mol, isomericSmiles=True),
        "inchikey": inchikey,
        "validation": {
            "valid": True,
            "chiral_centers": len(chiral),
            "unassigned_stereo_atoms": unassigned,
            "has_stereo_issues": len(unassigned) > 0,
        },
    }


def _convert_office_to_pdf(input_path: str, pdf_path: str = "") -> dict:
    in_abs = os.path.abspath(input_path)
    if not os.path.isfile(in_abs):
        raise FileNotFoundError(f"Input file not found: {in_abs}")

    soffice = _find_soffice()
    if not soffice:
        raise RuntimeError(
            "LibreOffice (`soffice`) is required for PDF export on Linux/macOS. "
            "Install LibreOffice (e.g. `brew install --cask libreoffice` on macOS or `sudo apt install libreoffice` on Ubuntu)."
        )

    out_pdf = os.path.abspath(pdf_path or (os.path.splitext(in_abs)[0] + ".pdf"))
    out_dir = os.path.dirname(out_pdf)
    os.makedirs(out_dir, exist_ok=True)

    tmp_out = tempfile.mkdtemp(prefix="biovia_lo_pdf_")
    try:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp_out, in_abs],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"LibreOffice PDF conversion failed: {proc.stderr or proc.stdout}")

        produced = os.path.join(tmp_out, os.path.splitext(os.path.basename(in_abs))[0] + ".pdf")
        if not os.path.isfile(produced):
            raise RuntimeError(f"LibreOffice did not produce expected PDF at {produced}")
        shutil.move(produced, out_pdf)
    finally:
        shutil.rmtree(tmp_out, ignore_errors=True)

    return {
        "ok": True,
        "backend": "libreoffice",
        "input_path": in_abs,
        "pdf_path": out_pdf,
        "pdf_bytes": os.path.getsize(out_pdf),
        "embedded_ole_count": 0,
        "note": "Exported via LibreOffice headless (image mode on Linux/macOS).",
    }


def _open_file_os(req: dict) -> dict:
    fp = os.path.abspath(req.get("file_path") or "")
    if not os.path.isfile(fp):
        raise FileNotFoundError(f"File not found: {fp}")
    if sys.platform == "darwin":
        subprocess.Popen(["open", fp])
        launcher = "open"
    else:
        subprocess.Popen(["xdg-open", fp])
        launcher = "xdg-open"
    return {"ok": True, "backend": "rdkit", "launched": launcher, "file_path": fp}


def run_rdkit_command(command: str, payload: dict = None) -> dict:
    req = payload or {}
    cmd = command.lower()
    if cmd == "health":
        return _health()
    if cmd == "list_presets":
        return _list_presets()
    if cmd == "build_structure":
        return _build_structure(req)
    if cmd == "build_batch":
        return _build_batch(req)
    if cmd == "build_reaction":
        return _build_reaction(req)
    if cmd == "read_structure":
        return _read_structure(req)
    if cmd == "validate_structure":
        return _validate_structure(req)
    if cmd == "open_in_biovia":
        return _open_file_os(req)
    if cmd == "convert_docx_to_pdf":
        return _convert_office_to_pdf(req.get("docx_path") or "", req.get("pdf_path") or "")
    if cmd == "convert_pptx_to_pdf":
        return _convert_office_to_pdf(req.get("pptx_path") or "", req.get("pdf_path") or "")
    if cmd in ("copy_to_clipboard", "read_clipboard"):
        raise RuntimeError(
            f"Command '{cmd}' uses BIOVIA Draw Windows clipboard formats (MDLSK/MDLCT) and is only available on Windows with BIOVIA Draw."
        )
    raise ValueError(f"Unknown command: {command}")
