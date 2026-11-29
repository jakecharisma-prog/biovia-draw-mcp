"""
Live Windows integration test suite for biovia-draw-mcp v2.0.
Requires locally installed BIOVIA Draw + Microsoft Word/PowerPoint.
Run directly: python tests/test_integration_live.py
"""

import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
SERVER_PY = os.path.join(REPO_ROOT, "server.py")


def run_live_suite():
    work = tempfile.mkdtemp(prefix="biovia_live_v2_")
    proc = subprocess.Popen(
        [sys.executable, SERVER_PY],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
    )
    req_id = 0

    def call_tool(name, arguments=None):
        nonlocal req_id
        req_id += 1
        msg = {
            "jsonrpc": "2.0",
            "id": req_id,
            "method": "tools/call",
            "params": {"name": name, "arguments": arguments or {}},
        }
        proc.stdin.write(json.dumps(msg, ensure_ascii=False) + "\n")
        proc.stdin.flush()
        resp = json.loads(proc.stdout.readline())
        data = json.loads(resp["result"]["content"][0]["text"])
        return resp["result"]["isError"], data

    try:
        # Handshake
        proc.stdin.write(json.dumps({"jsonrpc": "2.0", "id": 0, "method": "initialize", "params": {"protocolVersion": "2024-11-05"}}) + "\n")
        proc.stdin.flush()
        init = json.loads(proc.stdout.readline())
        assert init["result"]["serverInfo"]["version"] == "2.1.0"

        # 1. Health & Presets
        err, health = call_tool("biovia_health")
        print("[1] health:", health)
        assert not err and health["ok"], health

        err, presets = call_tool("biovia_list_presets")
        print("[2] presets:", presets["presets"])
        assert not err and len(presets["presets"]) > 0

        # 2. Structure with ACS Document preset + stereo labels
        err, st = call_tool("biovia_create_structure", {
            "smiles": "CC(=O)Oc1ccccc1C(=O)O",
            "output_dir": os.path.join(work, "structs"),
            "file_stem": "aspirin_acs",
            "style_preset": "ACS Document",
            "show_stereo_labels": True,
        })
        print("[3] create_structure (ACS):", {k: st.get(k) for k in ("ok", "molecular_formula", "molecular_weight", "iupac_name", "inchikey", "ole_bytes")})
        assert not err and st["molecular_formula"] == "C9H8O4" and st["ole_bytes"] > 1000

        # 3. Chemical reaction (esterification)
        err, rxn = call_tool("biovia_create_reaction", {
            "reaction_smiles": "CC(=O)O.OCC>>CC(=O)OCC.O",
            "output_dir": os.path.join(work, "rxns"),
            "file_stem": "esterification",
        })
        print("[4] create_reaction:", rxn if err else {k: rxn.get(k) for k in ("ok", "is_reaction", "ole_bytes", "smiles")})
        assert not err and rxn["ok"] and rxn["ole_bytes"] > 1000

        # 4. HELM peptide sequence
        err, seq = call_tool("biovia_create_sequence", {
            "helm": "PEPTIDE1{A.G.C.K}$$$$",
            "output_dir": os.path.join(work, "seqs"),
            "file_stem": "peptide_agck",
        })
        print("[5] create_sequence (HELM):", seq if err else {k: seq.get(k) for k in ("ok", "ole_bytes", "helm", "skc_bytes")})
        assert not err and seq["ok"] and seq["ole_bytes"] > 1000

        # 5. Read structure back from .skc
        err, rd = call_tool("biovia_read_structure", {"file_path": st["skc_path"]})
        print("[6] read_structure (.skc):", {k: rd.get(k) for k in ("ok", "molecular_formula", "iupac_name", "inchikey")})
        assert not err and rd["molecular_formula"] == "C9H8O4"

        # 6. Copy to clipboard & Read back from clipboard
        err, cp = call_tool("biovia_copy_structure_to_clipboard", {"smiles": "CN1C=NC2=C1C(=O)N(C(=O)N2C)C"})
        assert not err and cp["ok"]
        err, clip = call_tool("biovia_read_clipboard")
        print("[7] clipboard roundtrip (caffeine):", {k: clip.get(k) for k in ("ok", "clipboard_format", "molecular_formula", "iupac_name")})
        assert not err and clip["molecular_formula"] == "C8H10N4O2"

        # 7. Format conversion (V3000 + InChIKey)
        err, conv = call_tool("biovia_convert_format", {"iupac_name": "ibuprofen", "target_format": "mol_v3000"})
        print("[8] convert_format (ibuprofen -> V3000):", {k: conv.get(k) for k in ("ok", "molecular_formula", "inchikey")})
        assert not err and "V3000" in conv["molfile"]

        # 8. Validate structure
        err, val = call_tool("biovia_validate_structure", {"smiles": "CC(=O)Oc1ccccc1C(=O)O"})
        print("[9] validate_structure:", val["validation"])
        assert not err and val["ok"]

        # 9. SDF merge -> inspect -> split
        sdf_path = os.path.join(work, "library.sdf")
        err, merged = call_tool("biovia_sdf_tools", {
            "action": "merge",
            "output_sdf_path": sdf_path,
            "entries": [
                {"smiles": "CC(=O)Oc1ccccc1C(=O)O", "properties": {"Name": "Aspirin"}},
                {"smiles": "CC(=O)Nc1ccc(O)cc1", "properties": {"Name": "Paracetamol"}},
            ],
        })
        assert not err and merged["record_count"] == 2
        err, insp = call_tool("biovia_sdf_tools", {"action": "inspect", "sdf_path": sdf_path})
        print("[10] sdf inspect:", [(r["properties"].get("Name"), r["molecular_formula"]) for r in insp["records"]])
        assert not err and insp["record_count"] == 2
        err, split = call_tool("biovia_sdf_tools", {"action": "split", "sdf_path": sdf_path, "output_dir": os.path.join(work, "sdf_split")})
        assert not err and len(split["files"]) == 2

        # 10. In-place OLE injection into an existing DOCX (placeholder + reaction append) + PDF verify!
        tpl_docx = os.path.join(work, "existing.docx")
        out_docx = os.path.join(work, "existing_with_ole.docx")
        with zipfile.ZipFile(tpl_docx, "w") as z:
            z.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
            z.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
            z.writestr("word/document.xml", '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Structure of Aspirin: {{biovia:aspirin}}</w:t></w:r></w:p><w:sectPr/></w:body></w:document>')

        err, inj = call_tool("biovia_insert_ole_into_docx", {
            "input_docx_path": tpl_docx,
            "output_docx_path": out_docx,
            "export_pdf": True,
            "insertions": [
                {"mode": "placeholder", "placeholder": "{{biovia:aspirin}}", "smiles": "CC(=O)Oc1ccccc1C(=O)O"},
                {"mode": "append", "reaction_smiles": "CC(=O)O.OCC>>CC(=O)OCC.O", "caption": "Scheme 1. Fischer esterification"},
            ],
        })
        print("[11] insert_ole_into_docx + Word PDF verify:", inj.get("pdf"))
        assert not err and inj["pdf"]["embedded_ole_count"] == 2

        # 11. PowerPoint (.pptx) deck with genuine BIOVIA Draw OLE objects + PowerPoint PDF verify!
        out_pptx = os.path.join(work, "chemistry_deck.pptx")
        err, ppt = call_tool("biovia_create_pptx_slides", {
            "output_pptx_path": out_pptx,
            "export_pdf": True,
            "slides": [
                {"title": "Aspirin", "subtitle": "C9H8O4 — MW 180.16", "bullets": ["COX inhibitor", "NSAID"], "smiles": "CC(=O)Oc1ccccc1C(=O)O"},
                {"title": "Fischer Esterification", "reaction_smiles": "CC(=O)O.OCC>>CC(=O)OCC.O"},
            ],
        })
        print("[12] create_pptx_slides + PowerPoint PDF verify:", ppt)
        assert not err and ppt["embedded_ole_objects"] == 2
        if "pdf" in ppt:
            assert ppt["pdf"]["embedded_ole_count"] == 2

        print("\n=== ALL 12 LIVE INTEGRATION TESTS PASSED! ===")
    finally:
        proc.terminate()
        proc.wait(timeout=5)
        shutil.rmtree(work, ignore_errors=True)


if __name__ == "__main__":
    run_live_suite()
