"""Authoritative non-Wikipedia scientific chemistry database clients (PubChem NIH & ChEMBL EMBL-EBI)."""

import json
import urllib.parse
import urllib.request

USER_AGENT = "biovia-draw-mcp/2.0 (https://github.com/jakecharisma-prog/biovia-draw-mcp)"


def _http_get_json(url: str, timeout: int = 20) -> dict:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT, "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def lookup_pubchem(query: str, query_type: str = "name") -> dict:
    """Query PubChem (National Library of Medicine, NIH) for structure & ADME/Lipinski properties."""
    q = (query or "").strip()
    if not q:
        raise ValueError("'query' is required.")
    qt = (query_type or "name").strip().lower()
    if qt not in ("name", "smiles", "inchikey"):
        raise ValueError("PubChem query_type must be 'name', 'smiles', or 'inchikey'.")

    encoded = urllib.parse.quote(q, safe="")
    props = (
        "IUPACName,MolecularFormula,MolecularWeight,CanonicalSMILES,ConnectivitySMILES,"
        "InChI,InChIKey,XLogP,TPSA,HBondDonorCount,HBondAcceptorCount,RotatableBondCount,ExactMass"
    )
    url = f"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/{qt}/{encoded}/property/{props}/JSON"
    try:
        data = _http_get_json(url)
    except Exception as ex:
        raise RuntimeError(f"PubChem lookup failed for {q!r} ({qt}): {ex}")

    rows = data.get("PropertyTable", {}).get("Properties", [])
    if not rows:
        raise RuntimeError(f"No PubChem compound found for {q!r}")

    p = rows[0]
    cid = p.get("CID")
    smiles = p.get("CanonicalSMILES") or p.get("ConnectivitySMILES") or ""
    mw = p.get("MolecularWeight")
    xlogp = p.get("XLogP")
    hbd = p.get("HBondDonorCount")
    hba = p.get("HBondAcceptorCount")

    lipinski_violations = 0
    if mw is not None and float(mw) > 500:
        lipinski_violations += 1
    if xlogp is not None and float(xlogp) > 5:
        lipinski_violations += 1
    if hbd is not None and int(hbd) > 5:
        lipinski_violations += 1
    if hba is not None and int(hba) > 10:
        lipinski_violations += 1

    return {
        "ok": True,
        "database": "PubChem (NIH)",
        "cid": cid,
        "iupac_name": p.get("IUPACName", ""),
        "molecular_formula": p.get("MolecularFormula", ""),
        "molecular_weight": mw,
        "exact_mass": p.get("ExactMass"),
        "smiles": smiles,
        "inchi": p.get("InChI", ""),
        "inchikey": p.get("InChIKey", ""),
        "xlogp": xlogp,
        "tpsa": p.get("TPSA"),
        "hbond_donors": hbd,
        "hbond_acceptors": hba,
        "rotatable_bonds": p.get("RotatableBondCount"),
        "lipinski_violations": lipinski_violations,
        "url": f"https://pubchem.ncbi.nlm.nih.gov/compound/{cid}" if cid else "",
        "pubchem_url": f"https://pubchem.ncbi.nlm.nih.gov/compound/{cid}" if cid else "",
    }


def lookup_chembl(query: str, query_type: str = "name") -> dict:
    """Query ChEMBL (EMBL-EBI) for bioactive drug-like compound metadata."""
    q = (query or "").strip()
    if not q:
        raise ValueError("'query' is required.")
    qt = (query_type or "name").strip().lower()
    encoded = urllib.parse.quote(q, safe="")

    if qt == "inchikey":
        url = f"https://www.ebi.ac.uk/chembl/api/data/molecule.json?molecule_structures__standard_inchi_key={encoded}&limit=1"
    elif qt == "smiles":
        url = f"https://www.ebi.ac.uk/chembl/api/data/molecule.json?molecule_structures__canonical_smiles={encoded}&limit=1"
    else:
        url = f"https://www.ebi.ac.uk/chembl/api/data/molecule/search.json?q={encoded}&limit=1"

    try:
        data = _http_get_json(url)
    except Exception as ex:
        raise RuntimeError(f"ChEMBL lookup failed for {q!r}: {ex}")

    mols = data.get("molecules", [])
    if not mols:
        raise RuntimeError(f"No ChEMBL molecule found for {q!r}")

    m = mols[0]
    chembl_id = m.get("molecule_chembl_id", "")
    st = m.get("molecule_structures") or {}
    pr = m.get("molecule_properties") or {}
    return {
        "ok": True,
        "database": "ChEMBL (EMBL-EBI)",
        "chembl_id": chembl_id,
        "pref_name": m.get("pref_name", ""),
        "max_phase": m.get("max_phase"),
        "molecule_type": m.get("molecule_type", ""),
        "molecular_formula": pr.get("full_molformula", ""),
        "molecular_weight": pr.get("full_mwt"),
        "smiles": st.get("canonical_smiles", ""),
        "inchi": st.get("standard_inchi", ""),
        "inchikey": st.get("standard_inchi_key", ""),
        "alogp": pr.get("alogp"),
        "psa": pr.get("psa"),
        "hbond_donors": pr.get("hbd"),
        "hbond_acceptors": pr.get("hba"),
        "lipinski_violations": pr.get("num_ro5_violations"),
        "url": f"https://www.ebi.ac.uk/chembl/compound_report_card/{chembl_id}/" if chembl_id else "",
    }
