"""Pure-Python cheminformatics utilities: Molfile formula/MW, SDF parser/writer, URL guards."""

import re
from collections import Counter

# Standard IUPAC atomic weights (2021 abridged standard atomic weights)
ATOMIC_WEIGHTS = {
    "H": 1.008, "He": 4.0026, "Li": 6.94, "Be": 9.0122, "B": 10.81, "C": 12.011,
    "N": 14.007, "O": 15.999, "F": 18.998, "Ne": 20.180, "Na": 22.990, "Mg": 24.305,
    "Al": 26.982, "Si": 28.085, "P": 30.974, "S": 32.06, "Cl": 35.45, "Ar": 39.948,
    "K": 39.098, "Ca": 40.078, "Ti": 47.867, "Cr": 51.996, "Mn": 54.938, "Fe": 55.845,
    "Co": 58.933, "Ni": 58.693, "Cu": 63.546, "Zn": 65.38, "Ga": 69.723, "Ge": 72.630,
    "As": 74.922, "Se": 78.971, "Br": 79.904, "Kr": 83.798, "Rb": 85.468, "Sr": 87.62,
    "Mo": 95.95, "Ru": 101.07, "Rh": 102.91, "Pd": 106.42, "Ag": 107.87, "Cd": 112.41,
    "In": 114.82, "Sn": 118.71, "Sb": 121.76, "Te": 127.60, "I": 126.90, "Xe": 131.29,
    "Cs": 132.91, "Ba": 137.33, "La": 138.91, "Gd": 157.25, "Pt": 195.08, "Au": 196.97,
    "Hg": 200.59, "Tl": 204.38, "Pb": 207.2, "Bi": 208.98, "D": 2.014, "T": 3.016,
}

# Standard neutral valences for implicit hydrogen estimation
DEFAULT_VALENCES = {
    "B": (3,),
    "C": (4,),
    "N": (3,),
    "O": (2,),
    "F": (1,),
    "Si": (4,),
    "P": (3, 5),
    "S": (2, 4, 6),
    "Cl": (1,),
    "Br": (1,),
    "I": (1,),
}

# V2000 charge code mapping in atom block columns 36-39
V2000_CHARGE_MAP = {0: 0, 1: 3, 2: 2, 3: 1, 4: 0, 5: -1, 6: -2, 7: -3}


def validate_non_wikipedia_url(url: str) -> None:
    """Raise ValueError if URL points to Wikipedia/Wikimedia."""
    low = (url or "").strip().lower()
    if not low:
        return
    for domain in ("wikipedia.org", "wikimedia.org", "wiktionary.org"):
        if domain in low:
            raise ValueError(
                f"Wikipedia/Wikimedia links are forbidden when allow_wikipedia=false: {url}"
            )


def _implicit_hydrogens(symbol: str, bond_order_sum: float, charge: int) -> int:
    vals = DEFAULT_VALENCES.get(symbol)
    if not vals:
        return 0
    # Adjust effective valence for formal charge on common organic atoms
    eff_vals = []
    for v in vals:
        if symbol == "C":
            eff = v - abs(charge)
        elif symbol in ("N", "P"):
            eff = v + charge
        elif symbol in ("O", "S"):
            eff = v + charge
        elif symbol == "B":
            eff = v - charge
        else:
            eff = v + charge
        eff_vals.append(max(0, eff))

    bo = int(round(bond_order_sum))
    for ev in sorted(eff_vals):
        if ev >= bo:
            return ev - bo
    return 0


def format_hill_formula(counts: Counter) -> str:
    """Format an element Counter in standard Hill notation (C, H, then alphabetical)."""
    parts = []
    if "C" in counts:
        c = counts["C"]
        parts.append("C" + (str(c) if c > 1 else ""))
        if "H" in counts:
            h = counts["H"]
            parts.append("H" + (str(h) if h > 1 else ""))
        for el in sorted(k for k in counts if k not in ("C", "H")):
            n = counts[el]
            if n > 0:
                parts.append(el + (str(n) if n > 1 else ""))
    else:
        for el in sorted(counts):
            n = counts[el]
            if n > 0:
                parts.append(el + (str(n) if n > 1 else ""))
    return "".join(parts)


def analyze_molfile(molfile: str) -> dict:
    """
    Parse an MDL V2000 or V3000 Molfile and return atom_count, bond_count,
    molecular_formula (Hill system, including implicit hydrogens), and molecular_weight.
    Returns empty metrics safely if input is an RXN or invalid.
    """
    if not molfile or "$RXN" in molfile:
        return {
            "atom_count": 0,
            "bond_count": 0,
            "molecular_formula": "",
            "molecular_weight": None,
        }

    lines = molfile.splitlines()
    if len(lines) < 4:
        return {"atom_count": 0, "bond_count": 0, "molecular_formula": "", "molecular_weight": None}

    if "V3000" in lines[3]:
        return _analyze_v3000(lines)
    return _analyze_v2000(lines)


def _analyze_v2000(lines: list) -> dict:
    counts_line = lines[3]
    try:
        n_atoms = int(counts_line[0:3].strip())
        n_bonds = int(counts_line[3:6].strip())
    except Exception:
        return {"atom_count": 0, "bond_count": 0, "molecular_formula": "", "molecular_weight": None}

    if len(lines) < 4 + n_atoms + n_bonds:
        return {"atom_count": n_atoms, "bond_count": n_bonds, "molecular_formula": "", "molecular_weight": None}

    atoms = []
    charges = {}
    for idx in range(n_atoms):
        ln = lines[4 + idx]
        sym = ln[31:34].strip() if len(ln) >= 34 else ""
        chg_code = 0
        if len(ln) >= 39 and ln[36:39].strip().isdigit():
            chg_code = int(ln[36:39].strip())
        atoms.append(sym)
        charges[idx + 1] = V2000_CHARGE_MAP.get(chg_code, 0)

    bond_sums = Counter()
    for idx in range(n_bonds):
        ln = lines[4 + n_atoms + idx]
        try:
            a1 = int(ln[0:3].strip())
            a2 = int(ln[3:6].strip())
            btype = int(ln[6:9].strip())
        except Exception:
            continue
        order = 1.5 if btype == 4 else float(min(btype, 3))
        bond_sums[a1] += order
        bond_sums[a2] += order

    # Parse M  CHG lines (override atom block charges per MDL CTfile spec)
    m_chg_present = False
    for ln in lines[4 + n_atoms + n_bonds:]:
        if ln.startswith("M  CHG"):
            if not m_chg_present:
                charges = {i + 1: 0 for i in range(n_atoms)}
                m_chg_present = True
            parts = ln[6:].split()
            try:
                cnt = int(parts[0])
                for k in range(cnt):
                    a_idx = int(parts[1 + 2 * k])
                    chg = int(parts[2 + 2 * k])
                    charges[a_idx] = chg
            except Exception:
                pass
        elif ln.startswith("M  END"):
            break

    return _summarize_atoms(atoms, bond_sums, charges, n_bonds)


def _analyze_v3000(lines: list) -> dict:
    atoms = []
    charges = {}
    bond_sums = Counter()
    n_bonds = 0
    in_atom = False
    in_bond = False
    for ln in lines:
        s = ln.strip()
        if s == "M  V30 BEGIN ATOM":
            in_atom = True
            continue
        if s == "M  V30 END ATOM":
            in_atom = False
            continue
        if s == "M  V30 BEGIN BOND":
            in_bond = True
            continue
        if s == "M  V30 END BOND":
            in_bond = False
            continue
        if in_atom and s.startswith("M  V30"):
            parts = s.split()
            if len(parts) >= 4:
                a_idx = int(parts[2])
                sym = parts[3]
                while len(atoms) < a_idx:
                    atoms.append("")
                atoms[a_idx - 1] = sym
                chg = 0
                for tok in parts[4:]:
                    if tok.startswith("CHG="):
                        try:
                            chg = int(tok.split("=", 1)[1])
                        except Exception:
                            pass
                charges[a_idx] = chg
        elif in_bond and s.startswith("M  V30"):
            parts = s.split()
            if len(parts) >= 6:
                btype = int(parts[3])
                a1 = int(parts[4])
                a2 = int(parts[5])
                order = 1.5 if btype == 4 else float(min(btype, 3))
                bond_sums[a1] += order
                bond_sums[a2] += order
                n_bonds += 1

    return _summarize_atoms(atoms, bond_sums, charges, n_bonds)


def _summarize_atoms(atoms: list, bond_sums: Counter, charges: dict, n_bonds: int) -> dict:
    counts = Counter()
    total_h = 0
    for i, sym in enumerate(atoms, start=1):
        if not sym:
            continue
        counts[sym] += 1
        if sym != "H":
            total_h += _implicit_hydrogens(sym, bond_sums.get(i, 0.0), charges.get(i, 0))
    if total_h > 0:
        counts["H"] += total_h

    formula = format_hill_formula(counts)
    mw = 0.0
    unknown = False
    for el, cnt in counts.items():
        w = ATOMIC_WEIGHTS.get(el)
        if w is None:
            unknown = True
        else:
            mw += w * cnt

    return {
        "atom_count": len(atoms),
        "bond_count": n_bonds,
        "molecular_formula": formula,
        "molecular_weight": None if unknown or not atoms else round(mw, 3),
    }


def parse_sdf(sdf_text: str) -> list:
    """
    Parse an MDL SDF string into a list of records:
    [{"index": 1, "title": "...", "molfile": "...", "properties": {tag: value}}, ...]
    """
    records = []
    raw_blocks = re.split(r"(?m)^\$\$\$\$[ \t]*(?:\r?\n|$)", sdf_text)
    idx = 0
    for block in raw_blocks:
        if not block.strip():
            continue
        idx += 1
        lines = block.splitlines()
        title = lines[0].strip() if lines else f"record_{idx}"
        m_end_pos = -1
        for i, ln in enumerate(lines):
            if ln.strip() == "M  END":
                m_end_pos = i
                break
        if m_end_pos == -1:
            molfile = "\n".join(lines)
            prop_lines = []
        else:
            molfile = "\n".join(lines[: m_end_pos + 1]) + "\n"
            prop_lines = lines[m_end_pos + 1:]

        props = {}
        cur_tag = None
        cur_vals = []
        for ln in prop_lines:
            m = re.match(r"^>\s*<([^>]+)>", ln.strip())
            if m:
                if cur_tag is not None:
                    props[cur_tag] = "\n".join(cur_vals).strip()
                cur_tag = m.group(1).strip()
                cur_vals = []
            elif cur_tag is not None:
                if ln.strip() == "" and cur_vals:
                    props[cur_tag] = "\n".join(cur_vals).strip()
                    cur_tag = None
                    cur_vals = []
                else:
                    cur_vals.append(ln)
        if cur_tag is not None:
            props[cur_tag] = "\n".join(cur_vals).strip()

        metrics = analyze_molfile(molfile)
        records.append({
            "index": idx,
            "title": title,
            "molfile": molfile,
            "properties": props,
            "molecular_formula": metrics["molecular_formula"],
            "molecular_weight": metrics["molecular_weight"],
            "atom_count": metrics["atom_count"],
            "bond_count": metrics["bond_count"],
        })
    return records


def write_sdf(records: list) -> str:
    """Serialize a list of {'molfile': str, 'properties': dict} into an MDL SDF string."""
    chunks = []
    for rec in records:
        mol = (rec.get("molfile") or "").rstrip("\r\n")
        if not mol:
            continue
        if "M  END" not in mol:
            mol += "\nM  END"
        part = [mol]
        props = rec.get("properties") or {}
        for k, v in props.items():
            if v is None:
                continue
            part.append(f">  <{k}>")
            part.append(str(v))
            part.append("")
        part.append("$$$$")
        chunks.append("\n".join(part))
    return "\n".join(chunks) + ("\n" if chunks else "")


# Standard 20 L-amino acid residue SMILES fragments (N-terminus to C=O, ready to chain + 'O' at C-terminus)
AA_RESIDUE_SMILES = {
    "G": "NCC(=O)",
    "A": "N[C@@H](C)C(=O)",
    "V": "N[C@@H](C(C)C)C(=O)",
    "L": "N[C@@H](CC(C)C)C(=O)",
    "I": "N[C@@H]([C@@H](C)CC)C(=O)",
    "M": "N[C@@H](CCSC)C(=O)",
    "F": "N[C@@H](Cc1ccccc1)C(=O)",
    "W": "N[C@@H](Cc1c[nH]c2ccccc12)C(=O)",
    "P": "N1CCC[C@H]1C(=O)",
    "S": "N[C@@H](CO)C(=O)",
    "T": "N[C@@H]([C@H](O)C)C(=O)",
    "C": "N[C@@H](CS)C(=O)",
    "Y": "N[C@@H](Cc1ccc(O)cc1)C(=O)",
    "N": "N[C@@H](CC(=O)N)C(=O)",
    "Q": "N[C@@H](CCC(=O)N)C(=O)",
    "D": "N[C@@H](CC(=O)O)C(=O)",
    "E": "N[C@@H](CCC(=O)O)C(=O)",
    "K": "N[C@@H](CCCCN)C(=O)",
    "R": "N[C@@H](CCCNC(=N)N)C(=O)",
    "H": "N[C@@H](Cc1c[nH]cn1)C(=O)",
}

AA_THREE_TO_ONE = {
    "GLY": "G", "ALA": "A", "VAL": "V", "LEU": "L", "ILE": "I",
    "MET": "M", "PHE": "F", "TRP": "W", "PRO": "P", "SER": "S",
    "THR": "T", "CYS": "C", "TYR": "Y", "ASN": "N", "GLN": "Q",
    "ASP": "D", "GLU": "E", "LYS": "K", "ARG": "R", "HIS": "H",
}


def peptide_to_smiles(spec: str) -> str:
    """
    Convert a standard L-peptide in HELM ('PEPTIDE1{A.G.C.K}$$$$'),
    1-letter ('AGCK'), or 3-letter ('Ala-Gly-Cys-Lys') notation into valid stereochemical SMILES.
    Ring closure indices are automatically offset per residue so aromatic/proline rings never collide.
    """
    s = (spec or "").strip()
    if not s:
        raise ValueError("Empty peptide specification")

    m = re.match(r"^PEPTIDE\d+\{([^}]+)\}", s, re.IGNORECASE)
    if m:
        tokens = [t.strip().strip("[]") for t in m.group(1).split(".") if t.strip()]
    elif "-" in s:
        tokens = [t.strip() for t in s.split("-") if t.strip()]
    else:
        tokens = list(re.sub(r"\s+", "", s))

    one_letters = []
    for tok in tokens:
        up = tok.upper()
        if up in AA_RESIDUE_SMILES:
            one_letters.append(up)
        elif up in AA_THREE_TO_ONE:
            one_letters.append(AA_THREE_TO_ONE[up])
        else:
            raise ValueError(f"Unsupported amino acid monomer for local peptide builder: {tok!r}")

    if not one_letters:
        raise ValueError("No amino acid residues found")

    # Offset ring numbers per residue to avoid digit collisions (e.g., two Phe or Pro residues)
    ring_offset = 0
    parts = []
    for code in one_letters:
        frag = AA_RESIDUE_SMILES[code]
        digits = sorted({int(d) for d in re.findall(r"\d", frag)})
        if digits:
            mapping = {}
            for d in digits:
                ring_offset += 1
                mapping[str(d)] = str(ring_offset) if ring_offset < 10 else f"%{ring_offset}"
            frag = re.sub(r"\d", lambda m: mapping[m.group(0)], frag)
        parts.append(frag)

    return "".join(parts) + "O"

