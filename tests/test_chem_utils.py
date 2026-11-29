"""Cross-platform unit tests for chem_utils (no BIOVIA Draw required)."""

import os
import sys
import unittest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src")))

from biovia_draw_mcp.chem_utils import (
    analyze_molfile,
    format_hill_formula,
    parse_sdf,
    peptide_to_smiles,
    validate_non_wikipedia_url,
    write_sdf,
)

ETHANOL_V2000 = """Ethanol
  Test      2D

  3  2  0  0  0  0  0  0  0  0999 V2000
    0.0000    0.0000    0.0000 C   0  0  0  0  0  0  0  0  0  0  0  0
    1.2990    0.7500    0.0000 C   0  0  0  0  0  0  0  0  0  0  0  0
    2.5981    0.0000    0.0000 O   0  0  0  0  0  0  0  0  0  0  0  0
  1  2  1  0  0  0  0
  2  3  1  0  0  0  0
M  END
"""

ETHANOL_V3000 = """Ethanol
  Test      2D

  0  0  0     0  0            999 V3000
M  V30 BEGIN CTAB
M  V30 COUNTS 3 2 0 0 0
M  V30 BEGIN ATOM
M  V30 1 C 0.0 0.0 0.0 0
M  V30 2 C 1.3 0.7 0.0 0
M  V30 3 O 2.6 0.0 0.0 0
M  V30 END ATOM
M  V30 BEGIN BOND
M  V30 1 1 1 2
M  V30 2 1 2 3
M  V30 END BOND
M  V30 END CTAB
M  END
"""


class TestChemUtils(unittest.TestCase):
    def test_analyze_v2000_ethanol(self):
        m = analyze_molfile(ETHANOL_V2000)
        self.assertEqual(m["atom_count"], 3)
        self.assertEqual(m["bond_count"], 2)
        self.assertEqual(m["molecular_formula"], "C2H6O")
        self.assertAlmostEqual(m["molecular_weight"], 46.069, places=2)

    def test_analyze_v3000_ethanol(self):
        m = analyze_molfile(ETHANOL_V3000)
        self.assertEqual(m["atom_count"], 3)
        self.assertEqual(m["bond_count"], 2)
        self.assertEqual(m["molecular_formula"], "C2H6O")
        self.assertAlmostEqual(m["molecular_weight"], 46.069, places=2)

    def test_hill_formula_no_carbon(self):
        from collections import Counter
        self.assertEqual(format_hill_formula(Counter({"O": 4, "S": 1, "H": 2})), "H2O4S")

    def test_sdf_roundtrip(self):
        blank_title_mol = "\n" + "\n".join(ETHANOL_V2000.splitlines()[1:]) + "\n"
        sdf_text = write_sdf([
            {"molfile": ETHANOL_V2000, "properties": {"Name": "Ethanol", "CAS": "64-17-5"}},
            {"molfile": blank_title_mol, "properties": {"Name": "Ethanol-BlankTitle"}},
        ])
        recs = parse_sdf(sdf_text)
        self.assertEqual(len(recs), 2)
        self.assertEqual(recs[0]["properties"]["CAS"], "64-17-5")
        self.assertEqual(recs[0]["molecular_formula"], "C2H6O")
        self.assertEqual(recs[1]["properties"]["Name"], "Ethanol-BlankTitle")
        self.assertEqual(recs[1]["molecular_formula"], "C2H6O")

    def test_wikipedia_guard(self):
        validate_non_wikipedia_url("https://pubchem.ncbi.nlm.nih.gov/compound/2244")
        validate_non_wikipedia_url("https://bz.medvestnik.ru/classify/mnn/test.html")
        with self.assertRaises(ValueError):
            validate_non_wikipedia_url("https://en.wikipedia.org/wiki/Aspirin")
        with self.assertRaises(ValueError):
            validate_non_wikipedia_url("https://ru.wikipedia.org/wiki/Аспирин")

    def test_peptide_to_smiles(self):
        s1 = peptide_to_smiles("PEPTIDE1{A.G.C.K}$$$$")
        s2 = peptide_to_smiles("AGCK")
        s3 = peptide_to_smiles("Ala-Gly-Cys-Lys")
        self.assertEqual(s1, s2)
        self.assertEqual(s2, s3)
        self.assertTrue(s1.endswith("C(=O)O"))
        # Two aromatic rings should have distinct ring indices (1 and 2)
        ff = peptide_to_smiles("FF")
        self.assertIn("c1ccccc1", ff)
        self.assertIn("c2ccccc2", ff)


if __name__ == "__main__":
    unittest.main()
