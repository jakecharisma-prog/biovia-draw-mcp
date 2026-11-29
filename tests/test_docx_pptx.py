"""Cross-platform unit tests for DOCX report builder, DOCX OLE injector, and PPTX OLE builder."""

import os
import sys
import tempfile
import unittest
import zipfile

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src")))

from biovia_draw_mcp.docx_builder import build_drug_report_docx, insert_ole_into_existing_docx
from biovia_draw_mcp.pptx_builder import build_pptx_with_ole

DUMMY_PNG = b"\x89PNG\r\n\x1a\n" + b"\x00" * 32
DUMMY_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64


class TestOfficeBuilders(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="biovia_test_office_")
        self.png_path = os.path.join(self.tmp, "mol.png")
        self.ole_path = os.path.join(self.tmp, "mol.bin")
        with open(self.png_path, "wb") as f:
            f.write(DUMMY_PNG)
        with open(self.ole_path, "wb") as f:
            f.write(DUMMY_OLE)
        self.asset = {
            "png_path": self.png_path,
            "ole_bin_path": self.ole_path,
            "width_px": 200,
            "height_px": 150,
            "prog_id": "MDLDrawOLE.MDLDrawObject.1",
        }

    def tearDown(self):
        import shutil
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_build_drug_report_docx_and_ole_structure(self):
        out_docx = os.path.join(self.tmp, "report.docx")
        res = build_drug_report_docx(
            output_docx_path=out_docx,
            compounds=[
                {
                    "number": 1,
                    "name": "Aspirin",
                    "formula": "C9H8O4",
                    "properties": {"iupac_name": "2-acetoxybenzoic acid", "molar_mass": "180.16 g/mol"},
                    "application": "NSAID",
                    "source_url": "https://pubchem.ncbi.nlm.nih.gov/compound/2244",
                }
            ],
            ole_assets=[self.asset],
            title="Test Report",
            assignment_text="Find compounds",
            search_prompt="Search prompt",
        )
        self.assertEqual(res["embedded_ole_objects"], 1)
        with zipfile.ZipFile(out_docx, "r") as z:
            names = set(z.namelist())
            self.assertIn("word/embeddings/oleObject1.bin", names)
            self.assertIn("word/media/image1.png", names)
            doc_xml = z.read("word/document.xml").decode("utf-8")
            self.assertIn('ProgID="MDLDrawOLE.MDLDrawObject.1"', doc_xml)
            self.assertIn('<w:vertAlign w:val="subscript"/>', doc_xml)
            self.assertIn("<w:keepNext/>", doc_xml)

    def test_insert_ole_into_existing_docx_all_modes(self):
        base_docx = os.path.join(self.tmp, "template.docx")
        out_docx = os.path.join(self.tmp, "injected.docx")
        # Create a minimal existing DOCX with a placeholder split across runs + a 2x2 table
        with zipfile.ZipFile(base_docx, "w") as z:
            z.writestr(
                "[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                "</Types>",
            )
            z.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
                "</Relationships>",
            )
            z.writestr(
                "word/document.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
                "<w:p><w:r><w:t>Before {{biovia:</w:t></w:r><w:r><w:t>aspirin}} After</w:t></w:r></w:p>"
                "<w:tbl><w:tr><w:tc><w:p><w:r><w:t>H1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>H2</w:t></w:r></w:p></w:tc></w:tr>"
                "<w:tr><w:tc><w:p><w:r><w:t>Row1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>EMPTY</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
                "<w:sectPr/></w:body></w:document>",
            )

        res = insert_ole_into_existing_docx(
            base_docx,
            out_docx,
            [
                {**self.asset, "mode": "placeholder", "placeholder": "{{biovia:aspirin}}"},
                {**self.asset, "mode": "table_cell", "table_index": 1, "row_index": 2, "col_index": 2},
                {**self.asset, "mode": "append", "caption": "Figure 1. Aspirin"},
            ],
        )
        self.assertEqual(res["inserted_count"], 3)
        with zipfile.ZipFile(out_docx, "r") as z:
            names = set(z.namelist())
            self.assertIn("word/embeddings/biovia_ole_1.bin", names)
            self.assertIn("word/embeddings/biovia_ole_2.bin", names)
            self.assertIn("word/embeddings/biovia_ole_3.bin", names)
            doc_xml = z.read("word/document.xml").decode("utf-8")
            self.assertNotIn("{{biovia:aspirin}}", doc_xml)
            self.assertIn("Figure 1. Aspirin", doc_xml)
            self.assertEqual(doc_xml.count("MDLDrawOLE.MDLDrawObject.1"), 3)

    def test_build_pptx_with_ole(self):
        out_pptx = os.path.join(self.tmp, "deck.pptx")
        res = build_pptx_with_ole(
            out_pptx,
            [
                {"title": "Aspirin", "subtitle": "C9H8O4", "bullets": ["NSAID", "MW 180.16"]},
                {"title": "Reaction Scheme"},
            ],
            [self.asset, self.asset],
        )
        self.assertEqual(res["slides_count"], 2)
        self.assertEqual(res["embedded_ole_objects"], 2)
        with zipfile.ZipFile(out_pptx, "r") as z:
            names = set(z.namelist())
            self.assertIn("ppt/slides/slide1.xml", names)
            self.assertIn("ppt/slides/slide2.xml", names)
            self.assertIn("ppt/embeddings/oleObject1.bin", names)
            self.assertIn("ppt/embeddings/oleObject2.bin", names)
            s1 = z.read("ppt/slides/slide1.xml").decode("utf-8")
            self.assertIn('progId="MDLDrawOLE.MDLDrawObject.1"', s1)

    def test_linux_macos_image_fallback_mode_docx_and_pptx(self):
        """Verify DOCX & PPTX builders cleanly fall back to inline images when ole_bin_path is None (Linux/macOS)."""
        img_only_asset = {
            "png_path": self.png_path,
            "ole_bin_path": None,
            "width_px": 200,
            "height_px": 150,
            "prog_id": None,
        }
        out_docx = os.path.join(self.tmp, "report_linux.docx")
        res_d = build_drug_report_docx(
            output_docx_path=out_docx,
            compounds=[
                {
                    "number": 1,
                    "name": "Aspirin",
                    "formula": "C9H8O4",
                    "properties": {"iupac_name": "2-acetoxybenzoic acid"},
                    "application": "NSAID",
                    "source_url": "https://pubchem.ncbi.nlm.nih.gov/compound/2244",
                }
            ],
            ole_assets=[img_only_asset],
        )
        self.assertEqual(res_d["embedded_ole_objects"], 0)
        self.assertEqual(res_d["embedding_mode"], "image")
        with zipfile.ZipFile(out_docx, "r") as z:
            names = set(z.namelist())
            self.assertIn("word/media/image1.png", names)
            self.assertNotIn("word/embeddings/oleObject1.bin", names)
            doc_xml = z.read("word/document.xml").decode("utf-8")
            self.assertIn("<w:pict>", doc_xml)
            self.assertNotIn("OLEObject", doc_xml)

        out_pptx = os.path.join(self.tmp, "deck_linux.pptx")
        res_p = build_pptx_with_ole(out_pptx, [{"title": "Aspirin", "bullets": ["NSAID"]}], [img_only_asset])
        self.assertEqual(res_p["embedded_ole_objects"], 0)
        self.assertEqual(res_p["embedding_mode"], "image")
        with zipfile.ZipFile(out_pptx, "r") as z:
            names = set(z.namelist())
            self.assertIn("ppt/media/image1.png", names)
            self.assertNotIn("ppt/embeddings/oleObject1.bin", names)
            s1 = z.read("ppt/slides/slide1.xml").decode("utf-8")
            self.assertIn("<p:pic>", s1)
            self.assertNotIn("<p:oleObj", s1)


if __name__ == "__main__":
    unittest.main()
