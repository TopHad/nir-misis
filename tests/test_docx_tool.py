import sys
import tempfile
import unittest
from pathlib import Path
from docx import Document
from docx.shared import Mm
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
import docx_tool as tool

class TestDocxTool(unittest.TestCase):
    def test_all_kinds(self):
        for kind in ['nir1','nir2','nir3','nir4','vkr']:
            for size in [12,14]:
                with self.subTest(kind=kind,size=size):
                    d=tool.make_new(kind,size)
                    s=d.sections[0]
                    self.assertAlmostEqual(s.left_margin.mm,30,places=1)
                    self.assertTrue(s.different_first_page_header_footer)
                    self.assertIn('PAGE',s.footer._element.xml)
                    self.assertEqual(d.styles['Normal'].font.size.pt,size)
                    self.assertAlmostEqual(d.styles['Normal'].paragraph_format.first_line_indent.mm,12.5 if size==14 else 11,places=1)
                    self.assertIn('TOC',d.element.xml)
                    self.assertFalse(any(x['code']=='page-size' for x in tool.audit(d,size)))
    def test_resume(self):
        d=tool.make_new('nir1',14)
        headings=[p.text for p in d.paragraphs if p.style.name=='Heading 2']
        self.assertEqual(len(headings),17)
    def test_audit(self):
        d=tool.make_new('nir1',14)
        d.sections[0].left_margin=Mm(10)
        issues=tool.audit(d,14)
        self.assertTrue(any(i['code']=='margin' and i['level']=='error' for i in issues))
        self.assertTrue(any(i['code']=='placeholder' for i in issues))
    def test_preserve_and_no_overwrite(self):
        with tempfile.TemporaryDirectory() as t:
            p=Path(t)/'a.docx'; d=Document(); d.add_paragraph('Тестовый текст'); tool.save_new(d,p)
            orig=p.read_bytes(); d2=Document(p); tool.configure_styles(d2,14)
            with self.assertRaises(ValueError): tool.save_new(d2,p)
            out=Path(t)/'b.docx'; tool.save_new(d2,out)
            self.assertEqual(orig,p.read_bytes()); self.assertEqual(Document(out).paragraphs[0].text,'Тестовый текст')
    def test_valid_input(self):
        with tempfile.TemporaryDirectory() as t:
            p=Path(t)/'a.docx'; tool.save_new(tool.make_new('vkr',14),p); tool.validate_docx(p)
            with self.assertRaises(ValueError): tool.validate_docx(Path(t)/'a.doc')

if __name__=='__main__': unittest.main()
