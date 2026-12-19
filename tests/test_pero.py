from pathlib import Path
import tempfile, unittest, zipfile, sys
import fitz
sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from pero import Options, PeroError, convert, rewrite_docx, parse_xml, NS, wrapped, find_office

class PeroTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.p=Path(self.temp.name)

    def test_txt_printable_and_searchable(self):
        src=self.p/'in.txt';out=self.p/'test.pdf'
        src.write_text('Рукописный конспект\nБуквы: ё, й, ъ.\nЧисла: 17 и 250.',encoding='utf-8')
        stat=convert(src,out,Options(paper='A5',heading='Проверочная шапка',style='notes'))
        with fitz.open(out) as d:
            self.assertEqual(len(d),stat['pages'])
            self.assertAlmostEqual(d[0].rect.width,419.528,places=1)
            t=d[0].get_text()
            self.assertIn('Рукописный конспект',t)
            self.assertIn('Проверочная шапка',t)
            self.assertGreater(len(d[0].get_drawings()),1)

    def doc(self, suffix='', addon='', rels=''):
        p=self.p/f'tiny{suffix}.docx'
        with zipfile.ZipFile(p,'w') as z:
            z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
            z.writestr('_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
            if rels:z.writestr('word/_rels/document.xml.rels',rels)
            z.writestr('word/document.xml','''<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>
            <w:p><w:r><w:t>ФИО __________________ Группа _____</w:t></w:r></w:p>
            <w:p><w:r><w:t>Проверка формулы</w:t></w:r><m:oMath><m:f><m:num><m:r><m:t>x</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></w:p>
            <w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Строка таблицы</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'''+addon+'<w:sectPr/></w:body></w:document>')
        return p

    def test_variation_keeps_exact_word_text(self):
        src=self.doc()
        out=self.p/'varied.docx'
        rewrite_docx(src,out,Options(style='cursive',variation=1))
        with zipfile.ZipFile(out) as b:
            r=parse_xml(b.read('word/document.xml'))
        parts=r.xpath('//w:p[2]/w:r/w:t/text()',namespaces=NS)
        self.assertEqual(''.join(parts),'Проверка формулы')
        self.assertGreater(len(parts),1)
        self.assertTrue(r.xpath('//w:r[w:t]/w:rPr/w:rFonts[@w:ascii="Pecita"]',namespaces=NS))

    def test_cursive_pdf_has_visible_and_logical_text(self):
        out=self.p/'joined.pdf'
        src=self.p/'example.txt';src.write_text('Рукописный конспект',encoding='utf-8')
        convert(src,out,Options(style='cursive'))
        with fitz.open(out) as d:
            text=d[0].get_text(flags=fitz.TEXTFLAGS_TEXT|fitz.TEXT_INHIBIT_SPACES)
            self.assertIn('Рукописный конспект',text)
            self.assertTrue(any('Pecita' in f[3] for f in d[0].get_fonts()))

    def test_omml_tables_and_heading(self):
        src=self.doc(); out=self.p/'styled.docx'
        rep=rewrite_docx(src,out,Options(heading='Пример оформления'))
        self.assertEqual((rep['equations'],rep['tables']),(1,1))
        with zipfile.ZipFile(out) as b:
            r=parse_xml(b.read('word/document.xml'))
        self.assertEqual(r.xpath('count(//m:oMath/m:f)',namespaces=NS),1)
        texts=r.xpath('//w:t/text()',namespaces=NS)
        self.assertIn('Пример оформления',''.join(texts))
        self.assertIn('Строка таблицы',''.join(texts))
        self.assertEqual(set(r.xpath("//w:r[w:t]/w:rPr/w:b/@w:val",namespaces=NS)),{"0"})
        self.assertEqual(set(r.xpath("//w:r[w:t]/w:rPr/w:color/@w:val",namespaces=NS)),{"194D96"})
        self.assertNotIn('ФИО __________________ Группа _____',texts)

    def test_docx_end_to_end_when_office_installed(self):
        try:find_office()
        except PeroError:self.skipTest('LibreOffice unavailable')
        out=self.p/'out.pdf'
        data=convert(self.doc(),out,Options(heading='Конспект для примера'))
        self.assertEqual(data['tables'],1)
        with fitz.open(out) as d:
            self.assertEqual(len(d),1)
            self.assertIn('Конспект для примера',d[0].get_text())
            self.assertTrue(any('Pecita' in f[3] for f in d[0].get_fonts()))

    def test_rejects_external_linked_media(self):
        p=self.doc(rels='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://invalid.example/a.png" TargetMode="External"/></Relationships>')
        with self.assertRaises(PeroError):
            rewrite_docx(p,self.p/'out.docx',Options())

    def test_no_lost_long_word(self):
        s='а'*78
        parts=list(wrapped(s,len,11))
        self.assertEqual(''.join(parts),s)
        self.assertTrue(all(len(p)<=11 for p in parts))

if __name__=='__main__':unittest.main()
