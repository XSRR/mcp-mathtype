"""Offline checks. Run from project with PYTHONPATH=src and TEMP on the test drive."""
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from mcp_mathtype import marker_insert as mt, server_jsonl


class MarkerTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.src = Path(tmp.name)/'input.docx'
        self.out = self.src.with_name('output.docx')
        self.doc('<w:t>[[EQ</w:t><w:t>_001]]</w:t>')

    def doc(self, content):
        with ZipFile(self.src,'w') as z:
            z.writestr('word/document.xml', '<w:document xmlns:w="'+mt.W[1:-1]+'">'
                       '<w:body><w:p><w:r>'+content+'</w:r></w:p></w:body></w:document>')

    def call(self, marker='[[EQ_001]]', out=None):
        return mt.insert(self.src, out or self.out, marker,'x^2')

    def test_tools(self):
        response = server_jsonl._process_line(json.dumps(dict(method='tools/list',id=5)))
        names = [t['name'] for t in response['result']['tools']]
        self.assertIn(mt.TOOL['name'],names)
        self.assertIn('mathtype_batch_replace_placeholders_in_docx',names)

    def test_split_and_excluded(self):
        mt.check_marker(self.src,'[[EQ_001]]')
        self.doc('<w:t>abc</w:t><w:txbxContent><w:t>abc</w:t></w:txbxContent>')
        mt.check_marker(self.src,'abc')

    def test_ambiguous_and_missing(self):
        self.doc('<w:t>aaa</w:t>')
        with patch.object(mt,'interact') as gui:
            for s in ['aa','b','a']:
                self.assertEqual(self.call(s)['failed_stage'],'marker_count')
            gui.assert_not_called()
        self.assertFalse(self.out.exists())

    def test_same_and_existing(self):
        self.assertEqual(self.call(out=self.src)['failed_stage'],'validate')
        self.out.write_bytes(b'keep')
        self.assertFalse(self.call()['success'])
        self.assertEqual(self.out.read_bytes(),b'keep')

    def test_fail_closed(self):
        before = self.src.read_bytes()
        def fail(path,marker,latex,state):
            path.write_bytes(b'incomplete')
            raise ValueError('reopen failed')
        with patch.object(mt,'interact',fail):
            self.assertFalse(self.call()['success'])
        self.assertFalse(self.out.exists())
        self.assertEqual(self.src.read_bytes(),before)

    def test_publication_race(self):
        def conflict(*args):
            self.out.write_bytes(b'other writer')
            return {}
        with patch.object(mt,'interact',conflict), patch.object(mt,'check_saved_package',return_value='ok'):
            self.assertFalse(self.call()['success'])
        self.assertEqual(self.out.read_bytes(),b'other writer')

    def test_existing_object_elsewhere_is_not_evidence(self):
        old = ('<w:object xmlns:o="urn:schemas-microsoft-com:office:office">'
               '<o:OLEObject Type="Embed" ProgID="Equation.DSMT4"/></w:object>')
        self.doc(old+'<w:t>Left[[EQ_001]]Right</w:t>')
        before = mt.check_marker(self.src,'[[EQ_001]]')
        for inserted in ('<w:drawing/>','','<w:object/>',old.replace('DSMT4','3')):
            self.doc(old+'<w:t>Left</w:t>'+inserted+'<w:t>Right</w:t>')
            with self.assertRaises(ValueError):
                mt.check_saved_package(self.src,before,'[[EQ_001]]')

    def test_lock_contention(self):
        import concurrent.futures
        def contender():
            with mt.clipboard_lock():
                return True
        with mt.clipboard_lock(), concurrent.futures.ThreadPoolExecutor(1) as pool:
            with self.assertRaisesRegex(RuntimeError,'busy'):
                pool.submit(contender).result(timeout=6)

    def test_formula(self):
        mt.check_conversion('x^2','<mrow><msup><mi>x</mi><mn>2</mn></msup></mrow>')
        for src,xml in [('x^2','<mi>x2</mi>'),('x','<mi>y</mi>'),
                        (r'x\\y','<mi>xy</mi>')]:
            with self.assertRaises(ValueError):
                mt.check_conversion(src,xml)


if __name__ == '__main__':
    unittest.main()
