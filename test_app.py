import base64
import io
import tempfile
import unittest
from pathlib import Path
from docx import Document
from app import generate


class Tests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.p = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def doc(self, rows, token='{{name}}', document=None):
        d = document if document is not None else Document()
        if document is None:
            d.add_paragraph(token).runs[0].bold = True
            d.add_table(1, 1).cell(0, 0).text = '{{id}}'
        d.save(self.p / 't.docx')
        (self.p / 'data.csv').write_text('id,name\n' + rows, encoding='utf-8')
        return self.p / 't.docx', self.p / 'data.csv', self.p / 'out'

    def test_docs(self):
        paths = generate(*self.doc('a,Тест\nb,Проверка\n'))
        self.assertEqual(len(paths), 2)
        d = Document(paths[0])
        self.assertEqual(d.paragraphs[0].text, 'Тест')
        self.assertTrue(d.paragraphs[0].runs[0].bold)
        self.assertEqual(d.tables[0].cell(0, 0).text, 'a')

    def test_doc_duplicate(self):
        for rows in ('a,1\na,2\n', 'a,1\nA,2\n', 'CON,1\n'):
            with self.assertRaises(ValueError):
                generate(*self.doc(rows))

    def test_doc_missing(self):
        with self.assertRaises(ValueError):
            generate(*self.doc('a,1\n', '{{absent}}'))
        self.assertEqual(list((self.p / 'out').iterdir()), [])

    def test_doc_existing(self):
        args = self.doc('a,1\n')
        generate(*args)
        with self.assertRaises(FileExistsError):
            generate(*args)

    def test_split_repeated_marker_and_image(self):
        d = Document()
        p = d.add_paragraph()
        run = p.add_run('Logo {{name}} / ')
        run.bold = True
        image = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a0e8AAAAASUVORK5CYII=')
        run.add_picture(io.BytesIO(image))
        p.add_run('{{na')
        p.add_run('me}}!')
        out = Document(generate(*self.doc('a,Тест\n', document=d))[0])
        self.assertEqual(out.paragraphs[0].text, 'Logo Тест / Тест!')
        self.assertEqual(len(out.inline_shapes), 1)
        self.assertTrue(out.paragraphs[0].runs[0].bold)

    def test_header_footer_and_nested_table(self):
        d = Document()
        d.sections[0].header.paragraphs[0].text = '{{name}}'
        d.sections[0].footer.paragraphs[0].text = '{{id}}'
        table = d.add_table(1, 1).cell(0, 0).add_table(1, 1)
        table.cell(0, 0).text = '{{name}}'
        out = Document(generate(*self.doc('a,Тест\n', document=d))[0])
        self.assertEqual(out.sections[0].header.paragraphs[0].text, 'Тест')
        self.assertEqual(out.sections[0].footer.paragraphs[0].text, 'a')
        self.assertEqual(out.tables[0].cell(0, 0).tables[0].cell(0, 0).text, 'Тест')

    def test_malformed_csv(self):
        for rows in ('', 'a\n', 'a,1,extra\n'):
            with self.assertRaises(ValueError):
                generate(*self.doc(rows))

    def test_marker_crossing_break_rejected(self):
        d = Document()
        p = d.add_paragraph()
        p.add_run('{{na').add_break()
        p.add_run('me}}')
        with self.assertRaises(ValueError):
            generate(*self.doc('a,Тест\n', document=d))
        self.assertEqual(list((self.p / 'out').iterdir()), [])

    def test_inserted_tokens_are_literal(self):
        out = Document(generate(*self.doc('a,{{id}}\n'))[0])
        self.assertEqual(out.paragraphs[0].text, '{{id}}')


if __name__ == '__main__':
    unittest.main()
