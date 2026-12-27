import base64
import csv
import io
import tempfile
import unittest
from contextlib import redirect_stderr
from pathlib import Path
from docx import Document
from app import generate, main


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

    def test_batch_from_example_template(self):
        template = Path(__file__).parent / 'examples' / 'template.docx'
        data = self.p / 'orders.csv'
        records = [(f'T-{i:03d}', '14.12.2026', f'Клиент {i}', f'Услуга {i}', str(i * 100))
                   for i in range(1, 101)]
        with data.open('w', encoding='utf-8-sig', newline='') as stream:
            writer = csv.writer(stream)
            writer.writerow(['id', 'date', 'client', 'service', 'amount'])
            writer.writerows(records)

        folder = self.p / 'acts'
        generate(template, data, folder)
        self.assertEqual(len(list(folder.glob('*.docx'))), len(records))
        for key, day, client, service, amount in records:
            with self.subTest(key=key):
                doc = Document(folder / f'{key}.docx')
                text = [p.text for p in doc.paragraphs]
                self.assertIn(f'Акт выполненных работ № {key}', text)
                self.assertIn(f'Дата: {day}', text)
                self.assertIn(f'Заказчик: {client}', text)
                self.assertIn(f'Итого к оплате: {amount} руб.', text)
                self.assertEqual([c.text for c in doc.tables[0].rows[1].cells], [service, amount])

    def test_last_name_conflict_leaves_folder_untouched(self):
        template, data, folder = self.doc('a,Анна\nb,Борис\nc,Вера\n')
        folder.mkdir()
        existing = folder / 'C.docx'
        existing.write_bytes(b'existing')
        with self.assertRaises(FileExistsError):
            generate(template, data, folder)
        self.assertEqual(list(folder.iterdir()), [existing])
        self.assertEqual(existing.read_bytes(), b'existing')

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

    def test_bad_csv_reports_physical_line_before_creating_files(self):
        template, data, folder = self.doc('', '{{amount}}')
        header = 'id,client,amount\n'
        cases = (
            ('id,client,"amount"x\n', 'строка 1'),
            (header + 'a,Анна,100\n\nb,Иван,"1200"345\n', 'строка 4'),
            (header + 'a,Анна,100\nb,Иван,"1200', 'строка 3'),
            (header + 'a,"Иван\nПетров",100\n', 'строки 2–3'),
            (header + 'a,Иван,12\t00\n', 'строка 2'),
        )
        for text, location in cases:
            with self.subTest(text=text):
                data.write_text(text, encoding='utf-8-sig')
                with self.assertRaisesRegex(ValueError, location):
                    generate(template, data, folder)
                self.assertFalse(folder.exists())

    def test_cli_explains_the_bad_line_and_returns_nonzero(self):
        paths = self.doc('a,"1200"345')
        errors = io.StringIO()
        with redirect_stderr(errors), self.assertRaises(SystemExit) as error:
            main([str(p) for p in paths])
        self.assertEqual(error.exception.code, 2)
        self.assertIn('строка 2', errors.getvalue())
        self.assertFalse(paths[-1].exists())

    def test_quoted_comma_and_doubled_quotes_reach_word(self):
        paths = generate(*self.doc('a,"ООО ""Север"", Самара"\n'))
        self.assertEqual(Document(paths[0]).paragraphs[0].text, 'ООО "Север", Самара')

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
