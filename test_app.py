import tempfile,unittest
from pathlib import Path
from docx import Document
from app import generate
class Tests(unittest.TestCase):
 def setUp(self): self.tmp=tempfile.TemporaryDirectory();self.p=Path(self.tmp.name)
 def tearDown(self): self.tmp.cleanup()
 def doc(self,rows,token='{{name}}'):
  d=Document();d.add_paragraph(token).runs[0].bold=True;d.add_table(1,1).cell(0,0).text='{{id}}';d.save(self.p/'t.docx');(self.p/'data.csv').write_text('id,name\n'+rows,encoding='utf-8');return self.p/'t.docx',self.p/'data.csv',self.p/'out'
 def test_docs(self):
  paths=generate(*self.doc('a,Тест\nb,Проверка\n'));self.assertEqual(len(paths),2);d=Document(paths[0]);self.assertEqual(d.paragraphs[0].text,'Тест');self.assertTrue(d.paragraphs[0].runs[0].bold);self.assertEqual(d.tables[0].cell(0,0).text,'a')
 def test_doc_duplicate(self):
  with self.assertRaises(ValueError):generate(*self.doc('a,1\na,2\n'))
 def test_doc_missing(self):
  with self.assertRaises(ValueError):generate(*self.doc('a,1\n','{{absent}}'))
 def test_doc_existing(self):
  args=self.doc('a,1\n');generate(*args)
  with self.assertRaises(FileExistsError):generate(*args)
