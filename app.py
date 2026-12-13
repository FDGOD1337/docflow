import argparse,csv,re
from pathlib import Path
from docx import Document
TOKEN=re.compile(r'\{\{([\w]+)\}\}')
def paragraphs(container):
    yield from container.paragraphs
    for table in container.tables:
        for row in table.rows:
            for cell in row.cells: yield from paragraphs(cell)
def generate(template, data, out):
    out=Path(out); out.mkdir(parents=True,exist_ok=True)
    with open(data,encoding='utf-8-sig',newline='') as f: rows=list(csv.DictReader(f))
    ids=[r.get('id','') for r in rows]
    if len(set(ids))!=len(ids) or any(not re.fullmatch(r'[A-Za-z0-9_-]+',i) for i in ids): raise ValueError('Invalid/duplicate id')
    paths=[out/f'{i}.docx' for i in ids]
    if any(p.exists() for p in paths): raise FileExistsError('Output exists')
    docs=[]
    for r in rows:
        doc=Document(template)
        containers=[doc]+[x for s in doc.sections for x in (s.header,s.footer)]
        for c in containers:
            for p in paragraphs(c):
                # Preserve run formatting; reject placeholders split across runs, rather than silently corrupting formatting.
                for token in TOKEN.findall(p.text):
                    if token not in r or r[token] is None or not any('{{'+token+'}}' in run.text for run in p.runs): raise ValueError('Missing field or split placeholder: '+token)
                for run in p.runs:
                    if TOKEN.search(run.text): run.text=TOKEN.sub(lambda m:r[m[1]],run.text)
        docs.append(doc)
    for doc,path in zip(docs,paths): doc.save(path)
    return paths
if __name__=='__main__':
    p=argparse.ArgumentParser(); p.add_argument('template');p.add_argument('data');p.add_argument('output');a=p.parse_args(); print(len(generate(a.template,a.data,a.output)))
