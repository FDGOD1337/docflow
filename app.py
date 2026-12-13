import argparse
import csv
import re
import shutil
import tempfile
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from docx.parts.hdrftr import HeaderPart, FooterPart


TOKEN = re.compile(r'\{\{([\w]+)\}\}')
RESERVED = {'CON', 'PRN', 'AUX', 'NUL'} | {f'{p}{i}' for p in ('COM', 'LPT') for i in range(1, 10)}


def replace_paragraph(p, row):
    # Text nodes are edited in place, preserving drawings and formatting.
    # Do not silently substitute across tabs, breaks, pictures or field codes.
    groups, group = [], []
    for run in p.xpath('./w:r | ./w:hyperlink/w:r'):
        for node in run:
            if node.tag == qn('w:t'):
                group.append(node)
            elif node.tag != qn('w:rPr') and group:
                groups.append(group)
                group = []
    if group:
        groups.append(group)
    texts = [''.join(node.text or '' for node in group) for group in groups]
    if len(TOKEN.findall(''.join(texts))) != sum(len(TOKEN.findall(t)) for t in texts):
        raise ValueError('Placeholder crosses a non-text element')
    for nodes, original in zip(groups, texts):
        offsets, pos = [], 0
        for node in nodes:
            end = pos + len(node.text or '')
            offsets.append((pos, end, node))
            pos = end
        # Right-to-left edits keep the original offsets valid.
        for match in reversed(list(TOKEN.finditer(original))):
            field = match.group(1)
            if field not in row or row[field] is None:
                raise ValueError('Missing field: ' + field)
            first = True
            for start, end, node in offsets:
                if start >= match.end() or end <= match.start():
                    continue
                a, b = max(0, match.start() - start), min(end - start, match.end() - start)
                value = node.text or ''
                node.text = value[:a] + (row[field] if first else '') + value[b:]
                node.set(qn('xml:space'), 'preserve')
                first = False


def read_rows(data):
    with open(data, encoding='utf-8-sig', newline='') as stream:
        reader = csv.DictReader(stream)
        headers = reader.fieldnames or []
        if 'id' not in headers or len(set(headers)) != len(headers) or any(not h for h in headers):
            raise ValueError('CSV requires unique column names and an id column')
        rows = list(reader)
    if not rows:
        raise ValueError('CSV is empty')
    for row in rows:
        if None in row or any(v is None or any(ord(c) < 32 for c in v) for v in row.values()):
            raise ValueError('Malformed CSV row or unsupported control character')
    ids = [r['id'] for r in rows]
    if (len({i.casefold() for i in ids}) != len(ids)
            or any(not re.fullmatch(r'[A-Za-z0-9_-]{1,120}', i) or i.upper() in RESERVED for i in ids)):
        raise ValueError('Invalid or duplicate id')
    return rows, ids


def generate(template, data, out):
    rows, ids = read_rows(data)
    out = Path(out)
    out.mkdir(parents=True, exist_ok=True)
    paths = [out / f'{i}.docx' for i in ids]
    occupied = {p.name.casefold() for p in out.iterdir()}
    if any(p.name.casefold() in occupied for p in paths):
        raise FileExistsError('Output exists')
    # Stage all documents before publishing any. Avoid retaining a batch in RAM.
    with tempfile.TemporaryDirectory(prefix='.docflow-', dir=out) as temp:
        for row, path in zip(rows, paths):
            doc = Document(template)
            roots = [doc.element] + [part.element for part in doc.part.related_parts.values()
                                      if isinstance(part, (HeaderPart, FooterPart))]
            for root in roots:
                for paragraph in root.xpath('.//w:p'):
                    replace_paragraph(paragraph, row)
            doc.save(Path(temp) / path.name)
        created = []
        try:
            for path in paths:
                with path.open('xb') as dest:
                    created.append(path)
                    with (Path(temp) / path.name).open('rb') as src:
                        shutil.copyfileobj(src, dest)
        except Exception:
            for path in created:
                path.unlink()
            raise
    return paths


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('template')
    parser.add_argument('data')
    parser.add_argument('output')
    args = parser.parse_args()
    print(len(generate(args.template, args.data, args.output)))
