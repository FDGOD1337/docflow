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


def csv_records(stream):
    reader = csv.reader(stream, strict=True)
    while True:
        # A quoted field can span physical lines, including on a parse error.
        start = reader.line_num + 1
        try:
            fields = next(reader, None)
        except csv.Error as exc:
            raise ValueError(f'CSV, строка {start} — проверьте кавычки и длину поля.') from exc
        if fields is None:
            return
        if reader.line_num != start:
            raise ValueError(f'CSV, строки {start}–{reader.line_num} — уберите перенос внутри поля.')
        if any(ord(c) < 32 for value in fields for c in value):
            raise ValueError(f'CSV, строка {start} — уберите табуляцию и управляющие символы.')
        yield start, fields


def read_rows(data):
    rows, ids, seen = [], [], set()
    with open(data, encoding='utf-8-sig', newline='') as stream:
        records = csv_records(stream)
        _, headers = next(records, (1, []))
        if 'id' not in headers or len(set(headers)) != len(headers) or any(not h for h in headers):
            raise ValueError('CSV, строка 1 — нужны уникальные заголовки и столбец id.')
        for line, fields in records:
            if not fields:
                continue
            if len(fields) != len(headers):
                raise ValueError(f'CSV, строка {line} — неверное число полей.')
            row = dict(zip(headers, fields))
            key = row['id']
            if (not re.fullmatch(r'[A-Za-z0-9_-]{1,120}', key) or key.upper() in RESERVED
                    or key.casefold() in seen):
                raise ValueError(f'CSV, строка {line} — недопустимый или повторный id.')
            seen.add(key.casefold())
            rows.append(row)
            ids.append(key)
    if not rows:
        raise ValueError('В CSV нет данных.')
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


def main(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument('template')
    parser.add_argument('data')
    parser.add_argument('output')
    args = parser.parse_args(argv)
    try:
        print(len(generate(args.template, args.data, args.output)))
    except UnicodeDecodeError:
        parser.error('Сохраните CSV в кодировке UTF-8.')
    except (ValueError, OSError) as exc:
        parser.error(str(exc))


if __name__ == '__main__':
    main()
