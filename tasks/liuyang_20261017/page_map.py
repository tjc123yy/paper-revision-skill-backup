# -*- coding: utf-8 -*-
"""Map heading paragraphs to printed page labels using rendered PDF lines."""
import re
import docx
from pypdf import PdfReader

PREFIX_RE = re.compile(r'^(?:[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|[0-9]+[．.、])\s*')


def norm(s):
    s = s.replace('\u3000', ' ')
    return re.sub(r'\s+', '', s)


def strip_line_prefix(line):
    s = norm(line)
    return norm(PREFIX_RE.sub('', s))


def page_labels(npages):
    labels = []
    for i in range(npages):
        if i < 4:
            labels.append(None)
        elif i == 4:
            labels.append('I')
        else:
            labels.append(str(i - 4))
    return labels


def heading_page_map(docx_path, pdf_path, verbose=False):
    doc = docx.Document(docx_path)
    reader = PdfReader(pdf_path)
    labels = page_labels(len(reader.pages))
    page_lines = []
    for page in reader.pages:
        raw = (page.extract_text() or '').split('\n')
        page_lines.append([strip_line_prefix(x) for x in raw if x.strip()])
    heads = []
    for p in doc.paragraphs:
        if p.style.name in ('Heading 1', 'Heading 2', 'Heading 3'):
            heads.append((int(p.style.name[-1]), norm(p.text)))
    results = []
    page_idx = 4
    for level, text in heads:
        found = None
        for i in range(page_idx, len(page_lines)):
            if text and text in page_lines[i]:
                found = i
                break
        if found is None:
            results.append((level, text, None))
            if verbose:
                print('NOT FOUND', level, text)
            continue
        page_idx = found
        results.append((level, text, labels[found]))
    return doc, results


def strip_prefix(label):
    s = label.strip()
    s = re.sub(r'^[一二三四五六七八九十]+、\s*', '', s)
    s = re.sub(r'^（[一二三四五六七八九十]+）\s*', '', s)
    s = re.sub(r'^[0-9]+[．.]\s*', '', s)
    return norm(s)


if __name__ == '__main__':
    doc, results = heading_page_map(r'刘杨\刘杨-论文10.17_已修改.docx', r'work\pdf_new\final.pdf', verbose=True)
    for level, text, page in results:
        print(level, text, page)
