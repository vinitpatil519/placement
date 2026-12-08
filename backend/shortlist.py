"""Find exact NeoID occurrences in text and XLSX; presence alone is not a shortlist."""
import re
from io import BytesIO
from pathlib import PurePosixPath
from zipfile import ZipFile, BadZipFile
import xml.etree.ElementTree as ET

MAIN = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
DOCREL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
PKGREL = '{http://schemas.openxmlformats.org/package/2006/relationships}'

def contains_neoid(text, neoid):
    neoid = neoid.strip()
    if not neoid or not neoid.isalnum():
        raise ValueError('NeoID must contain only letters and digits')
    return bool(re.search(r'(?<![A-Za-z0-9])' + re.escape(neoid) + r'(?![A-Za-z0-9])', text, re.I))

def _xml(archive, name):
    entry = archive.getinfo(name)
    if entry.file_size > 20_000_000:
        raise ValueError('Workbook XML exceeds size limit')
    return ET.fromstring(archive.read(entry))

def find_in_xlsx(content, neoid):
    """Return matching sheet names and cells, or raise on unreadable workbooks."""
    contains_neoid('', neoid)
    try:
        with ZipFile(BytesIO(content)) as archive:
            shared = []
            if 'xl/sharedStrings.xml' in archive.namelist():
                root = _xml(archive, 'xl/sharedStrings.xml')
                shared = [''.join(t.text or '' for t in node.iter(MAIN + 't')) for node in root.findall(MAIN + 'si')]
            workbook = _xml(archive, 'xl/workbook.xml')
            rels = _xml(archive, 'xl/_rels/workbook.xml.rels')
            targets = {x.get('Id'): x.get('Target', '') for x in rels.findall(PKGREL + 'Relationship')}
            matches = []
            for sheet in workbook.findall('.//' + MAIN + 'sheet'):
                target = targets.get(sheet.get(DOCREL + 'id'))
                if not target:
                    raise ValueError('Worksheet relationship missing')
                path = str(PurePosixPath(target.lstrip('/') if target.startswith('/') else 'xl/' + target))
                if '..' in PurePosixPath(path).parts or not path.startswith('xl/'):
                    raise ValueError('Invalid worksheet path')
                for cell in _xml(archive, path).iter(MAIN + 'c'):
                    kind = cell.get('t', '')
                    if kind == 's':
                        node = cell.find(MAIN + 'v')
                        if node is None or node.text is None: continue
                        index = int(node.text)
                        if index < 0 or index >= len(shared): raise ValueError('Invalid shared string index')
                        value = shared[index]
                    elif kind == 'inlineStr':
                        value = ''.join(node.text or '' for node in cell.iter(MAIN + 't'))
                    elif kind in ('str', ''):
                        node = cell.find(MAIN + 'v')
                        value = node.text if node is not None and node.text else ''
                    else: continue
                    if contains_neoid(value, neoid):
                        matches.append({'sheet': sheet.get('name', ''), 'cell': cell.get('r', '')})
            return matches
    except (BadZipFile, KeyError, ET.ParseError, IndexError, RuntimeError) as exc:
        raise ValueError('Workbook could not be read') from exc
