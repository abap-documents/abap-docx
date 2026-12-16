#!/usr/bin/env python3
"""docx-check - the documents of docx-validate.mjs, checked by other programs.

For every <name>.docx of a folder (written by .github/scripts/docx-validate.mjs):

  package   the ZIP opens; [Content_Types].xml gives every part a content
            type; every relationship part is well-formed, its ids are unique
            and every internal target is a part of the package; the package
            has a main document (ECMA-376 Part 2)
  schema    every part of XML is well-formed; every part whose root has a
            schema here is valid against the schemas of ECMA-376, 5th edition:
            Part 4 (Transitional, the form Word writes) and Part 2 (the
            packaging). The rules of Markup Compatibility (Part 3) are applied
            first - an element or attribute of a namespace the schemas do not
            know is dropped when the part declares it ignorable, an
            mc:AlternateContent is replaced by the first choice the schemas
            know, else its fallback - so that a document saved by Word is
            checked as Word reads it
  ids       the ids that must be unique in a document are: the id of every
            drawing (wp:docPr), the id and the name of every bookmark, and
            every bookmark has its end
  text      the paragraphs and tables of the body, read with python-docx, are
            the lines of <name>.txt (a line per paragraph, a table row as
            | cell | cell |; a line break in a paragraph or a cell is \\n, a tab
            \\t) - or, where <name>.in.docx is there, the lines of that
            document read the same way
  properties  where <name>.props is there: the title and the author of the core
            properties, read with python-docx, are those it names (title=...,
            author=...)

  python -I .github/scripts/docx-check.py --schemas <folder> <folder of documents>

--schemas names a folder with transitional/ (the XML schemas of Part 4),
opc/ (those of Part 2) and xml.xsd (the schema of the XML namespace, W3C).
The exit code is 1 when one document fails one check.
"""
import os
import posixpath
import sys
import zipfile

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from lxml import etree

MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
OFFICE_DOCUMENT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument'
XML_NS = 'http://www.w3.org/XML/1998/namespace'

# the schemas loaded: Part 4 Transitional and Part 2
SCHEMAS = [
    ('http://www.w3.org/XML/1998/namespace', 'xml.xsd'),
    (W, 'transitional/wml.xsd'),
    ('http://schemas.openxmlformats.org/drawingml/2006/main', 'transitional/dml-main.xsd'),
    ('http://schemas.openxmlformats.org/drawingml/2006/picture', 'transitional/dml-picture.xsd'),
    (WP, 'transitional/dml-wordprocessingDrawing.xsd'),
    ('urn:schemas-microsoft-com:vml', 'transitional/vml-main.xsd'),
    ('urn:schemas-microsoft-com:office:office', 'transitional/vml-officeDrawing.xsd'),
    ('urn:schemas-microsoft-com:office:word', 'transitional/vml-wordprocessingDrawing.xsd'),
    ('http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
     'transitional/shared-documentPropertiesExtended.xsd'),
    ('http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
     'transitional/shared-documentPropertiesCustom.xsd'),
    (CT, 'opc/opc-contentTypes.xsd'),
    (PR, 'opc/opc-relationships.xsd'),
]


def load_schema(folder):
    """One schema that imports every schema of SCHEMAS, and the namespaces it knows."""
    imports = ''.join(
        f'<xsd:import namespace="{ns}" schemaLocation="{os.path.abspath(os.path.join(folder, loc))}"/>'
        for ns, loc in SCHEMAS)
    wrapper = ('<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:docx-check">'
               f'{imports}</xsd:schema>')
    schema = etree.XMLSchema(etree.fromstring(wrapper.encode(), base_url=os.path.join(os.path.abspath(folder), 'x')))
    known = set()
    for _, loc in SCHEMAS:
        known.add(etree.parse(os.path.join(folder, loc)).getroot().get('targetNamespace'))
        # the namespaces the schema imports in turn
        for imp in etree.parse(os.path.join(folder, loc)).getroot().iter('{http://www.w3.org/2001/XMLSchema}import'):
            known.add(imp.get('namespace'))
    known.discard(None)
    return schema, known


def ns_of(name):
    return etree.QName(name).namespace if name.startswith('{') else None


def apply_mce(root, known, errors):
    """The part as an application that knows the namespaces of the schemas reads it (ECMA-376 Part 3)."""

    def prefixes(el, attr):
        value = el.get(f'{{{MC}}}{attr}')
        if not value:
            return set()
        return {el.nsmap.get(p) for p in value.split()} - {None}

    def walk(el, ignorable, process):
        ignorable = ignorable | prefixes(el, 'Ignorable')
        process = process | prefixes(el, 'ProcessContent')
        for attr in list(el.attrib):
            ns = ns_of(attr)
            if ns == MC:
                del el.attrib[attr]
            elif ns and ns not in known and ns != XML_NS:
                if ns in ignorable:
                    del el.attrib[attr]
                else:
                    errors.append(f'attribute {attr} of a namespace that is neither known nor ignorable')
        for child in list(el):
            if not isinstance(child.tag, str):
                continue
            ns = ns_of(child.tag)
            if child.tag == f'{{{MC}}}AlternateContent':
                chosen = None
                for alt in child:
                    if alt.tag == f'{{{MC}}}Choice':
                        requires = {alt.nsmap.get(p) for p in alt.get('Requires', '').split()}
                        if requires and requires <= known:
                            chosen = alt
                            break
                    elif alt.tag == f'{{{MC}}}Fallback':
                        chosen = alt
                        break
                replace(el, child, list(chosen) if chosen is not None else [], ignorable, process)
            elif ns and ns not in known:
                if ns in ignorable:
                    replace(el, child, list(child) if ns in process else [], ignorable, process)
                else:
                    errors.append(f'element {child.tag} of a namespace that is neither known nor ignorable')
            else:
                walk(child, ignorable, process)

    def replace(parent, child, children, ignorable, process):
        """The child replaced by the children, which are read in its place."""
        index = parent.index(child)
        parent.remove(child)
        for offset, grandchild in enumerate(children):
            parent.insert(index + offset, grandchild)
        for grandchild in children:
            if isinstance(grandchild.tag, str):
                walk(grandchild, ignorable, process)

    walk(root, set(), set())
    for attr in list(root.attrib):
        if ns_of(attr) == MC:
            del root.attrib[attr]


def resolve(source, target):
    if target.startswith('/'):
        path = target[1:]
    else:
        path = posixpath.join(posixpath.dirname(source), target)
    return posixpath.normpath(path).lstrip('/')


def rels_name(part):
    folder, name = posixpath.split(part)
    return posixpath.join(folder, '_rels', f'{name}.rels')


def check_package(zf, errors):
    """The parts with their content types and relationships; the name of the main document."""
    names = [n for n in zf.namelist() if not n.endswith('/')]
    lower = {n.lower(): n for n in names}
    if '[content_types].xml' not in lower:
        errors.append('no [Content_Types].xml')
        return None, {}
    types = etree.fromstring(zf.read(lower['[content_types].xml']))
    defaults = {d.get('Extension', '').lower(): d.get('ContentType') for d in types.iter(f'{{{CT}}}Default')}
    overrides = {o.get('PartName', '').lower(): o.get('ContentType') for o in types.iter(f'{{{CT}}}Override')}
    content_type = {}
    for name in names:
        if name.lower() == '[content_types].xml':
            continue
        ext = name.rsplit('.', 1)[-1].lower() if '.' in posixpath.basename(name) else ''
        ct = overrides.get('/' + name.lower(), defaults.get(ext))
        if not ct:
            errors.append(f'{name}: no content type')
        content_type[name] = ct
    for override in overrides:
        if override[1:] not in lower:
            errors.append(f'[Content_Types].xml: an Override for {override}, which is no part')

    main = None
    for name in names:
        if not name.lower().endswith('.rels'):
            continue
        folder, file = posixpath.split(name)
        if posixpath.basename(folder) != '_rels':
            errors.append(f'{name}: a relationships part outside a folder _rels')
            continue
        source = posixpath.join(posixpath.dirname(folder), file[:-5])
        try:
            rels = etree.fromstring(zf.read(name))
        except etree.XMLSyntaxError as e:
            errors.append(f'{name}: not well-formed: {e}')
            continue
        ids = set()
        for rel in rels.iter(f'{{{PR}}}Relationship'):
            rid = rel.get('Id')
            if rid in ids:
                errors.append(f'{name}: the id {rid} twice')
            ids.add(rid)
            if rel.get('TargetMode') == 'External':
                continue
            target = resolve(source, rel.get('Target', ''))
            if target.lower() not in lower:
                errors.append(f'{name}: {rid} targets {target}, which is no part')
            if source == '' and rel.get('Type') == OFFICE_DOCUMENT:
                main = lower.get(target.lower())
    if not main:
        errors.append('no main document (no relationship of the type officeDocument of the package)')
    return main, content_type


def check_ids(zf, content_type, errors):
    """The ids a document needs unique: drawings and bookmarks, over all parts of WordprocessingML."""
    drawing, bookmark_id, bookmark_name, ends = {}, {}, {}, set()
    for name, ct in content_type.items():
        if not ct or 'wordprocessingml' not in ct:
            continue
        root = etree.fromstring(zf.read(name))
        for el in root.iter(f'{{{WP}}}docPr'):
            value = el.get('id')
            if value in drawing:
                errors.append(f'{name}: the drawing id {value} twice (also in {drawing[value]})')
            drawing[value] = name
        for el in root.iter(f'{{{W}}}bookmarkStart'):
            value, label = el.get(f'{{{W}}}id'), el.get(f'{{{W}}}name')
            if value in bookmark_id:
                errors.append(f'{name}: the bookmark id {value} twice')
            if label in bookmark_name:
                errors.append(f'{name}: the bookmark name {label} twice')
            bookmark_id[value] = name
            bookmark_name[label] = name
        for el in root.iter(f'{{{W}}}bookmarkEnd'):
            ends.add(el.get(f'{{{W}}}id'))
    for value in bookmark_id:
        if value not in ends:
            errors.append(f'the bookmark {value} has no end')


def text_lines(path):
    """The body as lines: a paragraph, or a table row as | cell | cell |."""
    document = Document(path)
    lines = []

    def clean(text):
        return text.replace('\\', '\\\\').replace('\n', '\\n').replace('\t', '\\t')

    for el in document.element.body.iterchildren():
        tag = etree.QName(el).localname
        if tag == 'p':
            lines.append(clean(Paragraph(el, document).text))
        elif tag == 'tbl':
            for row in Table(el, document).rows:
                lines.append('| ' + ' | '.join(clean(cell.text) for cell in row.cells) + ' |')
    return lines


def check(path, schema, known):
    errors = []
    try:
        zf = zipfile.ZipFile(path)
        bad = zf.testzip()
        if bad:
            return [f'the ZIP entry {bad} is damaged']
    except (zipfile.BadZipFile, OSError) as e:
        return [f'no ZIP: {e}']
    main, content_type = check_package(zf, errors)

    validated, skipped = 0, []
    for name, ct in content_type.items():
        if not ct or not (ct.endswith('+xml') or ct.endswith('/xml')):
            continue
        try:
            root = etree.fromstring(zf.read(name))
        except etree.XMLSyntaxError as e:
            errors.append(f'{name}: not well-formed: {e}')
            continue
        if ns_of(root.tag) not in known:
            skipped.append(name)
            continue
        mce = []
        apply_mce(root, known, mce)
        errors.extend(f'{name}: {m}' for m in mce)
        if not schema.validate(root):
            for e in schema.error_log:
                errors.append(f'{name}:{e.line}: {e.message}')
        validated += 1
    try:
        root = etree.fromstring(zf.read('[Content_Types].xml'))
        if not schema.validate(root):
            errors.extend(f'[Content_Types].xml:{e.line}: {e.message}' for e in schema.error_log)
        validated += 1
    except (KeyError, etree.XMLSyntaxError) as e:
        errors.append(f'[Content_Types].xml: {e}')

    if not errors:
        check_ids(zf, content_type, errors)

    if not errors and main:
        try:
            lines = text_lines(path)
        except Exception as e:  # noqa: BLE001 - whatever python-docx raises is a finding
            errors.append(f'python-docx cannot read it: {e}')
            lines = None
        base = path[:-5]
        expected = None
        if os.path.exists(base + '.in.docx'):
            expected = text_lines(base + '.in.docx')
            what = f'{os.path.basename(base)}.in.docx'
        elif os.path.exists(base + '.txt'):
            with open(base + '.txt', encoding='utf-8') as f:
                expected = f.read().splitlines()
            what = f'{os.path.basename(base)}.txt'
        if lines is not None and expected is not None and lines != expected:
            errors.append(f'the text is not that of {what}:')
            for i in range(max(len(lines), len(expected))):
                have = lines[i] if i < len(lines) else '(none)'
                want = expected[i] if i < len(expected) else '(none)'
                mark = '  ' if have == want else '! '
                errors.append(f'  {mark}line {i + 1}: read {have!r}, expected {want!r}')
    if not errors and main and os.path.exists(path[:-5] + '.props'):
        with open(path[:-5] + '.props', encoding='utf-8') as f:
            want = dict(line.split('=', 1) for line in f.read().splitlines() if '=' in line)
        core = Document(path).core_properties
        have = {'title': core.title or '', 'author': core.author or ''}
        for key, value in want.items():
            if have.get(key) != value:
                errors.append(f'the property {key} is {have.get(key)!r}, expected {value!r}')
    note = f'{validated} parts valid against the schemas' + (f', not validated (no schema): {", ".join(skipped)}' if skipped else '')
    return errors, note


def main(argv):
    if len(argv) != 4 or argv[1] != '--schemas':
        print(__doc__)
        return 2
    schema, known = load_schema(argv[2])
    folder = argv[3]
    files = sorted(f for f in os.listdir(folder) if f.endswith('.docx'))
    if not files:
        print(f'docx-check: no .docx in {folder}')
        return 1
    failed = 0
    for file in files:
        result = check(os.path.join(folder, file), schema, known)
        errors, note = result if isinstance(result, tuple) else (result, '')
        if errors:
            failed += 1
            print(f'FAIL {file}')
            for e in errors:
                print(f'     {e}')
        else:
            print(f'ok   {file} - {note}')
    print(f'docx-check: {len(files) - failed} of {len(files)} documents pass')
    return 1 if failed else 0


if __name__ == '__main__':
    sys.exit(main(sys.argv))
