#!/usr/bin/env python3
"""docx-broken - documents broken on purpose, from a good one.

The workflow docx_validate hands them to the checks with the good ones and
fails unless every one of them is rejected - so that a green run cannot come
from a check that looks at nothing. From <document> (a .docx with a .txt of
its text beside it) it writes into <folder>:

  schema.docx    an element WordprocessingML does not have, in the first run
  text.docx      the document as it is, with a .txt whose first line differs
  ids.docx       two bookmarks with the same id and name
  package.docx   a relationship to a part the package does not have
  cut.docx       the ZIP cut off after 400 bytes - LibreOffice cannot open it
  properties.docx  the document as it is, with a .props that names a title it
                 does not have

  python -I .github/scripts/docx-broken.py <document> <folder>
"""
import os
import shutil
import sys
import zipfile


def rewrite(source, target, part, change):
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == part:
                text = data.decode('utf-8')
                changed = change(text)
                if changed == text:
                    sys.exit(f'docx-broken: {part} of {source} has nothing to break')
                data = changed.encode('utf-8')
            zout.writestr(item, data)


def main(source, folder):
    os.makedirs(folder, exist_ok=True)
    base = source[:-5]
    rewrite(source, os.path.join(folder, 'schema.docx'), 'word/document.xml',
            lambda t: t.replace('<w:r>', '<w:r><w:unknownElement/>', 1))
    shutil.copy(source, os.path.join(folder, 'text.docx'))
    with open(base + '.txt', encoding='utf-8') as f:
        lines = f.read().splitlines()
    lines[0] = lines[0] + ' changed'
    with open(os.path.join(folder, 'text.txt'), 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines) + '\n')
    bookmark = '<w:bookmarkStart w:id="7" w:name="twice"/><w:bookmarkEnd w:id="7"/>'
    rewrite(source, os.path.join(folder, 'ids.docx'), 'word/document.xml',
            lambda t: t.replace('<w:r>', bookmark + bookmark + '<w:r>', 1))
    rewrite(source, os.path.join(folder, 'package.docx'), '_rels/.rels',
            lambda t: t.replace('</Relationships>',
                                '<Relationship Id="rIdMissing" Type="urn:example:missing" Target="missing.xml"/>'
                                '</Relationships>'))
    shutil.copy(source, os.path.join(folder, 'properties.docx'))
    with open(os.path.join(folder, 'properties.props'), 'w', encoding='utf-8') as f:
        f.write('title=A title the document does not have\n')
    with open(source, 'rb') as f:
        data = f.read()
    with open(os.path.join(folder, 'cut.docx'), 'wb') as f:
        f.write(data[:400])
    print(f'docx-broken: 6 documents in {folder}')


if __name__ == '__main__':
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
