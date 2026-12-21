"""Removes the author's name from a fixture deck's document properties.

PowerPoint stamps dc:creator and cp:lastModifiedBy with the Office user's
display name. Run after make-*-fixture.ps1:  python test/harness/scrub-fixture.py <deck.pptx> ...
"""
import re, shutil, sys, zipfile

for path in sys.argv[1:]:
    tmp = path + '.tmp'
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == 'docProps/core.xml':
                text = data.decode('utf-8')
                text = re.sub(r'<(dc:creator|cp:lastModifiedBy)>[^<]*<', r'<\1>pptx-figma<', text)
                data = text.encode('utf-8')
            dst.writestr(item, data)
    shutil.move(tmp, path)
    print('scrubbed', path)
