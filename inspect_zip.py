import zipfile, re, sys
z = zipfile.ZipFile(sys.argv[1])
for n in z.namelist():
    if 'comment' in n.lower() or 'vml' in n.lower() or 'media' in n.lower() or '_rels' in n:
        print('PART:', n)
ct = z.read('[Content_Types].xml').decode('utf-8')
print('CT overrides:', re.findall(r'PartName="([^"]+)"[^>]*(?:comment|vml|threaded)', ct, re.I))
for n in z.namelist():
    if n.startswith('xl/worksheets/_rels/') or n.startswith('xl/_rels/'):
        data = z.read(n).decode('utf-8', 'replace')
        if 'comment' in data.lower() or 'vml' in data.lower():
            print('REL', n, ':', data[:800])
for n in z.namelist():
    if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
        d = z.read(n).decode('utf-8', 'replace')
        if 'legacyDrawing' in d or 'comment' in d.lower():
            print('SHEET', n, re.findall(r'<legacyDrawing[^>]*/?>', d))
