import zipfile, re, glob
pat = re.compile(r'[^<>]{0,60}(?:[Тт]екарт|techart)[^<>]{0,60}')
for f in glob.glob('out/*.xlsx'):
    hits = []
    with zipfile.ZipFile(f) as z:
        for n in z.namelist():
            if n.endswith('.xml'):
                hits += pat.findall(z.read(n).decode('utf-8', 'ignore'))
    print(f, '->', len(hits), hits[:3])
