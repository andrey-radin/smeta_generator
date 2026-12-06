import openpyxl, sys
wb = openpyxl.load_workbook(sys.argv[1])
for name in wb.sheetnames:
    if name == 'Обложка':
        continue
    ws = wb[name]
    print('=====', name)
    tot = {'D':0,'E':0,'F':0,'G':0}
    for row in ws.iter_rows(min_row=13):
        vals = {c.column_letter: c.value for c in row if hasattr(c, 'column_letter')}
        b = vals.get('B')
        if not b:
            continue
        mark = ''
        if 'Итого' in str(b): mark = ' <<'
        line = f"{str(b)[:45]:45} | D={vals.get('D')} E={vals.get('E')} F={vals.get('F')} G={vals.get('G')} | H={vals.get('H')} {mark}"
        print(line)
    print()
