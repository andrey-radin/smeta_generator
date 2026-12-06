import glob, os, re, collections

stages = collections.Counter()
services = collections.Counter()
files = collections.defaultdict(list)

for f in glob.glob(r'D:\smeta_generator\dump\*__*.txt'):
    base = os.path.basename(f)
    if 'Обложка' in f:
        continue
    for l in open(f, encoding='utf-8'):
        m = re.match(r"[A-Z]+\d+='(Этап[^']*)'", l)
        if m:
            stages[m.group(1)] += 1
            files[m.group(1)].append(base)
        # service name = first quoted string in column A/B that isn't a formula
        m2 = re.match(r"[AB]\d+='([^'=]{3,90})'", l)
        if m2 and 'Этап' not in m2.group(1) and 'Примечания' not in m2.group(1):
            services[m2.group(1)] += 1

print('=== STAGES ===')
for k, v in stages.most_common():
    print(f'{v:3}  {k}')

print('\n=== TOP SERVICES ===')
for k, v in services.most_common(80):
    print(f'{v:3}  {k[:90]}')
