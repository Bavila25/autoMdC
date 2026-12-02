import zipfile, os, sys
src, dst = sys.argv[1], sys.argv[2]
files = []
for d, _, fs in os.walk(src):
    for f in fs:
        p = os.path.join(d, f); files.append(os.path.relpath(p, src))
files.sort(key=lambda x: (x != '[Content_Types].xml', not x.startswith('_rels'), x))
with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as z:
    for f in files: z.write(os.path.join(src, f), f)
print(dst, os.path.getsize(dst))
