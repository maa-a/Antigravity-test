#!/usr/bin/env python3
"""xlsx に埋め込まれた Power Query（DataMashup）から Section1.m を取り出す。
使い方: python3 -I extract_m.py <xlsx> [出力先.m]
シート「10_Mコード」は手書きの控えなので、実際に動くコードはこちらで確認する。"""
import sys, zipfile, base64, re, struct, io
z = zipfile.ZipFile(sys.argv[1])
for n in z.namelist():
    if n.startswith('customXml/item') and n.endswith('.xml') and 'Props' not in n:
        raw = z.read(n)
        try: x = raw.decode('utf-16')
        except Exception: x = raw.decode('utf-8', 'ignore')
        m = re.search(r'<DataMashup[^>]*>([A-Za-z0-9+/=\s]+)</DataMashup', x)
        if not m: continue
        b = base64.b64decode(m.group(1)); ln = struct.unpack('<I', b[4:8])[0]
        code = zipfile.ZipFile(io.BytesIO(b[8:8+ln])).read('Formulas/Section1.m')
        out = sys.argv[2] if len(sys.argv) > 2 else 'Section1.m'
        open(out, 'wb').write(code); print('wrote', out, len(code), 'bytes'); break
else:
    print('DataMashup not found')
