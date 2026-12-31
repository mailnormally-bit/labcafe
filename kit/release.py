#!/usr/bin/env python3
"""ใส่ระบบบอกเวอร์ชันใหม่ลง LAB/STORE. (หน้าร้าน + ออนไลน์) และ LAB/HOUSE.
ก่อนขึ้นจริงทุกครั้ง: แก้ kit/release-notes.json (ver, d, app_version, log · ดูกติกาใน kit/lognote.py) แล้วรัน python3 kit/release.py"""
import re, json, pathlib
K = pathlib.Path(__file__).resolve().parent; R = K.parent
notes = json.loads((K / 'release-notes.json').read_text())
from lognote import full
css = re.sub(r'([^;{}!]+:[^;{}]+?)(?=[;}])', r'\1!important', re.sub(r'\n', '', (K / 'app-update.css').read_text()))
css = css.replace('@media print!important', '@media print')
js = (K / 'app-update.js').read_text()
for f, app, key in [('index.html', 'store', 'store'), ('online/index.html', 'online', 'store'), ('staff/index.html', 'house', 'house')]:
    p = R / f; s = p.read_text(); n = full(notes[key]); av = n.pop('app_version')
    n.update(app=app, key=key, v=n['ver'] + '-' + av)
    data = json.dumps(n, ensure_ascii=False).replace('<', '\\u003c')
    block = f'<!--UPD--><style id="upcss">{css}</style><script type="application/json" id="upn">{data}</script><script>{js}</script><!--/UPD-->'
    s = re.sub(r'<!--UPD-->.*?<!--/UPD-->', '', s, flags=re.S)
    if app != 'online':
        s, c = re.subn(r"const APP_VERSION='[^']+'", f"const APP_VERSION='{av}'", s); assert c == 1, (f, c)
    s = s.replace('</head>', block + '</head>', 1)
    p.write_text(s); print('release ->', f, n['ver'], av)

import runpy; runpy.run_path(str(K / 'cart.py'))   # LAB/CART. สร้างจาก LAB/HOUSE. ทุกครั้ง
