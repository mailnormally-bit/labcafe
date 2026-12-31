#!/usr/bin/env python3
"""คัดลอก 4 แอปไปขึ้นที่ oldlab.co (repo oldlab-web) · /store /online /house /cart
ใช้: python3 kit/release.py แล้ว python3 kit/to-oldlab.py ../oldlab-web/public แล้ว push oldlab-web main
แก้โค้ดที่ labcafe เท่านั้น ห้ามแก้ public/{store,online,house,cart} ตรงๆ"""
import re, sys, json, shutil, pathlib
R = pathlib.Path(__file__).resolve().parent.parent; O = pathlib.Path(sys.argv[1]).resolve()
assert (O.parent / 'wrangler.jsonc').exists(), 'ต้องชี้ไปที่ oldlab-web/public'
A = {'store': ('.', ['icon-180.png', 'icon-192.png', 'icon-512.png', 'manifest.webmanifest']),
     'online': ('online', ['data.js', 'html2canvas.min.js', 'img', 'oldlab.png', 'qr.js']),
     'house': ('staff', ['app-homelab.png', 'app-people.png', 'icon-180.png', 'icon-192.png', 'icon-512.png', 'manifest.webmanifest']),
     'cart': ('cart', ['icon-180.png', 'icon-192.png', 'icon-512.png', 'manifest.webmanifest'])}
# ลิงก์ระหว่างแอป (ข้อความเดิม, ใหม่, จำนวนที่ต้องเจอ)
HS = [("ic:'../icon-192.png", "ic:'../store/icon-192.png", 2), ('href="../index.html#setup"', 'href="../store/#setup"', 1)]
M = {'store': [('href="online/"', 'href="../online/"', 1), ("f.src='online/?", "f.src='../online/?", 1), ('href="staff/#time"', 'href="../house/#time"', 1)],
     'online': [('href="../"', 'href="../store/"', 1), ('href="../#menu"', 'href="../store/#menu"', 1), ("location.href='../'", "location.href='../store/'", 1)],
     'house': HS, 'cart': HS}
def go_off(m):   # บนที่อยู่ใหม่ไม่ต้องมีปุ่ม "เปิดที่ใหม่"
    n = json.loads(m.group(2))
    for x in n.get('new', []) + n.get('show', []):
        if x.get('go', {}).get('u', '').startswith('https://oldlab.co/' ): x.pop('go')
    return m.group(1) + json.dumps(n, ensure_ascii=False).replace('<', '\\u003c') + m.group(3)
for app, (src, files) in A.items():
    S = R / src; D = O / app; shutil.rmtree(D, ignore_errors=True); D.mkdir(parents=True)
    for f in files:
        shutil.copytree(S / f, D / f) if (S / f).is_dir() else shutil.copy2(S / f, D / f)
    s = (S / 'index.html').read_text()
    for a, b, c in M[app]:
        assert s.count(a) == c, (app, a, s.count(a)); s = s.replace(a, b)
    s = s.replace("APP==='online'?'../':''", "APP==='online'?'../store/':''")
    s, c = re.subn(r'(<script type="application/json" id="upn">)(.*?)(</script>)', go_off, s, count=1, flags=re.S); assert c == 1
    if 'name="robots"' not in s: s = s.replace('<meta charset="utf-8">', '<meta charset="utf-8">\n<meta name="robots" content="noindex">', 1)
    assert 'name="robots"' in s, app
    (D / 'index.html').write_text(s)
    m = D / 'manifest.webmanifest'
    if m.exists():
        j = json.loads(m.read_text()); j.update(id=f'/{app}/', start_url=f'/{app}/', scope=f'/{app}/'); m.write_text(json.dumps(j, ensure_ascii=False, indent=1))
    left = [x for x in re.findall(r'''["'](?:\.\./|staff/|online/)[^"'`\s]{0,40}''', s)]
    print(app, len(s), sorted(set(left)))
