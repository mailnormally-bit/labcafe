#!/usr/bin/env python3
"""สร้าง cart/index.html (LAB/CART.) จาก staff/index.html + cart/cart.src.html
LAB/CART. ใช้โค้ดกลาง หน้าตา และ API ชุดเดียวกับ LAB/HOUSE. · ห้ามแก้ cart/index.html ตรงๆ ให้แก้ cart.src.html แล้วรันไฟล์นี้
release.py เรียกไฟล์นี้ให้เองท้ายสุดทุกครั้ง · เปลี่ยนเวอร์ชันที่ release-notes.json > cart"""
import re, json, pathlib, sys
K = pathlib.Path(__file__).resolve().parent; R = K.parent
s = (R / 'staff/index.html').read_text()
sys.path.insert(0, str(K)); from lognote import full
n = full(json.loads((K / 'release-notes.json').read_text())['cart']); av = n.pop('app_version')
n.update(app='house', key='cart', v=n['ver'] + '-' + av)
def sub(a, b, count=1):
    global s
    assert s.count(a) >= 1, a
    s = s.replace(a, b) if count == 0 else s.replace(a, b, count)
s, c = re.subn(r"const APP_VERSION='[^']+'", f"const APP_VERSION='{av}'", s); assert c == 1
data = json.dumps(n, ensure_ascii=False).replace('<', '\\u003c')
s, c = re.subn(r'<script type="application/json" id="upn">.*?</script>', lambda m: '<script type="application/json" id="upn">' + data + '</script>'
    + "<script>try{if(!localStorage.getItem('labup.cart'))localStorage.setItem('labup.cart'," + json.dumps(n['v']) + ")}catch(e){}</script>", s, flags=re.S); assert c == 1
sub('content="LAB/HOUSE."', 'content="LAB/CART."'); sub('<title>LAB/HOUSE.</title>', '<title>LAB/CART.</title>')
sub('icon-180.png?v=2', 'icon-180.png?v=1'); sub('icon-192.png?v=2', 'icon-192.png?v=1')
sub("NM('LAB/HOUSE.')", "NM('LAB/CART.')", 0)
s = re.sub(r'<meta name="claude:search"[^>]*>', '', s, count=1)
i = s.rfind('</body>'); assert i > 0
s = s[:i] + (R / 'cart/cart.src.html').read_text() + s[i:]
(R / 'cart/index.html').write_text(s); print('cart ->', n['ver'], av, len(s))
