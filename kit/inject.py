#!/usr/bin/env python3
"""ฝัง kit/kit.css + kit/kit.js ลงทุกแอป (แทนที่บล็อกเดิมระหว่าง <!--KIT--> ... <!--/KIT-->)."""
import re, pathlib
R = pathlib.Path(__file__).resolve().parent.parent
css = (R / 'kit/kit.css').read_text()
js = (R / 'kit/kit.js').read_text()
block = '<!--KIT--><style id="kit">' + css + '</style><script>' + js + '</script><!--/KIT-->'
APPS = {'index.html': 'store', 'staff/index.html': 'house', 'online/index.html': 'online'}
for f, app in APPS.items():
    p = R / f
    if not p.exists():
        continue
    s = p.read_text()
    s = re.sub(r'<!--KIT-->.*?<!--/KIT-->', '', s, flags=re.S)
    s = s.replace('</head>', block + '</head>', 1)
    s = re.sub(r'<html([^>]*?)(?: data-app="[^"]*")?>', lambda m: '<html' + m.group(1) + ' data-app="' + app + '">', s, count=1)
    p.write_text(s)
    print('kit ->', f)
