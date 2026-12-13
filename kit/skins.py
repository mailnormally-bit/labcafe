# สกินสี: แต่ละชุดมีโหมดกลางวัน (d) และกลางคืน (n) ของตัวเอง
# ค่า: bg, ink, mute, acc, on-acc, acc2, on-acc2, acc3, on-acc3, scheme(light/dark)
# ORIGINAL ไม่อยู่ในนี้ (ใช้ค่าเริ่มต้นของแอป เทาอุ่น + ส้ม)
SKINS = {
 'red':      ('RED', 'แดง',
   ('#b3271f','#fff4ef','#f1b7ad','#f6efe6','#9e2019','#1c1c1a','#fff4ef','#f6efe6','#9e2019','dark'),
   ('#2c0f0d','#f6e6e1','#c58f86','#e8382c','#ffffff','#f6efe6','#2c0f0d','#e8382c','#ffffff','dark')),
 'cassette': ('CASSETTE', 'เทปคาสเซ็ท',
   ('#e6e5e1','#1c1c1a','#86847e','#e14a22','#ffffff','#e8b034','#2a1f08','#e8b034','#2a1f08','light'),
   ('#23211d','#f0ebe0','#9d958a','#f0592e','#ffffff','#e8b034','#2a1f08','#e8b034','#2a1f08','dark')),
 'bauhaus':  ('BAUHAUS', 'แม่สี',
   ('#e6e5e1','#1c1c1a','#86847e','#d6352a','#ffffff','#2b5bbd','#ffffff','#f2c12e','#3a2c00','light'),
   ('#1d1e21','#eeeeee','#96979c','#ef4a3c','#ffffff','#3f74dd','#ffffff','#f2c12e','#3a2c00','dark')),
 'silver':   ('SILVER', 'อะลูมิเนียม',
   ('#d8d9db','#161616','#7a7d82','#ff5a1f','#ffffff','#232323','#f2f2f2','#232323','#f2f2f2','light'),
   ('#202226','#e9ebee','#8e939a','#ff6a33','#ffffff','#e9ebee','#1c1e21','#e9ebee','#1c1e21','dark')),
 'sage':     ('SAGE', 'เขียวสวน',
   ('#e6e5e1','#1c1c1a','#86847e','#c4532e','#ffffff','#7f9270','#ffffff','#dfe4d5','#3f4a35','light'),
   ('#1e221d','#e8ece4','#929b8d','#d9653d','#ffffff','#8fa37f','#10140e','#8fa37f','#10140e','dark')),
 'espresso': ('ESPRESSO', 'กาแฟเข้ม',
   ('#3b2a21','#f3e9dc','#bba795','#e8743b','#ffffff','#f3e9dc','#3b2a21','#d9a45b','#2b1d14','dark'),
   ('#1f1611','#efe4d6','#9c8a7a','#f0834a','#ffffff','#d9a45b','#1f1611','#d9a45b','#1f1611','dark')),
 'ink':      ('INK', 'น้ำเงินหมึก',
   ('#1d2a52','#eef1f8','#a3add0','#f2c12e','#2a2000','#eef1f8','#1d2a52','#f2c12e','#2a2000','dark'),
   ('#0f1630','#e6e9f3','#8790b3','#f5cb45','#2a2000','#3a4f94','#ffffff','#f5cb45','#2a2000','dark')),
 'moss':     ('MOSS', 'เขียวมอส',
   ('#2c3a2a','#edf1e6','#a8b5a0','#c8e06a','#1d2610','#edf1e6','#2c3a2a','#c8e06a','#1d2610','dark'),
   ('#161d15','#e6ebe0','#8d9886','#b5d058','#1d2610','#3e5039','#edf1e6','#b5d058','#1d2610','dark')),
}
ENABLED = False  # ผู้ใช้ขอใช้ ORIGINAL ก่อน (14 ธ.ค.) · เปิดสกินอื่น = True
ORDER = ['red','cassette','bauhaus','silver','sage','espresso','ink','moss']

def shade(mode, scheme, key):
    """แสง/เงาของปุ่มนูน: กลางวันพื้นสว่าง = ไฮไลต์ขาวชัด · พื้นเข้ม/กลางคืน = ไฮไลต์จาง เงาดำ"""
    if mode == 'n':
        return 'rgb(255 255 255/.05)', 'rgb(255 255 255/.04)', 'rgb(0 0 0/.55)'
    if scheme == 'dark':
        return 'rgb(255 255 255/.12)', 'rgb(255 255 255/.10)', 'rgb(0 0 0/.42)'
    if key == 'silver':
        return 'rgb(255 255 255/.9)', 'rgb(255 255 255/.5)', 'rgb(70 76 86/.30)'
    return 'rgb(255 255 255/.9)', 'rgb(255 255 255/.5)', 'rgb(110 98 80/.28)'

def vars_(key, mode, v):
    bg, ink, mute, a, oa, a2, oa2, a3, oa3, scheme = v
    hi, hi2, lo = shade(mode, scheme, key)
    return (f'color-scheme:{scheme};--bg:{bg};--ink:{ink};--mute:{mute};--acc:{a};--on-acc:{oa};'
            f'--acc2:{a2};--on-acc2:{oa2};--acc3:{a3};--on-acc3:{oa3};--hi:{hi};--hi2:{hi2};--lo:{lo};--tknob:{"#f4f2ee" if mode=="d" else "#3a3a37"}')

def css():
    R = ':root:root:root'
    out = ['/* สกิน (สร้างจาก kit/skins.py) */',
      R + '[data-skin]{--card:color-mix(in srgb,var(--bg),#fff 5%);--line:color-mix(in srgb,var(--ink) 13%,var(--bg));'
      '--fill:color-mix(in srgb,var(--ink) 7%,var(--bg));--field:color-mix(in srgb,var(--bg),#fff 8%);--cap:color-mix(in srgb,var(--bg),#fff 6%);'
      '--knob:color-mix(in srgb,var(--bg),#fff 11%);--trk:color-mix(in srgb,var(--bg),#000 8%);--on:var(--bg);--on-ink:var(--bg);'
      '--peach:color-mix(in srgb,var(--acc) 16%,var(--card));--peach2:color-mix(in srgb,var(--acc) 26%,var(--card));--sage:var(--fill);--sagei:var(--mute);'
      '--badbg:color-mix(in srgb,var(--bad) 18%,var(--card));--clay:var(--acc);--exit:var(--acc)}',
      R + '[data-skin] body{background:var(--bg)}']
    for k in ORDER:
        name, th, d, n = SKINS[k]
        out.append(f'{R}[data-skin={k}]{{{vars_(k,"d",d)}}}')
        out.append(f'{R}[data-skin={k}][data-theme=dark]{{{vars_(k,"n",n)}}}')
        out.append(f'@media(prefers-color-scheme:dark){{{R}[data-skin={k}]:not([data-theme=light]){{{vars_(k,"n",n)}}}}}')
    if not ENABLED: out.append('.kpal{display:none!important}')
    return '\n'.join(out) + '\n'

def js_list():
    import json
    if not ENABLED: return '[]'
    return json.dumps([[k, SKINS[k][0], SKINS[k][1], SKINS[k][2][0], SKINS[k][2][3], SKINS[k][3][0], SKINS[k][3][3]] for k in ORDER], ensure_ascii=False)
