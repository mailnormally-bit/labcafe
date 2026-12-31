/* บอกเมื่อมีเวอร์ชันใหม่ + "มีอะไรใหม่" (แบบเดียวกับ HOME/LAB. · LAB/PEOPLE.) · ใส่ด้วย kit/release.py · ข้อความอยู่ kit/release-notes.json */
(()=>{const N0=JSON.parse(document.getElementById('upn').textContent),APP=N0.app,EMB=/[?&]embed=1/.test(location.search)&&parent!==window,KEY='labup.'+N0.key;
const $1=(s,r=document)=>r.querySelector(s),en=()=>document.documentElement.lang==='en',T=(th,e)=>en()?e:th,E=t=>{const d=document.createElement('i');d.textContent=t==null?'':t;return d.innerHTML};
const G=k=>{try{return localStorage.getItem(k)||''}catch(e){return ''}},seen=()=>{try{localStorage.setItem(KEY,N0.v)}catch(e){}};
const AV=/const APP_VERSION=.([\w.\-]+)'/;let my=null;const mine=()=>my||(my=(([...document.scripts].map(x=>(x.textContent.match(AV)||[])[1]).find(Boolean)||'')+'|'+N0.v));
const used=APP==='house'?!!(G('labcafe.stok')||G('labhouse.who')||G('labcafe.admin')):APP==='store'?!!G('labcafe.cfg'):!!G('labonline-pin');
const U={nv:null,hide:'',at:0};
const I={up:'<path d="M20 12a8 8 0 1 1-2.5-5.8M20 3v4.5h-4.5"/>',flask:'<path d="M9 3h6M10 3v6l-5 9a2 2 0 0 0 1.8 3h10.4A2 2 0 0 0 19 18l-5-9V3M7.5 15h9"/>',link:'<path d="M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1"/>',pin:'<path d="M12 21s7-6.3 7-11.5A7 7 0 0 0 5 9.5C5 14.7 12 21 12 21z"/><circle cx="12" cy="9.5" r="2.4"/>',user:'<circle cx="12" cy="8" r="3.6"/><path d="M4.5 20c.8-4 3.7-6 7.5-6s6.7 2 7.5 6"/>',box:'<path d="M12 3l8 4.5v9L12 21l-8-4.5v-9z"/><path d="M4 7.5l8 4.5 8-4.5M12 12v9"/>',photo:'<path d="M3.5 5h17v14h-17z"/><path d="M4 16l5-5 4 4 2.5-2.5L20 17"/>',chat:'<path d="M4 5h16v11H9l-5 4z"/><path d="M8 9h8M8 12h5"/>',x:'<path d="M6 6l12 12M18 6 6 18"/>'};
const ic=(k,z=22)=>`<svg viewBox="0 0 24 24" width="${z}" height="${z}" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${I[k]||I.up}</svg>`;
const tx=o=>o?(en()&&o.en||o.th):'';
function bar(){let e=document.getElementById('upb');const m=$1('main'),on=U.nv&&U.hide!==U.nv.id&&m&&$1('header');if(!on){if(e)e.remove();return}
 if(e&&e.nextElementSibling===m&&e.dataset.k===U.nv.id+en())return;if(e)e.remove();e=document.createElement('div');e.id='upb';e.dataset.k=U.nv.id+en();e.setAttribute('role','status');
 e.innerHTML=`<div class="up-r"><button type="button" class="up-t" data-upc><b>${T('มีเวอร์ชันใหม่','Update available')} ${E(U.nv.n.ver)}</b><span>${T('ดูว่ามีอะไรใหม่','See what’s new')}</span></button><button type="button" class="up-go" data-upgo>${T('อัปเดต','Update')}</button><button type="button" class="up-x" data-upx aria-label="${T('ไว้ทีหลัง','Later')}">${ic('x',16)}</button></div>`;m.before(e)}
function box(mode){let d=document.getElementById('upbx');if(!d){d=document.createElement('dialog');d.id='upbx';document.body.append(d)}
 const N=mode==='new'?U.nv.n:N0,li=a=>`<ul class="ud-n">${a.map(f=>{const t=tx(f);return `<li>${ic(f.i)}<div><b>${E(t[0])}</b><p>${E(t[1])}</p>${f.go?`<a class="ud-go" href="${E(f.go.u)}" target="_blank" rel="noopener">${E(en()&&f.go.en||f.go.th)}</a>`:''}</div></li>`}).join('')}</ul>`,fx=tx(N.fix)||[];
 d.setAttribute('aria-label',T('รายละเอียดเวอร์ชัน','Version details'));
 d.innerHTML=`<div class="ud-h"><img src="${APP==='online'?'../':''}icon-192.png" alt="" width="50" height="50"><div><h2>${E(N.name)} ${E(N.ver)}</h2><p>${E(en()&&N.de||N.d)}</p></div></div><div class="ud-s" tabindex="-1">
 <p class="ud-l">${mode==='new'?T('พร้อมอัปเดต ใช้เวลาไม่กี่วินาที ถ้ากำลังกรอกอะไรค้างอยู่ บันทึกก่อนนะ','Ready to install. Takes a few seconds. Save anything you’re filling in first.'):mode==='done'?T('อัปเดตเรียบร้อยแล้ว','Update installed'):T('ใช้เวอร์ชันล่าสุดอยู่แล้ว','You’re up to date')}</p>
 <h3>${T('มีอะไรใหม่','What’s new')}</h3>${li(N.new||[])}${fx.length?`<h3>${T('แก้ไขและปรับปรุง','Fixes and improvements')}</h3><ul class="ud-f">${fx.map(t=>`<li>${E(t)}</li>`).join('')}</ul>`:''}
 ${(N.old||[]).length?`<h3>${T('เวอร์ชันก่อนหน้า','Previous versions')}</h3>${N.old.map(o=>`<div class="ud-o"><b>${E(o.ver)}</b><span>${E(en()&&o.de||o.d)}</span><p>${tx(o).map(E).join('<br>')}</p></div>`).join('')}`:''}</div>
 <div class="ud-b">${mode==='new'?`<button type="button" data-updc>${T('ไว้ทีหลัง','Later')}</button><button type="button" class="up-go" data-upgo>${T('อัปเดตตอนนี้','Update now')}</button>`:`<button type="button" class="up-go" data-updc>${mode==='done'?T('เริ่มใช้','Continue'):T('ปิด','Close')}</button>`}</div>`;
 if(!d.open)d.showModal();d.tabIndex=-1;d.focus();$1('.ud-s',d).scrollTop=0}
/* อ่านเลขเวอร์ชันจากหน้าแอปบนเว็บตรงๆ → ใครลืมรัน release.py แค่เปลี่ยน APP_VERSION ก็ยังบอก */
async function check(force){if(!force&&Date.now()-U.at<3e5)return;if(EMB&&!force&&frameElement&&frameElement.hidden)return;U.at=Date.now();
 const r=await fetch('./?v='+Date.now(),{cache:'no-store'});if(!r.ok)throw new Error('ver');const t=await r.text(),a=(t.match(AV)||[])[1]||'',m=t.match(/<script type="application\/json" id="upn">([\s\S]*?)<\/script>/);if(!m)return false;
 const n=JSON.parse(m[1]),id=a+'|'+n.v;U.nv=id!==mine()?{id,n}:null;bar();document.querySelectorAll('.up-v u').forEach(u=>u.textContent=U.nv?T('มีเวอร์ชันใหม่','Update available'):T('เช็กอัปเดต','Check for updates'));return !!U.nv}
const quiet=()=>check().catch(()=>{});
const ready=()=>!$1('.sheet')&&!$1('dialog[open]')&&!$1('#splash')&&!document.hidden&&(APP==='house'?$1('nav.tabs')&&$1('main'):APP==='store'?$1('#tabs a.on')&&$1('header').style.display!=='none'&&!document.body.classList.contains('clk')&&!$1('#olFrame.in')&&!$1('#main>.note:only-child'):$1('nav.otabs'));
window.upRow=()=>`<button type="button" class="up-v" data-upc>${E(N0.name)} ${E(N0.ver)} · <u>${U.nv?T('มีเวอร์ชันใหม่','Update available'):T('เช็กอัปเดต','Check for updates')}</u></button>`;
window.checkVersion=quiet;   // ปุ่มรีเฟรชเดิมเรียกชื่อนี้
document.addEventListener('click',async e=>{const d=document.getElementById('upbx');if(d&&e.target===d){d.close();return}
 const b=e.target.closest&&e.target.closest('[data-upgo],[data-upx],[data-upc],[data-updc]');if(!b)return;e.preventDefault();e.stopImmediatePropagation();const D=b.dataset;
 if('updc' in D){d.close();return}
 if('upx' in D){U.hide=U.nv.id;bar();return}
 if('upgo' in D){b.disabled=true;b.textContent=T('กำลังอัปเดต…','Updating…');const w=EMB?parent:window;w.location.replace(w.location.pathname+'?v='+Date.now()+w.location.hash);return}
 if(U.nv){box('new');return}
 const u=$1('u',b);b.disabled=true;if(u)u.textContent=T('กำลังเช็ก…','Checking…');try{const n=await check(true);if(n)U.hide='';bar();box(n?'new':'info');if(u)u.textContent=n?T('มีเวอร์ชันใหม่','Update available'):T('เช็กอัปเดต','Check for updates')}catch(x){if(u)u.textContent=T('เช็กไม่ได้ ต่อเน็ตแล้วแตะอีกครั้ง','Couldn’t check. Tap to retry')}finally{b.disabled=false}},true);
addEventListener('DOMContentLoaded',()=>{
 if(!EMB){const old=G(KEY);if(!old&&!used)seen();else if(old!==N0.v){const w=setInterval(()=>{if(ready()){clearInterval(w);seen();box('done')}},700)}}
 new MutationObserver(()=>{if(U.nv)bar()}).observe(document.body,{childList:true,subtree:true});
 setTimeout(quiet,4000);setInterval(()=>{if(!document.hidden)quiet()},9e5);document.addEventListener('visibilitychange',()=>{if(!document.hidden)quiet()})});
})();
/* ที่อยู่เดิมบน GitHub: แถบพาไป oldlab.co (31 ธ.ค. 2026) · ไม่ขึ้นบน oldlab.co */
(()=>{if(!/github\.io$/.test(location.hostname)||(/[?&]embed=1/.test(location.search)&&parent!==window))return;
const cart=/\/cart\//.test(location.pathname),app=cart?'cart':/\/staff\//.test(location.pathname)?'house':/\/online\//.test(location.pathname)?'online':'store',u='https://oldlab.co/'+app+'/';
const put=()=>{const m=document.querySelector('main'),en=document.documentElement.lang==='en';let e=document.getElementById('mvb');if(!m)return;if(e&&e.nextElementSibling===m)return;if(e)e.remove();
 e=document.createElement('div');e.id='mvb';e.style.cssText='max-width:520px;width:100%;box-sizing:border-box;margin:'+(app==='house'?42:12)+'px auto 0;padding:0 16px;position:relative;z-index:3;font-family:"Jost","IBM Plex Sans Thai",-apple-system,sans-serif';
 e.innerHTML='<div style="display:flex;align-items:center;gap:10px;min-height:60px;padding:8px 8px 8px 18px;border-radius:20px;color:#f1f0ec;background:linear-gradient(165deg,#32312f,#222220);box-shadow:0 6px 16px rgba(0,0,0,.22);text-align:left"><div style="flex:1;min-width:0"><b style="display:block;font-weight:600;font-size:14.5px;line-height:1.35">'+(en?'This app moved to oldlab.co':'แอปนี้ย้ายไป oldlab.co แล้ว')+'</b><span style="display:block;color:#a9a7a1;font-size:13px;line-height:1.4">'+(en?'Open it, then add to home screen':'เปิดแล้วเพิ่มไว้หน้าจอโฮม')+'</span></div><a href="'+u+'" target="_blank" rel="noopener" style="flex:none;display:flex;align-items:center;min-height:44px;padding:0 18px;border-radius:999px;background:#C24A24;color:#fff;font-weight:600;font-size:14px;text-decoration:none">'+(en?'Open':'เปิดที่ใหม่')+'</a></div>';
 m.before(e)};
addEventListener('DOMContentLoaded',()=>{put();new MutationObserver(put).observe(document.body,{childList:true,subtree:true})})})();
