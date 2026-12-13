/* OLDLAB KIT v3 · สกินสี (labcafe.skin) + กลางวัน/กลางคืน (labcafe.theme) แยกกัน ใช้ร่วมทุกแอป */
(function(){
var D=document.documentElement,SK=/*SKLIST*/[];
function g(k){try{return localStorage.getItem(k)}catch(e){return null}}
function p(k,v){try{v?localStorage.setItem(k,v):localStorage.removeItem(k)}catch(e){}}
function docs(){var a=[D];try{if(window.parent!==window)a.push(window.parent.document.documentElement)}catch(e){}return a}
function skin(){var s=g('labcafe.skin');return SK.some(function(x){return x[0]===s})?s:''}
function theme(){var t=g('labcafe.theme');return t==='light'||t==='dark'?t:'auto'}
function dark(){var t=theme();if(t!=='auto')return t==='dark';var a=D.getAttribute('data-theme');if(a==='dark'||a==='light')return a==='dark';return !!(window.matchMedia&&matchMedia('(prefers-color-scheme: dark)').matches)}
function apply(){var s=skin(),t=theme();try{if(window.parent!==window&&window.parent.KIT)setTimeout(function(){window.parent.KIT.sync()},0)}catch(e){}docs().forEach(function(d){if(t==='auto')d.removeAttribute('data-theme');else d.dataset.theme=t;if(s)d.dataset.skin=s;else d.removeAttribute('data-skin')})}
/* ปุ่มสลับกลางวัน/กลางคืน: กดครั้งเดียวสลับ */
function toggle(){p('labcafe.theme',dark()?'light':'dark');apply();sync();return theme()}
var SUN='<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>',
    MOON='<svg viewBox="0 0 24 24"><path d="M20 14.5A8 8 0 0 1 9.5 4a8 8 0 1 0 10.5 10.5z"/></svg>',
    PAL='<svg viewBox="0 0 24 24"><path d="M12 3a9 9 0 1 0 0 18c1.1 0 1.8-.8 1.8-1.7 0-.5-.2-.9-.5-1.2-.3-.3-.5-.7-.5-1.2 0-.9.8-1.7 1.8-1.7H16a5 5 0 0 0 5-5c0-4-4-7.2-9-7.2z"/><circle cx="7.5" cy="11" r="1"/><circle cx="10.5" cy="7.5" r="1"/><circle cx="15" cy="7.5" r="1"/></svg>';
function dnIn(n){return '<b>'+(n?SUN:MOON)+'</b><i>'+(n?MOON:SUN)+'</i>'}
function dnBtn(attr){return '<button class="kdn'+(dark()?' nt':'')+'" '+attr+' aria-label="กลางวัน/กลางคืน">'+dnIn(dark())+'</button>'}
function palBtn(cls,attr){if(!SK.length)return '';return '<button class="'+cls+' kpal" '+attr+' aria-label="เลือกสกิน">'+PAL+'</button>'}
function sync(){var n=dark();document.querySelectorAll('.kdn').forEach(function(b){b.classList.toggle('nt',n);var i=b.querySelector('i'),o=b.querySelector('b');if(i)i.innerHTML=n?MOON:SUN;if(o)o.innerHTML=n?SUN:MOON})}
function pick(cb){
  var o=document.createElement('div');o.className='kit-ov';
  var OP=[['','ORIGINAL','เทา + ส้ม','#e6e5e1','#e2532a','#232321','#f0683d']].concat(SK);
  function draw(){var s=skin(),t=theme();
    o.innerHTML='<div class="kit-sh" role="dialog" aria-label="เลือกสกิน"><div class="kit-h"><span>SKIN · เลือกสกิน</span><button class="k-btn kit-x" data-k="x">DONE</button></div>'+
    '<div class="kit-sk">'+OP.map(function(x){return '<button data-k="s" data-v="'+x[0]+'" class="'+(s===x[0]?'on':'')+'"><i><b style="background:'+x[3]+'"><s style="background:'+x[4]+'"></s></b><b style="background:'+x[5]+'"><s style="background:'+x[6]+'"></s></b></i>'+x[1]+'<small>'+x[2]+'</small></button>'}).join('')+'</div>'+
    '<div class="kit-lb">กลางวัน / กลางคืน</div><div class="kit-seg k-trk">'+[['auto','AUTO'],['light','DAY'],['dark','NIGHT']].map(function(x){return '<button data-k="t" data-v="'+x[0]+'" class="'+(t===x[0]?'on k-knob':'')+'">'+x[1]+'</button>'}).join('')+'</div>'+
    '<p class="kit-n">แต่ละสกินมีโหมดกลางคืนของตัวเอง · ใช้ร่วมกันทุกแอปในเครื่องนี้</p></div>'}
  o.onclick=function(e){var b=e.target.closest('[data-k]');if(e.target===o||(b&&b.dataset.k==='x')){o.remove();return}if(!b)return;
    if(b.dataset.k==='s')p('labcafe.skin',b.dataset.v);else p('labcafe.theme',b.dataset.v==='auto'?'':b.dataset.v);
    apply();sync();draw();if(cb)cb(theme(),skin())};
  draw();document.body.appendChild(o)}
/* กันหน้าเว็บอื่น (เช่นหน้าตัวอย่าง) เขียนทับโหมดที่เลือกไว้ */
try{new MutationObserver(function(){var t=theme(),s=skin()||null;
  if(t!=='auto'&&D.getAttribute('data-theme')!==t)D.setAttribute('data-theme',t);
  if(D.getAttribute('data-skin')!==s){if(s)D.setAttribute('data-skin',s);else D.removeAttribute('data-skin')}
  sync()
}).observe(D,{attributes:true,attributeFilter:['data-theme','data-skin']})}catch(e){}
try{matchMedia('(prefers-color-scheme: dark)').addEventListener('change',sync)}catch(e){}
/* อีกหน้า/อีกกรอบ (เช่นหน้าออนไลน์ในแอปร้าน) เปลี่ยนโหมด → ปุ่มที่นี่เปลี่ยนตาม */
window.addEventListener('storage',function(e){if(e.key==='labcafe.theme'||e.key==='labcafe.skin'){apply();sync()}});
/* เลื่อนให้นุ่ม: แอปวาดหน้าใหม่ทันทีที่กด ทำให้สวิตช์/ปุ่มสลับกระโดด
   → ขยับให้เห็นก่อน 200ms แล้วค่อยส่งการกดต่อให้แอป */
var SW='.tg,.tsw,.kdn',SG='[data-app] .seg,[data-app=store] .ctx,[data-app=store] .lsw,[data-app=online] .seg';
document.addEventListener('click',function(e){if(e.isTrusted===false)return;
  var b=e.target.closest(SW),g,on,to;
  if(b&&!b.disabled){e.stopPropagation();e.preventDefault();b.classList.toggle(b.classList.contains('kdn')?'nt':'on');setTimeout(function(){b.click()},200);return}
  to=e.target.closest('button,a');g=to&&to.parentElement&&to.parentElement.matches&&to.parentElement.matches(SG)?to.parentElement:null;
  if(!g||to.classList.contains('on'))return;on=g.querySelector(':scope>.on');if(!on)return;
  e.stopPropagation();e.preventDefault();
  var cs=getComputedStyle(on),gr=g.getBoundingClientRect(),a=on.getBoundingClientRect(),z=to.getBoundingClientRect(),k=document.createElement('i');
  if(getComputedStyle(g).position==='static')g.style.position='relative';
  k.className='kglide';k.style.cssText='left:'+(a.left-gr.left)+'px;top:'+(a.top-gr.top)+'px;width:'+a.width+'px;height:'+a.height+'px;border-radius:'+cs.borderRadius+';background:'+cs.background+';box-shadow:'+cs.boxShadow;
  g.insertBefore(k,g.firstChild);g.classList.add('kmov');to.classList.add('kto');
  requestAnimationFrame(function(){k.style.left=(z.left-gr.left)+'px';k.style.width=z.width+'px'});
  setTimeout(function(){to.click();setTimeout(function(){if(k.parentNode)k.remove();g.classList.remove('kmov');to.classList.remove('kto')},60)},210)
},true);
apply();window.KIT={apply:apply,pick:pick,toggle:toggle,dark:dark,skin:skin,theme:theme,dnBtn:dnBtn,palBtn:palBtn,sync:sync};
})();
