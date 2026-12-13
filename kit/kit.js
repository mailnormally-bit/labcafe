/* OLDLAB KIT v1 · เลือกโหมดแสง + สกินสี (เก็บใน labcafe.theme / labcafe.skin ใช้ร่วมทุกแอป) */
(function(){
var D=document.documentElement,SK=[['red','RED','#b3271f','#f6efe6'],['cassette','CASSETTE','#e6e5e1','#e8b034','#e14a22'],['bauhaus','BAUHAUS','#e6e5e1','#2b5bbd','#d6352a'],['silver','SILVER','#d8d9db','#232323','#ff5a1f'],['sage','SAGE','#e6e5e1','#7f9270','#c4532e']];
function g(k){try{return localStorage.getItem(k)}catch(e){return null}}
function p(k,v){try{v?localStorage.setItem(k,v):localStorage.removeItem(k)}catch(e){}}
function docs(){var a=[D];try{if(window.parent!==window)a.push(window.parent.document.documentElement)}catch(e){}return a}
function skin(){var s=g('labcafe.skin');return SK.some(function(x){return x[0]===s})?s:''}
function theme(){var t=g('labcafe.theme');return t==='light'||t==='dark'?t:'auto'}
function apply(){var s=skin(),t=theme();docs().forEach(function(d){if(t==='auto')d.removeAttribute('data-theme');else d.dataset.theme=t;if(s&&t==='light')d.dataset.skin=s;else d.removeAttribute('data-skin')})}
function pick(cb){
  var o=document.createElement('div');o.className='kit-ov';
  var OP=[['auto','AUTO','ตามเครื่อง','linear-gradient(135deg,#e6e5e1 50%,#1b1b19 50%)','#e2532a'],['light','LIGHT','สว่าง','#e6e5e1','#e2532a'],['dark','DARK','มืด','#1b1b19','#f0683d']].concat(SK.map(function(x){return [x[0],x[1],{red:'แดง',cassette:'เทปคาสเซ็ท',bauhaus:'แม่สี',silver:'อะลูมิเนียม',sage:'เขียวสวน'}[x[0]],x[2],x[3],x[4]]}));
  function cur(){var t=theme(),s=skin();return t==='light'&&s?s:t}
  function draw(){var c=cur();
    o.innerHTML='<div class="kit-sh" role="dialog" aria-label="เลือกสีแอป"><div class="kit-h"><span>COLOR · เลือกสีแอป</span><button class="k-btn kit-x" data-k="x">DONE</button></div>'+
    '<div class="kit-sk">'+OP.map(function(x){return '<button data-k="o" data-v="'+x[0]+'" class="'+(c===x[0]?'on':'')+'"><i style="background:'+x[3]+'"><b style="background:'+x[4]+(x[5]?';box-shadow:12px 0 0 '+x[5]+';margin-left:-12px':'')+'"></b></i>'+x[1]+(x[2]?'<small>'+x[2]+'</small>':'')+'</button>'}).join('')+'</div>'+
    '<p class="kit-n">สกินสีใช้ร่วมกันทุกแอปในเครื่องนี้</p></div>'}
  o.onclick=function(e){var b=e.target.closest('[data-k]');if(e.target===o||(b&&b.dataset.k==='x')){o.remove();return}if(!b)return;
    var v=b.dataset.v;if(v==='auto'||v==='light'||v==='dark'){p('labcafe.theme',v==='auto'?'':v);p('labcafe.skin','')}else{p('labcafe.theme','light');p('labcafe.skin',v)}
    apply();draw();if(cb)cb(theme(),skin())};
  draw();document.body.appendChild(o)}
/* กันหน้าเว็บอื่น (เช่นหน้าตัวอย่าง) เขียนทับโหมดที่เลือกไว้ */
try{new MutationObserver(function(){var t=theme(),s=skin(),w=t==='auto'?null:t,ws=s&&t==='light'?s:null;
  if(w&&D.getAttribute('data-theme')!==w)D.setAttribute('data-theme',w);
  if(D.getAttribute('data-skin')!==ws){if(ws)D.setAttribute('data-skin',ws);else D.removeAttribute('data-skin')}
}).observe(D,{attributes:true,attributeFilter:['data-theme','data-skin']})}catch(e){}
apply();window.KIT={apply:apply,pick:pick,skin:skin,theme:theme};
})();
