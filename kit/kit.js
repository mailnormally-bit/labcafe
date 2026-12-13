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
  function draw(){var t=theme(),s=t==='light'?skin():'';
    o.innerHTML='<div class="kit-sh" role="dialog" aria-label="โหมดสี"><div class="kit-h"><span>COLOR · สี</span><button class="k-btn kit-x" data-k="x">DONE</button></div>'+
    '<div class="kit-lb">LIGHT · โหมดแสง</div><div class="kit-seg k-trk">'+[['auto','AUTO'],['light','LIGHT'],['dark','DARK']].map(function(x){return '<button data-k="t" data-v="'+x[0]+'" class="'+(t===x[0]?'on k-knob':'')+'">'+x[1]+'</button>'}).join('')+'</div>'+
    '<div class="kit-lb">SKIN · สกินสี (โหมดสว่าง)</div><div class="kit-sk">'+
    '<button data-k="s" data-v="" class="'+(t==='light'&&!s?'on':'')+'"><i style="background:#e6e5e1"><b style="background:#e2532a"></b></i>ORIGINAL</button>'+
    SK.map(function(x){return '<button data-k="s" data-v="'+x[0]+'" class="'+(s===x[0]?'on':'')+'"><i style="background:'+x[2]+'"><b style="background:'+x[3]+(x[4]?';box-shadow:12px 0 0 '+x[4]+';margin-left:-12px':'')+'"></b></i>'+x[1]+'</button>'}).join('')+'</div></div>'}
  o.onclick=function(e){var b=e.target.closest('[data-k]');if(e.target===o||(b&&b.dataset.k==='x')){o.remove();return}if(!b)return;
    if(b.dataset.k==='t'){p('labcafe.theme',b.dataset.v==='auto'?'':b.dataset.v);p('labcafe.skin','')}
    else{p('labcafe.theme','light');p('labcafe.skin',b.dataset.v)}
    apply();draw();if(cb)cb(theme(),skin())};
  draw();document.body.appendChild(o)}
apply();window.KIT={apply:apply,pick:pick,skin:skin,theme:theme};
})();
