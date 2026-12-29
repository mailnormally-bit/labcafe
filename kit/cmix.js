/* CMIX (29 ธ.ค. 2026) iPhone ที่ต่ำกว่า iOS 17.5 ไม่รู้จัก light-dark() และต่ำกว่า 16.2 ไม่รู้จัก color-mix() พื้นปุ่ม สี และเงาเลยหายหมด · คำนวณสีให้แทน ทำงานเฉพาะเครื่องที่ไม่รู้จัก */
(function(){
  var OK=function(c){return CSS.supports('color',c)};if(!window.CSS||!CSS.supports)return;var NM=!OK('color-mix(in srgb,red,blue)'),NL=!OK('light-dark(red,blue)');if(!NM&&!NL)return;
  var R=document.documentElement,E=[],P=null,busy=0;
  function end(t,i){for(var n=0;i<t.length;i++){if(t[i]==='(')n++;else if(t[i]===')'&&!--n)return i}return -1}
  function take(){[].forEach.call(document.querySelectorAll('style'),function(s){if(s.cmx)return;s.cmx=1;var t=s.textContent,i,L=[];if(NL)L.push('light-dark(');if(NM)L.push('color-mix(');if(!L.some(function(q){return t.indexOf(q)>=0}))return;
    while((i=Math.max.apply(0,L.map(function(q){return t.lastIndexOf(q)})))>=0){var j=end(t,i+9);if(j<0)break;var x=t.slice(i,j),k=E.indexOf(x);if(k<0)k=E.push(x)-1;t=t.slice(0,i)+'var(--cmx'+k+')'+t.slice(j+1)}s.textContent=t})}
  function split(x){for(var a=[],n=0,b=0,i=0;i<x.length;i++){if(x[i]==='(')n++;else if(x[i]===')')n--;else if(x[i]===','&&!n){a.push(x.slice(b,i).trim());b=i+1}}a.push(x.slice(b).trim());return a}
  function rgba(c){P.style.color='';P.style.color='rgb(1,2,3)';P.style.color=c;var v=getComputedStyle(P).color.match(/[\d.]+/g);if(!v)return null;v=v.map(Number);if(/var\(/.test(c)){P.style.color='rgb(3,2,1)';P.style.setProperty('--cmt',c)}return v.length<4?v.concat(1):v}
  function known(c){var m,r=/var\((--[\w-]+)(,?)/g;while(m=r.exec(c))if(!m[2]&&!getComputedStyle(R).getPropertyValue(m[1]).trim())return 0;return 1}
  function dk(){var c=getComputedStyle(R).colorScheme||'';return /dark/.test(c)&&(!/light/.test(c)||matchMedia('(prefers-color-scheme:dark)').matches)}
  function mix(x){var a=split(x.slice(x.indexOf('(')+1));if(x[0]==='l')return a[dk()?1:0];var q=[1,2].map(function(i){var m=/^(.*?)\s+([\d.]+)%$/.exec(a[i]);return m?[m[1],+m[2]]:[a[i],null]});if(!known(q[0][0])||!known(q[1][0]))return '';
    var p=q[0][1],s=q[1][1];if(p===null)p=s===null?50:100-s;if(s===null)s=100-p;var w=p/(p+s),A=rgba(q[0][0]),B=rgba(q[1][0]);if(!A||!B)return '';
    var o=A[3]*w+B[3]*(1-w),c=[0,1,2].map(function(i){return o?Math.round((A[i]*A[3]*w+B[i]*B[3]*(1-w))/o):0});return 'rgba('+c.join(',')+','+(+o.toFixed(3))+')'}
  function run(){if(busy)return;busy=1;take();if(!P){P=document.createElement('i');P.style.display='none'}if(!P.isConnected)R.appendChild(P);
    for(var n=0;n<4;n++){var ch=0;E.forEach(function(x,k){var v=mix(x);if(v&&R.style.getPropertyValue('--cmx'+k)!==v){R.style.setProperty('--cmx'+k,v);ch=1}});if(!ch)break}busy=0}
  var tm;function soon(){clearTimeout(tm);tm=setTimeout(run,0)}
  run();new MutationObserver(soon).observe(R,{attributes:true,attributeFilter:['class','data-theme','data-skin','data-app','data-pal']});if(document.head)new MutationObserver(soon).observe(document.head,{childList:true});
  document.addEventListener('DOMContentLoaded',run);addEventListener('load',run);try{matchMedia('(prefers-color-scheme:dark)').addEventListener('change',soon)}catch(e){}
})();
