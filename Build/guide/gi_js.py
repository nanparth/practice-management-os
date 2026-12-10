"""Second layer of the interactive guide: further CSS and the whole page script.
gi_page.py holds the base CSS and re-exports CSS (base + CSS2 + animation CSS) and JS from here.
"""

CSS2 = r"""
main{max-width:1320px}
section.solo>*:not(.anim){display:none}   /* test hook: one animation alone at the top of the page */
html.rm,html.rm *{transition:none!important;animation:none!important;scroll-behavior:auto!important}
/* ---------- picture, legend beside it, popover */
.pbody{display:grid;grid-template-columns:minmax(0,1fr) 300px;gap:16px;align-items:start}
.pbody.noside{grid-template-columns:minmax(0,1fr)}
.side{position:sticky;top:10px;align-self:start;max-height:calc(100vh - 20px);overflow:auto}
.side h5{margin:0 0 4px;font-size:12px;text-transform:uppercase;letter-spacing:.05em;color:var(--mute)}
.side .legend,.legend{grid-template-columns:1fr;gap:2px}
.legend li[data-n]{cursor:pointer}
.legend li.act{background:#FDE7DD;box-shadow:inset 3px 0 0 var(--hot)}
.fig{margin:0 0 8px}
.figbar{display:flex;gap:8px;align-items:center;margin:0 0 4px;flex-wrap:wrap;font-size:13px}
.figbar button,.acts button,.linkb{border:1px solid #9aa7b6;background:#fff;border-radius:6px;padding:3px 11px;font-size:13px;font-weight:600;color:var(--navy)}
.figbar button:hover,.acts button:hover,.linkb:hover{background:#eef3f9}
.figbar .tn{color:var(--mute);min-width:52px;text-align:center}
.figbar [hidden]{display:none}
.figwrap{margin-top:0}
.figin{overflow:hidden;padding:12px;border-radius:4px;position:relative}
.figimg{position:relative;transform-origin:0 0;transition:transform .35s ease}
.figimg img{display:block;width:100%;height:auto;cursor:zoom-in}
.hs{outline:0}
.hs:focus-visible{box-shadow:0 0 0 4px rgba(31,58,95,.55)}
.hs.act{box-shadow:0 0 0 4000px rgba(15,23,36,.42);z-index:2;background:transparent}
.hs.act b{box-shadow:0 0 0 3px #fff}
#pop{position:fixed;z-index:95;width:320px;max-width:calc(100vw - 16px);background:#fff;color:var(--ink);border:1.5px solid var(--navy);border-radius:9px;box-shadow:0 8px 28px rgba(15,23,36,.32);padding:10px 12px 10px 12px;font-size:14.5px;line-height:1.42}
#pop[hidden]{display:none}
#pop .pn{display:inline-flex;width:22px;height:22px;border-radius:50%;background:var(--hot);color:#fff;font-weight:800;font-size:12.5px;align-items:center;justify-content:center;margin-right:7px;vertical-align:1px}
#pop .pf{display:flex;justify-content:space-between;gap:8px;margin-top:6px;font-size:11.5px;color:var(--mute)}
#pop .px{border:0;background:transparent;color:var(--navy);font-weight:700;font-size:12px;padding:0}
#pop.gloss{border-color:var(--gold)}
#pop.gloss .gt{font-weight:700;color:var(--navy);display:block;margin-bottom:2px}
#pop.sheet{left:0!important;right:0;top:auto!important;bottom:0;width:auto;max-width:none;border-radius:12px 12px 0 0;border-width:2px 0 0 0;max-height:46vh;overflow:auto;padding:12px 16px 14px;animation:sheetup .18s ease-out}
@keyframes sheetup{from{transform:translateY(40px);opacity:.3}to{transform:none;opacity:1}}
.gl{border-bottom:1.5px dotted var(--gold);cursor:help}
.gl:focus-visible{outline:2px solid var(--navy);outline-offset:1px}
/* zoom with hotspots */
#zoom .zhost{background:#fff;margin:0 auto;box-shadow:0 6px 30px rgba(0,0,0,.5);cursor:default;position:relative;overflow:hidden;padding:12px}
#zoom .zhost img{box-shadow:none}
#zoom p button{margin-left:12px;border:1px solid #fff;background:transparent;color:#fff;border-radius:5px;padding:1px 10px}
.xl-canvas img{transition:opacity .35s}
.xlwin.intapp .xl-title::after{content:attr(data-app)!important}
.xlwin.intapp #xl-books{display:none}
.intapp{position:relative}
.intapp .bar .sk-date{margin-left:auto;background:#fff;color:#111;border-radius:4px;padding:2px 10px}
.sk-ico{display:inline-flex;width:28px;height:26px;border:1px solid rgba(255,255,255,.65);border-radius:4px;align-items:center;justify-content:center;cursor:pointer;background:rgba(255,255,255,.12);color:#fff}
.sk-ico svg{width:16px;height:16px}
.sk-ico.prn{margin-left:18px}
.sk-pop{position:absolute;top:40px;z-index:3;background:#fff;border:1px solid #8a9099;border-radius:6px;box-shadow:0 6px 18px rgba(0,0,0,.28);padding:8px 10px;min-width:210px}
.sk-pop.l{right:74px}.sk-pop.r{right:8px}
.sk-pop b{display:block;font-size:12px;color:#555;margin-bottom:4px}
.sk-pop button{display:block;width:100%;text-align:left;margin:3px 0;border:1px solid #adadad;background:#fff;padding:4px 10px;border-radius:3px;font-size:13px}
.tbar{display:flex;gap:6px;align-items:center;background:#1f2b38;padding:5px 8px;margin-top:10px;border-radius:4px;color:#c9d6e6;font-size:12px}
.tbar button{border:1px solid #5b6b7c;background:#2f3f50;color:#fff;border-radius:4px;padding:2px 12px;font-size:12.5px}
.brw,.fxp{border:1px solid #9aa3ad;background:#fff;min-width:600px;font-family:'Segoe UI',Arial,sans-serif;font-size:13px}
.brw .tabs{background:#dee1e6;padding:6px 8px 0}.brw .tab{display:inline-block;background:#fff;border-radius:8px 8px 0 0;padding:4px 14px;font-size:12.5px}
.brw .addr,.fxp .addr{margin:6px 8px;border:1px solid #c8ccd1;border-radius:14px;padding:4px 12px;font-family:Consolas,'Courier New',monospace;font-size:12.5px;cursor:text;overflow:hidden;white-space:nowrap;text-overflow:ellipsis}
.fxp .addr{border-radius:3px}
.addr.sel span{background:#b5d5ff}
.brw .page{padding:6px 14px 10px;border-top:1px solid #e1e4e8;max-height:250px;overflow:auto}
.brw .page h6{margin:4px 0;font-size:15px}.brw .page p{margin:0 0 5px;font-size:12.5px}.brw .page .sub2{font-weight:700;border-bottom:1px solid #e1e4e8;padding-bottom:4px}
.fxp .ftitle{background:#f3f3f3;padding:5px 10px;font-weight:600;border-bottom:1px solid #d6d6d6}
.fxp .flist{padding:6px 8px;min-height:120px}
.frow{display:flex;gap:8px;align-items:center;padding:5px 8px;border-radius:3px;cursor:pointer}
.frow small{color:#6b7280;margin-left:auto}
.frow.sel{background:#cce4ff;outline:1px solid #7ab3f0}.frow.dim{color:#777;cursor:default}
.fic{width:14px;height:17px;border:1.5px solid #5b6b7c;border-radius:2px;background:#fff;flex:none}.fic.d{background:#e9c46a;border-color:#b08c2c;height:12px;width:17px}
#zoom .zhost .figimg img{cursor:default}
/* actions under a step */
.acts{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin:6px 0 8px}
.acts .w{background:var(--navy);color:#fff;border-color:var(--navy)}
.acts .w:hover{background:#2a4d7c}
.acts small{color:var(--mute);font-size:12px}
.panel>header{position:relative;padding-right:96px}
.linkb{position:absolute;right:0;top:2px;font-size:12px;padding:2px 9px}
.linkb.done{background:var(--xl);color:#fff;border-color:var(--xl)}
.ba{margin:4px 0 10px}
.ba[hidden]{display:none}
.ba-in{position:relative;border:1px solid #9aa7b6;border-radius:4px;overflow:hidden;--p:50%;background:#fff}
.ba-in img{display:block;width:100%;height:auto;user-select:none;-webkit-user-drag:none}
.ba-in .ba-b{position:absolute;left:0;top:0;clip-path:inset(0 calc(100% - var(--p)) 0 0)}
.ba-line{position:absolute;top:0;bottom:0;left:var(--p);width:3px;margin-left:-1.5px;background:var(--hot);pointer-events:none}
.ba-line::after{content:"";position:absolute;top:50%;left:50%;width:30px;height:30px;margin:-15px 0 0 -15px;border-radius:50%;background:var(--hot);border:2px solid #fff;box-shadow:0 1px 5px rgba(0,0,0,.4)}
.ba-in input{position:absolute;inset:0;width:100%;height:100%;opacity:0;cursor:ew-resize;margin:0}
.ba-in input:focus-visible+.ba-line{outline:3px solid var(--navy)}
.ba-tag{position:absolute;top:6px;background:rgba(31,58,95,.9);color:#fff;font-size:11.5px;font-weight:700;border-radius:8px;padding:1px 9px;pointer-events:none}
.ba-tag.l{left:6px}.ba-tag.r{right:6px;background:rgba(16,124,65,.92)}
.inl{margin:0 0 10px}
.inl[hidden]{display:none}
.panel.playing .pbody,.panel.playing .acts{display:none}
/* ---------- stage: inline mode, watch mode, real captures without the drawn Excel frame */
#stage.inline{position:relative;inset:auto;height:min(660px,calc(100vh - 40px));min-height:480px;border:2px solid var(--navy);border-radius:8px;overflow:hidden;z-index:1}
#stage.inline #done{display:none}
#cur{position:absolute;left:0;top:0;width:22px;height:22px;z-index:12;pointer-events:none;transition:transform .55s cubic-bezier(.3,.1,.2,1);will-change:transform}
#cur[hidden],#keycap[hidden],#rip[hidden]{display:none}
#cur svg{width:22px;height:22px;filter:drop-shadow(0 1px 2px rgba(0,0,0,.45))}
#rip{position:absolute;left:0;top:0;width:34px;height:34px;margin:-17px 0 0 -17px;border-radius:50%;border:3px solid var(--hot);z-index:11;pointer-events:none;animation:rip .5s ease-out}
@keyframes rip{from{transform:scale(.2);opacity:1}to{transform:scale(1.5);opacity:0}}
#keycap{position:absolute;left:50%;top:42%;transform:translate(-50%,-50%);z-index:12;background:rgba(27,42,61,.94);color:#fff;border-radius:10px;padding:10px 20px;font-size:22px;font-weight:700;letter-spacing:.02em;pointer-events:none}
#keycap small{display:block;font-size:11.5px;font-weight:400;color:#c9d6e6;text-align:center}
.st-note{font-size:12px;color:#dce6f0;font-weight:400}
.coach .who.watch{background:var(--navy);color:#fff}
.coach .who.ok{background:var(--xl);color:#fff}
#coach-list{margin:4px 0 0 18px;padding:0;font-size:13.5px;max-height:120px;overflow:auto}
.xlwin.real .xl-title{background:#eef1f5;color:#44505c;border-bottom:1px solid #d5dbe3}
.xlwin.real .xl-title::before{content:"Practice controls";font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:#5b6770}
.xlwin.real .xl-title .x,.xlwin.real .xl-auto,.xlwin.real .saved{display:none}
.xlwin.real #xl-books button{background:#fff;color:#1F3A5F;border:1px solid #9aa7b6;border-radius:12px}
.xlwin.real #xl-books button.on{background:var(--navy);color:#fff;border-color:var(--navy)}
.xlwin.real .xl-ribbon{position:absolute;right:8px;top:2px;background:transparent;border:0;padding:0;z-index:2}
.xlwin.real .xl-ribbon span{display:none}
.xlwin.real .xl-fx{display:none}
.xlwin.real .xl-tabs{order:-1;background:#eef1f5;border:0;border-bottom:1px solid #d5dbe3;padding:3px 8px;gap:4px;align-items:center}
.xlwin.real .xl-tabs::before{content:"Go to sheet:";font-size:11.5px;color:#5b6770;margin-right:4px}
.xlwin.real .xl-tabs button{border:1px solid #c3cad3;border-radius:11px;padding:0 9px;background:#fff;font-size:12px;color:#44505c}
.xlwin.real .xl-tabs button.on{background:#dce6f0;color:var(--navy);border-color:#9db4cf;font-weight:700}
.xlwin.real .xl-title{order:-2}
.xlwin.real .xl-status #xl-stat{visibility:hidden}
/* ---------- navigation aids */
#search{margin:10px 12px 6px;position:relative}
#search input{width:100%;border:1px solid rgba(255,255,255,.35);background:rgba(255,255,255,.12);color:#fff;border-radius:7px;padding:6px 9px;font:inherit;font-size:13.5px}
#search input::placeholder{color:#c9d6e6}
#search input:focus{outline:2px solid var(--gold);background:rgba(255,255,255,.2)}
#sr{position:fixed;left:12px;top:118px;width:460px;max-width:calc(100vw - 24px);max-height:70vh;overflow:auto;background:#fff;color:var(--ink);border:1.5px solid var(--navy);border-radius:9px;box-shadow:0 10px 30px rgba(15,23,36,.35);z-index:60}
#sr[hidden]{display:none}
#sr a{display:block;padding:7px 12px;border-bottom:1px solid #edf0f3;color:var(--ink);text-decoration:none;font-size:14px;border-left:0}
#sr a:hover,#sr a.on{background:#FFF4C2}
#sr a b{color:var(--navy)}
#sr a small{display:block;color:var(--mute);font-size:12px}
#sr .none{padding:10px 12px;color:var(--mute);font-size:14px}
#nav a{position:relative}
#nav a .pg{position:absolute;left:44px;right:14px;bottom:3px;height:3px;border-radius:2px;background:rgba(255,255,255,.14);overflow:hidden}
#nav a .pg i{display:block;height:100%;width:0;background:var(--gold);border-radius:2px;font-style:normal}
#nav .foot a{display:inline;padding:0;color:#fff;text-decoration:underline;border:0;font-size:11.5px}
.pathrow{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:8px 0}
.pathb{text-align:left;border:1.5px solid var(--navy);background:#fff;border-radius:8px;padding:9px 12px;color:var(--ink)}
.pathb b{display:block;color:var(--navy);font-size:15.5px}
.pathb span{font-size:13px;color:var(--mute)}
.pathb:hover{background:#f3f7fb}
.pathb.on{background:var(--navy);border-color:var(--navy)}
.pathb.on b,.pathb.on span{color:#fff}
.route{display:none;background:#fff;border:1px solid var(--line);border-left:5px solid var(--gold);border-radius:8px;padding:10px 14px;margin:8px 0}
.route.on{display:block}
.route-head{display:flex;gap:12px;align-items:center;flex-wrap:wrap}
.route-head .meter{flex:1;max-width:260px;height:8px;background:#d5dbe3;border-radius:4px;overflow:hidden}
.route-head .meter i{display:block;height:100%;background:var(--xl);width:0}
.route-n{font-size:13px;color:var(--mute)}
.route ol{margin:6px 0 0 4px;padding:0;list-style:none;counter-reset:rt}
.route li{counter-increment:rt;padding:2px 0}
.route li label{display:flex;gap:8px;align-items:center}
.route li label::before{content:counter(rt) ".";color:var(--mute);min-width:22px;text-align:right;font-size:13px}
.route input{width:17px;height:17px;accent-color:var(--xl)}
.route li.done a{color:#4b5a67;text-decoration:line-through}
.route li.next a{font-weight:700}
@media screen and (max-width:980px){
  .pbody{grid-template-columns:minmax(0,1fr)}
  .side{position:static;max-height:none}
  .pathrow{grid-template-columns:1fr 1fr}
  #search{flex:1;min-width:180px;margin:6px 10px}
  #sr{top:96px}
  #nav a .pg{display:none}
  #stage.inline{height:auto;min-height:0}
}
@media print{
  .pbody{display:block}
  .side{position:static;max-height:none;overflow:visible}
  .side h5,.figbar,.acts,.ba,.inl,#pop,#search,#sr,.linkb,.pathrow,#cur{display:none!important}
  .route{display:none!important}
  .figimg{transform:none!important}
  .figin{padding:10px}
  .hs.act{box-shadow:0 0 0 1.5px rgba(255,255,255,.85)}
  .route{display:block!important;break-inside:avoid}
  .route input{display:none}
  .anim{break-inside:avoid;border-width:1px}
  .ab.over{background:#e3c96a!important}
  .gl{border:0}
  .panel>header{padding-right:0}
}
"""

JS = r"""
(function(){
'use strict';
var IM=JSON.parse(document.getElementById('imgs').textContent);
var DATA=JSON.parse(document.getElementById('data').textContent);
function $(s,r){return (r||document).querySelector(s)}
function $$(s,r){return Array.prototype.slice.call((r||document).querySelectorAll(s))}
function store(k,v){try{if(v===undefined){return JSON.parse(window.localStorage.getItem(k)||'null')}window.localStorage.setItem(k,JSON.stringify(v))}catch(e){return null}}
var RM=false;try{RM=window.matchMedia('(prefers-reduced-motion: reduce)').matches}catch(e){}
if(/:still(:|$)/.test(location.hash))RM=true;            /* test hook: behave as if motion is reduced */
if(RM)document.documentElement.classList.add('rm');
function setImgs(r){$$('img[data-i]',r).forEach(function(im){if(!im.getAttribute('src'))im.src=IM[im.getAttribute('data-i')]})}
setImgs(document);
function narrow(){return window.innerWidth<=820}

/* ---------- sections and routing */
var secs=$$('main > section'),links=$$('#nav > a'),curDeck=null,curSec='start';
function show(id){
  curSec=id;
  secs.forEach(function(s){s.classList.toggle('on',s.id===id)});
  links.forEach(function(a){a.classList.toggle('on',a.getAttribute('href')==='#'+id)});
  curDeck=$('#'+id+' .deck');
  $$('#'+id+' .deck').forEach(function(d){if(d._mark)d._mark()});
  var v=store('pmos-guide-visited')||{};if(!v[id]){v[id]=1;store('pmos-guide-visited',v)}
  paintNav();
}
function route(){
  var raw=location.hash.replace(/^#/,''),p=raw.split(':');
  closePop();
  if(p[0]==='selftest'){show('practice');selftest();return}
  if(p[0]==='practice'&&p[1]&&DATA.drills[p[1]]&&!DATA.drills[p[1]].mini){
    closeStage(true);show('practice');routeTick(raw);openDrill(p[1],parseInt(p[2]||'0',10)||0);
    if(p[3]&&p[3]!=='still'){box.value=decodeURIComponent(p[3]);send()}   /* test hook: type this and send it */
    return}
  closeStage(true);
  var el=document.getElementById(p[0]);
  var id=el&&el.tagName==='SECTION'?p[0]:'start';
  show(id);routeTick(raw);
  var a=p[1]||'',opt=p[3]||'';
  if(!a){window.scrollTo(0,0);return}
  if(id==='fix'&&/^fix\d+$/.test(a)){pickFix(a);var fx=document.getElementById(a);if(fx)fx.scrollIntoView({block:'center'});return}
  if(a.indexOf('anim-')===0){var an=document.getElementById(a);if(an){if(/:solo/.test(raw)){$$('.anim').forEach(function(x){x.style.display=x===an?'':'none'});el.classList.add('solo');window.scrollTo(0,0)}else an.scrollIntoView({block:'center'});if(p[2]&&an._set)an._set(parseInt(p[2],10))}return}
  if(a.indexOf('path=')===0){choosePath(a.slice(5));return}
  if(a.indexOf('q=')===0){var si=$('#search input');si.value=decodeURIComponent(a.slice(2));doSearch();return}
  if(a.indexOf('gl=')===0){var g=$$('.gl').filter(function(x){return x.getAttribute('data-g')===decodeURIComponent(a.slice(3))&&x.offsetParent})[0];if(g){g.scrollIntoView({block:'center'});openPop(g,true)}return}
  if(a==='glossary'){var gg=document.getElementById('glossary');if(gg)gg.scrollIntoView();return}
  var d=document.getElementById('deck-'+a);
  if(d&&d._go){
    d._go(parseInt(p[2]||'1',10)-1);curDeck=d;d.scrollIntoView();
    if(opt)setTimeout(function(){panelOpt(d,opt)},RM?0:60);
  }
}
function panelOpt(d,opt){
  var pn=$('.panel.on',d);if(!pn)return;
  var kv=opt.split('='),k=kv[0],v=kv[1],fig=$('.fig',pn);
  function hsN(n){return $$('.figimg .hs',pn).filter(function(h){return h.getAttribute('data-n')===String(n)})[0]}
  if(k==='hot'||k==='pin'){var h=hsN(v);if(h){h.scrollIntoView({block:'center'});openPop(h,k==='pin')}}
  else if(k==='tour'&&fig){tourGo(fig,parseInt(v||'1',10)-1)}
  else if(k==='zoom'&&fig){openZoom(fig);if(v){var zh=$$('#zoom .hs').filter(function(h){return h.getAttribute('data-n')===v})[0];if(zh)openPop(zh,true)}}
  else if(k==='ba'){var b=$('.ba',pn);if(b){b.hidden=false;if(v)setBa(b,parseInt(v,10));b.scrollIntoView({block:'center'})}}
  else if(k==='try'||k==='watch'||k==='watchend'||k==='watchgo'){
    var btn=$('.acts [data-drill]',pn);if(!btn)return;
    if(k==='try'){startInline(pn,btn,false)}
    else if(k==='watchgo'){startInline(pn,btn,true)}
    else{startInline(pn,btn,true,{upto:k==='watchend'?-1:parseInt(v||'0',10)})}
  }
}
window.addEventListener('hashchange',route);

/* ---------- walkthrough decks, progress, copy link */
function seenAll(){return store('pmos-guide-seen')||{}}
function paintNav(){
  var seen=seenAll(),vis=store('pmos-guide-visited')||{};
  links.forEach(function(a){
    var id=a.getAttribute('href').slice(1),sec=document.getElementById(id),tot=0,got=0;
    $$('.deck',sec).forEach(function(d){var n=$$('.panel',d).length;tot+=n;got+=Math.min(n,Object.keys(seen[d.id]||{}).length)});
    if(!tot){tot=1;got=vis[id]?1:0}
    var pg=$('.pg',a);if(!pg){pg=document.createElement('span');pg.className='pg';pg.innerHTML='<i></i>';a.appendChild(pg)}
    pg.firstChild.style.width=(100*got/tot)+'%';pg.title=got+' of '+tot+' steps seen';
  });
}
$$('.deck').forEach(function(d){
  var ps=$$('.panel',d),i=0,cnt=$('.count',d),prev=$('.prev',d),next=$('.next',d),dots=$('.dots',d);
  ps.forEach(function(p,k){var b=document.createElement('button');b.title=p.getAttribute('data-title')||('Step '+(k+1));b.setAttribute('aria-label',b.title);b.onclick=function(){go(k)};dots.appendChild(b)});
  function go(n){
    var was=i;i=Math.max(0,Math.min(ps.length-1,n));
    closePop();if(S&&S.inline&&ps.indexOf(S.panel)!==i)closeStage(true);
    $$('.fig',ps[was]).forEach(function(f){if(f._t!==undefined)tourEnd(f)});
    var all=seenAll(),mine=all[d.id]||{};
    if(d._live){mine[i]=1;all[d.id]=mine;store('pmos-guide-seen',all)}
    ps.forEach(function(p,k){p.classList.toggle('on',k===i)});
    $$('button',dots).forEach(function(b,k){b.classList.toggle('on',k===i);b.classList.toggle('seen',!!mine[k]&&k!==i)});
    cnt.textContent=(i+1)+' / '+ps.length;prev.disabled=i===0;next.disabled=i===ps.length-1;
    paintNav();
  }
  prev.onclick=function(){d._live=1;go(i-1)};next.onclick=function(){d._live=1;go(i+1)};
  d.addEventListener('mouseenter',function(){curDeck=d});d.addEventListener('click',function(){curDeck=d;d._live=1});
  d._go=function(n){d._live=1;go(n)};d._step=function(k){d._live=1;go(i+k)};d._i=function(){return i};
  d._mark=function(){var all=seenAll(),mine=all[d.id]||{};if(!mine[i]){mine[i]=1;all[d.id]=mine;store('pmos-guide-seen',all)}};
  var st=seenAll()[d.id]||{};i=0;ps.forEach(function(p,k){p.classList.toggle('on',k===0)});
  $$('button',dots).forEach(function(b,k){b.classList.toggle('on',k===0);b.classList.toggle('seen',!!st[k]&&k!==0)});
  cnt.textContent='1 / '+ps.length;prev.disabled=true;next.disabled=ps.length<2;
});
function stepHash(pn){var d=pn.closest('.deck');return pn.closest('section').id+':'+d.id.replace(/^deck-/,'')+':'+($$('.panel',d).indexOf(pn)+1)}

/* ---------- copy */
function copyText(txt,btn){
  function ok(){if(!btn)return;var o=btn.textContent;btn.textContent='Copied';btn.classList.add('done');setTimeout(function(){btn.textContent=o;btn.classList.remove('done')},1400)}
  function fallback(){
    var ta=document.createElement('textarea');ta.value=txt;ta.setAttribute('readonly','');ta.style.position='fixed';ta.style.left='-9999px';document.body.appendChild(ta);ta.select();
    try{document.execCommand('copy');ok()}catch(e){if(btn){btn.textContent='Select the text and press Ctrl+C'}}
    document.body.removeChild(ta);
  }
  try{if(navigator.clipboard&&window.isSecureContext){navigator.clipboard.writeText(txt).then(ok,fallback);return}}catch(e){}
  fallback();
}
document.addEventListener('click',function(ev){
  var b=ev.target.closest&&ev.target.closest('[data-copy],[data-copy-from],.linkb');if(!b)return;
  if(b.classList.contains('linkb')){copyText(location.href.split('#')[0]+'#'+stepHash(b.closest('.panel')),b);return}
  var txt=b.getAttribute('data-copy');if(txt===null){var el=document.getElementById(b.getAttribute('data-copy-from'));txt=el?el.textContent:''}
  copyText(txt,b);
});

/* ---------- hotspot popovers, spotlight, legend linking, tour, zoom */
var pop=$('#pop'),P=null;   /* P = {el, pinned} */
function legendOf(h){var f=h.getAttribute('data-fig'),n=h.getAttribute('data-n');return $('.legend[data-fig="'+f+'"] li[data-n="'+n+'"]')}
function hsOf(li){var f=li.parentNode.getAttribute('data-fig'),n=li.getAttribute('data-n');
  var all=$$('.hs[data-fig="'+f+'"]').filter(function(h){return h.getAttribute('data-n')===n});
  var z=all.filter(function(h){return h.closest('#zoom')})[0];return (!zoom.hidden&&z)||all.filter(function(h){return !h.closest('#zoom')})[0]}
function visRect(el){
  var r=el.getBoundingClientRect(),c=el.closest('.figin,.zhost'),x0=r.left,y0=r.top,x1=r.right,y1=r.bottom;
  if(c){var k=c.getBoundingClientRect();x0=Math.max(x0,k.left);y0=Math.max(y0,k.top);x1=Math.min(x1,k.right);y1=Math.min(y1,k.bottom)}
  x0=Math.max(0,x0);y0=Math.max(0,y0);x1=Math.min(window.innerWidth,x1);y1=Math.min(window.innerHeight,y1);
  return {left:x0,top:y0,right:Math.max(x0,x1),bottom:Math.max(y0,y1)};
}
function place(){
  if(!P)return;var el=P.el,vw=window.innerWidth,vh=window.innerHeight,m=8;
  pop.classList.toggle('sheet',narrow());
  if(narrow()){
    pop.style.left='0px';pop.style.top='';
    pop.style.maxHeight='';var t0=visRect(el),ph0=pop.offsetHeight;
    if(t0.bottom>vh-ph0-6&&!P.moved){P.moved=1;window.scrollBy({left:0,top:Math.min(t0.bottom-(vh-ph0-10),Math.max(0,t0.top-10)),behavior:'instant'});t0=visRect(el)}
    if(t0.bottom>vh-ph0-2)pop.style.maxHeight=Math.max(84,vh-t0.bottom-6)+'px';
    return}
  var t=visRect(el),pw=pop.offsetWidth,ph=pop.offsetHeight,g=el.classList.contains('hs')?15:8;
  function cl(v,a,b){return Math.max(a,Math.min(b,v))}
  var c=[
    ['above',cl(t.left-4,m,vw-pw-m),t.top-ph-g],
    ['left',t.left-pw-g,cl(t.top-4,m,vh-ph-m)],
    ['below',cl(t.left-4,m,vw-pw-m),t.bottom+g],
    ['right',t.right+g,cl(t.top-4,m,vh-ph-m)]],best=null,k;
  for(k=0;k<c.length;k++){var x=c[k][1],y=c[k][2];if(x>=m&&y>=m&&x+pw<=vw-m&&y+ph<=vh-m){best=c[k];break}}
  if(!best){   /* no side is free: take the roomiest side and stay inside the window */
    var room=[['above',t.top],['below',vh-t.bottom],['left',t.left],['right',vw-t.right]].sort(function(a,b){return b[1]-a[1]})[0][0];
    best=c.filter(function(q){return q[0]===room})[0];best=[best[0],cl(best[1],m,vw-pw-m),cl(best[2],m,vh-ph-m)];
  }
  pop.style.left=Math.round(best[1])+'px';pop.style.top=Math.round(best[2])+'px';pop.setAttribute('data-side',best[0]);
}
function openPop(el,pin){
  if(P&&P.pinned&&!pin&&P.el!==el)return;
  if(P&&P.el!==el)closePop(pin&&el.classList.contains('hs')&&figOf(el)===P.zoomed);
  var html,isG=el.classList.contains('gl');
  if(isG){var term=el.getAttribute('data-g');html='<span class="gt">'+term+'</span>'+DATA.gloss[term]}
  else{var li=legendOf(el);if(!li)return;html='<span class="pn">'+el.getAttribute('data-n')+'</span>'+$('span',li).innerHTML;li.classList.add('act');
    el.classList.add('act');if(li.scrollIntoView&&li.closest('.side')){var s=li.closest('.side');if(li.offsetTop<s.scrollTop||li.offsetTop+li.offsetHeight>s.scrollTop+s.clientHeight)s.scrollTop=Math.max(0,li.offsetTop-20)}}
  P={el:el,pinned:!!pin};
  pop.className=isG?'gloss':'';
  pop.innerHTML=html+'<div class="pf"><span>'+(pin?'Pinned. Esc or a click elsewhere closes it.':'Click to keep this open.')+'</span>'+(pin?'<button class="px" aria-label="Close">Close</button>':'')+'</div>';
  pop.style.maxHeight='';pop.hidden=false;el.setAttribute('aria-describedby','pop');place();
  if(pin&&!isG&&!el.closest('#zoom')){var f=figOf(el);
    if(f&&focusFig(f,el)){P.zoomed=f;if(!instant()){var me=P;pop.style.visibility='hidden';setTimeout(function(){if(P===me){pop.style.visibility='';P.moved=0;place()}},370)}else{P.moved=0;place()}}
    else if(f&&$('.figimg',f).style.transform)P.zoomed=f}
}
function instant(){return RM||document.documentElement.classList.contains('rm')}
function closePop(keepZoom){
  if(!P)return;var el=P.el;el.classList.remove('act');el.removeAttribute('aria-describedby');
  var li=el.classList.contains('hs')&&legendOf(el);if(li)li.classList.remove('act');
  var z=P.zoomed;P=null;pop.hidden=true;pop.style.visibility='';
  if(z&&z._t===undefined&&!keepZoom)unfocusFig(z);
}
function figOf(h){return document.getElementById(h.getAttribute('data-fig'))}
document.addEventListener('mouseover',function(ev){
  var t=ev.target.closest&&ev.target.closest('.hs,.legend li[data-n],.gl');if(!t)return;
  if(t.closest('#pop'))return;
  if(t.tagName==='LI'){t=hsOf(t);if(!t)return}
  openPop(t,false);
});
document.addEventListener('mouseout',function(ev){
  var t=ev.target.closest&&ev.target.closest('.hs,.legend li[data-n],.gl');if(!t||!P||P.pinned)return;
  var to=ev.relatedTarget;if(to&&to.closest&&(to.closest('.hs,.legend li[data-n],.gl')===t))return;
  closePop();
});
document.addEventListener('focusin',function(ev){var t=ev.target;if(t.classList&&(t.classList.contains('hs')||t.classList.contains('gl')))openPop(t,false)});
document.addEventListener('focusout',function(ev){var t=ev.target;if(P&&!P.pinned&&P.el===t)closePop()});
document.addEventListener('click',function(ev){
  var t=ev.target;if(!t.closest)return;
  if(t.closest('#pop')){if(t.closest('.px'))closePop();return}
  var h=t.closest('.hs,.gl'),li=t.closest('.legend li[data-n]');
  if(li&&!h){h=hsOf(li);if(h){var r=h.getBoundingClientRect();if(r.top<60||r.bottom>window.innerHeight-60)h.scrollIntoView({block:'center'})}}
  if(h){ev.stopPropagation();
    var f=h.classList.contains('hs')&&figOf(h);
    if(f&&f._t!==undefined&&!h.closest('#zoom')){tourGo(f,$$('.figimg .hs',f).indexOf(h));return}
    if(P&&P.el===h&&P.pinned){closePop();return}
    closePop();openPop(h,true);return}
  if(P&&P.pinned&&!t.closest('.figbar'))closePop();
},true);
window.addEventListener('scroll',function(){if(P){if(narrow())return;place()}},true);
window.addEventListener('resize',function(){if(P)place()});
function focusFig(fig,h){   /* zoom the picture so the numbered area is readable; returns true if it moved */
  var fi=$('.figin',fig),im=$('.figimg',fig);if(!fi||!im)return false;
  var old=im.style.transform;im.style.transition='none';im.style.transform='none';
  var W0=im.offsetWidth,H0=im.offsetHeight;
  if(!fi.style.height)fi.style.height=fi.offsetHeight+'px';
  var bx=h.offsetLeft,by=h.offsetTop,bw=h.offsetWidth,bh=h.offsetHeight,nat=parseFloat(fig.getAttribute('data-dw'))||W0;
  var want=Math.min(2.6,Math.max(1,nat*1.15/W0)),s=Math.min(want,Math.max(1,H0*0.92/bh));
  if(bw*s>W0*0.96)s=Math.max(1,Math.min(s,W0/(0.68*bw)));
  if(s<1.08)s=1;
  var tx=bw*s>W0*0.96?10-bx*s:W0/2-(bx+bw/2)*s,ty=H0/2-(by+bh/2)*s;
  tx=Math.min(0,Math.max(W0-W0*s,tx));ty=Math.min(0,Math.max(H0-H0*s,ty));
  var t=s===1?'':'translate('+tx.toFixed(1)+'px,'+ty.toFixed(1)+'px) scale('+s.toFixed(3)+')';
  im.style.transform=old;void im.offsetWidth;im.style.transition='';
  im.style.transform=t;if(!t&&fig._t===undefined)fi.style.height='';
  return t!==old;
}
function unfocusFig(fig){var im=$('.figimg',fig);if(!im)return;im.style.transform='';if(fig._t===undefined)$('.figin',fig).style.height=''}
function tourGo(fig,k){
  var hs=$$('.figimg .hs',fig);if(!hs.length)return;
  k=((k%hs.length)+hs.length)%hs.length;fig._t=k;var h=hs[k];
  $('.tour-b',fig).hidden=true;$('.tourctl',fig).hidden=false;$('.tn',fig).textContent=(k+1)+' of '+hs.length;
  var r=fig.getBoundingClientRect();if(r.top<8||r.bottom>window.innerHeight)fig.scrollIntoView({block:r.height>window.innerHeight-20?'start':'center'});
  openPop(h,true);
}
function tourEnd(fig){
  delete fig._t;closePop();unfocusFig(fig);
  $('.tour-b',fig).hidden=false;$('.tourctl',fig).hidden=true;
}
var zoom=$('#zoom');
function openZoom(fig){
  closePop();var im=$('.figimg',fig);if(!im)return;
  var host=$('.zhost',zoom);host.innerHTML='';var c=im.cloneNode(true);c.style.transform='';host.appendChild(c);
  host.style.width=Math.min(parseFloat(fig.getAttribute('data-zw'))||1400,Math.max(600,window.innerWidth-60))+'px';
  zoom.hidden=false;zoom.scrollTop=0;
}
function closeZoom(){if(zoom.hidden)return;closePop();zoom.hidden=true;$('.zhost',zoom).innerHTML=''}
zoom.addEventListener('click',function(ev){if(ev.target.closest('.hs'))return;if(!ev.target.closest('.zhost'))closeZoom()});
document.addEventListener('click',function(ev){
  var t=ev.target;if(!t.closest)return;
  var fig=t.closest('.fig');
  if(t.closest('.zoom-b')||(t.tagName==='IMG'&&t.closest('.figimg')&&!t.closest('#zoom')&&fig&&fig._t===undefined)){openZoom(fig);return}
  if(t.closest('.tour-b')){tourGo(fig,0);return}
  if(t.closest('.t-next')){tourGo(fig,fig._t+1);return}
  if(t.closest('.t-prev')){tourGo(fig,fig._t-1);return}
  if(t.closest('.t-end')){tourEnd(fig);return}
  var bb=t.closest('.ba-b-btn');if(bb){var ba=$('.ba',bb.closest('.panel'));ba.hidden=!ba.hidden;if(!ba.hidden)ba.scrollIntoView({block:'nearest'});return}
  var ab=t.closest('.acts [data-drill]');if(ab){startInline(ab.closest('.panel'),ab,ab.classList.contains('w'));return}
});
function setBa(b,v){$('.ba-in',b).style.setProperty('--p',v+'%');$('input',b).value=v}
document.addEventListener('input',function(ev){var t=ev.target;if(t.closest&&t.closest('.ba-in'))t.closest('.ba-in').style.setProperty('--p',t.value+'%')});

/* ---------- checklist */
(function(){
  var KEY='pmos-guide-setup',st=store(KEY)||{},boxes=$$('[data-ck]');
  function paint(){var n=0;boxes.forEach(function(b){b.checked=!!st[b.getAttribute('data-ck')];b.closest('li').classList.toggle('done',b.checked);if(b.checked)n++});
    var m=$('#ck-count');if(m)m.textContent=n+' of '+boxes.length+' done';var bar=$('#ck-meter');if(bar)bar.style.width=(boxes.length?100*n/boxes.length:0)+'%'}
  boxes.forEach(function(b){b.addEventListener('change',function(){st[b.getAttribute('data-ck')]=b.checked;store(KEY,st);paint()})});
  var r=$('#ck-reset');if(r)r.onclick=function(){st={};store(KEY,st);paint()};
  paint();
})();

/* ---------- path chooser */
var RT=store('pmos-guide-route')||{path:'',done:{}};if(!RT.done)RT.done={};
function paintRoute(){
  $$('.pathb').forEach(function(b){b.classList.toggle('on',b.getAttribute('data-path')===RT.path)});
  $$('.route').forEach(function(r){
    var on=r.getAttribute('data-route')===RT.path;r.classList.toggle('on',on);
    var bs=$$('input',r),n=0,nx=false;
    bs.forEach(function(b){b.checked=!!RT.done[b.getAttribute('data-rt')];var li=b.closest('li');li.classList.toggle('done',b.checked);li.classList.remove('next');if(b.checked)n++;else if(!nx){nx=true;li.classList.add('next')}});
    $('.route-n',r).textContent=n+' of '+bs.length+' done';$('.meter i',r).style.width=(100*n/bs.length)+'%';
    if(on){var f=$('#route-foot');if(f){var nl=$('li.next a',r);f.innerHTML='Your route: '+n+' of '+bs.length+'. '+(nl?'<a href="#'+nl.getAttribute('href').slice(1)+'">Next step</a>':'<a href="#start">Done</a>')}}
  });
  if(!RT.path||RT.path==='browse'){var f2=$('#route-foot');if(f2)f2.innerHTML=''}
}
function choosePath(p){RT.path=p;store('pmos-guide-route',RT);paintRoute()}
function routeTick(raw){
  if(!RT.path)return;var base=raw.split(':').slice(0,3).join(':'),hit=false;
  $$('.route[data-route="'+RT.path+'"] input').forEach(function(b){var h=b.getAttribute('data-h');if(h===base||h===raw){RT.done[b.getAttribute('data-rt')]=1;hit=true}});
  if(hit){store('pmos-guide-route',RT);paintRoute()}
}
$$('.pathb').forEach(function(b){b.onclick=function(){choosePath(b.getAttribute('data-path'))}});
$$('.route input').forEach(function(b){b.addEventListener('change',function(){if(b.checked)RT.done[b.getAttribute('data-rt')]=1;else delete RT.done[b.getAttribute('data-rt')];store('pmos-guide-route',RT);paintRoute()})});

/* ---------- search */
var sr=$('#sr');
function doSearch(){
  var q=$('#search input').value.toLowerCase().trim();
  if(q.length<2){sr.hidden=true;return}
  var ws=q.split(/\s+/),hits=[];
  DATA.search.forEach(function(e){
    var t=e[1].toLowerCase(),x=e[3],sc=0,ok=true;
    ws.forEach(function(w){var a=t.indexOf(w)>=0,b=x.indexOf(w)>=0;if(!a&&!b)ok=false;sc+=a?3:1});
    if(ok)hits.push([sc,e]);
  });
  hits.sort(function(a,b){return b[0]-a[0]});
  sr.innerHTML=hits.length?hits.slice(0,14).map(function(h,k){var e=h[1],x=e[3],i=x.indexOf(ws[0]),sn=i<0?'':x.slice(Math.max(0,i-30),i+70);
    return '<a href="#'+e[0]+'"'+(k?'':' class="on"')+'><b></b><small></small></a>'}).join(''):'<div class="none">Nothing found. Try one plain word, for example: paste.</div>';
  $$('a',sr).forEach(function(a,k){var e=hits[k][1],x=e[3],i=x.indexOf(ws[0]);$('b',a).textContent=e[1];$('small',a).textContent=e[2]+(i>=0?': ...'+x.slice(Math.max(0,i-28),i+64)+'...':'')});
  var ir=$('#search input').getBoundingClientRect();sr.style.top=Math.round(ir.bottom+4)+'px';sr.style.left=Math.max(8,Math.round(ir.left))+'px';
  sr.hidden=false;sr._n=hits.length;
}
(function(){
  var si=$('#search input');if(!si)return;
  si.addEventListener('input',doSearch);si.addEventListener('focus',doSearch);
  si.addEventListener('keydown',function(ev){
    if(ev.key==='Escape'){si.value='';sr.hidden=true;si.blur()}
    else if(ev.key==='Enter'){var a=$('a.on',sr)||$('a',sr);if(a){location.hash=a.getAttribute('href');sr.hidden=true}}
    else if(ev.key==='ArrowDown'||ev.key==='ArrowUp'){var as=$$('a',sr),i=as.indexOf($('a.on',sr));if(!as.length)return;if(i>=0)as[i].classList.remove('on');i=(i+(ev.key==='ArrowDown'?1:as.length-1))%as.length;as[i].classList.add('on');as[i].scrollIntoView({block:'nearest'});ev.preventDefault()}
  });
  sr.addEventListener('click',function(ev){if(ev.target.closest('a'))sr.hidden=true});
  document.addEventListener('click',function(ev){if(!ev.target.closest('#search,#sr'))sr.hidden=true});
})();

/* ---------- glossary: mark the first use of each term in every step and section */
(function(){
  var terms=Object.keys(DATA.gloss).sort(function(a,b){return b.length-a.length});
  function rx(t){var e=t.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
    if(t==='(!)')return new RegExp('\\(!\\)');
    if(/^[A-Z]/.test(t))return new RegExp('\\b'+e+'\\b');
    if(t==='file'||t==='workbook')return new RegExp('\\b'+e+'\\b','i');
    return new RegExp('\\b'+e+'\\b')}
  var RX=terms.map(function(t){return [t,rx(t)]});
  $$('main > section').forEach(function(sec){
    if(sec.id==='practice'||sec.id==='fix')return;
    var seen={},tw=document.createTreeWalker(sec,NodeFilter.SHOW_TEXT,null),nodes=[],n;
    while((n=tw.nextNode()))nodes.push(n);
    nodes.forEach(function(node){
      var pe=node.parentNode;if(!pe||!node.nodeValue.trim())return;
      if(pe.closest('button,a,h1,h2,h3,h4,h5,h6,.copybox,.chat,.legend,.anim,.gl,kbd,.hs,th,.kicker,.route,.paths,.figbar,.acts,label,summary,.dsheet,.intapp,.xdlg,#glossary,table.t tr[id],.word,figcaption,.cap,.three,.tag'))return;
      var scope=(pe.closest('.panel')||sec),key=scope===sec?'_':$$('.panel',sec).indexOf(scope);
      seen[key]=seen[key]||{};
      for(var k=0;k<RX.length;k++){
        var t=RX[k][0];if(seen[key][t])continue;
        var m=RX[k][1].exec(node.nodeValue);if(!m)continue;
        if((t==='apply'||t==='confirm'||t==='brief'||t==='attach')&&!pe.closest('.say'))continue;   /* only where the word is the command */
        seen[key][t]=1;
        var after=node.splitText(m.index);after.nodeValue=after.nodeValue.slice(m[0].length);
        var sp=document.createElement('span');sp.className='gl';sp.tabIndex=0;sp.setAttribute('data-g',t);sp.setAttribute('role','button');sp.textContent=m[0];
        pe.insertBefore(sp,after);
        break;
      }
    });
  });
})();

/* ---------- troubleshooter */
var pickFix=function(){};
(function(){
  var syms=$$('.sym'),fixes=$$('.fix'),q=$('#ts-q'),empty=$('#ts-empty');
  function pick(id){syms.forEach(function(s){s.classList.toggle('on',s.getAttribute('data-fix')===id)});fixes.forEach(function(f){f.classList.toggle('on',f.id===id)});if(empty)empty.style.display=id?'none':''}
  pickFix=pick;
  syms.forEach(function(s){s.onclick=function(){pick(s.getAttribute('data-fix'))}});
  if(q)q.addEventListener('input',function(){var v=q.value.toLowerCase().trim();syms.forEach(function(s){s.style.display=(!v||s.getAttribute('data-k').indexOf(v)>=0)?'':'none'});
    $$('.ts-list h5').forEach(function(h){var n=h.nextElementSibling,any=false;while(n&&n.tagName==='BUTTON'){if(n.style.display!=='none')any=true;n=n.nextElementSibling}h.style.display=any?'':'none'})});
})();

/* ---------- concept animations */
$$('.anim').forEach(function(a){
  var st=$('.anim-stage',a),n=parseInt(a.getAttribute('data-n'),10),caps=$$('.anim-cap li',a),k=n,timer=null;
  var bp=$('.a-play',a),bz=$('.a-pause',a);
  function set(v){k=Math.max(0,Math.min(n,v));var c='anim-stage';for(var j=1;j<=k;j++)c+=' b'+j;st.className=c+' at'+k;
    caps.forEach(function(li,j){li.classList.toggle('on',j===k-1)});$('.a-n',a).textContent=k+' / '+n}
  function stop(){clearTimeout(timer);timer=null;bp.hidden=false;bz.hidden=true}
  function tick(){if(k>=n){stop();return}set(k+1);timer=setTimeout(tick,2300)}
  function play(){
    if(RM){set(n);$('.a-note',a).textContent='Motion is reduced on this computer, so this shows the end state. The list below describes each beat.';return}
    if(k>=n)set(0);bp.hidden=true;bz.hidden=false;clearTimeout(timer);timer=setTimeout(tick,k===0?350:60)}
  bp.onclick=play;bz.onclick=stop;
  $('.a-replay',a).onclick=function(){stop();set(RM?n:0);play()};
  $('.a-prev',a).onclick=function(){stop();set(k-1)};$('.a-next',a).onclick=function(){stop();set(k+1)};
  a._set=function(v){stop();set(v)};a._n=n;set(n);
});

/* ---------- practice stage (full screen drills, and inline Watch / Try on a step) */
var stage=$('#stage'),S=null,W=null,box=$('#cp-box'),body=$('#cp-body'),ov=$('#xl-ov'),canvas=$('#xl-canvas'),img=$('#xl-img'),dhost=$('#xl-dhost');
var KEYNAME={'ctrl+c':'Ctrl+C','ctrl+v':'Ctrl+V','ctrl+z':'Ctrl+Z','ctrl+shift+v':'Ctrl+Shift+V','enter':'Enter'};
function norm(s){return String(s||'').toLowerCase().replace(/[‘’“”"']/g,'').replace(/\s+/g,' ').replace(/^[\s.!:;,]+|[\s.!:;,]+$/g,'')}
function tight(s){return norm(s).replace(/[\s,]+/g,'')}
function pct(r){return 'left:'+(r[0]*100)+'%;top:'+(r[1]*100)+'%;width:'+((r[2]-r[0])*100)+'%;height:'+((r[3]-r[1])*100)+'%'}
function addBox(cls,r){var d=document.createElement('div');d.className=cls;d.setAttribute('style',pct(r));ov.appendChild(d);return d}
function clearOv(cls){$$(cls?('.'+cls):'div',ov).forEach(function(x){x.remove()})}
function toast(t){var el=$('#toast');el.textContent=t;el.classList.add('on');clearTimeout(el._t);el._t=setTimeout(function(){el.classList.remove('on')},S&&S.fast?1:1900)}
function msg(kind,html,book){var b=book||S.book;(S.tr[b]=S.tr[b]||[]).push([kind,html]);if(b===S.book)paintMsg(kind,html)}
function paintMsg(kind,html){var d=document.createElement('div');d.className='msg '+kind;if(kind==='you'||kind==='you long')d.textContent=html;else d.innerHTML=html;body.appendChild(d);body.scrollTop=body.scrollHeight}
function repaint(){body.innerHTML='';(S.tr[S.book]||[]).forEach(function(m){paintMsg(m[0],m[1])})}
function setBook(id){S.book=id;$$('#xl-books button').forEach(function(b){b.classList.toggle('on',b.getAttribute('data-ui')==='book:'+id)});repaint();$('#cp-att').innerHTML='';box.value=''}
function setView(key){
  var v=DATA.views[key];if(!v)return;S.view=key;clearOv();
  var win=$('.xlwin');win.classList.toggle('real',v.kind==='real');win.classList.toggle('intapp',!!v.app);$('.xl-title',win).setAttribute('data-app',v.app||'');$('#cp').classList.toggle('dim',!!v.app);
  if(v.html){img.style.display='none';dhost.style.display='';dhost.innerHTML=v.html;canvas.style.width='';canvas.style.maxWidth=(v.dw||900)+'px'}
  else{dhost.style.display='none';dhost.innerHTML='';img.style.display='';
    if(img.getAttribute('data-k')&&img.getAttribute('data-k')!==key&&!S.fast&&!RM){img.style.opacity=.25;setTimeout(function(){img.style.opacity=1},40)}
    img.setAttribute('data-k',key);img.src=IM[v.i];canvas.style.maxWidth=v.dw+'px';canvas.style.width=''}
  var tabs=$('#xl-tabs');tabs.innerHTML='';
  (v.tabs||DATA.tabs).forEach(function(t){var b=document.createElement('button');b.textContent=t;b.setAttribute('data-ui','tab:'+t);if(t===v.tab)b.className='on';tabs.appendChild(b)});
  var on=$('#xl-tabs .on');if(on&&!S.fast)tabs.scrollLeft=Math.max(0,on.offsetLeft-120);
  $('#xl-kind').textContent=v.cap;$('#xl-cell').textContent=v.cell||'A1';$('#xl-formula').textContent=v.fx||'';
  $('#xl-view').scrollTop=0;
}
function scrollTo(r){var vw=$('#xl-view');var y=r[1]*canvas.offsetHeight;if(y<vw.scrollTop||y>vw.scrollTop+vw.clientHeight-80)vw.scrollTop=Math.max(0,y-60)}
function openPane(on){$('#cp').hidden=!on;$('#ui-copilot').classList.toggle('on',!!on)}
function showDialog(on){$('#dlg-wrap').hidden=!on}
function showMenu(on,x,y){var m=$('#xl-menu');m.hidden=!on;if(on){var st=S.d.steps[S.i];m.innerHTML=DATA.menus[(st&&st.menu)||'paste'];var w=$('.xlwin');m.style.left=Math.max(4,Math.min(x,w.clientWidth-230))+'px';m.style.top=Math.max(4,Math.min(y,w.clientHeight-220))+'px'}}
function showPicker(files){var p=$('#picker');if(!files){p.hidden=true;return}p.innerHTML='<h6>Attach a file</h6>';files.forEach(function(f,k){var b=document.createElement('button');b.setAttribute('data-ui','file:'+k);b.innerHTML=f[0]+'<small>'+f[1]+'</small>';p.appendChild(b)});p.hidden=false}

function effects(a,typed,done){
  a=a||{};var st=S.d.steps[S.i];
  if(st&&(st.t==='type'||st.t==='send')){
    var att=$$('#cp-att span').map(function(x){return x.textContent});
    att.forEach(function(t){msg('att','Attached: '+t)});$('#cp-att').innerHTML='';
    var said=a.user||typed||st.show||'';msg(said.length>160?'you long':'you',said);box.value='';
  }
  if(a.book)setBook(a.book);
  if(a.pane!==undefined)openPane(a.pane);
  if(a.agent)$('#ui-agent').classList.add('on');
  if(a.view)setView(a.view);
  if(a.sel!==undefined){clearOv('sel');if(a.sel){addBox('sel'+(a.ants?' ants':''),a.sel);if(!S.fast)scrollTo(a.sel)}}
  else if(a.ants){$$('.sel',ov).forEach(function(x){x.classList.add('ants')})}
  if(a.cell)$('#xl-cell').textContent=a.cell;
  if(a.fx!==undefined)$('#xl-formula').textContent=a.fx;
  if(a.stat)$('#xl-stat').textContent=a.stat;
  if(a.box!==undefined){box.value=a.box;box.scrollTop=0}
  if(a.focus){$('.cp-compose').classList.add('focus');if(!S.fast&&S.mode!=='watch')try{box.focus()}catch(e){}}
  if(a.att){var s=document.createElement('span');s.textContent=a.att;$('#cp-att').appendChild(s)}
  if(a.dialog!==undefined)showDialog(a.dialog);
  if(a.picker!==undefined)showPicker(a.picker);
  if(a.menu===false)showMenu(false);
  if(a.toast)toast(a.toast);
  var rs=(a.reply||[]).slice(),fl=a.flash;
  function fin(){if(fl){clearOv('flash');fl.forEach(function(r){addBox('flash',r)});if(!S.fast)scrollTo(fl[0])}done&&done()}
  if(!rs.length){fin();return}
  if(S.fast){rs.forEach(function(h){msg('cop',h)});fin();return}
  (function next(){
    if(!rs.length){fin();return}
    var t=document.createElement('div');t.className='typing';t.innerHTML='<i></i><i></i><i></i>';body.appendChild(t);body.scrollTop=body.scrollHeight;
    var mine=S;setTimeout(function(){t.remove();if(S!==mine)return;msg('cop',rs.shift());next()},650);
  })();
}
function paintBtns(){
  var st=S&&S.d.steps[S.i],w=S&&S.mode==='watch',fin=S&&S.i>=S.end;
  function sh(id,on){$('#'+id).hidden=!on}
  sh('coach-tap',!w&&!fin&&st&&(st.t==='key'||st.t==='menu'));
  sh('coach-next',!w&&!fin&&st&&st.t==='info');sh('coach-show',!w&&!fin&&st&&st.t!=='info');
  sh('w-play',w&&!fin&&W&&W.paused);sh('w-pause',w&&!fin&&W&&!W.paused);sh('w-step',w&&!fin);
  sh('w-replay',S&&S.inline&&(w||fin));sh('w-try',S&&S.inline&&w);sh('w-watch',S&&S.inline&&!w&&fin);sh('w-close',S&&S.inline&&fin);
  var who=$('#coach .who');who.className='who'+(fin?' ok':w?' watch':'');who.textContent=fin?'Done':w?'Watching':'Your move';
}
function showStep(){
  var d=S.d,n=S.end-S.from,k=S.i-S.from;
  $('#st-n').textContent='Step '+Math.min(k+1,n)+' of '+n;$('#st-bar').style.width=(100*k/n)+'%';
  clearOv('pulse');$$('.uipulse').forEach(function(x){x.classList.remove('uipulse')});
  var hint=$('#coach-hint');hint.textContent='';hint.className='';$('#coach-list').innerHTML='';
  if(S.i>=S.end){finish();return}
  var st=d.steps[S.i];S.wrong=0;
  $('#coach-text').innerHTML=st.coach;
  if(st.t==='key')$('#coach-tap').textContent='Tap instead of '+KEYNAME[st.keys];
  if(st.t==='menu')$('#coach-tap').textContent='Tap instead of right-click';
  paintBtns();
  if(S.mode==='watch')return;
  if(st.t==='type'&&!S.fast&&!$('#cp').hidden&&!S.inline){try{box.focus()}catch(e){}}
  if(st.t==='info'&&!S.fast&&!S.inline){try{$('#coach-next').focus()}catch(e){}}
}
function good(typed){
  if(S.busy)return;S.busy=true;var mine=S;
  effects(S.d.steps[S.i].after,typed,function(){if(S!==mine)return;S.busy=false;S.i++;showStep()});
}
function bad(m){
  if(S.mode==='watch')return;
  S.wrong++;var hint=$('#coach-hint');hint.className='';hint.innerHTML=m;
  var c=$('#coach');c.classList.remove('shake');void c.offsetWidth;c.classList.add('shake');
  if(S.wrong>=2)reveal(false);
}
function reveal(fill){
  var st=S.d.steps[S.i];if(!st)return;
  if(st.t==='type'){if(fill){box.value=st.show;try{box.focus()}catch(e){}$('#coach-hint').innerHTML='It is in the message box. Press <kbd>Enter</kbd> to send it.'}}
  else if(st.t==='send'){$('#ui-send').classList.add('uipulse')}
  else if(st.t==='key'||st.t==='menu'&&!st.target){$('#coach-tap').classList.add('uipulse')}
  if(st.target){
    if(st.target.r){clearOv('pulse');addBox('pulse',st.target.r);scrollTo(st.target.r)}
    if(st.target.ui){var el=$('[data-ui="'+st.target.ui+'"]');if(el){el.classList.add('uipulse');if(el.closest('#xl-tabs'))$('#xl-tabs').scrollLeft=Math.max(0,el.offsetLeft-120)}}
    if(st.target.el){var e2=$('[data-t="'+st.target.el+'"]',dhost);if(e2)e2.classList.add('uipulse')}
  }
}
function wrongDefault(st){return st.wrong||({click:'Not there. Look for the place the instruction names.',type:'Type <span class="say">'+st.show+'</span> in the Copilot box and press Enter.',key:'Press '+KEYNAME[st.keys]+'.',menu:'Right-click the cell, then choose Values.',send:'Press Enter in the Copilot box, or click the send arrow.',info:'Read it, then choose Continue.'})[st.t]}
function onUi(name){
  if(!S||S.busy)return;var st=S.d.steps[S.i];if(!st||S.i>=S.end)return;
  if(name==='copilot'&&!(st.t==='click'&&st.target.ui==='copilot')){if(S.mode!=='watch')openPane($('#cp').hidden);return}
  if(name==='box'){if(st.t==='click'&&st.target.ui==='box')good();return}
  if(name==='send'){send();return}
  if(st.t==='click'&&st.target.ui===name){good();return}
  if(st.t==='menu'&&name.indexOf('menu:')===0){if(name==='menu:'+st.item){showMenu(false);good()}else bad(st.menuWrong||'That pastes more than the values. Choose <b>Values</b>, the button marked 123.');return}
  if(st.t==='click'&&st.target.ui&&st.target.ui.indexOf('dlg:')===0&&name.indexOf('dlg:')===0){bad((st.dlg||{})[name]||wrongDefault(st));return}
  if(name.indexOf('tab:')===0){bad(st.t==='click'&&st.target.ui&&st.target.ui.indexOf('tab:')===0?'That is the '+name.slice(4)+' sheet. You want the <b>'+st.target.ui.slice(4)+'</b> sheet.':'Stay on this sheet for now. '+wrongDefault(st));return}
  if(name.indexOf('book:')===0){bad(st.t==='click'&&st.target.ui&&st.target.ui.indexOf('book:')===0?'That is the workbook you are already in. Switch to the other one.':'Stay in this workbook for now. '+wrongDefault(st));return}
  bad(wrongDefault(st));
}
function onCanvas(fx,fy,right,px,py){
  if(!S||S.busy)return;var st=S.d.steps[S.i];if(!st||S.i>=S.end)return;
  var r=st.target&&st.target.r,inside=r&&fx>=r[0]-.006&&fx<=r[2]+.006&&fy>=r[1]-.012&&fy<=r[3]+.012;
  if(st.t==='menu'){
    if(inside&&right){showMenu(true,px,py);return}
    if(inside){bad('Right place. Now <b>right-click</b> it to open the menu. On a touch screen, use the button on the right.');return}
    bad('Right-click the yellow cell.');return;
  }
  if(st.t==='click'&&r){if(inside)good();else bad(st.miss||wrongDefault(st));return}
  if(st.t==='click'&&st.target.ui){bad(st.miss||wrongDefault(st));return}
  if(st.t==='info')return;
  bad(wrongDefault(st));
}
function onEl(name){
  if(!S||S.busy)return;var st=S.d.steps[S.i];if(!st||S.i>=S.end)return;
  if(st.t==='click'&&st.target.el===name)good();
  else if(st.t==='menu'&&st.target.el===name)bad('Right place. Now right-click it. On a touch screen, use the button on the right.');
  else if(st.t!=='info')bad(st.miss||wrongDefault(st));
}
function send(){
  if(!S||S.busy)return;var st=S.d.steps[S.i];if(!st||S.i>=S.end)return;var raw=box.value,t=norm(raw);
  if(st.t==='send'){if(t)good(raw);else bad('The message box is empty. Paste the start line first.');return}
  if(st.t!=='type'){if(t)bad('Not yet. '+wrongDefault(st));return}
  if(!t){bad('Type in the box first. '+wrongDefault(st));return}
  var ok=false,k;
  if(st.accept)for(k=0;k<st.accept.length;k++){if(tight(st.accept[k])===tight(raw))ok=true}
  if(!ok&&st.kw){ok=true;st.kw.forEach(function(g){if(!new RegExp(g,'i').test(raw))ok=false})}
  if(ok){good(raw);return}
  var hs=st.hints||[];
  for(k=0;k<hs.length;k++){if(new RegExp(hs[k][0],'i').test(t)){bad(hs[k][1]);return}}
  bad(wrongDefault(st));
}
function onKey(combo){
  if(!S||S.busy)return false;var st=S.d.steps[S.i];if(!st||S.i>=S.end)return false;
  if(st.t==='menu'&&st.alt===combo){showMenu(false);good();return true}
  if(st.t!=='key')return false;
  if(combo===st.keys){good();return true}
  var hs=st.khints||{};
  if(hs[combo]){bad(hs[combo]);return true}
  if(KEYNAME[combo]){bad('That was '+KEYNAME[combo]+'. Here you need <kbd>'+KEYNAME[st.keys]+'</kbd>.');return true}
  return false;
}
function finish(){
  var d=S.d;$('#st-bar').style.width='100%';
  if(S.inline){
    var w=S.mode==='watch';
    $('#coach-text').innerHTML=w?'That is the whole step. The cursor was drawn and the replies were simulated. Now try it yourself.':'Done. That is the whole step.';
    if(w&&W&&W.rm){$('#coach-text').innerHTML='Motion is reduced on this computer, so this shows the end state. What happened, in order:';
      $('#coach-list').innerHTML='<ol style="margin:0;padding-left:18px">'+d.steps.slice(S.from,S.end).map(function(s){return '<li>'+s.coach+'</li>'}).join('')+'</ol>'}
    hideCur();paintBtns();return}
  $('#done-title').textContent=d.title+': done';
  $('#done-learn').innerHTML=d.learned.map(function(x){return '<li>'+x+'</li>'}).join('');
  $('#done-real').innerHTML=d.real.map(function(x){return '<li>'+x+'</li>'}).join('');
  var ids=Object.keys(DATA.drills).filter(function(x){return !DATA.drills[x].mini}),k=ids.indexOf(d.id),nx=$('#done-next');
  if(k>=0&&k<ids.length-1){nx.hidden=false;nx.setAttribute('href','#practice:'+ids[k+1]);nx.textContent='Next drill: '+DATA.drills[ids[k+1]].title}else nx.hidden=true;
  $('#done').hidden=false;paintBtns();
  var st=store('pmos-guide-drills')||{};st[d.id]=1;store('pmos-guide-drills',st);paintDone();
}
function paintDone(){var st=store('pmos-guide-drills')||{};$$('.drill').forEach(function(a){a.classList.toggle('done',!!st[a.getAttribute('data-d')])})}
function openDrill(id,at,opt){
  opt=opt||{};killWatch();
  var d=DATA.drills[id],from=opt.from||0,end=opt.to||d.steps.length;
  if(S&&S.inline&&S.host!==opt.host)closeStage(true);
  S={d:d,i:0,book:d.book,tr:{},fast:true,busy:false,wrong:0,from:from,end:end,inline:!!opt.host,host:opt.host||null,panel:opt.panel||null,mode:opt.watch?'watch':'try',title:opt.title||''};
  if(opt.host){opt.host.appendChild(stage);stage.classList.add('inline');opt.host.hidden=false;opt.panel.classList.add('playing');document.body.classList.remove('staged')}
  else{document.body.appendChild(stage);stage.classList.remove('inline');document.body.classList.add('staged')}
  stage.hidden=false;$('#done').hidden=true;hideCur();
  $('#st-title').textContent=S.inline?((opt.watch?'Watch: ':'Try it: ')+S.title):('Practice '+d.no+': '+d.title);
  $('#st-note').textContent=S.inline?(opt.watch?'The cursor is drawn. Replies are simulated.':'Replies are simulated.'):'';
  $('#st-exit').textContent=S.inline?'Close':'← Back to the guide';
  $('.cp-sim').textContent=opt.watch?'Simulated reply':'Practice: simulated replies';
  var bk=$('#xl-books');bk.innerHTML='';
  d.books.forEach(function(b){var x=document.createElement('button');x.textContent=b[1];x.setAttribute('data-ui','book:'+b[0]);bk.appendChild(x)});
  showDialog(false);showMenu(false);showPicker(null);box.value='';$('#cp-att').innerHTML='';$('#ui-agent').classList.remove('on');$('.cp-compose').classList.remove('focus');
  $('#xl-stat').textContent='Ready';img.removeAttribute('data-k');
  Object.keys(d.seed||{}).forEach(function(b){d.seed[b].forEach(function(m){(S.tr[b]=S.tr[b]||[]).push(m)})});
  setBook(d.book);setView(d.view);openPane(d.pane!==false);
  at=Math.max(from,Math.min(end,at||from));
  for(var k=0;k<at;k++){S.i=k;effects(d.steps[k].after,null,null)}
  S.i=at;S.fast=false;showStep();
}
function closeStage(quiet){
  if(stage.hidden)return;killWatch();var inl=S&&S.inline;
  stage.hidden=true;document.body.classList.remove('staged');
  if(inl){S.host.hidden=true;S.panel.classList.remove('playing');document.body.appendChild(stage);stage.classList.remove('inline')}
  S=null;if(!quiet&&!inl)location.hash='#practice';
}
function startInline(pn,btn,watch,o){
  var id=btn.getAttribute('data-drill'),from=parseInt(btn.getAttribute('data-from'),10),to=parseInt(btn.getAttribute('data-to'),10);
  openDrill(id,from,{host:$('.inl',pn),panel:pn,from:from,to:to,watch:watch,title:pn.getAttribute('data-title')});
  if(!(o&&o.quiet)){var r=stage.getBoundingClientRect();if(r.top<0||r.bottom>window.innerHeight)pn.scrollIntoView({block:'start'})}
  if(watch)return watchStart(o||{});
  return null;
}

/* ---------- Watch: a drawn cursor performs the step */
var cur=$('#cur'),rip=$('#rip'),keycap=$('#keycap');
function hideCur(){cur.hidden=true;rip.hidden=true;keycap.hidden=true}
function killWatch(){if(W){W.dead=true;W=null}hideCur()}
function nap(ms,w){return new Promise(function(res){
  if(w.dead){res();return}
  if(w.speed===0){res();return}
  setTimeout(function chk(){if(w.dead||!w.paused){res()}else setTimeout(chk,90)},ms)})}
function ptOf(st){
  var t=st.target||{},el=null,r;
  if(st.t==='type'||(st.t==='click'&&t.ui==='box'))el=box;
  else if(st.t==='send')el=$('#ui-send');
  else if(t.r){if(S.speedy!==1)scrollTo(t.r);r=img.getBoundingClientRect();return [r.left+(t.r[0]+t.r[2])/2*r.width,r.top+(t.r[1]+t.r[3])/2*r.height]}
  else if(t.ui){el=$('[data-ui="'+t.ui+'"]',stage);if(el&&el.closest('#xl-tabs'))$('#xl-tabs').scrollLeft=Math.max(0,el.offsetLeft-120)}
  else if(t.el)el=$('[data-t="'+t.el+'"]',dhost);
  if(!el)return null;r=el.getBoundingClientRect();return [r.left+Math.min(r.width/2,90),r.top+r.height/2];
}
async function glide(p,w){
  if(!p||w.speed===0)return;var s=stage.getBoundingClientRect();
  cur.hidden=false;cur.style.transform='translate('+(p[0]-s.left)+'px,'+(p[1]-s.top)+'px)';
  await nap(620,w);
}
async function click(p,w,label){
  if(!p||w.speed===0)return;var s=stage.getBoundingClientRect();
  rip.hidden=true;void rip.offsetWidth;rip.style.left=(p[0]-s.left)+'px';rip.style.top=(p[1]-s.top)+'px';rip.hidden=false;
  await nap(380,w);
}
async function perform(st,w){
  var p=ptOf(st),t=st.target||{};
  if(st.t==='info'){await nap(2400,w);if(!w.dead)good();return}
  if(st.t==='key'){
    if(w.speed!==0){keycap.innerHTML=KEYNAME[st.keys].replace(/\+/g,' + ')+'<small>key press, drawn</small>';keycap.hidden=false;await nap(950,w);keycap.hidden=true}
    if(!w.dead)onKey(st.keys);return}
  await glide(p,w);if(w.dead)return;
  if(st.t==='type'){
    if(w.speed!==0){$('.cp-compose').classList.add('focus');box.value='';
      for(var k=0;k<st.show.length;k++){box.value+=st.show.charAt(k);await nap(st.show.length>40?16:55,w);if(w.dead)return}
      await nap(420,w);$('.cp-compose').classList.remove('focus')}
    else box.value=st.show;
    if(!w.dead)send();return}
  if(st.t==='send'){await click(p,w);if(!w.dead)send();return}
  if(st.t==='menu'){
    await click(p,w);if(w.dead)return;
    var xr=$('.xlwin').getBoundingClientRect();showMenu(true,(p?p[0]:xr.left+80)-xr.left+6,(p?p[1]:xr.top+80)-xr.top+6);
    await nap(700,w);if(w.dead)return;
    var it=$('[data-ui="menu:'+st.item+'"]',stage);
    if(it){var r=it.getBoundingClientRect();await glide([r.left+r.width/2,r.top+r.height/2],w);await click([r.left+r.width/2,r.top+r.height/2],w)}
    if(!w.dead)onUi('menu:'+st.item);return}
  await click(p,w);if(w.dead)return;
  if(t.r)onCanvas((t.r[0]+t.r[2])/2,(t.r[1]+t.r[3])/2,false);
  else if(t.ui)onUi(t.ui);
  else if(t.el)onEl(t.el);
}
async function watchRun(w){
  while(S&&W===w&&!w.dead&&S.i<S.end){
    if(w.upto>=0&&S.i-S.from>=w.upto){w.paused=true;paintBtns();if(w.speed===0)return 'paused';await nap(60,w);continue}
    var before=S.i;
    await perform(S.d.steps[S.i],w);if(w.dead||W!==w)return 'dead';
    var guard=0;while(S&&S.busy&&guard++<400){await new Promise(function(r){setTimeout(r,40)});if(w.dead)return 'dead'}
    if(S.i===before){return 'stuck@'+before}
    if(w.once){w.once=false;w.paused=true;paintBtns()}
    await nap(650,w);
  }
  return S&&S.i>=S.end?'done':'dead';
}
function watchStart(o){
  killWatch();
  var w={dead:false,paused:false,speed:1,upto:o.upto===undefined?-1:o.upto,once:false,rm:false};
  if(o.speed===0||RM||o.upto!==undefined){w.speed=0;S.fast=true;w.rm=RM&&o.speed!==0&&o.upto===undefined}
  if(o.upto===-1)w.upto=-1;
  W=w;paintBtns();
  return watchRun(w).then(function(res){
    if(S&&W===w){S.fast=false;
      if(res==='paused'){showStep();var p=ptOf(S.d.steps[S.i]),sr0=stage.getBoundingClientRect();
        if(p){cur.hidden=false;cur.style.transform='translate('+(p[0]-sr0.left)+'px,'+(p[1]-sr0.top)+'px)'}}}
    return res});
}
$('#w-pause').onclick=function(){if(W){W.paused=true;paintBtns()}};
$('#w-play').onclick=function(){if(W){W.paused=false;W.upto=-1;if(W.speed===0){var o=W;killWatch();S.fast=false;W={dead:false,paused:false,speed:1,upto:-1,once:false,rm:false};paintBtns();watchRun(W)}else paintBtns()}};
$('#w-step').onclick=function(){if(!W)return;if(W.speed===0){killWatch();S.fast=false;W={dead:false,paused:false,speed:1,upto:-1,once:true,rm:false};paintBtns();watchRun(W)}else{W.once=true;W.paused=false;paintBtns()}};
function again(watch){if(!S||!S.inline)return;var pn=S.panel,btn=$('.acts [data-drill]',pn);startInline(pn,btn,watch,{quiet:1})}
$('#w-replay').onclick=function(){again(S.mode==='watch')};
$('#w-try').onclick=function(){again(false)};
$('#w-watch').onclick=function(){again(true)};
$('#w-close').onclick=function(){closeStage(true)};
$('#st-exit').onclick=function(){closeStage(S&&S.inline)};
$('#st-restart').onclick=function(){if(!S)return;if(S.inline)again(S.mode==='watch');else openDrill(S.d.id,0)};
$('#done-again').onclick=function(){if(S)openDrill(S.d.id,0)};
$('#done-back').onclick=function(){closeStage()};
$('#coach-next').onclick=function(){if(S&&!S.busy&&S.mode!=='watch'&&S.d.steps[S.i]&&S.d.steps[S.i].t==='info')good()};
$('#coach-show').onclick=function(){if(S&&!S.busy&&S.mode!=='watch')reveal(true)};
$('#coach-tap').onclick=function(){
  if(!S||S.busy||S.mode==='watch')return;var st=S.d.steps[S.i];if(!st)return;
  if(st.t==='key')good();
  else if(st.t==='menu'){var r=canvas.getBoundingClientRect(),w=$('.xlwin').getBoundingClientRect(),t=st.target.r||[.2,.2,.3,.3];showMenu(true,r.left-w.left+t[0]*r.width+20,r.top-w.top+t[3]*r.height+4)}
};
stage.addEventListener('click',function(ev){
  if(!S||S.mode==='watch')return;
  if(ev.target.closest('.coach,.st-top,#done'))return;
  var u=ev.target.closest('[data-ui]');
  if(u){onUi(u.getAttribute('data-ui'));return}
  var t=ev.target.closest('[data-t]');
  if(t&&dhost.contains(t)){onEl(t.getAttribute('data-t'));return}
  if(!$('#xl-menu').hidden&&!ev.target.closest('#xl-menu')){showMenu(false)}
  if(canvas.contains(ev.target)&&DATA.views[S.view]&&!DATA.views[S.view].html){var r=img.getBoundingClientRect();onCanvas((ev.clientX-r.left)/r.width,(ev.clientY-r.top)/r.height,false)}
  else if(dhost.contains(ev.target)){var st=S.d.steps[S.i];if(st&&st.t!=='info'&&S.i<S.end)bad(st.miss||wrongDefault(st))}
});
canvas.addEventListener('contextmenu',function(ev){
  if(!S||S.mode==='watch')return;var st=S.d.steps[S.i];if(!st||st.t!=='menu'||S.i>=S.end)return;ev.preventDefault();
  var w=$('.xlwin').getBoundingClientRect();
  if(DATA.views[S.view].html){var t=ev.target.closest('[data-t]');if(t&&t.getAttribute('data-t')===st.target.el)showMenu(true,ev.clientX-w.left,ev.clientY-w.top);else bad('Right-click the place the instruction names.');return}
  var r=img.getBoundingClientRect();onCanvas((ev.clientX-r.left)/r.width,(ev.clientY-r.top)/r.height,true,ev.clientX-w.left,ev.clientY-w.top);
});
box.addEventListener('focus',function(){if(S&&S.mode==='watch')return;$('.cp-compose').classList.add('focus');onUi('box')});
box.addEventListener('blur',function(){$('.cp-compose').classList.remove('focus')});
document.addEventListener('keydown',function(ev){
  var tgt=ev.target,tag=(tgt.tagName||'').toLowerCase(),k=(ev.key||'').toLowerCase();
  if(k==='escape'){if(P){closePop();return}if(!zoom.hidden){closeZoom();return}}
  if(tgt.classList&&(tgt.classList.contains('hs')||tgt.classList.contains('gl'))){
    if(k==='enter'||k===' '){ev.preventDefault();if(P&&P.el===tgt&&P.pinned)closePop();else{closePop();openPop(tgt,true)}return}
    if(tgt.classList.contains('hs')&&/^arrow/.test(k)){
      var all=$$('.hs',tgt.closest('.figimg')),i=all.indexOf(tgt),j=(i+((k==='arrowright'||k==='arrowdown')?1:all.length-1))%all.length,f=figOf(tgt);
      ev.preventDefault();ev.stopPropagation();closePop();
      if(f&&f._t!==undefined&&!tgt.closest('#zoom')){tourGo(f,j);all[j].focus({preventScroll:true})}else{all[j].focus();openPop(all[j],true)}
      return}
  }
  if(S&&(tag!=='input'||stage.contains(tgt))&&(!S.inline||stage.contains(tgt)||tgt===document.body)){
    if(S.mode==='watch')return;
    if(!$('#done').hidden&&!S.inline)return;
    if(k==='enter'&&!ev.shiftKey&&tgt===box){ev.preventDefault();send();return}
    if(k==='enter'&&S.d.steps[S.i]&&S.d.steps[S.i].t==='info'&&tgt!==box&&S.i<S.end&&(!S.inline||stage.contains(tgt))){ev.preventDefault();good();return}
    if((ev.ctrlKey||ev.metaKey)&&k.length===1){
      var combo='ctrl+'+(ev.shiftKey?'shift+':'')+k;
      if(onKey(combo)){ev.preventDefault();return}
    }
    if(!S.inline)return;
  }
  if(tag==='input'||tag==='textarea'||ev.ctrlKey||ev.metaKey||ev.altKey)return;
  if(curDeck&&curDeck._step&&(k==='arrowright'||k==='arrowleft')){curDeck._step(k==='arrowright'?1:-1);ev.preventDefault()}
});

/* ---------- self test (open the file with #selftest): every popover, every Watch, every drill step */
function selftest(){
  var out=[],allok=true;
  function fail(m){allok=false;out.push('FAIL '+m)}
  /* 1. popovers */
  var np=0,okp=0,vw=window.innerWidth,vh=window.innerHeight;document.documentElement.classList.add('rm');
  $$('main > section').forEach(function(sec){
    var decks=$$('.deck',sec);if(!decks.length)return;show(sec.id);
    decks.forEach(function(d){$$('.panel',d).forEach(function(pn,pi){
      d._go(pi);
      $$('.figimg .hs',pn).forEach(function(h){
        np++;h.scrollIntoView({block:'center'});closePop();openPop(h,true);
        var r=pop.getBoundingClientRect(),t=visRect(h),where=sec.id+':'+d.id.slice(5)+':'+(pi+1)+' #'+h.getAttribute('data-n');
        var inside=!pop.hidden&&r.left>=-0.5&&r.top>=-0.5&&r.right<=vw+0.5&&r.bottom<=vh+0.5&&r.width>60&&r.height>20;
        var over=!(r.right<=t.left+0.5||r.left>=t.right-0.5||r.bottom<=t.top+0.5||r.top>=t.bottom-0.5);
        var lit=h.classList.contains('act')&&legendOf(h).classList.contains('act');
        if(!inside)fail('popover outside the window: '+where+' ['+[r.left,r.top,r.right,r.bottom].map(Math.round)+']');
        else if(over)fail('popover covers its target: '+where);
        else if(!lit)fail('no spotlight or legend link: '+where);
        closePop();
        if(!pop.hidden||h.classList.contains('act'))fail('popover did not close: '+where);
        else if(inside&&!over&&lit)okp++;
      });
      /* tour and zoom on the first picture with numbers */
      var fig=$('.fig',pn),hs=$$('.figimg .hs',pn);
      if(fig&&hs.length){tourGo(fig,0);if(!P||P.el!==hs[0])fail('tour did not open #1: '+sec.id+':'+pi);tourGo(fig,hs.length-1);if(!P||P.el!==hs[hs.length-1])fail('tour did not reach the last number: '+sec.id+':'+pi);tourEnd(fig);if(P||$('.figimg',fig).style.transform)fail('tour did not end cleanly: '+sec.id+':'+pi)}
    })});
  });
  out.push('popovers: '+okp+'/'+np+' opened inside the window, clear of their target, and closed');
  var gls=$$('.gl');var gok=0;show('start');
  gls.filter(function(g){return g.offsetParent}).slice(0,8).forEach(function(g){g.scrollIntoView({block:'center'});closePop();openPop(g,true);var r=pop.getBoundingClientRect();if(!pop.hidden&&r.left>=0&&r.right<=vw+0.5&&r.top>=0&&r.bottom<=vh+0.5)gok++;else fail('glossary popover: '+g.getAttribute('data-g'));closePop()});
  out.push('glossary: '+gls.length+' marked terms, '+gok+' popovers checked');
  /* search */
  var si=$('#search input');si.value='paste';doSearch();var sn=$$('a',sr).length;if(!sn)fail('search found nothing for paste');si.value='';sr.hidden=true;out.push('search: '+DATA.search.length+' entries, '+sn+' hits for "paste"');
  /* animations */
  var an=0;$$('.anim').forEach(function(a){for(var k=0;k<=a._n;k++)a._set(k);an++});out.push('animations: '+an+' stepped through every beat');
  /* 2. Watch on every step that has one, then 3. the drills */
  var btns=$$('.acts .w[data-drill]'),nw=0,okw=0;
  function nextWatch(i){
    if(i>=btns.length){out.push('watch: '+okw+'/'+nw+' played to the end');drillsTest();return}
    var b=btns[i],pn=b.closest('.panel'),sec=pn.closest('section'),d=pn.closest('.deck');
    show(sec.id);d._go($$('.panel',d).indexOf(pn));nw++;
    var pr=startInline(pn,b,true,{speed:0,quiet:1});
    pr.then(function(res){
      var where=stepHash(pn);
      if(res==='done'&&S&&S.i===S.end)okw++;else fail('watch '+where+': '+res+' at '+(S?S.i:'?'));
      /* the same step by hand must also work from its start */
      closeStage(true);setTimeout(function(){nextWatch(i+1)},0);
    },function(e){fail('watch error '+e);closeStage(true);nextWatch(i+1)});
  }
  function drillsTest(){
    var ids=Object.keys(DATA.drills),tot=0;
    ids.forEach(function(id){
      openDrill(id,0);S.fast=true;var d=S.d,n=d.steps.length,guard=0,log='';
      while(S.i<n&&guard++<400){
        var st=d.steps[S.i],before=S.i;
        if(st.t==='type'){box.value='zzz';send()}else if(st.t==='key'){onKey(st.keys==='ctrl+c'?'ctrl+z':'ctrl+c')}else if(st.t==='click'&&st.target.r){var q=st.target.r;onCanvas(q[0]>.5?.01:.99,q[1]>.5?.01:.99,false)}
        if(S.i!==before){log+=' ADVANCED-ON-WRONG@'+before;break}
        if(st.t==='type'){box.value=st.show;send()}
        else if(st.t==='send'){send()}
        else if(st.t==='key'){onKey(st.keys)}
        else if(st.t==='info'){good()}
        else if(st.t==='menu'){onUi('menu:'+st.item)}
        else if(st.t==='click'){var t=st.target;if(t.r)onCanvas((t.r[0]+t.r[2])/2,(t.r[1]+t.r[3])/2,false);else if(t.ui){onUi(t.ui)}else if(t.el){if(!$('[data-t="'+t.el+'"]',dhost)){log+=' MISSING-EL:'+t.el+'@'+before;break}onEl(t.el)}}
        if(S.i===before){log+=' STUCK@'+before+'('+st.t+')';break}
      }
      var fin=!$('#done').hidden;tot+=S.i;
      if(!fin||log)fail('drill '+id+': '+S.i+'/'+n+log);
      out.push('drill '+id+': '+S.i+'/'+n+(fin?' finished':' NOT FINISHED')+log);
    });
    out.push('drill steps: '+tot);
    closeStage(true);if(!RM)document.documentElement.classList.remove('rm');
    var pre=document.createElement('pre');pre.id='selftest';pre.textContent=(allok?'SELFTEST PASS':'SELFTEST FAIL')+'\n'+out.join('\n');document.body.appendChild(pre);document.title=allok?'SELFTEST PASS':'SELFTEST FAIL';
  }
  nextWatch(0);
}
window.addEventListener('error',function(e){var p=document.createElement('pre');p.id='jserror';p.textContent='JSERROR '+e.message+' @'+e.lineno;document.body.appendChild(p)});
window.addEventListener('unhandledrejection',function(e){var p=document.createElement('pre');p.id='jserror';p.textContent='JSERROR promise '+(e.reason&&e.reason.message||e.reason);document.body.appendChild(p)});
paintDone();paintRoute();route();
})();
"""

PRINT_CSS = r"""
@media print{
  @page{size:Letter;margin:13mm 13mm 17mm 13mm}
  html,body{background:#fff}
  body{font-size:10pt;line-height:1.38}
  .print-only{display:block}
  /* cover and contents */
  .cover{break-after:page;padding-top:14mm}
  .cover .ct{font-size:33pt;font-weight:700;color:var(--navy);line-height:1.1;margin:5mm 0 3mm}
  .cover .lead{font-size:13pt;max-width:none}
  .cover .illus{max-width:150mm;margin:9mm auto 7mm}
  .cover .cv{margin-top:9mm;color:var(--mute);font-size:9.5pt}
  .toc{break-after:page}
  .toc ol{list-style:none;margin:6mm 0 0;padding:0;font-size:13pt}
  .toc li{display:flex;gap:8px;align-items:baseline;padding:2.6mm 0;border-bottom:1px dotted #9aa7b6}
  .toc li b{color:var(--mute);width:9mm;font-weight:400}
  .toc li span:nth-child(2){flex:1}
  .toc li small{display:block;font-size:9.5pt;color:var(--mute)}
  /* sections */
  main>section{break-before:page!important;display:block!important}
  .paths,.tbar,.acts,.ba,.figbar,.linkb,.inl,#search,#sr,#pop,.anim-ctl,.sk-pop button[disabled]{display:none!important}
  h1{margin-bottom:3mm}
  h2{break-after:avoid;margin-top:7mm}
  h3,h4,h5{break-after:avoid}
  .lead{font-size:11.5pt;max-width:none}
  .card,.note,.warn,.anim,.check li,.fix,.three,.illus{break-inside:avoid}
  .grid2,.grid3{break-inside:avoid}
  .copyrow{break-after:avoid;margin-top:5mm}
  .copybox{font-size:7.8pt;line-height:1.35;max-height:none;overflow:visible;break-inside:avoid}
  .cap{font-size:8.6pt}
  .word{margin:1px 5px 1px 0}
  /* a walkthrough: every step one unbroken unit */
  .deck{border:0;border-radius:0;margin:4mm 0;overflow:visible;break-inside:auto}
  .deck-head{border-radius:4px;break-after:avoid;padding:4px 10px}
  .panel{display:block!important;break-inside:avoid;border:1px solid #c5ccd6;border-radius:5px;margin:4mm 0 0;padding:7px 10px 8px}
  .panel>header{break-after:avoid;margin-bottom:5px;padding-right:0}
  .panel>header .stepno{width:26px;height:26px;font-size:13px}
  .panel>header p{font-size:9.6pt}
  .pbody,.pbody.noside{display:grid;grid-template-columns:1fr 1fr;gap:5px 14px;align-items:start}
  .figcol{display:contents}
  .figcol>*{grid-column:1/-1}
  .figcol>.chat{grid-column:2;grid-row:2}
  .side{grid-column:1;grid-row:2;position:static;max-height:none;overflow:visible}
  .pbody:not(:has(.chat)) .side{grid-column:1/-1}
  .pbody:not(:has(.chat)) .legend{display:grid;grid-template-columns:1fr 1fr;gap:1px 14px}
  .pbody:not(:has(.fig)) .side,.pbody:not(:has(.fig)) .figcol>.chat{grid-row:1}
  .fig{margin:0;break-inside:avoid}
  .figwrap{max-width:none!important;border:0;box-shadow:none;margin:0}
  .figin{box-sizing:content-box;padding:9px;width:var(--pw);height:var(--ph)!important;overflow:hidden;border:1px solid #9aa7b6;border-radius:3px}
  .figimg{width:var(--iw);margin-left:var(--il);margin-top:var(--it);transform:none!important}
  .figwrap.drawn{padding:6px;overflow:visible;border:1px solid #9aa7b6;display:inline-block;max-width:100%!important}
  .intapp,.brw,.fxp,.dsheet{min-width:0;font-size:8.8pt}
  .brw .page{max-height:none;overflow:visible}
  .sk-pop{position:static;display:inline-block;margin:4px 8px;box-shadow:none}
  .hs{border-width:2px}
  .hs.act{box-shadow:0 0 0 1.5px rgba(255,255,255,.85)}
  .hs b{width:17px;height:17px;font-size:9.5px;left:-8px;top:-8px}
  .legend li{break-inside:avoid;font-size:9.3pt;padding:1.5px 4px;cursor:default}
  .legend li>b{width:17px;height:17px;font-size:9.5px}
  .chat{break-inside:auto}
  .chat-head{break-after:avoid;padding:3px 8px;font-size:8pt}
  .chat-head b{font-size:9pt}
  .chat-body{padding:6px 7px 2px}
  .msg{break-inside:avoid;margin-bottom:5px;font-size:8.5pt;line-height:1.33;padding:4px 7px}
  .msg.cop::before{font-size:7.4pt;margin-bottom:0}
  .msg.cop table{font-size:8pt}
  /* tables and lists */
  table.t{font-size:9.3pt}
  table.t tr{break-inside:avoid}
  table.t thead{display:table-header-group}
  table.t td,table.t th{padding:4px 7px}
  .ts{display:block}
  .ts>div:last-child{columns:2;column-gap:12px}
  .fix{display:block!important;position:static;margin:0 0 5px;font-size:8.5pt;line-height:1.32;padding:5px 8px;border-width:1px}
  .fix .do{padding:5px 8px}
  .fix h3{font-size:9.6pt;margin-bottom:3px}
  .fix .kicker{font-size:7.5pt;padding:0 7px}
  .fix .xdlg{width:auto;font-size:8pt}
  .check li{padding:5px 10px;margin-bottom:4px}
  .check input{width:13px;height:13px}
  .anim{max-width:none;border-width:1px}
  .anim-cap{font-size:9.3pt}
  .ab.over{background:#e3c96a!important}
  .pdrill td:first-child,.pdrill th:first-child{width:7mm;text-align:right}
  .pdrill td:nth-child(2){width:52%}
  .pdrill{margin-bottom:5mm;font-size:8.8pt;line-height:1.3}
  .pdrill td{padding:3px 6px}
  #glossary,#copyp{break-before:page;margin-top:0}
  details{display:none}
  .panel .illus{max-width:95mm!important}
  section>p>a[href^="#practice"]{color:inherit;text-decoration:none}
  .gl{border:0}
}
"""
