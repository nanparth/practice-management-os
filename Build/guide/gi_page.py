"""CSS and JavaScript for the interactive guide (make_interactive.py). No external reference of any kind."""

CSS = r"""
:root{--navy:#1F3A5F;--gold:#C9A227;--xl:#107C41;--hot:#D83B01;--ink:#1f2933;--mute:#5b6770;--line:#d5dbe3;--bg:#f4f6f9;--card:#fff;--wine:#8B1E3F}
*{box-sizing:border-box}
html{scroll-behavior:smooth}
body{margin:0;font-family:'Segoe UI',Arial,Helvetica,sans-serif;color:var(--ink);background:var(--bg);font-size:15.5px;line-height:1.5}
h1{font-size:30px;line-height:1.15;color:var(--navy);margin:0 0 6px}
h2{font-size:22px;color:var(--navy);margin:30px 0 8px;line-height:1.2}
h3{font-size:17px;color:var(--navy);margin:0 0 4px}
h4{font-size:16px;margin:0;color:#fff}
p{margin:0 0 10px}
a{color:#0b5cab}
button{font:inherit;cursor:pointer}
kbd{font-family:inherit;font-size:.88em;font-weight:700;background:#fff;border:1px solid #8a94a0;border-bottom-width:2.5px;border-radius:4px;padding:0 6px;white-space:nowrap;color:#222}
.say{font-family:Consolas,'Courier New',monospace;background:var(--navy);color:#fff;padding:1px 7px;border-radius:3px;font-size:.92em;white-space:nowrap}
.lead{font-size:17px;color:#44505c;margin-bottom:12px;max-width:820px}
.cap{font-size:12.5px;color:var(--mute);margin:5px 0 0}
.kicker{display:inline-block;background:var(--navy);color:#fff;font-weight:700;letter-spacing:.06em;font-size:11.5px;text-transform:uppercase;padding:2px 10px;border-radius:9px;margin-bottom:6px}
.kicker.gold{background:var(--gold);color:#1b2a3d}.kicker.green{background:var(--xl)}.kicker.red{background:var(--wine)}.kicker.violet{background:#6B4E9B}

/* layout */
#nav{position:fixed;left:0;top:0;bottom:0;width:216px;background:var(--navy);color:#fff;display:flex;flex-direction:column;z-index:20;overflow:auto}
#nav .brand{padding:16px 16px 12px;border-bottom:1px solid rgba(255,255,255,.18)}
#nav .brand b{display:block;font-size:16px;line-height:1.2}
#nav .brand span{font-size:12px;color:#c9d6e6}
#nav a{display:flex;gap:9px;align-items:center;color:#e7eef6;text-decoration:none;padding:9px 16px;font-size:14.5px;border-left:4px solid transparent}
#nav a i{font-style:normal;width:20px;height:20px;border-radius:50%;background:rgba(255,255,255,.16);font-size:11.5px;display:inline-flex;align-items:center;justify-content:center;flex:none}
#nav a:hover{background:rgba(255,255,255,.08)}
#nav a.on{background:rgba(255,255,255,.14);border-left-color:var(--gold);color:#fff;font-weight:600}
#nav a.on i{background:var(--gold);color:#1b2a3d}
#nav .foot{margin-top:auto;padding:12px 16px;font-size:11.5px;color:#b9c7d8;line-height:1.4}
#wipe{margin:6px 0 8px;background:transparent;color:#DCE6F0;border:1px solid #6c84a3;border-radius:4px;padding:3px 9px;font:inherit;cursor:pointer}#wipe:hover{background:#2c4d78}
@media print{#wipe{display:none}}
main{margin-left:216px;padding:22px 30px 60px;max-width:1240px}
main>section{display:none}
main>section.on{display:block}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.grid3{display:grid;grid-template-columns:repeat(3,1fr);gap:14px}
.card{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:12px 14px}
.card h3{margin-bottom:4px}
.card.navy{border-top:4px solid var(--navy)}.card.gold{border-top:4px solid var(--gold)}.card.green{border-top:4px solid var(--xl)}.card.red{border-top:4px solid var(--wine)}
.note{background:#FFF7D1;border-left:4px solid var(--gold);padding:9px 14px;margin:12px 0;border-radius:0 6px 6px 0}
.warn{background:#FBEAEA;border-left:4px solid var(--wine);padding:9px 14px;margin:12px 0;border-radius:0 6px 6px 0}
table.t{border-collapse:collapse;width:100%;background:#fff;font-size:14.5px}
table.t th{text-align:left;background:#DCE6F0;color:var(--navy);padding:6px 9px;border:1px solid #b9c7d8}
table.t td{padding:6px 9px;border:1px solid var(--line);vertical-align:top}
.three{display:grid;grid-template-columns:1fr 26px 1fr 26px 1fr;align-items:stretch;margin:12px 0}
.three .big{border:1.5px solid var(--navy);border-radius:8px;background:#fff;padding:10px 12px;text-align:center}
.three .big b{display:block;font-size:17px;color:var(--navy)}
.three .arr{display:flex;align-items:center;justify-content:center;color:var(--gold);font-size:24px;font-weight:800}
.illus{position:relative;max-width:640px;margin:8px auto}
.illus img{width:100%;display:block;border-radius:8px}
.tag{position:absolute;transform:translate(-50%,-50%);background:var(--navy);color:#fff;font-size:12.5px;font-weight:600;padding:3px 10px;border-radius:12px;white-space:nowrap}
.tag.gold{background:var(--gold);color:#1b2a3d}.tag.red{background:var(--wine)}
ul.yes,ul.stay{margin:0;padding:0;list-style:none}
ul.yes li,ul.stay li{padding:2px 0 2px 24px;position:relative}
ul.yes li::before{content:"\2713";position:absolute;left:2px;color:var(--xl);font-weight:800}
ul.stay li::before{content:"\2715";position:absolute;left:2px;color:var(--wine);font-weight:800}

/* copy buttons */
.copy{border:1px solid #9aa7b6;background:#fff;border-radius:5px;padding:2px 9px;font-size:12.5px;color:var(--navy);font-weight:600;white-space:nowrap}
.copy:hover{background:#eef3f9}
.copy.done{background:var(--xl);border-color:var(--xl);color:#fff}
.word{display:inline-flex;align-items:center;gap:6px;margin:3px 8px 3px 0}
.copybox{background:#fff;border:1px solid #9aa7b6;border-radius:6px;padding:10px 12px;font-family:Consolas,'Courier New',monospace;font-size:13px;white-space:pre-wrap;line-height:1.45;max-height:260px;overflow:auto}
.copyrow{display:flex;justify-content:space-between;align-items:center;gap:10px;margin:10px 0 4px}

/* walkthrough decks */
.deck{background:#fff;border:1.5px solid var(--navy);border-radius:9px;margin:14px 0 22px;overflow:hidden}
.deck-head{display:flex;align-items:center;gap:12px;background:var(--navy);color:#fff;padding:8px 14px}
.deck-head h3{color:#fff;margin:0;flex:1;font-size:16.5px}
.deck-head .count{font-size:13px;color:#dce6f0;min-width:64px;text-align:center}
.deck-head button{border:1px solid rgba(255,255,255,.5);background:transparent;color:#fff;border-radius:5px;padding:3px 12px;font-weight:600}
.deck-head button:hover:not(:disabled){background:rgba(255,255,255,.16)}
.deck-head button:disabled{opacity:.35;cursor:default}
.dots{display:flex;gap:4px;padding:8px 14px 0;flex-wrap:wrap}
.dots button{flex:1;min-width:14px;height:7px;border-radius:4px;border:0;background:#d5dbe3;padding:0}
.dots button.seen{background:#9db4cf}.dots button.on{background:var(--gold)}
.panel{display:none;padding:10px 14px 14px}
.panel.on{display:block}
.panel>header{display:flex;gap:12px;align-items:center;margin-bottom:8px}
.panel>header .stepno{flex:none;width:34px;height:34px;border-radius:50%;background:var(--gold);color:#1b2a3d;font-weight:800;font-size:17px;display:flex;align-items:center;justify-content:center}
.panel>header h4{color:var(--navy);font-size:18px;line-height:1.2}
.panel>header p{margin:1px 0 0;color:#44505c;font-size:14.5px}
.pbody.split{display:grid;grid-template-columns:minmax(0,1fr) 330px;gap:14px;align-items:start}
.fig{margin:0 0 8px}
.figwrap{position:relative;border:1px solid #9aa7b6;border-radius:4px;background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.12);margin-top:10px}
.figwrap img{display:block;width:100%;height:auto;cursor:zoom-in}
.figwrap.drawn{padding:10px;overflow:auto}
.hs{position:absolute;border:2.5px solid var(--hot);border-radius:4px;box-shadow:0 0 0 1.5px rgba(255,255,255,.85);cursor:pointer;transition:background .15s}
.hs b{position:absolute;left:-11px;top:-11px;width:23px;height:23px;border-radius:50%;background:var(--hot);color:#fff;font-size:13px;display:flex;align-items:center;justify-content:center;border:1.5px solid #fff}
.hs.hot{background:rgba(216,59,1,.16);box-shadow:0 0 0 4px rgba(216,59,1,.35)}
.legend{list-style:none;margin:0;padding:0;display:grid;grid-template-columns:1fr 1fr;gap:4px 18px}
.split .legend,.legend.one{grid-template-columns:1fr}
.legend li{display:flex;gap:8px;align-items:flex-start;padding:4px 6px;border-radius:5px;cursor:default;font-size:14.5px}
.legend li>b{flex:none;width:22px;height:22px;border-radius:50%;background:var(--hot);color:#fff;font-size:12.5px;display:flex;align-items:center;justify-content:center;margin-top:1px}
.legend li.plain>b{background:var(--navy)}
.legend li.hot{background:#FDE7DD}
.real-badge,.rend-badge,.draw-badge{display:inline-block;font-size:11px;font-weight:700;border-radius:8px;padding:0 8px;margin-right:6px;text-transform:uppercase;letter-spacing:.04em}
.real-badge{background:#E3F1E7;color:#0b5c30}.rend-badge{background:#E8EEF6;color:#1F3A5F}.draw-badge{background:#F3E9C9;color:#5b4500}

/* example chat (static) and the practice pane share the look */
.chat{border:1px solid #cfd4da;border-radius:8px;background:#fafafa;overflow:hidden}
.chat-head{display:flex;justify-content:space-between;align-items:center;font-size:12.5px;padding:6px 10px;border-bottom:1px solid #e1e4e8;background:#f3f3f3;color:#444}
.chat-head b{font-size:13.5px;color:#242424}
.chat-body{padding:10px}
.msg{margin:0 0 9px;font-size:13.5px;line-height:1.42}
.msg.you{margin-left:14%;background:#e8ebee;border-radius:10px 10px 2px 10px;padding:7px 10px;color:#1b1b1b;white-space:pre-wrap;word-break:break-word}
.msg.you.long{font-size:12.5px;color:#333}
.msg.cop{margin-right:4%;background:#fff;border:1px solid #dfe3e8;border-radius:10px 10px 10px 2px;padding:8px 10px}
.msg.cop::before{content:"Copilot";display:block;font-size:11px;color:#6b7280;font-weight:600;margin-bottom:2px}
.msg.cop b{color:#111}
.msg.cop ol,.msg.cop ul{margin:4px 0 4px 18px;padding:0}
.msg.cop table{border-collapse:collapse;margin:4px 0;font-size:12.5px}
.msg.cop td,.msg.cop th{border:1px solid #d9dde2;padding:2px 6px;text-align:left}
.msg.cop .src{display:block;color:#6b7280;font-size:12px;margin-top:4px}
.msg .bang{color:#b42318;font-weight:800}
.msg .doc{font-size:11px;background:#E3F1E7;color:#0b5c30;border-radius:6px;padding:0 5px;white-space:nowrap}
.msg .inf{font-size:11px;background:#FCE8B2;color:#5b4500;border-radius:6px;padding:0 5px;white-space:nowrap}
.msg.att{margin-left:14%;border:1px dashed #9aa3ad;border-radius:8px;padding:5px 9px;font-size:12.5px;color:#444;background:#fff}
.typing{display:inline-flex;gap:4px;padding:8px 10px}
.typing i{width:6px;height:6px;border-radius:50%;background:#9aa3ad;animation:blink 1s infinite}
.typing i:nth-child(2){animation-delay:.2s}.typing i:nth-child(3){animation-delay:.4s}
@keyframes blink{0%,80%,100%{opacity:.25}40%{opacity:1}}

/* checklist */
.check{list-style:none;margin:8px 0;padding:0}
.check li{background:#fff;border:1px solid var(--line);border-radius:7px;margin:0 0 6px;padding:8px 12px}
.check label{display:flex;gap:10px;align-items:flex-start;cursor:pointer}
.check input{width:19px;height:19px;margin-top:3px;flex:none;accent-color:var(--xl)}
.check li.done{background:#EEF7F1;border-color:#b6dcc4}
.check li.done b{text-decoration:line-through;color:#4b5a67}
.ckbar{display:flex;gap:12px;align-items:center;font-size:14px}
.ckbar .meter{flex:1;height:8px;background:#d5dbe3;border-radius:4px;overflow:hidden;max-width:320px}
.ckbar .meter i{display:block;height:100%;background:var(--xl);width:0}

/* troubleshooter */
.ts{display:grid;grid-template-columns:minmax(0,5fr) minmax(0,6fr);gap:16px;align-items:start}
.ts-list{background:#fff;border:1px solid var(--line);border-radius:8px;max-height:640px;overflow:auto}
.ts-list h5{margin:0;padding:6px 12px;background:#DCE6F0;color:var(--navy);font-size:12.5px;text-transform:uppercase;letter-spacing:.05em;position:sticky;top:0}
.sym{display:block;width:100%;text-align:left;border:0;border-bottom:1px solid #edf0f3;background:#fff;padding:8px 12px;font-size:14.5px;color:var(--ink)}
.sym:hover{background:#f3f7fb}.sym.on{background:#FFF4C2;font-weight:600}
.ts-search{width:100%;padding:8px 12px;border:1px solid #9aa7b6;border-radius:7px;font:inherit;margin-bottom:8px}
.fix{display:none;background:#fff;border:1.5px solid var(--navy);border-radius:8px;padding:14px 16px;position:sticky;top:14px}
.fix.on{display:block}
.fix h3{margin-bottom:6px}
.fix .do{background:#EEF7F1;border-left:4px solid var(--xl);padding:8px 12px;border-radius:0 6px 6px 0}
.ts-empty{color:var(--mute);padding:20px;background:#fff;border:1px dashed #9aa7b6;border-radius:8px}

/* the names dialog (also used in reference) */
.xdlg{background:#f0f0f0;border:1px solid #6b6b6b;box-shadow:0 8px 28px rgba(0,0,0,.35);width:470px;max-width:94vw;font-size:13px;color:#000;font-family:'Segoe UI',Arial,sans-serif}
.xdlg .tb{background:#fff;padding:7px 10px;display:flex;justify-content:space-between;font-size:12.5px}
.xdlg .tb span:last-child{color:#555}
.xdlg .bd{display:flex;gap:12px;padding:16px 14px 12px;background:#fff}
.xdlg .ic{flex:none;width:32px;height:32px;border-radius:50%;background:#1a73d9;color:#fff;font-weight:800;font-size:20px;display:flex;align-items:center;justify-content:center;font-family:Georgia,serif}
.xdlg .bt{display:flex;justify-content:flex-end;gap:8px;padding:10px 14px}
.xdlg .bt button{min-width:82px;padding:3px 10px;border:1px solid #adadad;background:#e1e1e1;font-size:13px;border-radius:0;color:#000}
.xdlg .bt button:first-child{border:2px solid #0078d7}
.xdlg .bt button:hover{background:#e5f1fb;border-color:#0078d7}

/* drawn sheets (pages the build cannot render yet) */
.dsheet{font-family:Calibri,'Segoe UI',Arial,sans-serif;font-size:14px;color:#111;background:#fff;min-width:560px}
.dsheet h6{margin:0 0 6px;font-size:16px;color:var(--navy)}
.dsheet table{border-collapse:collapse;width:100%}
.dsheet th{background:var(--navy);color:#fff;text-align:left;padding:4px 8px;border:1px solid #1F3A5F;font-weight:600}
.dsheet td{border:1px solid #d0d4d9;padding:3px 8px}
.dsheet td.g{background:#EDEFF1;color:#333}
.dsheet td.ok{background:#E3F1E7;color:#0b5c30;font-weight:700}
.dsheet td.bad{background:#F4C7C3;color:#8B1E3F;font-weight:700}
.dsheet td.y{background:#FFF4C2}
.dsheet .sub{color:#555;font-size:12.5px;margin:0 0 8px}
.intapp{font-family:'Segoe UI',Arial,sans-serif;font-size:13px;background:#fff;min-width:600px;border:1px solid #c8ccd1}
.intapp .bar{background:#2b3a4a;color:#fff;padding:6px 10px;display:flex;gap:12px;align-items:center}
.intapp .bar b{font-size:14px}
.intapp table{border-collapse:collapse;width:100%}
.intapp th{background:#eef0f2;text-align:left;padding:4px 8px;border-bottom:1px solid #c8ccd1;font-weight:600}
.intapp td{padding:4px 8px;border-bottom:1px solid #eceef0}
.intapp tr.day td{background:#f6f7f8;font-weight:700}
.intapp .rep{padding:10px;border-top:1px solid #c8ccd1;background:#fafafa}
.intapp .rep button{display:block;margin:4px 0;border:1px solid #adadad;background:#fff;padding:4px 12px;border-radius:3px}

/* practice launcher */
.drills{display:grid;grid-template-columns:repeat(2,1fr);gap:12px;margin:12px 0}
.drill{display:flex;gap:12px;background:#fff;border:1px solid var(--line);border-left:5px solid var(--gold);border-radius:8px;padding:12px 14px;text-decoration:none;color:var(--ink)}
.drill:hover{box-shadow:0 2px 10px rgba(31,58,95,.18)}
.drill .no{flex:none;width:34px;height:34px;border-radius:50%;background:var(--navy);color:#fff;font-weight:800;display:flex;align-items:center;justify-content:center}
.drill.done .no{background:var(--xl)}
.drill b{display:block;color:var(--navy);font-size:16px}
.drill span{font-size:13.5px;color:var(--mute)}
.print-only{display:none}

/* ------------------------------------------------ practice stage */
#stage{position:fixed;inset:0;background:#e9ecef;z-index:50;display:flex;flex-direction:column}
#stage[hidden]{display:none}
body.staged{overflow:hidden}
.st-top{flex:none;display:flex;align-items:center;gap:14px;background:var(--navy);color:#fff;padding:6px 12px;font-size:14px}
.st-top button{border:1px solid rgba(255,255,255,.5);background:transparent;color:#fff;border-radius:5px;padding:2px 11px;font-size:13px}
.st-top button:hover{background:rgba(255,255,255,.15)}
.st-top b{font-size:15px}
.st-prog{margin-left:auto;display:flex;align-items:center;gap:8px;font-size:12.5px;color:#dce6f0}
.st-prog .bar{width:170px;height:7px;border-radius:4px;background:rgba(255,255,255,.25);overflow:hidden;display:block}
.st-prog .bar i{display:block;height:100%;background:var(--gold);width:0;transition:width .25s}
.st-main{flex:1;min-height:0;display:flex;gap:0;padding:8px 8px 0}
.xlwin{flex:1;min-width:0;display:flex;flex-direction:column;background:#fff;border:1px solid #8a9099;border-radius:6px 6px 0 0;overflow:hidden;position:relative}
.xl-title{flex:none;background:var(--xl);color:#fff;display:flex;align-items:center;gap:10px;padding:4px 10px;font-size:12.5px}
.xl-title .x{background:#fff;color:var(--xl);font-weight:800;width:18px;height:18px;border-radius:3px;display:inline-flex;align-items:center;justify-content:center;font-size:12px}
.xl-auto{display:inline-flex;gap:6px;align-items:center}
.xl-auto i{font-style:normal;background:#fff;color:var(--xl);border-radius:9px;padding:0 8px 0 18px;font-weight:700;font-size:11.5px;position:relative}
.xl-auto i::before{content:"";position:absolute;left:4px;top:3.5px;width:10px;height:10px;border-radius:50%;background:var(--xl)}
#xl-books{display:flex;gap:4px;margin-left:8px}
#xl-books button{border:1px solid rgba(255,255,255,.45);background:rgba(0,0,0,.14);color:#e6f3eb;border-radius:4px 4px 0 0;padding:2px 12px;font-size:12.5px}
#xl-books button.on{background:#fff;color:#0b5c30;font-weight:700;border-color:#fff}
.xl-title .saved{margin-left:auto;color:#d6eedf;font-size:11.5px}
.xl-ribbon{flex:none;background:#f3f3f3;border-bottom:1px solid #d6d6d6;display:flex;gap:16px;align-items:center;padding:4px 12px;font-size:12.5px;color:#444}
.xl-ribbon .home{color:var(--xl);font-weight:700;border-bottom:2px solid var(--xl)}
#ui-copilot{margin-left:auto;display:inline-flex;gap:6px;align-items:center;border:1px solid #b5b5b5;background:#fff;border-radius:4px;padding:2px 12px;font-size:12.5px;font-weight:600;color:#242424}
#ui-copilot .glyph{width:14px;height:14px;border-radius:4px;border:2px solid #555;border-left-color:#999;border-bottom-color:#999}
#ui-copilot.on{background:#e6e6e6;border-color:#8a8a8a}
.xl-fx{flex:none;display:flex;align-items:center;gap:8px;border-bottom:1px solid #d6d6d6;padding:3px 8px;font-size:12.5px;background:#fff}
.xl-fx .namebox{border:1px solid #c8c8c8;min-width:92px;padding:1px 6px;font-family:Calibri,'Segoe UI',sans-serif}
.xl-fx .fx{color:#777;font-style:italic;font-family:Georgia,serif}
.xl-fx #xl-formula{flex:1;border:1px solid #c8c8c8;min-height:20px;padding:1px 6px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-family:Calibri,'Segoe UI',sans-serif}
.xl-view{flex:1;min-height:0;overflow:auto;background:#fff;position:relative}
.xl-canvas{position:relative;margin:6px 8px 10px}
.xl-canvas img{display:block;width:100%;height:auto;user-select:none;-webkit-user-drag:none}
.xl-canvas .dhost{padding:6px}
#xl-ov{position:absolute;inset:0;pointer-events:none}
#xl-ov .sel{position:absolute;border:2px solid #107C41;background:rgba(16,124,65,.10);box-shadow:0 0 0 1px #fff inset}
#xl-ov .sel.ants{border:2px dashed #107C41;animation:ants .6s linear infinite}
@keyframes ants{0%{border-color:#107C41}50%{border-color:#b9dfc8}100%{border-color:#107C41}}
#xl-ov .flash{position:absolute;border:3px solid var(--gold);border-radius:4px;animation:flash 1.1s ease-out 3;background:rgba(201,162,39,.14)}
@keyframes flash{0%{box-shadow:0 0 0 0 rgba(201,162,39,.8)}100%{box-shadow:0 0 0 14px rgba(201,162,39,0)}}
#xl-ov .pulse{position:absolute;border:3px solid var(--hot);border-radius:5px;animation:pulse .9s ease-in-out infinite}
@keyframes pulse{0%,100%{box-shadow:0 0 0 0 rgba(216,59,1,.55)}50%{box-shadow:0 0 0 9px rgba(216,59,1,0)}}
.uipulse{outline:3px solid var(--hot)!important;outline-offset:2px;animation:pulse .9s ease-in-out infinite}
.xl-tabs{flex:none;display:flex;gap:1px;background:#f3f3f3;border-top:1px solid #d6d6d6;padding:0 8px;overflow-x:auto;white-space:nowrap}
.xl-tabs button{border:0;background:transparent;padding:4px 11px;font-size:12.5px;color:#444;border-bottom:2px solid transparent}
.xl-tabs button:hover{background:#e4e4e4}
.xl-tabs button.on{background:#fff;color:var(--xl);font-weight:700;border-bottom-color:var(--xl)}
.xl-status{flex:none;display:flex;justify-content:space-between;gap:10px;background:#f3f3f3;border-top:1px solid #d6d6d6;padding:2px 10px;font-size:11.5px;color:#555}
.xl-status .lab{color:#1F3A5F;font-weight:600}
.xlwin.real .xl-ribbon span,.xlwin.real .xl-fx{display:none}
.xlwin.real .xl-canvas{margin:0}
.xlwin.intapp .xl-title{background:#2b3a4a}.xlwin.intapp .xl-title .x,.xlwin.intapp .xl-auto,.xlwin.intapp .saved,.xlwin.intapp .xl-ribbon,.xlwin.intapp .xl-fx,.xlwin.intapp .xl-tabs{display:none}
.xlwin.intapp .xl-title::after{content:'Sketch';margin-left:auto;font-size:12px}
.cp.dim{opacity:.38;pointer-events:none}
#toast{position:absolute;left:50%;bottom:64px;transform:translateX(-50%);background:#323130;color:#fff;border-radius:5px;padding:6px 14px;font-size:13px;z-index:5;opacity:0;transition:opacity .2s;pointer-events:none;white-space:nowrap}
#toast.on{opacity:1}

/* the Copilot pane */
.cp{flex:none;width:372px;display:flex;flex-direction:column;background:#fafafa;border:1px solid #8a9099;border-left:0;border-radius:0 6px 0 0;min-height:0}
.cp[hidden]{display:none}
.cp-head{flex:none;display:flex;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid #e1e1e1;background:#fff}
.cp-head b{font-size:14.5px;color:#242424}
.cp-sim{margin-left:auto;font-size:11px;background:#FFF4C2;color:#5b4500;border:1px solid #e3cf7a;border-radius:9px;padding:1px 8px;font-weight:600;white-space:nowrap}
.cp-body{flex:1;min-height:0;overflow:auto;padding:12px 12px 4px}
.cp-compose{flex:none;margin:6px 10px 10px;border:1px solid #c7c7c7;border-radius:10px;background:#fff;padding:6px 8px 5px}
.cp-compose.focus{border-color:#616161;box-shadow:0 0 0 1px #616161}
#cp-att{display:flex;flex-wrap:wrap;gap:4px}
#cp-att span{font-size:12px;border:1px solid #c7c7c7;border-radius:6px;padding:1px 8px;background:#f5f5f5;margin-bottom:4px}
#cp-box{width:100%;border:0;outline:0;resize:none;font:inherit;font-size:14px;min-height:42px;max-height:120px;background:transparent;color:#1b1b1b}
.cp-tools{display:flex;align-items:center;gap:8px}
.cp-tools button{border:1px solid transparent;background:transparent;border-radius:6px;width:30px;height:28px;display:inline-flex;align-items:center;justify-content:center;color:#424242;font-size:18px;line-height:1}
.cp-tools button:hover{background:#ececec}
#ui-agent{border:1px solid #c7c7c7;border-radius:12px;padding:1px 10px;font-size:12px;color:#424242;background:#fff;width:auto;height:auto}
#ui-agent.on{background:#ebebeb;border-color:#8a8a8a;font-weight:600}
#ui-send{margin-left:auto;background:#ebebeb}
#ui-send svg,#ui-attach svg{width:16px;height:16px}
#picker{position:absolute;right:20px;bottom:150px;width:330px;background:#fff;border:1px solid #9a9a9a;border-radius:8px;box-shadow:0 8px 24px rgba(0,0,0,.28);z-index:6;font-size:13px}
#picker[hidden]{display:none}
#picker h6{margin:0;padding:8px 12px;font-size:13px;border-bottom:1px solid #e5e5e5}
#picker button{display:block;width:100%;text-align:left;border:0;background:#fff;padding:8px 12px;font-size:13px}
#picker button:hover{background:#eef3f9}
#picker small{color:#6b7280;display:block}
#xl-menu{position:absolute;background:#fff;border:1px solid #a0a0a0;box-shadow:2px 4px 14px rgba(0,0,0,.3);z-index:7;font-size:13px;min-width:210px;padding:3px 0}
#xl-menu[hidden]{display:none}
#xl-menu div{padding:4px 26px;color:#222}
#xl-menu div.h{font-weight:700;color:#444;padding-top:6px}
#xl-menu div.dis{color:#9a9a9a}
#xl-menu hr{border:0;border-top:1px solid #e1e1e1;margin:3px 0}
#xl-menu .po{display:flex;gap:6px;padding:2px 22px 6px}
#xl-menu .po button{border:1px solid #c8c8c8;background:#fafafa;border-radius:3px;min-width:44px;height:30px;font-size:12px;font-weight:700;color:#333}
#xl-menu .po button:hover{background:#e5f1fb;border-color:#0078d7}
#dlg-wrap{position:absolute;inset:0;background:rgba(0,0,0,.12);display:flex;align-items:center;justify-content:center;z-index:8}
#dlg-wrap[hidden]{display:none}

/* coach bar */
.coach{flex:none;display:flex;gap:14px;align-items:center;background:#fff;border-top:3px solid var(--gold);padding:9px 14px;min-height:74px}
.coach .who{flex:none;background:var(--gold);color:#1b2a3d;font-weight:800;border-radius:6px;padding:4px 10px;font-size:12.5px;text-transform:uppercase;letter-spacing:.05em}
.coach .txt{flex:1;min-width:0}
#coach-text{font-size:16px;line-height:1.35}
#coach-hint{font-size:14px;color:#9a3412;min-height:0}
#coach-hint.good{color:#0b5c30}
.coach .btns{flex:none;display:flex;gap:8px}
.coach .btns button{border:1px solid #9aa7b6;background:#fff;border-radius:6px;padding:6px 12px;font-size:13.5px;font-weight:600;color:var(--navy)}
.coach .btns button.main{background:var(--navy);color:#fff;border-color:var(--navy)}
.coach .btns button[hidden]{display:none}
.shake{animation:shake .3s}
@keyframes shake{25%{transform:translateX(-5px)}75%{transform:translateX(5px)}}
#done{position:absolute;inset:0;background:rgba(20,32,48,.55);display:flex;align-items:center;justify-content:center;z-index:9}
#done[hidden]{display:none}
#done .box{background:#fff;border-radius:12px;max-width:620px;width:92%;padding:22px 26px;max-height:90%;overflow:auto}
#done .tick{width:54px;height:54px;border-radius:50%;background:var(--xl);color:#fff;font-size:30px;display:flex;align-items:center;justify-content:center;margin-bottom:8px}
#done ul{margin:6px 0 12px 20px;padding:0}
#done .btns{display:flex;gap:10px;flex-wrap:wrap}
#done .btns a,#done .btns button{border:1px solid var(--navy);background:#fff;color:var(--navy);border-radius:6px;padding:7px 14px;font-weight:600;text-decoration:none;font-size:14px}
#done .btns .main{background:var(--navy);color:#fff}

/* zoom */
#zoom{position:fixed;inset:0;background:rgba(15,23,36,.82);z-index:80;overflow:auto;padding:24px;cursor:zoom-out}
#zoom[hidden]{display:none}
#zoom img{display:block;margin:0 auto;background:#fff;box-shadow:0 6px 30px rgba(0,0,0,.5)}
#zoom p{color:#fff;text-align:center;font-size:13px;margin:0 0 10px}

@media screen and (max-width:980px){
  #nav{position:static;width:auto;flex-direction:row;flex-wrap:wrap;height:auto}
  #nav .brand{width:100%;padding:8px 12px}#nav .foot{display:none}
  #nav a{padding:6px 10px;border-left:0;border-bottom:3px solid transparent}#nav a.on{border-bottom-color:var(--gold)}
  main{margin-left:0;padding:14px}
  .grid2,.grid3,.pbody.split,.ts,.drills,.legend{grid-template-columns:1fr}
  .three{grid-template-columns:1fr}.three .arr{transform:rotate(90deg)}
  .st-main{flex-direction:column;overflow:auto}.xlwin{flex:none;min-height:430px}.cp{width:auto;border-left:1px solid #8a9099;min-height:340px;flex:none}
  .xl-ribbon span:not(.home){display:none}.xl-title .saved{display:none}
  .coach{flex-wrap:wrap}
}

@media print{
  @page{size:Letter;margin:12mm}
  table.gloss td{padding:2px 7px!important;font-size:8.8pt!important;line-height:1.25!important}
  body{background:#fff;font-size:10.5pt}
  #nav,#stage,#zoom,.deck-head button,.dots,.copy,.ts-list,.ts-search,.screen-only,.ckbar,.anim-ctl{display:none!important}
  main{margin:0;padding:0;max-width:none}
  main>section{display:block!important;break-before:page}
  main>section:first-child{break-before:auto}
  .panel{display:block!important;break-inside:avoid;border-top:1px solid var(--line)}
  .deck{border-width:1px;break-inside:auto}
  .deck-head{break-after:avoid}
  .fix{display:block!important;position:static;break-inside:avoid;margin-bottom:6px;border-width:1px;padding:8px 10px}
  .ts{display:block}
  .print-only{display:block}
  .card,.note,.warn,table.t tr,.check li{break-inside:avoid}
  .figwrap img{cursor:default}
  h2{break-after:avoid}
  .copybox{max-height:none;overflow:visible}
  .drill{break-inside:avoid}
}
"""

from gi_js import CSS2, JS, PRINT_CSS  # noqa: E402
from gi_extra import ANIM_CSS  # noqa: E402

CSS = CSS + CSS2 + ANIM_CSS + PRINT_CSS


# "Clear all progress": forget every tick, the chosen route and practice progress stored by this guide in this browser
JS += r"""
;(function(){var b=document.getElementById('wipe');if(!b)return;b.addEventListener('click',function(){
if(!window.confirm('Clear every tick, your route and your practice progress in this guide? This cannot be undone.'))return;
try{var ks=[];for(var i=0;i<window.localStorage.length;i++){var k=window.localStorage.key(i);if(k&&k.indexOf('pmos-guide')===0)ks.push(k)}
ks.forEach(function(k){window.localStorage.removeItem(k)})}catch(e){}
window.location.hash='#start';window.location.reload()})})();
"""
