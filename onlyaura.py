#!/usr/bin/env python3
"""
ONLYAURA - live data pipeline
=============================
Run:   python onlyaura.py
Then:  your browser opens http://127.0.0.1:8765 and shows the pipeline working LIVE:

   1 Fetch catalog      reads onlyaura.com.pk (Shopify products.json), page by page
   2 Classify products  Category / Sub_Category rules
   3 Stores & BAs       5 malls, 6 brand ambassadors with monthly targets
   4 Simulate sales     180 dummy sales rows (weekend spikes, planned BA performance)
   5 Write Excel        data/output/ONLYAURA_BA_Demo_Data.xlsx   (4 star-schema sheets)
   6 Power BI theme     data/output/ONLYAURA_Theme.json
   7 HTML dashboard     data/output/ONLYAURA_BA_Dashboard.html

Everything is saved inside this folder:  data/raw  data/processed  data/output  logs
Options: --offline (use saved snapshot)  --no-browser  --port N  --fast  --headless  --base URL
If the website cannot be reached, the app falls back to app/seed/catalog_snapshot.json
(the exact catalog captured on 27-Nov-2026) and clearly shows "OFFLINE SNAPSHOT".
"""
import sys, os, re, csv, json, math, time, random, argparse, threading, traceback, webbrowser
import datetime as dt
import urllib.request, urllib.error, urllib.parse
from pathlib import Path
from collections import defaultdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

ROOT = Path(__file__).resolve().parent
APP, WEB, SEED = ROOT / "app", ROOT / "app" / "web", ROOT / "app" / "seed"
DATA = ROOT / "data"
RAW, PROC, OUT, LOGS = DATA / "raw", DATA / "processed", DATA / "output", ROOT / "logs"
SITE = "https://onlyaura.com.pk"
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36"

# ----------------------------------------------------------------------------- embedded assets
LIVE_HTML = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>ONLYAURA · Live Data Pipeline</title>
<style>
:root{--bg:#F1F5F2;--card:#fff;--tx:#1F2937;--mu:#6B7280;--ln:#E5E7EB;--g:#2E5A44;--g2:#52796F;--sand:#D4A373;--gold:#E9C46A;--mint:#84A98C;--navy:#264653;--bad:#C8553D;--soft:#F8F9FA}
@media(prefers-color-scheme:dark){:root{--bg:#0e1411;--card:#17201b;--tx:#E5ECE8;--mu:#9AA8A0;--ln:#2a3830;--g:#5FA37E;--navy:#5FA3B8;--soft:#101713}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--tx);font:13px/1.45 "Segoe UI",system-ui,Arial,sans-serif}
.w{max-width:1360px;margin:0 auto;padding:16px}
header{display:flex;flex-wrap:wrap;gap:12px;align-items:center;justify-content:space-between;margin-bottom:10px}
h1{margin:0;font-size:22px;color:var(--g);letter-spacing:.5px}h1 small{display:block;font-size:12px;color:var(--mu);font-weight:400;letter-spacing:0}
.pill{padding:3px 10px;border-radius:99px;font-size:11px;font-weight:600;background:var(--soft);border:1px solid var(--ln)}
.pill.run{color:#8a6d00;background:#fff6d6;border-color:var(--gold)}.pill.ok{color:#fff;background:var(--g);border-color:var(--g)}.pill.bad{color:#fff;background:var(--bad);border-color:var(--bad)}
.live{color:#fff;background:var(--g2)}.snap{color:#5b4300;background:var(--gold)}
button{font:inherit;font-weight:600;padding:7px 12px;border-radius:9px;border:1px solid var(--ln);background:var(--card);color:var(--tx);cursor:pointer}
button.p{background:var(--g);color:#fff;border-color:var(--g)}button:hover{filter:brightness(.96)}
.bar{height:6px;background:var(--ln);border-radius:9px;overflow:hidden;margin-bottom:14px}.bar i{display:block;height:100%;width:0;background:linear-gradient(90deg,var(--g),var(--mint));transition:width .4s}
.g{display:grid;gap:12px;margin-bottom:12px}.g3{grid-template-columns:230px minmax(0,1fr) 270px}.g2{grid-template-columns:repeat(auto-fit,minmax(320px,1fr))}
@media(max-width:980px){.g3{grid-template-columns:1fr}}
.c{background:var(--card);border:1px solid var(--ln);border-radius:14px;padding:12px 14px;min-width:0}
h2{margin:0 0 8px;font-size:12px;text-transform:uppercase;letter-spacing:.8px;color:var(--g2)}
.st{list-style:none;margin:0;padding:0}.st li{display:flex;gap:9px;align-items:flex-start;padding:7px 0;border-bottom:1px dashed var(--ln)}
.st .ic{width:22px;height:22px;border-radius:50%;border:2px solid var(--ln);flex:none;display:grid;place-items:center;font-size:12px;color:#fff}
.st .run .ic{border-color:var(--g);border-top-color:transparent;animation:sp 0.8s linear infinite}.st .done .ic{background:var(--g);border-color:var(--g)}.st .fail .ic{background:var(--bad);border-color:var(--bad)}
.st b{display:block}.st small{color:var(--mu)}@keyframes sp{to{transform:rotate(360deg)}}
.br{border:1px solid var(--ln);border-radius:10px;overflow:hidden;background:var(--soft)}
.br .tb{display:flex;gap:6px;align-items:center;padding:7px 10px;background:var(--card);border-bottom:1px solid var(--ln)}
.br .tb s{width:9px;height:9px;border-radius:50%;background:#ff5f57}.br .tb s:nth-child(2){background:#febc2e}.br .tb s:nth-child(3){background:#28c840}
.url{flex:1;font:12px Consolas,monospace;background:var(--soft);border:1px solid var(--ln);border-radius:7px;padding:3px 9px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.chips{display:flex;flex-wrap:wrap;gap:6px;padding:8px 10px}.chip{font-size:11px;padding:2px 8px;border-radius:99px;background:var(--g);color:#fff}.chip.l{background:var(--navy)}
.tk{height:70px;overflow:hidden;padding:0 10px 8px;font:11px Consolas,monospace;color:var(--mu)}.tk div{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.tw{max-height:300px;overflow:auto;margin-top:10px;border:1px solid var(--ln);border-radius:10px}
table{width:100%;border-collapse:collapse;font-size:12px}th{position:sticky;top:0;background:var(--g);color:#fff;text-align:left;padding:5px 8px}td{padding:4px 8px;border-bottom:1px solid var(--ln);white-space:nowrap;max-width:300px;overflow:hidden;text-overflow:ellipsis}
tr.n{animation:fi .6s}@keyframes fi{from{background:var(--gold)}}
.b{font-size:10px;padding:1px 7px;border-radius:99px;color:#fff}.b.I{background:var(--g2)}.b.S{background:var(--bad)}
.kp{display:grid;grid-template-columns:1fr 1fr;gap:8px}.kp div{background:var(--soft);border-radius:10px;padding:8px 10px}.kp b{display:block;font-size:22px;color:var(--g)}.kp span{font-size:11px;color:var(--mu)}
.r{display:grid;grid-template-columns:92px 1fr 70px;gap:8px;align-items:center;margin:6px 0;font-size:12px}
.tr{position:relative;height:12px;background:var(--soft);border-radius:7px}.tr i{position:absolute;left:0;top:0;bottom:0;border-radius:7px;transition:width .25s;background:var(--g)}.tr u{position:absolute;top:-3px;bottom:-3px;width:2px;background:var(--tx)}
.r b{text-align:right}svg{width:100%;height:auto;display:block}
.fl{list-style:none;margin:0;padding:0;max-height:250px;overflow:auto}.fl li{display:flex;justify-content:space-between;gap:8px;padding:5px 0;border-bottom:1px solid var(--ln);font:12px Consolas,monospace}.fl a{color:var(--g2);text-decoration:none}
.ck{font-size:12px}.ck div:before{content:"✓ ";color:var(--g);font-weight:700}.ck div.x:before{content:"✗ ";color:var(--bad)}
#log{height:250px;overflow:auto;background:#0f1a15;color:#cfe3d8;border-radius:10px;padding:8px 10px;font:11.5px Consolas,monospace}#log .warn{color:var(--gold)}#log .err{color:#ff8a73}#log .ok{color:#8be0ae}
#fin{display:none}#fin iframe{width:100%;height:760px;border:1px solid var(--ln);border-radius:12px;background:#fff}
</style></head><body><div class="w">
<header><h1>ONLYAURA<small>Live data pipeline · fetch → classify → simulate → save</small></h1>
<div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center"><span id="src" class="pill">source: –</span><span id="stt" class="pill">starting…</span>
<button class="p" onclick="run('live')">▶ Run live</button><button onclick="run('snapshot')">Run offline</button><button onclick="api('/open-folder')">📂 Open output folder</button><button onclick="window.open('/dashboard')">Dashboard ↗</button></div></header>
<div class="bar"><i id="pg"></i></div>
<div class="g g3">
<div class="c"><h2>Pipeline</h2><ul class="st" id="st"></ul></div>
<div class="c"><h2>Live browser · fetching catalog</h2>
<div class="br"><div class="tb"><s></s><s></s><s></s><div class="url" id="url">waiting…</div></div><div class="chips" id="chips"></div><div class="tk" id="tk"></div></div>
<div class="tw"><table><thead><tr><th>SKU</th><th>Product</th><th>Category</th><th>Sub-category</th><th>PKR</th><th>Stock</th></tr></thead><tbody id="tb"></tbody></table></div></div>
<div class="c"><h2>Catalog counters</h2><div class="kp"><div><b id="k1">0</b><span>products found</span></div><div><b id="k2">0</b><span>in stock</span></div><div><b id="k3">0</b><span>sold out</span></div><div><b id="k4">0</b><span>categories</span></div></div>
<h2 style="margin-top:14px">By category</h2><div id="cats"></div></div>
</div>
<div class="g g2">
<div class="c"><h2>Sales simulation · BA vs target</h2><div id="bas"><span class="n">waiting for step 3…</span></div></div>
<div class="c"><h2>Daily revenue (live)</h2><div id="day"></div><div id="tkr" class="tk" style="height:48px;padding:6px 0 0"></div></div>
</div>
<div class="g g2">
<div class="c"><h2>Saved to your directory</h2><ul class="fl" id="fl"></ul></div>
<div class="c"><h2>Integrity checks</h2><div class="ck" id="ck"></div></div>
<div class="c"><h2>Console</h2><div id="log"></div></div>
</div>
<div class="c" id="fin"><h2>Finished · interactive dashboard (served from your folder)</h2><div class="kp" id="fk" style="grid-template-columns:repeat(auto-fit,minmax(130px,1fr));margin-bottom:10px"></div><iframe id="fr" title="dashboard"></iframe></div>
</div>
<script>
const $=i=>document.getElementById(i),fm=n=>Math.round(n).toLocaleString('en-US');
const STEPS=['Fetch catalog','Classify products','Stores & BAs','Simulate sales','Write Excel','Power BI theme','HTML dashboard'];
const CL=['#2E5A44','#D4A373','#52796F','#E9C46A','#84A98C','#264653'];
let S;const isW=d=>[0,5,6].includes((d-1)%7);
function reset(){S={cats:{},n:0,i:0,o:0,days:Array(27).fill(0),ba:{},tg:{},done:0,t0:{}};
$('st').innerHTML=STEPS.map((s,i)=>`<li id="s${i+1}"><span class="ic"></span><div><b>${i+1}. ${s}</b><small id="n${i+1}">pending</small></div></li>`).join('');
['chips','tk','tb','cats','fl','ck','log','tkr'].forEach(i=>$(i).innerHTML='');$('bas').innerHTML='<span style="color:var(--mu)">waiting for step 3…</span>';
['k1','k2','k3','k4'].forEach(i=>$(i).textContent=0);$('pg').style.width='0';$('fin').style.display='none';$('url').textContent='waiting…';drawDay()}
function pill(t,c){$('stt').textContent=t;$('stt').className='pill '+c}
function drawDay(){const m=Math.max(1,...S.days);$('day').innerHTML='<svg viewBox="0 0 540 180">'+S.days.map((v,i)=>{const h=v/m*130,x=8+i*19.6;return `<rect x="${x}" y="${145-h}" width="15" height="${h}" rx="3" fill="${isW(i+1)?'#D4A373':'#2E5A44'}"/>`+(i%3==0?`<text x="${x+7}" y="165" font-size="10" text-anchor="middle" fill="#9aa">${i+1}</text>`:'')}).join('')+'</svg>'}
function drawBA(){const m=Math.max(1,...Object.values(S.tg).map(t=>t*1.12));$('bas').innerHTML=Object.entries(S.ba).map(([k,b])=>{const a=b.rev/S.tg[k].t;return `<div class="r"><span>${S.tg[k].n}</span><div class="tr"><i style="width:${b.rev/m*100}%;background:${a>=.95?'var(--g)':a>=.7?'var(--gold)':'var(--bad)'}"></i><u style="left:${S.tg[k].t/m*100}%"></u></div><b>${(a*100).toFixed(0)}%</b></div>`}).join('')}
function add(id,h,max){const e=$(id);e.insertAdjacentHTML('beforeend',h);while(max&&e.children.length>max)e.removeChild(e.firstChild);e.scrollTop=e.scrollHeight}
function drawCats(){const e=Object.entries(S.cats).sort((a,b)=>b[1]-a[1]),m=Math.max(1,...e.map(x=>x[1]));$('cats').innerHTML=e.map((c,i)=>`<div class="r" style="grid-template-columns:90px 1fr 34px"><span>${c[0]}</span><div class="tr"><i style="width:${c[1]/m*100}%;background:${CL[i%6]}"></i></div><b>${c[1]}</b></div>`).join('');$('k4').textContent=e.length}
function H(e){switch(e.t){
case'reset':reset();break;
case'meta':$('src').textContent=e.source==='live'?'● LIVE · '+e.base:'● OFFLINE SNAPSHOT';$('src').className='pill '+(e.source==='live'?'live':'snap');break;
case'log':add('log',`<div class="${e.lvl}">[${e.ts}] ${e.msg}</div>`,300);break;
case'step':{const li=$('s'+e.id);li.className=e.state;$('n'+e.id).textContent=e.note||e.state;if(e.state==='run')pill('running · step '+e.id,'run');
if(e.state==='done'){S.done++;$('pg').style.width=S.done/7*100+'%'}if(e.state==='fail'){pill('failed','bad');li.querySelector('.ic').textContent='!'}
if(e.state==='done')li.querySelector('.ic').textContent='✓';break}
case'page':$('url').textContent=e.url;add('chips',`<span class="chip ${e.local?'l':''}">${e.local?'local':'HTTP '+e.status} · page ${e.n} · ${e.count} items · ${e.ms} ms</span>`);break;
case'found':S.n++;e.stock==='I'?S.i++:S.o++;$('k1').textContent=S.n;$('k2').textContent=S.i;$('k3').textContent=S.o;add('tk',`<div>+ ${e.name} · PKR ${fm(e.price)}</div>`,5);break;
case'product':{S.cats[e.cat]=(S.cats[e.cat]||0)+1;drawCats();add('tb',`<tr class="n"><td>${e.sku}</td><td title="${e.name}">${e.name}</td><td>${e.cat}</td><td>${e.sub}</td><td>${fm(e.price)}</td><td><span class="b ${e.stock}">${e.stock==='I'?'In Stock':'Sold Out'}</span></td></tr>`,60);$('tb').parentNode.parentNode.scrollTop=1e6;break}
case'masters':e.bas.forEach(b=>{S.ba[b.id]={rev:0};S.tg[b.id]={t:b.target,n:b.name}});drawBA();break;
case'sale':S.ba[e.ba].rev+=e.total;S.days[e.day-1]+=e.total;drawBA();drawDay();add('tkr',`<div>${e.txn} · ${e.date} · ${e.ba_name} · ${e.units}× ${e.name} = PKR ${fm(e.total)}</div>`,3);break;
case'check':add('ck',`<div class="${e.ok?'':'x'}">${e.name}</div>`);break;
case'file':add('fl',`<li><span>📄 ${e.rel}</span><span>${(e.size/1024).toFixed(1)} KB · <a href="/download?f=${encodeURIComponent(e.rel)}">download</a></span></li>`);break;
case'done':pill('finished in '+e.elapsed+' s','ok');$('fk').innerHTML=e.kpis.map(k=>`<div><b>${k[1]}</b><span>${k[0]}</span></div>`).join('');$('fin').style.display='block';$('fr').src='/dashboard?'+Date.now();break;
case'error':pill('error','bad');break}}
function api(u){fetch(u,{method:'POST'})}function run(m){fetch('/run?mode='+m,{method:'POST'})}
reset();const es=new EventSource('/events');es.onmessage=m=>H(JSON.parse(m.data));es.onerror=()=>pill('connection lost – is onlyaura.py still running?','bad');
</script></body></html>
"""
DASH_TPL = r"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>ONLYAURA · BA Performance Dashboard</title>
<style>
:root{--bg:#F8F9FA;--card:#fff;--tx:#1F2937;--mu:#6B7280;--ln:#E5E7EB;--c1:#2E5A44;--c2:#D4A373;--c3:#52796F;--c4:#E9C46A;--c5:#84A98C;--c6:#264653;--bad:#C8553D;
box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}
@media(prefers-color-scheme:dark){:root:not([data-theme=light]){--bg:#101613;--card:#1a231f;--tx:#E5ECE8;--mu:#9AA8A0;--ln:#2C3A33;--c1:#5FA37E;--c6:#5FA3B8}}
:root[data-theme=dark]{--bg:#101613;--card:#1a231f;--tx:#E5ECE8;--mu:#9AA8A0;--ln:#2C3A33;--c1:#5FA37E;--c6:#5FA3B8}
*{box-sizing:border-box}html{scroll-padding-top:env(safe-area-inset-top,0px)}
body{margin:0;background:var(--bg);color:var(--tx);font:13px/1.4 "Segoe UI",system-ui,-apple-system,Roboto,Arial,sans-serif}
.w{max-width:1280px;margin:0 auto;padding:14px}
h1{font-size:20px;margin:0;color:var(--c1)}h2{font-size:13px;margin:0 0 8px;font-weight:600}
.top{display:flex;flex-wrap:wrap;gap:10px;align-items:center;justify-content:space-between;margin-bottom:12px}
.fl{display:flex;flex-wrap:wrap;gap:8px}.fl label{display:flex;flex-direction:column;font-size:11px;color:var(--c3);font-weight:600}
select{font:inherit;padding:5px 8px;border:1px solid var(--ln);border-radius:8px;background:var(--card);color:var(--tx);min-width:120px}
.g{display:grid;gap:12px;margin-bottom:12px}.k{grid-template-columns:repeat(auto-fit,minmax(150px,1fr))}
.m{grid-template-columns:repeat(auto-fit,minmax(300px,1fr))}
.c{background:var(--card);border:1px solid var(--ln);border-radius:12px;padding:12px 14px;min-width:0}
.k .c b{display:block;font-size:24px;color:var(--c1);font-weight:600;line-height:1.2}.k .c span{color:var(--mu);font-size:11px}
.r{display:grid;grid-template-columns:96px 1fr 52px;gap:8px;align-items:center;margin:7px 0}
.tr{position:relative;height:14px;background:var(--bg);border-radius:7px}.tr i{position:absolute;left:0;top:0;bottom:0;border-radius:7px}
.tr u{position:absolute;top:-3px;bottom:-3px;width:2px;background:var(--tx)}
.r b{text-align:right}.n{font-size:11px;color:var(--mu)}svg{width:100%;height:auto;display:block}
.sc{overflow-x:auto}table{border-collapse:collapse;width:100%;min-width:420px}
th{background:var(--c1);color:#fff;text-align:right;padding:6px 8px;font-weight:600}td{padding:6px 8px;border-bottom:1px solid var(--ln);text-align:right}
th:first-child,td:first-child,th:nth-child(2),td:nth-child(2){text-align:left}
.lg{display:flex;flex-wrap:wrap;gap:4px 12px;font-size:11px;margin-top:6px}.lg i{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:4px}
.d{display:flex;gap:12px;align-items:center}.d svg{max-width:150px}
footer{color:var(--mu);font-size:11px;margin-top:6px}
</style></head><body><div class="w">
<div class="top"><div><h1>ONLYAURA · Brand Ambassador Performance</h1><div class="n">Mall retail sales · 1–27 Nov 2026 · demo data</div></div>
<div class="fl"><label>Region<select id="reg"></select></label><label>Store<select id="sto"></select></label><label>BA<select id="ba"></select></label><label>Category<select id="cat"></select></label></div></div>
<div class="g k" id="kp"></div>
<div class="g m">
<div class="c"><h2>BA revenue vs target</h2><div id="bas"></div><div class="n">Bar = revenue · tick = monthly target</div></div>
<div class="c"><h2>Daily revenue (PKR)</h2><div id="day"></div><div class="n" id="wk"></div></div>
<div class="c"><h2>Revenue by category</h2><div class="d" id="don"></div></div>
</div>
<div class="g m">
<div class="c"><h2>Store scorecard</h2><div class="sc" id="mx"></div></div>
<div class="c"><h2>Top 10 products by units</h2><div id="top"></div></div>
<div class="c"><h2>Conversion vs achievement</h2><div id="sct"></div><div class="n">One dot per BA</div></div>
</div>
<footer>Dummy sales on real ONLYAURA catalog (onlyaura.com.pk, regular prices, 27 Nov 2026). Target is the full monthly target and ignores the category filter.</footer>
</div>
<script>
const D=__DATA__;const {S,B,ST,R}=D;const $=i=>document.getElementById(i);
const fm=n=>Math.round(n).toLocaleString('en-US'),pc=n=>(n*100).toFixed(1)+'%';
const stR=Object.fromEntries(ST.map(s=>[s[0],s]));const f={reg:'',sto:'',ba:'',cat:''};
const isW=d=>[0,5,6].includes((d-1)%7);
const col=a=>a>=.95?'var(--c1)':a>=.7?'var(--c4)':'var(--bad)';
function opt(id,a){$(id).innerHTML='<option value="">All</option>'+a.map(x=>`<option value="${x[0]}">${x[1]}</option>`).join('')}
opt('reg',[...new Set(ST.map(s=>s[3]))].map(r=>[r,r]));opt('sto',ST.map(s=>[s[0],s[1]]));
opt('ba',B.map(b=>[b[0],b[1]]));opt('cat',[...new Set(S.map(s=>s[1]))].sort().map(c=>[c,c]));
['reg','sto','ba','cat'].forEach(k=>$(k).onchange=e=>{f[k]=e.target.value;draw()});
function draw(){
const ok=B.map(b=>(!f.reg||stR[b[2]][3]===f.reg)&&(!f.sto||b[2]===f.sto)&&(!f.ba||b[0]===f.ba));
const rows=R.filter(r=>ok[r[1]]&&(!f.cat||S[r[2]][1]===f.cat));
const rv=r=>S[r[2]][2]*r[3];
let rev=0,un=0,dm=0;const pb=B.map(()=>[0,0,0]),pd=Array(27).fill(0),ps={},pcat={},pst={};
rows.forEach(r=>{const v=rv(r);rev+=v;un+=r[3];dm+=r[4];const a=pb[r[1]];a[0]+=v;a[1]+=r[3];a[2]+=r[4];pd[r[0]-1]+=v;
(ps[r[2]]=ps[r[2]]||[0,0]);ps[r[2]][0]+=r[3];ps[r[2]][1]+=v;pcat[S[r[2]][1]]=(pcat[S[r[2]][1]]||0)+v;
const s=B[r[1]][2];(pst[s]=pst[s]||[0,0,0]);pst[s][0]+=v;pst[s][1]+=r[3];pst[s][2]+=r[4]});
const tg=B.reduce((t,b,i)=>t+(ok[i]?b[3]:0),0),nt=new Set(rows.map(r=>r[0]+'-'+r[1]+'-'+r[2])).size;
const K=[['Total revenue (PKR)',fm(rev)],['Target achievement',tg?pc(rev/tg):'–'],['Total units',fm(un)],['Conversion rate',dm?pc(un/dm):'–'],['Avg basket (PKR)',rows.length?fm(rev/rows.length):'–'],['Active SKUs',new Set(rows.map(r=>r[2])).size]];
$('kp').innerHTML=K.map(k=>`<div class="c"><span>${k[0]}</span><b>${k[1]}</b></div>`).join('');
// BA bars
const vis=B.map((b,i)=>i).filter(i=>ok[i]);const mx=Math.max(1,...vis.map(i=>Math.max(B[i][3],pb[i][0])));
$('bas').innerHTML=vis.map(i=>{const a=pb[i][0]/B[i][3];return `<div class="r"><span>${B[i][1]}</span><div class="tr"><i style="width:${pb[i][0]/mx*100}%;background:${col(a)}"></i><u style="left:${B[i][3]/mx*100}%"></u></div><b>${f.cat?fm(pb[i][0]):pc(a)}</b></div>`}).join('')||'<div class="n">No data</div>';
// daily
const dmx=Math.max(1,...pd);$('day').innerHTML=`<svg viewBox="0 0 540 190">`+pd.map((v,i)=>{const h=v/dmx*140,x=8+i*19.6;
return `<rect x="${x}" y="${155-h}" width="15" height="${h}" rx="3" style="fill:${isW(i+1)?'var(--c2)':'var(--c1)'}"><title>${i+1} Nov: ${fm(v)}</title></rect>`+(i%3==0?`<text x="${x+7}" y="175" text-anchor="middle" font-size="10" style="fill:var(--mu)">${i+1}</text>`:'')}).join('')+`</svg>`;
let w=0,wd=0;pd.forEach((v,i)=>isW(i+1)?w+=v:wd+=v);$('wk').innerHTML=`<span style="color:var(--c2)">■</span> Fri–Sun avg ${fm(w/11)}/day vs weekdays ${fm(wd/16)}/day`;
// donut
const cs=Object.entries(pcat).sort((a,b)=>b[1]-a[1]);let cum=0;
$('don').innerHTML=`<svg viewBox="0 0 42 42"><circle cx="21" cy="21" r="15.9155" fill="none" style="stroke:var(--bg)" stroke-width="6"/>`+cs.map((c,i)=>{const p=c[1]/rev*100,o=25-cum;cum+=p;return `<circle cx="21" cy="21" r="15.9155" fill="none" style="stroke:var(--c${i+1})" stroke-width="6" stroke-dasharray="${p} ${100-p}" stroke-dashoffset="${o}"/>`}).join('')+`</svg><div class="lg" style="flex-direction:column">`+cs.map((c,i)=>`<span><i style="background:var(--c${i+1})"></i>${c[0]} · ${pc(c[1]/rev)}</span>`).join('')+`</div>`;
// matrix
const sv=ST.filter(s=>(!f.reg||s[3]===f.reg)&&(!f.sto||s[0]===f.sto)&&B.some((b,i)=>ok[i]&&b[2]===s[0]));
$('mx').innerHTML=`<table><tr><th>Region</th><th>Store</th><th>Revenue</th><th>Target</th><th>Ach.</th><th>Conv.</th></tr>`+sv.map(s=>{const t=B.reduce((x,b,i)=>x+(ok[i]&&b[2]===s[0]?b[3]:0),0),p=pst[s[0]]||[0,0,0],a=p[0]/t;
return `<tr><td>${s[3]}</td><td>${s[1]}</td><td>${fm(p[0])}</td><td>${fm(t)}</td><td style="color:${col(a)};font-weight:600">${pc(a)}</td><td>${p[2]?pc(p[1]/p[2]):'–'}</td></tr>`}).join('')+`</table>`;
// top skus
const tp=Object.entries(ps).sort((a,b)=>b[1][0]-a[1][0]).slice(0,10),tm=tp.length?tp[0][1][0]:1;
$('top').innerHTML=tp.map(t=>`<div class="r" style="grid-template-columns:1fr 44px;margin:5px 0"><div><div style="font-size:11px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis" title="${S[t[0]][0]}">${S[t[0]][0]}</div><div class="tr" style="height:8px"><i style="width:${t[1][0]/tm*100}%;background:var(--c3)"></i></div></div><b>${t[1][0]}</b></div>`).join('')||'<div class="n">No data</div>';
// scatter
$('sct').innerHTML=`<svg viewBox="0 0 300 200"><rect x="34" y="8" width="256" height="160" rx="6" style="fill:var(--bg)"/><text x="162" y="194" text-anchor="middle" font-size="10" style="fill:var(--mu)">Conversion rate →</text><text x="10" y="90" font-size="10" transform="rotate(-90 10 90)" style="fill:var(--mu)">Achievement →</text>`+
[.25,.35,.45,.55].map(v=>`<text x="${34+(v-.25)/.3*256}" y="182" font-size="9" text-anchor="middle" style="fill:var(--mu)">${v*100}%</text>`).join('')+
vis.filter(i=>pb[i][2]).map(i=>{const x=34+Math.min(1,Math.max(0,(pb[i][1]/pb[i][2]-.25)/.3))*256,y=168-Math.min(1,Math.max(0,(pb[i][0]/B[i][3]-.4)/.8))*160;
return `<circle cx="${x}" cy="${y}" r="7" style="fill:${col(pb[i][0]/B[i][3])}"><title>${B[i][1]}</title></circle><text x="${x}" y="${y-10}" font-size="9" text-anchor="middle" style="fill:var(--tx)">${B[i][1].split(' ')[0]}</text>`}).join('')+`</svg>`;
}
draw();
</script></body></html>
"""
SNAPSHOT = r"""[["ONLY Retinol Facewash 150ML",900,"I",null],["ONLY Aloe Vera Shaving Foam 344gm",1050,"I",null],["ONLY Apple Cider Vinegar Facewash 150ML",1150,"I","only-apple-cider-vinegar-face-wash-150ml"],["ONLY Argan Oil Moisturizing Shampoo 500ml",1400,"S",null],["ONLY AURA COCOA BUTTER PETROLEUM JELLY",180,"I","only-aura-cocoa-butter-jelly"],["ONLY AURA ORIGINAL PETROLEUM JELLY",180,"I","only-aura-original-jelly"],["ONLY AURA VITAMIN E PETROLEUM JELLY",180,"I","only-aura-vitamin-e-jelly"],["ONLY Avocado Kids Shampoo 350ml",850,"I",null],["ONLY Avocado Serum And Lotion 200ml",1400,"I","only-avacado-serum-and-lotion-200ml"],["ONLY Avocado Smoothing Shampoo 500ml",1400,"S",null],["ONLY Biotin Strengthening Shampoo 500ml",1400,"S",null],["ONLY Blueberry Kids Shampoo 350ml",850,"I",null],["ONLY Cherry Serum And Lotion 200ml",1350,"S",null],["ONLY Color Care Shampoo 500ml",1400,"S",null],["ONLY Gel Cream 50ML",1000,"I",null],["ONLY Keratin Repair Shampoo 500ml",1400,"S",null],["ONLY Lemon Shaving Foam 344gm",1050,"I",null],["ONLY Mango Kids Shampoo 350ml",850,"S",null],["Only Olive Nourishing Shampoo 500ml",1400,"S",null],["ONLY Papaya Serum And Lotion 200ml",1400,"S",null],["ONLY Pepper Mint Mouth Spray 20ml",300,"I",null],["ONLY Rose Facewsah 150ML",900,"I","only-rose-facewash-150ml"],["ONLY Salicylic Acid Facewash 150ML",900,"I",null],["ONLY Sensitive Shaving Foam 344gm",1195,"I",null],["Only Shea Butter Restores Shampoo 500ml",1400,"S",null],["ONLY Spearmint Mouth Spray20ml",300,"I","only-spearmint-mouth-spray-20ml"],["ONLY Strawberry Kids Shampoo 350ml",850,"S",null],["ONLY Vitamin C Gel Facewash 150ML",900,"I",null],["ONLY Vitamin C Hand Cream 80ml",900,"S",null],["Only Vitamin C Purifying Shampoo 500ml",1400,"S",null],["ONLY Watermelon Serum And Lotion 200ML",1400,"S",null],["ONLYAURA Acne Facewash 100ML",450,"S",null],["ONLYAURA ADVANCE MAKEUP BRUSH SET (LIMITED ADDITION)(SF07), 102.8G",1799,"I","onlyaura-advance-makeup-brush-set-limited-additionsf07-102-8g"],["ONLYAURA Avocado Facial Cleanser 150ML",900,"I",null],["ONLYAURA Camellia Soothing Facial Cleanser 100ML",1000,"S",null],["ONLYAURA EVERYDAY ESSENTIAL 5 IN 1 PRO SET (RT05SET), 120G",1700,"I",null],["ONLYAURA Lemon Facial Cleanser 150ML",900,"I",null],["ONLYAURA Mango Facial Cleanser 150ML",900,"I",null],["ONLYAURA Multi Peptide Serum 30ml",1300,"S",null],["ONLYAURA Silk Restoring Body Lotion",1550,"S",null],["ONLYAURA SWEETHEARTTRIANGULAR POWDER PUFFS (3FP), 15G",220,"I",null],["ONLYAURA Whitening Facial Cleanser 100ML",1000,"S",null],["ONLYAURA 16-IN-1 MANICURE SET TZ519-2 1PCS",1850,"I",null],["ONLYAURA 24K GOLD SERUM 30ML",900,"I",null],["ONLYAURA 3-IN-1 MANICURE SET TZ043-2 1PCS",350,"I",null],["ONLYAURA 4-IN-1 KIDS MANICURE SET (BTZ013)",850,"I",null],["ONLYAURA 4-IN-1 KIDS MANICURE SET YY123",850,"I",null],["ONLYAURA 4-IN-1 MANICURE SET TZ033 1PCS",500,"I",null],["ONLYAURA 4-IN-1 PEDICURE SET (JX003)",1100,"I",null],["ONLYAURA 5-IN-1 MAKEUP BRUSH SET (HZS021)",1500,"I",null],["ONLYAURA 5-IN-1 MAKEUP BRUSH SET HZS003",850,"I",null],["ONLYAURA 7-IN-1 MAKE UP BRUSH SET (HZS039)",1650,"I",null],["ONLYAURA 7-IN-1 MAKE UP BRUSH SET HZS042",1550,"I",null],["ONLYAURA 7-IN-1 MANICURE SET TZ172 1PCS",850,"I",null],["ONLYAURA 7.5 BARBER SCISSOR 1PC",400,"S",null],["ONLYAURA 8-IN-1 MANICURE SET TZ402 1PCS",1000,"I",null],["ONLYAURA Abeille Restoring Serum 30ml",1300,"I",null],["ONLYAURA ACNE ZERO SERUM 30ML",900,"I",null],["ONLYAURA AHA/BHA Serum 30ML",1300,"I",null],["ONLYAURA ALOE VERA & VITAMIN E FACE WAX STRIPS 24'S",600,"I",null],["ONLYAURA ALOE VERA GREEN TEA NOSE WAX STRIPS 6'S",500,"I",null],["ONLYAURA ALOEVERA SUNSCREEN SPF60+ 200ML",1400,"I",null],["ONLYAURA ALPHA HYDROXY ACIDS FACIAL SCRUB",950,"S",null],["Onlyaura Amino Acid Facewash 150ml",1000,"I","only-niacinamide-hyaluronic-face-wash-150ml"],["ONLYAURA ANTI DANDRUFF SHAMPOO 400ML",1150,"I",null],["ONLYAURA ANTI HAIRFALL SHAMPOO 400ML",1150,"S",null],["ONLYAURA Apple Hair Black Shampoo 400ml",1500,"S",null],["ONLYAURA Aquapure Facewash 150ML",1000,"I",null],["ONLYAURA ARGAN OIL SULFATE FREE CONDITIONER 480ML",1650,"I","onlyaura-argan-oil-sulphate-free-conditioner-480ml"],["ONLYAURA ARGAN OIL SULFATE FREE SHAMPOO 480ML",1650,"I","onlyaura-argan-oil-sulphate-free-shampoo-480ml"],["ONLYAURA Avocado Body Lotion",1550,"S",null],["ONLYAURA AVOCADO HAND CREAM 80ML",900,"I","only-avocado-hand-cream-80ml"],["ONLYAURA BARBER SCISSOR 6.5\"",280,"S",null],["ONLYAURA BATH GLOVE BH501 2PCS",275,"S",null],["ONLYAURA BATH PUFF BH001 1PCS",300,"S",null],["ONLYAURA BERRY BLAST KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML",900,"S",null],["ONLYAURA BIG POWDER PUFF PUFF12",180,"I",null],["ONLYAURA Black Caster Oil Shampoo 300ML",1400,"S",null],["ONLYAURA Blueberry Bodywash 400ml",1050,"S",null],["ONLYAURA BODY LOTION NIACINAMIDE & VITAMIN C EXTRACT 400ML",1550,"S","onlyaura-brightening-body-lotion"],["ONLYAURA BODY RAZOR 2PCS #SJ3140A",820,"I",null],["ONLYAURA Bright Skin FaceWash 100ML",450,"I",null],["ONLYAURA BRIGHTENING BOOST SERUM 30ML",900,"S",null],["ONLYAURA Care Intensive Body Lotion",1550,"S",null],["ONLYAURA Caviar Revitalizing Shampoo 300ml",1400,"I",null],["ONLYAURA CENTELLA ASIATICA EXTRACT FACIAL CLEANSER 150ML",950,"I",null],["ONLYAURA Centella Asiatica Facewash 150ML",1000,"I",null],["ONLYAURA CERAMIDES FACIAL CLEANSER 150ML",950,"I",null],["ONLYAURA CHARCOAL FACE WAX STRIPS 24'S",600,"I",null],["ONLYAURA Charcoal Facewash 100ML",450,"I",null],["Onlyaura Charcoal Facewash 150ML",1000,"S","only-charcoal-facewash-150ml"],["ONLYAURA CHARCOAL NOSE WAX STRIPS 6'S",500,"I",null],["ONLYAURA Cherry Lip Balm 12g",350,"S",null],["ONLYAURA CLASSIC CLEAN SHAMPOO 400ML",1150,"I",null],["ONLYAURA Coco Butter Lip Balm 12g",350,"I",null],["ONLYAURA COCO SPLASH KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML",900,"I",null],["ONLYAURA COCOA HAND CREAM 80ML",900,"I",null],["ONLYAURA Coconut Water Body Lotion",1550,"I",null],["ONLYAURA COFFEE GROUNDS FACIAL SCRUB",950,"S",null],["ONLYAURA COLLAGEN AMPOULE PAD 100PCS",2000,"S",null],["ONLYAURA COSMETIC & TOILTRIES BAG 3361# BLACK",1500,"I",null],["ONLYAURA COSMETIC & TOILTRIES BAG 3362# BLACK",1250,"S",null],["ONLYAURA COSMETIC & TOILTRIES BAG YA2616# BLACK CLOTH MATERIAL",950,"S",null],["ONLYAURA COSMETIC & TOILTRIES BAG YA2616# WHITE CLOTH MATERIAL",950,"S",null],["ONLYAURA COSMETIC BAG 1008-367# GREY PU MATERIAL",1350,"S",null],["ONLYAURA COSMETIC BAG 1008-367# PINK PU MATERIAL",1350,"I",null],["ONLYAURA COSMETIC BAG 118-367# GREY PU MATERIAL",1000,"S",null],["ONLYAURA COSMETIC BAG 118-367# PINK PU MATERIAL",1000,"S",null],["ONLYAURA COSMETIC BAG 215-308# BLACK PU MATERIAL",1700,"S",null],["ONLYAURA COSMETIC BAG 215-308# PINK PU MATERIAL",1700,"S",null],["ONLYAURA COSMETIC BAG 215-308# PURPLE PU MATERIAL",1700,"S",null],["ONLYAURA COSMETIC BAG 215-308# WHITE PU MATERIAL",1700,"S",null],["ONLYAURA COSMETIC BAG 215-367# GREY PU MATERIAL",1700,"S",null],["ONLYAURA COSMETIC BAG 215-367# PINK PU MATERIAL",1700,"S",null],["ONLYAURA COSMETIC BAG 3331# BEIGE GRENADINE MATERIAL",1350,"S",null],["ONLYAURA COSMETIC BAG 3331# BLACK GRENADINE MATERIAL",1350,"S",null],["ONLYAURA COSMETIC BAG 3331# PINK GRENADINE MATERIAL",1350,"S",null],["ONLYAURA COSMETIC BAG 3332# BEIGE GRENADINE MATERIAL",1000,"S",null],["ONLYAURA COSMETIC BAG 3337# BEIGE GRENADINE MATERIAL",1350,"S",null],["ONLYAURA COSMETIC BAG 3337# PINK GRENADINE MATERIAL",1350,"S",null],["ONLYAURA COSMETIC BAG 5003-323# BEIGE PU+PVC MATERIAL",1750,"S",null],["ONLYAURA COSMETIC BAG 5003-323# BLACK PU+PVC MATERIAL",1750,"I",null],["ONLYAURA COSMETIC BAG 5003-323# PINK PU+PVC MATERIAL",1750,"S",null],["ONLYAURA COSMETIC BAG 5042-367# GREY PU MATERIAL",1800,"S",null],["ONLYAURA COSMETIC BAG 5042-367# OFF.WHITE PU MATERIAL",1800,"S",null],["ONLYAURA COSMETIC BAG 5042-367# PINK PU MATERIAL",1800,"S",null],["ONLYAURA COSMETIC BAG 5055-361# BEIGE GRENADINE MATERIAL",1000,"S",null],["ONLYAURA COSMETIC BAG 5055-361# PINK GRENADINE MATERIAL",1000,"S",null],["ONLYAURA COSMETIC BAG YA2609# BLACK CLOTH MATERIAL",1400,"S",null],["ONLYAURA COSMETIC BAG YA2609# WHITE CLOTH MATERIAL",1400,"S",null],["ONLYAURA COSMETIC BAG YA2610# BLACK CLOTH MATERIAL",950,"S",null],["ONLYAURA COSMETIC BAG YA2611# BLACK",950,"S",null],["ONLYAURA COSMETIC BAG YA2611# WHITE",950,"S",null],["ONLYAURA COSMETIC BAG YA2612# BLACK CLOTH MATERIAL",1150,"S",null],["ONLYAURA COSMETIC BAG YA2612# WHITE CLOTH MATERIAL",1150,"S",null],["ONLYAURA COSMETIC BAG 3332# BLACK GRENADINE MATERIAL",1000,"S",null],["ONLYAURA COSMETIC MIRROR X081 1PCS",400,"I",null],["ONLYAURA CUSHION HAIRBRUSH BROWN COLOR 6142",650,"S",null],["ONLYAURA CUSHION HAIRBRUSH BLACK COLOR 9551E-H",750,"I",null],["ONLYAURA CUSHION HAIRBRUSH PINK COLOR 9551G-D",700,"S",null],["ONLYAURA CUSHION HAIRBRUSH WHITE COLOR 9551G-S",750,"I",null],["ONLYAURA CUTICLE SCISSOR SS (HC111C) 9GM",275,"I",null],["ONLYAURA CUTICLE TRIMMER PS + SS (E478) 2GM",1800,"I",null],["ONLYAURA DETANGLING HAIRBRUSH GREEN PB440066",650,"I",null],["ONLYAURA DETANGLING HAIRBRUSH GREEN PF140039",1050,"I",null],["ONLYAURA DETANGLING HAIRBRUSH PB440049",650,"I",null],["ONLYAURA DOUBLE SIDED FOOT FILER BAMBOO SND PAPER(HF756)1PCS",400,"I","onlyaura-double-sided-foot-filer-bamboo-snd-paperhf7561pcs"],["ONLYAURA DOUBLE SIDED FOOT FILER PP + SAND PAPER (HF747) 69G",600,"S",null],["OnlyAura Double Sided Foot Filer PP + SS (HF727)",170,"S",null],["ONLYAURA DOUBLE SIDED FOOT FILER PP+ SAND PAPER (HF724) 1PCS",400,"I",null],["ONLYAURA DOUBLE SIDED FOOT FILER PS (HF256) 1PCS",400,"I",null],["OnlyAura Double Sided Foot Filer PS + SS (HF775),",600,"I",null],["ONLYAURA DOUBLE SIDED FOOT FILER PS + STAINLESS STEELR (HF746-1 106GM",650,"I",null],["ONLYAURA EVEN TONE JOJOBA SEED OIL HAND CREAM 80ML",900,"I","only-even-tone-jojoba-hand-cream-80ml"],["ONLYAURA EXFOLIATING FOOT FILE F3710A",400,"I",null],["ONLYAURA EYEBROW RAZOR ABS + SS (M010) 3PCS",250,"S",null],["ONLYAURA EYEBROW RAZOR FOLDABLE ABS + SS (M232) 1PCS",200,"S",null],["ONLYAURA EYEBROW RAZOR FOLDABLE ABS + SS (M259)",180,"S",null],["ONLYAURA EYELASH CURLER ABS + SILICONE (HE140) 19GM",280,"S",null],["ONLYAURA EYELASH CURLER METAL PLASTIC PLASTIC HE047 1PCS",450,"S",null],["ONLYAURA EYELASH CURLER SS. METAL HE107 1PCS",400,"S",null],["ONLYAURA FACEWASH BRUSH YLS001 1PCS",420,"S",null],["ONLYAURA FACEWASH PUFF 2-PCS SET CS010",390,"I",null],["ONLYAURA FACEWASH PUFF FF501 1PCS",390,"I",null],["ONLYAURA FACIAL SHEET MASK 23ML - ORGANIC RICE",750,"I",null],["ONLYAURA FACIAL SHEET MASK 23ML - BRIGHTENING & GLOWING",750,"I",null],["ONLYAURA FACIAL SHEET MASK 23ML - VITAMIN C",750,"I",null],["ONLYAURA FACIAL SHEET MASK 23ML CHARCOAL - PORE REFINING",750,"I",null],["ONLYAURA FACIAL SHEET MASK 23ML HYALURONIC ACID",750,"I",null],["ONLYAURA FACIAL SHEET MASK 23ML RETINOL -ANTI AGING",750,"I",null],["ONLYAURA FANCY SCISSOR 1PC",180,"S",null],["ONLYAURA FELXIABLE HAIRBRUSH BROWN COLOR 6231",650,"I",null],["ONLYAURA FELXIABLE HAIRBRUSH BROWN COLOR 6232",800,"I",null],["ONLYAURA FINGER AIR CUSHION BEAUTY BLENDER 4PCS PUFF08",220,"I",null],["ONLYAURA FOLDING EYEBROW RAZOR 1PCS #SJ3113A",170,"S",null],["ONLYAURA FOLDING EYEBROW RAZOR 3PCS #SJ3127A 1'S",400,"I",null],["ONLYAURA Goat Milk & Collagen Shower Gel 400ml",1050,"S",null],["ONLYAURA Golden Oilve Shampoo 300ml",1400,"I",null],["ONLYAURA GRAPE GIGGLES KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML",900,"I",null],["ONLYAURA HAIR BRUSH CB1003 1PCS",670,"S",null],["ONLYAURA HAIR BRUSH CB221 1PCS",670,"S",null],["ONLYAURA HAIR COMB 8329 1PCS",275,"S",null],["ONLYAURA HAIR COMB 8381 1PCS",170,"S",null],["ONLYAURA HAIR COMB E1135 1PCS",120,"S",null],["ONLYAURA HAIR COMB H1003 1PCS",300,"S",null],["ONLYAURA HAIR ROLLER 3-PCS YY135",350,"I",null],["ONLYAURA HAIR ROLLER 4-PCS YY134",500,"I",null],["ONLYAURA HAND CREAM NIACINAMIDE 80ML",900,"I","only-niacinamide-hand-cream-80ml"],["ONLYAURA HANDY COSMETIC MIRROR LS0303 1PCS",350,"I",null],["ONLYAURA HEAD MASSAGER FREY COLOR 6279",650,"I",null],["ONLYAURA HEAT PROTECT SPRAY 250ML",1200,"S",null],["ONLYAURA HONEY & LEMON BODY WAX STRIPS 20S+2W",850,"I",null],["ONLYAURA HYALURONIC ACID FACE SERUM",1300,"I","only-aura-hyaluronic-acid-face-serum"],["ONLYAURA HYALURONIC ACID FACIAL SCRUB",950,"S",null],["ONLYAURA Hyaluronic Acid Serum 30ML",1300,"I",null],["ONLYAURA Kaffie Lime Energizing Shampoo 300ml",1400,"I",null],["ONLYAURA KERATIN HAIR MASK 300ML",1500,"S",null],["ONLYAURA KIDS HAIRBRUSH PURPLE COLOR 8725",550,"I",null],["ONLYAURA KIDS-SAFE SCISSOR SS + PP (SB110) 1PCS",170,"I",null],["ONLYAURA LADY SCISSOR 1PC",180,"S",null],["ONLYAURA LAVENDER OIL BODY WAX STRIPS 20S+2W",850,"I",null],["ONLYAURA Lavender Shower Gel 400ml",1050,"I",null],["ONLYAURA LONG CHAIN BATH BUFF BH003 1PCS",300,"S",null],["ONLYAURA LONG HANDLE BATH BRUSH BH010 1PCS",500,"S",null],["ONLYAURA LOTUS FLOWER, ALOE VERA & BODY WAX STRIPS 20S+2W",850,"I",null],["ONLYAURA MADECASSOSIDE BLEMISH PAD 100PCS",2000,"I",null],["ONLYAURA MAKEUP BRUSH (HZS605-1) 1PCS",300,"I",null],["ONLYAURA MAKEUP BRUSH JB20L",210,"S",null],["ONLYAURA MAKEUP BRUSH JB20W",220,"I",null],["ONLYAURA MAKEUP BRUSH SET WITH POUCH (WB10), 186.2G",2500,"I",null],["ONLYAURA MAKEUP POWDER PUFF04 2PCS",180,"I",null],["ONLYAURA MAKEUP POWDER PUFF06 SQUARE 2PCS",220,"S",null],["ONLYAURA MAKEUP PUFF 2-PCS FF102",170,"I",null],["ONLYAURA MAKEUP PUFF 2-PCS SET FF222",290,"I",null],["ONLYAURA MAKEUP SPONGE (HZS312) 10GM",200,"I",null],["ONLYAURA MAKEUP SPONGE 4-PCS SET BOX FF710",600,"S",null],["ONLYAURA MAKEUP SPONGE 7-PCS SET WITH BOTTLE (FF707) 78G",850,"I",null],["ONLYAURA MAKEUP SPONGE SET 12-PCS SET (FF428) 37GM",850,"S",null],["ONLYAURA MASK MAKEUP BRUSH HZS609 1PCS",200,"I",null],["ONLYAURA MINERAL SUNSCREEN SPF50 150ML",1100,"I",null],["ONLYAURA MIRACLE POWDER BEAUTY BLENDER RT03",200,"I",null],["ONLYAURA MOISTURIZING 2 IN 1 SHAMPOO 400ML",1150,"S",null],["ONLYAURA MOUSTACHE SCISSORS",160,"S",null],["ONLYAURA NAIL CLIPPER CS (T6613) 1PCS",220,"I",null],["ONLYAURA NAIL CLIPPER CS (T6625-9) 1PCS",250,"I",null],["ONLYAURA NAIL CLIPPER CS (T6626-18) 1PCS",250,"I",null],["ONLYAURA NAIL CLIPPER CS (T6626-20) 1PCS",250,"S",null],["ONLYAURA NAIL CLIPPER CS (T6626-6) 1PCS",250,"S",null],["ONLYAURA NAIL CLIPPER CS (T6626-9) 1PCS",250,"I",null],["ONLYAURA NAIL CLIPPER CS (T6631-5) 1PCS",220,"I",null],["ONLYAURA NAIL CLIPPER CS + ABS (T6625-11) 1PCS",250,"I",null],["ONLYAURA NAIL CLIPPER CS + ZINC ALLOY (T6901) 1PCS",250,"S",null],["ONLYAURA NAIL FILER PS + IRON (HF247) 72x5.3GM",3100,"I",null],["ONLYAURA NAIL FILER WOODEN (HF299)72x 2GM",850,"I","onlyaura-nail-filer-wooden-hf29972x-2gm"],["ONLYAURA NAIL STICKER WOOD (HF901) 1GM",200,"S",null],["ONLYAURA NATURE SHIELD SPF50+ 150ML",1100,"I",null],["Onlyaura Niacinamide and Hyaluronic Facewash 150ML",1000,"I","only-niacinamide-hyaluronic-face-wash-150ml-1"],["ONLYAURA Niacinamide Bodywash 400ml",1050,"S",null],["ONLYAURA Oatmeal Facial Cleanser 150ML",900,"I",null],["ONLYAURA Oil Control Facewash 100ML",450,"I",null],["ONLYAURA ORANGE EXTRACT VITAMIN C NOSE WAX STRIPS 6'S",500,"I",null],["ONLYAURA OVAL CUSHION HAIRBRUSH WHITE 9551E-I",900,"I",null],["ONLYAURA OVAL PADDLE HAIRBRUSH BLACK 9551I-K",800,"I",null],["ONLYAURA OVAL PADDLE HAIRBRUSH SPARY COLOR 9551G-Z",850,"I",null],["ONLYAURA PADDLE HAIRBRUSH BLACK COLOR 2288E-H",750,"I",null],["ONLYAURA PADDLE HAIRBRUSH PINK COLOR 2288G-D",750,"S",null],["ONLYAURA PADDLE HAIRBRUSH WHITE COLOR 2288G-S",750,"S",null],["ONLYAURA PADDLE HAIRBRUSH WHITE COLOR 2288H-H",1050,"I",null],["ONLYAURA PADDLE HAIRBRUSH WHITE COLOR 9551H-H",1050,"I",null],["ONLYAURA PANTHENOL FACIAL CLEANSER 150ML",950,"I",null],["ONLYAURA Papaya Facial Cleanser. 150ML",900,"I",null],["ONLYAURA PEDICURE STONE SILICON DIOXIDE HF650 1PCS",350,"S",null],["ONLYAURA PEDICURE STONE SILICON DIOXIDE HF723 1PCS",350,"I",null],["ONLYAURA Pineapple Facewash 150ML",1000,"I",null],["ONLYAURA PLASTIC FOOT FILE 1PC",150,"S",null],["ONLYAURA Pomegranate Raspberry Body Lotion",1550,"S",null],["ONLYAURA Purifing Facial Cleanser 100ML",1000,"S","onlyaura-purifying-facial-cleanser-100ml"],["ONLYAURA Purifying & Hydrating Rivitalizing Gel",1000,"I",null],["ONLYAURA Refreshing Facewash 100ML",450,"S","onlyaura-refereshing-facewash-100ml"],["ONLYAURA Refreshing Facewash 150ML",1000,"I",null],["ONLYAURA Refreshing Mint Body Lotion",1550,"I",null],["ONLYAURA Retinol Bodywash 400ml",1050,"I",null],["ONLYAURA Retinol Serum 30ML",1300,"S",null],["ONLYAURA Rosemary Biotin Shampoo 300ml",1400,"S",null],["ONLYAURA ROUND HAIRBRUSH BLACK 2012I-K",750,"S",null],["ONLYAURA ROUND HAIRBRUSH PINK COLOR 2012G-D",700,"I",null],["ONLYAURA SCALP BOOSTER 2 IN 1 SHAMPOO 400ML",1150,"I",null],["ONLYAURA SHEA BUTTER BODY WAX STRIPS 20S+2W",850,"I",null],["ONLYAURA SHOWER HAIRBRUSH 8960",650,"I",null],["ONLYAURA SILKSOFT TRIPLE BLADE 2S RAZZOR WOMEN (KL-R308L)",350,"I",null],["ONLYAURA Snail Protein Serum 30ML",1300,"S",null],["ONLYAURA SOFTDEW`TWIN TWIN BLADE 4S RAZZOR WOMEN (KL-201L)",450,"S",null],["ONLYAURA SQUARE PADDLE HAIRBRUSH BLACK 2288I-K",850,"S",null],["ONLYAURA SQUARE PADDLE HAIRBRUSH SPARY COLOR 2288G-Z",900,"I",null],["ONLYAURA SQUARE VENDT HAIRBRUSH WHITE 3011E-I",850,"I",null],["ONLYAURA SQUARE VENT HAIRBRUSH BLACK 3011I-K",800,"S",null],["ONLYAURA SQUARE VENT HAIRBRUSH WHITE COLOR 3011H-H",950,"I",null],["ONLYAURA SQUARE VENTED HAIRBRUSH PINK 3011G-D",700,"I",null],["ONLYAURA Stabilizing Facewash 150ML",1000,"I",null],["ONLYAURA STRAWBERRY SMILES KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML",900,"I",null],["ONLYAURA Sunblock SPF60",450,"I",null],["ONLYAURA Sunblock SPF90",450,"I",null],["ONLYAURA TUNNEL VENT HAIRBRUSH BLACK 9552I-K",750,"I",null],["ONLYAURA TUNNEL VENT HAIRBRUSH PINK COLOR 9552G-D",650,"S",null],["ONLYAURA TUNNEL VENT HAIRBRUSH WHITE COLOR 9552G-S",650,"S",null],["ONLYAURA TWEEZER SS (HS032) 1PCS",170,"S",null],["ONLYAURA TWEEZER SS (HS484) 1PCS",290,"I",null],["ONLYAURA VENT HAIRBRUSH BROWN COLOR 8882",650,"I",null],["ONLYAURA Vitamin C Bodywash 400ml",1050,"S",null],["ONLYAURA Vitamin C Facewash 100ML",450,"S",null],["ONLYAURA Vitamin C Lip Balm 12g",350,"I",null],["ONLYAURA VITAMIN C SERUM 30ML",900,"I",null],["ONLYAURA VITAMIN E SERUM 30ML",900,"I",null],["ONLYAURA VOLUMIZING SHAMPOO 400ML",1150,"I",null],["ONLYAURA WATERMELON WAVE KIDS 2IN1 SHAMPOO+SHOWERGEL 400ML",900,"I",null],["ONLYAURA WHITE SQUARE PADDLE HAIRBRUSH 2288E-I",900,"S",null],["ONLYAURA WITCH HAZEL EXTRACT FACIAL CLEANSER 150ML",950,"I",null],["ONLYAURA WITCH HAZEL NOSE WAX STRIPS 6'S",500,"I",null],["Onlyaura Yeast Elastic Facewash 150ML",1000,"I","only-yeast-elastin-facewash-150ml"]]"""


def bootstrap():
    """Create the folder structure and (only if missing) the web/seed files."""
    for d in (WEB, SEED, RAW, PROC, OUT, LOGS):
        d.mkdir(parents=True, exist_ok=True)
    for p, txt in ((WEB / "live.html", LIVE_HTML), (WEB / "dashboard_template.html", DASH_TPL),
                   (SEED / "catalog_snapshot.json", SNAPSHOT)):
        if not p.exists():
            p.write_text(txt, encoding="utf-8")


# ----------------------------------------------------------------------------- event bus (feeds the live page)
class Bus:
    def __init__(self):
        self.hist, self.cv, self.logf, self.console = [], threading.Condition(), None, True

    def emit(self, **ev):
        ev.setdefault("ts", time.strftime("%H:%M:%S"))
        with self.cv:
            self.hist.append(ev)
            self.cv.notify_all()
        t = ev["t"]
        line = None
        if t == "log":
            line = ev["msg"]
        elif t == "step":
            line = f"[step {ev['id']}] {ev['state']:4s} {ev.get('note', '')}"
        elif t == "file":
            line = f"[saved] {ev['rel']} ({ev['size'] / 1024:.1f} KB)"
        elif t == "done":
            line = f"[done] finished in {ev['elapsed']} s"
        if line:
            full = f"{ev['ts']}  {line}"
            if self.console:
                print(full, flush=True)
            if self.logf:
                self.logf.write(full + "\n")
                self.logf.flush()

    def log(self, lvl, msg):
        self.emit(t="log", lvl=lvl, msg=msg)


bus = Bus()
FAST = False
RUNNING = threading.Lock()


def nap(s):
    if not FAST:
        time.sleep(s)


def saved(path, kind=""):
    path = Path(path)
    bus.emit(t="file", rel=str(path.relative_to(ROOT)).replace("/", "\\") if os.name == "nt" else str(path.relative_to(ROOT)),
             size=path.stat().st_size, kind=kind)


# ----------------------------------------------------------------------------- STEP 1: catalog
def slugify(t):
    return re.sub(r"[^a-z0-9]+", "-", t.lower().replace("'", "")).strip("-")


def http_get(url, timeout=25):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "application/json,text/html,*/*"})
    t0 = time.time()
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.status, r.read(), int((time.time() - t0) * 1000)


def fetch_live(base):
    items, page = [], 1
    while page <= 30:
        url = f"{base}/products.json?limit=250&page={page}"
        bus.emit(t="page", n=page, url=url, status="…", count=0, ms=0)
        status, body, ms = http_get(url)
        data = json.loads(body.decode("utf-8"))
        prods = data.get("products", [])
        (RAW / f"products_page_{page}.json").write_bytes(body)
        bus.emit(t="page", n=page, url=url, status=status, count=len(prods), ms=ms)
        bus.log("ok", f"GET {url} -> {status}, {len(prods)} products, {ms} ms")
        saved(RAW / f"products_page_{page}.json", "raw")
        if not prods:
            break
        for p in prods:
            vs = p.get("variants", [])
            regs = []
            for v in vs:
                pr, cmp_ = float(v["price"]), v.get("compare_at_price")
                regs.append(float(cmp_) if cmp_ and float(cmp_) > pr else pr)        # regular, not sale price
            it = (p["title"].strip(), int(round(min(regs))) if regs else 0,
                  "I" if any(v.get("available") for v in vs) else "S", p["handle"])
            items.append(it)
            bus.emit(t="found", name=it[0], price=it[1], stock=it[2])
            nap(0.004)
        page += 1
    if not items:
        raise RuntimeError("website returned no products")
    return items


def load_snapshot():
    f = SEED / "catalog_snapshot.json"
    items = [(a, b, c, d) for a, b, c, d in json.loads(f.read_text(encoding="utf-8"))]
    bus.emit(t="page", n=1, url=str(f.relative_to(ROOT)), status="local", count=len(items), ms=0, local=True)
    bus.log("warn", f"Using offline snapshot: {len(items)} products captured 27-Nov-2026")
    for it in items:
        bus.emit(t="found", name=it[0], price=it[1], stock=it[2])
        nap(0.003)
    return items


# ----------------------------------------------------------------------------- STEP 2: classification
def classify(title):
    t = title.lower()
    if "kids" in t:
        if "shampoo+showergel" in t or "2in1" in t: return ("Kids Care", "Kids Shampoo & Shower Gel")
        if "shampoo" in t:   return ("Kids Care", "Kids Shampoo")
        if "manicure" in t:  return ("Kids Care", "Kids Manicure Set")
        if "hairbrush" in t: return ("Kids Care", "Kids Hair Brush")
        if "scissor" in t:   return ("Kids Care", "Kids Scissor")
    if "wax strips" in t:      return ("Personal Care", "Wax & Strips")
    if "razor" in t or "razzor" in t: return ("Accessories", "Razors")
    if "serum and lotion" in t: return ("Personal Care", "Body Lotion")
    if "sheet mask" in t:      return ("Skin Care", "Sheet Mask")
    if "scrub" in t:           return ("Skin Care", "Face Scrub")
    if re.search(r"\bpad\b", t): return ("Skin Care", "Toning Pad")
    if "serum" in t:           return ("Skin Care", "Face Serum")
    if "sunblock" in t or "sunscreen" in t or "spf" in t: return ("Skin Care", "Sunblock")
    if "gel cream" in t or "rivitalizing gel" in t: return ("Skin Care", "Cream")
    if "facewash brush" in t or "facewash puff" in t: return ("Accessories", "Face Cleansing Tools")
    if "facewash" in t or "facewsah" in t or "facial cleanser" in t: return ("Skin Care", "Facewash")
    if "conditioner" in t:     return ("Hair Care", "Conditioner")
    if "heat protect spray" in t: return ("Hair Care", "Hair Spray")
    if "hair mask" in t:       return ("Hair Care", "Hair Mask")
    if "shampoo" in t:         return ("Hair Care", "Shampoo")
    if "body lotion" in t:     return ("Personal Care", "Body Lotion")
    if "bodywash" in t or "shower gel" in t: return ("Personal Care", "Body Wash")
    if "shaving foam" in t:    return ("Personal Care", "Shaving Foam")
    if "hand cream" in t:      return ("Personal Care", "Hand Cream")
    if "lip balm" in t:        return ("Personal Care", "Lip Balm")
    if "mouth spray" in t:     return ("Personal Care", "Mouth Spray")
    if "petroleum jelly" in t: return ("Personal Care", "Petroleum Jelly")
    if "bath" in t:            return ("Accessories", "Bath Accessories")
    if "cosmetic" in t and "bag" in t: return ("Accessories", "Cosmetic Bags")
    if "mirror" in t:          return ("Accessories", "Beauty Tools")
    if "makeup brush" in t or "make up brush" in t: return ("Accessories", "Makeup Brushes")
    if "puff" in t or "sponge" in t or "beauty blender" in t: return ("Accessories", "Makeup Sponges & Puffs")
    if "hairbrush" in t or "hair brush" in t or "comb" in t or "roller" in t or "head massager" in t:
        return ("Accessories", "Hair Tools")
    if any(k in t for k in ("cuticle", "manicure", "pedicure", "nail", "foot file", "foot filer")):
        return ("Accessories", "Manicure & Pedicure")
    if "scissor" in t:         return ("Accessories", "Scissors")
    if "tweezer" in t or "eyelash curler" in t or "pro set" in t: return ("Accessories", "Beauty Tools")
    raise ValueError(title)


# ----------------------------------------------------------------------------- STEP 3/4: masters + simulation
STORES = [("S01", "Emporium Mall", "Lahore", "Central"), ("S02", "Packages Mall", "Lahore", "Central"),
          ("S03", "Dolmen Mall Clifton", "Karachi", "South"), ("S04", "LuckyOne Mall", "Karachi", "South"),
          ("S05", "The Centaurus Mall", "Islamabad", "North")]
BAS = [  # id, name, store, target, hire, planned achievement, rows, conversion range
    ("BA01", "Ayesha Khan", "S01", 170000, dt.date(2023, 3, 6), 1.06, 36, (0.40, 0.55)),
    ("BA02", "Sara Ahmed", "S01", 160000, dt.date(2024, 1, 15), 0.78, 30, (0.30, 0.45)),
    ("BA03", "Hina Tariq", "S02", 150000, dt.date(2023, 8, 21), 0.97, 34, (0.40, 0.55)),
    ("BA04", "Nimra Ali", "S03", 140000, dt.date(2024, 6, 3), 0.83, 30, (0.30, 0.45)),
    ("BA05", "Zainab Malik", "S04", 180000, dt.date(2022, 11, 14), 0.72, 28, (0.30, 0.45)),
    ("BA06", "Mahnoor Raza", "S05", 120000, dt.date(2025, 4, 28), 0.50, 22, (0.25, 0.35)),
]
START, END = dt.date(2026, 11, 1), dt.date(2026, 11, 27)
DATES = [START + dt.timedelta(days=i) for i in range((END - START).days + 1)]
is_wkend = lambda d: d.weekday() in (4, 5, 6)                      # Fri, Sat, Sun
HOT = ("retinol facewash 150ml", "vitamin c gel facewash", "niacinamide and hyaluronic facewash", "charcoal facewash 100ml")


def sku_weight(p):
    sub, t = p["Sub_Category"], p["Product_Name"].lower()
    w = {"Facewash": 2.2, "Shampoo": 1.6, "Face Serum": 2, "Body Lotion": 2, "Body Wash": 2, "Sunblock": 2,
         "Hand Cream": 1.5, "Conditioner": 1.5, "Lip Balm": 1.5, "Kids Shampoo": 1, "Kids Shampoo & Shower Gel": 1,
         "Shaving Foam": 1, "Sheet Mask": 1, "Wax & Strips": 0.7, "Cream": 1, "Toning Pad": 0.8,
         "Mouth Spray": 0.8, "Petroleum Jelly": 0.8, "Hair Spray": 1, "Hair Mask": 1}.get(sub)
    if w is None:
        w = 0.15 if p["Category"] in ("Accessories", "Kids Care") else 0.8
    if any(h in t for h in HOT):
        w += 1.5
    return w


def simulate(products):
    instock = [p for p in products if p["Website_Stock_Status"] == "In Stock"]
    sku_w = [sku_weight(p) for p in instock]
    date_w = [1.5 if is_wkend(d) else 1.0 for d in DATES]

    def build(seed):
        r, rows = random.Random(seed), []
        for ba_id, name, store, target, hire, ach, nrows, conv in BAS:
            used, want, ba_rows = set(), target * ach, []
            while len(ba_rows) < nrows:
                d, p = r.choices(DATES, date_w)[0], r.choices(instock, sku_w)[0]
                if (d, p["SKU_ID"]) in used:
                    continue
                used.add((d, p["SKU_ID"]))
                u = r.randint(3, 7) if is_wkend(d) else r.randint(1, 5)
                ba_rows.append(dict(BA_ID=ba_id, Store_ID=store, Date=d, p=p, units=u, conv=conv))
            k = want / sum(x["p"]["Unit_Price_PKR"] * x["units"] for x in ba_rows)
            for x in ba_rows:
                x["units"] = max(1, round(x["units"] * k))
            for _ in range(4000):
                cur = sum(x["p"]["Unit_Price_PKR"] * x["units"] for x in ba_rows)
                diff = want - cur
                if abs(diff) <= want * 0.004:
                    break
                x = r.choice(ba_rows)
                pr = x["p"]["Unit_Price_PKR"]
                if diff > 0 and pr <= diff + want * 0.004:
                    x["units"] += 1
                elif diff < 0 and x["units"] > 1 and pr <= -diff + want * 0.004:
                    x["units"] -= 1
            rows += ba_rows
        return rows

    for seed in range(1, 500):
        rows = build(seed)
        if len({x["Date"] for x in rows}) == len(DATES):
            break
    rows.sort(key=lambda x: (x["Date"], x["BA_ID"], x["p"]["SKU_ID"]))
    rr, sales = random.Random(77), []
    for i, x in enumerate(rows, 1):
        p, u = x["p"], x["units"]
        c = rr.uniform(*x["conv"])
        demos = min(max(round(u / c), math.ceil(u / 0.55)), math.floor(u / 0.25))
        sales.append(dict(Transaction_ID=f"TXN-{i:04d}", Date=x["Date"], BA_ID=x["BA_ID"], Store_ID=x["Store_ID"],
                          SKU_ID=p["SKU_ID"], Product_Name=p["Product_Name"], Category=p["Category"],
                          Unit_Price_PKR=p["Unit_Price_PKR"], Units_Sold=u, Total_Sales_PKR=p["Unit_Price_PKR"] * u,
                          Customer_Demos_Given=demos))
    return sales


# ----------------------------------------------------------------------------- STEP 5-7: outputs
PH = ["SKU_ID", "Product_Name", "Category", "Sub_Category", "Unit_Price_PKR", "Website_Stock_Status", "Product_URL"]
SH = ["Transaction_ID", "Date", "BA_ID", "Store_ID", "SKU_ID", "Product_Name", "Category", "Unit_Price_PKR",
      "Units_Sold", "Total_Sales_PKR", "Customer_Demos_Given"]


def write_workbook(path, products, sales):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.comments import Comment
    from openpyxl.utils import get_column_letter
    hfont = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    bfont, hfill, bfill = Font(name="Arial", size=10), PatternFill("solid", fgColor="2E5A44"), PatternFill("solid", fgColor="F1F6F3")
    border = Border(bottom=Side(style="thin", color="D9E2DC"))

    def sheet(ws, headers, data, widths, fmts=None, note=None):
        fmts = fmts or {}
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill, c.alignment = hfont, hfill, Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 22
        for r_i, row in enumerate(data, 2):
            ws.append(row)
            for c_i, c in enumerate(ws[r_i], 1):
                c.font, c.border = bfont, border
                if r_i % 2 == 1:
                    c.fill = bfill
                f = fmts.get(headers[c_i - 1])
                if f:
                    c.number_format = f
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell, text in (note or {}).items():
            cm = Comment(text, "Data note")
            cm.width, cm.height = 340, 140
            ws[cell].comment = cm

    wb = Workbook()
    ws = wb.active
    ws.title = "Product_Master"
    sheet(ws, PH, [[p[h] for h in PH] for p in products], [10, 62, 15, 26, 16, 22, 78], {"Unit_Price_PKR": "#,##0"},
          {"E1": "Regular (list/MRP) price from onlyaura.com.pk. Sale prices are NOT used. Variant products use the lowest ('From') regular price.",
           "F1": "Stock status as listed on the website when the catalog was captured.",
           "C1": "Category/Sub_Category follow the site menu; items outside a menu collection were mapped by product type."})
    sheet(wb.create_sheet("Store_Master"), ["Store_ID", "Store_Name", "City", "Region"], STORES, [10, 26, 14, 12])
    sheet(wb.create_sheet("BA_Master"), ["BA_ID", "BA_Name", "Store_ID", "Monthly_Target_PKR", "Hire_Date"],
          [[b[0], b[1], b[2], b[3], b[4]] for b in BAS], [10, 20, 11, 20, 13],
          {"Monthly_Target_PKR": "#,##0", "Hire_Date": "yyyy-mm-dd"})
    sheet(wb.create_sheet("Sales_Data"), SH, [[s[h] for h in SH] for s in sales], [15, 12, 9, 10, 10, 62, 15, 16, 12, 16, 22],
          {"Date": "yyyy-mm-dd", "Unit_Price_PKR": "#,##0", "Total_Sales_PKR": "#,##0"},
          {"A1": "DUMMY DATA for demo purposes: simulated transactions (1-27 Nov 2026). SKUs/prices come from Product_Master; only 'In Stock' SKUs are sold. Total_Sales_PKR = Unit_Price_PKR x Units_Sold stored as static values."})
    wb.save(path)


def theme_dict():
    sd = lambda c: {"solid": {"color": c}}
    G, T, CV, CD, LN = "#2E5A44", "#1F2937", "#F8F9FA", "#FFFFFF", "#E5E7EB"
    return {"name": "ONLYAURA Botanical", "dataColors": ["#2E5A44", "#D4A373", "#52796F", "#E9C46A", "#84A98C", "#264653"],
            "background": CD, "foreground": T, "tableAccent": G, "good": G, "neutral": "#E9C46A", "bad": "#C8553D",
            "maximum": G, "center": "#E9C46A", "minimum": "#D4A373", "firstLevelElements": T, "secondLevelElements": "#4B5563",
            "thirdLevelElements": LN, "fourthLevelElements": "#9CA3AF", "secondaryBackground": CV,
            "textClasses": {"callout": {"fontSize": 28, "fontFace": "Segoe UI Semibold", "color": G},
                            "title": {"fontSize": 12, "fontFace": "Segoe UI Semibold", "color": T},
                            "header": {"fontSize": 12, "fontFace": "Segoe UI Semibold", "color": T},
                            "label": {"fontSize": 10, "fontFace": "Segoe UI", "color": T},
                            "largeTitle": {"fontSize": 20, "fontFace": "Segoe UI Semibold", "color": G},
                            "smallLabel": {"fontSize": 9, "fontFace": "Segoe UI", "color": "#4B5563"}},
            "visualStyles": {
                "page": {"*": {"background": [{"color": sd(CV), "transparency": 0}], "outspace": [{"color": sd(CV), "transparency": 0}]}},
                "*": {"*": {"*": [{"fontFamily": "Segoe UI", "fontSize": 10, "color": sd(T)}],
                            "background": [{"show": True, "color": sd(CD), "transparency": 0}],
                            "border": [{"show": True, "color": sd(LN), "radius": 12}],
                            "title": [{"show": True, "fontColor": sd(T), "fontFamily": "Segoe UI Semibold", "fontSize": 12, "alignment": "left"}],
                            "dropShadow": [{"show": False}], "padding": [{"top": 8, "bottom": 8, "left": 10, "right": 10}]}},
                "card": {"*": {"labels": [{"color": sd(G), "fontSize": 28, "fontFamily": "Segoe UI Semibold"}],
                               "categoryLabels": [{"show": True, "color": sd("#52796F"), "fontSize": 11, "fontFamily": "Segoe UI"}]}},
                "slicer": {"*": {"header": [{"show": True, "fontColor": sd(G), "fontFamily": "Segoe UI Semibold", "textSize": 11}],
                                 "items": [{"fontColor": sd(T), "fontFamily": "Segoe UI", "textSize": 10}]}},
                "tableEx": {"*": {"columnHeaders": [{"fontColor": sd("#FFFFFF"), "backColor": sd(G), "fontFamily": "Segoe UI Semibold", "fontSize": 10}],
                                  "values": [{"fontColor": sd(T), "fontFamily": "Segoe UI", "fontSize": 10}]}},
                "pivotTable": {"*": {"columnHeaders": [{"fontColor": sd("#FFFFFF"), "backColor": sd(G), "fontFamily": "Segoe UI Semibold", "fontSize": 10}],
                                     "values": [{"fontColor": sd(T), "fontFamily": "Segoe UI", "fontSize": 10}]}}}}


def dashboard_html(products, sales):
    tpl = (WEB / "dashboard_template.html").read_text(encoding="utf-8")
    pm = {p["SKU_ID"]: p for p in products}
    skus = list(dict.fromkeys(s["SKU_ID"] for s in sales))
    si = {s: i for i, s in enumerate(skus)}
    S = [[re.sub(r"^(ONLYAURA|ONLY) ", "", pm[s]["Product_Name"], flags=re.I).strip(), pm[s]["Category"], pm[s]["Unit_Price_PKR"]] for s in skus]
    B = [[b[0], b[1], b[2], b[3]] for b in BAS]
    bi = {b[0]: i for i, b in enumerate(B)}
    ST = [list(s) for s in STORES]
    R = [[s["Date"].day, bi[s["BA_ID"]], si[s["SKU_ID"]], s["Units_Sold"], s["Customer_Demos_Given"]] for s in sales]
    return tpl.replace("__DATA__", json.dumps(dict(S=S, B=B, ST=ST, R=R), separators=(",", ":")))


def write_csv(path, headers, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(headers)
        w.writerows(rows)


# ----------------------------------------------------------------------------- the pipeline
def pipeline(mode="live", base=SITE):
    t0 = time.time()
    bus.emit(t="reset")
    step_t = {}

    def step(i, state, note=""):
        if state == "run":
            step_t[i] = time.time()
        elif state == "done":
            note = f"{note} · {time.time() - step_t[i]:.1f}s" if note else f"{time.time() - step_t[i]:.1f}s"
        bus.emit(t="step", id=i, state=state, note=note)

    cur = 1
    try:
        bootstrap()
        # 1 ---- fetch
        step(1, "run", "connecting to " + base)
        items, source = None, "snapshot"
        if mode == "live":
            try:
                items, source = fetch_live(base), "live"
            except Exception as e:
                bus.log("err", f"Live fetch failed ({type(e).__name__}: {e}) -> falling back to snapshot")
        bus.emit(t="meta", source=source, base=base)
        if items is None:
            items = load_snapshot()
        raw = {"source": source, "base": base, "fetched_at": dt.datetime.now().isoformat(timespec="seconds"),
               "count": len(items), "items": [dict(title=a, regular_price_pkr=b, stock=c, handle=d) for a, b, c, d in items]}
        (RAW / "catalog_raw.json").write_text(json.dumps(raw, indent=1, ensure_ascii=False), encoding="utf-8")
        saved(RAW / "catalog_raw.json", "raw")
        step(1, "done", f"{len(items)} products ({source})")
        # 2 ---- classify
        cur = 2
        step(2, "run", "applying category rules")
        products = []
        for i, (title, price, st, slug) in enumerate(items, 1):
            try:
                cat, sub = classify(title)
            except ValueError:
                cat, sub = "Uncategorised", "Other"
            p = dict(SKU_ID=f"SKU-{i:03d}", Product_Name=title, Category=cat, Sub_Category=sub, Unit_Price_PKR=price,
                     Website_Stock_Status="In Stock" if st == "I" else "Sold Out",
                     Product_URL=f"{base}/products/{slug or slugify(title)}")
            products.append(p)
            bus.emit(t="product", sku=p["SKU_ID"], name=title, cat=cat, sub=sub, price=price, stock=st)
            nap(0.005)
        write_csv(PROC / "product_master.csv", PH, [[p[h] for h in PH] for p in products])
        saved(PROC / "product_master.csv", "csv")
        n_in = sum(p["Website_Stock_Status"] == "In Stock" for p in products)
        step(2, "done", f"{len(products)} SKUs · {n_in} in stock")
        # 3 ---- masters
        cur = 3
        step(3, "run", "building store & BA masters")
        bus.emit(t="masters", bas=[dict(id=b[0], name=b[1], store=b[2], target=b[3]) for b in BAS])
        write_csv(PROC / "store_master.csv", ["Store_ID", "Store_Name", "City", "Region"], STORES)
        write_csv(PROC / "ba_master.csv", ["BA_ID", "BA_Name", "Store_ID", "Monthly_Target_PKR", "Hire_Date"],
                  [[b[0], b[1], b[2], b[3], b[4]] for b in BAS])
        saved(PROC / "store_master.csv", "csv")
        saved(PROC / "ba_master.csv", "csv")
        nap(0.6)
        step(3, "done", "5 stores · 6 BAs")
        # 4 ---- simulate
        cur = 4
        step(4, "run", "simulating 180 sales rows")
        sales = simulate(products)
        names = {b[0]: b[1] for b in BAS}
        for s in sales:
            bus.emit(t="sale", txn=s["Transaction_ID"], date=s["Date"].isoformat(), day=s["Date"].day, ba=s["BA_ID"],
                     ba_name=names[s["BA_ID"]], name=s["Product_Name"][:48], units=s["Units_Sold"], total=s["Total_Sales_PKR"])
            nap(0.012)
        write_csv(PROC / "sales_data.csv", SH, [[s[h] for h in SH] for s in sales])
        saved(PROC / "sales_data.csv", "csv")
        # validation
        pm = {p["SKU_ID"]: p for p in products}
        tgt = {b[0]: b[3] for b in BAS}
        rev = defaultdict(int)
        for s in sales:
            rev[s["BA_ID"]] += s["Total_Sales_PKR"]
        checks = [
            (f"{len(sales)} sales rows generated", len(sales) == 180),
            ("Total_Sales_PKR = price x units on every row", all(s["Total_Sales_PKR"] == s["Unit_Price_PKR"] * s["Units_Sold"] for s in sales)),
            ("Customer demos always > units sold", all(s["Customer_Demos_Given"] > s["Units_Sold"] for s in sales)),
            ("Conversion per row between 25% and 55%", all(0.25 <= s["Units_Sold"] / s["Customer_Demos_Given"] <= 0.55 for s in sales)),
            ("Every sale matches Product_Master (name, price, category)", all(
                pm[s["SKU_ID"]]["Product_Name"] == s["Product_Name"] and pm[s["SKU_ID"]]["Unit_Price_PKR"] == s["Unit_Price_PKR"] for s in sales)),
            ("Only In Stock SKUs were sold", all(pm[s["SKU_ID"]]["Website_Stock_Status"] == "In Stock" for s in sales)),
            ("All 27 days (1-27 Nov) have sales", len({s["Date"] for s in sales}) == 27),
            ("Top BAs 95-110%, mid 70-85%, weak 45-55% of target", all(
                lo <= rev[b[0]] / tgt[b[0]] <= hi for b, (lo, hi) in zip(BAS, [(.95, 1.10), (.70, .85), (.95, 1.10), (.70, .85), (.70, .85), (.45, .55)]))),
        ]
        for name, ok in checks:
            bus.emit(t="check", name=name, ok=bool(ok))
        if not all(ok for _, ok in checks):
            bus.log("warn", "Some integrity checks failed (expected when the live catalog differs from the snapshot)")
        step(4, "done", "180 rows · checks " + ("passed" if all(ok for _, ok in checks) else "see list"))
        # 5 ---- excel
        cur = 5
        step(5, "run", "writing Excel workbook")
        xl = OUT / "ONLYAURA_BA_Demo_Data.xlsx"
        write_workbook(xl, products, sales)
        saved(xl, "xlsx")
        step(5, "done", "4 sheets")
        # 6 ---- theme
        cur = 6
        step(6, "run", "writing Power BI theme")
        th = OUT / "ONLYAURA_Theme.json"
        th.write_text(json.dumps(theme_dict(), indent=2), encoding="utf-8")
        saved(th, "json")
        nap(0.4)
        step(6, "done")
        # 7 ---- dashboard
        cur = 7
        step(7, "run", "building HTML dashboard")
        dh = OUT / "ONLYAURA_BA_Dashboard.html"
        dh.write_text(dashboard_html(products, sales), encoding="utf-8")
        saved(dh, "html")
        step(7, "done")
        # summary
        tot, un = sum(s["Total_Sales_PKR"] for s in sales), sum(s["Units_Sold"] for s in sales)
        dm, target = sum(s["Customer_Demos_Given"] for s in sales), sum(b[3] for b in BAS)
        kp = [("Products", str(len(products))), ("Revenue (PKR)", f"{tot:,}"), ("Target achievement", f"{tot / target:.1%}"),
              ("Units", f"{un:,}"), ("Conversion", f"{un / dm:.1%}"), ("SKUs sold", str(len({s['SKU_ID'] for s in sales})))]
        bus.emit(t="done", elapsed=round(time.time() - t0, 1), kpis=kp)
    except Exception as e:
        bus.log("err", f"{type(e).__name__}: {e}")
        bus.log("err", traceback.format_exc().splitlines()[-3].strip())
        bus.emit(t="step", id=cur, state="fail", note=str(e)[:80])
        bus.emit(t="error", msg=str(e))


def run_async(mode, base):
    if not RUNNING.acquire(blocking=False):
        return False

    def go():
        try:
            pipeline(mode, base)
        finally:
            RUNNING.release()
    threading.Thread(target=go, daemon=True).start()
    return True


# ----------------------------------------------------------------------------- local web server
class H(BaseHTTPRequestHandler):
    base, mode = SITE, "live"
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass

    def _send(self, code, body, ctype="text/html; charset=utf-8", extra=None):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        q = urllib.parse.parse_qs(u.query)
        if u.path == "/":
            return self._send(200, (WEB / "live.html").read_text(encoding="utf-8"))
        if u.path == "/dashboard":
            f = OUT / "ONLYAURA_BA_Dashboard.html"
            return self._send(200, f.read_text(encoding="utf-8") if f.exists() else "<p style='font:14px sans-serif;padding:20px'>Dashboard not built yet - wait for step 7.</p>")
        if u.path == "/download":
            f = (ROOT / q.get("f", [""])[0]).resolve()
            if DATA.resolve() in f.parents and f.is_file():
                return self._send(200, f.read_bytes(), "application/octet-stream",
                                  {"Content-Disposition": f'attachment; filename="{f.name}"'})
            return self._send(404, "not found", "text/plain")
        if u.path == "/events":
            self.send_response(200)
            self.send_header("Content-Type", "text/event-stream")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Connection", "keep-alive")
            self.end_headers()
            i = 0
            try:
                while True:
                    with bus.cv:
                        if i >= len(bus.hist):
                            bus.cv.wait(15)
                        evs, i = bus.hist[i:], len(bus.hist)
                    if not evs:
                        self.wfile.write(b": ping\n\n")
                    for ev in evs:
                        self.wfile.write(("data: " + json.dumps(ev, default=str) + "\n\n").encode("utf-8"))
                    self.wfile.flush()
            except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError, OSError):
                return
        self._send(404, "not found", "text/plain")

    def do_POST(self):
        u = urllib.parse.urlparse(self.path)
        q = urllib.parse.parse_qs(u.query)
        if u.path == "/run":
            ok = run_async(q.get("mode", ["live"])[0], H.base)
            return self._send(200 if ok else 409, json.dumps({"started": ok}), "application/json")
        if u.path == "/open-folder":
            try:
                if os.name == "nt":
                    os.startfile(str(OUT))
                elif sys.platform == "darwin":
                    os.system(f'open "{OUT}"')
                else:
                    os.system(f'xdg-open "{OUT}" >/dev/null 2>&1 &')
            except Exception as e:
                bus.log("warn", f"could not open folder: {e}")
            return self._send(200, "{}", "application/json")
        self._send(404, "not found", "text/plain")


def main():
    global FAST
    ap = argparse.ArgumentParser(description="ONLYAURA live data pipeline")
    ap.add_argument("--offline", action="store_true", help="skip the website, use the saved snapshot")
    ap.add_argument("--no-browser", action="store_true")
    ap.add_argument("--headless", action="store_true", help="run once in the console, no web page")
    ap.add_argument("--fast", action="store_true", help="no animation delays")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--base", default=SITE)
    ap.add_argument("--init", action="store_true", help="only create the folder structure")
    a = ap.parse_args()
    FAST = a.fast or a.headless
    bootstrap()
    if a.init:
        print("Folder structure created in", ROOT)
        return
    bus.logf = open(LOGS / f"run_{time.strftime('%Y%m%d_%H%M%S')}.log", "w", encoding="utf-8")
    mode = "snapshot" if a.offline else "live"
    H.base, H.mode = a.base.rstrip("/"), mode
    print("=" * 60 + "\n  ONLYAURA - live data pipeline\n  project folder:", ROOT, "\n" + "=" * 60)
    if a.headless:
        pipeline(mode, H.base)
        return
    srv = None
    for port in range(a.port, a.port + 20):
        try:
            srv = ThreadingHTTPServer(("127.0.0.1", port), H)
            break
        except OSError:
            continue
    if srv is None:
        sys.exit("No free port found")
    srv.daemon_threads = True
    url = f"http://127.0.0.1:{port}"
    print(f"  live page: {url}   (press Ctrl+C to stop)\n")
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    if not a.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    time.sleep(1.2)                                   # let the browser connect, then start the pipeline
    run_async(mode, H.base)
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("\nStopped.")


if __name__ == "__main__":
    main()
