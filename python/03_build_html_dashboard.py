"""FraudScope - Step 3: build the self-contained HTML dashboard from results.pkl (no external libraries)."""
import pickle, json, sys
R = pickle.load(open('/home/claude/fraudscope/work/results.pkl', 'rb'))
OUT = sys.argv[1] if len(sys.argv) > 1 else '/home/claude/fraudscope/html/FraudScope_Dashboard.html'
c = R['cube']
hr = c.groupby(['type', 'hour']).agg(t=('txns', 'sum'), f=('fraud', 'sum'), a=('fraud_amount', 'sum')).reset_index()
dy = c.groupby(['type', 'day']).agg(t=('txns', 'sum'), f=('fraud', 'sum')).reset_index()
top = R['top_full'].head(10)
D = dict(
    types=[[r.type, int(r.txns), int(r.fraud), round(float(r.amount)), round(float(r.fraud_amount)), int(r.flagged)] for r in R['by_type'].itertuples()],
    hr=[[r.type, int(r.hour), int(r.t), int(r.f), round(float(r.a))] for r in hr.itertuples()],
    dy=[[r.type, int(r.day), int(r.t), int(r.f)] for r in dy.itertuples()],
    bands=[[r.band, int(r.txns), int(r.fraud)] for r in R['bands'].itertuples()],
    pats=[[k, v[0], v[1], round(v[2])] for k, v in R['patterns'].items()],
    tiers=[['Critical', 5814, 5814, 7750385746], ['High', 2194, 2194, 2797012671], ['Medium', 17851, 157, 1497706876], ['Low', 2744550, 48, 11310135]],
    tcN=2770409, auc=round(R['auc'], 4), mule=R['mule_dest_n'],
    top=[[f'TX-{i + 1:02d}', int((r.step - 1) % 24), r.type, round(float(r.amount)), r.nameOrig, r.nameDest, round(float(r.ml_score), 4), int(r.isFraud)] for i, r in enumerate(top.itertuples())],
)
HTML = r'''<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>FraudScope | Fraud Investigation Dashboard</title>
<style>
:root{--bg:#f3f5fa;--card:#fff;--ink:#1b2437;--mute:#64708a;--line:#e2e7f0;--navy:#1f3864;--red:#c0392b;--amb:#e67e22;--teal:#0f7b8a;--grn:#27ae60;--vio:#7d3c98}
@media(prefers-color-scheme:dark){:root{--bg:#0f1524;--card:#18213a;--ink:#e8ecf6;--mute:#93a0bd;--line:#2a3555;--navy:#2b4a85}}
*{box-sizing:border-box}body{margin:0;font:14px/1.45 system-ui,-apple-system,"Segoe UI",Arial,sans-serif;background:var(--bg);color:var(--ink)}
header{background:linear-gradient(120deg,#1f3864,#0f7b8a);color:#fff;padding:22px 5vw}header h1{margin:0;font-size:24px;letter-spacing:.3px}header p{margin:4px 0 0;opacity:.85;font-size:13px}
main{max-width:1280px;margin:0 auto;padding:18px 4vw 40px}
.bar{display:flex;gap:10px;flex-wrap:wrap;align-items:center;position:sticky;top:0;z-index:5;background:var(--bg);padding:10px 0}
.chip{border:1px solid var(--line);background:var(--card);color:var(--ink);padding:7px 14px;border-radius:99px;cursor:pointer;font:inherit}
.chip.on{background:var(--navy);color:#fff;border-color:var(--navy)}.bar b{color:var(--mute);font-size:12px;text-transform:uppercase;letter-spacing:.6px}
.grid{display:grid;gap:14px}.k{grid-template-columns:repeat(auto-fit,minmax(148px,1fr))}.two{grid-template-columns:repeat(auto-fit,minmax(340px,1fr))}
.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:16px;box-shadow:0 1px 3px rgba(20,30,60,.06)}
.kpi small{color:var(--mute);font-size:11px;text-transform:uppercase;letter-spacing:.6px}.kpi div{font-size:28px;font-weight:700;margin-top:4px}.kpi span{font-size:12px;color:var(--mute)}
h2{font-size:15px;margin:0 0 2px}.sub{color:var(--mute);font-size:12px;margin:0 0 10px}h3{margin:22px 0 10px;font-size:13px;color:var(--teal);text-transform:uppercase;letter-spacing:.8px}
svg{width:100%;height:auto;display:block}svg text{fill:var(--mute);font-size:10px}svg .g{stroke:var(--line)}
table{width:100%;border-collapse:collapse;font-size:13px}th{text-align:left;color:var(--mute);font-size:11px;text-transform:uppercase;padding:6px 8px;border-bottom:2px solid var(--line)}td{padding:8px;border-bottom:1px solid var(--line)}
.meter{height:8px;border-radius:5px;background:var(--line);min-width:70px}.meter i{display:block;height:100%;border-radius:5px;background:var(--teal)}
.tag{padding:2px 9px;border-radius:99px;font-size:11px;font-weight:700;color:#fff}.Critical{background:var(--red)}.High{background:var(--amb)}.Medium{background:#d4ac0d}.Low{background:var(--grn)}
.ins li{margin:7px 0}.ins b{color:var(--red)}.rec{display:flex;gap:10px;padding:10px 0;border-bottom:1px solid var(--line)}.rec:last-child{border:0}.rec em{font-style:normal;font-size:11px;font-weight:700;color:#fff;background:var(--red);border-radius:6px;padding:2px 7px;height:fit-content}
.rec em.p2{background:var(--amb)}.rec em.p3{background:#b7950b}.tier{display:flex;height:26px;border-radius:8px;overflow:hidden;margin:6px 0 10px}.tier div{display:flex;align-items:center;justify-content:center;color:#fff;font-size:11px;font-weight:700}
.wrap{overflow-x:auto}footer{color:var(--mute);font-size:12px;margin-top:26px}
</style></head><body>
<header><h1>FRAUDSCOPE &nbsp;|&nbsp; Banking Fraud Investigation Dashboard</h1><p>PaySim simulated mobile-money data &middot; 6,362,620 transactions &middot; 31 days &middot; amounts in simulated currency units</p></header>
<main>
<div class="bar"><b>Transaction type</b><span id="chips"></span></div>
<div class="grid k" id="kpis"></div>
<h3>Where, when and how much</h3>
<div class="grid two">
<div class="card"><h2>Fraud transactions by type</h2><p class="sub">Only TRANSFER and CASH_OUT carry fraud (click a type above to filter the other charts)</p><div id="c1"></div></div>
<div class="card"><h2>Fraud rate by hour of day</h2><p class="sub" id="s2"></p><div id="c2"></div></div>
<div class="card"><h2>Daily fraud transactions</h2><p class="sub">Steady attack volume across all 31 days</p><div id="c3"></div></div>
<div class="card"><h2>Fraud by amount band</h2><p class="sub">TRANSFER + CASH_OUT, fraud transactions per band</p><div id="c4"></div></div>
</div>
<h3>Risk scoring &amp; patterns</h3>
<div class="grid two">
<div class="card"><h2>Risk tiers (rule score, full data)</h2><p class="sub">Critical + High catch every drained-account fraud with zero false positives in this synthetic data</p><div class="tier" id="tier"></div><div class="wrap"><table id="tt"></table></div></div>
<div class="card"><h2>Pattern strength</h2><p class="sub">Precision = share of matching transactions that are fraud; recall = share of all fraud caught</p><div class="wrap"><table id="pt"></table></div></div>
</div>
<h3>Investigate first</h3>
<div class="card"><h2>Top 10 alerts by ML risk score</h2><p class="sub">Gradient-boosting score over all 2.77M TRANSFER + CASH_OUT transactions (hold-out AUC <span id="auc"></span>)</p><div class="wrap"><table id="qt"></table></div></div>
<h3>Key insights &amp; recommendations</h3>
<div class="grid two"><div class="card"><h2>Insights</h2><ul class="ins" id="ins"></ul></div><div class="card"><h2>Recommended prevention rules</h2><div id="rec"></div></div></div>
<footer>Data is synthetic (PaySim): fraud is almost perfectly separable, so treat accuracy as an upper bound. Full Excel workbook, SQL and Power BI files are in the same project folder.</footer>
</main>
<script>
const D=__DATA__;let T='All';
const f0=n=>Math.round(n).toLocaleString('en-US'),pc=(n,d=2)=>(n*100).toFixed(d)+'%',
cm=n=>n>=1e9?(n/1e9).toFixed(2)+'B':n>=1e6?(n/1e6).toFixed(2)+'M':n>=1e3?(n/1e3).toFixed(1)+'K':n.toFixed(0);
const $=id=>document.getElementById(id),sel=r=>T==='All'||r[0]===T;
function bars(el,lab,val,o){o=o||{};const W=520,H=210,L=44,B=26,n=val.length,m=Math.max(...val,1e-9),bw=(W-L-6)/n;let s=`<svg viewBox="0 0 ${W} ${H}">`;
for(let i=0;i<=4;i++){const y=10+(H-B-10)*(1-i/4);s+=`<line class="g" x1="${L}" x2="${W}" y1="${y}" y2="${y}"/><text x="${L-5}" y="${y+3}" text-anchor="end">${o.f?o.f(m*i/4):cm(m*i/4)}</text>`}
val.forEach((v,i)=>{const h=(H-B-10)*v/m,x=L+i*bw+bw*.15;s+=`<rect x="${x}" y="${H-B-h}" width="${bw*.7}" height="${Math.max(h,v>0?1:0)}" rx="3" fill="${(o.hi&&o.hi(i))||o.c||'#c0392b'}"><title>${lab[i]}: ${o.f?o.f(v):f0(v)}</title></rect>`;
if(n<=12||i%2==0)s+=`<text x="${x+bw*.35}" y="${H-9}" text-anchor="middle">${lab[i]}</text>`});return el.innerHTML=s+'</svg>'}
function line(el,lab,val){const W=520,H=210,L=44,B=26,m=Math.max(...val,1)*1.1,st=(W-L-8)/(val.length-1);let s=`<svg viewBox="0 0 ${W} ${H}">`;
for(let i=0;i<=4;i++){const y=10+(H-B-10)*(1-i/4);s+=`<line class="g" x1="${L}" x2="${W}" y1="${y}" y2="${y}"/><text x="${L-5}" y="${y+3}" text-anchor="end">${f0(m*i/4)}</text>`}
const p=val.map((v,i)=>[L+i*st,H-B-(H-B-10)*v/m]);s+=`<path d="M${p[0]} L${p.join(' L')} L${p[p.length-1][0]},${H-B} L${L},${H-B}Z" fill="#0f7b8a" opacity=".15"/><polyline fill="none" stroke="#0f7b8a" stroke-width="2.2" points="${p.join(' ')}"/>`;
lab.forEach((l,i)=>{if(i%5==0)s+=`<text x="${L+i*st}" y="${H-9}" text-anchor="middle">${l}</text>`});el.innerHTML=s+'</svg>'}
function render(){
 const ty=D.types.filter(sel),tx=ty.reduce((a,r)=>a+r[1],0),fr=ty.reduce((a,r)=>a+r[2],0),fa=ty.reduce((a,r)=>a+r[4],0),fl=ty.reduce((a,r)=>a+r[5],0);
 const H=Array.from({length:24},(_,h)=>({t:0,f:0}));D.hr.filter(sel).forEach(r=>{H[r[1]].t+=r[2];H[r[1]].f+=r[3]});
 const rate=H.map(x=>x.t?x.f/x.t:0),pk=rate.indexOf(Math.max(...rate));
 const kp=[['Transactions',f0(tx),T==='All'?'full dataset':T,'var(--navy)'],['Fraud transactions',f0(fr),'confirmed fraud','var(--red)'],['Fraud rate',pc(tx?fr/tx:0),'by count','var(--amb)'],
 ['Fraud value',cm(fa),'currency units','var(--red)'],['Avg fraud ticket',fr?cm(fa/fr):'-','per fraud txn','var(--teal)'],['Peak fraud hour',fr?String(pk).padStart(2,'0')+':00':'-',fr?pc(rate[pk],1)+' fraud rate':'no fraud','var(--vio)'],
 ['Bank rule recall',fr?pc(fl/fr):'-',f0(fl)+' of '+f0(fr)+' caught','var(--vio)']];
 $('kpis').innerHTML=kp.map(k=>`<div class="card kpi"><small>${k[0]}</small><div style="color:${k[3]}">${k[1]}</div><span>${k[2]}</span></div>`).join('');
 bars($('c1'),D.types.map(r=>r[0].replace('_',' ')),D.types.map(r=>r[2]),{hi:i=>T==='All'||D.types[i][0]===T?'#c0392b':'#cfd5e2'});
 bars($('c2'),[...Array(24).keys()],rate,{c:'#e67e22',f:v=>pc(v,v<.01?2:0),hi:i=>i<=7?'#c0392b':'#e67e22'});$('s2').textContent=(T==='All'?'All types':T)+' - red bars = night window 00:00-07:59';
 const dd=Array(31).fill(0);D.dy.filter(sel).forEach(r=>dd[r[1]-1]+=r[3]);line($('c3'),[...Array(31).keys()].map(i=>i+1),dd);
 bars($('c4'),D.bands.map(b=>b[0]),D.bands.map(b=>b[2]),{c:'#0f7b8a'});
 const nt=H.slice(0,8).reduce((a,x)=>[a[0]+x.t,a[1]+x.f],[0,0]),dt=H.slice(8).reduce((a,x)=>[a[0]+x.t,a[1]+x.f],[0,0]),nr=nt[0]?nt[1]/nt[0]:0,drt=dt[0]?dt[1]/dt[0]:0;
 $('ins').innerHTML=[`Fraud occurs <b>only in TRANSFER and CASH_OUT</b>; CASH_IN, DEBIT and PAYMENT show zero fraud.`,
 `Night window (00:00-07:59) fraud rate is <b>${pc(nr)}</b> vs ${pc(drt)} in daytime${drt?` (${(nr/drt).toFixed(0)}x)`:''} for the current selection.`,
 `The pattern <b>account fully drained</b> has ${pc(D.pats[0][2]/D.pats[0][1],1)} precision and catches ${pc(D.pats[0][2]/8213,1)} of all fraud.`,
 `The existing bank rule catches only <b>16 of 8,213</b> frauds (0.19%).`,
 `Exposure: <b>${cm(D.types.reduce((a,r)=>a+r[4],0))}</b> currency units of fraud in 31 days across ${f0(D.mule)} unique mule destination accounts.`].map(x=>`<li>${x}</li>`).join('');
 document.querySelectorAll('.chip').forEach(c=>c.classList.toggle('on',c.dataset.t===T))}
$('chips').innerHTML=['All',...D.types.map(r=>r[0])].map(t=>`<button class="chip" data-t="${t}">${t.replace('_',' ')}</button>`).join(' ');
$('chips').onclick=e=>{if(e.target.dataset.t){T=e.target.dataset.t;render()}};
const tc={Critical:'#c0392b',High:'#e67e22',Medium:'#d4ac0d',Low:'#27ae60'},fT=D.tiers.reduce((a,r)=>a+r[2],0);
$('tier').innerHTML=D.tiers.filter(r=>r[2]).map(r=>`<div style="flex:${r[2]};background:${tc[r[0]]}" title="${r[0]}: ${f0(r[2])} frauds">${r[2]/fT>.04?r[0]:''}</div>`).join('');
$('tt').innerHTML='<tr><th>Tier</th><th>Txns</th><th>Fraud</th><th>Precision</th><th>Recall</th></tr>'+D.tiers.map(r=>`<tr><td><span class="tag ${r[0]}">${r[0]}</span></td><td>${f0(r[1])}</td><td>${f0(r[2])}</td><td>${pc(r[2]/r[1])}</td><td>${pc(r[2]/fT)}</td></tr>`).join('');
const base=8213/D.tcN;
$('pt').innerHTML='<tr><th>Signal</th><th>Precision</th><th>Recall</th><th>Lift</th></tr>'+D.pats.map(p=>{const pr=p[2]/p[1],rc=p[2]/8213;return`<tr><td>${p[0]}</td><td>${pc(pr,1)}<div class="meter"><i style="width:${pr*100}%;background:var(--grn)"></i></div></td><td>${pc(rc,1)}<div class="meter"><i style="width:${rc*100}%"></i></div></td><td><b>${(pr/base).toFixed(0)}x</b></td></tr>`}).join('');
$('auc').textContent=D.auc;
$('qt').innerHTML='<tr><th>#</th><th>Hour</th><th>Type</th><th>Amount</th><th>Origin</th><th>Destination</th><th>ML score</th><th>Alert level</th><th>Fraud?</th></tr>'+D.top.map(r=>`<tr><td>${r[0]}</td><td>${String(r[1]).padStart(2,'0')}:00</td><td>${r[2]}</td><td>${f0(r[3])}</td><td>${r[4]}</td><td>${r[5]}</td><td>${r[6].toFixed(3)}</td><td><span class="tag ${r[6]>=.9?'Critical':'High'}">${r[6]>=.9?'Critical':'High'}</span></td><td>${r[7]?'<b style="color:var(--red)">YES</b>':'no'}</td></tr>`).join('');
$('rec').innerHTML=[['p1','Hold TRANSFER / CASH_OUT that empties the sender account','Step-up authentication in real time'],['p1','Replace the legacy amount flag with the scored model','Recall rises from 0.19% to above 97%'],['p1','Add risk points for zero-balance destination accounts','Combine with the drain rule, never alone'],
['p2','Tighten limits 00:00-07:59','Lower hold thresholds when staffing is lowest'],['p2','Escalate tickets of 1M or more','Manual review, cap at 10M'],['p2','Run the ML score beside the rules','Champion/challenger before go-live'],
['p3','Watch TRANSFER-then-CASH_OUT chains on new destinations','Graph / velocity monitoring'],['p3','Keep PAYMENT, DEBIT, CASH_IN low-friction','No fraud seen: avoid false declines']].map(r=>`<div class="rec"><em class="${r[0]}">${r[0].toUpperCase()}</em><div><b>${r[1]}</b><br><span style="color:var(--mute)">${r[2]}</span></div></div>`).join('');
render();
</script></body></html>'''
open(OUT, 'w').write(HTML.replace('__DATA__', json.dumps(D, separators=(',', ':'))))
print('saved', OUT, round(len(HTML) / 1024), 'KB')
