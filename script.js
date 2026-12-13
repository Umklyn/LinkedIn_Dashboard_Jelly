const $=s=>document.querySelector(s);
const fmt=n=>n==null||isNaN(n)?'—':Math.round(n).toLocaleString('fr-BE').replace(/\u202f/g,'\u00a0');
const pctFmt=(n,d=1)=>n==null||isNaN(n)?'—':(n*100).toLocaleString('fr-BE',{minimumFractionDigits:d,maximumFractionDigits:d})+' %';
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
let posts=[], demoPosts=null, current=null, db=null, tab='res', isAdmin=false, calLoginOpen=false, keepStatus=false;
function toFsDemo(demo){const out={};for(const k in demo||{})out[k]=demo[k].map(([n,v])=>({n,v}));return out;}
function fromFsDemo(demo){const out={};for(const k in demo||{})out[k]=demo[k].map(x=>Array.isArray(x)?x:[x.n,x.v]);return out;}
try{tab=localStorage.getItem('li-tab')||'res';}catch(e){}
if(!['res','evo','bilan'].includes(tab))tab='res';
const all=()=>demoPosts||posts;

function isoWeek(iso){const d=new Date(iso+'T12:00:00');const t=new Date(Date.UTC(d.getFullYear(),d.getMonth(),d.getDate()));const day=t.getUTCDay()||7;t.setUTCDate(t.getUTCDate()+4-day);const y=new Date(Date.UTC(t.getUTCFullYear(),0,1));return Math.ceil(((t-y)/864e5+1)/7);}
function dateFr(iso,opt={day:'numeric',month:'long',year:'numeric'}){return new Date(iso+'T12:00:00').toLocaleDateString('fr-BE',opt);}
const rate=p=>p.impressions?p.engagements/p.impressions:0;
const EVO_DEFS=[
  {key:'impressions',name:'Impressions',color:'var(--accent-4)',type:'bar',fn:p=>p.impressions,fmtFn:fmt},
  {key:'engagement',name:'Engagement',color:'var(--hl)',type:'bar',fn:rate,fmtFn:v=>pctFmt(v)},
  {key:'views',name:'Vues du profil',color:'var(--good)',type:'line',fn:p=>p.profileViews,fmtFn:fmt},
  {key:'interactions',name:'Interactions',color:'var(--lime)',type:'line',fn:p=>p.engagements,fmtFn:fmt}
];
let evoShow={impressions:true,engagement:true,views:true,interactions:true};
try{evoShow=Object.assign(evoShow,JSON.parse(localStorage.getItem('li-evo-show')||'{}'));}catch(e){}
let evoSort={key:'date',dir:'desc'};
let evoPeriod='week';
try{const v=localStorage.getItem('li-evo-period');if(['week','month'].includes(v))evoPeriod=v;}catch(e){}
let evoTablePeriod='week';
try{const v=localStorage.getItem('li-evo-table-period');if(['week','month'].includes(v))evoTablePeriod=v;}catch(e){}
const capFirst=s=>s?s[0].toUpperCase()+s.slice(1):s;
const monthKey=iso=>iso.slice(0,7);
const monthLabel=key=>capFirst(new Date(key+'-01T12:00:00').toLocaleDateString('fr-BE',{month:'short',year:'2-digit'}));
function aggPosts(list){const sum=k=>list.reduce((a,x)=>a+x[k],0);return{impressions:sum('impressions'),reached:sum('reached'),engagements:sum('engagements'),profileViews:sum('profileViews'),followers:sum('followers'),date:list[list.length-1].date};}
function monthlyGroups(list){const map=new Map();list.forEach(x=>{const k=monthKey(x.date);if(!map.has(k))map.set(k,[]);map.get(k).push(x);});return [...map.entries()].map(([k,g])=>({key:k,label:monthLabel(k),...aggPosts(g)}));}
function sorted(){return [...all()].sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:0);}
function topicFromUrl(url){const m=/\/posts\/[^_]+_(.+?)-(?:ugcPost|activity|share)-/i.exec(url||'');return m?m[1].split('-').filter(w=>w.length>2).slice(0,4).map(w=>'#'+w).join(' '):'';}
function embedUrl(u){u=String(u||'');const src=/src=["']([^"']+)["']/.exec(u);if(src)return src[1];
  const m=/(ugcPost|activity|share)(?:[-:]|%3A)(\d{16,20})/i.exec(u);if(!m)return null;
  const t=m[1].toLowerCase()==='ugcpost'?'ugcPost':m[1].toLowerCase();return `https://www.linkedin.com/embed/feed/update/urn:li:${t}:${m[2]}`;}
function cleanUrl(u){u=String(u||'').trim();const src=/src=["']([^"']+)["']/.exec(u);return src?src[1]:u;}
function tueOf(iso){const d=new Date(iso+'T12:00:00');d.setDate(d.getDate()-((d.getDay()+5)%7));return d.toISOString().slice(0,10);}
function calDay(p){return p.calDate||tueOf(p.date);} // ligne du calendrier du post (le mardi planifié), indépendante de sa vraie date de publication
function titleOf(p){const t=(typeof cal!=='undefined'&&cal[calDay(p)]||{}).topic;return t&&t.trim()?t.trim():(demoPosts&&p.topic)?p.topic:'Post du '+dateFr(p.date,{day:'numeric',month:'long'});}
function niceMax(v){if(v<=0)return 1;const m=Math.pow(10,Math.floor(Math.log10(v)));const f=v/m;const s=f<=1?1:f<=2?2:f<=2.5?2.5:f<=5?5:10;return s*m;}

/* ---------- parse LinkedIn export ---------- */
const FIELDS=[
  ['url',/^(post url|url)/],['date',/^(post date|date)/],['time',/(publish time|heure)/],
  ['impressions',/^impressions/],['reached',/(members reached|membres (touch|attei))/],
  ['profileViews',/(profile view|profil)/],['followers',/(followers|abonn)/],
  ['engagements',/(social engagements|interactions)/],['reactions',/^r[ée]actions/],
  ['comments',/^comment/],['reposts',/(repost|republication|partage)/],['saves',/^(saves|enregistr)/],
  ['sends',/(sends|envois)/],['links',/(link engagement|lien)/]
];
const CAT={'job title':'Poste','location':'Localisation','seniority':'Séniorité','company':'Entreprise','industry':'Secteur','company size':'Taille d\'entreprise'};
function toNum(v){if(v==null||v==='')return 0;const n=parseFloat(String(v).replace(/[\s .,](?=\d{3}\b)/g,'').replace(',','.'));return isNaN(n)?0:n;}
function toPct(v){v=String(v||'').trim();if(v.startsWith('<'))return .5;return parseFloat(v.replace(',','.'))||0;}
function toIso(v){
  if(typeof v==='number'){const d=new Date(Math.round((v-25569)*864e5));return d.toISOString().slice(0,10);}
  const s=String(v).trim();let m=/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/.exec(s);
  if(m){let a=+m[1],b=+m[2],y=+m[3];if(y<100)y+=2000;let mo=a,da=b;if(a>12){da=a;mo=b;}return `${y}-${String(mo).padStart(2,'0')}-${String(da).padStart(2,'0')}`;}
  m=/^(\d{4})-(\d{2})-(\d{2})/.exec(s);if(m)return m[0];
  const d=new Date(s);return isNaN(d)?null:d.toISOString().slice(0,10);
}
function parseRows(rows){
  const raw={};const demo={};let inDemo=false;
  for(const r of rows){
    const a=String(r[0]??'').trim(),b=r[1],c=r[2];if(!a)continue;
    const al=a.toLowerCase();
    if(/demographic|démograph/.test(al)){inDemo=true;continue;}
    if(inDemo){if(/^(category|catégorie)$/.test(al))continue;const k=CAT[al]||a;(demo[k]=demo[k]||[]).push([String(b??''),toPct(c)]);continue;}
    if(b==null||String(b).trim()==='')continue;
    for(const [k,re] of FIELDS){if(raw[k]===undefined&&re.test(al)){raw[k]=b;break;}}
  }
  if(!raw.url&&!raw.date)throw new Error("format non reconnu");
  const url=String(raw.url||'');const idm=url.match(/(\d{16,20})/g);
  const date=toIso(raw.date);
  const p={id:idm?idm[idm.length-1]:(date||Date.now().toString()),url,date,time:String(raw.time||''),demographics:demo};
  for(const k of ['impressions','reached','profileViews','followers','engagements','reactions','comments','reposts','saves','sends','links'])p[k]=toNum(raw[k]);
  if(!p.engagements)p.engagements=p.reactions+p.comments+p.reposts;
  return p;
}
async function importFiles(files){
  if(!isAdmin)return;
  demoPosts=null;$('#demo').hidden=true;
  const st=$('#status');st.hidden=false;st.className='status edit-only';let ok=0;
  for(const f of files){
    try{
      const wb=XLSX.read(await f.arrayBuffer(),{type:'array'});
      const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:false,defval:null});
      const p=parseRows(rows);
      if(pendingRow)p.calDate=pendingRow;
      p.origDate=p.date;
      const old=posts.find(x=>x.id===p.id);
      if(old){p.notes=old.notes;p.next=old.next;if(old.calDate&&!p.calDate)p.calDate=old.calDate;if(old.dateManual){p.date=old.date;p.dateManual=true;}if(old.networkPct!=null){p.networkPct=old.networkPct;p.networkInPct=old.networkInPct;}}
      p.importedAt=new Date().toISOString();
      const dbErr=await save(p);ok++;current=p.id;
      if(dbErr){st.className='status edit-only err';st.textContent=`« ${f.name} » sauvegardé sur cet appareil seulement — pas synchronisé en ligne (${dbErr}).`;}
    }catch(e){st.className='status edit-only err';st.textContent=`« ${f.name} » n'a pas pu être lu (${e.message}). Utilise l'export des statistiques du post LinkedIn en .xlsx.`;}
  }
  pendingRow=null;
  if(ok){keepStatus=true;if(st.className!=='status edit-only err')st.textContent=`${ok} post${ok>1?'s':''} importé${ok>1?'s':''}.`;render();}
}
async function save(p){
  if(demoPosts)return;
  const i=posts.findIndex(x=>x.id===p.id);if(i>=0)posts[i]=p;else posts.push(p);
  try{localStorage.setItem('li-dash-cache',JSON.stringify(posts));}catch(e){}
  if(db){try{const fsData=JSON.parse(JSON.stringify({...p,demographics:toFsDemo(p.demographics)}));await db.doc('posts/'+p.id).set(fsData);}catch(e){return e.message||'erreur inconnue';}}
}



function makeDemo(){
  const base=posts[0]?.demographics||{};
  const topics=['Retour sur ma formation','Mon projet SEA','Les 3 KPI que je suis','Case study','Ce que j\'apprends en agence','Un échec que j\'assume','Ma routine de veille','3 outils que j\'utilise au quotidien','Ce qui a changé ce trimestre','Derrière les coulisses','Mon bilan de rentrée','Nouveau job'];
  const series=[[560,316,29,8,3],[536,303,24,7,2],[701,396,32,9,3],[684,386,35,10,4],[836,472,38,11,4],[809,457,36,10,4],[1019,576,53,15,5],[966,546,43,12,4],[1124,635,51,14,5],[1049,593,54,15,5],[1344,759,60,17,6],[1224,692,55,15,5],[1453,821,75,21,7],[1325,749,60,17,6],[1622,916,73,20,7],[1513,855,78,22,8],[1834,1036,83,23,8]];
  const end=new Date('2026-09-22T12:00:00');
  return series.map((s,i)=>{const d=new Date(end);d.setDate(d.getDate()-7*(series.length-1-i));const r=Math.round(s[2]*.72),c=Math.round(s[2]*.24);
    return {id:'demo'+i,date:d.toISOString().slice(0,10),time:'8:15 AM',url:'',topic:topics[i%topics.length],
      impressions:s[0],reached:s[1],engagements:s[2],reactions:r,comments:c,reposts:s[2]-r-c,saves:0,sends:0,links:0,profileViews:s[3],followers:s[4],demographics:base};});
}

function delta(cur,prev,isRate){
  if(prev==null)return '<span class="delta flat">1re semaine</span>';
  if(isRate){const d=(cur-prev)*100;const c=Math.abs(d)<.05?'flat':d>0?'up':'down';return `<span class="delta ${c}">${d>0?'▲ +':d<0?'▼ −':'= '}${Math.abs(d).toLocaleString('fr-BE',{maximumFractionDigits:1})} %</span>`;}
  if(!prev)return cur?'<span class="delta up">▲ nouveau</span>':'<span class="delta flat">=</span>';
  const d=(cur-prev)/prev;const c=Math.abs(d)<.005?'flat':d>0?'up':'down';
  return `<span class="delta ${c}">${d>0?'▲ +':d<0?'▼ −':'= '}${Math.abs(Math.round(d*100))} %</span>`;
}

function trendChart(series,labels,curIdx,titles){
  const W=1000,H=380,pl=58,pr=58,pt=24,pb=42,n=labels.length,xPad=36;
  const avail=W-pl-pr-xPad*2,maxSpacing=140;
  const spacing=n>1?Math.min(maxSpacing,avail/(n-1)):avail;
  const startX=pl+xPad+(avail-spacing*(n-1))/2;
  const x=i=>n===1?W/2:startX+spacing*i;
  const y=v=>H-pb-(H-pt-pb)*v;
  const bars=series.filter(s=>s.type==='bar'), lines=series.filter(s=>s.type!=='bar');
  const leftS=bars.find(s=>s.key!=='engagement')||bars[0], groupedS=bars.find(s=>s!==leftS);
  const lineMax=lines.length?niceMax(Math.max(...lines.flatMap(s=>s.values),0)*1.08):1;
  const norm=series.map(s=>({max:s.key==='engagement'?1:s.type==='bar'?niceMax(Math.max(...s.values,0)*1.08):lineMax}));
  series.forEach((s,i)=>{norm[i].vals=s.values.map(v=>Math.min(1,(v||0)/norm[i].max));});
  let g='';
  [0,.25,.5,.75,1].forEach(f=>{const yy=y(f);
    g+=`<line x1="${pl}" x2="${W-pr}" y1="${yy}" y2="${yy}" stroke="var(--line)" ${f?'stroke-dasharray="3 5"':''}/>`;
    if(leftS){const li=series.indexOf(leftS);g+=`<text x="${pl-10}" y="${yy+4}" text-anchor="end" font-size="12.5" fill="${leftS.color}" font-family="Montserrat,sans-serif">${leftS.fmtFn(norm[li].max*f)}</text>`;}
    if(lines.length){const rColor=lines.length>1?'var(--ink-3)':lines[0].color;g+=`<text x="${W-pr+10}" y="${yy+4}" text-anchor="start" font-size="12.5" fill="${rColor}" font-family="Montserrat,sans-serif">${lines[0].fmtFn(lineMax*f)}</text>`;}});
  if(bars.length){
    const groupW=Math.min(160,spacing*.62),gap=4;
    const bw=groupedS?(groupW-gap)/2:groupW;
    bars.forEach(s=>{
      const si=series.indexOf(s),vals=norm[si].vals;
      const offset=!groupedS?0:(s===leftS?-(bw+gap)/2:(bw+gap)/2);
      vals.forEach((v,i)=>{const cx=x(i)+offset,h=Math.max(2,(H-pt-pb)*v),cur=i===curIdx;
        g+=`<rect x="${cx-bw/2}" y="${H-pb-h}" width="${bw}" height="${h}" rx="4" fill="${s.color}"${cur?'':' fill-opacity=".55"'}/>`;
        if(s===groupedS)g+=`<text x="${cx}" y="${H-pb-h-6}" text-anchor="middle" font-size="10.5" font-weight="600" fill="${s.color}" font-family="Montserrat,sans-serif">${s.fmtFn(s.values[i])}</text>`;});
    });
  }
  lines.forEach(s=>{
    const si=series.indexOf(s),vals=norm[si].vals;
    if(n>1){const pts=vals.map((v,i)=>[x(i),y(v)]);const d=`M${pts.map(p=>p.join(',')).join(' L')}`;
      g+=`<path d="${d}" fill="none" stroke="${s.color}" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>`;}
    vals.forEach((v,i)=>{const cx=x(i),cy=y(v),cur=i===curIdx;
      g+=cur?`<circle cx="${cx}" cy="${cy}" r="8" fill="${s.color}" fill-opacity=".18"/><circle cx="${cx}" cy="${cy}" r="5" fill="${s.color}" stroke="var(--surface)" stroke-width="2"/>`
        :`<circle cx="${cx}" cy="${cy}" r="3.5" fill="var(--surface)" stroke="${s.color}" stroke-width="2"/>`;});
  });
  g+=`<line x1="${pl}" x2="${W-pr}" y1="${H-pb}" y2="${H-pb}" stroke="var(--ink-3)"/>`;
  const hw=n===1?W:spacing;
  labels.forEach((lb,i)=>{const cx=x(i);
    g+=`<text x="${cx}" y="${H-8}" text-anchor="middle" font-size="13" fill="${i===curIdx?'var(--ink)':'var(--ink-3)'}" font-weight="${i===curIdx?600:400}" font-family="Cambria,Caladea,Georgia,serif">${lb}</text>`;
    const tip=series.map(s=>`${esc(s.name)} : <b>${s.fmtFn(s.values[i])}</b>`).join('<br>');
    const ttl=titles&&titles[i]?`<b>${esc(titles[i])}</b><br>`:'';
    g+=`<rect x="${cx-hw/2}" y="0" width="${hw}" height="${H}" fill="transparent" data-tip="${ttl}${lb}<br>${tip}"/>`;});
  return `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Évolution combinée par semaine">${g}</svg>`;
}

function renderWeeks(s,p){
  $('#wsel').innerHTML=s.length?[...s].reverse().map(x=>`<option value="${x.id}" ${x.id===p?.id?'selected':''}>Semaine ${isoWeek(x.date)} · ${dateFr(x.date,{day:'numeric',month:'short'})}</option>`).join(''):'<option>Aucune semaine</option>';
  const i=s.findIndex(x=>x.id===p?.id);
  $('#prev').disabled=i<=0;$('#next').disabled=i<0||i>=s.length-1;
}

let view='dash', calMore=0, cal={};
try{cal=JSON.parse(localStorage.getItem('li-cal')||'{}')||{};}catch(e){}
function saveCal(){try{localStorage.setItem('li-cal',JSON.stringify(cal));}catch(e){}if(db){db.doc('cal/plan').set({items:cal},{merge:true}).catch(()=>{});}}
let openDraft=null, editDraft=null, pendingRow=null, calMsg='', openLink=null;
function countTxt(t){const n=[...t].length;return `<span class="${n>3000?'over':''}">${n.toLocaleString('fr-BE')} / 3 000 caractères</span> · environ les 210 premiers s'affichent avant « … voir plus »`;}
const STATUS=[['idee','Idée'],['redac','En rédaction'],['pret','Prêt'],['pub','Publié']];
function tuesdays(){
  const t=new Date();t.setHours(12,0,0,0);const d=new Date(t);d.setDate(d.getDate()-((d.getDay()+5)%7));/* last Tuesday */
  const out=[];for(let i=-4;i<=8+calMore;i++){const x=new Date(d);x.setDate(x.getDate()+7*i);out.push(x.toISOString().slice(0,10));}
  // include any planned dates outside range
  Object.keys(cal).forEach(k=>{if(!out.includes(k))out.push(k);});
  return out.sort();
}
function renderCal(){
  const authHtml=isAdmin?`<button type="button" class="btn" id="cal-logout">🔓 Déconnexion</button>`
    :calLoginOpen?`<form id="cal-login-form" style="display:flex;gap:8px;align-items:center"><input type="email" id="cal-email" placeholder="Email" autocomplete="username" required><input type="password" id="cal-pass" placeholder="Mot de passe" autocomplete="current-password" required><button type="submit" class="pbtn solid">OK</button><button type="button" id="cal-login-cancel" class="pbtn">Annuler</button></form>`
    :`<button type="button" class="btn" id="cal-login-toggle">🔒 Connexion</button>`;
  $('#head').innerHTML=`<div class="cal-h"><div><span class="eyebrow">Un post par semaine.</span><h1>Calendrier éditorial</h1><p>Un post chaque mardi · bilan le lundi suivant</p></div><div>${authHtml}</div></div>${calMsg?`<div class="demo-banner" style="margin-top:12px">${esc(calMsg)}</div>`:''}`;calMsg='';
  $('#tabs').hidden=true;
  const now=new Date();now.setHours(12,0,0,0);const today=now.toISOString().slice(0,10);
  const lastTue=tuesdays().filter(d=>d<=today).pop();
  const hasContent=d=>{const it=cal[d];return it&&(it.topic||it.draft||(it.status&&it.status!=='idee'));};
  const days=tuesdays().filter(d=>d>='2026-09-22').filter(d=>d>=today||d===lastTue||hasContent(d)||all().some(x=>calDay(x)===d));const nextD=days.find(d=>d>=today);
  let html='<div class="cal">',month='';
  days.forEach(d=>{
    const pub=all().find(x=>calDay(x)===d);
    const sd=pub?pub.date:d; // date affichée : la vraie date de publication si le post est sorti, sinon le mardi planifié
    const m=dateFr(sd,{month:'long',year:'numeric'});
    if(m!==month){html+=`<div class="cal-m">${m}</div>`;month=m;}
    const it=cal[d]||{};const wk=isoWeek(sd);
    const st=pub?'pub':(it.status||'idee');
    const topic=it.topic||'';
    const dayNum=new Date(sd+'T12:00:00').getDate();
    const wd=dateFr(sd,{weekday:'short'}).replace(/\.$/,'');
    const mo=dateFr(sd,{month:'short'}).replace(/\.$/,'');
    html+=`<div class="cal-r ${d===nextD?'next':''} ${d<today&&!pub?'past':''}" data-d="${d}">
      <div class="cal-d" data-tip="Semaine ${wk}${d===nextD?' · <b>Prochain post</b>':''}" aria-label="${dateFr(sd,{weekday:'long',day:'numeric',month:'long'})}, semaine ${wk}${d===nextD?', prochain post':''}">
        <span class="cal-num">${dayNum}</span><span class="cal-wm">${wd}<br>${mo}</span>
      </div>
      <div class="topic-row">
        ${isAdmin?`<button type="button" class="linkbtn ${it.link?'has':''}" data-link="${d}" aria-expanded="${openLink===d}" title="${it.link?'Modifier le lien LinkedIn':'Ajouter le lien LinkedIn'}" aria-label="${it.link?'Modifier le lien LinkedIn':'Ajouter le lien LinkedIn'}">${it.link?'🔗':'+'}</button>`
          :(it.link?`<a class="linkbtn has" href="${esc(it.link)}" target="_blank" rel="noopener" title="Voir le post LinkedIn" aria-label="Voir le post LinkedIn">🔗</a>`:'')}
        ${isAdmin?`<input class="topic" type="text" data-f="topic" value="${esc(topic)}" placeholder="Sujet du post" aria-label="Sujet du ${dateFr(d)}">`
          :`<span class="topic">${esc(topic)||'—'}</span>`}
      </div>
      ${isAdmin?`<select class="st st-${st}" data-f="status" aria-label="Statut" ${pub?'disabled':''}>${STATUS.map(([k,n])=>`<option value="${k}" ${st===k?'selected':''}>${n}</option>`).join('')}</select>`
        :`<span class="st st-${st}">${(STATUS.find(([k])=>k===st)||[])[1]||''}</span>`}
      ${isAdmin?`<button type="button" class="dbtn ${it.draft?'has':''}" data-draft="${d}" aria-expanded="${openDraft===d}">${it.draft?'Draft ✓':'+ Draft'}</button>`
        :(it.draft?`<button type="button" class="dbtn has" data-draft="${d}" aria-expanded="${openDraft===d}">Draft ✓</button>`:'')}
      <div class="cal-res">${pub?`<button type="button" data-open="${pub.id}">${fmt(pub.impressions)} impressions ›</button>${isAdmin?`<br><label class="upd" for="file" data-row="${d}">Mettre à jour les stats</label><br><input type="date" class="pdate" data-pdate="${pub.id}" value="${pub.date}" title="Date de publication — appliquée partout dans le bilan" aria-label="Date de publication du post">${pub.dateManual&&pub.origDate?`<button type="button" class="pdate-reset" data-pdate-reset="${pub.id}" title="Revenir à la date LinkedIn (${dateFr(pub.origDate,{day:'numeric',month:'long'})})" aria-label="Revenir à la date LinkedIn">↺</button>`:''}`:''}`:(isAdmin?`<label class="ibtn" for="file" data-row="${d}">Importer le fichier Excel</label>`:'')}</div>
    </div>`;
    if(openLink===d&&isAdmin){html+=`<div class="cal-draft" style="padding:14px 20px"><div class="link-row"><input type="text" id="link-${d}" data-linktext="${d}" value="${esc(it.link||'')}" placeholder="https://www.linkedin.com/posts/…" aria-label="Lien LinkedIn du ${dateFr(d)}"><button type="button" class="pbtn solid" data-link-save="${d}">Enregistrer</button><button type="button" class="pbtn" data-link-close="${d}">Fermer</button></div></div>`;}
    if(openDraft===d){const ed=isAdmin&&(editDraft===d||!it.draft);const pen='<svg width="15" height="15" viewBox="0 0 24 24" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16v4zM14 6l4 4" fill="none" stroke="currentColor" stroke-width="2" stroke-linejoin="round"/></svg>';
      html+=`<div class="cal-draft"><div class="dhead"><span class="muted">Draft du post du ${dateFr(d,{weekday:'long',day:'numeric',month:'long'})}</span>${ed?'':`<button type="button" class="pen" data-edit="${d}" title="Modifier le draft" aria-label="Modifier le draft">${pen}</button>`}</div>
      ${ed?`<textarea id="draft-${d}" data-dtext="${d}" aria-label="Draft" placeholder="Écris ou colle ton post ici…">${esc(it.draft||'')}</textarea>`:`<div class="dview">${esc(it.draft)}</div>`}
      <div class="dfoot"><span data-count>${countTxt(it.draft||'')}</span><span class="dbtns">${ed?`<button type="button" data-done="${d}">Terminé ✓</button>`:''}<button type="button" data-copy="${d}">Copier le texte</button></span></div></div>`;}
  });
  html+='</div><button type="button" class="more" id="calmore">Afficher 4 semaines de plus</button>';
  $('#main').innerHTML=`<div style="display:grid;gap:14px">${html}</div>`;
  const lt=$('#cal-login-toggle');if(lt)lt.addEventListener('click',()=>{calLoginOpen=true;renderCal();});
  const lcan=$('#cal-login-cancel');if(lcan)lcan.addEventListener('click',()=>{calLoginOpen=false;renderCal();});
  const lf=$('#cal-login-form');if(lf)lf.addEventListener('submit',async e=>{e.preventDefault();
    try{await firebase.auth().signInWithEmailAndPassword($('#cal-email').value,$('#cal-pass').value);calLoginOpen=false;}
    catch(err){calMsg="Connexion échouée — vérifie l'email et le mot de passe.";}
    renderCal();});
  const lo=$('#cal-logout');if(lo)lo.addEventListener('click',()=>{firebase.auth().signOut();renderCal();});
  $('#main').querySelectorAll('.cal-r [data-f]').forEach(el=>el.addEventListener('change',()=>{
    const d=el.closest('.cal-r').dataset.d;cal[d]=cal[d]||{};cal[d][el.dataset.f]=el.value;saveCal();
    if(el.dataset.f==='topic'){const pb=all().find(x=>calDay(x)===d);if(pb){pb.topic=el.value;save(pb);}}
    if(el.dataset.f==='status')el.className='st st-'+el.value;}));
  // date de publication définie à la main : s'applique partout (bilan, évolution, sélecteur) ; la ligne du calendrier ne bouge pas
  $('#main').querySelectorAll('[data-pdate]').forEach(el=>el.addEventListener('change',async()=>{
    const p=all().find(x=>x.id===el.dataset.pdate);if(!p||!el.value||el.value===p.date)return;
    p.calDate=calDay(p);if(!p.origDate)p.origDate=p.date;
    p.date=el.value;p.dateManual=p.date!==p.origDate;await save(p);render();}));
  $('#main').querySelectorAll('[data-pdate-reset]').forEach(b=>b.addEventListener('click',async()=>{
    const p=all().find(x=>x.id===b.dataset.pdateReset);if(!p||!p.origDate)return;
    p.calDate=calDay(p);p.date=p.origDate;p.dateManual=false;await save(p);render();}));
  $('#calmore').addEventListener('click',()=>{calMore+=4;renderCal();});
  $('#main').querySelectorAll('[data-link]').forEach(b=>b.addEventListener('click',()=>{openLink=openLink===b.dataset.link?null:b.dataset.link;renderCal();const t=openLink&&$('#link-'+openLink);if(t){t.focus();t.select();}}));
  const saveLink=d=>{const v=cleanUrl($('#link-'+d).value);cal[d]=cal[d]||{};cal[d].link=v;saveCal();openLink=null;renderCal();};
  const ls=$('#main').querySelector('[data-link-save]');if(ls)ls.addEventListener('click',()=>saveLink(ls.dataset.linkSave));
  const lc=$('#main').querySelector('[data-link-close]');if(lc)lc.addEventListener('click',()=>{openLink=null;renderCal();});
  const li=$('#main').querySelector('[data-linktext]');if(li)li.addEventListener('keydown',e=>{if(e.key==='Enter')saveLink(li.dataset.linktext);if(e.key==='Escape'){openLink=null;renderCal();}});
  $('#main').querySelectorAll('[data-draft]').forEach(b=>b.addEventListener('click',()=>{openDraft=openDraft===b.dataset.draft?null:b.dataset.draft;editDraft=null;renderCal();const t=openDraft&&$('#draft-'+openDraft);if(t)t.focus();}));
  const ta=$('#main').querySelector('[data-dtext]');
  if(ta){let tm;ta.addEventListener('input',()=>{const d=ta.dataset.dtext;cal[d]=cal[d]||{};cal[d].draft=ta.value;ta.closest('.cal-draft').querySelector('[data-count]').innerHTML=countTxt(ta.value);
      const btn=$('#main').querySelector(`[data-draft="${d}"]`);btn.classList.toggle('has',!!ta.value);btn.textContent=ta.value?'Draft ✓':'+ Draft';clearTimeout(tm);tm=setTimeout(saveCal,400);});
    ta.addEventListener('blur',saveCal);}
  const pe=$('#main').querySelector('[data-edit]');if(pe)pe.addEventListener('click',()=>{editDraft=pe.dataset.edit;renderCal();const t=$('#draft-'+editDraft);if(t){t.focus();t.setSelectionRange(t.value.length,t.value.length);}});
  const dn=$('#main').querySelector('[data-done]');if(dn)dn.addEventListener('click',()=>{saveCal();editDraft=null;renderCal();});
  const cp=$('#main').querySelector('[data-copy]');
  if(cp)cp.addEventListener('click',async()=>{const t=(cal[cp.dataset.copy]||{}).draft||'';try{await navigator.clipboard.writeText(t);cp.textContent='Copié ✓';}catch(e){const v=$('#main').querySelector('.dview,[data-dtext]');if(v){if(v.select)v.select();else{const r=document.createRange();r.selectNodeContents(v);const sl=getSelection();sl.removeAllRanges();sl.addRange(r);}}cp.textContent='Texte sélectionné — Ctrl+C';}setTimeout(()=>cp.textContent='Copier le texte',2000);});
}
function setView(v){view=v;$('#calbtn').setAttribute('aria-pressed',v==='cal');$('#calbtn').textContent=v==='cal'?'‹ Résultats':'Calendrier';render();}

function render(){
  if(view==='cal'){renderWeeks(sorted(),sorted().find(x=>x.id===current)||sorted().slice(-1)[0]);if(keepStatus)keepStatus=false;else $('#status').hidden=true;return renderCal();}
  const s=sorted();
  const p=s.find(x=>x.id===current)||s[s.length-1];
  renderWeeks(s,p);
  document.querySelectorAll('.tab').forEach(t=>t.setAttribute('aria-selected',t.dataset.tab===tab));
  if(!p){
    $('#head').innerHTML='';$('#tabs').hidden=true;
    $('#main').innerHTML=`<div class="empty"><img src="publicis-banner.png" alt="" class="empty-banner"><h2>Importe ton premier post</h2><p class="muted">Sur LinkedIn : ton post → Statistiques → Exporter. Puis ouvre le Calendrier et clique « Importer les stats » sur la bonne semaine.</p><p><button type="button" class="dbtn" onclick="setView('cal')">Ouvrir le calendrier</button></p>${demoPosts?'':'<p><button type="button" data-demo class="edit-only">Voir un exemple</button></p>'}</div>`;return;
  }
  $('#tabs').hidden=false;
  current=p.id;const idx=s.indexOf(p);const pr=idx>0?s[idx-1]:null;const nx=idx<s.length-1?s[idx+1]:null;
  if(tab==='deck')return renderDeck(s,p);
  $('#head').innerHTML=tab==='evo'?`<div style="display:grid;gap:4px"><span class="eyebrow">Semaine ${isoWeek(p.date)} · Bilan LinkedIn. <button type="button" class="wknav" ${pr?`data-wk="${pr.id}"`:'disabled'} title="Semaine précédente">←</button><button type="button" class="wknav" ${nx?`data-wk="${nx.id}"`:'disabled'} title="Semaine suivante">→</button></span><h1>Évolution</h1></div>`
    :tab==='bilan'?`<div style="display:grid;gap:4px"><span class="eyebrow">Bilan cumulé · Bilan LinkedIn.</span><h1>Bilan</h1></div>`
    :`<div style="display:grid;gap:4px"><span class="eyebrow">Semaine ${isoWeek(p.date)} · Bilan LinkedIn. <button type="button" class="wknav" ${pr?`data-wk="${pr.id}"`:'disabled'} title="Semaine précédente">←</button><button type="button" class="wknav" ${nx?`data-wk="${nx.id}"`:'disabled'} title="Semaine suivante">→</button></span><h1>${esc(titleOf(p))}</h1>
    <div class="meta"><span>${p.origDate&&p.origDate!==p.date?`Post du ${dateFr(p.date,{weekday:'long',day:'numeric',month:'long'})} · publié sur LinkedIn le ${dateFr(p.origDate,{day:'numeric',month:'long',year:'numeric'})}`:`Publié le ${dateFr(p.date,{weekday:'long',day:'numeric',month:'long'})}`}</span>${p.url?`<a href="${esc(p.url)}" target="_blank" rel="noopener">Voir le post ↗</a>`:''}</div></div>`;

  let html='';
  if(tab==='post'){
    html=`<div class="post-wrap">
      <div class="post-frame">${p.shot?`<img src="${p.shot}" alt="Capture du post LinkedIn">`:(isAdmin?`<label class="drop edit-only" for="shot-file"><b>Ajoute une capture d'écran du post</b><span>Fais une capture du post, puis colle-la ici avec Ctrl+V — ou clique pour choisir l'image.</span></label>`:'')+`<div class="post-empty present-only">Pas de capture pour ce post.</div>`}</div>
      <div class="post-side">
        ${p.url?`<div><a class="pbtn solid" href="${esc(cleanUrl(p.url))}" target="_blank" rel="noopener">Ouvrir le post sur LinkedIn ↗</a></div>`:''}
        ${isAdmin?`<label class="edit-only" style="display:grid;gap:6px;font-size:14px;color:var(--ink-2);font-weight:500">Titre du post (affiché en haut)<input type="text" id="n-topic" value="${esc(p.topic)}"></label>
        <label class="edit-only" style="display:grid;gap:6px;font-size:14px;color:var(--ink-2);font-weight:500">Lien du post
          <div class="link-row"><input type="text" id="n-url" value="${esc(p.url)}" placeholder="https://www.linkedin.com/posts/…"><button class="pbtn" type="button" id="url-save">Enregistrer</button></div></label>
        ${p.shot?`<div class="link-row edit-only"><label class="pbtn" for="shot-file">Remplacer la capture</label><button class="pbtn" type="button" id="shot-del">Retirer</button></div>`:''}
        <input type="file" id="shot-file" accept="image/*" hidden>`:''}
      </div></div>`;
  }
  if(tab==='res'){
    const d=p.demographics||{};
    const ipm=p.reached?p.impressions/p.reached:null;
    const n1=v=>v==null?'—':v.toLocaleString('fr-BE',{minimumFractionDigits:1,maximumFractionDigits:1});
    const plural=(n,a,b)=>`${fmt(n)} ${n>1?b:a}`;
    const aud=audChart;
    const kpi=(lead,val,label,dl)=>`<div class="kpi${lead?' lead':''}"><span class="k-l">${label}</span><span class="k-v">${val}</span>${dl||''}</div>`;
    html=`<div style="display:grid;gap:26px">
      <div class="kpis">
        ${kpi(true,fmt(p.impressions),'Impressions',delta(p.impressions,pr?.impressions))}
        ${kpi(false,pctFmt(rate(p)),'Taux d\'engagement',delta(rate(p),pr?rate(pr):null,true))}
        ${kpi(false,fmt(p.profileViews),'Vues du profil',delta(p.profileViews,pr?.profileViews))}
        ${p.networkPct!=null?kpi(false,p.networkPct+' %','Impressions hors du réseau',delta(p.networkPct/100,pr?.networkPct!=null?pr.networkPct/100:null,true)):''}
      </div>
      ${isAdmin?`<div class="edit-only" style="display:flex;gap:8px;align-items:center;font-size:14px;color:var(--ink-2)">% d'impressions hors du réseau <span class="muted">(à lire dans les stats LinkedIn)</span>
        <input type="number" min="0" max="100" step="1" id="n-netpct" value="${p.networkPct??''}" placeholder="ex: 62" style="width:80px;font:14px var(--font-body);border:1px solid var(--line);border-radius:8px;padding:7px 10px"><button class="pbtn" type="button" id="netpct-save">Enregistrer</button></div>`:''}
      <div class="grid2" style="gap:22px">
        <section class="card" style="gap:18px">
          <div><h2>Volumes</h2><span class="muted">En nombre absolu, pour comparer les volumes</span></div>
          ${volBars([['Impressions',p.impressions,'var(--accent-4)'],['Personnes touchées',p.reached,'var(--accent-3)'],['Interactions',p.engagements,'var(--lime)']])}
          <div class="muted" style="font-size:12px">${n1(ipm)} impressions / personne touchée</div>
        </section>
        ${p.engagements?(()=>{const itx=p.reactions+p.comments+p.reposts;return `<section class="card" style="gap:18px">
          <div><h2>Types d'interactions</h2><span class="muted">Réactions, commentaires, republications · ${fmt(itx)} au total</span></div>
          <div class="donut-wrap">
            ${donut([['Réactions',p.reactions,'var(--accent-4)'],['Commentaires',p.comments,'var(--accent-3)'],['Republications',p.reposts,'var(--lime)']],itx)}
            <div class="legend">
              ${[['Réactions',p.reactions,'var(--accent-4)'],['Commentaires',p.comments,'var(--accent-3)'],['Republications',p.reposts,'var(--lime)']].map(([n,v,c])=>`<div class="lg"><i style="background:${c}"></i><span>${n} · ${v?Math.round(v/itx*100):0}&nbsp;%</span><b>${fmt(v)}</b></div>`).join('')}
            </div>
          </div>`;})():''}
      </div>
      ${Object.keys(d).length?`<div style="display:grid;gap:18px">
        <div><h2>Qui a vu le post</h2><span class="muted">Top 5 par catégorie · en % des personnes qui ont vu le post</span></div>
        <div class="grid2">${aud('Localisation',d['Localisation'],frLoc)}${aud('Niveau hiérarchique',d['Séniorité'],frSen)}${aud('Secteur',d['Secteur'],frInd)}${aud('Entreprises touchées',mergeCompanies(d['Entreprise']),n=>n)}${aud('Intitulé de poste',d['Poste'],n=>n)}</div>
      </div>`:''}
      <div class="source"><span>Source : LinkedIn Analytics · export${p.importedAt?' importé le '+dateFr(p.importedAt.slice(0,10),{day:'numeric',month:'numeric',year:'numeric'}):''}</span><span>S${isoWeek(p.date)}</span></div>
    </div>`;
  }
  if(tab==='bilan'){
    const tot=s.reduce((a,x)=>({impressions:a.impressions+x.impressions,reached:a.reached+x.reached,engagements:a.engagements+x.engagements,profileViews:a.profileViews+x.profileViews,followers:a.followers+x.followers,reactions:a.reactions+x.reactions,comments:a.comments+x.comments,reposts:a.reposts+x.reposts}),{impressions:0,reached:0,engagements:0,profileViews:0,followers:0,reactions:0,comments:0,reposts:0});
    const ipm=tot.reached?tot.impressions/tot.reached:null;
    const netW=s.filter(x=>x.networkPct!=null);
    const netWeight=netW.reduce((a,x)=>a+x.impressions,0);
    const netPct=netWeight?Math.round(netW.reduce((a,x)=>a+x.networkPct*x.impressions,0)/netWeight):null;
    const n1=v=>v==null?'—':v.toLocaleString('fr-BE',{minimumFractionDigits:1,maximumFractionDigits:1});
    const kpi=(lead,val,label)=>`<div class="kpi${lead?' lead':''}"><span class="k-l">${label}</span><span class="k-v">${val}</span></div>`;
    const d=(()=>{
      const keys=['Localisation','Séniorité','Secteur','Entreprise','Poste'];
      const out={};
      keys.forEach(k=>{
        const counts={};
        s.forEach(p=>{((p.demographics||{})[k]||[]).forEach(([n,v])=>{const key=k==='Entreprise'?(COMPANY_MERGE[n]||n):n;counts[key]=(counts[key]||0)+(v/100)*(p.reached||0);});});
        const arr=Object.entries(counts).map(([n,c])=>[n,tot.reached?Math.round(c/tot.reached*1000)/10:0]).sort((a,b)=>b[1]-a[1]);
        if(arr.length)out[k]=arr;
      });
      return out;
    })();
    const aud=audChart;
    html=`<div style="display:grid;gap:26px">
      <div class="kpis">
        ${kpi(true,fmt(tot.impressions),'Impressions totales')}
        ${kpi(false,pctFmt(rate(tot)),'Taux d\'engagement moyen')}
        ${kpi(false,fmt(tot.profileViews),'Vues du profil totales')}
        ${kpi(false,'+'+fmt(DK_FOL_END-DK_FOL_START),`Abonnés gagnés (${fmt(DK_FOL_START)} → ${fmt(DK_FOL_END)})`)}
        ${netPct!=null?kpi(false,netPct+' %','Impressions hors du réseau'):''}
      </div>
      ${evoChartCard(s,p)}
      <div class="grid2" style="gap:22px">
        <section class="card" style="gap:18px">
          <div><h2>Volumes</h2><span class="muted">Cumulés depuis le début · ${s.length} semaine${s.length>1?'s':''}</span></div>
          ${volBars([['Impressions',tot.impressions,'var(--accent-4)'],['Personnes touchées',tot.reached,'var(--accent-3)'],['Interactions',tot.engagements,'var(--lime)']])}
          <div class="muted" style="font-size:12px">${n1(ipm)} impressions / personne touchée</div>
        </section>
        ${tot.engagements?(()=>{const itx=tot.reactions+tot.comments+tot.reposts;return `<section class="card" style="gap:18px">
          <div><h2>Types d'interactions</h2><span class="muted">Réactions, commentaires, republications · ${fmt(itx)} au total</span></div>
          <div class="donut-wrap">
            ${donut([['Réactions',tot.reactions,'var(--accent-4)'],['Commentaires',tot.comments,'var(--accent-3)'],['Republications',tot.reposts,'var(--lime)']],itx)}
            <div class="legend">
              ${[['Réactions',tot.reactions,'var(--accent-4)'],['Commentaires',tot.comments,'var(--accent-3)'],['Republications',tot.reposts,'var(--lime)']].map(([n,v,c])=>`<div class="lg"><i style="background:${c}"></i><span>${n} · ${v?Math.round(v/itx*100):0}&nbsp;%</span><b>${fmt(v)}</b></div>`).join('')}
            </div>
          </div>`;})():''}
      </div>
      ${evoTableCard(s,p,true)}
      ${Object.keys(d).length?`<div style="display:grid;gap:18px">
        <div><h2>Qui a vu le post</h2><span class="muted">Top 5 par catégorie · cumulé depuis le début, en % des personnes touchées</span></div>
        <div class="grid2">${aud('Localisation',d['Localisation'],frLoc)}${aud('Niveau hiérarchique',d['Séniorité'],frSen)}${aud('Secteur',d['Secteur'],frInd)}${aud('Entreprises touchées',d['Entreprise'],n=>n)}${aud('Intitulé de poste',d['Poste'],n=>n)}</div>
      </div>`:''}
      <div class="source"><span>Source : LinkedIn Analytics · cumul de ${s.length} semaine${s.length>1?'s':''}</span></div>
    </div>`;
  }
  if(tab==='evo'){
    html=`<div style="display:grid;gap:18px">${evoChartCard(s,p)}${evoTableCard(s,p)}</div>`;
  }
  $('#main').innerHTML=html;
  if(tab==='post'){$('#shot-file').addEventListener('change',e=>{if(e.target.files[0])setShot(e.target.files[0]);});const dl=$('#shot-del');if(dl)dl.addEventListener('click',async()=>{const q=all().find(x=>x.id===current);delete q.shot;await save(q);render();});}
  if(tab==='post'&&$('#url-save')){const sv=async()=>{const q=all().find(x=>x.id===current);const v=cleanUrl($('#n-url').value);if(v===q.url)return;q.url=v;await save(q);render();};$('#url-save').addEventListener('click',sv);$('#n-url').addEventListener('keydown',e=>{if(e.key==='Enter')sv();});}
  if($('#netpct-save')){const sv=async()=>{const q=all().find(x=>x.id===current);const raw=$('#n-netpct').value;const v=raw===''?null:Math.max(0,Math.min(100,Math.round(+raw)));if(v===q.networkPct)return;q.networkPct=v;await save(q);render();};$('#netpct-save').addEventListener('click',sv);$('#n-netpct').addEventListener('keydown',e=>{if(e.key==='Enter')sv();});}
  const nt=$('#n-topic');if(nt)nt.addEventListener('change',async()=>{const q=all().find(x=>x.id===current);q.topic=nt.value;await save(q);render();});
}
const LOC={'Brussels Metropolitan Area':'région bruxelloise','Greater Paris Metropolitan Region':'région parisienne','Antwerp Metropolitan Area':'région d\'Anvers','Namur Metropolitan Area':'région de Namur','Liege Metropolitan Area':'région de Liège','Ghent Metropolitan Area':'région de Gand','Louvain Metropolitan Area':'région de Louvain','Amsterdam Area':'région d\'Amsterdam','London Area, United Kingdom':'région de Londres'};
const frLoc=n=>LOC[n]||n;
const IND={'Advertising Services':'Publicité','Law Practice':'Cabinets d\'avocats','Public Relations and Communications Services':'Relations publiques & com','Financial Services':'Services financiers','Marketing Services':'Marketing','IT Services and IT Consulting':'Services IT','Business Consulting and Services':'Conseil aux entreprises','Legal Services':'Services juridiques','Staffing and Recruiting':'Recrutement','Human Resources Services':'Ressources humaines','Software Development':'Développement logiciel','Higher Education':'Enseignement supérieur','Government Administration':'Administration publique','Banking':'Banque','Insurance':'Assurance'};
const frInd=n=>IND[n]||n;
function volBars(items){const max=Math.max(...items.map(x=>x[1]),1);
  return `<div class="hb">${items.map(([n,v,c])=>`<div class="hb-row"><span class="hb-n">${esc(n)}</span><div class="hb-t"><div class="hb-f" style="width:${Math.max(3,v/max*100)}%;background:${c}"></div></div><span class="hb-v">${fmt(v)}</span></div>`).join('')}</div>`;}
function donut(items,total,centerVal,centerLabel,hideCenter,ariaLabel,noGap){const R=62,SW=22,C=2*Math.PI*R;let off=0,g='';const nz=items.filter(x=>x[1]>0);
  nz.forEach(([n,v,c])=>{const len=Math.max(0,C*v/total-(noGap||nz.length<=1?0:3));g+=`<circle cx="80" cy="80" r="${R}" fill="none" stroke="${c}" stroke-width="${SW}" stroke-dasharray="${len} ${C-len}" stroke-dashoffset="${-off}" transform="rotate(-90 80 80)" data-tip="${n} · <b>${v}</b>"/>`;off+=C*v/total;});
  return `<svg viewBox="0 0 160 160" role="img" aria-label="${ariaLabel||'Répartition des interactions'}"><circle cx="80" cy="80" r="${R}" fill="none" stroke="var(--surface-2)" stroke-width="${SW}"/>${g}${hideCenter?'':`<text x="80" y="84" text-anchor="middle" font-size="34" font-weight="700" fill="var(--ink)" font-family="Cambria,Caladea,Georgia,serif">${fmt(centerVal??total)}</text><text x="80" y="104" text-anchor="middle" font-size="11" fill="var(--ink-3)" font-family="Cambria,Caladea,Georgia,serif">${centerLabel??'au total'}</text>`}</svg>`;}
const AUD_COL=['var(--accent-4)','var(--accent-3)','var(--lime)','var(--pink)','var(--accent)'];
function audChart(t,list,tr){
  if(!list||!list.length)return '';
  const top=list.slice(0,5).map(([n,v],i)=>[tr(n),v,AUD_COL[i]]);
  const topTotal=top.reduce((a,x)=>a+x[1],0)||1;
  const scaled=top.map(([n,v,c])=>[n,Math.round(v/topTotal*1000)/10,c]);
  return `<section class="card" style="gap:16px"><div><h2>${t}</h2><span class="muted">Répartition du top 5 affiché</span></div><div class="donut-wrap">${donut(scaled,100,null,null,true,'Répartition — '+t,true)}<div class="legend">${scaled.map(([n,v,c])=>`<div class="lg"><i style="background:${c}"></i><span>${esc(n)}</span><b>${v}&nbsp;%</b></div>`).join('')}</div></div></section>`;
}
const SEN={Senior:'Senior',Entry:'Junior',Manager:'Manager',Director:'Direction',Owner:'Fondateur',CXO:'Direction (CXO)',Training:'Stagiaire',VP:'VP',Partner:'Associé',Unpaid:'Bénévole'};
const frSen=n=>SEN[n]||n;
const COMPANY_MERGE={'Publicis Groupe Belgium':'Publicis Groupe'};
function mergeCompanies(list){
  if(!list)return list;
  const map=new Map();
  list.forEach(([n,v])=>{const key=COMPANY_MERGE[n]||n;map.set(key,(map.get(key)||0)+v);});
  return [...map.entries()].map(([n,v])=>[n,Math.round(v*10)/10]).sort((a,b)=>b[1]-a[1]);
}

function evoSeries(s,p){
  let win,labels,curIdx,titles=null;
  const sortVal=r=>evoSort.key==='date'?r.date:evoSort.key==='rate'?rate(r):r[evoSort.key];
  if(evoPeriod==='month'){
    const groups=monthlyGroups(s);
    const curKey=monthKey(p.date);
    win=groups.slice(Math.max(0,groups.length-8));
    if(evoSort.key!=='date')win=[...win].sort((a,b)=>{const av=sortVal(a),bv=sortVal(b);if(av<bv)return evoSort.dir==='asc'?-1:1;if(av>bv)return evoSort.dir==='asc'?1:-1;return 0;});
    labels=win.map(g=>g.label);curIdx=win.findIndex(g=>g.key===curKey);
  }else{
    win=s.slice(Math.max(0,s.length-8));
    if(evoSort.key!=='date')win=[...win].sort((a,b)=>{const av=sortVal(a),bv=sortVal(b);if(av<bv)return evoSort.dir==='asc'?-1:1;if(av>bv)return evoSort.dir==='asc'?1:-1;return 0;});
    labels=win.map(x=>'S'+isoWeek(x.date));curIdx=win.findIndex(x=>x.id===p.id);
    titles=win.map(x=>titleOf(x));
  }
  const active=EVO_DEFS.filter(d=>evoShow[d.key]);
  const series=active.map(d=>({key:d.key,name:d.name,color:d.color,type:d.type,values:win.map(d.fn),fmtFn:d.fmtFn}));
  return {labels,curIdx,titles,series};
}
function evoChartCard(s,p){
  const {labels,curIdx,titles,series}=evoSeries(s,p);
  return `<div class="card chart">
    <div class="card-h"><button type="button" class="period-toggle" data-evo-period="${evoPeriod==='week'?'month':'week'}">${evoPeriod==='week'?'Hebdomadaire':'Mensuel'}</button><div class="seg">${EVO_DEFS.map(d=>`<button type="button" data-evo="${d.key}" aria-pressed="${!!evoShow[d.key]}"><i style="display:inline-block;width:8px;height:8px;border-radius:50%;background:${d.color};margin-right:6px;vertical-align:middle"></i>${d.name}</button>`).join('')}</div></div>
    ${series.length?trendChart(series,labels,curIdx,titles):`<div class="hint">Choisis au moins un élément à afficher.</div>`}
    ${s.length<4?`<div class="hint">L'évolution apparaît dès la 2e semaine, et la vue mensuelle est plus parlante avec quelques semaines de recul.${demoPosts?'':'<button type="button" data-demo class="edit-only">Voir un exemple</button>'}</div>`:''}
  </div>`;
}
function evoTableCard(s,p,noCur){
  let tColLabel,tRows;
  if(evoTablePeriod==='month'){
    const groups=monthlyGroups(s);const curKey=monthKey(p.date);
    tColLabel='Mois';tRows=[...groups].reverse().map(g=>({label:g.label,cur:!noCur&&g.key===curKey,data:g,delId:null}));
  }else{
    tColLabel='Post';tRows=[...s].reverse().map(x=>({label:titleOf(x),cur:!noCur&&x.id===p.id,data:x,delId:x.id}));
  }
  const sortVal=r=>evoSort.key==='date'?r.data.date:evoSort.key==='rate'?rate(r.data):r.data[evoSort.key];
  const sorted=[...tRows].sort((a,b)=>{const av=sortVal(a),bv=sortVal(b);if(av<bv)return evoSort.dir==='asc'?-1:1;if(av>bv)return evoSort.dir==='asc'?1:-1;return 0;});
  const cols=[['date',tColLabel],['impressions','Impressions'],['reached','Touchées'],['engagements','Interactions'],['rate','Engagement'],['profileViews','Vues profil']];
  const arrow=k=>evoSort.key===k?(evoSort.dir==='asc'?' ▲':' ▼'):'';
  const sum=k=>s.reduce((a,x)=>a+x[k],0);
  const avgRate=s.length?s.reduce((a,x)=>a+rate(x),0)/s.length:0;
  const totalRow=`<tr class="tw-total"><td data-tip="Total">Total</td><td data-tip="Somme">${fmt(sum('impressions'))}</td><td data-tip="Somme">${fmt(sum('reached'))}</td><td data-tip="Somme">${fmt(sum('engagements'))}</td><td data-tip="Moyenne">${pctFmt(avgRate)}</td><td data-tip="Somme">${fmt(sum('profileViews'))}</td><td class="edit-only"></td></tr>`;
  return `<div class="card" style="gap:18px"><div class="card-h"><button type="button" class="period-toggle" data-evo-table-period="${evoTablePeriod==='week'?'month':'week'}">${evoTablePeriod==='week'?'Hebdomadaire':'Mensuel'}</button></div><div class="tw"><table>
  <thead><tr>${cols.map(([k,lb])=>`<th data-sort-col="${k}" style="cursor:pointer;user-select:none">${lb}${arrow(k)}</th>`).join('')}<th class="edit-only"></th></tr></thead>
  <tbody>${totalRow}${sorted.map(r=>`<tr ${r.delId?`data-id="${r.delId}"`:''} class="${r.cur?'cur':''}"${r.delId?'':' style="cursor:default"'}><td>${r.label}</td><td>${fmt(r.data.impressions)}</td><td>${fmt(r.data.reached)}</td><td>${fmt(r.data.engagements)}</td><td>${pctFmt(rate(r.data))}</td><td>${fmt(r.data.profileViews)}</td><td class="edit-only">${r.delId&&!demoPosts&&isAdmin?`<button class="del" type="button" data-del="${r.delId}">Supprimer</button>`:''}</td></tr>`).join('')}</tbody>
  </table></div></div>`;
}

/* events */
function go(id){current=id;if(view==='cal'){setView('dash');}else render();}
$('#wsel').addEventListener('change',e=>{const id=e.target.value;view='dash';setView('dash');go(id);});
document.addEventListener('click',e=>{const r=e.target.closest('[data-row]');pendingRow=r?r.dataset.row:pendingRow;},true);
$('#home').addEventListener('click',()=>{tab='bilan';setView('dash');window.scrollTo({top:0});});
$('#calbtn').addEventListener('click',()=>setView(view==='cal'?'dash':'cal'));
document.addEventListener('click',e=>{const o=e.target.closest('[data-open]');if(o){tab='res';current=o.dataset.open;setView('dash');}});
document.addEventListener('click',e=>{const w=e.target.closest('[data-wk]');if(w)go(w.dataset.wk);});
$('#prev').addEventListener('click',()=>{const s=sorted();const i=s.findIndex(x=>x.id===current);if(i>0)go(s[i-1].id);});
$('#next').addEventListener('click',()=>{const s=sorted();const i=s.findIndex(x=>x.id===current);if(i<s.length-1)go(s[i+1].id);});
$('#tabs').addEventListener('click',e=>{const t=e.target.closest('[data-tab]');if(t){tab=t.dataset.tab;try{localStorage.setItem('li-tab',tab);}catch(_){}render();}});
$('#file').addEventListener('change',e=>{if(e.target.files.length)importFiles([...e.target.files]);e.target.value='';});
document.addEventListener('dragover',e=>e.preventDefault());
document.addEventListener('drop',e=>{e.preventDefault();const f=[...e.dataTransfer.files];const img=f.find(x=>x.type.startsWith('image/'));if(img){setShot(img);return;}if(f.length){pendingRow=null;importFiles(f);}});
document.addEventListener('paste',e=>{if(tab!=='post'||/INPUT|TEXTAREA/.test(document.activeElement?.tagName||''))return;const it=[...(e.clipboardData?.items||[])].find(i=>i.type.startsWith('image/'));if(it){e.preventDefault();setShot(it.getAsFile());}});
function setShot(file){
  if(!isAdmin)return;
  const q=all().find(x=>x.id===current);if(!q)return;
  const img=new Image();const url=URL.createObjectURL(file);
  img.onload=async()=>{const k=Math.min(1,1000/img.width);const c=document.createElement('canvas');c.width=Math.round(img.width*k);c.height=Math.round(img.height*k);
    const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);g.drawImage(img,0,0,c.width,c.height);URL.revokeObjectURL(url);
    q.shot=c.toDataURL('image/jpeg',.85);await save(q);
    try{localStorage.setItem('li-dash-cache',JSON.stringify(posts));}catch(err){const st=$('#status');st.hidden=false;st.className='status edit-only err';st.textContent="Mémoire du navigateur pleine : retire d'anciennes captures.";}
    tab='post';render();};
  img.src=url;
}
$('#demo-off').addEventListener('click',()=>{demoPosts=null;$('#demo').hidden=true;current=null;render();});
document.addEventListener('click',async e=>{
  if(e.target.closest('[data-demo]')){demoPosts=makeDemo();$('#demo').hidden=false;current=null;tab='evo';try{localStorage.setItem('li-tab',tab);}catch(_){}render();return;}
  const ev=e.target.closest('[data-evo]');if(ev){evoShow[ev.dataset.evo]=!evoShow[ev.dataset.evo];try{localStorage.setItem('li-evo-show',JSON.stringify(evoShow));}catch(_){}render();return;}
  const ep=e.target.closest('[data-evo-period]');if(ep){evoPeriod=ep.dataset.evoPeriod;try{localStorage.setItem('li-evo-period',evoPeriod);}catch(_){}render();return;}
  const etp=e.target.closest('[data-evo-table-period]');if(etp){evoTablePeriod=etp.dataset.evoTablePeriod;try{localStorage.setItem('li-evo-table-period',evoTablePeriod);}catch(_){}render();return;}
  const sc=e.target.closest('[data-sort-col]');if(sc){const k=sc.dataset.sortCol;evoSort=evoSort.key===k?{key:k,dir:evoSort.dir==='asc'?'desc':'asc'}:{key:k,dir:'desc'};render();return;}
  const d=e.target.closest('[data-del]');
  if(d){e.stopPropagation();
    if(d.dataset.confirm){const id=d.dataset.del;posts=posts.filter(x=>x.id!==id);try{localStorage.setItem('li-dash-cache',JSON.stringify(posts));}catch(_){}if(db){try{await db.doc('posts/'+id).delete();}catch(_){}}if(current===id)current=null;render();}
    else{d.dataset.confirm=1;d.textContent='Confirmer ?';}return;}
  const tr=e.target.closest('tr[data-id]');if(tr){tab='res';go(tr.dataset.id);}
});
$('#present').addEventListener('click',()=>{
  const on=document.body.classList.toggle('present');$('#present').textContent=on?'Quitter':'Présenter';
  try{if(on&&document.documentElement.requestFullscreen)document.documentElement.requestFullscreen().catch(()=>{});else if(!on&&document.fullscreenElement)document.exitFullscreen().catch(()=>{});}catch(_){}
});
document.addEventListener('fullscreenchange',()=>{if(!document.fullscreenElement&&document.body.classList.contains('present')){document.body.classList.remove('present');$('#present').textContent='Présenter';}});
function updateLoginBtn(){$('#loginbtn').textContent=isAdmin?'🔓 Déconnexion':'🔒 Connexion';}
$('#loginbtn').addEventListener('click',()=>{
  if(isAdmin){firebase.auth().signOut();return;}
  $('#login-form').hidden=!$('#login-form').hidden;
  if(!$('#login-form').hidden)$('#login-email').focus();
});
$('#login-cancel').addEventListener('click',()=>{$('#login-form').hidden=true;$('#login-err').hidden=true;});
$('#login-form').addEventListener('submit',async e=>{
  e.preventDefault();
  try{await firebase.auth().signInWithEmailAndPassword($('#login-email').value,$('#login-pass').value);$('#login-form').hidden=true;$('#login-err').hidden=true;$('#login-form').reset();}
  catch(err){$('#login-err').hidden=false;$('#login-err').textContent="Email ou mot de passe incorrect.";}
});
const tip=$('#tip');
document.addEventListener('mousemove',e=>{const t=e.target.closest&&e.target.closest('[data-tip]');if(!t){tip.hidden=true;return;}tip.innerHTML=t.dataset.tip;tip.hidden=false;tip.style.left=Math.max(8,Math.min(e.clientX+12,innerWidth-tip.offsetWidth-8))+'px';tip.style.top=(e.clientY-tip.offsetHeight-12)+'px';});

try{const c=JSON.parse(localStorage.getItem('li-dash-cache')||'[]');if(Array.isArray(c))posts=c;}catch(e){}
render();
try{firebase.auth().onAuthStateChanged(u=>{isAdmin=!!u;updateLoginBtn();render();});}catch(e){}
(async()=>{
  try{db=await window.claude?.use?.('db');}catch(e){db=null;}
  if(!db){try{db=firebase.firestore();}catch(e){db=null;}}
  if(!db)return;
  try{
    const psnap=await db.collection('posts').get();
    if(psnap.empty&&posts.length)await Promise.all(posts.map(p=>db.doc('posts/'+p.id).set({...p,demographics:toFsDemo(p.demographics)}).catch(()=>{})));
  }catch(e){}
  try{
    const cdoc=await db.doc('cal/plan').get();
    const cdata=cdoc.exists&&cdoc.data();
    if((!cdata||!cdata.items||!Object.keys(cdata.items).length)&&Object.keys(cal).length)await db.doc('cal/plan').set({items:cal}).catch(()=>{});
  }catch(e){}
  db.doc('cal/plan').onSnapshot(sn=>{const d=sn.data&&sn.data();
    let deckChanged=false;
    if(d&&d.deck&&JSON.stringify(d.deck)!==JSON.stringify(deckNotes)){deckNotes=d.deck;try{localStorage.setItem('li-deck',JSON.stringify(deckNotes));}catch(_){}deckChanged=true;}
    if(d&&d.deckImgs&&JSON.stringify(d.deckImgs)!==JSON.stringify(deckImgs)){deckImgs=d.deckImgs;try{localStorage.setItem('li-deck-imgs',JSON.stringify(deckImgs));}catch(_){}deckChanged=true;}
    if(d&&d.deckSnap&&JSON.stringify(d.deckSnap)!==JSON.stringify(deckSnap)){deckSnap=d.deckSnap;try{localStorage.setItem('li-deck-snap',JSON.stringify(deckSnap));}catch(_){}deckChanged=true;}
    if(d&&d.deckLayout!==undefined&&JSON.stringify(d.deckLayout)!==JSON.stringify(deckLayout)){deckLayout=d.deckLayout||{};try{localStorage.setItem('li-deck-layout',JSON.stringify(deckLayout));}catch(_){}deckChanged=true;}
    if(d&&d.network&&JSON.stringify(d.network)!==JSON.stringify(liNetwork)){liNetwork=d.network;try{localStorage.setItem('li-network',JSON.stringify(liNetwork));}catch(_){}deckChanged=true;}
    // la base en ligne fait foi : si la photo a été supprimée là-bas, on la retire aussi ici
    else if(d&&!d.deckSnap&&deckSnap&&!sn.metadata.hasPendingWrites&&!sn.metadata.fromCache){deckSnap=null;try{localStorage.removeItem('li-deck-snap');}catch(_){}deckChanged=true;}
    if(deckChanged&&tab==='deck'&&view!=='cal'&&!/TEXTAREA/.test(document.activeElement?.tagName||''))render();
   if(d&&d.items){cal=d.items;try{localStorage.setItem('li-cal',JSON.stringify(cal));}catch(_){}if(view==='cal'&&!/INPUT|SELECT/.test(document.activeElement?.tagName||''))renderCal();}},()=>{});
  db.collection('posts').onSnapshot(snap=>{
    posts=snap.docs.map(d=>d.data()).filter(Boolean).map(d=>JSON.parse(JSON.stringify(d))).map(d=>({...d,demographics:fromFsDemo(d.demographics)}));
    const f=document.activeElement&&/n-/.test(document.activeElement.id||'');
    if(!f&&!demoPosts)render();
  },()=>{});
})();
