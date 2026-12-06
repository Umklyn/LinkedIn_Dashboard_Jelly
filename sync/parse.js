// Copie de la logique d'import de script.js (FIELDS → parseRows). Si le parsing change là-bas, le mettre à jour ici aussi.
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
module.exports={parseRows,toFsDemo};
function toFsDemo(demo){const out={};for(const k in demo||{})out[k]=demo[k].map(([n,v])=>({n,v}));return out;}
