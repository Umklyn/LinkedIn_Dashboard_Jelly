/* Onglet « Présentation » : 7-8 diapos (même trame que l'exemple de l'ancienne stagiaire), textes éditables,
   aperçu dans la page, export PowerPoint (.pptx) et PDF.
   Une seule description des diapos (deckSpecs) → deux rendus : HTML (aperçu + PDF) et PptxGenJS (.pptx).
   Utilise les helpers de script.js (fmt, pctFmt, rate, titleOf, sorted, monthlyGroups, frLoc…), appelés à l'exécution. */

let deckNotes={},deckImgs=[];
try{deckNotes=JSON.parse(localStorage.getItem('li-deck')||'{}')||{};}catch(e){}
try{deckImgs=JSON.parse(localStorage.getItem('li-deck-imgs')||'[]')||[];}catch(e){}
// update() remplace le champ en entier ; set+merge garderait les clés supprimées (ex. texte remis à la valeur proposée)
function dkWrite(field,val){if(!db)return;const r=db.doc('cal/plan');r.update({[field]:val}).catch(()=>r.set({[field]:val},{merge:true}).catch(()=>{}));}
function saveDeck(){try{localStorage.setItem('li-deck',JSON.stringify(deckNotes));}catch(e){}dkWrite('deck',deckNotes);}
// Mise en page : {idDiapo:{idBloc:{dx,dy,hide}}} (déplacements en pouces, blocs retirés)
let deckLayout={},dkEditId=null;
try{deckLayout=JSON.parse(localStorage.getItem('li-deck-layout')||'{}')||{};}catch(e){}
function saveLayout(){try{localStorage.setItem('li-deck-layout',JSON.stringify(deckLayout));}catch(e){}dkWrite('deckLayout',deckLayout);}
// Mode validation : les modifications de texte restent des brouillons tant qu'elles ne sont pas validées
let deckDraft={},dkPreview=false,deckValidate=true;
try{const v=localStorage.getItem('li-deck-validate');if(v!==null)deckValidate=v==='1';}catch(e){}
const dkPending=()=>Object.keys(deckDraft).length;
addEventListener('beforeunload',e=>{if(dkPending()){e.preventDefault();e.returnValue='';}});
// Taille du réseau : {followers, connections, at}, relevée sur le profil LinkedIn (cal/plan.network)
let liNetwork=null;
try{liNetwork=JSON.parse(localStorage.getItem('li-network')||'null');}catch(e){}
// Les chiffres de la présentation sont une photo du bilan, mise à jour seulement via le bouton « Mettre à jour les stats ».
let deckSnap=null;
try{deckSnap=JSON.parse(localStorage.getItem('li-deck-snap')||'null');}catch(e){}
function saveDeckSnap(){try{localStorage.setItem('li-deck-snap',JSON.stringify(deckSnap));}catch(e){}dkWrite('deckSnap',deckSnap);}
const DK_SNAP_FIELDS=['id','date','origDate','calDate','url','impressions','reached','engagements','reactions','comments','reposts','profileViews','followers','networkPct','networkInPct'];
function deckTakeSnap(){
  deckSnap=JSON.parse(JSON.stringify({at:new Date().toISOString(),network:liNetwork||null,posts:sorted().map(p=>{const o={};DK_SNAP_FIELDS.forEach(k=>{if(p[k]!==undefined&&p[k]!==null)o[k]=p[k];});o.title=titleOf(p);o.demographics=toFsDemo(p.demographics);return o;})}));
  saveDeckSnap();
}
function deckPosts(){
  if(!(deckSnap&&deckSnap.posts&&deckSnap.posts.length))return sorted();
  return deckSnap.posts.map(p=>({...p,snapTitle:p.title,demographics:fromFsDemo(p.demographics)})).sort((a,b)=>a.date<b.date?-1:a.date>b.date?1:0);
}
const dkSigRow=(p,t)=>[p.id,p.date,p.impressions,p.reached,p.engagements,p.reactions,p.comments,p.reposts,p.profileViews,p.followers,p.networkPct??null,t];
function deckStale(){return JSON.stringify(sorted().map(p=>dkSigRow(p,titleOf(p))))!==JSON.stringify(((deckSnap&&deckSnap.posts)||[]).map(p=>dkSigRow(p,p.title)))||JSON.stringify([liNetwork&&liNetwork.followers,liNetwork&&liNetwork.profileViews].map(v=>v||null))!==JSON.stringify([deckSnap&&deckSnap.network&&deckSnap.network.followers,deckSnap&&deckSnap.network&&deckSnap.network.profileViews].map(v=>v||null));}
function saveDeckImgs(){try{localStorage.setItem('li-deck-imgs',JSON.stringify(deckImgs));}catch(e){}dkWrite('deckImgs',deckImgs);}

const DKC={brand:'5C0530',orange:'FF3D00',peri:'7280F0',lime:'B9E27A',pink:'F9C0E6',bg:'FDFAE8',surf:'FFFEF6',surf2:'F3EED6',line:'E9E2C6',ink2:'6B5360',ink3:'9A8A90',good:'2E7D4F',bad:'D23A0E',periSoft:'E3E6FC',limeDark:'7BAF3A',white:'FFFFFF'};
const DK_HEAD='Cambria',DK_BODY='Montserrat';
const DK_FH="Cambria,Caladea,Georgia,serif",DK_FB="Montserrat,'Segoe UI',Arial,sans-serif";
const DK_PAL=[DKC.orange,DKC.peri,DKC.lime,DKC.pink,DKC.brand];
const DK_W=13.333,DK_H=7.5,PX=96;
const dkTrunc=(t,n)=>{t=String(t||'');return t.length>n?t.slice(0,n-1)+'…':t;};
const dkShort=iso=>dateFr(iso,{day:'numeric',month:'short'});
// lettres « gras mathématique » de LinkedIn (𝗕𝗿𝗲𝗮𝗸𝗶𝗻𝗴) → lettres normales, lisibles dans toutes les polices
const dkNorm=s=>Array.from(String(s||'')).map(ch=>{const c=ch.codePointAt(0);
  if(c>=0x1D5D4&&c<=0x1D5ED)return String.fromCharCode(65+c-0x1D5D4);
  if(c>=0x1D5EE&&c<=0x1D607)return String.fromCharCode(97+c-0x1D5EE);
  if(c>=0x1D7EC&&c<=0x1D7F5)return String.fromCharCode(48+c-0x1D7EC);
  return ch;}).join('').replace(/[\p{Extended_Pictographic}\uFE0F\u200D]/gu,'').replace(/\s{2,}/g,' ').trim();
const dkTitle=p=>dkNorm(p.snapTitle||titleOf(p));
const dkRuns=str=>String(str).split('**').map((t,i)=>({t,b:i%2===1})).filter(r=>r.t!=='');
const dkK=v=>v>=1000?(v/1000).toLocaleString('fr-BE',{maximumFractionDigits:1})+' K':String(Math.round(v));

/* ---------- données ---------- */
function deckTotals(s){return s.reduce((a,x)=>{for(const k of Object.keys(a))a[k]+=x[k]||0;return a;},{impressions:0,reached:0,engagements:0,profileViews:0,followers:0,reactions:0,comments:0,reposts:0});}
function deckNetPct(s){const w=s.filter(x=>x.networkPct!=null);const wt=w.reduce((a,x)=>a+x.impressions,0);return wt?Math.round(w.reduce((a,x)=>a+x.networkPct*x.impressions,0)/wt):null;}
function deckAudCum(s,tot){
  const out={};
  ['Localisation','Séniorité','Secteur','Entreprise','Poste'].forEach(k=>{
    const counts={};
    s.forEach(p=>{((p.demographics||{})[k]||[]).forEach(([n,v])=>{const key=k==='Entreprise'?(COMPANY_MERGE[n]||n):n;counts[key]=(counts[key]||0)+(v/100)*(p.reached||0);});});
    const arr=Object.entries(counts).map(([n,c])=>[n,tot.reached?Math.round(c/tot.reached*1000)/10:0]).sort((a,b)=>b[1]-a[1]);
    if(arr.length)out[k]=arr;
  });
  return out;
}

/* ---------- textes par défaut (modifiables dans l'onglet) ---------- */
function deckDefaults(s){
  const tot=deckTotals(s),n=s.length,best=[...s].sort((a,b)=>b.impressions-a.impressions),top=best[0];
  const aud=deckAudCum(s,tot),netPct=deckNetPct(s);
  const share=l=>{const t=(l||[]).slice(0,5).reduce((a,x)=>a+x[1],0)||1;return Math.round(l[0][1]/t*1000)/10;}; // même base que les graphiques (top 5 = 100 %)
  const pc=v=>Math.round(v).toLocaleString('fr-BE')+' %';
  const sect=(aud['Secteur']||[]).slice(0,2).map(x=>frInd(x[0])).join(' et ');
  const loc=(aud['Localisation']||[])[0],comp=(aud['Entreprise']||[])[0];
  const months=monthlyGroups(s),bestMonth=[...months].sort((a,b)=>b.impressions-a.impressions)[0];
  const topRate=[...s].filter(x=>x.impressions>=300).sort((a,b)=>rate(b)-rate(a))[0];
  const shareTop=top&&tot.impressions?pc(top.impressions/tot.impressions*100):'';
  const exTop=n>1?Math.round((tot.impressions-top.impressions)/(n-1)):0;
  const top5=best.slice(0,5).reduce((a,x)=>a+x.impressions,0);
  const lastTwo=months.slice(-2);
  const trend=lastTwo.length===2?` ${lastTwo[0].label} et ${lastTwo[1].label} se stabilisent autour de ${fmt((lastTwo[0].impressions+lastTwo[1].impressions)/2)} impressions, avec un engagement ${rate(lastTwo[1])>=rate(lastTwo[0])?'en hausse':'en retrait'} (${pctFmt(rate(lastTwo[0]))} puis ${pctFmt(rate(lastTwo[1]))}).`:'';
  return {
    'cover-eyebrow':'Bilan LinkedIn','cover-brand':'Publicis Groupe Belgium',
    'thanks-eyebrow':'Pour finir','thanks-brand':'Publicis Groupe Belgium',
    'obj-eyebrow':'Bilan de stage · Publicis Groupe Belgium','vis-eyebrow':'Visibilité','mois-eyebrow':'Évolution','posts-eyebrow':'Hebdomadaire',
    'top-eyebrow':'Classement','aud-eyebrow':'Audience','retours-eyebrow':'Retours','concl-eyebrow':'Pour finir',
    'vis-note-title':'Ce que j’en retiens','mois-note-title':'Lecture','top-chart-title':'Impressions par post','top-note-title':'Ce qui ressort',
    'cover-network':'','cover-network-label':'','cover-views':'','cover-views-label':'',
    'cover-title':'Bilan LinkedIn de mon stage',
    'cover-sub':'Jelisa Harris · Publicis Groupe Belgium',
    'cover-meta':n?`${n} publications · du ${dateFr(s[0].date,{day:'numeric',month:'long'})} au ${dateFr(s[n-1].date)}`:'',
    'thanks-title':'Merci',
    'thanks-text':'Merci de votre attention. Je reste disponible pour échanger sur ces résultats et sur la suite à donner à ces publications.',
    'thanks-contact':'Jelisa Harris · Publicis Groupe Belgium',
    'obj-title':'Faire connaître la vie en agence auprès des étudiants et des jeunes professionnels, depuis mon profil LinkedIn',
    'obj-1':'**Visibilité** : rendre visible le quotidien de l’équipe Search chez Publicis Groupe Belgium auprès d’une cible étudiante et junior',
    'obj-2':'**Authenticité** : montrer concrètement les sujets sur lesquels je travaille (Google Ads, SEA, GEO, reporting), tels que je les découvre en stage',
    'obj-3':'**Réseau** : toucher des étudiants, des profils en reconversion et des professionnels du digital, au-delà de mon cercle direct',
    'vis-title':'Une portée solide et régulière sur LinkedIn',
    'vis-intro':`Sur **${n} semaines** de publication, mes posts cumulent **${fmt(tot.impressions)} impressions** et ont touché **${fmt(tot.reached)} personnes**, soit environ ${(tot.reached?tot.impressions/tot.reached:0).toLocaleString('fr-BE',{minimumFractionDigits:1,maximumFractionDigits:1})} impressions par personne.`,
    'vis-bullets':[
      top?`Le post d’annonce concentre ${shareTop} des impressions ; hors ce pic, la moyenne est de ${fmt(exTop)} impressions par post.`:'',
      `Engagement moyen de ${pctFmt(rate(tot))} sur ${fmt(tot.engagements)} interactions, stable d’un post à l’autre.`,
      netPct!=null?`${netPct} % des impressions viennent de personnes hors de mon réseau.`:'',
      `${fmt(tot.followers)} abonnés gagnés seulement : la visibilité se convertit encore peu en abonnements.`].filter(Boolean).join('\n'),
    'mois-title':'Mois par mois',
    'mois-text':bestMonth?`**${bestMonth.label}** reste le mois le plus fort (${fmt(bestMonth.impressions)} impressions), porté par le post d’annonce.${trend}`:'',
    'posts-title':'Tous les posts, semaine par semaine',
    'posts-text':top?`« ${dkTrunc(dkTitle(top),50)} » arrive en tête (${fmt(top.impressions)} impressions).${topRate&&topRate!==top?` Le meilleur taux d’engagement revient à « ${dkTrunc(dkTitle(topRate),40)} » (${pctFmt(rate(topRate))}) : la portée et la discussion ne vont pas toujours ensemble.`:''}`:'',
    'top-title':'Les 5 meilleurs posts',
    'top-text':`Ces 5 posts réunissent ${pc(tot.impressions?top5/tot.impressions*100:0)} des impressions totales. Les contenus personnels (arrivée, parcours, vie d’équipe) dominent le classement, ce qui suggère que le vécu retient plus l’attention que l’information générale.`,
    'aud-title':'Une audience cohérente avec la cible',
    'aud-text':`${sect?`Les secteurs les plus représentés (${sect}) correspondent aux métiers de l’agence`:'L’audience correspond aux métiers de l’agence'}${loc?`, et l’audience est surtout ancrée en ${frLoc(loc[0])}`:''}.${comp&&share(aud['Entreprise'])>=50?` Une part importante des entreprises touchées (${share(aud['Entreprise']).toLocaleString('fr-BE')} % du top 5) appartient au groupe : élargir l’audience aux étudiants reste un axe de progression.`:''}`,
    'retours-title':'Des retours directs',
    'retours-text':'Au-delà des chiffres, quelques échanges reçus après mes publications illustrent l’intérêt concret suscité.',
    'concl-title':'Conclusion',
    'concl-bullets':[
      `Objectif de visibilité atteint : ${fmt(tot.impressions)} impressions et ${fmt(tot.reached)} personnes touchées en ${n} semaines.`,
      `Un engagement stable (${pctFmt(rate(tot))})${netPct!=null?` et ${netPct} % d’impressions hors réseau`:''}.`,
      'Les contenus personnels portent le plus : c’est la ligne éditoriale à conserver.',
      'Axes de progression : convertir davantage en abonnés et élargir l’audience aux étudiants.'].join('\n'),
    'concl-quote':'Ces publications donnent à voir l’agence de l’intérieur et contribuent à renforcer sa crédibilité auprès des futurs talents.'
  };
}

/* ---------- description des diapos : même charte que le site (barre bordeaux, titres Cambria + filet orange, cartes, chiffres clés) ---------- */
// items : {k:'rect'|'text'|'img'|'chart'|'table', x,y,w,h (pouces)…}. Les éléments d'un même bloc partagent un groupe (g) :
// c'est l'unité qu'on peut déplacer ou retirer dans « Modifier la mise en page » (deckLayout).
function deckSpecs(s){
  const D=deckDefaults(s),T=key=>{const v=(dkPreview&&deckDraft[key]!==undefined)?deckDraft[key]:deckNotes[key];return String(v!==undefined?v:(D[key]||'')).trim();};
  const tot=deckTotals(s),months=monthlyGroups(s),n=s.length,avgRate=n?s.reduce((a,x)=>a+rate(x),0)/n:0;
  const best=[...s].sort((a,b)=>b.impressions-a.impressions);
  const period=n?`${dateFr(s[0].date,{day:'numeric',month:'short'})} – ${dateFr(s[n-1].date,{day:'numeric',month:'short',year:'numeric'})}`:'';
  const X0=0.6,FW=12.13;
  const specs=[];
  const F=(key,label,rows)=>({key,label,rows:rows||2});
  const G=(name,label,...items)=>items.flat(Infinity).filter(Boolean).map(it=>({...it,g:name,gl:label}));
  const card=(x,y,w,h,o={})=>({k:'rect',x,y,w,h,fill:o.fill||DKC.surf,line:o.line||DKC.line,r:0.05});
  const txt=o=>o.text?[Object.assign({k:'text',s:12,c:DKC.ink2,f:'b'},o)]:[];
  const h2=(x,y,w,text)=>({k:'text',x,y,w,h:0.32,text,s:13,b:true,f:'h',c:DKC.brand,va:'middle'});
  const kpi=(x,y,w,h,label,val,lead)=>[card(x,y,w,h,lead?{fill:DKC.brand,line:DKC.brand}:{}),
    {k:'text',x:x+0.18,y:y+0.1,w:w-0.36,h:0.3,text:label,s:10,c:lead?DKC.pink:DKC.ink2,va:'top'},
    {k:'text',x:x+0.18,y:y+0.38,w:w-0.36,h:h-0.5,text:val,s:28,b:true,f:'h',c:lead?DKC.bg:DKC.brand,va:'middle'}];
  // cadre commun : barre bordeaux + logo, surtitre orange, titre avec filet orange
  const frame=(eyebrow,title,big,tw)=>{
    const L=title.length,h=big?1.2:0.66,sz=big?(L>125?21:L>100?23:L>78?26:30):(L>70?20:L>46?24:28);
    return [
      G('bandeau','Bandeau du haut',
        {k:'rect',x:0,y:0,w:DK_W,h:0.62,fill:DKC.brand},
        {k:'img',src:'publicis-seal.png',x:X0,y:0.1,w:0.36,h:0.42,fit:'contain'},
        {k:'text',x:1.08,y:0.1,w:5,h:0.42,text:'BILAN LINKEDIN',s:13,b:true,f:'h',c:DKC.orange,sp:2,va:'middle'},
        {k:'text',x:7.6,y:0.1,w:5.13,h:0.42,text:period,s:10,c:DKC.pink,al:'right',va:'middle'}),
      G('titre','Titre de la diapo',
        {k:'text',x:0.88,y:0.82,w:9,h:0.26,text:String(eyebrow||'').toUpperCase(),s:10,b:true,c:DKC.orange,sp:2,va:'middle'},
        {k:'rect',x:X0,y:1.1,w:0.08,h,fill:DKC.orange},
        {k:'text',x:0.88,y:1.08,w:tw||11.85,h:h+0.04,text:title,s:sz,b:true,f:'h',c:DKC.brand,va:'middle'})];
  };
  const bbox=it=>({x:it.x,y:it.y,w:it.w,h:it.h!==undefined?it.h:(it.rowH||0.3)*((it.rows||[]).length||1)});
  const add=(id,title,fields,items,bg,noFooter)=>{
    const flat=items.flat(Infinity).filter(Boolean).map(it=>({...it}));
    const L=deckLayout[id]||{},groups={},order=[];
    flat.forEach(it=>{if(!it.g)return;if(!groups[it.g]){groups[it.g]={name:it.g,label:it.gl,items:[]};order.push(it.g);}groups[it.g].items.push(it);});
    order.forEach(nm=>{const o=L[nm]||{},g=groups[nm];if(o.hide){g.hidden=true;return;}const dx=o.dx||0,dy=o.dy||0;
      if(dx||dy)g.items.forEach(it=>{it.x=Math.round((it.x+dx)*1000)/1000;it.y=Math.round((it.y+dy)*1000)/1000;});
      let x0=1e9,y0=1e9,x1=-1e9,y1=-1e9;g.items.forEach(it=>{const b=bbox(it);x0=Math.min(x0,b.x);y0=Math.min(y0,b.y);x1=Math.max(x1,b.x+b.w);y1=Math.max(y1,b.y+b.h);});
      g.box={x:x0,y:y0,w:x1-x0,h:y1-y0};});
    const hidden=new Set(order.filter(nm=>groups[nm].hidden));
    specs.push({id,title,fields,items:flat.filter(it=>!(it.g&&hidden.has(it.g))),bg:bg||DKC.bg,noFooter,
      groups:order.map(nm=>({name:nm,label:groups[nm].label,hidden:!!groups[nm].hidden,box:groups[nm].box}))});
  };

  /* 0 · couverture : titre et chiffres clés à gauche, panneau crème avec les visuels Publicis à droite */
  {
    const net=(deckSnap&&deckSnap.network)||liNetwork,manual=T('cover-network');
    const netCard=manual?[manual,T('cover-network-label')||'Personnes dans mon réseau']:net&&net.followers?[fmt(net.followers),T('cover-network-label')||'Mon réseau (abonnés)']:[String(n),n>1?'Publications':'Publication'];
    const viewsManual=T('cover-views'),viewsLive=net&&net.profileViews;
    const viewsCard=viewsManual?[viewsManual,T('cover-views-label')||'Vues du profil (90 jours)']:viewsLive?[fmt(viewsLive),T('cover-views-label')||'Vues du profil (90 jours)']:null;
    const kc=[netCard,viewsCard].filter(Boolean),kw=Math.min(3.4,(7.3-(kc.length-1)*0.12)/kc.length);
    add('cover','Couverture',[F('cover-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('cover-brand','Mention en haut à gauche',1),F('cover-title','Titre',2),F('cover-sub','Sous-titre'),F('cover-meta','Période / contexte'),F('cover-network','Taille du réseau : nombre à afficher (laisse vide pour reprendre LinkedIn)',1),F('cover-network-label','Libellé de la carte réseau (vide = « Mon réseau (abonnés) »)',1),F('cover-views','Vues du profil : nombre à afficher (laisse vide pour reprendre LinkedIn)',1),F('cover-views-label','Libellé de la carte vues du profil (vide = « Vues du profil (90 jours) »)',1)],[
      G('panneau','Panneau crème',{k:'rect',x:8.4,y:0,w:DK_W-8.4,h:DK_H,fill:DKC.bg}),
      G('lion','Tête de lion',{k:'img',src:'Publicis-tags/image 22.png',x:9.0,y:1.1,w:3.7,h:3.7,fit:'contain'}),
      G('sticker','Sticker « Liberté »',{k:'img',src:'Publicis-tags/image 3.png',x:9.1,y:5.15,w:3.5,h:1.25,fit:'contain'}),
      G('marque','Nom de l’agence',{k:'text',x:0.9,y:0.8,w:6.5,h:0.35,text:T('cover-brand').toUpperCase(),s:11,b:true,c:DKC.pink,sp:3,va:'middle'}),
      G('titre','Titre',
        {k:'text',x:0.9,y:2.45,w:6,h:0.3,text:T('cover-eyebrow').toUpperCase(),s:12,b:true,c:DKC.orange,sp:3,va:'middle'},
        {k:'rect',x:0.9,y:2.9,w:0.1,h:1.6,fill:DKC.orange},
        {k:'text',x:1.25,y:2.85,w:7.0,h:1.7,text:T('cover-title'),s:42,b:true,f:'h',c:DKC.bg,va:'middle'}),
      G('sous-titre','Sous-titre et période',
        txt({x:1.25,y:4.7,w:7.0,h:0.4,text:T('cover-sub'),s:17,c:DKC.pink,va:'middle'}),
        txt({x:1.25,y:5.1,w:7.0,h:0.35,text:T('cover-meta'),s:11.5,c:'E9DCE2',va:'middle'})),
      kc.map(([v,l],i)=>{const x=0.9+i*(kw+0.12);return G('kpi-'+(i+1),'Chiffre clé : '+l,card(x,5.8,kw,1.05,{fill:'741B47',line:'8E3560'}),
        {k:'text',x:x+0.2,y:5.9,w:kw-0.4,h:0.3,text:l,s:11,c:DKC.pink,va:'middle'},
        {k:'text',x:x+0.2,y:6.18,w:kw-0.4,h:0.6,text:v,s:30,b:true,f:'h',c:DKC.bg,va:'middle'});})],DKC.brand,true);
  }

  /* 1 · objectif */
  {
    const parts=['obj-1','obj-2','obj-3'].map(k=>{const t=T(k).replace(/\*\*/g,'');const i=t.indexOf(' : ');return i>0?[t.slice(0,i),t.slice(i+3)]:['',t];});
    const w=(FW-0.28)/3;
    add('obj','Objectif',[F('obj-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('obj-title','Titre (objectif de la présentation)',3),F('obj-1','Point 1 : « Titre : texte »'),F('obj-2','Point 2'),F('obj-3','Point 3')],[
      frame(T('obj-eyebrow'),T('obj-title'),true,10.2),
      G('sticker','Sticker Liberté-Curiosité-Créativité',{k:'img',src:'Publicis-tags/image 4.png',x:11.2,y:0.8,w:1.5,h:1.85,fit:'contain'}),
      parts.map(([hd,body],i)=>{const x=X0+i*(w+0.14);return G('carte-'+(i+1),'Point '+(i+1)+(hd?' : '+hd:''),card(x,3.0,w,2.9),
        {k:'text',x:x+0.25,y:3.15,w:1,h:0.6,text:'0'+(i+1),s:30,b:true,f:'h',c:DKC.orange,va:'middle'},
        {k:'text',x:x+0.25,y:3.85,w:w-0.5,h:0.5,text:hd,s:20,b:true,f:'h',c:DKC.brand,va:'middle'},
        txt({x:x+0.25,y:4.45,w:w-0.5,h:1.35,text:body,s:15,c:DKC.ink2,va:'top'}));}),
      G('periode','Ligne période',{k:'text',x:X0,y:6.2,w:FW,h:0.3,text:`${n} post${n>1?'s':''} · ${period}`,s:11,c:DKC.ink3})]);
  }

  /* 2 · visibilité : les 5 chiffres clés et le graphique d'évolution du site */
  {
    const netPct=deckNetPct(s);
    const kp=[[fmt(tot.impressions),'Impressions totales',true],[pctFmt(rate(tot)),"Taux d'engagement moyen"],[fmt(tot.profileViews),'Vues du profil totales'],[fmt(tot.followers),'Abonnés gagnés'],...(netPct!=null?[[netPct+' %','Impressions hors du réseau']]:[])];
    const kw=(FW-(kp.length-1)*0.14)/kp.length,cw=7.6;
    add('vis','Visibilité',[F('vis-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('vis-title','Titre'),F('vis-intro','Phrase d’introduction (**gras** avec deux étoiles)',3),F('vis-note-title','Titre du bloc de droite',1),F('vis-bullets','Ce que j’en retiens (une ligne = une puce)',6)],[
      frame(T('vis-eyebrow'),T('vis-title')),
      G('intro','Phrase d’introduction',txt({x:X0,y:1.88,w:FW,h:0.72,text:T('vis-intro'),s:13,c:DKC.brand,va:'middle'})),
      kp.map(([v,l,lead],i)=>G('kpi-'+(i+1),'Chiffre clé : '+l,kpi(X0+i*(kw+0.14),2.68,kw,1.15,l,v,lead))),
      G('graphique','Graphique d’évolution mensuelle',card(X0,4.0,cw,2.85),
        {k:'chart',type:'evo',x:X0+0.15,y:4.1,w:cw-0.3,h:2.65,labels:months.map(m=>m.label),impressions:months.map(m=>m.impressions),rates:months.map(m=>rate(m)),interactions:months.map(m=>m.engagements)}),
      G('retenir','Ce que j’en retiens',card(X0+cw+0.14,4.0,FW-cw-0.14,2.85),h2(X0+cw+0.34,4.1,3.2,T('vis-note-title')),
        txt({x:X0+cw+0.34,y:4.5,w:FW-cw-0.54,h:2.25,text:T('vis-bullets'),s:11.5,bullets:true,c:DKC.ink2,va:'top'}))]);
  }

  /* 3 · mois par mois (impressions, interactions, engagement) */
  {
    const rows=[['Mois','Impressions','Interactions','Engagement'],['Total',fmt(tot.impressions),fmt(tot.engagements),pctFmt(avgRate)],...[...months].reverse().map(m=>[m.label,fmt(m.impressions),fmt(m.engagements),pctFmt(rate(m))])];
    const rh=0.55,th=rows.length*rh,ch=th+0.3,tw=7.6;
    const extra=[[fmt(n?tot.impressions/n:0),'Impressions par post (moyenne)'],[fmt(n?tot.engagements/n:0),'Interactions par post (moyenne)'],[(tot.reached?tot.impressions/tot.reached:0).toLocaleString('fr-BE',{minimumFractionDigits:1,maximumFractionDigits:1}),'Impressions par personne touchée']];
    const ew=(FW-2*0.14)/3,ey=Math.max(1.95+ch+0.2,5.4);
    add('mois','Mois par mois',[F('mois-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('mois-title','Titre'),F('mois-note-title','Titre du bloc de droite',1),F('mois-text','Lecture (**gras** avec deux étoiles)',4)],[
      frame(T('mois-eyebrow'),T('mois-title')),
      G('tableau','Tableau mensuel',card(X0,1.95,tw,ch),{k:'table',x:X0+0.15,y:2.1,w:tw-0.3,colW:[2.5,1.6,1.6,1.6].map(v=>v*(tw-0.3)/7.3),rowH:rh,rows,totalRow:1,fs:12}),
      G('lecture','Lecture',card(X0+tw+0.14,1.95,FW-tw-0.14,ch),h2(X0+tw+0.34,2.07,3.5,T('mois-note-title')),
        txt({x:X0+tw+0.34,y:2.5,w:FW-tw-0.54,h:ch-0.7,text:T('mois-text'),s:12.5,c:DKC.ink2,va:'top'})),
      extra.map(([v,l],i)=>G('moyenne-'+(i+1),'Indicateur : '+l,kpi(X0+i*(ew+0.14),ey,ew,1.2,l,v,false)))]);
  }

  /* 4 · tous les posts (vision hebdomadaire) */
  {
    const list=[...s].reverse(),rh=Math.max(0.27,Math.min(0.4,4.0/(list.length+2)));
    const rows=[['Post','Impressions','Touchées','Interactions','Engagement','Vues profil'],['Total',fmt(tot.impressions),fmt(tot.reached),fmt(tot.engagements),pctFmt(avgRate),fmt(tot.profileViews)],
      ...list.map(x=>[dkTrunc(dkTitle(x),46),fmt(x.impressions),fmt(x.reached),fmt(x.engagements),pctFmt(rate(x)),fmt(x.profileViews)])];
    const ty=2.1,tb=ty+rh*rows.length;
    add('posts','Tous les posts',[F('posts-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('posts-title','Titre'),F('posts-text','Commentaire sous le tableau',3)],[
      frame(T('posts-eyebrow'),T('posts-title')),
      G('tableau','Tableau des posts',card(X0,1.95,FW,4.9),
        {k:'table',x:X0+0.15,y:ty,w:FW-0.3,colW:[4.9,1.4,1.3,1.5,1.4,1.4].map(v=>v*(FW-0.3)/11.9),rowH:rh,rows,totalRow:1,fs:rh<0.33?10:11.5}),
      G('commentaire','Commentaire',txt({x:X0+0.2,y:Math.min(6.2,tb+0.12),w:FW-0.4,h:0.55,text:T('posts-text'),s:12,c:DKC.ink2,va:'top'}))]);
  }

  /* 5 · 5 meilleurs posts */
  {
    const t5=best.slice(0,5);
    const rows=[['Sujet','Publié le','Impressions','Interactions','Engagement'],...t5.map(x=>[dkTrunc(dkTitle(x),44),dateFr(x.date,{day:'numeric',month:'short'}),fmt(x.impressions),fmt(x.engagements),pctFmt(rate(x))]),
      ['Total',' ',fmt(t5.reduce((a,x)=>a+x.impressions,0)),fmt(t5.reduce((a,x)=>a+x.engagements,0)),pctFmt(t5.length?t5.reduce((a,x)=>a+rate(x),0)/t5.length:0)]];
    add('top','5 meilleurs posts',[F('top-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('top-title','Titre'),F('top-chart-title','Titre du graphique',1),F('top-note-title','Titre du bloc de droite',1),F('top-text','Commentaire',4)],[
      frame(T('top-eyebrow'),T('top-title')),
      G('graphique','Graphique des impressions par post',card(X0,1.95,6.0,2.65),h2(X0+0.2,2.05,5,T('top-chart-title')),
        {k:'chart',type:'hbar',x:X0+0.15,y:2.4,w:5.7,h:2.1,labels:t5.map(x=>dkTrunc(dkTitle(x),32)),values:t5.map(x=>x.impressions),color:DKC.orange}),
      G('ressort','Ce qui ressort',card(X0+6.14,1.95,FW-6.14,2.65),h2(X0+6.34,2.05,5,T('top-note-title')),
        txt({x:X0+6.34,y:2.5,w:FW-6.54,h:2.0,text:T('top-text'),s:12.5,c:DKC.ink2,va:'top'})),
      G('tableau','Tableau des 5 meilleurs posts',card(X0,4.75,FW,2.1),
        {k:'table',x:X0+0.15,y:4.85,w:FW-0.3,colW:[4.6,1.5,1.9,1.9,1.9].map(v=>v*(FW-0.3)/11.8),rowH:0.285,rows,totalRow:rows.length-1,fs:10.5})]);
  }

  /* 6 · audience */
  {
    const aud=deckAudCum(s,tot);
    const panels=[['Localisation','Localisation',frLoc],['Niveau hiérarchique','Séniorité',frSen],['Secteur d’activité','Secteur',frInd],['Entreprises touchées','Entreprise',x=>x],['Intitulé du poste','Poste',x=>x]].filter(p=>aud[p[1]]&&aud[p[1]].length);
    const cards=panels.map(([title,k,tr],i)=>{
      const top=aud[k].slice(0,5).map(([nm,v])=>[tr(nm),v]);const tt=top.reduce((a,x)=>a+x[1],0)||1;const vals=top.map(x=>Math.round(x[1]/tt*1000)/10);
      const row=i<3?0:1,cols=row?2:3,col=row?i-3:i,w=(FW-(cols-1)*0.14)/cols,x=X0+col*(w+0.14),y=row?4.82:2.62,h=row?2.03:2.08;
      return G('donut-'+(i+1),'Audience : '+title,card(x,y,w,h),h2(x+0.2,y+0.08,w-0.4,title),
        {k:'chart',type:'donut',x:x+0.1,y:y+0.44,w:w-0.2,h:h-0.52,names:top.map(t=>dkTrunc(t[0],i<3?22:34)),values:vals,colors:DK_PAL.slice(0,top.length)});});
    add('aud','Audience',[F('aud-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('aud-title','Titre'),F('aud-text','Commentaire',4)],[
      frame(T('aud-eyebrow'),T('aud-title')),
      G('intro','Commentaire',txt({x:X0,y:1.86,w:FW,h:0.66,text:T('aud-text'),s:12,c:DKC.brand,va:'middle'})),
      cards]);
  }

  /* 7 · retours directs (seulement si des captures sont ajoutées) */
  if(deckImgs.length){
    const k=deckImgs.length,w=Math.min(4.0,(FW-(k-1)*0.14)/k);
    add('ret','Retours directs',[F('retours-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('retours-title','Titre'),F('retours-text','Texte d’introduction',3)],[
      frame(T('retours-eyebrow'),T('retours-title')),
      G('intro','Texte d’introduction',txt({x:X0,y:1.88,w:FW,h:0.7,text:T('retours-text'),s:13,c:DKC.brand,va:'middle'})),
      deckImgs.map((src,i)=>{const x=X0+i*(w+0.14);return G('capture-'+(i+1),'Capture '+(i+1),card(x,2.7,w,4.15),{k:'img',src,x:x+0.12,y:2.82,w:w-0.24,h:3.91,fit:'contain'});})]);
  }

  /* 8 · conclusion */
  add('concl','Conclusion',[F('concl-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('concl-title','Titre'),F('concl-bullets','Points (une ligne = une puce)',5),F('concl-quote','Phrase de fin',3)],[
    frame(T('concl-eyebrow'),T('concl-title')),
    G('points','Points de conclusion',card(X0,1.95,7.7,3.55),txt({x:X0+0.3,y:2.2,w:7.1,h:3.1,text:T('concl-bullets'),s:14,bullets:true,c:DKC.brand,va:'top'})),
    G('kpi-1','Chiffre clé : Impressions',kpi(X0+7.84,1.95,FW-7.84,1.1,'Impressions',fmt(tot.impressions),true)),
    G('kpi-2','Chiffre clé : Interactions',kpi(X0+7.84,3.15,FW-7.84,1.1,'Interactions',fmt(tot.engagements),false)),
    G('kpi-3','Chiffre clé : Abonnés gagnés',kpi(X0+7.84,4.35,FW-7.84,1.15,'Abonnés gagnés',fmt(tot.followers),false)),
    T('concl-quote')?G('citation','Phrase de fin',card(X0,5.7,FW,1.15),{k:'rect',x:X0,y:5.7,w:0.08,h:1.15,fill:DKC.orange},
      txt({x:X0+0.35,y:5.75,w:FW-1.9,h:1.05,text:T('concl-quote'),s:14,i:true,c:DKC.brand,f:'h',va:'middle'}),
      {k:'img',src:'Publicis-tags/image 15.png',x:X0+FW-1.3,y:5.78,w:1.0,h:1.07,fit:'contain'}):[]]);

  /* 9 · remerciements : même composition que la couverture */
  add('thanks','Remerciements',[F('thanks-eyebrow','Surtitre (petit texte orange au-dessus du titre)',1),F('thanks-brand','Mention en haut à gauche',1),F('thanks-title','Titre',1),F('thanks-text','Message',3),F('thanks-contact','Contact')],[
    G('panneau','Panneau crème',{k:'rect',x:8.4,y:0,w:DK_W-8.4,h:DK_H,fill:DKC.bg}),
    G('ecusson','Écusson Publicis',{k:'img',src:'Publicis-tags/image 15.png',x:9.35,y:0.9,w:3.0,h:3.2,fit:'contain'}),
    G('tagline','« The Power Of One »',{k:'img',src:'Publicis-tags/image 8.png',x:9.35,y:4.35,w:3.0,h:2.25,fit:'contain'}),
    G('marque','Nom de l’agence',{k:'text',x:0.9,y:0.8,w:6.5,h:0.35,text:T('thanks-brand').toUpperCase(),s:11,b:true,c:DKC.pink,sp:3,va:'middle'}),
    G('titre','Titre',
      {k:'text',x:0.9,y:2.45,w:6,h:0.3,text:T('thanks-eyebrow').toUpperCase(),s:12,b:true,c:DKC.orange,sp:3,va:'middle'},
      {k:'rect',x:0.9,y:2.9,w:0.1,h:1.3,fill:DKC.orange},
      {k:'text',x:1.25,y:2.85,w:7.0,h:1.4,text:T('thanks-title'),s:58,b:true,f:'h',c:DKC.bg,va:'middle'}),
    G('message','Message',txt({x:1.25,y:4.55,w:6.9,h:1.15,text:T('thanks-text'),s:15,c:DKC.pink,va:'top'})),
    G('contact','Contact',{k:'rect',x:1.25,y:5.95,w:1.2,h:0.03,fill:DKC.orange},txt({x:1.25,y:6.1,w:6.9,h:0.4,text:T('thanks-contact'),s:12,c:'E9DCE2',va:'middle'}))],DKC.brand,true);

  // pied de page commun : source + numéro
  specs.forEach((sp,i)=>{if(sp.noFooter)return;sp.items.push(
    {k:'text',x:X0,y:7.14,w:8,h:0.24,text:`Source : LinkedIn Analytics · ${n} post${n>1?'s':''}`,s:9,c:DKC.ink3,va:'middle'},
    {k:'text',x:DK_W-1.6,y:7.14,w:1.0,h:0.24,text:`${i+1} / ${specs.length}`,s:9,c:DKC.ink3,al:'right',va:'middle'});});
  return specs;
}

/* ---------- rendu HTML (aperçu + PDF) ---------- */
const dkPx=v=>Math.round(v*PX*100)/100;
function dkSvg(w,h,inner){return `<svg width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" xmlns="http://www.w3.org/2000/svg" font-family="Montserrat,'Segoe UI',Arial,sans-serif">${inner}</svg>`;}
function dkSvgT(x,y,t,o={}){return `<text x="${x}" y="${y}" font-size="${o.s||11}" fill="#${o.c||DKC.ink2}" text-anchor="${o.a||'start'}"${o.b?' font-weight="700"':''}${o.f?` font-family="${o.f}"`:''}${o.rot?` transform="rotate(${o.rot} ${x} ${y})"`:''}>${esc(t)}</text>`;}
function dkChartSvg(c){
  const W=Math.round(c.w*PX),H=Math.round(c.h*PX);let g='';
  if(c.type==='bar'){
    const n=c.labels.length,pl=44,pr=8,pt=20,pb=24,mx=niceMax(Math.max(...c.values,1)),iw=W-pl-pr,ih=H-pt-pb,bw=iw/Math.max(n,1);
    [0,.5,1].forEach(f=>{const y=pt+ih*(1-f);g+=`<line x1="${pl}" x2="${W-pr}" y1="${y}" y2="${y}" stroke="#${DKC.line}" stroke-dasharray="3 3"/>`+dkSvgT(pl-6,y+4,dkK(mx*f),{a:'end',s:10,c:DKC.ink3});});
    c.values.forEach((v,i)=>{const bh=ih*v/mx,x=pl+i*bw+bw*.2,y=pt+ih-bh;
      g+=`<rect x="${x}" y="${y}" width="${bw*.6}" height="${Math.max(bh,0)}" rx="3" fill="#${c.color}"/>`+dkSvgT(x+bw*.3,y-5,fmt(v),{a:'middle',s:10,b:true,c:DKC.brand})+dkSvgT(x+bw*.3,H-8,c.labels[i],{a:'middle',s:10.5,c:DKC.ink2});});
  }else if(c.type==='evo'){
    const n=c.labels.length,hd=40,pl=62,pr=52,pt=hd+14,pb=30,iw=W-pl-pr,ih=H-pt-pb,slot=iw/Math.max(n,1);
    const mxI=niceMax(Math.max(...c.impressions,1)),mxX=niceMax(Math.max(...c.interactions,1)),LIME='A9D463';
    // en-tête : pastille « Mensuel » + puces de légende
    g+=`<rect x="1" y="4" width="84" height="28" rx="14" fill="#${DKC.surf2}" stroke="#${DKC.line}"/>`+dkSvgT(43,23,'Mensuel',{a:'middle',s:12.5,c:DKC.ink3});
    const chips=[['Impressions',DKC.orange,true],['Engagement',DKC.pink,true],['Interactions',DKC.lime,true]];
    // largeur de chaque pastille d'après son texte (gras 12,5 px ≈ 8,8 px par lettre) + marges, avec un espace entre les pastilles
    const cwid=chips.map(ch=>46+ch[0].length*8.8),gap=6,pad=7;const tw=cwid.reduce((a,b)=>a+b,0)+gap*(chips.length-1)+pad*2;let cx0=W-tw-2;
    g+=`<rect x="${cx0}" y="2" width="${tw}" height="34" rx="8" fill="#${DKC.surf2}"/>`;cx0+=pad;
    chips.forEach(([t,col,on],i)=>{if(on)g+=`<rect x="${cx0}" y="5" width="${cwid[i]}" height="28" rx="6" fill="#FFFFFF"/>`;
      g+=`<circle cx="${cx0+17}" cy="19" r="5" fill="#${col}"/>`+dkSvgT(cx0+31,24,t,{s:12.5,b:on,c:on?DKC.brand:DKC.ink3});cx0+=cwid[i]+gap;});
    // grille + axes (orange à gauche, vert à droite)
    for(let t=0;t<=4;t++){const y=pt+ih*(1-t/4);
      g+=(t?`<line x1="${pl}" x2="${W-pr}" y1="${y}" y2="${y}" stroke="#${DKC.line}" stroke-dasharray="3 4"/>`:`<line x1="${pl}" x2="${W-pr}" y1="${y}" y2="${y}" stroke="#${DKC.ink3}"/>`)
        +dkSvgT(pl-10,y+4,Math.round(mxI*t/4).toLocaleString('fr-BE'),{a:'end',s:11,c:DKC.orange})+dkSvgT(W-pr+10,y+4,Math.round(mxX*t/4).toLocaleString('fr-BE'),{s:11,c:LIME});}
    const bw=Math.min(60,slot*.27),pts=[];
    c.labels.forEach((lb,i)=>{
      const cx=pl+slot*(i+.5),last=i===n-1,bh=ih*c.impressions[i]/mxI,eh=Math.max(4,Math.min(40,c.rates[i]*100*5.5)),py=pt+ih-ih*c.interactions[i]/mxX;
      g+=`<rect x="${cx-bw-3}" y="${pt+ih-bh}" width="${bw}" height="${bh}" rx="3" fill="#${DKC.orange}" fill-opacity="${last?1:.55}"/>`
        +`<rect x="${cx+3}" y="${pt+ih-eh}" width="${bw}" height="${eh}" rx="3" fill="#${DKC.pink}" fill-opacity="${last?1:.8}"/>`
        +dkSvgT(cx+3+bw/2,pt+ih-eh-6,pctFmt(c.rates[i]),{a:'middle',s:11,b:true,c:'E8A6D2'})
        +dkSvgT(cx,H-8,lb,{a:'middle',s:12,b:last,c:last?DKC.brand:DKC.ink3,f:DK_FH});
      pts.push([cx,py,last]);});
    if(pts.length>1)g+=`<polyline points="${pts.map(p=>p[0]+','+p[1]).join(' ')}" fill="none" stroke="#${LIME}" stroke-width="3" stroke-linejoin="round" stroke-linecap="round"/>`;
    pts.forEach(([x,y,last])=>{g+=last?`<circle cx="${x}" cy="${y}" r="11" fill="#${LIME}" fill-opacity=".22"/><circle cx="${x}" cy="${y}" r="6" fill="#${LIME}" stroke="#fff" stroke-width="2"/>`:`<circle cx="${x}" cy="${y}" r="5" fill="#fff" stroke="#${LIME}" stroke-width="2.5"/>`;});
  }else if(c.type==='hbar'){
    const n=c.labels.length,lw=Math.min(W*.4,210),pr=50,rh=H/Math.max(n,1),mx=Math.max(...c.values,1),bh=Math.min(16,rh*.5);
    c.values.forEach((v,i)=>{const bw=Math.max(4,(W-lw-pr)*v/mx),cy=i*rh+rh/2;
      g+=dkSvgT(lw-10,cy+4,c.labels[i],{a:'end',s:11,c:DKC.ink2})+`<rect x="${lw}" y="${cy-bh/2}" width="${W-lw-pr}" height="${bh}" rx="${bh/2}" fill="#${DKC.surf2}"/><rect x="${lw}" y="${cy-bh/2}" width="${bw}" height="${bh}" rx="${bh/2}" fill="#${c.color}"/>`+dkSvgT(W-pr+8,cy+4,fmt(v),{s:11.5,b:true,c:DKC.brand});});
  }else if(c.type==='donut'){
    const n=c.values.length,tot=c.values.reduce((a,b)=>a+b,0)||1,R=Math.max(20,Math.min(H-6,W*.42)/2),cx=R+6,cy=H/2,sw=R*.42,rr=R-sw/2,C=2*Math.PI*rr;
    g+=`<circle cx="${cx}" cy="${cy}" r="${rr}" fill="none" stroke="#${DKC.surf2}" stroke-width="${sw}"/>`;
    let off=0;c.values.forEach((v,i)=>{const len=Math.max(0,C*v/tot-(n>1?2:0));g+=`<circle cx="${cx}" cy="${cy}" r="${rr}" fill="none" stroke="#${c.colors[i]}" stroke-width="${sw}" stroke-dasharray="${len} ${C-len}" stroke-dashoffset="${-off}" transform="rotate(-90 ${cx} ${cy})"/>`;off+=C*v/tot;});
    const lx=cx+R+22,lh=Math.min(22,(H-8)/Math.max(n,1)),ly=cy-(n-1)*lh/2+4;
    c.names.forEach((nm,i)=>{const y=ly+i*lh;g+=`<rect x="${lx}" y="${y-9}" width="10" height="10" rx="2" fill="#${c.colors[i]}"/>`+dkSvgT(lx+16,y,nm,{s:10.5,c:DKC.ink2})+dkSvgT(W-4,y,c.values[i].toLocaleString('fr-BE')+' %',{a:'end',s:11.5,b:true,c:DKC.brand,f:DK_FH});});
  }
  return dkSvg(W,H,g);
}
function dkTableHtml(it){
  const bd=`1px solid #${DKC.line}`;
  const rows=it.rows.map((r,ri)=>`<tr>${r.map((t,ci)=>{
    const head=ri===0,tot=ri===it.totalRow;
    return `<td style="padding:0 ${dkPx(.1)}px;height:${dkPx(it.rowH)}px;text-align:${ci===0?'left':'right'};${head?`background:#${DKC.brand};color:#${DKC.bg};font-weight:700;`:tot?`background:#${DKC.periSoft};font-weight:700;border-bottom:${bd};`:`border-bottom:${bd};`}">${esc(t)}</td>`;}).join('')}</tr>`).join('');
  return `<table style="position:absolute;left:${dkPx(it.x)}px;top:${dkPx(it.y)}px;width:${dkPx(it.w)}px;border-collapse:collapse;table-layout:fixed;font-family:${DK_FB};font-size:${it.fs*PX/72}px;color:#${DKC.brand}"><colgroup>${it.colW.map(w=>`<col style="width:${dkPx(w)}px">`).join('')}</colgroup>${rows}</table>`;
}
function dkItemHtml(it){
  const box=`left:${dkPx(it.x)}px;top:${dkPx(it.y)}px;width:${dkPx(it.w)}px;height:${dkPx(it.h)}px`;
  if(it.k==='rect')return `<div style="position:absolute;${box};background:#${it.fill};${it.line?`border:1px solid #${it.line};`:''}border-radius:${dkPx(it.r||0)}px"></div>`;
  if(it.k==='img')return `<img src="${it.src}" alt="" style="position:absolute;${box};object-fit:${it.fit==='fill'?'fill':'contain'}">`;
  if(it.k==='chart')return `<div style="position:absolute;${box}">${dkChartSvg(it)}</div>`;
  if(it.k==='table')return dkTableHtml(it);
  const fs=(it.s||12)*PX/72,va=it.va==='middle'?'center':it.va==='bottom'?'flex-end':'flex-start';
  const paras=String(it.text).split('\n').map(p=>{
    const runs=dkRuns(p).map(r=>`<span${r.b?' style="font-weight:700"':''}>${esc(r.t)}</span>`).join('')||'&nbsp;';
    return it.bullets?`<div style="display:flex;gap:${dkPx(.14)}px;margin-bottom:${dkPx(.1)}px"><span>•</span><span>${runs}</span></div>`:`<div style="margin-bottom:${dkPx(.06)}px">${runs}</div>`;}).join('');
  return `<div style="position:absolute;${box};display:flex;flex-direction:column;justify-content:${va};text-align:${it.al||'left'};font-size:${fs}px;line-height:1.22;letter-spacing:${(it.sp||0)*PX/72}px;font-family:${it.f==='h'?DK_FH:DK_FB};color:#${it.c||DKC.brand};${it.b?'font-weight:700;':''}${it.i?'font-style:italic;':''}overflow:hidden">${paras}</div>`;
}
const dkSlideHtml=sp=>`<div class="dk-slide" style="background:#${sp.bg}">${sp.items.map(dkItemHtml).join('')}</div>`;

/* ---------- rendu PowerPoint ---------- */
async function dkResolve(src){
  if(/^data:/.test(src))return src;
  try{const r=await fetch(src);const b=await r.blob();return await new Promise(res=>{const f=new FileReader();f.onload=()=>res(f.result);f.readAsDataURL(b);});}catch(e){return null;}
}
// SVG → PNG (pour que le graphique d'évolution soit identique à celui du site dans le PowerPoint)
async function dkSvgPng(svg,w,h){
  try{
    if(typeof document==='undefined')return null;
    const img=await new Promise((res,rej)=>{const i=new Image();i.onload=()=>res(i);i.onerror=rej;i.src='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(svg);});
    const c=document.createElement('canvas');c.width=w*3;c.height=h*3;const g=c.getContext('2d');g.scale(3,3);g.drawImage(img,0,0,w,h);return c.toDataURL('image/png');
  }catch(e){return null;}
}
async function deckBuild(Pptx,s,opts={}){
  const pres=new Pptx();
  pres.layout='LAYOUT_WIDE';pres.title='Bilan LinkedIn';pres.author='Jelisa Harris';pres.company='Publicis Groupe Belgium';
  const specs=deckSpecs(s),cache={};
  for(const sp of specs){
    const sl=pres.addSlide();sl.background={color:sp.bg};
    for(const it of sp.items){
      if(it.k==='rect')sl.addShape(it.r?pres.shapes.ROUNDED_RECTANGLE:pres.shapes.RECTANGLE,{x:it.x,y:it.y,w:it.w,h:it.h,fill:{color:it.fill},line:{color:it.line||it.fill,width:it.line?0.75:0},...(it.r?{rectRadius:it.r}:{})});
      else if(it.k==='img'){if(!(it.src in cache))cache[it.src]=await dkResolve(it.src);if(cache[it.src])sl.addImage({data:cache[it.src],x:it.x,y:it.y,w:it.w,h:it.h,sizing:it.fit==='fill'?undefined:{type:'contain',w:it.w,h:it.h}});}
      else if(it.k==='text'){
        const paras=String(it.text).split('\n'),runs=[];
        paras.forEach((p,pi)=>{const rs=dkRuns(p);if(!rs.length)rs.push({t:' ',b:false});
          rs.forEach((r,ri)=>{const o={bold:!!(r.b||it.b),italic:!!it.i,color:it.c||DKC.brand,fontSize:it.s||12,fontFace:it.f==='h'?DK_HEAD:DK_BODY};
            if(it.sp)o.charSpacing=it.sp;if(ri===0&&it.bullets)o.bullet={indent:16};
            if(ri===rs.length-1&&pi<paras.length-1)o.breakLine=true;runs.push({text:r.t,options:o});});});
        sl.addText(runs,{x:it.x,y:it.y,w:it.w,h:it.h,margin:0,valign:it.va||'top',align:it.al||'left',fit:'shrink',paraSpaceAfter:5});
      }else if(it.k==='table'){
        const bd=[{type:'none'},{type:'none'},{pt:0.75,color:DKC.line},{type:'none'}];
        const rows=it.rows.map((r,ri)=>r.map((t,ci)=>{const head=ri===0,tot=ri===it.totalRow;
          return {text:String(t),options:{fontFace:DK_BODY,fontSize:it.fs,color:head?DKC.bg:DKC.brand,bold:head||tot,align:ci===0?'left':'right',valign:'middle',border:head?[{type:'none'},{type:'none'},{type:'none'},{type:'none'}]:bd,...(head?{fill:{color:DKC.brand}}:tot?{fill:{color:DKC.periSoft}}:{})}};}));
        sl.addTable(rows,{x:it.x,y:it.y,w:it.w,colW:it.colW,rowH:it.rowH,margin:[0,7,0,7]});
      }else if(it.k==='chart'){
        const ax={catAxisLabelFontSize:10,catAxisLabelColor:DKC.ink2,catAxisLabelFontFace:DK_BODY,valAxisLabelFontSize:10,valAxisLabelColor:DKC.ink3};
        if(it.type==='bar')sl.addChart(pres.charts.BAR,[{name:'Valeurs',labels:it.labels,values:it.values}],{x:it.x,y:it.y,w:it.w,h:it.h,chartColors:[it.color],barGapWidthPct:60,showLegend:false,showValue:true,dataLabelFormatCode:'#,##0',dataLabelFontSize:10,dataLabelColor:DKC.brand,dataLabelPosition:'outEnd',valGridLine:{color:DKC.line,style:'dash',size:0.75},catGridLine:{style:'none'},valAxisLabelFormatCode:'#,##0',...ax});
        else if(it.type==='hbar')sl.addChart(pres.charts.BAR,[{name:'Impressions',labels:it.labels,values:it.values}],{x:it.x,y:it.y,w:it.w,h:it.h,barDir:'bar',chartColors:[it.color],catAxisOrientation:'maxMin',valAxisHidden:true,valGridLine:{style:'none'},catGridLine:{style:'none'},showLegend:false,showValue:true,dataLabelFormatCode:'#,##0',dataLabelFontSize:11,dataLabelColor:DKC.brand,dataLabelPosition:'outEnd',barGapWidthPct:45,...ax,catAxisLabelFontSize:11,catAxisLabelColor:DKC.brand});
        else if(it.type==='donut')sl.addChart(pres.charts.DOUGHNUT,[{name:'Répartition',labels:it.names.map((nm,i)=>`${nm} · ${it.values[i].toLocaleString('fr-BE')} %`),values:it.values}],{x:it.x,y:it.y,w:it.w,h:it.h,holeSize:55,chartColors:it.colors,showLegend:true,legendPos:'r',legendFontSize:9,legendColor:DKC.ink2,legendFontFace:DK_BODY,showTitle:false,showPercent:false,showValue:false,showLabel:false,dataBorder:{pt:2,color:DKC.surf}});
        else if(it.type==='evo'){
          const png=await dkSvgPng(dkChartSvg(it),Math.round(it.w*PX),Math.round(it.h*PX));
          if(png)sl.addImage({data:png,x:it.x,y:it.y,w:it.w,h:it.h});
          else sl.addChart([{type:pres.charts.BAR,data:[{name:'Impressions',labels:it.labels.map((l,i)=>`${l} · ${pctFmt(it.rates[i])}`),values:it.impressions}],options:{chartColors:[DKC.orange],barGapWidthPct:90}},{type:pres.charts.LINE,data:[{name:'Interactions',labels:it.labels.map((l,i)=>`${l} · ${pctFmt(it.rates[i])}`),values:it.interactions}],options:{chartColors:[DKC.lime],lineSize:3,lineDataSymbolSize:9,secondaryValAxis:true,secondaryCatAxis:true}}],{x:it.x,y:it.y,w:it.w,h:it.h,showLegend:true,legendPos:'b',legendFontSize:10,valAxes:[{showValAxisTitle:false,valAxisLabelColor:DKC.orange,valAxisLabelFormatCode:'#,##0',valGridLine:{color:DKC.line,style:'dash',size:0.75}},{showValAxisTitle:false,valAxisLabelColor:DKC.limeDark,valGridLine:{style:'none'}}],catAxes:[{catAxisLabelColor:DKC.ink2,catAxisLabelFontSize:10},{catAxisHidden:true}]});
        }
      }
    }
  }
  const name=opts.fileName||`Bilan_LinkedIn_${new Date().toISOString().slice(0,10)}.pptx`;
  if(opts.returnPres)return pres;
  await pres.writeFile({fileName:name});
  return name;
}

/* ---------- PDF (chaque diapo de l'aperçu est « photographiée » puis assemblée) ---------- */
async function deckPdf(s,opts={}){
  const specs=deckSpecs(s);
  const {jsPDF}=window.jspdf;
  const doc=new jsPDF({orientation:'landscape',unit:'px',format:[1280,720],hotfixes:['px_scaling']});
  const host=document.createElement('div');host.style.cssText='position:fixed;left:-20000px;top:0;width:1280px;height:720px;overflow:hidden';document.body.appendChild(host);
  try{
    if(document.fonts&&document.fonts.ready)await document.fonts.ready;
    for(let i=0;i<specs.length;i++){
      host.innerHTML=dkSlideHtml(specs[i]);
      const el=host.firstChild;
      await Promise.all([...el.querySelectorAll('img')].map(im=>im.complete?1:new Promise(r=>{im.onload=im.onerror=r;})));
      const cv=await html2canvas(el,{scale:opts.scale||1.6,backgroundColor:'#'+specs[i].bg,useCORS:true,logging:false});
      if(i)doc.addPage([1280,720],'landscape');
      doc.addImage(cv.toDataURL('image/jpeg',0.92),'JPEG',0,0,1280,720);
      if(opts.onProgress)opts.onProgress(i+1,specs.length);
    }
  }finally{host.remove();}
  const name=opts.fileName||`Bilan_LinkedIn_${new Date().toISOString().slice(0,10)}.pdf`;
  if(opts.returnBlob)return doc.output('blob');
  doc.save(name);return name;
}

/* ---------- onglet ---------- */
let deckSpecsCur=[];
function deckSpecsPreview(s){dkPreview=true;try{return deckSpecs(s);}finally{dkPreview=false;}}
function renderDeck(liveS,p){
  if(!deckSnap&&isAdmin&&liveS.length)deckTakeSnap();
  const s=deckPosts();
  $('#head').innerHTML=`<div style="display:grid;gap:4px"><span class="eyebrow">Présentation · Bilan LinkedIn.</span><h1>Présentation</h1></div>`;
  deckSpecsCur=deckSpecsPreview(s);
  const D=deckDefaults(s);
  const cards=deckSpecsCur.map((sp,i)=>`<section class="card deck-slide" data-slide="${sp.id}" data-keys="${esc(sp.fields.map(f=>f.key).join(','))}">
    <div class="deck-prev" data-prev="${sp.id}" data-play="${i}" title="Cliquer pour présenter à partir de cette diapo">${dkPrevHtml(sp)}</div>
    <div class="deck-fields"><h3>${i+1}. ${esc(sp.title)}</h3>${sp.fields.map(f=>{const v=deckDraft[f.key]!==undefined?deckDraft[f.key]:(deckNotes[f.key]!==undefined?deckNotes[f.key]:(D[f.key]||''));
      return isAdmin?`<label class="deck-f">${esc(f.label)}<textarea data-deck="${esc(f.key)}" rows="${f.rows}">${esc(v)}</textarea><button type="button" class="deck-reset" data-reset="${esc(f.key)}" ${v===(D[f.key]||'')?'hidden':''}>↺ Remettre le texte proposé</button></label>`
        :'';}).join('')}${isAdmin?`<div class="deck-actions" hidden><span class="deck-pending-badge">Modifications non validées</span><button type="button" class="pbtn solid" data-validate="${sp.id}">Valider</button><button type="button" class="pbtn" data-cancel="${sp.id}">Annuler</button></div><div class="deck-layout" data-layout="${sp.id}">${dkLayoutHtml(sp)}</div>`:'<p class="muted">Connecte-toi pour modifier les textes.</p>'}</div></section>`).join('');
  const retours=isAdmin?`<section class="card deck-slide"><div class="deck-fields" style="grid-column:1/-1"><h3>Retours directs (optionnel)</h3><span class="muted">Ajoute des captures de messages ou de commentaires reçus : une diapo « Retours directs » apparaît dans la présentation (4 images maximum).</span>
    <div class="deck-imgs">${deckImgs.map((src,i)=>`<div class="deck-img"><img src="${src}" alt=""><button type="button" class="pbtn" data-img-del="${i}">Retirer</button></div>`).join('')}</div>
    ${deckImgs.length<4?`<label class="pbtn" for="deck-img-file">+ Ajouter une capture</label><input type="file" id="deck-img-file" accept="image/*" multiple hidden>`:''}</div></section>`:'';
  $('#main').innerHTML=`<div style="display:grid;gap:18px">
    <section class="card deck-head"><div><h2>Présentation</h2><span class="muted">${deckSpecsCur.length} diapos · ${deckSnap?`stats du ${new Date(deckSnap.at).toLocaleString('fr-BE',{day:'numeric',month:'long',hour:'2-digit',minute:'2-digit'})}`:'stats en direct'}</span>${deckSnap&&deckStale()?`<br><b class="deck-stale">Le bilan a changé depuis${isAdmin?' : clique sur « Mettre à jour les stats »':''}.</b>`:''}</div>
    <div class="deck-btns">${isAdmin?`<button type="button" class="pbtn${deckSnap&&deckStale()?' solid':''}" id="deck-upd">Mettre à jour les stats</button>`:''}<button type="button" class="pbtn solid" id="deck-play-btn">Lancer la présentation</button><button type="button" class="pbtn solid" id="deck-pdf">Télécharger en PDF</button><button type="button" class="pbtn" id="deck-dl">Télécharger en PowerPoint (.pptx)</button></div></section>
    ${isAdmin?`<section class="card deck-mode"><label class="deck-switch"><input type="checkbox" id="deck-validate" ${deckValidate?'checked':''}><span>Valider les modifications avant de les appliquer</span></label><span class="deck-pending" id="deck-pending" hidden></span><span class="deck-btns"><button type="button" class="pbtn solid" id="deck-val-all" hidden>Tout valider</button><button type="button" class="pbtn" id="deck-cancel-all" hidden>Tout annuler</button></span></section>`:''}
    <div id="deck-msg" class="muted" role="status" hidden></div>${cards}${retours}</div>`;
  dkFit();
  dkBindLayout();
  let tm;
  const dflt=k=>String(D[k]||''),saved=k=>deckNotes[k]!==undefined?deckNotes[k]:dflt(k);
  $('#main').querySelectorAll('[data-deck]').forEach(ta=>{
    const k=ta.dataset.deck,rb=ta.parentElement.querySelector('.deck-reset');
    ta.addEventListener('input',()=>{
      if(deckValidate){if(ta.value===saved(k))delete deckDraft[k];else deckDraft[k]=ta.value;dkRefresh(k);dkState();}
      else{deckNotes[k]=ta.value;dkRefresh(k);clearTimeout(tm);tm=setTimeout(saveDeck,400);}
      rb.hidden=ta.value===dflt(k);});
    ta.addEventListener('blur',()=>{if(!deckValidate)saveDeck();});});
  $('#main').querySelectorAll('[data-reset]').forEach(b=>b.addEventListener('click',()=>{const k=b.dataset.reset;
    if(deckValidate){if(saved(k)===dflt(k))delete deckDraft[k];else deckDraft[k]=dflt(k);}else{delete deckNotes[k];saveDeck();}
    render();}));
  const slideKeys=id=>(document.querySelector(`[data-slide="${id}"]`).dataset.keys||'').split(',');
  const applyKeys=keys=>{keys.forEach(k=>{if(deckDraft[k]===undefined)return;const v=deckDraft[k];if(v.trim()===dflt(k).trim())delete deckNotes[k];else deckNotes[k]=v;delete deckDraft[k];});saveDeck();};
  const dropKeys=keys=>keys.forEach(k=>delete deckDraft[k]);
  const note=t=>{const m=$('#deck-msg');m.hidden=false;m.textContent=t;};
  $('#main').querySelectorAll('[data-validate]').forEach(b=>b.addEventListener('click',()=>{applyKeys(slideKeys(b.dataset.validate));render();note('Modifications validées : elles sont maintenant dans la présentation, le PDF et le PowerPoint.');}));
  $('#main').querySelectorAll('[data-cancel]').forEach(b=>b.addEventListener('click',()=>{dropKeys(slideKeys(b.dataset.cancel));render();}));
  const va=$('#deck-val-all');if(va)va.addEventListener('click',()=>{applyKeys(Object.keys(deckDraft));render();note('Toutes les modifications sont validées.');});
  const ca=$('#deck-cancel-all');if(ca)ca.addEventListener('click',()=>{deckDraft={};render();});
  const sw=$('#deck-validate');if(sw)sw.addEventListener('change',()=>{deckValidate=sw.checked;try{localStorage.setItem('li-deck-validate',deckValidate?'1':'0');}catch(e){}if(!deckValidate&&dkPending())applyKeys(Object.keys(deckDraft));render();});
  dkState();
  $('#main').querySelectorAll('[data-img-del]').forEach(b=>b.addEventListener('click',()=>{deckImgs.splice(+b.dataset.imgDel,1);saveDeckImgs();render();}));
  const fi=$('#deck-img-file');if(fi)fi.addEventListener('change',async e=>{for(const f of [...e.target.files]){if(deckImgs.length>=4)break;const d=await dkShrink(f);if(d)deckImgs.push(d);}saveDeckImgs();render();});
  const up=$('#deck-upd');if(up)up.addEventListener('click',()=>{deckTakeSnap();render();const m=$('#deck-msg');m.hidden=false;m.textContent=`Statistiques mises à jour d’après le bilan (${deckSnap.posts.length} post${deckSnap.posts.length>1?'s':''}).`;});
  $('#deck-play-btn').addEventListener('click',()=>deckPlay(0));
  $('#main').querySelectorAll('[data-play]').forEach(b=>b.addEventListener('click',e=>{if(e.target.closest('.dk-edit'))return;deckPlay(+b.dataset.play);}));
  $('#deck-dl').addEventListener('click',deckDownload);$('#deck-pdf').addEventListener('click',deckDownloadPdf);
}
// badges « non validé » et boutons Tout valider / Tout annuler
function dkState(){
  document.querySelectorAll('[data-slide]').forEach(c=>{const p=(c.dataset.keys||'').split(',').some(k=>deckDraft[k]!==undefined);c.classList.toggle('pending',p);const a=c.querySelector('.deck-actions');if(a)a.hidden=!p;});
  const n=dkPending(),t=$('#deck-pending'),va=$('#deck-val-all'),ca=$('#deck-cancel-all');
  if(t){t.hidden=!n;t.textContent=n?`${n} modification${n>1?'s':''} non validée${n>1?'s':''}`:'';}
  if(va)va.hidden=!n;if(ca)ca.hidden=!n;
}
// aperçu d'une diapo (+ calque d'édition si on modifie sa mise en page)
function dkEditHtml(sp){
  return `<div class="dk-edit">${sp.groups.filter(g=>!g.hidden).map(g=>`<div class="dk-box" tabindex="0" data-g="${esc(g.name)}" role="button" aria-label="${esc(g.label)} : flèches pour déplacer, Suppr pour retirer" title="${esc(g.label)}" style="left:${dkPx(g.box.x)}px;top:${dkPx(g.box.y)}px;width:${dkPx(g.box.w)}px;height:${dkPx(g.box.h)}px"><span class="dk-tag">${esc(g.label)}</span><button type="button" class="dk-x" data-rm="${esc(g.name)}" aria-label="Retirer : ${esc(g.label)}">✕</button></div>`).join('')}</div>`;
}
function dkPrevHtml(sp){return dkSlideHtml(sp)+(dkEditId===sp.id?dkEditHtml(sp):'');}
function dkLayoutHtml(sp){
  const editing=dkEditId===sp.id,hidden=sp.groups.filter(g=>g.hidden),custom=Object.keys(deckLayout[sp.id]||{}).length;
  return `<div class="deck-layout-bar"><button type="button" class="pbtn${editing?' solid':''}" data-edit="${sp.id}">${editing?'Terminer la mise en page':'Modifier la mise en page'}</button>${custom?`<button type="button" class="pbtn" data-layout-reset="${sp.id}">Rétablir l’original</button>`:''}</div>`
    +(editing?'<p class="muted deck-help">Glisse un bloc pour le déplacer (ou clique dessus puis utilise les flèches du clavier). ✕ ou Suppr pour le retirer.</p>':'')
    +(hidden.length?`<p class="deck-hidden">Retirés : ${hidden.map(g=>`<button type="button" class="deck-restore" data-restore="${esc(g.name)}">${esc(g.label)} ↺</button>`).join(' ')}</p>`:'');
}
function dkCardRefresh(id,focusG){
  const specs=deckSpecsPreview(deckPosts()),i=specs.findIndex(x=>x.id===id),sp=specs[i],card=document.querySelector(`[data-slide="${id}"]`);
  if(!sp||!card)return;deckSpecsCur[i]=sp;
  card.querySelector('.deck-prev').innerHTML=dkPrevHtml(sp);
  const lay=card.querySelector('.deck-layout');if(lay)lay.innerHTML=dkLayoutHtml(sp);
  dkFit();
  if(focusG){const b=card.querySelector(`.dk-box[data-g="${focusG}"]`);if(b)b.focus();}
}
function dkMoveGroup(id,name,dx,dy){
  const sp=deckSpecsPreview(deckPosts()).find(x=>x.id===id),g=sp&&sp.groups.find(x=>x.name===name);if(!g||!g.box)return false;
  const r=v=>Math.round(v*1000)/1000;
  dx=Math.max(-g.box.x,Math.min(DK_W-g.box.w-g.box.x,dx));dy=Math.max(-g.box.y,Math.min(DK_H-g.box.h-g.box.y,dy));
  if(!dx&&!dy)return false;
  const o=(deckLayout[id]=deckLayout[id]||{}),cur=o[name]||{};o[name]={...cur,dx:r((cur.dx||0)+dx),dy:r((cur.dy||0)+dy)};saveLayout();return true;
}
function dkSetHidden(id,name,hide){
  const o=(deckLayout[id]=deckLayout[id]||{}),cur=o[name]||{};
  if(hide)o[name]={...cur,hide:true};else{const n={...cur};delete n.hide;if(n.dx||n.dy)o[name]=n;else delete o[name];}
  if(!Object.keys(o).length)delete deckLayout[id];saveLayout();
}
function dkBindLayout(){
  const main=$('#main');if(main.dataset.dkBound)return;main.dataset.dkBound='1';
  let drag=null;const STEP=0.05;
  const idOf=el=>el.closest('[data-slide]').dataset.slide;
  main.addEventListener('click',e=>{
    const ed=e.target.closest('[data-edit]');
    if(ed){const id=ed.dataset.edit,old=dkEditId;dkEditId=old===id?null:id;if(old&&old!==id)dkCardRefresh(old);dkCardRefresh(id);return;}
    const rm=e.target.closest('[data-rm]');if(rm){const id=idOf(rm);dkSetHidden(id,rm.dataset.rm,true);dkCardRefresh(id);return;}
    const rs=e.target.closest('[data-restore]');if(rs){const id=idOf(rs);dkSetHidden(id,rs.dataset.restore,false);dkCardRefresh(id);return;}
    const rl=e.target.closest('[data-layout-reset]');if(rl){const id=rl.dataset.layoutReset;delete deckLayout[id];saveLayout();dkCardRefresh(id);return;}
  });
  main.addEventListener('pointerdown',e=>{
    const b=e.target.closest('.dk-box');if(!b||e.target.closest('.dk-x'))return;
    const card=b.closest('[data-slide]'),k=card.querySelector('.deck-prev').clientWidth/1280;
    drag={b,id:card.dataset.slide,name:b.dataset.g,k,sx:e.clientX,sy:e.clientY,dx:0,dy:0};
    try{b.setPointerCapture(e.pointerId);}catch(_){}b.classList.add('dragging');e.preventDefault();b.focus();});
  main.addEventListener('pointermove',e=>{if(!drag)return;drag.dx=(e.clientX-drag.sx)/drag.k;drag.dy=(e.clientY-drag.sy)/drag.k;drag.b.style.transform=`translate(${drag.dx}px,${drag.dy}px)`;});
  const end=e=>{if(!drag)return;const d=drag;drag=null;
    const snap=v=>Math.round(v/PX/STEP)*STEP;
    if(e.type==='pointerup'&&dkMoveGroup(d.id,d.name,snap(d.dx),snap(d.dy)))dkCardRefresh(d.id,d.name);else dkCardRefresh(d.id,d.name);};
  main.addEventListener('pointerup',end);main.addEventListener('pointercancel',end);
  main.addEventListener('keydown',e=>{
    const b=e.target.closest&&e.target.closest('.dk-box');if(!b||e.target.closest('.dk-x'))return;
    const id=idOf(b),nm=b.dataset.g,st=e.shiftKey?0.25:STEP;
    const mv={ArrowLeft:[-st,0],ArrowRight:[st,0],ArrowUp:[0,-st],ArrowDown:[0,st]}[e.key];
    if(mv){e.preventDefault();if(dkMoveGroup(id,nm,mv[0],mv[1]))dkCardRefresh(id,nm);}
    else if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();dkSetHidden(id,nm,true);dkCardRefresh(id);}
  });
}
// remet à jour l'aperçu de la diapo qui contient le champ modifié
function dkRefresh(key){
  const s=deckPosts();const specs=deckSpecsPreview(s);
  specs.forEach((sp,i)=>{if(sp.fields.some(f=>f.key===key)){const box=document.querySelector(`[data-prev="${sp.id}"]`);if(box){box.innerHTML=dkPrevHtml(sp);dkFit();}deckSpecsCur[i]=sp;}});
}
function dkFit(){document.querySelectorAll('.deck-prev').forEach(b=>{const k=b.clientWidth/1280;b.querySelectorAll('.dk-slide,.dk-edit').forEach(el=>{el.style.transform=`scale(${k})`;});});}
window.addEventListener('resize',()=>{if(typeof tab!=='undefined'&&tab==='deck')dkFit();});
async function dkShrink(file){
  try{const url=await new Promise((res,rej)=>{const f=new FileReader();f.onload=()=>res(f.result);f.onerror=rej;f.readAsDataURL(file);});
    const img=await new Promise((res,rej)=>{const i=new Image();i.onload=()=>res(i);i.onerror=rej;i.src=url;});
    const k=Math.min(1,1000/img.width),c=document.createElement('canvas');c.width=Math.round(img.width*k);c.height=Math.round(img.height*k);
    const g=c.getContext('2d');g.fillStyle='#fff';g.fillRect(0,0,c.width,c.height);g.drawImage(img,0,0,c.width,c.height);return c.toDataURL('image/jpeg',0.8);}catch(e){return null;}
}
async function dkRun(label,btnId,fn){
  const msg=$('#deck-msg'),btns=document.querySelectorAll('#deck-dl,#deck-pdf');
  btns.forEach(b=>b.disabled=true);msg.hidden=false;msg.textContent=label;
  try{const name=await fn(m=>{msg.textContent=m;});msg.textContent=`« ${name} » téléchargé.${dkPending()?` Attention : ${dkPending()} modification${dkPending()>1?'s':''} non validée${dkPending()>1?'s':''} ne ${dkPending()>1?'sont':'est'} pas incluse${dkPending()>1?'s':''}.`:''}`;}
  catch(e){msg.textContent='Impossible de créer le fichier : '+(e&&e.message||e);}
  btns.forEach(b=>b.disabled=false);
}
function deckDownload(){
  if(typeof PptxGenJS==='undefined'){const m=$('#deck-msg');m.hidden=false;m.textContent='La librairie PowerPoint n’a pas pu se charger — vérifie ta connexion et recharge la page.';return;}
  dkRun('Création du PowerPoint…','deck-dl',()=>deckBuild(PptxGenJS,deckPosts()));
}
function deckDownloadPdf(){
  if(typeof html2canvas==='undefined'||!window.jspdf){const m=$('#deck-msg');m.hidden=false;m.textContent='Les librairies PDF n’ont pas pu se charger — vérifie ta connexion et recharge la page.';return;}
  dkRun('Création du PDF…','deck-pdf',say=>deckPdf(deckPosts(),{onProgress:(i,n)=>say(`Création du PDF… diapo ${i}/${n}`)}));
}

/* ---------- mode présentation (plein écran, sans télécharger) ---------- */
function deckPlay(start){
  if(document.getElementById('deck-play'))return;
  if(dkPending()){const m=document.getElementById('deck-msg');if(m){m.hidden=false;m.textContent=`Le diaporama montre la version validée : ${dkPending()} modification${dkPending()>1?'s':''} non validée${dkPending()>1?'s':''} ne ${dkPending()>1?'sont':'est'} pas incluse${dkPending()>1?'s':''}.`;}}
  const specs=deckSpecs(deckPosts());if(!specs.length)return;
  let i=Math.max(0,Math.min(start||0,specs.length-1)),hideTm;
  const ov=document.createElement('div');ov.id='deck-play';ov.tabIndex=-1;ov.setAttribute('role','dialog');ov.setAttribute('aria-label','Présentation');
  ov.innerHTML='<div class="dp-stage"></div><div class="dp-ui"><button type="button" data-dp="prev" aria-label="Diapo précédente">‹</button><span class="dp-count" aria-live="polite"></span><button type="button" data-dp="next" aria-label="Diapo suivante">›</button><button type="button" data-dp="close" aria-label="Quitter la présentation">✕</button></div>';
  document.body.appendChild(ov);document.body.classList.add('dp-open');
  const stage=ov.querySelector('.dp-stage');
  const fit=()=>{const k=Math.min(innerWidth/1280,innerHeight/720),sl=stage.firstElementChild;if(sl){sl.style.transform=`scale(${k})`;sl.style.left=((innerWidth-1280*k)/2)+'px';sl.style.top=((innerHeight-720*k)/2)+'px';}};
  const show=()=>{stage.innerHTML=dkSlideHtml(specs[i]);ov.querySelector('.dp-count').textContent=`${i+1} / ${specs.length}`;ov.querySelector('[data-dp="prev"]').disabled=i===0;ov.querySelector('[data-dp="next"]').disabled=i===specs.length-1;fit();};
  const go=d=>{const n=Math.max(0,Math.min(specs.length-1,i+d));if(n!==i){i=n;show();}};
  const wake=()=>{ov.classList.remove('dp-hide');clearTimeout(hideTm);hideTm=setTimeout(()=>ov.classList.add('dp-hide'),2500);};
  let closed=false;
  const close=()=>{if(closed)return;closed=true;clearTimeout(hideTm);document.removeEventListener('keydown',key,true);removeEventListener('resize',fit);document.removeEventListener('fullscreenchange',fs);ov.remove();document.body.classList.remove('dp-open');if(document.fullscreenElement)document.exitFullscreen().catch(()=>{});};
  const fs=()=>{if(!document.fullscreenElement)close();};
  const key=e=>{
    const k=e.key;
    if(['ArrowRight','ArrowDown','PageDown',' ','Enter'].includes(k)){go(1);}
    else if(['ArrowLeft','ArrowUp','PageUp','Backspace'].includes(k)){go(-1);}
    else if(k==='Home'){i=0;show();}else if(k==='End'){i=specs.length-1;show();}
    else if(k==='Escape'){close();}else return;
    e.preventDefault();e.stopPropagation();wake();};
  document.addEventListener('keydown',key,true);addEventListener('resize',fit);document.addEventListener('fullscreenchange',fs);
  ov.addEventListener('mousemove',wake);
  ov.addEventListener('click',e=>{const b=e.target.closest('[data-dp]');if(b){const a=b.dataset.dp;if(a==='prev')go(-1);else if(a==='next')go(1);else close();return;}go(e.clientX<innerWidth/3?-1:1);wake();});
  let sx=null;ov.addEventListener('touchstart',e=>{sx=e.touches[0].clientX;},{passive:true});
  ov.addEventListener('touchend',e=>{if(sx===null)return;const dx=e.changedTouches[0].clientX-sx;sx=null;if(Math.abs(dx)>50){go(dx<0?1:-1);e.preventDefault();}});
  show();wake();ov.focus();
  if(ov.requestFullscreen)ov.requestFullscreen().catch(()=>{});
}
