/* Onglet « Présentation » : 7-8 diapos (même trame que l'exemple de l'ancienne stagiaire), textes éditables,
   aperçu dans la page, export PowerPoint (.pptx) et PDF.
   Une seule description des diapos (deckSpecs) → deux rendus : HTML (aperçu + PDF) et PptxGenJS (.pptx).
   Utilise les helpers de script.js (fmt, pctFmt, rate, titleOf, sorted, monthlyGroups, frLoc…), appelés à l'exécution. */

let deckNotes={},deckImgs=[];
try{deckNotes=JSON.parse(localStorage.getItem('li-deck')||'{}')||{};}catch(e){}
try{deckImgs=JSON.parse(localStorage.getItem('li-deck-imgs')||'[]')||[];}catch(e){}
function saveDeck(){try{localStorage.setItem('li-deck',JSON.stringify(deckNotes));}catch(e){}if(db){db.doc('cal/plan').set({deck:deckNotes},{merge:true}).catch(()=>{});}}
function saveDeckImgs(){try{localStorage.setItem('li-deck-imgs',JSON.stringify(deckImgs));}catch(e){}if(db){db.doc('cal/plan').set({deckImgs},{merge:true}).catch(()=>{});}}

const DKC={brand:'5C0530',orange:'FF3D00',peri:'7280F0',lime:'B9E27A',pink:'F9C0E6',bg:'FDFAE8',surf:'FFFEF6',surf2:'F3EED6',line:'E9E2C6',ink2:'6B5360',ink3:'9A8A90',good:'2E7D4F',bad:'D23A0E',periSoft:'E3E6FC',limeDark:'7BAF3A',white:'FFFFFF'};
const DK_HEAD='Georgia',DK_BODY='Arial';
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
const dkTitle=p=>dkNorm(titleOf(p));
const dkRuns=str=>String(str).split('**').map((t,i)=>({t,b:i%2===1})).filter(r=>r.t!=='');
const dkK=v=>v>=1000?(v/1000).toLocaleString('fr-BE',{maximumFractionDigits:1})+' K':String(Math.round(v));

/* ---------- données ---------- */
function deckTotals(s){return s.reduce((a,x)=>{for(const k of Object.keys(a))a[k]+=x[k]||0;return a;},{impressions:0,reached:0,engagements:0,profileViews:0,followers:0,reactions:0,comments:0,reposts:0});}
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
  const aud=deckAudCum(s,tot);
  const sect=(aud['Secteur']||[]).slice(0,2).map(x=>frInd(x[0])).join(' et ');
  const loc=(aud['Localisation']||[])[0],comp=(aud['Entreprise']||[])[0];
  const share=l=>{const t=(l||[]).slice(0,5).reduce((a,x)=>a+x[1],0)||1;return Math.round(l[0][1]/t*1000)/10;}; // même base que les graphiques (top 5 = 100 %)
  const months=monthlyGroups(s),bestMonth=[...months].sort((a,b)=>b.impressions-a.impressions)[0];
  const topRate=[...s].filter(x=>x.impressions>=300).sort((a,b)=>rate(b)-rate(a))[0];
  const perPost=n?Math.round(tot.impressions/n):0;
  return {
    'obj-title':'Raconter mon quotidien chez Publicis pour donner envie aux futurs talents',
    'obj-1':'**Visibilité** : montrer à quoi ressemble vraiment une semaine en agence (spoiler : il y a du chocolat chaud)',
    'obj-2':'**Authenticité** : des posts sincères, avec mes mots, sans langue de bois',
    'obj-3':'**Réseau** : étudiants, reconvertis, juniors et pros du digital, ceux que j’aurais aimé croiser avant d’arriver',
    'vis-title':'Des posts qui voyagent, semaine après semaine',
    'vis-intro':`En **${n} semaines** de posts : **${fmt(tot.impressions)} impressions**, dont **${fmt(tot.reached)} personnes touchées**. Pas mal pour une stagiaire qui a commencé par un « I’m thrilled to share… »`,
    'vis-bullets':[
      `Ça voyage bien${top?` : record à ${fmt(top.impressions)} impressions pour « ${dkTrunc(dkTitle(top),40)} »`:''}.`,
      `${fmt(tot.engagements)} interactions : les gens ne font pas que passer, ils réagissent et ils m’écrivent.`,
      'Un témoignage de stagiaire, sincère et sans filtre, qui montre la vraie vie chez Publicis Groupe Belgium.'].join('\n'),
    'mois-title':'Mois par mois',
    'mois-text':bestMonth?`**${bestMonth.label}** est le mois fort avec ${fmt(bestMonth.impressions)} impressions. Ensuite, c’est la régularité qui fait le job : environ ${fmt(perPost)} impressions par post et ${pctFmt(rate(tot))} d’engagement.`:'',
    'posts-title':'Tous les posts, semaine par semaine',
    'posts-text':top?`« ${dkTrunc(dkTitle(top),50)} » est en tête avec ${fmt(top.impressions)} impressions.${topRate&&topRate!==top?` Le plus engageant : « ${dkTrunc(dkTitle(topRate),40)} » (${pctFmt(rate(topRate))}).`:''}`:'',
    'top-title':'Mes 5 meilleurs posts',
    'top-text':'Ce qui marche le mieux : mon histoire, mes coulisses, ma vraie voix. Pas de jargon, juste du vécu. C’est ce qui donne envie de nous rejoindre.',
    'aud-title':'Une audience qui colle à la cible',
    'aud-text':`Un bon mix de profils marketing et digital${sect?` (${sect} en tête côté secteurs)`:''}${loc?`, très ancré en ${frLoc(loc[0])}`:''}.${comp&&share(aud['Entreprise'])>=50?` Beaucoup de collègues me lisent (${share(aud['Entreprise']).toLocaleString('fr-BE')} % des entreprises du top 5) : la prochaine étape, c’est d’aller chercher encore plus d’étudiants.`:''}`,
    'retours-title':'Des retours directs',
    'retours-text':'Ce que je préfère : quand quelqu’un m’écrit après un post. Quelques messages et commentaires reçus.',
    'concl-title':'Conclusion',
    'concl-bullets':[
      `Objectif visibilité atteint : ${fmt(tot.impressions)} impressions en ${n} semaines.`,
      `${fmt(tot.engagements)} interactions et ${fmt(tot.followers)} nouveaux abonnés : la communauté répond présent.`,
      'Mes meilleurs posts sont ceux où je raconte vraiment mon quotidien. C’est la ligne à garder.',
      'Prochaine étape : parler GEO et IA, et aller chercher les étudiants.'].join('\n'),
    'concl-quote':'Ces posts n’ont pas seulement donné de la visibilité à l’agence : ils montrent qui on est, accueillants, curieux et pas du tout ennuyeux.'
  };
}

/* ---------- décor ---------- */
let dkStripeCache=null;
function dkStripes(){
  if(dkStripeCache!==null)return dkStripeCache||null;
  try{
    if(typeof document==='undefined'){dkStripeCache=false;return null;}
    const S=192,w=Math.round(2.6*S),h=Math.round(DK_H*S),c=document.createElement('canvas');c.width=w;c.height=h;const g=c.getContext('2d');
    g.fillStyle='#'+DKC.pink;const period=0.85*S,band=0.5*S;
    for(let x=-h;x<w+h;x+=period){g.beginPath();g.moveTo(x,h);g.lineTo(x+band,h);g.lineTo(x+band+h,0);g.lineTo(x+h,0);g.closePath();g.fill();}
    dkStripeCache=c.toDataURL('image/png');return dkStripeCache;
  }catch(e){dkStripeCache=false;return null;}
}

/* ---------- description des diapos ---------- */
// items : {k:'rect'|'text'|'img'|'chart'|'table', x,y,w,h (pouces)…}
function deckSpecs(s){
  const D=deckDefaults(s),T=key=>{const v=deckNotes[key];return String(v!==undefined?v:(D[key]||'')).trim();};
  const tot=deckTotals(s),months=monthlyGroups(s),avgRate=s.length?s.reduce((a,x)=>a+rate(x),0)/s.length:0;
  const best=[...s].sort((a,b)=>b.impressions-a.impressions);
  const specs=[];
  const stripes=side=>{const src=dkStripes();return src?[{k:'img',src,x:side==='left'?0:DK_W-2.6,y:0,w:2.6,h:DK_H,fit:'fill'}]:[];};
  const logo=side=>({k:'img',src:'publicis-seal.png',x:side==='left'?0.35:side==='content'?10.0:DK_W-0.95,y:DK_H-0.85,w:0.5,h:0.6,fit:'contain'});
  const banner=(x,y,w,h,text,size)=>[{k:'rect',x,y,w,h,fill:DKC.brand},{k:'text',x:x+0.3,y:y+0.1,w:w-0.6,h:h-0.2,text:T(text),s:size||18,b:true,c:DKC.bg,sp:3,va:'middle'}];
  const txt=(o)=>o.text?[Object.assign({k:'text',s:13,c:DKC.brand,f:'b'},o)]:[];
  const add=(id,title,fields,items,bg)=>specs.push({id,title,fields,items:items.flat(Infinity).filter(Boolean),bg:bg||DKC.bg});
  const F=(key,label,rows)=>({key,label,rows:rows||2});

  /* 1 · objectif */
  add('obj','Objectif',[F('obj-title','Titre du bandeau'),F('obj-1','Ligne 1 (**gras** avec deux étoiles)'),F('obj-2','Ligne 2'),F('obj-3','Ligne 3')],[
    stripes('left'),banner(0.9,1.0,6.6,1.9,'obj-title',20),
    [['01','obj-1',3.9],['02','obj-2',4.75],['03','obj-3',5.6]].map(([ic,key,y])=>[
      {k:'text',x:3.9,y,w:0.7,h:0.6,text:ic,s:20,b:true,f:'h',c:DKC.orange,va:'middle'},
      ...txt({x:4.65,y,w:8.1,h:0.6,text:T(key),s:16,va:'middle',c:'111111'})]),
    logo('right')]);

  /* 2 · visibilité */
  {
    const kp=[[fmt(tot.impressions),'Somme des impressions'],[fmt(tot.reached),'Membres touchés'],[fmt(tot.followers),'Nouveaux abonnés'],[pctFmt(rate(tot)),"Taux d'engagement"],[fmt(tot.engagements),'Interactions']];
    const labels=months.map(m=>m.label);
    add('vis','Visibilité',[F('vis-title','Titre du bandeau'),F('vis-intro','Phrase d’introduction',3),F('vis-bullets','Commentaires (une ligne = une puce)',6)],[
      stripes('right'),banner(6.65,0.25,6.45,0.95,'vis-title',17),
      txt({x:0.3,y:0.3,w:6.1,h:1.05,text:T('vis-intro'),s:13,va:'top'}),
      kp.map(([v,l],i)=>[{k:'text',x:0.3+i*2.0,y:1.55,w:1.95,h:0.55,text:v,s:26,b:true,f:'h',c:DKC.brand,va:'middle'},{k:'text',x:0.3+i*2.0,y:2.1,w:1.95,h:0.3,text:l,s:9,c:DKC.ink2}]),
      {k:'text',x:0.3,y:2.65,w:5,h:0.3,text:'Impressions par mois',s:11,b:true,c:DKC.brand},
      {k:'chart',type:'bar',x:0.3,y:2.9,w:4.9,h:1.95,labels,values:months.map(m=>m.impressions),color:DKC.orange},
      {k:'text',x:0.3,y:4.85,w:5,h:0.3,text:'Interactions par mois',s:11,b:true,c:DKC.brand},
      {k:'chart',type:'bar',x:0.3,y:5.1,w:4.9,h:1.9,labels,values:months.map(m=>m.engagements),color:DKC.peri},
      txt({x:5.5,y:3.0,w:4.9,h:3.8,text:T('vis-bullets'),s:13,bullets:true,va:'top',c:'111111'}),
      logo('content')]);
  }

  /* 3 · mois par mois (impressions, interactions, engagement) */
  {
    const rows=[['Mois','Impressions','Interactions','Engagement'],['Total',fmt(tot.impressions),fmt(tot.engagements),pctFmt(avgRate)],...[...months].reverse().map(m=>[m.label,fmt(m.impressions),fmt(m.engagements),pctFmt(rate(m))])];
    add('mois','Mois par mois',[F('mois-title','Titre du bandeau'),F('mois-text','Commentaire sous le tableau',3)],[
      stripes('right'),banner(6.65,0.25,6.45,0.95,'mois-title',17),
      {k:'table',x:0.3,y:1.6,w:9.6,colW:[3.6,2.0,2.0,2.0],rowH:0.5,rows,totalRow:1,fs:15},
      txt({x:0.3,y:Math.min(6.2,1.6+0.5*(rows.length)+0.3),w:9.6,h:0.9,text:T('mois-text'),s:13,c:'111111'}),logo('content')]);
  }

  /* 4 · tous les posts (vision hebdomadaire) */
  {
    const list=[...s].reverse();const rh=Math.max(0.28,Math.min(0.42,4.5/(list.length+2)));
    const rows=[['Post','Impressions','Touchées','Interactions','Engagement','Vues profil'],['Total',fmt(tot.impressions),fmt(tot.reached),fmt(tot.engagements),pctFmt(avgRate),fmt(tot.profileViews)],
      ...list.map(x=>[dkTrunc(dkTitle(x),40),fmt(x.impressions),fmt(x.reached),fmt(x.engagements),pctFmt(rate(x)),fmt(x.profileViews)])];
    add('posts','Tous les posts',[F('posts-title','Titre du bandeau'),F('posts-text','Commentaire sous le tableau',3)],[
      stripes('right'),banner(6.65,0.25,6.45,0.95,'posts-title',16),
      {k:'table',x:0.3,y:1.45,w:10.0,colW:[3.7,1.4,1.2,1.3,1.3,1.1],rowH:rh,rows,totalRow:1,fs:rh<0.34?10:12},
      txt({x:0.3,y:Math.min(6.4,1.45+rh*rows.length+0.25),w:9.8,h:0.8,text:T('posts-text'),s:13,c:'111111'}),logo('content')]);
  }

  /* 5 · 5 meilleurs posts */
  {
    const t5=best.slice(0,5);
    const rows=[['Sujet','Publié le','Impressions','Interactions','Engagement'],...t5.map(x=>[dkTrunc(dkTitle(x),42),dateFr(x.date,{day:'numeric',month:'short'}),fmt(x.impressions),fmt(x.engagements),pctFmt(rate(x))]),
      ['Total',' ',fmt(t5.reduce((a,x)=>a+x.impressions,0)),fmt(t5.reduce((a,x)=>a+x.engagements,0)),pctFmt(t5.length?t5.reduce((a,x)=>a+rate(x),0)/t5.length:0)]];
    add('top','5 meilleurs posts',[F('top-title','Titre du bandeau'),F('top-text','Commentaire',4)],[
      stripes('right'),banner(6.65,0.25,6.45,0.95,'top-title',17),
      {k:'text',x:0.3,y:0.35,w:5.5,h:0.3,text:'Impressions par post',s:11,b:true,c:DKC.brand},
      {k:'chart',type:'hbar',x:0.3,y:0.7,w:5.9,h:2.75,labels:t5.map(x=>dkTrunc(dkTitle(x),30)),values:t5.map(x=>x.impressions),color:DKC.orange},
      txt({x:6.5,y:1.55,w:3.9,h:1.9,text:T('top-text'),s:12,va:'top',c:'111111'}),
      {k:'table',x:0.3,y:3.7,w:10.0,colW:[4.0,1.4,1.5,1.5,1.6],rowH:0.4,rows,totalRow:rows.length-1,fs:12},logo('content')]);
  }

  /* 6 · audience */
  {
    const aud=deckAudCum(s,tot);
    const panels=[['Localisation','Localisation',frLoc],['Niveau hiérarchique','Séniorité',frSen],['Secteur d’activité','Secteur',frInd],['Entreprises touchées','Entreprise',n=>n],['Intitulé du poste','Poste',n=>n]].filter(p=>aud[p[1]]&&aud[p[1]].length);
    const charts=panels.map(([title,k,tr],i)=>{
      const top=aud[k].slice(0,5).map(([n,v])=>[tr(n),v]);const tt=top.reduce((a,x)=>a+x[1],0)||1;const vals=top.map(x=>Math.round(x[1]/tt*1000)/10);
      const w=3.35,col=i<3?i:i-3,row=i<3?0:1;
      return {k:'chart',type:'donut',title,x:0.3+col*w,y:row?4.35:1.65,w:w-0.1,h:2.7,labels:top.map((x,j)=>`${dkTrunc(x[0],24)} · ${vals[j].toLocaleString('fr-BE')} %`),values:vals,colors:DK_PAL.slice(0,top.length)};});
    add('aud','Audience',[F('aud-title','Titre du bandeau'),F('aud-text','Commentaire',4)],[
      stripes('right'),banner(6.65,0.25,6.45,0.95,'aud-title',17),
      txt({x:0.3,y:0.25,w:6.1,h:1.3,text:T('aud-text'),s:11.5,va:'top',c:'111111'}),
      charts,logo('content')]);
  }

  /* 7 · retours directs (seulement si des captures sont ajoutées) */
  if(deckImgs.length){
    const n=deckImgs.length,w=Math.min(4.3,(8.9-(n-1)*0.2)/n);
    add('ret','Retours directs',[F('retours-title','Titre du bandeau'),F('retours-text','Texte d’introduction',3)],[
      stripes('left'),banner(0.45,0.75,6.4,1.3,'retours-title',18),
      txt({x:3.9,y:2.3,w:9.0,h:1.0,text:T('retours-text'),s:15,c:'111111'}),
      deckImgs.map((src,i)=>({k:'img',src,x:3.9+i*(w+0.2),y:3.45,w,h:3.4,fit:'contain'})),logo('right')]);
  }

  /* 8 · conclusion */
  add('concl','Conclusion',[F('concl-title','Titre du bandeau'),F('concl-bullets','Points (une ligne = une puce)',5),F('concl-quote','Phrase de fin',3)],[
    stripes('left'),banner(0.45,0.75,5.4,0.95,'concl-title',20),
    txt({x:3.9,y:2.2,w:8.7,h:3.2,text:T('concl-bullets'),s:16,bullets:true,va:'top',c:'111111'}),
    T('concl-quote')?[{k:'rect',x:3.9,y:5.75,w:0.07,h:0.9,fill:DKC.orange},...txt({x:4.2,y:5.75,w:8.4,h:0.9,text:T('concl-quote'),s:14,i:true,va:'middle',c:'111111'})]:[],
    logo('right')]);

  return specs;
}

/* ---------- rendu HTML (aperçu + PDF) ---------- */
const dkPx=v=>Math.round(v*PX*100)/100;
function dkSvg(w,h,inner){return `<svg width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" xmlns="http://www.w3.org/2000/svg" font-family="Arial,Helvetica,sans-serif">${inner}</svg>`;}
function dkSvgT(x,y,t,o={}){return `<text x="${x}" y="${y}" font-size="${o.s||11}" fill="#${o.c||DKC.ink2}" text-anchor="${o.a||'start'}"${o.b?' font-weight="700"':''}${o.f?` font-family="${o.f}"`:''}${o.rot?` transform="rotate(${o.rot} ${x} ${y})"`:''}>${esc(t)}</text>`;}
function dkChartSvg(c){
  const W=Math.round(c.w*PX),H=Math.round(c.h*PX);let g='';
  if(c.type==='bar'){
    const n=c.labels.length,pl=44,pr=8,pt=20,pb=24,mx=niceMax(Math.max(...c.values,1)),iw=W-pl-pr,ih=H-pt-pb,bw=iw/Math.max(n,1);
    [0,.5,1].forEach(f=>{const y=pt+ih*(1-f);g+=`<line x1="${pl}" x2="${W-pr}" y1="${y}" y2="${y}" stroke="#${DKC.line}" stroke-dasharray="3 3"/>`+dkSvgT(pl-6,y+4,dkK(mx*f),{a:'end',s:10,c:DKC.ink3});});
    c.values.forEach((v,i)=>{const bh=ih*v/mx,x=pl+i*bw+bw*.2,y=pt+ih-bh;
      g+=`<rect x="${x}" y="${y}" width="${bw*.6}" height="${Math.max(bh,0)}" rx="3" fill="#${c.color}"/>`+dkSvgT(x+bw*.3,y-5,fmt(v),{a:'middle',s:10,b:true,c:DKC.brand})+dkSvgT(x+bw*.3,H-8,c.labels[i],{a:'middle',s:10.5,c:DKC.ink2});});
  }else if(c.type==='hbar'){
    const n=c.labels.length,lw=Math.min(W*.42,230),pr=44,rh=H/Math.max(n,1),mx=Math.max(...c.values,1);
    c.values.forEach((v,i)=>{const bw=(W-lw-pr)*v/mx,y=i*rh+rh*.18;
      g+=dkSvgT(lw-8,y+rh*.32+4,c.labels[i],{a:'end',s:11,c:DKC.brand})+`<rect x="${lw}" y="${y}" width="${bw}" height="${rh*.64}" rx="3" fill="#${c.color}"/>`+dkSvgT(lw+bw+6,y+rh*.32+4,dkK(v),{s:11,b:true,c:DKC.brand});});
  }else if(c.type==='donut'){
    const n=c.values.length,tot=c.values.reduce((a,b)=>a+b,0)||1,titleH=c.title?26:0,lh=n*15+4,R=Math.max(20,Math.min(W-16,H-titleH-lh-8)/2),cx=W/2,cy=titleH+R+4,sw=R*.42,rr=R-sw/2,C=2*Math.PI*rr;
    if(c.title)g+=dkSvgT(W/2,16,c.title,{a:'middle',s:13,b:true,c:DKC.brand,f:'Georgia,serif'});
    g+=`<circle cx="${cx}" cy="${cy}" r="${rr}" fill="none" stroke="#${DKC.surf2}" stroke-width="${sw}"/>`;
    let off=0;c.values.forEach((v,i)=>{const len=Math.max(0,C*v/tot-(n>1?2:0));g+=`<circle cx="${cx}" cy="${cy}" r="${rr}" fill="none" stroke="#${c.colors[i]}" stroke-width="${sw}" stroke-dasharray="${len} ${C-len}" stroke-dashoffset="${-off}" transform="rotate(-90 ${cx} ${cy})"/>`;off+=C*v/tot;});
    const ly=cy+R+18;c.labels.forEach((l,i)=>{g+=`<rect x="8" y="${ly+i*15-9}" width="9" height="9" rx="2" fill="#${c.colors[i]}"/>`+dkSvgT(22,ly+i*15,l,{s:10.5,c:DKC.ink2});});
  }
  return dkSvg(W,H,g);
}
function dkTableHtml(it){
  const bd=`1px solid #${DKC.line}`;
  const rows=it.rows.map((r,ri)=>`<tr>${r.map((t,ci)=>{
    const head=ri===0,tot=ri===it.totalRow;
    return `<td style="padding:0 ${dkPx(.1)}px;height:${dkPx(it.rowH)}px;text-align:${ci===0?'left':'right'};${head?`background:#${DKC.brand};color:#${DKC.bg};font-weight:700;`:tot?`background:#${DKC.periSoft};font-weight:700;border-bottom:${bd};`:`border-bottom:${bd};`}">${esc(t)}</td>`;}).join('')}</tr>`).join('');
  return `<table style="position:absolute;left:${dkPx(it.x)}px;top:${dkPx(it.y)}px;width:${dkPx(it.w)}px;border-collapse:collapse;table-layout:fixed;font-size:${it.fs*PX/72}px;color:#${DKC.brand}"><colgroup>${it.colW.map(w=>`<col style="width:${dkPx(w)}px">`).join('')}</colgroup>${rows}</table>`;
}
function dkItemHtml(it){
  const box=`left:${dkPx(it.x)}px;top:${dkPx(it.y)}px;width:${dkPx(it.w)}px;height:${dkPx(it.h)}px`;
  if(it.k==='rect')return `<div style="position:absolute;${box};background:#${it.fill}"></div>`;
  if(it.k==='img')return `<img src="${it.src}" alt="" style="position:absolute;${box};object-fit:${it.fit==='fill'?'fill':'contain'}">`;
  if(it.k==='chart')return `<div style="position:absolute;${box}">${dkChartSvg(it)}</div>`;
  if(it.k==='table')return dkTableHtml(it);
  const fs=(it.s||12)*PX/72,va=it.va==='middle'?'center':it.va==='bottom'?'flex-end':'flex-start';
  const paras=String(it.text).split('\n').map(p=>{
    const runs=dkRuns(p).map(r=>`<span${r.b?' style="font-weight:700"':''}>${esc(r.t)}</span>`).join('')||'&nbsp;';
    return it.bullets?`<div style="display:flex;gap:${dkPx(.14)}px;margin-bottom:${dkPx(.1)}px"><span>•</span><span>${runs}</span></div>`:`<div style="margin-bottom:${dkPx(.06)}px">${runs}</div>`;}).join('');
  return `<div style="position:absolute;${box};display:flex;flex-direction:column;justify-content:${va};text-align:${it.al||'left'};font-size:${fs}px;line-height:1.22;letter-spacing:${(it.sp||0)*PX/72}px;font-family:${it.f==='h'?'Georgia,serif':'Arial,Helvetica,sans-serif'};color:#${it.c||DKC.brand};${it.b?'font-weight:700;':''}${it.i?'font-style:italic;':''}overflow:hidden">${paras}</div>`;
}
const dkSlideHtml=sp=>`<div class="dk-slide" style="background:#${sp.bg}">${sp.items.map(dkItemHtml).join('')}</div>`;

/* ---------- rendu PowerPoint ---------- */
async function dkResolve(src){
  if(/^data:/.test(src))return src;
  try{const r=await fetch(src);const b=await r.blob();return await new Promise(res=>{const f=new FileReader();f.onload=()=>res(f.result);f.readAsDataURL(b);});}catch(e){return null;}
}
async function deckBuild(Pptx,s,opts={}){
  const pres=new Pptx();
  pres.layout='LAYOUT_WIDE';pres.title='Bilan LinkedIn';pres.author='Jelisa Harris';pres.company='Publicis Groupe Belgium';
  const specs=deckSpecs(s),cache={};
  for(const sp of specs){
    const sl=pres.addSlide();sl.background={color:sp.bg};
    for(const it of sp.items){
      if(it.k==='rect')sl.addShape(pres.shapes.RECTANGLE,{x:it.x,y:it.y,w:it.w,h:it.h,fill:{color:it.fill},line:{color:it.fill,width:0}});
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
        else if(it.type==='donut')sl.addChart(pres.charts.DOUGHNUT,[{name:it.title,labels:it.labels,values:it.values}],{x:it.x,y:it.y,w:it.w,h:it.h,holeSize:55,chartColors:it.colors,showLegend:true,legendPos:'b',legendFontSize:9,legendColor:DKC.ink2,legendFontFace:DK_BODY,showTitle:true,title:it.title,titleFontSize:12,titleColor:DKC.brand,titleFontFace:DK_HEAD,showPercent:false,showValue:false,showLabel:false,dataBorder:{pt:2,color:DKC.bg}});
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
function renderDeck(s,p){
  $('#head').innerHTML=`<div style="display:grid;gap:4px"><span class="eyebrow">Présentation · Bilan LinkedIn.</span><h1>Présentation</h1></div>`;
  deckSpecsCur=deckSpecs(s);
  const D=deckDefaults(s);
  const cards=deckSpecsCur.map((sp,i)=>`<section class="card deck-slide" data-slide="${sp.id}">
    <div class="deck-prev" data-prev="${sp.id}">${dkSlideHtml(sp)}</div>
    <div class="deck-fields"><h3>${i+1}. ${esc(sp.title)}</h3>${sp.fields.map(f=>{const v=deckNotes[f.key]!==undefined?deckNotes[f.key]:(D[f.key]||'');
      return isAdmin?`<label class="deck-f">${esc(f.label)}<textarea data-deck="${esc(f.key)}" rows="${f.rows}">${esc(v)}</textarea><button type="button" class="deck-reset" data-reset="${esc(f.key)}" ${deckNotes[f.key]===undefined?'hidden':''}>↺ Remettre le texte proposé</button></label>`
        :'';}).join('')}${isAdmin?'':'<p class="muted">Connecte-toi pour modifier les textes.</p>'}</div></section>`).join('');
  const retours=isAdmin?`<section class="card deck-slide"><div class="deck-fields" style="grid-column:1/-1"><h3>Retours directs (optionnel)</h3><span class="muted">Ajoute des captures de messages ou de commentaires reçus : une diapo « Retours directs » apparaît dans la présentation (4 images maximum).</span>
    <div class="deck-imgs">${deckImgs.map((src,i)=>`<div class="deck-img"><img src="${src}" alt=""><button type="button" class="pbtn" data-img-del="${i}">Retirer</button></div>`).join('')}</div>
    ${deckImgs.length<4?`<label class="pbtn" for="deck-img-file">+ Ajouter une capture</label><input type="file" id="deck-img-file" accept="image/*" multiple hidden>`:''}</div></section>`:'';
  $('#main').innerHTML=`<div style="display:grid;gap:18px">
    <section class="card deck-head"><div><h2>Présentation</h2><span class="muted">${deckSpecsCur.length} diapos · aperçu ci-dessous, textes modifiables</span></div>
    <div class="deck-btns"><button type="button" class="pbtn solid" id="deck-pdf">Télécharger en PDF</button><button type="button" class="pbtn" id="deck-dl">Télécharger en PowerPoint (.pptx)</button></div></section>
    <div id="deck-msg" class="muted" role="status" hidden></div>${cards}${retours}</div>`;
  dkFit();
  let tm;
  $('#main').querySelectorAll('[data-deck]').forEach(ta=>{
    ta.addEventListener('input',()=>{deckNotes[ta.dataset.deck]=ta.value;ta.parentElement.querySelector('.deck-reset').hidden=false;dkRefresh(ta.dataset.deck);clearTimeout(tm);tm=setTimeout(saveDeck,400);});
    ta.addEventListener('blur',saveDeck);});
  $('#main').querySelectorAll('[data-reset]').forEach(b=>b.addEventListener('click',()=>{delete deckNotes[b.dataset.reset];saveDeck();render();}));
  $('#main').querySelectorAll('[data-img-del]').forEach(b=>b.addEventListener('click',()=>{deckImgs.splice(+b.dataset.imgDel,1);saveDeckImgs();render();}));
  const fi=$('#deck-img-file');if(fi)fi.addEventListener('change',async e=>{for(const f of [...e.target.files]){if(deckImgs.length>=4)break;const d=await dkShrink(f);if(d)deckImgs.push(d);}saveDeckImgs();render();});
  $('#deck-dl').addEventListener('click',deckDownload);$('#deck-pdf').addEventListener('click',deckDownloadPdf);
}
// remet à jour l'aperçu de la diapo qui contient le champ modifié
function dkRefresh(key){
  const s=sorted();const specs=deckSpecs(s);
  specs.forEach((sp,i)=>{if(sp.fields.some(f=>f.key===key)){const box=document.querySelector(`[data-prev="${sp.id}"]`);if(box){box.innerHTML=dkSlideHtml(sp);dkFit();}deckSpecsCur[i]=sp;}});
}
function dkFit(){document.querySelectorAll('.deck-prev').forEach(b=>{const k=b.clientWidth/1280;const sl=b.firstElementChild;if(sl)sl.style.transform=`scale(${k})`;});}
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
  try{const name=await fn(m=>{msg.textContent=m;});msg.textContent=`« ${name} » téléchargé.`;}
  catch(e){msg.textContent='Impossible de créer le fichier : '+(e&&e.message||e);}
  btns.forEach(b=>b.disabled=false);
}
function deckDownload(){
  if(typeof PptxGenJS==='undefined'){const m=$('#deck-msg');m.hidden=false;m.textContent='La librairie PowerPoint n’a pas pu se charger — vérifie ta connexion et recharge la page.';return;}
  dkRun('Création du PowerPoint…','deck-dl',()=>deckBuild(PptxGenJS,sorted()));
}
function deckDownloadPdf(){
  if(typeof html2canvas==='undefined'||!window.jspdf){const m=$('#deck-msg');m.hidden=false;m.textContent='Les librairies PDF n’ont pas pu se charger — vérifie ta connexion et recharge la page.';return;}
  dkRun('Création du PDF…','deck-pdf',say=>deckPdf(sorted(),{onProgress:(i,n)=>say(`Création du PDF… diapo ${i}/${n}`)}));
}
