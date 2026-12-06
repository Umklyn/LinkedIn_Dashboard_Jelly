/* Onglet « Présentation » : commentaires éditables par diapo + export PowerPoint (.pptx) avec PptxGenJS.
   Utilise les helpers de script.js (fmt, pctFmt, rate, titleOf, sorted, monthlyGroups, dateFr, isoWeek, frLoc…), appelés à l'exécution. */

let deckNotes={};
try{deckNotes=JSON.parse(localStorage.getItem('li-deck')||'{}')||{};}catch(e){}
function saveDeck(){try{localStorage.setItem('li-deck',JSON.stringify(deckNotes));}catch(e){}if(db){db.doc('cal/plan').set({deck:deckNotes},{merge:true}).catch(()=>{});}}

const DKC={brand:'5C0530',orange:'FF3D00',peri:'7280F0',lime:'B9E27A',pink:'F9C0E6',bg:'FDFAE8',surf:'FFFEF6',surf2:'F3EED6',line:'E9E2C6',ink2:'6B5360',ink3:'9A8A90',good:'2E7D4F',bad:'D23A0E',periSoft:'E3E6FC',limeDark:'7BAF3A'};
const DK_HEAD='Georgia',DK_BODY='Calibri';
const DK_PAL=[DKC.orange,DKC.peri,DKC.lime,DKC.pink,DKC.brand];
const DK_AUD=[['Localisation','Localisation',n=>frLoc(n)],['Niveau hiérarchique','Séniorité',n=>frSen(n)],['Secteur','Secteur',n=>frInd(n)],['Entreprises touchées','Entreprise',n=>n],['Intitulé de poste','Poste',n=>n]];
const dkTrunc=(t,n)=>{t=String(t||'');return t.length>n?t.slice(0,n-1)+'…':t;};
const dkShort=iso=>dateFr(iso,{day:'numeric',month:'short'});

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
function deckDelta(cur,prev,isRate){
  if(prev==null)return {t:'1re semaine',c:DKC.ink3};
  if(isRate){const d=(cur-prev)*100;const t=(d>0?'▲ +':d<0?'▼ −':'= ')+Math.abs(d).toLocaleString('fr-BE',{maximumFractionDigits:1})+' %';return {t,c:Math.abs(d)<.05?DKC.ink3:d>0?DKC.good:DKC.bad};}
  if(!prev)return cur?{t:'▲ nouveau',c:DKC.good}:{t:'=',c:DKC.ink3};
  const d=(cur-prev)/prev;return {t:(d>0?'▲ +':d<0?'▼ −':'= ')+Math.abs(Math.round(d*100))+' %',c:Math.abs(d)<.005?DKC.ink3:d>0?DKC.good:DKC.bad};
}

/* ---------- liste des diapos commentables (même granularité que le bilan) ---------- */
function deckSlides(s){
  const out=[
    {g:"Vue d'ensemble",key:'intro',title:'Couverture',hint:'Mot d’introduction de la présentation'},
    {g:"Vue d'ensemble",key:'bilan',title:'Bilan cumulé',hint:'Chiffres clés, volumes et types d’interactions'},
    {g:"Vue d'ensemble",key:'evo-graph',title:'Évolution mensuelle · graphique',hint:'Impressions et interactions par mois'},
    {g:"Vue d'ensemble",key:'evo-table',title:'Évolution mensuelle · tableau',hint:'Impressions, interactions, engagement par mois'},
    {g:"Vue d'ensemble",key:'posts-table',title:'Tableau des posts',hint:'Vue hebdomadaire : un post par ligne'},
    {g:"Vue d'ensemble",key:'reseau',title:'Dans / hors du réseau',hint:'Part des impressions hors du réseau, post par post'},
    {g:"Vue d'ensemble",key:'audience',title:'Qui a vu les posts · cumulé',hint:'Top 5 par catégorie, sur l’ensemble des posts'}
  ];
  [...s].reverse().forEach(p=>{
    const lbl=`${titleOf(p)} · ${dkShort(p.date)}`;
    out.push({g:'Posts',key:'post-'+p.id,title:lbl,hint:'Résultats du post'});
    out.push({g:'Posts',key:'aud-'+p.id,title:'Qui a vu le post · '+lbl,hint:'Audience du post'});
  });
  return out;
}

/* ---------- onglet ---------- */
function renderDeck(s,p){
  $('#head').innerHTML=`<div style="display:grid;gap:4px"><span class="eyebrow">Présentation · Bilan LinkedIn.</span><h1>Présentation</h1></div>`;
  const slides=deckSlides(s);
  let g='';
  const items=slides.map(x=>{
    const head=x.g!==g?`<h2 class="deck-grp">${esc(x.g)}</h2>`:'';g=x.g;
    const v=deckNotes[x.key]||'';
    return head+`<section class="card deck-item"><div><h3>${esc(x.title)}</h3><span class="muted">${esc(x.hint)}</span></div>${isAdmin
      ?`<textarea data-deck="${esc(x.key)}" rows="2" placeholder="Commentaire affiché sur cette diapo (laisse vide pour ne rien afficher)…" aria-label="Commentaire — ${esc(x.title)}">${esc(v)}</textarea>`
      :(v?`<div class="dview">${esc(v)}</div>`:'<span class="muted">Pas de commentaire.</span>')}</section>`;
  }).join('');
  $('#main').innerHTML=`<div style="display:grid;gap:18px">
    <section class="card deck-head"><div><h2>Présentation PowerPoint</h2><span class="muted">${s.length} post${s.length>1?'s':''} · environ ${deckCount(s)} diapos · les commentaires ci-dessous apparaissent dans la présentation</span></div>
    <button type="button" class="pbtn solid" id="deck-dl">Télécharger le .pptx</button></section>
    <div id="deck-msg" class="muted" role="status" hidden></div>
    ${items}</div>`;
  let tm;
  $('#main').querySelectorAll('[data-deck]').forEach(ta=>{
    ta.addEventListener('input',()=>{deckNotes[ta.dataset.deck]=ta.value;clearTimeout(tm);tm=setTimeout(saveDeck,400);});
    ta.addEventListener('blur',saveDeck);});
  $('#deck-dl').addEventListener('click',deckDownload);
}
function deckCount(s){return 7+s.length*2+Math.max(0,Math.ceil(s.length/9)-1)+s.filter(x=>x.shot).length;}
async function deckDownload(){
  const btn=$('#deck-dl'),msg=$('#deck-msg');
  if(typeof PptxGenJS==='undefined'){msg.hidden=false;msg.textContent='La librairie PowerPoint n’a pas pu se charger — vérifie ta connexion et recharge la page.';return;}
  btn.disabled=true;btn.textContent='Création…';
  try{
    const name=await deckBuild(PptxGenJS,sorted());
    msg.hidden=false;msg.textContent=`« ${name} » téléchargé.`;
  }catch(e){msg.hidden=false;msg.textContent='Impossible de créer la présentation : '+(e&&e.message||e);}
  btn.disabled=false;btn.textContent='Télécharger le .pptx';
}
async function dkImg(url){try{const r=await fetch(url);const b=await r.blob();return await new Promise(res=>{const f=new FileReader();f.onload=()=>res(f.result);f.readAsDataURL(b);});}catch(e){return null;}}

/* ---------- construction du .pptx ---------- */
async function deckBuild(Pptx,s,opts={}){
  const pres=new Pptx();
  pres.layout='LAYOUT_WIDE'; // 13.33 x 7.5 in
  pres.title='Bilan LinkedIn';pres.author='Jelisa Harris';pres.company='Publicis Groupe Belgium';
  pres.defineSlideMaster({title:'BASE',background:{color:DKC.bg},objects:[
    {rect:{x:0,y:0,w:13.33,h:0.12,fill:{color:DKC.brand}}},
    {text:{text:'Bilan LinkedIn · Publicis Groupe Belgium',options:{x:0.6,y:7.08,w:8,h:0.3,fontFace:DK_BODY,fontSize:10,color:DKC.ink3}}}],
    slideNumber:{x:12.2,y:7.08,w:0.6,h:0.3,fontFace:DK_BODY,fontSize:10,color:DKC.ink3,align:'right'}});
  const tot=deckTotals(s),netPct=deckNetPct(s),months=monthlyGroups(s);
  const avgRate=s.length?s.reduce((a,x)=>a+rate(x),0)/s.length:0;
  const first=s[0],last=s[s.length-1];

  const base=(eyebrow,title)=>{
    const sl=pres.addSlide({masterName:'BASE'});
    sl.addText(String(eyebrow||'').toUpperCase(),{x:0.6,y:0.35,w:12.1,h:0.3,fontFace:DK_BODY,fontSize:11,bold:true,color:DKC.orange,charSpacing:2});
    sl.addText(title,{x:0.6,y:0.62,w:12.1,h:0.65,fontFace:DK_HEAD,fontSize:28,bold:true,color:DKC.brand,fit:'shrink'});
    return sl;
  };
  // commentaire éditable (zone de texte PowerPoint) ; renvoie la limite basse du contenu
  const note=(sl,key)=>{
    const t=(deckNotes[key]||'').trim();if(!t)return 6.9;
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE,{x:0.6,y:5.85,w:12.1,h:1.1,fill:{color:DKC.surf2},line:{color:DKC.line,width:1},rectRadius:0.08});
    sl.addText('COMMENTAIRE',{x:0.8,y:5.9,w:3,h:0.25,fontFace:DK_BODY,fontSize:9,bold:true,color:DKC.orange,charSpacing:2});
    sl.addText(t,{x:0.8,y:6.13,w:11.7,h:0.8,fontFace:DK_BODY,fontSize:13,color:DKC.brand,valign:'top',fit:'shrink'});
    return 5.7;
  };
  const kpis=(sl,list,y)=>{
    const n=list.length,w=(12.1-(n-1)*0.15)/n;
    list.forEach((k,i)=>{const x=0.6+i*(w+0.15);
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE,{x,y,w,h:1.3,fill:{color:k.lead?DKC.brand:DKC.surf},line:{color:k.lead?DKC.brand:DKC.line,width:1},rectRadius:0.08});
      sl.addText(k.label,{x:x+0.15,y:y+0.1,w:w-0.3,h:0.3,fontFace:DK_BODY,fontSize:11,color:k.lead?'FDFAE8':DKC.ink2});
      sl.addText(k.val,{x:x+0.15,y:y+0.38,w:w-0.3,h:0.6,fontFace:DK_HEAD,fontSize:28,bold:true,color:k.lead?'FDFAE8':DKC.brand,fit:'shrink'});
      if(k.delta)sl.addText(k.delta.t,{x:x+0.15,y:y+0.95,w:w-0.3,h:0.28,fontFace:DK_BODY,fontSize:11,bold:true,color:k.delta.c});
    });
  };
  const volumes=(sl,items,x,y,w,h)=>{
    sl.addText('Volumes',{x,y,w,h:0.35,fontFace:DK_HEAD,fontSize:16,bold:true,color:DKC.brand});
    sl.addChart(pres.charts.BAR,[{name:'Volumes',labels:items.map(i=>i[0]),values:items.map(i=>i[1])}],{x,y:y+0.35,w,h:h-0.35,barDir:'bar',chartColors:[DKC.orange,DKC.peri,DKC.lime],
      catAxisOrientation:'maxMin',valAxisHidden:true,valGridLine:{style:'none'},catGridLine:{style:'none'},catAxisLabelFontSize:12,catAxisLabelColor:DKC.brand,catAxisLabelFontFace:DK_BODY,
      showValue:true,dataLabelFormatCode:'#,##0',dataLabelFontSize:12,dataLabelColor:DKC.brand,dataLabelPosition:'outEnd',showLegend:false,barGapWidthPct:55});
  };
  const types=(sl,t,x,y,w,h)=>{
    const itx=t.reactions+t.comments+t.reposts;
    sl.addText("Types d'interactions",{x,y,w,h:0.35,fontFace:DK_HEAD,fontSize:16,bold:true,color:DKC.brand});
    if(!itx){sl.addText('Pas d’interaction.',{x,y:y+0.5,w,h:0.4,fontFace:DK_BODY,fontSize:12,color:DKC.ink3});return;}
    const rows=[['Réactions',t.reactions],['Commentaires',t.comments],['Republications',t.reposts]];
    sl.addChart(pres.charts.DOUGHNUT,[{name:'Interactions',labels:rows.map(([n,v])=>`${n} · ${Math.round(v/itx*100)} % (${fmt(v)})`),values:rows.map(r=>r[1])}],
      {x,y:y+0.35,w,h:h-0.35,holeSize:60,chartColors:[DKC.orange,DKC.peri,DKC.lime],showLegend:true,legendPos:'r',legendFontSize:12,legendColor:DKC.brand,legendFontFace:DK_BODY,showPercent:false,showValue:false,showLabel:false,dataBorder:{pt:2,color:DKC.bg}});
    sl.addText([{text:fmt(itx),options:{fontSize:26,bold:true,fontFace:DK_HEAD,color:DKC.brand,breakLine:true}},{text:'au total',options:{fontSize:11,fontFace:DK_HEAD,color:DKC.ink3}}],
      {x:x+0.02,y:y+0.35+(h-0.35)/2-0.45,w:w*0.5,h:0.9,align:'center',valign:'middle'});
  };
  const aud=(sl,d,y,h,merge)=>{
    const items=DK_AUD.map(([t,k,tr])=>{let l=d[k];if(merge&&k==='Entreprise')l=mergeCompanies(l);return [t,l,tr];}).filter(x=>x[1]&&x[1].length);
    if(!items.length){sl.addText('Pas de données démographiques pour ce post.',{x:0.6,y:y+0.3,w:12.1,h:0.5,fontFace:DK_BODY,fontSize:14,color:DKC.ink3});return;}
    const w=Math.min(2.4,12.1/items.length);
    items.forEach(([t,list,tr],i)=>{
      const top=list.slice(0,5).map(([n,v])=>[tr(n),v]);const tt=top.reduce((a,x)=>a+x[1],0)||1;
      const vals=top.map(x=>Math.round(x[1]/tt*1000)/10);
      sl.addChart(pres.charts.DOUGHNUT,[{name:t,labels:top.map((x,j)=>`${dkTrunc(x[0],24)} · ${vals[j].toLocaleString('fr-BE')} %`),values:vals}],
        {x:0.6+i*w,y,w,h,holeSize:55,chartColors:DK_PAL.slice(0,top.length),showLegend:true,legendPos:'b',legendFontSize:8,legendColor:DKC.ink2,legendFontFace:DK_BODY,
         showTitle:true,title:t,titleFontSize:12,titleColor:DKC.brand,titleFontFace:DK_HEAD,showPercent:false,showValue:false,showLabel:false,dataBorder:{pt:2,color:DKC.bg}});
    });
  };
  const table=(sl,rows,colW,y,rowH)=>{
    const bd=[{type:'none'},{type:'none'},{pt:0.75,color:DKC.line},{type:'none'}];
    const cell=(t,o={})=>({text:String(t),options:Object.assign({fontFace:DK_BODY,fontSize:12,color:DKC.brand,border:bd,valign:'middle'},o)});
    const body=rows.map((r,ri)=>r.map((t,ci)=>{
      const al=ci===0?'left':'right';
      if(ri===0)return cell(t,{bold:true,color:'FDFAE8',fill:{color:DKC.brand},align:al,border:[{type:'none'},{type:'none'},{type:'none'},{type:'none'}]});
      if(r.total)return cell(t,{bold:true,fill:{color:DKC.periSoft},align:al});
      return cell(t,{align:al});
    }));
    sl.addTable(body,{x:0.6,y,w:12.1,colW,rowH,margin:[0,8,0,8]});
  };
  const flagTotal=(rows,idx)=>{rows[idx].total=true;return rows;};

  /* 1 · couverture */
  {
    const sl=pres.addSlide({masterName:'BASE'});
    sl.background={color:DKC.brand};
    const seal=await dkImg('publicis-seal.png');
    if(seal)sl.addImage({data:seal,x:0.8,y:0.7,w:1.3,h:1.3});
    sl.addText('BILAN LINKEDIN',{x:0.8,y:2.5,w:11,h:0.4,fontFace:DK_BODY,fontSize:14,bold:true,color:DKC.pink,charSpacing:4});
    sl.addText('Bilan LinkedIn',{x:0.8,y:2.9,w:11.5,h:1.1,fontFace:DK_HEAD,fontSize:54,bold:true,color:'FDFAE8'});
    sl.addText('Jelisa Harris · Publicis Groupe Belgium',{x:0.8,y:4.05,w:11.5,h:0.5,fontFace:DK_BODY,fontSize:20,color:'FDFAE8'});
    if(first)sl.addText(`${dateFr(first.date,{day:'numeric',month:'long'})} – ${dateFr(last.date)} · ${s.length} post${s.length>1?'s':''}`,{x:0.8,y:4.6,w:11.5,h:0.4,fontFace:DK_BODY,fontSize:16,color:DKC.pink});
    const t=(deckNotes.intro||'').trim();
    if(t)sl.addText(t,{x:0.8,y:5.5,w:11.5,h:1.3,fontFace:DK_BODY,fontSize:15,color:'FDFAE8',valign:'top',fit:'shrink'});
  }

  /* 2 · bilan cumulé */
  {
    const sl=base('Bilan cumulé','Bilan');
    kpis(sl,[
      {lead:true,label:'Impressions totales',val:fmt(tot.impressions)},
      {label:"Taux d'engagement moyen",val:pctFmt(rate(tot))},
      {label:'Vues du profil totales',val:fmt(tot.profileViews)},
      {label:'Abonnés gagnés',val:fmt(tot.followers)},
      ...(netPct!=null?[{label:'Impressions hors du réseau',val:netPct+' %'}]:[])],1.4);
    const bottom=note(sl,'bilan');const h=bottom-2.95;
    volumes(sl,[['Impressions',tot.impressions],['Personnes touchées',tot.reached],['Interactions',tot.engagements]],0.6,2.95,5.9,h);
    sl.addText(`${(tot.reached?tot.impressions/tot.reached:0).toLocaleString('fr-BE',{minimumFractionDigits:1,maximumFractionDigits:1})} impressions / personne touchée · cumul de ${s.length} semaine${s.length>1?'s':''}`,{x:0.6,y:bottom-0.3,w:5.9,h:0.3,fontFace:DK_BODY,fontSize:10,color:DKC.ink3});
    types(sl,tot,6.9,2.95,5.8,h);
  }

  /* 3 · évolution mensuelle — graphique */
  {
    const sl=base('Évolution','Évolution mensuelle');
    const bottom=note(sl,'evo-graph');
    const labels=months.map(m=>m.label);
    sl.addChart([
      {type:pres.charts.BAR,data:[{name:'Impressions',labels,values:months.map(m=>m.impressions)}],options:{chartColors:[DKC.orange],barGapWidthPct:90,showValue:true,dataLabelFormatCode:'#,##0',dataLabelFontSize:11,dataLabelColor:DKC.brand,dataLabelPosition:'outEnd'}},
      {type:pres.charts.LINE,data:[{name:'Interactions',labels,values:months.map(m=>m.engagements)}],options:{chartColors:[DKC.limeDark],lineSize:3,lineDataSymbolSize:9,secondaryValAxis:true,secondaryCatAxis:true,showValue:true,dataLabelFormatCode:'#,##0',dataLabelFontSize:11,dataLabelColor:DKC.limeDark,dataLabelPosition:'t'}}
    ],{x:0.6,y:1.4,w:12.1,h:bottom-1.4-0.45,showLegend:true,legendPos:'b',legendFontSize:12,legendColor:DKC.brand,
       valAxes:[{showValAxisTitle:false,valAxisLabelColor:DKC.orange,valAxisLabelFormatCode:'#,##0',valAxisLabelFontSize:11,valGridLine:{color:DKC.line,style:'dash',size:0.75}},{showValAxisTitle:false,valAxisLabelColor:DKC.limeDark,valAxisLabelFontSize:11,valGridLine:{style:'none'}}],
       catAxes:[{catAxisLabelColor:DKC.ink2,catAxisLabelFontSize:12},{catAxisHidden:true}]});
    sl.addText('Engagement : '+months.map(m=>`${m.label} ${pctFmt(rate(m))}`).join('  ·  '),{x:0.6,y:bottom-0.42,w:12.1,h:0.35,fontFace:DK_BODY,fontSize:12,bold:true,color:DKC.ink2,align:'center'});
  }

  /* 4 · évolution mensuelle — tableau (impressions, interactions, engagement) */
  {
    const sl=base('Évolution','Tableau mensuel');
    const rows=[['Mois','Impressions','Interactions','Engagement'],
      ['Total',fmt(tot.impressions),fmt(tot.engagements),pctFmt(avgRate)],
      ...[...months].reverse().map(m=>[m.label,fmt(m.impressions),fmt(m.engagements),pctFmt(rate(m))])];
    flagTotal(rows,1);
    table(sl,rows,[4.6,2.5,2.5,2.5],1.5,0.42);
    note(sl,'evo-table');
  }

  /* 5 · tableau des posts (vue hebdomadaire) */
  {
    const per=9,list=[...s].reverse();const pages=Math.max(1,Math.ceil(list.length/per));
    for(let pg=0;pg<pages;pg++){
      const sl=base('Hebdomadaire',pages>1?`Tableau des posts (${pg+1}/${pages})`:'Tableau des posts');
      const rows=[['Post','Impressions','Touchées','Interactions','Engagement','Vues profil'],
        ['Total',fmt(tot.impressions),fmt(tot.reached),fmt(tot.engagements),pctFmt(avgRate),fmt(tot.profileViews)],
        ...list.slice(pg*per,(pg+1)*per).map(x=>[dkTrunc(titleOf(x),52),fmt(x.impressions),fmt(x.reached),fmt(x.engagements),pctFmt(rate(x)),fmt(x.profileViews)])];
      flagTotal(rows,1);
      table(sl,rows,[5.0,1.5,1.3,1.5,1.5,1.3],1.4,0.4);
      if(pg===0)note(sl,'posts-table');
    }
  }

  /* 6 · dans / hors du réseau */
  {
    const withNet=s.filter(x=>x.networkPct!=null);
    if(withNet.length){
      const sl=base('Portée',netPct!=null?`Impressions hors du réseau · ${netPct} %`:'Impressions hors du réseau');
      const bottom=note(sl,'reseau');
      const labels=withNet.map(x=>`${dkTrunc(titleOf(x),22)} (${dkShort(x.date)})`);
      sl.addChart(pres.charts.BAR,[{name:'Dans le réseau',labels,values:withNet.map(x=>x.networkInPct!=null?x.networkInPct:100-x.networkPct)},{name:'Hors du réseau',labels,values:withNet.map(x=>x.networkPct)}],
        {x:0.6,y:1.4,w:12.1,h:bottom-1.4,barDir:'bar',barGrouping:'percentStacked',chartColors:[DKC.peri,DKC.orange],catAxisOrientation:'maxMin',valAxisHidden:true,valGridLine:{style:'none'},catGridLine:{style:'none'},
         catAxisLabelFontSize:11,catAxisLabelColor:DKC.brand,showValue:true,dataLabelFormatCode:'0"%"',dataLabelFontSize:11,dataLabelColor:'FFFFFF',showLegend:true,legendPos:'b',legendFontSize:12,legendColor:DKC.brand,barGapWidthPct:45});
    }
  }

  /* 7 · audience cumulée */
  {
    const sl=base('Audience','Qui a vu les posts');
    sl.addText('Top 5 par catégorie · cumulé depuis le début, en % des personnes touchées',{x:0.6,y:1.22,w:12.1,h:0.3,fontFace:DK_BODY,fontSize:12,color:DKC.ink2});
    const bottom=note(sl,'audience');
    aud(sl,deckAudCum(s,tot),1.6,bottom-1.6,false);
  }

  /* 8 · un bloc par post (le plus récent d'abord, comme le tableau) */
  for(const p of [...s].reverse()){
    const idx=s.indexOf(p),pr=idx>0?s[idx-1]:null;
    const when=p.origDate&&p.origDate!==p.date?`Post du ${dateFr(p.date,{weekday:'long',day:'numeric',month:'long'})} · publié sur LinkedIn le ${dateFr(p.origDate)}`:`Publié le ${dateFr(p.date,{weekday:'long',day:'numeric',month:'long'})}`;
    const sl=base(`Semaine ${isoWeek(p.date)} · ${when}`,titleOf(p));
    if(p.url)sl.addText('Voir le post sur LinkedIn ↗',{x:9.2,y:0.35,w:3.5,h:0.3,fontFace:DK_BODY,fontSize:11,color:DKC.peri,underline:true,align:'right',hyperlink:{url:p.url.split('?')[0]}});
    kpis(sl,[
      {lead:true,label:'Impressions',val:fmt(p.impressions),delta:deckDelta(p.impressions,pr?.impressions)},
      {label:"Taux d'engagement",val:pctFmt(rate(p)),delta:deckDelta(rate(p),pr?rate(pr):null,true)},
      {label:'Vues du profil',val:fmt(p.profileViews),delta:deckDelta(p.profileViews,pr?.profileViews)},
      ...(p.networkPct!=null?[{label:'Impressions hors du réseau',val:p.networkPct+' %',delta:deckDelta(p.networkPct/100,pr?.networkPct!=null?pr.networkPct/100:null,true)}]:[])],1.4);
    const bottom=note(sl,'post-'+p.id);const h=bottom-2.95;
    volumes(sl,[['Impressions',p.impressions],['Personnes touchées',p.reached],['Interactions',p.engagements]],0.6,2.95,5.9,h);
    sl.addText(`${(p.reached?p.impressions/p.reached:0).toLocaleString('fr-BE',{minimumFractionDigits:1,maximumFractionDigits:1})} impressions / personne touchée`,{x:0.6,y:bottom-0.3,w:5.9,h:0.3,fontFace:DK_BODY,fontSize:10,color:DKC.ink3});
    types(sl,p,6.9,2.95,5.8,h);

    if(p.shot){
      const sh=base(`Semaine ${isoWeek(p.date)}`,'Le post · '+dkTrunc(titleOf(p),50));
      sh.addImage({data:p.shot,x:0.6,y:1.4,w:12.1,h:5.5,sizing:{type:'contain',w:12.1,h:5.5}});
    }
    const sa=base(`Semaine ${isoWeek(p.date)} · ${dkShort(p.date)}`,'Qui a vu le post · '+dkTrunc(titleOf(p),44));
    sa.addText('Top 5 par catégorie · en % des personnes qui ont vu le post',{x:0.6,y:1.22,w:12.1,h:0.3,fontFace:DK_BODY,fontSize:12,color:DKC.ink2});
    const b2=note(sa,'aud-'+p.id);
    aud(sa,p.demographics||{},1.6,b2-1.6,true);
  }

  const name=opts.fileName||`Bilan_LinkedIn_${new Date().toISOString().slice(0,10)}.pptx`;
  if(opts.returnPres)return pres;
  await pres.writeFile({fileName:name});
  return name;
}
