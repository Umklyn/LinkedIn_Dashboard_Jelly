// Importe les exports .xlsx LinkedIn du dossier exports/ dans Firestore (même format que le dashboard).
// Usage : node sync/import.js [--dry]   — ignore les posts antérieurs à startDate (sync/config.json).
const fs=require('fs'),path=require('path');
const XLSX=require('xlsx');
const admin=require('firebase-admin');
const {parseRows,toFsDemo}=require('./parse');

const root=path.join(__dirname,'..');
const dry=process.argv.includes('--dry');
const {startDate}=JSON.parse(fs.readFileSync(path.join(__dirname,'config.json'),'utf8'));
if(!startDate){console.error('startDate manquante dans sync/config.json');process.exit(1);}

const keyPath=path.join(root,'service-account.json');
if(!dry&&!fs.existsSync(keyPath)){console.error('service-account.json introuvable à la racine du projet.');process.exit(1);}
if(!dry){admin.initializeApp({credential:admin.credential.cert(require(keyPath))});}

(async()=>{
  const dir=path.join(root,'exports');
  // % in/out du réseau : pas dans l'export .xlsx, relevé sur la page d'analytics de chaque post (exports/network.json, clé = ID du fichier)
  const netFile=path.join(dir,'network.json');
  const net=fs.existsSync(netFile)?JSON.parse(fs.readFileSync(netFile,'utf8')):{};
  const files=fs.readdirSync(dir).filter(f=>/\.xlsx$/i.test(f)&&!f.startsWith('~$'));
  let ok=0,skipped=0;
  for(const f of files){
    try{
      const wb=XLSX.readFile(path.join(dir,f));
      const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:false,defval:null});
      const p=parseRows(rows);
      if(!p.date||p.date<startDate){skipped++;console.log(`- ${f} ignoré (${p.date||'sans date'} < ${startDate})`);continue;}
      p.origDate=p.date; // date réelle de publication (celle de l'export), jamais remplacée par une date du calendrier
      // dateManual = date définie à la main dans le calendrier : on la garde au lieu de celle de l'export
      const n=net[f.replace(/\.xlsx$/i,'')];
      if(n){p.networkPct=n.out;p.networkInPct=n.in;} // networkPct = % hors réseau (champ du dashboard)
      p.importedAt=new Date().toISOString();
      if(dry){console.log(`~ ${f} → ${p.id} (${p.date}, ${p.impressions} impressions, hors réseau ${p.networkPct??'?'} %)`);ok++;continue;}
      const ref=admin.firestore().doc('posts/'+p.id);
      const old=await ref.get();
      if(old.exists){const o=old.data();p.notes=o.notes;p.next=o.next;if(o.calDate)p.calDate=o.calDate;if(o.dateManual){p.date=o.date;p.dateManual=true;}if(!n&&o.networkPct!=null){p.networkPct=o.networkPct;p.networkInPct=o.networkInPct;}}
      await ref.set(JSON.parse(JSON.stringify({...p,demographics:toFsDemo(p.demographics)})));
      console.log(`✓ ${f} → ${p.id} (${p.date}, ${p.impressions} impressions)`);ok++;
    }catch(e){console.error(`✗ ${f} : ${e.message}`);}
  }
  // taille du réseau relevée sur le profil LinkedIn : exports/profile.json {"followers":1436,"connections":"500+"}
  const profFile=path.join(dir,'profile.json');
  if(!dry&&fs.existsSync(profFile)){
    const prof=JSON.parse(fs.readFileSync(profFile,'utf8'));
    await admin.firestore().doc('cal/plan').set({network:{...prof,at:new Date().toISOString()}},{merge:true});
    console.log(`réseau : ${prof.followers} abonnés enregistrés.`);
  }
  console.log(`${ok} importé(s), ${skipped} ignoré(s).`);
})();
