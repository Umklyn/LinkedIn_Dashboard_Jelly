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
  const files=fs.readdirSync(dir).filter(f=>/\.xlsx$/i.test(f)&&!f.startsWith('~$'));
  let ok=0,skipped=0;
  for(const f of files){
    try{
      const wb=XLSX.readFile(path.join(dir,f));
      const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,raw:false,defval:null});
      const p=parseRows(rows);
      if(!p.date||p.date<startDate){skipped++;console.log(`- ${f} ignoré (${p.date||'sans date'} < ${startDate})`);continue;}
      p.origDate=p.date; // date réelle de publication (celle de l'export), jamais remplacée par une date du calendrier
      p.importedAt=new Date().toISOString();
      if(dry){console.log(`~ ${f} → ${p.id} (${p.date}, ${p.impressions} impressions)`);ok++;continue;}
      const ref=admin.firestore().doc('posts/'+p.id);
      const old=await ref.get();
      if(old.exists){p.notes=old.data().notes;p.next=old.data().next;}
      await ref.set(JSON.parse(JSON.stringify({...p,demographics:toFsDemo(p.demographics)})));
      console.log(`✓ ${f} → ${p.id} (${p.date}, ${p.impressions} impressions)`);ok++;
    }catch(e){console.error(`✗ ${f} : ${e.message}`);}
  }
  console.log(`${ok} importé(s), ${skipped} ignoré(s).`);
})();
