// Serveur de l'application RH. Exécuter installer() une seule fois.
const H={Agents:['email','role','nom','mat','corps','grade','indice','service','embauche','sel','hash','mot_de_passe'],
Demandes:['id','email','cat','t','du','au','mo','etat'],Bulletins:['id','email','mois','etat','data'],
Contrats:['id','email','fileId'],Journal:['date','par','action']};
const prop=()=>PropertiesService.getScriptProperties(),cache=()=>CacheService.getScriptCache();
const sh=n=>SpreadsheetApp.openById(prop().getProperty('SHEET_ID')).getSheetByName(n);
function rows(n){const v=sh(n).getDataRange().getDisplayValues();return v.slice(1).map((r,i)=>{const o={_l:i+2};H[n].forEach((k,j)=>o[k]=r[j]);return o})}
function write(n,o,l){const s=sh(n),v=H[n].map(k=>{const x=String(o[k]==null?'':o[k]);return /^[=+\-@]/.test(x)?"'"+x:x});
s.getRange(l||s.getLastRow()+1,1,1,v.length).setNumberFormat('@').setValues([v])}
function hash(p,sel){let x=sel+p;for(let i=0;i<1000;i++)x=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,x+sel));return x}
function installer(){const ID='1WpE5G6wb1yBRqYHIGdiTmo8s_h-NBsQeazXJeDwcgcg',ss=SpreadsheetApp.openById(ID);
Object.keys(H).forEach(n=>{const f=ss.getSheetByName(n)||ss.insertSheet(n);
if(f.getLastRow()===0)f.appendRow(H[n]);
else{const t=f.getRange(1,1,1,H[n].length).getDisplayValues()[0];
if(t.some((c,i)=>c!==H[n][i]&&!(n==='Agents'&&c===''&&H[n][i]==='mot_de_passe')))throw Error('Renommez votre onglet « '+n+' » puis relancez installer.');
f.getRange(1,1,1,H[n].length).setValues([H[n]])}});
prop().setProperty('SHEET_ID',ID);
if(!prop().getProperty('DOSSIER_ID'))prop().setProperty('DOSSIER_ID',DriveApp.createFolder('RH - Contrats signés').getId());
const moi=Session.getEffectiveUser().getEmail().toLowerCase();
if(!rows('Agents').some(a=>a.email===moi))creerCompte(moi,'rh','Responsable RH')}
// Pour la direction : modifier puis exécuter creerDirection()
function creerDirection(){creerCompte('direction@exemple.bj','dir','Direction')}
function creerCompte(email,role,nom,x){email=String(email).trim().toLowerCase();
if(!/^\S+@\S+\.\S+$/.test(email))throw Error('E-mail invalide');
if(rows('Agents').some(a=>a.email===email))throw Error('Ce compte existe déjà');
const sel=Utilities.getUuid(),mdp=Utilities.getUuid().slice(0,10);
write('Agents',Object.assign({},x,{email,role,nom,sel,hash:'',mot_de_passe:mdp}));
MailApp.sendEmail(email,'Votre compte RH','Mot de passe provisoire : '+mdp+'\nChangez-le avec « Mot de passe oublié ».')}
function essais(k){const n=Number(cache().get(k)||0)+1;cache().put(k,String(n),900);if(n>5)throw Error('Trop d’essais. Réessayez dans 15 minutes.')}
function doPost(e){let out;const lock=LockService.getScriptLock();
try{lock.waitLock(20000);out={ok:true,res:route(JSON.parse(e.postData.contents))}}
catch(err){out={ok:false,erreur:err.message}}finally{lock.releaseLock()}
return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON)}
function route(q){const email=String(q.email||'').trim().toLowerCase();
if(q.action==='login'){essais('l'+email);const u=rows('Agents').find(a=>a.email===email);
if(!u||!(u.mot_de_passe?String(q.mdp)===u.mot_de_passe:hash(String(q.mdp),u.sel)===u.hash))throw Error('E-mail ou mot de passe incorrect.');
cache().remove('l'+email);const token=Utilities.getUuid();cache().put(token,JSON.stringify([email,u.mot_de_passe||u.hash]),21600);return{token,data:data(u)}}
if(q.action==='oubli'){essais('o'+email);if(rows('Agents').some(a=>a.email===email)){const c=Utilities.getUuid().replace(/-/g,'').slice(0,8);
cache().put('c'+email,c,900);MailApp.sendEmail(email,'Code de réinitialisation','Votre code (15 minutes) : '+c)}return true}
if(q.action==='reset'){essais('r'+email);const u=rows('Agents').find(a=>a.email===email);
if(!u||cache().get('c'+email)!==q.code||String(q.mdp).length<8)throw Error('Code incorrect ou mot de passe trop court (8 caractères).');
u.sel=Utilities.getUuid();u.hash=hash(q.mdp,u.sel);u.mot_de_passe='';write('Agents',u,u._l);cache().remove('c'+email);return true}
const s=JSON.parse(cache().get(q.token)||'null'),u=s&&rows('Agents').find(a=>a.email===s[0]&&(a.mot_de_passe||a.hash)===s[1]);
if(!u)throw Error('Session expirée. Reconnectez-vous.');
const rh=u.role==='rh',dir=u.role==='dir',need=c=>{if(!c)throw Error('Action non autorisée.')};
const agent=m=>{const a=rows('Agents').find(x=>x.email===m&&x.role==='agent');need(a);return a};
const log=t=>write('Journal',{date:new Date().toISOString(),par:u.email,action:t});
const id=Utilities.getUuid();
if(q.action==='data')return data(u);
if(q.action==='agent'){need(rh);const a=q.a;creerCompte(a.email,'agent',a.nom,a);log('compte '+a.email)}
else if(q.action==='demande'){const d=q.d,m=d.cat==='Ordres de mission';need(m?rh:u.role==='agent');
need(d.du&&d.au>=d.du&&d.mo);const cible=m?agent(d.email).email:u.email;
write('Demandes',{id,email:cible,cat:d.cat,t:m?'Ordre de mission':d.t,du:d.du,au:d.au,mo:d.mo,etat:m?'Direction':'RH'});log('demande '+id)}
else if(q.action==='bulletin'){need(rh);const b=q.b,a=agent(b.email);need(/^\d{4}-\d\d$/.test(b.mois));
need(!rows('Bulletins').some(x=>x.email===a.email&&x.mois===b.mois&&x.etat!=='Refusé'));
write('Bulletins',{id,email:a.email,mois:b.mois,etat:'Direction',data:JSON.stringify({g:b.g.map(Number),r:b.r.map(Number),pat:Number(b.pat)})});log('bulletin '+id)}
else if(q.action==='decider'){const n=q.table==='Bulletins'?'Bulletins':'Demandes',x=rows(n).find(y=>y.id===q.id);
need(x&&((rh&&x.etat==='RH')||(dir&&x.etat==='Direction')));x.etat=!q.ok?'Refusé':rh?'Direction':'Approuvé';write(n,x,x._l);log(x.etat+' '+x.id)}
else if(q.action==='scan'){need(rh);const a=agent(q.cible);need(String(q.b64).length<3e6);
const f=DriveApp.getFolderById(prop().getProperty('DOSSIER_ID')).createFile(Utilities.newBlob(Utilities.base64Decode(q.b64),'image/jpeg',a.mat+'.jpg'));
write('Contrats',{id,email:a.email,fileId:f.getId()});log('contrat '+a.email)}
else if(q.action==='page'){const c=rows('Contrats').find(x=>x.id===q.id);need(c&&(rh||dir||c.email===u.email));return image(c.fileId)}
else if(q.action==='cachet'){const n=q.table==='Bulletins'?'Bulletins':'Demandes',x=rows(n).find(y=>y.id===q.id);
need(x&&x.etat==='Approuvé'&&(rh||dir||x.email===u.email));const f=prop().getProperty('CACHET_ID');return f?image(f):null}
else throw Error('Action inconnue.');
return data(u)}
function image(f){const b=DriveApp.getFileById(f).getBlob();return 'data:'+b.getContentType()+';base64,'+Utilities.base64Encode(b.getBytes())}
function data(u){const tout=u.role!=='agent',vu=x=>tout||x.email===u.email;
const net=a=>{const o=Object.assign({},a);delete o.sel;delete o.hash;delete o.mot_de_passe;delete o._l;return o};
return{moi:net(u),agents:rows('Agents').filter(a=>a.role==='agent'&&vu(a)).map(net),req:rows('Demandes').filter(vu),
paie:rows('Bulletins').filter(x=>vu(x)&&(tout||x.etat==='Approuvé')).map(x=>Object.assign(x,JSON.parse(x.data))),
contrats:rows('Contrats').filter(vu).map(x=>({id:x.id,email:x.email}))}}
