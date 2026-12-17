// Serveur de l'application RH. Exécuter installer() une seule fois.
const H={Agents:['email','role','nom','mat','corps','grade','indice','service','embauche','sel','hash','mot_de_passe','npi','categorie','fiche','unite','solde'],
Demandes:['id','email','cat','t','du','au','mo','etat','note'],Bulletins:['id','email','mois','etat','data'],
Contrats:['id','email','fileId','type','ref'],Journal:['date','par','action'],Carriere:['id','email','type','date','detail']};
const prop=()=>PropertiesService.getScriptProperties(),cache=()=>CacheService.getScriptCache();
const ID_FEUILLE='1WpE5G6wb1yBRqYHIGdiTmo8s_h-NBsQeazXJeDwcgcg';
const sh=n=>{const ss=SpreadsheetApp.openById(prop().getProperty('SHEET_ID')||ID_FEUILLE);let f=ss.getSheetByName(n);if(!f){f=ss.insertSheet(n);f.appendRow(H[n])}return f};
function rows(n){const v=sh(n).getDataRange().getDisplayValues();return v.slice(1).map((r,i)=>{const o={_l:i+2};H[n].forEach((k,j)=>o[k]=r[j]);return o})}
function write(n,o,l){const s=sh(n),v=H[n].map(k=>{const x=String(o[k]==null?'':o[k]);return /^[=+\-@]/.test(x)?"'"+x:x});
s.getRange(l||s.getLastRow()+1,1,1,v.length).setNumberFormat('@').setValues([v])}
function hash(p,sel){let x=sel+p;for(let i=0;i<1000;i++)x=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,x+sel));return x}
function installer(){const ID=ID_FEUILLE,ss=SpreadsheetApp.openById(ID);prop().setProperty('SHEET_ID',ID);
Object.keys(H).forEach(n=>{const f=ss.getSheetByName(n)||ss.insertSheet(n);
if(f.getLastRow()===0)f.appendRow(H[n]);
else{const t=f.getRange(1,1,1,H[n].length).getDisplayValues()[0];
if(t.some((c,i)=>c!==H[n][i]&&c!==''))throw Error('Renommez votre onglet « '+n+' » puis relancez installer.');
f.getRange(1,1,1,H[n].length).setValues([H[n]])}});
if(!prop().getProperty('DOSSIER_ID'))prop().setProperty('DOSSIER_ID',DriveApp.createFolder('RH - Contrats signés').getId());
const moi=Session.getEffectiveUser().getEmail().toLowerCase();
if(!rows('Agents').some(a=>a.email===moi))creerCompte(moi,'rh','Responsable RH')}
// Si votre e-mail de connexion diffère de votre compte Google : modifier puis exécuter une fois
function creerMonCompte(){creerCompte('sossouhounto_2000@hotmail.com','rh','Responsable RH')}
// Pour la direction : modifier puis exécuter creerDirection()
function creerDirection(){creerCompte('direction@exemple.bj','dir','Direction')}
function creerCompte(email,role,nom,x){email=String(email).trim().toLowerCase();
if(!/^\S+@\S+\.\S+$/.test(email))throw Error('E-mail invalide');
if(rows('Agents').some(a=>a.email===email))throw Error('Ce compte existe déjà');
const sel=Utilities.getUuid(),mdp=Utilities.getUuid().slice(0,10);
write('Agents',Object.assign({},x,{email,role,nom,sel,hash:'',mot_de_passe:mdp}));
MailApp.sendEmail(email,'Votre compte RH','Mot de passe provisoire : '+mdp+'\nChangez-le avec « Mot de passe oublié ».')}
function creerComptable(){creerCompte('comptable@exemple.bj','cpt','Comptable')}
function calc(g,mois){const brut=Object.values(g).reduce((a,x)=>a+x,0),b=Math.floor(brut/1000)*1000;
const its=Math.round([[6e4,15e4,.1],[15e4,25e4,.15],[25e4,5e5,.19],[5e5,1e12,.3]].reduce((a,[l,h,t])=>a+Math.max(0,Math.min(b,h)-l)*t,0));
const ouv=Math.round(brut*.036),pat=Math.round(brut*.164),m=mois.slice(5),ortb=m==='03'?1000:m==='06'?3000:0;
return{g,brut,its,ouv,pat,ortb,net:brut-its-ouv-ortb}}
const GAINS={base:'Salaire de base',resid:'Indemnité de résidence',logt:'Indemnité de logement',risque:'Indemnité de risque non imposable',expert:'Prime d\'expertise',qualif:'Prime de qualification',rend:'Prime de rendement',spec:'Prime spécifique',sursal:'Sur salaire',motiv:'Prime de motivation'};
const CHAMPS=['Sexe','Nationalité','Nom du Père','Nom de la Mère','Date de naissance','Lieu de naissance','Commune de résidence','Contacts','Personne Urgence','Contact Urgence','Durée contrat','Début contrat','Fin contrat','Début essai','Fin essai','N° CNSS','N° IFU','Banque associée','N° RIB','Sitmat','Enf'];
// Importer d'abord le classeur dans le Google Sheet, puis exécuter cette fonction
function importerBase(){const src=SpreadsheetApp.openById(prop().getProperty('SHEET_ID')).getSheetByName('Base_Contrat');
const v=src.getDataRange().getValues(),t=v.shift().map(x=>String(x).trim()),deja=rows('Agents');let n=0,sans=0;
v.forEach((r,i)=>{const get=k=>{const x=r[t.indexOf(k)];return x instanceof Date?Utilities.formatDate(x,Session.getScriptTimeZone(),'dd/MM/yyyy'):String(x==null?'':x).trim()};
const nom=get('Nom et Prénom');if(!nom)return;let email=get('e-mail').toLowerCase();
if(!/^\S+@\S+\.\S+$/.test(email)){email='ligne'+(i+2)+'@sans-email.local';sans++}
if(deja.some(a=>a.email===email||a.nom===nom))return;const fiche={};CHAMPS.forEach(k=>fiche[k]=get(k));
Object.keys(GAINS).forEach(k=>fiche[k]=Number(r[t.findIndex(x=>x===GAINS[k])])||0);
const o={email,role:'agent',nom,corps:get('Profession'),grade:get('Grade'),indice:get('Indice'),service:get('Service')||get('Précision_Service'),unite:get('Unité'),npi:get('NPI'),categorie:get('Catégorie'),solde:get('Solde congés'),embauche:get('Début contrat'),sel:Utilities.getUuid(),fiche:JSON.stringify(fiche)};
o.mat='';write('Agents',o);deja.push(o);n++});
Logger.log(n+' agents importés, dont '+sans+' sans e-mail valide')}
function essais(k){const n=Number(cache().get(k)||0)+1;cache().put(k,String(n),900);if(n>5)throw Error('Trop d’essais. Réessayez dans 15 minutes.')}
function mail(qui,texte){try{const to=rows('Agents').filter(a=>(a.role===qui||a.email===qui)&&!a.email.endsWith('.local')).map(a=>a.email);if(to.length)MailApp.sendEmail(to.join(','),'Application RH',texte)}catch(e){}}
function ouvrables(a,b){let n=0;for(let d=new Date(a+'T12:00:00Z');d<=new Date(b+'T12:00:00Z');d.setUTCDate(d.getUTCDate()+1))if(d.getUTCDay())n++;return n}
function conflits(x){const A=rows('Agents'),moi=A.find(a=>a.email===x.email),out=[];if(!/Congé annuel|Permission|Autorisation/.test(x.t))return out;
if(x.t==='Congé annuel'&&moi.solde!==''&&ouvrables(x.du,x.au)>Number(moi.solde))out.push('Solde insuffisant ('+moi.solde+' jours).');
rows('Demandes').filter(y=>y.id!==x.id&&y.email!==x.email&&y.cat!=='Gardes'&&y.cat!=='Ordres de mission'&&y.t!=='Attestation de travail'&&['Direction','Approuvé'].includes(y.etat)&&y.du<=x.au&&y.au>=x.du).forEach(y=>{const a=A.find(z=>z.email===y.email);
if(a&&(moi.service?a.service===moi.service:moi.unite&&a.unite===moi.unite))out.push('Chevauchement avec '+a.nom+' ('+y.du+' au '+y.au+').')});return out}
function doPost(e){let out;const lock=LockService.getScriptLock();
try{lock.waitLock(20000);out={ok:true,res:route(JSON.parse(e.postData.contents))}}
catch(err){out={ok:false,erreur:err.message}}finally{lock.releaseLock()}
return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON)}
function route(q){const email=String(q.email||'').trim().toLowerCase();
if(q.action==='verifier'){const b=rows('Bulletins').find(x=>x.id===q.id),x=b||rows('Demandes').find(y=>y.id===q.id);if(!x||x.etat!=='Approuvé')return null;
const a=rows('Agents').find(y=>y.email===x.email)||{};return{nom:a.nom,type:b?'Bulletin de paie':x.t,periode:b?x.mois:x.du+' au '+x.au}}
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
const rh=u.role==='rh',dir=u.role==='dir',cpt=u.role==='cpt',need=c=>{if(!c)throw Error('Action non autorisée.')};
const agent=m=>{const a=rows('Agents').find(x=>x.email===m&&x.role==='agent');need(a);return a};
const log=t=>write('Journal',{date:new Date().toISOString(),par:u.email,action:t});
const id=Utilities.getUuid();
if(q.action==='data')return data(u);
if(q.action==='agent'){need(rh);const a=q.a;a.npi=String(a.npi||'').trim();
if(!String(a.nom||'').trim()||!a.npi)throw Error('Le nom et le NPI sont obligatoires.');
if(!['FE','ACTPE','FC','LLF'].includes(a.categorie))throw Error('Choisissez la catégorie.');
if(rows('Agents').some(x=>x.npi===a.npi))throw Error('Ce NPI est déjà enregistré.');
creerCompte(a.email,'agent',a.nom,a);log('compte '+a.email)}
else if(q.action==='demande'){const d=q.d,m=d.cat==='Ordres de mission';need(m?rh:u.role==='agent');
need(d.du&&d.au>=d.du&&d.mo);const cible=m?agent(d.email).email:u.email;
if(!m&&d.t!=='Attestation de travail'&&rows('Demandes').some(y=>y.email===cible&&y.cat!=='Gardes'&&y.t!=='Attestation de travail'&&y.etat!=='Refusé'&&y.du<=d.au&&y.au>=d.du))throw Error('Vous avez déjà une demande sur cette période.');
write('Demandes',{id,email:cible,cat:d.cat,t:m?'Ordre de mission':d.t,du:d.du,au:d.au,mo:d.mo,etat:m?'Direction':'RH'});log('demande '+id);mail(m?'dir':'rh','Nouvelle demande à traiter.')}
else if(q.action==='bulletin'){need(rh&&/^\d{4}-\d\d$/.test(q.mois));const faits=rows('Bulletins').filter(x=>x.mois===q.mois&&x.etat!=='Refusé').map(x=>x.email);
rows('Agents').filter(a=>a.role==='agent'&&a.fiche&&(!q.cible||a.email===q.cible)&&!faits.includes(a.email)).forEach(a=>{const f=JSON.parse(a.fiche),g={};Object.keys(GAINS).forEach(k=>g[k]=f[k]||0);
if(g.base)write('Bulletins',{id:Utilities.getUuid(),email:a.email,mois:q.mois,etat:'Comptable',data:JSON.stringify(calc(g,q.mois))})});log('bulletins '+q.mois);mail('cpt','Des bulletins sont à valider.')}
else if(q.action==='decider'){const n=q.table==='Bulletins'?'Bulletins':'Demandes',ids=[].concat(q.id),lot=rows(n).filter(y=>ids.includes(y.id));
lot.forEach(x=>need((rh&&x.etat==='RH')||(cpt&&x.etat==='Comptable')||(dir&&x.etat==='Direction')));
if(rh&&q.ok&&!q.force){const c=lot.flatMap(conflits);if(c.length)throw Error('CONFLIT:'+c.join('\n'))}
lot.forEach(x=>{x.etat=!q.ok?'Refusé':dir?'Approuvé':'Direction';if(!q.ok)x.note=q.note||'';write(n,x,x._l);log((q.force?'forcé ':'')+x.etat+' '+x.id);
if(x.etat==='Approuvé'&&x.t==='Congé annuel'){const a=rows('Agents').find(y=>y.email===x.email);if(a.solde!==''){a.solde=Number(a.solde)-ouvrables(x.du,x.au);write('Agents',a,a._l)}}
if(x.etat!=='Direction')mail(x.email,x.etat==='Refusé'?'Demande refusée. '+x.note:'Un document approuvé est disponible.')});
if(q.ok&&!dir)mail('dir','Des documents attendent votre autorisation.')}
else if(q.action==='modifier'){need(rh);const a=agent(q.cible),o=q.a,ancien=a.email,nv=String(o.email||'').trim().toLowerCase();
need(/^\S+@\S+\.\S+$/.test(nv)&&(nv===ancien||!rows('Agents').some(x=>x.email===nv)));
['nom','corps','grade','indice','service','unite','categorie','npi','mat','solde'].forEach(k=>a[k]=o[k]);a.email=nv;
const f=JSON.parse(a.fiche||'{}');Object.keys(GAINS).forEach(k=>f[k]=Number(o[k])||0);a.fiche=JSON.stringify(f);write('Agents',a,a._l);
if(nv!==ancien)['Demandes','Bulletins','Contrats','Carriere'].forEach(n=>rows(n).filter(x=>x.email===ancien).forEach(x=>{x.email=nv;write(n,x,x._l)}));log('fiche '+nv)}
else if(q.action==='carriere'||q.action==='garde'){need(rh);const a=agent(q.c.email);need(q.c.date);
if(q.action==='garde')write('Demandes',{id,email:a.email,cat:'Gardes',t:'Garde',du:q.c.date,au:q.c.date,mo:q.c.detail,etat:'Approuvé'});
else write('Carriere',{id,email:a.email,type:q.c.type,date:q.c.date,detail:q.c.detail});log(q.action+' '+a.email)}
else if(q.action==='fichier'){const cv=u.role==='agent';need(cv||rh);need(!q.ref||rows('Demandes').some(x=>x.id===q.ref&&x.email===u.email));const a=cv?u:agent(q.cible);need(['image/jpeg','application/pdf'].includes(q.mime)&&String(q.b64).length<3e6);
const type=q.ref?'Justificatif':cv?'CV':'Contrat signé',f=DriveApp.getFolderById(prop().getProperty('DOSSIER_ID')).createFile(Utilities.newBlob(Utilities.base64Decode(q.b64),q.mime,type+' - '+a.nom));
write('Contrats',{id,email:a.email,fileId:f.getId(),type,ref:q.ref});log(type+' '+a.email)}
else if(q.action==='page'){const c=rows('Contrats').find(x=>x.id===q.id);need(c&&(rh||dir||c.email===u.email));return image(c.fileId)}
else if(q.action==='cachet'){const n=q.table==='Bulletins'?'Bulletins':'Demandes',x=rows(n).find(y=>y.id===q.id);
need(x&&x.etat==='Approuvé'&&(rh||dir||cpt||x.email===u.email));const f=prop().getProperty('CACHET_ID');return f?image(f):null}
else throw Error('Action inconnue.');
return data(u)}
function image(f){const b=DriveApp.getFileById(f).getBlob();return 'data:'+b.getContentType()+';base64,'+Utilities.base64Encode(b.getBytes())}
function data(u){const tout=u.role!=='agent',vu=x=>tout||x.email===u.email;
const net=a=>{const o=Object.assign({},a);delete o.sel;delete o.hash;delete o.mot_de_passe;delete o._l;return o};
const agents=rows('Agents').filter(a=>a.role==='agent'&&vu(a)).map(net);agents.forEach(a=>a.fiche=JSON.parse(a.fiche||'{}'));
const moi=net(u);moi.fiche=JSON.parse(u.fiche||'{}');const cpt=u.role==='cpt';
return{moi,agents,req:cpt?[]:rows('Demandes').filter(vu),
paie:rows('Bulletins').filter(x=>vu(x)&&(tout||x.etat==='Approuvé')).map(x=>Object.assign(x,JSON.parse(x.data))).filter(x=>x.net!==undefined),
contrats:cpt?[]:rows('Contrats').filter(vu).map(x=>({id:x.id,email:x.email,type:x.type||'Contrat signé',ref:x.ref})),carriere:cpt?[]:rows('Carriere').filter(vu)}}
