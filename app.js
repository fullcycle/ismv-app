(function(){
'use strict';
const KEY='ismv-settings-v1';
const defaults=window.SCHOOL_CONFIG;
let config=structuredClone(defaults);
let storageAvailable=true;
try { const saved=localStorage.getItem(KEY); if(saved) config=validate(JSON.parse(saved)); } catch { storageAvailable=false; }
function validUrl(value,relative=false){if(typeof value!=='string')return false;if(!value)return true;try{if(relative&&!/^[a-z][a-z0-9+.-]*:/i.test(value)&&!value.startsWith('//'))return !value.split(/[\\/]/).includes('..')&&!value.includes('\\');const u=new URL(value);return ['https:','http:'].includes(u.protocol)&&!u.username&&!u.password;}catch{return false;}}
function validate(c){if(!c||c.version!==1||!c.services||!c.contacts||!Array.isArray(c.documents))throw Error('Format de configuration non reconnu.');const out=structuredClone(defaults);for(const k of Object.keys(out.services)){if(!validUrl((c.services[k] ?? defaults.services[k] ?? '')))throw Error('Adresse invalide : '+k);out.services[k]=(c.services[k] || defaults.services[k] || '');}for(const k of Object.keys(out.contacts)){const email=c.contacts[k]||'';if(typeof email!=='string'||(email&&!/^[^\s@<>\r\n]+@[^\s@<>\r\n]+\.[^\s@<>\r\n]+$/.test(email)))throw Error('Adresse e-mail invalide.');out.contacts[k]=email;}out.documents=c.documents.map(d=>{if(typeof d.title!=='string'||!d.title.trim()||!d.url||!validUrl(d.url,true))throw Error('Document invalide.');return {title:d.title.slice(0,150),url:d.url};});return out;}
function el(tag,text,cls){const e=document.createElement(tag);if(text)e.textContent=text;if(cls)e.className=cls;return e;}
function download(name,text,type){const url=URL.createObjectURL(new Blob([text],{type}));const a=el('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),2000);}
function actions(root){const d=el('div',null,'config-actions');root.append(d);return d;}
function button(root,label,fn){const b=el('button',label);b.type='button';b.onclick=fn;root.append(b);return b;}
function requester(){
 if(window.ISMV_DEMO===true)return '';
 try{
   const source=typeof window.schoolMicrosoft?.getUser==='function'?window.schoolMicrosoft:window.schoolAccount;
   const user=source?.getUser?.();if(!user)return '';
   const clean=value=>typeof value==='string'?value.replace(/[\r\n\t]+/g,' ').trim():'';
   const name=clean(user.name),email=clean(user.email);
   return [name?'Demandeur : '+name:'',email?'Compte scolaire : '+email:''].filter(Boolean).join('\n');
 }catch{return '';}
}
function apply(){for(const id of ['presence','bulletins']){const a=document.querySelector('[data-intent="'+id+'"]');a.onclick=null;if(config.services[id==='it'?'support':id])a.href=config.services[id==='it'?'support':id];else{a.removeAttribute('href');a.onclick=id==='it'?null:()=>alert('Ajoutez le lien dans « Configurer le portail ».');}}}
function settings(root){root.append(el('p','Ces réglages concernent ce navigateur. Pour les emporter sur une clé USB ou les diffuser, téléchargez le fichier config.js et remplacez celui du dossier data. Aucun mot de passe ne doit être ajouté.','settings-note'));
const form=el('form');const fields={};
for(const [key,label] of Object.entries({presence:'Prise de présence (Cabanga)',bulletins:'Bulletins (BulreZo)',mail:'Messagerie',repairs:'E-mail de l’équipe technique',it:'E-mail de l’aide informatique'})){
const l=el('label',label,'settings-field');const input=el('input');input.type=['repairs','it'].includes(key)?'email':'url';input.value=config.services[key]??config.contacts[key];input.placeholder=input.type==='email'?'adresse@ecole.be':'https://…';l.append(input);form.append(l);fields[key]=input;
}
const label=el('label','Documents (un titre et un chemin par ligne, séparés par |)','settings-field');const docs=el('textarea');docs.rows=5;docs.value=config.documents.map(d=>d.title+' | '+d.url).join('\n');docs.placeholder='ROI | documents/roi.pdf';label.append(docs);form.append(label);
const result=el('p',null,'app-status');result.role='status';const save=el('button','Appliquer les réglages','btn');save.type='submit';form.append(save,result);root.append(form);
form.onsubmit=e=>{e.preventDefault();try{const next=structuredClone(config);for(const k of Object.keys(next.services))if(fields[k])next.services[k]=fields[k].value.trim();for(const k of Object.keys(next.contacts))next.contacts[k]=fields[k].value.trim();next.documents=docs.value.split('\n').filter(l=>l.trim()).map(l=>{const i=l.indexOf('|');if(i<0)throw Error('Chaque document doit contenir un titre | chemin.');return {title:l.slice(0,i).trim(),url:l.slice(i+1).trim()};});config=validate(next);try{localStorage.setItem(KEY,JSON.stringify(config));}catch{storageAvailable=false;}apply();result.textContent=storageAvailable?'Réglages appliqués à ce navigateur. Exportez-les pour les emporter.':'Réglages appliqués pour cette ouverture. Téléchargez-les pour les conserver.';}catch(err){result.textContent=err.message;}};
const row=actions(root);
button(row,'Exporter en JSON',()=>download('ismv-configuration.json',JSON.stringify(config,null,2),'application/json'));
button(row,'Télécharger config.js',()=>download('config.js','window.SCHOOL_CONFIG = '+JSON.stringify(config,null,2)+';\n','text/javascript'));
const file=el('input');file.type='file';file.accept='.json,application/json';file.hidden=true;root.append(file);
button(row,'Importer un JSON',()=>file.click());file.onchange=async()=>{try{if(!file.files[0])return;if(file.files[0].size>1000000)throw Error('Fichier trop volumineux.');const next=validate(JSON.parse(await file.files[0].text()));config=next;try{localStorage.setItem(KEY,JSON.stringify(config));}catch{storageAvailable=false;}apply();root.replaceChildren();settings(root);}catch(err){result.textContent=err.message;}};
button(row,'Revenir aux réglages communs',()=>{if(!confirm('Remplacer les réglages de ce navigateur par ceux du fichier data/config.js ?'))return;config=structuredClone(defaults);try{localStorage.removeItem(KEY);}catch{}apply();root.replaceChildren();settings(root);});
}
window.schoolApp={
openService(id){if(id!=='mail'||!config.services[id])return false;window.open(config.services[id],'_blank','noopener,noreferrer');return true;},
decorate(id,root){if(id==='agenda'){window.schoolAgenda.open(root);return;}if(id==='settings'){settings(root);return;}if(id==='documents'){root.replaceChildren();root.append(el('p','Les documents de l’école à consulter ou télécharger.','lead'));if(!config.documents.length){root.append(el('p','Aucun PDF ajouté pour le moment. Les ROI, notes de frais et formulaires apparaîtront ici.'));button(actions(root),'Ajouter les liens des documents',()=>document.querySelector('[data-open="settings"]').click());}for(const d of config.documents){const a=el('a',d.title,'doc-link');a.href=d.url;a.target='_blank';a.rel='noopener noreferrer';root.append(a);}}if(id==='mail'){root.replaceChildren();root.append(el('p','L’adresse de ce service n’est pas encore renseignée.','lead'));button(actions(root),'Renseigner le lien',()=>document.querySelector('[data-open="settings"]').click());}},
prepareRequest(form,root){const kind=form.dataset.dest.includes('technique')?'repairs':'it';const title=kind==='repairs'?'Travaux et réparations':'Aide informatique';const data=new FormData(form);const labels={where:'Local ou endroit',what:'Description',topic:'Sujet',impact:'Impact'};const values={attendre:'Ça peut attendre',cours:'Ça gêne les cours',securite:'Question de sécurité'};const identity=requester();const text=title+'\n'+new Date().toLocaleString('fr-BE')+(identity?'\n\n'+identity:'')+'\n\n'+Array.from(data).map(([k,v])=>(labels[k]||k)+' : '+(values[v]||v)).join('\n\n');root.replaceChildren(el('h3','Votre demande est prête'),el('p','Relisez-la, puis choisissez comment la transmettre. Rien n’a encore été envoyé.'));const summary=el('pre',text,'request-summary');root.append(summary);const row=actions(root);button(row,'Télécharger la demande',()=>download('demande-'+kind+'.txt',text,'text/plain;charset=utf-8'));const state=el('p',null,'app-status');state.role='status';button(row,'Copier le texte',async()=>{try{await navigator.clipboard.writeText(text);state.textContent='Texte copié.';}catch{const selection=window.getSelection();const range=document.createRange();range.selectNodeContents(summary);selection.removeAllRanges();selection.addRange(range);state.textContent='Texte sélectionné : utilisez Ctrl+C (ou Copier sur mobile).';}});if(config.contacts[kind]){const a=el('a','Préparer l’e-mail');a.href='mailto:'+config.contacts[kind]+'?subject='+encodeURIComponent('[ISMV] '+title)+'&body='+encodeURIComponent(text);row.append(a);root.append(el('p','Votre application de messagerie s’ouvrira. Vérifiez puis envoyez l’e-mail depuis celle-ci.','settings-note'));}else root.append(el('p','L’adresse de l’équipe reste à renseigner. Vous pouvez télécharger ou copier la demande et la transmettre par votre canal habituel.','settings-note'));root.append(state);row.querySelector('button').focus();}
};
document.addEventListener('DOMContentLoaded',apply);
})();

