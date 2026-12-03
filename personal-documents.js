(function(host){
'use strict';
const MAX_FILE_BYTES=10*1024*1024,MAX_TOTAL_BYTES=100*1024*1024;
const TENANT='950239bd-4a8b-43cc-8e76-dcb333b1a768';
const formats={
 pdf:['application/pdf','pdf'],png:['image/png','png'],jpg:['image/jpeg','jpeg'],jpeg:['image/jpeg','jpeg'],
 docx:['application/vnd.openxmlformats-officedocument.wordprocessingml.document','zip'],
 xlsx:['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','zip'],
 pptx:['application/vnd.openxmlformats-officedocument.presentationml.presentation','zip'],
 odt:['application/vnd.oasis.opendocument.text','zip'],ods:['application/vnd.oasis.opendocument.spreadsheet','zip'],odp:['application/vnd.oasis.opendocument.presentation','zip'],
 doc:['application/msword','office'],xls:['application/vnd.ms-excel','office'],ppt:['application/vnd.ms-powerpoint','office'],
 txt:['text/plain','text'],rtf:['application/rtf','rtf']
};
const ACCEPT=Object.keys(formats).map(x=>'.'+x).join(',');
function ownerKey(user,tenant=TENANT){
 if(!user||typeof user.id!=='string'||!user.id.trim()||typeof tenant!=='string'||!tenant.trim())return null;
 return JSON.stringify([tenant.trim().toLowerCase(),user.id.trim().toLowerCase()]);
}
function filePolicy(file){
 if(!file||typeof file.name!=='string'||!Number.isSafeInteger(file.size)||file.size<=0)throw Error('Choisissez un fichier non vide.');
 const name=file.name.replace(/[\u0000-\u001f\u007f/\\]/g,'_').trim().slice(0,220);
 const ext=name.split('.').pop().toLowerCase(),format=formats[ext];
 if(!format)throw Error('« '+name+' » : format non accepté. Choisissez un PDF, une image JPG/PNG ou un document Office.');
 if(file.size>MAX_FILE_BYTES)throw Error('« '+name+' » dépasse 10 Mo.');
 if(/(?:text\/html|image\/svg\+xml|(?:java|ecma)script|x-msdownload|x-executable)/i.test(file.type||''))throw Error('« '+name+' » : ce type de fichier n’est pas accepté.');
 return {name,mime:format[0],signature:format[1],preview:['pdf','png','jpeg'].includes(format[1])};
}
async function prepareFiles(files){
 const prepared=[];
 for(const file of files){
   const policy=filePolicy(file),bytes=new Uint8Array(await file.slice(0,16).arrayBuffer());
   const prefix=(...values)=>values.every((value,i)=>bytes[i]===value);
   const valid={pdf:()=>prefix(37,80,68,70,45),png:()=>prefix(137,80,78,71,13,10,26,10),jpeg:()=>prefix(255,216,255),zip:()=>prefix(80,75,3,4),office:()=>prefix(208,207,17,224,161,177,26,225),rtf:()=>prefix(123,92,114,116,102),text:()=>!bytes.includes(0)};
   if(!valid[policy.signature]())throw Error('« '+policy.name+' » : le contenu ne correspond pas au format annoncé.');
   prepared.push({name:policy.name,size:file.size,type:policy.mime,preview:policy.preview,blob:new Blob([file],{type:policy.mime})});
 }
 return prepared;
}
function storageError(error){
 if(error?.name==='QuotaExceededError')return Error('Le stockage de ce navigateur est plein. Supprimez quelques fichiers ou libérez de la place sur cet appareil.');
 if(error?.name==='SecurityError'||error?.name==='InvalidStateError'||error?.name==='NotSupportedError')return Error('Le navigateur bloque l’enregistrement local. Autorisez le stockage pour ce site ou essayez un autre navigateur.');
 return error instanceof Error?error:Error('Les fichiers de cet appareil ne sont pas accessibles. Réessayez.');
}
function createStore(indexedDB,{uuid=()=>host.crypto.randomUUID(),timeout=10000}={}){
 let opening;
 function database(){
   if(opening)return opening;
   opening=new Promise((resolve,reject)=>{
     if(!indexedDB){reject(Error('Ce navigateur ne permet pas l’enregistrement local des fichiers.'));return;}
     let request,finished=false;
     const timer=setTimeout(()=>fail(Error('Le stockage local ne répond pas. Fermez les autres onglets de l’application puis réessayez.')),timeout);
     function fail(error){if(finished)return;finished=true;clearTimeout(timer);reject(storageError(error));}
     try{request=indexedDB.open('ismv-personal-documents-v1',1);}catch(error){fail(error);return;}
     request.onupgradeneeded=()=>{
       const db=request.result;
       if(!db.objectStoreNames.contains('files'))db.createObjectStore('files',{keyPath:'key'}).createIndex('owner','owner',{unique:false});
     };
     request.onerror=()=>fail(request.error);
     request.onblocked=()=>fail(Error('Fermez les autres onglets de l’application puis réessayez d’ouvrir vos fichiers.'));
     request.onsuccess=()=>{
       const db=request.result;
       if(finished){db.close();return;}
       finished=true;clearTimeout(timer);
       db.onversionchange=()=>{db.close();opening=undefined;};resolve(db);
     };
   }).catch(error=>{opening=undefined;throw error;});
   return opening;
 }
 async function transaction(mode,work){
   const db=await database();
   return new Promise((resolve,reject)=>{
     let tx,value,failure;
     try{tx=db.transaction('files',mode);}catch(error){reject(storageError(error));return;}
     tx.oncomplete=()=>resolve(value);
     tx.onerror=()=>{};
     tx.onabort=()=>reject(storageError(failure||tx.error||Error('L’enregistrement a été interrompu. Réessayez.')));
     try{work(tx.objectStore('files'),result=>{value=result;},error=>{failure=error;tx.abort();});}
     catch(error){failure=error;try{tx.abort();}catch{reject(storageError(error));}}
   });
 }
 function requireOwner(owner){if(!owner||typeof owner!=='string')throw Error('Reconnectez-vous pour retrouver vos fichiers.');}
 return {
   async list(owner){requireOwner(owner);return transaction('readonly',(store,done)=>{const r=store.index('owner').getAll(owner);r.onsuccess=()=>done(r.result.filter(row=>row.owner===owner));});},
   async add(owner,files){
     requireOwner(owner);
     for(const file of files)if(!file?.blob||!Number.isSafeInteger(file.size)||file.size<=0||file.size>MAX_FILE_BYTES||file.blob.size!==file.size)throw Error('Un fichier ne respecte pas la limite de 10 Mo.');
     return transaction('readwrite',(store,done,fail)=>{
       const r=store.index('owner').getAll(owner);
       r.onsuccess=()=>{
         const total=r.result.reduce((sum,row)=>sum+row.size,0)+files.reduce((sum,file)=>sum+file.size,0);
         if(total>MAX_TOTAL_BYTES){fail(Error('La limite de 100 Mo pour vos fichiers sur cet appareil est atteinte. Supprimez un fichier avant d’en ajouter un autre.'));return;}
         const added=files.map(file=>{const id=uuid();return {...file,owner,id,key:owner+'|'+id,added:Date.now()};});
         added.forEach(row=>store.add(row));done(added.length);
       };
     });
   },
   async remove(owner,id){requireOwner(owner);return transaction('readwrite',(store,done)=>{store.delete(owner+'|'+id);done(true);});}
 };
}
const api={MAX_FILE_BYTES,MAX_TOTAL_BYTES,ACCEPT,ownerKey,filePolicy,prepareFiles,createStore};
if(typeof module==='object'&&module.exports)module.exports=api;
if(!host.window||!host.document||!host.schoolApp)return;

const document=host.document,localStore=createStore(host.indexedDB);
let closeActive=()=>{};
const node=(tag,text,className)=>{const e=document.createElement(tag);if(text)e.textContent=text;if(className)e.className=className;return e;};
const sizeText=size=>size<1024*1024?Math.ceil(size/1024)+' Ko':new Intl.NumberFormat('fr-BE',{maximumFractionDigits:1}).format(size/(1024*1024))+' Mo';
function mount(root){
 closeActive();
 const owner=ownerKey(host.schoolMicrosoft?.getUser?.(),host.ISMVMicrosoftCore?.tenant||TENANT);
 const section=node('section',null,'personal-documents'),heading=node('h3','Mes fichiers OneDrive');
 section.append(heading,node('p','Liés à votre compte scolaire, disponibles sur vos appareils.','settings-note'));
 root.append(section);
 if(!owner){section.append(node('p','Reconnectez-vous pour retrouver vos fichiers.','app-status'));return;}
 let disposed=false;
 const urls=new Set(),timeouts=new Set(),previews=new Set(),cleanups=[],dialog=root.closest('dialog');
 function current(){
   if(disposed)return false;
   if(!section.isConnected||ownerKey(host.schoolMicrosoft?.getUser?.(),host.ISMVMicrosoftCore?.tenant||TENANT)!==owner){close();return false;}
   return true;
 }
 function close(){
   if(disposed)return;disposed=true;
   cleanups.forEach(cleanup=>cleanup());
   for(const url of urls)URL.revokeObjectURL(url);urls.clear();
   for(const timer of timeouts)clearTimeout(timer);timeouts.clear();
   for(const preview of previews)try{preview.close();}catch{}previews.clear();
   observer.disconnect();dialog?.removeEventListener('close',close);
   host.removeEventListener('ismv-signout',close);host.removeEventListener('ismv-accountchange',checkAccount);host.removeEventListener('pagehide',close);
   document.removeEventListener('visibilitychange',checkAccount);
   section.replaceChildren();section.remove();
 }
 closeActive=close;
 function checkAccount(){current();}
 const observer=new MutationObserver(()=>{if(!current())return;if(dialog&&!dialog.open)close();});
 observer.observe(document.documentElement,{childList:true,subtree:true});
 if(dialog)observer.observe(dialog,{attributes:true,attributeFilter:['open']});
 dialog?.addEventListener('close',close);host.addEventListener('ismv-signout',close);host.addEventListener('ismv-accountchange',checkAccount);host.addEventListener('pagehide',close);document.addEventListener('visibilitychange',checkAccount);
 function trackedUrl(blob){const url=URL.createObjectURL(blob);urls.add(url);return url;}
 function anchor(url,filename){const a=node('a');a.href=url;if(filename)a.download=filename;else{a.target='_blank';a.rel='noopener noreferrer';}a.click();}
 function download(file){if(!current())return;const url=trackedUrl(file.blob);anchor(url,file.name);const timer=setTimeout(()=>{URL.revokeObjectURL(url);urls.delete(url);timeouts.delete(timer);},30000);timeouts.add(timer);}
 function preview(file,popup){
   if(!current())return;
   // Types fixés à l’import, signatures vérifiées. Aucun nom de fichier n’est injecté dans ce HTML statique.
   const url=trackedUrl(file.blob);
   const frame='<!doctype html><html lang="fr"><meta charset="utf-8"><meta name="referrer" content="no-referrer"><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; frame-src blob:; style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'"><title>Mon fichier — ISMV</title><style>body{margin:0}iframe{display:block;width:100vw;height:100vh;border:0}</style><iframe title="Aperçu du fichier" sandbox="allow-scripts" referrerpolicy="no-referrer" src="'+url+'"></iframe></html>';
   const wrapper=trackedUrl(new Blob([frame],{type:'text/html'}));
   popup.location.replace(wrapper);
 }
 function action(parent,text,fn){const b=node('button',text,'personal-documents-action');b.type='button';b.onclick=fn;parent.append(b);return b;}
 function panel(target,store,cloud){
   let busy=false,epoch=0,connected=!cloud;
   const status=node('p',null,'app-status');status.role='status';
   const quota=node('p',null,'settings-note'),list=node('div',null,'personal-documents-list');
   const controls=node('div',null,'config-actions'),drop=node('div',null,'personal-documents-drop'),label=node('label','Ajouter des fichiers','btn');
   const picker=node('input');picker.type='file';picker.multiple=true;picker.accept=ACCEPT;picker.className='personal-documents-picker';
   label.append(picker);drop.append(label,node('p','Ou déposez-les ici · 10 Mo par fichier'+(cloud?'':' · 100 Mo au total'),'settings-note'));drop.hidden=cloud;
   const connect=action(controls,'Connecter mon OneDrive',async()=>{
     if(!current()||busy)return;setBusy(true);const task=++epoch;
     try{await host.schoolMicrosoft.connectDocuments();if(task===epoch&&current())await refresh(task);}
     catch(error){if(task===epoch&&current())showError(error);}
     finally{if(task===epoch&&current())setBusy(false);}
   });connect.hidden=true;
   const update=action(controls,'Actualiser',()=>{if(current()&&!busy)void refresh();});
   target.append(controls,drop,status,quota,list);
   cleanups.push(()=>{epoch++;list.replaceChildren();});
   function showError(error){
     if(!current())return;
     if(cloud&&[401,403,428].includes(error?.status)){
       connected=false;drop.hidden=true;list.replaceChildren();quota.textContent='';
       for(const url of urls)URL.revokeObjectURL(url);urls.clear();
       for(const popup of previews)try{popup.close();}catch{}previews.clear();
       connect.hidden=error.status===403;
       status.textContent=error.status===403?'Votre compte ne peut pas accéder à cet espace OneDrive.':error.status===401?'Reconnectez-vous pour retrouver vos fichiers OneDrive.':'Connectez votre OneDrive pour retrouver et ajouter vos fichiers.';
     }else status.textContent=cloud?String(error?.message||'OneDrive n’est pas accessible pour le moment. Réessayez.'):storageError(error).message;
   }
   function setBusy(value){busy=value;picker.disabled=value||!connected;drop.setAttribute('aria-busy',String(value));connect.disabled=value;update.disabled=value;for(const b of list.querySelectorAll('button'))b.disabled=value;}
   async function openFile(file,asPreview){
     if(!current()||busy)return;
     let popup;
     if(asPreview){
       popup=host.open('about:blank','_blank');
       if(!popup){status.textContent='Autorisez l’ouverture d’un nouvel onglet pour consulter ce fichier.';return;}
       popup.opener=null;previews.add(popup);
       try{popup.document.title='Mon fichier — ISMV';popup.document.body.textContent='Chargement de votre fichier…';}catch{}
     }
     setBusy(true);const task=++epoch;status.textContent='Chargement de votre fichier…';
     try{
       const loaded=cloud?await store.get(owner,file.id):file;
       if(task!==epoch||!current())return;
       const blob=loaded?.blob;
       if(!blob)throw Error('Ce fichier n’est plus disponible. Actualisez la liste.');
       const checked=(await prepareFiles([new File([blob],file.name,{type:blob.type})]))[0];
       if(task!==epoch||!current())return;
       if(asPreview)preview(checked,popup);else download(checked);
       status.textContent='';
     }catch(error){if(popup){try{popup.close();}catch{}previews.delete(popup);}if(task===epoch&&current())showError(error);}
     finally{if(task===epoch&&current())setBusy(false);}
   }
   function render(files){
     list.replaceChildren();const total=files.reduce((sum,file)=>sum+file.size,0);
     quota.textContent=files.length+' fichier'+(files.length===1?'':'s')+' · '+sizeText(total)+(cloud?' dans votre OneDrive':' sur 100 Mo');
     if(!files.length){list.append(node('p','Vos fichiers ajoutés apparaîtront ici.','settings-note'));return;}
     for(const file of files.sort((a,b)=>Number(b.added)-Number(a.added))){
       const row=node('article',null,'personal-documents-row'),info=node('div',null,'personal-documents-info');
       info.append(node('strong',file.name),node('span',sizeText(file.size),'settings-note'));row.append(info);
       const actions=node('div',null,'config-actions');
       if(file.preview)action(actions,'Ouvrir',()=>void openFile(file,true));
       action(actions,'Télécharger',()=>void openFile(file,false));
       action(actions,'Supprimer',async()=>{
         if(!current()||busy||!host.confirm('Supprimer « '+file.name+' » '+(cloud?'de votre espace OneDrive ISMV ?':'de cet appareil ?')))return;
         if(!current())return;setBusy(true);const task=++epoch;
         try{await store.remove(owner,file.id);if(task===epoch&&current()){await refresh(task);if(task===epoch&&current()&&connected)status.textContent=cloud?'Fichier supprimé de votre espace OneDrive ISMV.':'Fichier supprimé de cet appareil.';}}
         catch(error){if(task===epoch&&current())showError(error);}
         finally{if(task===epoch&&current())setBusy(false);}
       });
       row.append(actions);list.append(row);
     }
   }
   async function refresh(task=++epoch){
     status.textContent='Chargement de vos fichiers…';
     try{
       const files=await store.list(owner);if(task!==epoch||!current())return;
       connected=true;drop.hidden=false;connect.hidden=true;picker.disabled=busy;render(files);status.textContent='';
     }catch(error){if(task===epoch&&current())showError(error);}
   }
   async function add(files){
     if(!current()||busy||!connected||!files.length)return;setBusy(true);const task=++epoch;status.textContent=cloud?'Enregistrement dans votre OneDrive…':'Enregistrement sur cet appareil…';
     try{
       const prepared=await prepareFiles(files);if(task!==epoch||!current())return;
       const count=await store.add(owner,prepared);if(task!==epoch||!current())return;
       await refresh(task);if(task===epoch&&current()&&connected)status.textContent=count+' fichier'+(count===1?' ajouté.':'s ajoutés.');
     }catch(error){if(task===epoch&&current())showError(error);}
     finally{if(task===epoch&&current())setBusy(false);}
   }
   picker.onchange=()=>{const files=Array.from(picker.files||[]);picker.value='';void add(files);};
   for(const event of ['dragenter','dragover'])drop.addEventListener(event,e=>{e.preventDefault();if(!busy&&connected&&current())drop.classList.add('is-dragging');});
   drop.addEventListener('dragleave',()=>drop.classList.remove('is-dragging'));
   drop.addEventListener('drop',e=>{e.preventDefault();drop.classList.remove('is-dragging');void add(Array.from(e.dataTransfer?.files||[]));});
   void refresh();
 }
 const cloudRoot=node('div');section.append(cloudRoot);
 const cloud=host.ISMVOneDrive?.createStore?.({getUser:()=>host.schoolMicrosoft?.getUser?.(),getToken:()=>host.schoolMicrosoft.getDocumentsToken(),request:(...args)=>host.fetch(...args)})||{list:async()=>{throw Error('OneDrive n’est pas encore accessible. Actualisez la page.');}};
 cleanups.push(()=>cloud.dispose?.());
 panel(cloudRoot,cloud,true);
 const local=node('details'),summary=node('summary','Fichiers de cet appareil'),localRoot=node('div');
 local.append(summary,localRoot);section.append(local);
 let localMounted=false;
 local.addEventListener('toggle',()=>{
   if(!local.open||localMounted||!current())return;localMounted=true;
   localRoot.append(node('p','Vos anciens fichiers restent sur ce navigateur et ce PC. Ils ne sont pas transférés automatiquement vers OneDrive.','settings-note'));
   panel(localRoot,localStore,false);
 });
}
const original=host.schoolApp.decorate;
host.schoolApp.decorate=function(id,root){const result=original.apply(this,arguments);if(id==='documents')mount(root);return result;};
host.schoolPersonalDocuments={close:()=>closeActive()};
})(typeof globalThis==='undefined'?this:globalThis);
