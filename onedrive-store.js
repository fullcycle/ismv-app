(function(host){
'use strict';
const TENANT='950239bd-4a8b-43cc-8e76-dcb333b1a768';
const BASE='https://graph.microsoft.com/v1.0/me/drive';
const MAX_FILE_BYTES=10*1024*1024;
const MIME={pdf:'application/pdf',png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation',odt:'application/vnd.oasis.opendocument.text',ods:'application/vnd.oasis.opendocument.spreadsheet',odp:'application/vnd.oasis.opendocument.presentation',doc:'application/msword',xls:'application/vnd.ms-excel',ppt:'application/vnd.ms-powerpoint',txt:'text/plain',rtf:'application/rtf'};
const PREFIX=/^ismv-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}--/i;
function error(message,status){return Object.assign(Error(message),status?{status}:{});}
function ownerKey(user){return user&&typeof user.id==='string'&&user.id.trim()?JSON.stringify([TENANT,user.id.trim().toLowerCase()]):null;}
function id(value){if(typeof value!=='string'||!/^[a-z0-9!_-]{1,256}$/i.test(value))throw error('Ce fichier ne fait pas partie de votre dossier ISMV App.',403);return value;}
function cleanName(value){
 if(typeof value!=='string')throw error('Le nom de ce fichier est invalide.');
 const name=value.normalize('NFC').replace(/[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069<>:"/\\|?*#%]/g,'_').trim().replace(/^\.+/,'').replace(/[. ]+$/,'');
 if(!name||name==='.'||name==='..')throw error('Le nom de ce fichier est invalide.');
 const dot=name.lastIndexOf('.'),ext=name.slice(dot+1).toLowerCase();
 if(dot<1||!MIME[ext])throw error('Ce format de document n’est pas accepté.');
 return name.slice(0,dot).slice(0,140)+'.'+ext;
}
function directName(value){return typeof value==='string'&&value.length<=255&&!/[\u0000-\u001f\u007f/\\]/.test(value)&&value!=='.'&&value!=='..';}
function downloadUrl(value){try{const u=new URL(value);return u.protocol==='https:'&&['ismverviers.sharepoint.com','ismverviers-my.sharepoint.com'].includes(u.hostname)&&!u.username&&!u.password&&!u.port?u.href:null;}catch{return null;}}
function row(item,root){
 if(!item||!item.file||item.folder||item.remoteItem||!directName(item.name)||item.parentReference?.id!==root.id)return null;
 if(root.parentReference?.driveId&&item.parentReference?.driveId!==root.parentReference.driveId)return null;
 if(!Number.isSafeInteger(item.size)||item.size<0||item.size>MAX_FILE_BYTES)return null;
 let name;try{id(item.id);name=cleanName(item.name.replace(PREFIX,''));}catch{return null;}
 const ext=name.split('.').pop(),time=Date.parse(item.createdDateTime||item.lastModifiedDateTime||'');
 return {id:item.id,name,size:item.size,type:MIME[ext],preview:['pdf','png','jpg','jpeg'].includes(ext),added:Number.isFinite(time)?time:0};
}
function createStore({getUser,getToken,request=host.fetch.bind(host),uuid=()=>host.crypto.randomUUID()}={}){
 if(typeof getUser!=='function'||typeof getToken!=='function')throw error('La connexion à votre OneDrive n’est pas disponible.');
 let generation=0;
 const invalidate=()=>{generation++;};
 host.addEventListener?.('ismv-signout',invalidate);
 host.addEventListener?.('ismv-account-changed',invalidate);
 function check(owner,version=generation){if(!owner||owner!==ownerKey(getUser())||version!==generation)throw error('Votre compte a changé. Rouvrez Mes documents.',401);}
 async function start(owner){
  const version=generation;check(owner,version);
  let token;try{token=await getToken();}catch(e){check(owner,version);if(e?.name==='InteractionRequiredAuthError'||['interaction_required','consent_required','login_required','no_tokens_found','no_account_error','token_refresh_required'].includes(e?.errorCode))throw error('Connectez votre OneDrive pour retrouver vos documents.',428);throw e;}
  check(owner,version);token=typeof token==='string'?token:token?.accessToken;
  if(!token)throw error('Reconnectez votre compte Microsoft.',401);
  return {owner,version,token};
 }
 function failure(status){return error(status===401?'Reconnectez votre compte Microsoft.':status===403?'Votre compte ne peut pas accéder au dossier OneDrive de cette application.':status===404?'Ce document ou votre OneDrive n’est plus disponible.':status===507?'Votre OneDrive est plein. Libérez de la place avant d’ajouter un document.':status===412?'Le document a changé. Actualisez la liste avant de le supprimer.':status===429?'Microsoft demande de patienter. Réessayez dans un instant.':'Microsoft n’a pas pu terminer cette opération. Réessayez.',status);}
 async function graph(op,url,options={}){
  check(op.owner,op.version);
  const response=await request(url,{method:'GET',...options,headers:{Authorization:'Bearer '+op.token,...options.headers},credentials:'omit',cache:'no-store',redirect:'error',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(30000)});
  check(op.owner,op.version);if(!response.ok)throw failure(response.status);return response;
 }
 async function json(op,url){const response=await graph(op,url),value=await response.json();check(op.owner,op.version);return value;}
 async function folder(op){const root=await json(op,BASE+'/special/approot');id(root.id);if(!root.folder||root.remoteItem)throw error('Le dossier OneDrive de l’application est indisponible.');return root;}
 function childPath(root,name){if(!directName(name))throw error('Ce document est en dehors de votre dossier ISMV App.',403);return BASE+'/items/'+encodeURIComponent(id(root.id))+':/'+encodeURIComponent(name);}
 async function children(op,root){
  const base=BASE+'/items/'+encodeURIComponent(root.id)+'/children',items=[];let next=base+'?$select=id,name,size,file,parentReference,createdDateTime,lastModifiedDateTime,eTag&$top=200',pages=0;
  while(next){
   if(++pages>50)throw error('Ce dossier contient trop de documents pour être affiché.');
   const page=await json(op,next);if(!Array.isArray(page.value))throw error('Microsoft n’a pas renvoyé la liste des documents.');
   for(const item of page.value){const record=row(item,root);if(record)items.push({item,record});}
   next=page['@odata.nextLink']||'';
   if(next){let u;try{u=new URL(next);}catch{throw error('La suite de la liste de documents est invalide.');}if(u.origin!=='https://graph.microsoft.com'||u.pathname!==new URL(base).pathname||u.username||u.password||u.hash)throw error('La suite de la liste de documents est invalide.');next=u.href;}
  }
  return items;
 }
 async function selected(op,root,fileId){
  id(fileId);const match=(await children(op,root)).find(value=>value.record.id===fileId);
  if(!match)throw error('Ce document ne fait pas partie de votre dossier ISMV App.',403);
  const meta=await json(op,childPath(root,match.item.name)),record=row(meta,root);
  if(!record||record.id!==fileId)throw error('Ce document a changé. Actualisez la liste.',403);
  return {meta,record,path:childPath(root,match.item.name)};
 }
 async function validate(file){
  if(!file||!(file.blob instanceof Blob)||!Number.isSafeInteger(file.size)||file.size<=0||file.size>MAX_FILE_BYTES||file.blob.size!==file.size)throw error('Chaque document doit être non vide et ne pas dépasser 10 Mo.');
  const name=cleanName(file.name),ext=name.split('.').pop(),mime=MIME[ext];
  if(file.type!==mime||file.blob.type!==mime)throw error('Le contenu et le type du document ne correspondent pas.');
  const bytes=new Uint8Array(await file.blob.slice(0,16).arrayBuffer()),prefix=(...p)=>p.every((b,i)=>bytes[i]===b);
  const valid=ext==='pdf'?prefix(37,80,68,70,45):ext==='png'?prefix(137,80,78,71,13,10,26,10):['jpg','jpeg'].includes(ext)?prefix(255,216,255):['docx','xlsx','pptx','odt','ods','odp'].includes(ext)?prefix(80,75,3,4):['doc','xls','ppt'].includes(ext)?prefix(208,207,17,224,161,177,26,225):ext==='rtf'?prefix(123,92,114,116,102):!bytes.includes(0);
  if(!valid)throw error('Le contenu ne correspond pas au format du document.');
  return {name,mime,blob:file.blob};
 }
 async function bytes(response,op){
  const declared=Number(response.headers.get('content-length'));if(Number.isFinite(declared)&&declared>MAX_FILE_BYTES)throw error('Ce document dépasse 10 Mo.');
  if(response.body?.getReader){const reader=response.body.getReader(),parts=[];let size=0;try{while(true){const part=await reader.read();check(op.owner,op.version);if(part.done)break;size+=part.value.byteLength;if(size>MAX_FILE_BYTES)throw error('Ce document dépasse 10 Mo.');parts.push(part.value);}}catch(e){await reader.cancel().catch(()=>{});throw e;}return parts;}
  const buffer=await response.arrayBuffer();check(op.owner,op.version);if(buffer.byteLength>MAX_FILE_BYTES)throw error('Ce document dépasse 10 Mo.');return [buffer];
 }
 const store={
  async list(owner){const op=await start(owner),root=await folder(op),found=await children(op,root);check(owner,op.version);return found.map(value=>value.record).sort((a,b)=>b.added-a.added||a.name.localeCompare(b.name,'fr'));},
  async add(owner,prepared){
   const op=await start(owner);if(!Array.isArray(prepared)||!prepared.length)throw error('Choisissez au moins un document.');
   const files=[];for(const file of prepared){files.push(await validate(file));check(owner,op.version);}
   const root=await folder(op);let added=0;
   try{for(const file of files){check(owner,op.version);const nonce=uuid();if(!/^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(nonce))throw error('Impossible de préparer un nom de fichier unique.');const name='ismv-'+nonce+'--'+file.name;
     await graph(op,childPath(root,name)+':/content?@microsoft.graph.conflictBehavior=fail',{method:'PUT',headers:{'Content-Type':file.mime},body:file.blob});added++;
   }}catch(e){e.added=added;throw e;}check(owner,op.version);return added;
  },
  async remove(owner,fileId){
   const op=await start(owner),root=await folder(op),chosen=await selected(op,root,fileId);
   const tag=chosen.meta.eTag;if(typeof tag!=='string'||!tag||/[\r\n]/.test(tag))throw error('La version du document est inconnue. Actualisez la liste.');
   await graph(op,chosen.path,{method:'DELETE',headers:{'If-Match':tag}});check(owner,op.version);return true;
  },
  async get(owner,fileId){
   const op=await start(owner),root=await folder(op),chosen=await selected(op,root,fileId),url=downloadUrl(chosen.meta['@microsoft.graph.downloadUrl']);
   if(!url)throw error('Microsoft n’a pas fourni de lien de téléchargement pour ce document.');
   check(owner,op.version);const response=await request(url,{method:'GET',credentials:'omit',cache:'no-store',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(30000)});check(owner,op.version);if(!response.ok)throw failure(response.status);
   const parts=await bytes(response,op);check(owner,op.version);return {...chosen.record,blob:new Blob(parts,{type:chosen.record.type})};
  },
  dispose(){generation++;host.removeEventListener?.('ismv-signout',invalidate);host.removeEventListener?.('ismv-account-changed',invalidate);}
 };
 store.download=store.get;return store;
}
const api={createStore,ownerKey,MAX_FILE_BYTES,downloadUrl,cleanName};host.ISMVOneDrive=api;
if(typeof module==='object'&&module.exports)module.exports=api;
})(globalThis);
