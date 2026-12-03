(function(root){
'use strict';
const tenant='950239bd-4a8b-43cc-8e76-dcb333b1a768';
const clientId='2cffbe31-971d-4778-8106-bb8ed9bbb851';
const domain='saintmichelverviers.be';
const item='https://graph.microsoft.com/v1.0/drives/b!UB5D48XAOkCnZ2Nyc_ihtG2LMs-CmuJDinv1OPtrZDtuzCBS-Y2tSbiJ3mhoqkqL/items/01QAPPYGEZWVTGYT67UFCJ664WO3E7K3GC';
const readScopes=['Files.Read.All'];
const cap=4*1024*1024;
function allowed(account,profile){
 const email=profile?.userPrincipalName||'';
 return account?.tenantId===tenant&&typeof profile?.id==='string'&&email.toLowerCase().endsWith('@'+domain);
}
function downloadUrl(value){
 try{const u=new URL(value);return u.protocol==='https:'&&u.hostname==='ismverviers.sharepoint.com'&&!u.username&&!u.password?u.href:null;}catch{return null;}
}
function statusResponse(status){return {ok:false,status,headers:new Headers(),async arrayBuffer(){return new ArrayBuffer(0);}};}
// Every refresh asks Graph again. Only GET is available, even for a school editor.
function workbookReader({getToken,request=fetch}){
 return async function getWorkbook({signal}={}){
  let token;try{token=await getToken();}catch(e){
   if([401,403,428].includes(e?.status))return statusResponse(e.status);
   if(e?.name==='InteractionRequiredAuthError'||['interaction_required','consent_required','login_required','no_tokens_found','no_account_error','token_refresh_required'].includes(e?.errorCode))return statusResponse(428);
   throw e;
  }
  if(signal?.aborted)throw new DOMException('Aborted','AbortError');
  const response=await request(item+'?$select=id,name,size,eTag,lastModifiedDateTime,@microsoft.graph.downloadUrl',{
   method:'GET',headers:{Authorization:'Bearer '+token},cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer',signal
  });
  if(!response.ok)return statusResponse(response.status);
  const meta=await response.json();
  if(meta.size>cap)throw Error('Le planning dépasse la taille maximale de 4 Mo.');
  const url=downloadUrl(meta['@microsoft.graph.downloadUrl']);
  if(!url){
   let host='';try{host=new URL(meta['@microsoft.graph.downloadUrl']).hostname;}catch{}
   throw Error(host?'Le lien de lecture Microsoft utilise un autre serveur : '+host+'.':'Microsoft n’a pas fourni le lien de téléchargement du planning.');
  }
  const file=await request(url,{method:'GET',cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer',signal});
  if(!file.ok)return statusResponse(file.status);
  const bytes=await file.arrayBuffer();
  if(bytes.byteLength>cap)throw Error('Le planning dépasse la taille maximale de 4 Mo.');
  const headers=new Headers();
  if(meta.lastModifiedDateTime)headers.set('Last-Modified',meta.lastModifiedDateTime);
  return {ok:true,status:200,headers,async arrayBuffer(){return bytes;}};
 };
}
root.ISMVMicrosoftCore={tenant,clientId,domain,readScopes,cap,allowed,downloadUrl,workbookReader};
if(typeof module!=='undefined')module.exports=root.ISMVMicrosoftCore;
})(globalThis);
