(function(){
'use strict';
const core=window.ISMVMicrosoftCore;
const base=new URL('./',location.href);
const login=document.getElementById('microsoft-login');
const status=document.getElementById('login-status');
const accountArea=document.getElementById('account-area');
const remember=document.getElementById('remember-session');
let client,account,profile,initError;
let rememberValue=false;
try{rememberValue=localStorage.getItem('ismv-remember')==='yes';}catch{}
if(remember)remember.checked=rememberValue;
function message(value){if(status)status.textContent=value;}
function errorText(e){
 const code=e?.errorCode||'';
 if(code==='user_cancelled'||code==='access_denied')return 'Connexion annulée ou refusée. Vous pouvez réessayer.';
 if(code==='invalid_resource'||/AADSTS50011|redirect_uri/i.test(e?.message||''))return 'L’adresse de cette application doit être activée dans Microsoft par le responsable informatique.';
 if(e?.status===403)return 'Utilisez votre compte @'+core.domain+'.';
 return 'La connexion Microsoft n’a pas abouti. Réessayez ou choisissez votre compte scolaire.';
}
function clearSchoolData(){window.schoolAgenda?.close();window.dispatchEvent(new Event('ismv-signout'));document.getElementById('drawer-body')?.replaceChildren();}
function loginUrl(){return new URL('index.html',base).href;}
function callbackUrl(){return new URL('auth.html',base).href;}
function createClient(remembered){return new msal.PublicClientApplication({
 auth:{clientId:core.clientId,authority:'https://login.microsoftonline.com/'+core.tenant,redirectUri:callbackUrl(),postLogoutRedirectUri:loginUrl()},
 cache:{cacheLocation:remembered?'localStorage':'sessionStorage'},
 system:{loggerOptions:{piiLoggingEnabled:false,loggerCallback(){}}}
});}
async function redirect(scopes,extra={}){
 await ready;
 if(initError)throw initError;
 try{
  sessionStorage.setItem('ismv-return-agenda',scopes.includes('Files.Read.All')?'yes':'no');
  sessionStorage.setItem('ismv-return-documents',scopes.includes('Files.ReadWrite.AppFolder')?'yes':'no');
 }catch{}
 await client.acquireTokenRedirect({scopes,account:account||undefined,redirectUri:callbackUrl(),...extra});
}
async function verify(){
 if(!account)return null;
 const token=await client.acquireTokenSilent({scopes:['User.Read'],account,redirectUri:callbackUrl()});
 const r=await fetch('https://graph.microsoft.com/v1.0/me?$select=id,displayName,userPrincipalName',{
  method:'GET',headers:{Authorization:'Bearer '+token.accessToken},cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(20000)
 });
 if(!r.ok)throw Object.assign(Error('profile'),{status:r.status});
 const p=await r.json();
 if(!core.allowed(account,p))throw Object.assign(Error('domain'),{status:403});
 profile=p;return p;
}
const ready=(async()=>{
 try{
  if(location.protocol!=='https:'&&!['localhost','127.0.0.1'].includes(location.hostname))throw Error('https');
  client=createClient(rememberValue);
  await client.initialize();
  const result=await client.handleRedirectPromise({navigateToLoginRequestUrl:false});
  account=result?.account||client.getActiveAccount()||client.getAllAccounts().find(a=>a.tenantId===core.tenant);
  if(account){client.setActiveAccount(account);await verify();}
  if(login){
   login.removeAttribute('aria-disabled');
   if(profile){
    let panel='';try{
     panel=sessionStorage.getItem('ismv-return-documents')==='yes'?'documents':sessionStorage.getItem('ismv-return-agenda')==='yes'?'agenda':'';
     sessionStorage.removeItem('ismv-return-agenda');sessionStorage.removeItem('ismv-return-documents');
    }catch{}
    location.replace(new URL('portail.html'+(panel?'?'+panel+'=1':''),base).href);return;
   }
   message('Votre compte scolaire donne accès à vos outils et au planning en lecture seule.');
  }
  if(accountArea){
   if(!profile){clearSchoolData();location.replace(loginUrl());return;}
   document.body.classList.remove('auth-pending');
   const name=document.createElement('span');name.textContent=profile.displayName||profile.userPrincipalName;
   const signout=document.createElement('button');signout.type='button';signout.textContent='Se déconnecter';
   signout.onclick=async()=>{
    const previous=account;profile=null;account=null;clearSchoolData();document.body.classList.add('auth-pending');
    try{await client.logoutRedirect({account:previous,postLogoutRedirectUri:loginUrl()});}
    catch{await client.clearCache({account:previous}).catch(()=>{});location.replace(loginUrl());}
   };
   accountArea.replaceChildren(name,signout);
   let returnPanel='';try{
    returnPanel=sessionStorage.getItem('ismv-return-documents')==='yes'?'documents':sessionStorage.getItem('ismv-return-agenda')==='yes'?'agenda':'';
    sessionStorage.removeItem('ismv-return-agenda');sessionStorage.removeItem('ismv-return-documents');
   }catch{}
   if(!returnPanel&&new URL(location.href).searchParams.has('documents')){returnPanel='documents';history.replaceState(null,'',location.pathname);}
   if(returnPanel)document.querySelector('[data-open="'+returnPanel+'"]')?.click();
  }
 }catch(e){initError=e;clearSchoolData();
  if(accountArea){location.replace(new URL('index.html?connexion=1',base).href);return;}
  message(errorText(e));login?.removeAttribute('aria-disabled');
 }
})();
window.schoolMicrosoft={
 getUser(){return profile?{id:profile.id,name:profile.displayName,email:profile.userPrincipalName}:null;},
 async connectDocuments(){clearSchoolData();await redirect(['User.Read','Files.ReadWrite.AppFolder']);},
 async getDocumentsToken(){
  await ready;if(initError)throw initError;if(!profile||!account)throw Object.assign(Error('session'),{status:401});
  const result=await client.acquireTokenSilent({scopes:['Files.ReadWrite.AppFolder'],account,redirectUri:callbackUrl()});return result.accessToken;
 },
 async connectAgenda(){clearSchoolData();await redirect(['User.Read',...core.readScopes]);},
 getWorkbook:core.workbookReader({getToken:async()=>{
  await ready;if(initError)throw initError;if(!profile||!account)throw Object.assign(Error('session'),{status:401});
  const result=await client.acquireTokenSilent({scopes:core.readScopes,account,redirectUri:callbackUrl()});return result.accessToken;
 }})
};
if(login){
 login.href='#connexion-microsoft';
 login.onclick=async e=>{e.preventDefault();login.setAttribute('aria-disabled','true');message('Ouverture de Microsoft…');
  try{
   await ready;
   const choice=!!remember?.checked;
   if(choice!==rememberValue){
    try{localStorage.setItem('ismv-remember',choice?'yes':'no');}catch{}
    await client.clearCache();client=createClient(choice);await client.initialize();rememberValue=choice;
   }
   if(initError){initError=null;}
   await client.loginRedirect({scopes:['User.Read',...core.readScopes],prompt:'select_account',redirectUri:callbackUrl()});
  }catch(e){message(errorText(e));login.removeAttribute('aria-disabled');}
 };
 document.getElementById('school-domain').textContent='@'+core.domain;
 document.getElementById('welcome-guides').onclick=()=>window.schoolGuides.open();
}
addEventListener('pageshow',event=>{if(event.persisted){clearSchoolData();location.reload();}});
})();
