(function(){
'use strict';
const core=window.ISMVMicrosoftCore;
const base=new URL('./',location.href);
const login=document.getElementById('microsoft-login');
const status=document.getElementById('login-status');
const accountArea=document.getElementById('account-area');
const remember=document.getElementById('remember-session');
let client,account,profile,initError,resumePromise,resumeError,recovery;
let authEpoch=0,initialComplete=false;
const sessionWaiters=new Set();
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
function clearSchoolData(reason='signout'){
 window.schoolNavigation?.setEnabled(false);window.schoolNavigation?.reset();
 window.schoolAgenda?.close();window.schoolPersonalDocuments?.close();
 if(reason==='account'){
  window.dispatchEvent(new Event('ismv-accountchange'));
  window.dispatchEvent(new Event('ismv-account-changed'));
 }else window.dispatchEvent(new Event('ismv-signout'));
 document.getElementById('drawer-body')?.replaceChildren();
}
function loginUrl(){return new URL('index.html',base).href;}
function callbackUrl(){return new URL('auth.html',base).href;}
function createClient(remembered){return new msal.PublicClientApplication({
 auth:{clientId:core.clientId,authority:'https://login.microsoftonline.com/'+core.tenant,redirectUri:callbackUrl(),postLogoutRedirectUri:loginUrl()},
 cache:{cacheLocation:remembered?'localStorage':'sessionStorage'},
 system:{loggerOptions:{piiLoggingEnabled:false,loggerCallback(){}}}
});}
async function redirect(scopes,extra={}){
 await waitForSession();const version=authEpoch;
 try{
  sessionStorage.setItem('ismv-return-agenda',scopes.includes('Files.Read.All')?'yes':'no');
  sessionStorage.setItem('ismv-return-documents',scopes.includes('Files.ReadWrite.AppFolder')?'yes':'no');
 }catch{}
 try{await client.acquireTokenRedirect({scopes,account:account||undefined,redirectUri:callbackUrl(),...extra});}
 catch(e){if(version===authEpoch&&profile&&account)window.schoolNavigation?.setEnabled(true);throw e;}
}
function identity(value){return value?.homeAccountId||value?.localAccountId||value?.username||'';}
function sessionFailure(){return Object.assign(Error('Reconnectez votre compte scolaire.'),{status:401});}
function assertCurrent(expected,version){
 if(version!==authEpoch||!account||identity(account)!==identity(expected))throw Object.assign(sessionFailure(),{stale:true});
 const active=client.getActiveAccount();
 if(!active||identity(active)!==identity(expected))throw sessionFailure();
}
function currentAccount(){return client.getActiveAccount()||client.getAllAccounts().find(a=>a.tenantId===core.tenant)||null;}
async function verify(expected=account,version=authEpoch){
 if(!expected)return null;
 const token=await client.acquireTokenSilent({scopes:['User.Read'],account:expected,redirectUri:callbackUrl()});
 assertCurrent(expected,version);
 const r=await fetch('https://graph.microsoft.com/v1.0/me?$select=id,displayName,userPrincipalName',{
  method:'GET',headers:{Authorization:'Bearer '+token.accessToken},cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(20000)
 });
 assertCurrent(expected,version);
 if(!r.ok)throw Object.assign(Error('profile'),{status:r.status});
 const p=await r.json();
 assertCurrent(expected,version);
 if(!core.allowed(expected,p))throw Object.assign(Error('domain'),{status:403});
 profile=p;return p;
}
function hideRecovery(){recovery?.region.remove();recovery=null;document.body.classList.remove('has-session-recovery');}
function connectionRequired(e){return [401,403,428].includes(e?.status)||e?.name==='InteractionRequiredAuthError'||['interaction_required','consent_required','login_required','no_tokens_found','no_account_error','token_refresh_required'].includes(e?.errorCode);}
function showRecovery(e){
 if(!recovery){
  const region=document.createElement('section');region.id='session-recovery';region.className='session-recovery';region.setAttribute('role','region');region.setAttribute('aria-labelledby','session-recovery-title');
  const title=document.createElement('h2');title.id='session-recovery-title';
  const state=document.createElement('p');state.id='session-recovery-status';state.setAttribute('role','status');state.setAttribute('aria-live','polite');
  const actions=document.createElement('div');actions.className='session-recovery-actions';
  const retry=document.createElement('button');retry.id='session-retry';retry.type='button';retry.textContent='Réessayer';retry.onclick=()=>resumeSession();
  const signin=document.createElement('button');signin.id='session-signin';signin.type='button';signin.textContent='Se connecter';signin.onclick=()=>freshLogin();
  actions.append(retry,signin);region.append(title,state,actions);document.body.append(region);recovery={region,title,state,retry,signin};
 }
 const busy=!e;
 recovery.title.textContent=busy?'Vérification de votre compte':connectionRequired(e)?'Retrouver votre compte scolaire':'La connexion répond mal';
 recovery.state.textContent=busy?'Un instant, nous retrouvons votre accès au portail.':connectionRequired(e)?'Votre session doit être confirmée. Connectez-vous avec votre compte scolaire.':'Impossible de vérifier votre connexion pour le moment. Votre agenda et vos fichiers restent masqués.';
 recovery.retry.hidden=busy;recovery.signin.hidden=busy;
 document.body.classList.add('auth-pending');document.body.classList.add('has-session-recovery');
}
async function freshLogin(){
 const version=++authEpoch;profile=null;account=null;resumeError=null;clearSchoolData('account');showRecovery();
 try{await ready;if(version!==authEpoch)return;await client.loginRedirect({scopes:['User.Read',...core.readScopes],prompt:'select_account',redirectUri:callbackUrl()});}
 catch(e){if(version===authEpoch){resumeError=e;showRecovery(e);}}
}
async function signOut(){
 const previous=account;authEpoch++;profile=null;account=null;resumeError=sessionFailure();clearSchoolData();hideRecovery();document.body.classList.add('auth-pending');
 for(const cancel of sessionWaiters)cancel(resumeError);sessionWaiters.clear();
 try{await client.logoutRedirect({account:previous,postLogoutRedirectUri:loginUrl()});}
 catch{await client.clearCache({account:previous}).catch(()=>{});location.replace(loginUrl());}
}
function showAccount(){
 if(!accountArea||!profile)return;
 const name=document.createElement('span');name.className='account-name';name.textContent=String(profile.displayName||'').trim()||profile.userPrincipalName;
 const signout=document.createElement('button');signout.className='account-signout';signout.type='button';signout.textContent='Se déconnecter';signout.onclick=signOut;
 accountArea.replaceChildren(name,signout);hideRecovery();document.body.classList.remove('auth-pending');window.schoolNavigation?.setEnabled(true);
}
function requestedPanel(){
 let panel='';try{
  panel=sessionStorage.getItem('ismv-return-documents')==='yes'?'documents':sessionStorage.getItem('ismv-return-agenda')==='yes'?'agenda':'';
  sessionStorage.removeItem('ismv-return-agenda');sessionStorage.removeItem('ismv-return-documents');
 }catch{}
 const url=new URL(location.href);
 if(!panel)panel=url.searchParams.get('documents')==='1'?'documents':url.searchParams.get('agenda')==='1'?'agenda':'';
 if(panel&&url.searchParams.get(panel)==='1'){
  url.searchParams.delete(panel);history.replaceState(history.state,'',url.pathname+url.search+url.hash);
 }
 return panel;
}
function resumeSession(){
 if(!accountArea)return Promise.resolve(false);
 if(resumePromise)return resumePromise;
 const previousEpoch=authEpoch,startedDuringInit=!initialComplete;profile=null;resumeError=null;clearSchoolData('account');showRecovery();
 let version=previousEpoch;
 const task=(async()=>{
  await ready;if(previousEpoch!==authEpoch)throw Object.assign(sessionFailure(),{stale:true});
  version=++authEpoch;profile=null;
  if(startedDuringInit){clearSchoolData('account');showRecovery();}
  account=currentAccount();
  if(!account)throw sessionFailure();
  client.setActiveAccount(account);await verify(account,version);
  assertCurrent(account,version);initError=null;resumeError=null;showAccount();return true;
 })().catch(e=>{
  if(e?.stale||version!==authEpoch)return false;
  profile=null;resumeError=e;showRecovery(e);return false;
 });
 const pending=task.finally(()=>{if(resumePromise===pending)resumePromise=null;});resumePromise=pending;return pending;
}
async function waitForSession(){
 await ready;
 if(resumeError&&!profile&&!account)throw resumeError;
 // Recheck the mutable promise: another pageshow can start while this await resumes.
 while(resumePromise)await new Promise((resolve,reject)=>{
  const pending=resumePromise,cancel=e=>reject(e);sessionWaiters.add(cancel);
  pending.then(value=>{sessionWaiters.delete(cancel);resolve(value);},e=>{sessionWaiters.delete(cancel);reject(e);});
 });
 if(resumeError)throw resumeError;if(initError)throw initError;
 if(!profile||!account)throw sessionFailure();
}
async function scopedToken(scopes){
 await waitForSession();const expected=account,version=authEpoch;
 const result=await client.acquireTokenSilent({scopes,account:expected,redirectUri:callbackUrl()});assertCurrent(expected,version);return result.accessToken;
}
const ready=(async()=>{
 const version=authEpoch;
 try{
  if(location.protocol!=='https:'&&!['localhost','127.0.0.1'].includes(location.hostname))throw Error('https');
  client=createClient(rememberValue);
  await client.initialize();
  const result=await client.handleRedirectPromise({navigateToLoginRequestUrl:false});
  account=result?.account||currentAccount();
  if(account){client.setActiveAccount(account);await verify(account,version);}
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
   showAccount();const returnPanel=requestedPanel();
   if(returnPanel)document.querySelector('[data-open="'+returnPanel+'"]')?.click();
  }
 }catch(e){if(e?.stale||version!==authEpoch)return;initError=e;profile=null;clearSchoolData();
  if(accountArea){location.replace(new URL('index.html?connexion=1',base).href);return;}
  message(errorText(e));login?.removeAttribute('aria-disabled');if(login)window.schoolNavigation?.setEnabled(true);
 }finally{initialComplete=true;}
})();
window.schoolMicrosoft={
 getUser(){return profile?{id:profile.id,name:profile.displayName,email:profile.userPrincipalName}:null;},
 async connectDocuments(){clearSchoolData();await redirect(['User.Read','Files.ReadWrite.AppFolder']);},
 async getDocumentsToken(){
  return scopedToken(['Files.ReadWrite.AppFolder']);
 },
 async connectAgenda(){clearSchoolData();await redirect(['User.Read',...core.readScopes]);},
 getWorkbook:core.workbookReader({getToken:()=>scopedToken(core.readScopes)})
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
addEventListener('pageshow',event=>{
 if(!event.persisted)return;
 if(login){login.removeAttribute('aria-disabled');message('Vous pouvez reprendre la connexion avec votre compte scolaire.');window.schoolNavigation?.setEnabled(true);return;}
 void resumeSession();
});
})();
