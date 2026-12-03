(function(){
'use strict';
const demo=()=>window.ISMV_DEMO===true;
let closeActive=()=>{};
const dayMs=86400000;
const fmt=(v,options={})=>new Intl.DateTimeFormat('fr-BE',{...options,timeZone:'UTC'}).format(new Date(v+'T00:00:00Z'));
const iso=d=>d.toISOString().slice(0,10);
const today=()=>{const p=Object.fromEntries(new Intl.DateTimeFormat('fr-BE',{timeZone:'Europe/Brussels',year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(new Date()).map(x=>[x.type,x.value]));return [p.year,p.month,p.day].join('-');};
const add=(v,n)=>iso(new Date(Date.parse(v)+n*dayMs));
const first=v=>v.slice(0,7)+'-01';
const addMonth=(v,n)=>{const d=new Date(first(v)+'T00:00:00Z');d.setUTCMonth(d.getUTCMonth()+n);return iso(d);};
const week=v=>add(v,-((new Date(v+'T00:00:00Z').getUTCDay()+6)%7));
const fold=s=>String(s??'').normalize('NFD').replace(/\p{M}/gu,'').toLowerCase();
const elt=(tag,value,cls)=>{const e=document.createElement(tag);if(value)e.textContent=value;if(cls)e.className=cls;return e;};
const schoolYear=v=>Number(v.slice(0,4))-(Number(v.slice(5,7))<8?1:0);
const samples=[
 {start:'2026-09-01',end:'2026-09-01',title:'Atelier d’accueil (exemple)',classes:'Groupe A',staff:'Équipe A',hours:'9h00 – 10h00',place:'Salle Exemple'},
 {start:'2026-12-03',end:'2026-12-03',title:'Atelier créatif (exemple)',classes:'Groupe B',staff:'Équipe B',hours:'9h30 – 11h00',place:'Salle Exemple'},
 {start:'2026-12-03',end:'2026-12-03',title:'Réunion pédagogique (exemple)',classes:'',staff:'Toute l’équipe',hours:'À confirmer',place:''},
 {start:'2027-02-10',end:'2027-02-12',title:'Semaine thématique (exemple)',classes:'Tous les groupes',staff:'Équipe A',hours:'Journée',place:''}
];
const labels={day:'Jour',week:'Semaine',month:'Mois',year:'Année scolaire'};
function link(label,href,kind='agenda-btn'){const a=elt('a',label,kind);a.href=href;a.target='_blank';a.rel='noopener noreferrer';return a;}
function open(root) {
 closeActive();
 let data,source='',stamp='',checked='',disposed=false,request=null,refreshPending=false,connecting=false,localOnly=false;
 if(demo()){data={events:samples,periods:['2026-08-01','2027-07-01'],warnings:[]};source='Données fictives';}
 let selected=demo()?'2026-12-03':today(), mode='week', epoch=0;
 const microsoft=typeof window.schoolMicrosoft?.getWorkbook==='function'?window.schoolMicrosoft:null;
 const dialog=root.closest('dialog');
 const controls=elt('div',null,'agenda-controls'), nav=elt('div',null,'agenda-nav'), switcher=elt('div',null,'agenda-switch');
 const sourceBar=elt('div',null,'agenda-source'), top=elt('div',null,'agenda-top');
 const state=elt('p',null,'agenda-state');state.role='status';
 const input=elt('input');input.type='search';input.placeholder='Activité, classe, lieu, initiales…';input.setAttribute('aria-label','Rechercher un événement dans le planning');
 const result=elt('div',null,'agenda-view');const title=elt('h3',null,'agenda-period');
 const status=elt('p',null,'agenda-status');status.role='status';
 const selector=elt('input');selector.type='date';selector.setAttribute('aria-label','Aller à une date');
 const buttons={};
 let observer,timer;
 function mounted(){return !disposed&&root.isConnected&&sourceBar.isConnected&&(!dialog||dialog.classList.contains('drawer--agenda'));}
 function visible(){return mounted()&&document.visibilityState!=='hidden'&&(!dialog||dialog.open);}
 function clear(){data=undefined;source='';stamp='';checked='';input.value='';status.textContent='';render();}
 function close(){
   if(disposed)return;
   disposed=true;epoch++;refreshPending=false;request?.controller.abort();clearTimeout(request?.timeout);
   clearInterval(timer);observer?.disconnect();
   document.removeEventListener('visibilitychange',visibility);
   window.removeEventListener('online',resume);window.removeEventListener('pagehide',close);
   dialog?.removeEventListener('close',close);
   clear();
 }
 closeActive=close;
 function resume(){if(!mounted()){close();return;}if(visible()&&!localOnly){refreshPending=true;void loadOnline(true);}}
 function visibility(){
   if(!mounted()){close();return;}
   if(document.visibilityState==='hidden'){
     refreshPending=false;
     if(request){epoch++;request.controller.abort();}
   }else resume();
 }
 function btn(node,label,fn,name){const b=elt('button',label,'agenda-btn');b.type='button';b.onclick=fn;if(name)b.setAttribute('aria-label',name);node.append(b);return b;}
 function outline(){top.hidden=!data;controls.hidden=!data;status.hidden=!data;result.hidden=!data;}
 function jump(value,target){selected=value;mode=target;input.value='';render();title.focus();}
 function move(n){selected=mode==='month'?addMonth(selected,n):mode==='year'?schoolYear(selected)+n+'-08-01':add(selected,n*(mode==='week'?7:1));render();}
 Object.entries(labels).forEach(([id,label])=>buttons[id]=btn(switcher,label,()=>{mode=id;input.value='';render();}));
 switcher.setAttribute('role','group');switcher.setAttribute('aria-label','Vue du calendrier');
 function dateName(v){return fmt(v,{weekday:'long',day:'numeric',month:'long'});}
 btn(nav,'‹',()=>move(-1),'Période précédente');
 btn(nav,'Aujourd’hui',()=>jump(demo()?'2026-12-03':today(),mode));
 btn(nav,'›',()=>move(1),'Période suivante');
 selector.onchange=()=>{if(selector.value){selected=selector.value;input.value='';render();}};
 nav.append(selector);
 let online,consent,upload;
 if(!demo()){
   sourceBar.append(elt('span','Lecture seule','agenda-readonly'));
   if(!microsoft)sourceBar.append(link('Ouvrir le fichier Excel officiel','/agenda/source'));
   online=btn(sourceBar,'Actualiser',()=>{localOnly=false;void loadOnline(true);});
   consent=btn(sourceBar,'Connecter l’agenda Microsoft',async()=>{
     if(connecting||request||!visible())return;
     connecting=true;consent.disabled=true;
     try{
       if(microsoft)await microsoft.connectAgenda();
       else{const r=await fetch('/api/agenda/connect',{method:'POST',credentials:'same-origin'});if(!r.ok)throw Error();location.assign((await r.json()).url);}
     }catch{if(mounted())state.textContent='La connexion à l’agenda n’a pas abouti. Réessayez.';}
     finally{connecting=false;consent.disabled=false;if(microsoft&&visible())void loadOnline(true);}
   });consent.hidden=true;
   if(!microsoft){
   const picker=elt('input');picker.type='file';picker.accept='.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';picker.hidden=true;sourceBar.append(picker);
   upload=btn(sourceBar,'Importer un fichier Excel',()=>picker.click());
   picker.onchange=async()=>{const file=picker.files[0];picker.value='';if(!file)return;
     const task=++epoch;localOnly=true;refreshPending=false;request?.controller.abort();state.textContent='Lecture du classeur sur cet appareil…';
     try{if(file.size>ISMVAgendaXlsx.cap||!/\.xlsx$/i.test(file.name))throw Error('Sélectionnez un fichier Excel .xlsx de 4 Mo maximum.');
       const parsed=await ISMVAgendaXlsx.parse(await file.arrayBuffer());if(task!==epoch||!mounted())return;
       const version=Number.isFinite(file.lastModified)&&file.lastModified>0?new Date(file.lastModified).toLocaleDateString('fr-BE'):'';
       accept(parsed,'Copie Excel importée',version);state.textContent='Copie locale : aucune synchronisation automatique. Pour actualiser, importez le fichier officiel le plus récent.';
     }catch(e){if(task===epoch&&mounted())state.textContent=e.message;}};
   const tip=elt('p','Si le chargement direct est indisponible, ouvrez le fichier officiel, téléchargez-le dans SharePoint puis importez-le ci-dessus. Il reste dans la mémoire du portail jusqu’à sa fermeture.','agenda-help');
   root.append(sourceBar,state,tip);
   }else root.append(sourceBar,state);
 } else root.append(sourceBar,state);
 top.append(switcher,nav); title.tabIndex=-1;
 controls.append(input);input.oninput=render;
 root.append(top,title,controls,status,result);
 function accept(parsed,label,time){data=parsed;source=label;stamp=time;
    const years=new Set(data.periods.map(schoolYear));if(!years.has(schoolYear(selected)))selected=data.events[0]?.start??data.periods[0];render();}
 async function loadOnline(force){
    if(!mounted()){close();return;}
    if(!visible()||localOnly||demo()||connecting)return;
    if(request){refreshPending=true;return;}
    refreshPending=false;
    const task=++epoch,controller=new AbortController(),current={controller};request=current;
    if(force||!data)state.textContent='Actualisation de l’agenda…';
    online.disabled=true;
    let timedOut=false;
    const timeout=setTimeout(()=>{timedOut=true;controller.abort();},24000);
    current.timeout=timeout;
    try{
      const response=microsoft?await microsoft.getWorkbook({force:!!force,signal:controller.signal}):await fetch('/api/agenda/workbook',{cache:'no-store',credentials:'same-origin',signal:controller.signal});
      if(task!==epoch||!mounted()||controller.signal.aborted)return;
      consent.hidden=true;
      if([401,403,428].includes(response.status)){
        clear();
        consent.hidden=response.status===403||(!microsoft&&response.status===401);
        state.textContent=response.status===403?'Microsoft n’autorise pas cette connexion à lire le planning. Cela ne modifie pas vos droits dans SharePoint.':response.status===401?'Reconnectez-vous pour consulter l’agenda.':'Connectez l’agenda à votre compte Microsoft pour le consulter.';
        return;
      }
      if(!response.ok)throw Error('Impossible d’actualiser l’agenda. Réessayez.');
      const parsed=await ISMVAgendaXlsx.parse(await response.arrayBuffer());
      if(task!==epoch||!mounted()||controller.signal.aborted)return;
      const modified=response.headers.get('last-modified');
      checked=new Date().toLocaleTimeString('fr-BE',{hour:'2-digit',minute:'2-digit'});
      accept(parsed,'SharePoint',Number.isFinite(Date.parse(modified))?new Date(modified).toLocaleDateString('fr-BE'):'');
      state.textContent='Agenda à jour. Actualisation automatique chaque minute.';
    }catch(e){if(task===epoch&&mounted()&&(!controller.signal.aborted||timedOut))state.textContent=(timedOut?'L’actualisation prend trop de temps. Réessayez.':e.message)+(data?' La dernière version affichée n’a pas pu être vérifiée.':'');}
    finally{
      clearTimeout(timeout);
      if(request===current){request=null;online.disabled=false;if(refreshPending&&visible()&&!localOnly)void loadOnline(true);}
    }
 }
 function eventsOn(values,v){return values.filter(e=>e.start<=v&&e.end>=v);}
 function ordering(list){
    const key=e=>{const m=e.hours.match(/^(\d{1,2})\s*[h:]\s*(\d{2})?/i);return m?Number(m[1])*60+Number(m[2]||0):1440;};
    return list.slice().sort((a,b)=>key(a)-key(b));
 }
 function card(parent,e,showDate){
   const b=elt('article',null,'agenda-event'), heading=elt('h4',e.title);
   const hoursText=e.hours||'Heure non indiquée';
   b.append(elt('span',hoursText,'agenda-hours'),heading);
   if(showDate||e.end!==e.start)b.append(elt('p',dateName(e.start)+(e.end===e.start?'':' → '+dateName(e.end)),'agenda-eventdate'));
   const fields=elt('dl');
   for(const [name,value] of [['Classes',e.classes],['Personnes concernées',e.staff],['Lieu',e.place]])if(value)fields.append(elt('dt',name),elt('dd',value));
   if(fields.childNodes.length)b.append(fields);
   parent.append(b);
 }
 function day(parent,v,values,allowJump){
   const part=elt('section',null,'agenda-day'), head=elt('h4',allowJump?null:dateName(v));
   if(allowJump)btn(head,dateName(v),()=>jump(v,'day'));
   const entries=ordering(eventsOn(values,v));
   part.append(head);
   if(!entries.length)part.append(elt('p','Aucun événement prévu.','agenda-empty'));
   entries.forEach(e=>card(part,e,false));parent.append(part);
 }
 function calendar(parent,v,values,compact) {
   const grid=elt('div',null,'agenda-grid'), monthStart=first(v), end=addMonth(v,1);
   const weekdays=['Lu','Ma','Me','Je','Ve','Sa','Di'];weekdays.forEach(s=>grid.append(elt('span',s,'agenda-weekday')));
   for(let d=week(monthStart);d<end||d!==week(d);d=add(d,1)){
      if(d<monthStart||d>=end){grid.append(elt('span',null,'agenda-pad'));continue;}
      const events=eventsOn(values,d), count=events.length, label=Number(d.slice(8))+'';
      const cell=btn(grid,label,()=>jump(d,'day'),dateName(d)+' : '+count+' événement'+(count===1?'':'s'));
      cell.classList.add('agenda-cell');
      if(d===today())cell.classList.add('is-today');
      if(count){cell.classList.add('has-events');cell.append(elt('span',compact?'•':String(count),'agenda-count'));}
   }
   parent.append(grid);
 }
 function render(){
    outline();result.replaceChildren();
    if(!data){title.textContent='';return;}
    Object.entries(buttons).forEach(([id,b])=>b.setAttribute('aria-pressed',String(mode===id)));selector.value=selected;
    const query=fold(input.value).trim().split(/\s+/).filter(Boolean);
    const values=data.events.filter(e=>query.every(q=>fold([e.title,e.classes,e.staff,e.place,e.hours].join(' ')).includes(q)));
    status.textContent='Lecture seule · '+source+(stamp?' · '+stamp:'')+(checked?' · Vérifié à '+checked:'')+' · '+data.events.length+' événements'+
      (data.warnings.length?' · Certaines lignes à vérifier dans Excel.':'');
    if(query.length){title.textContent='Résultats de recherche';if(!values.length)result.append(elt('p','Aucun événement ne correspond.','agenda-empty'));values.forEach(e=>card(result,e,true));return;}
    if(mode==='day'){title.textContent=dateName(selected);day(result,selected,values,false);}
    if(mode==='week'){
      const start=week(selected), end=add(start,6);
      title.textContent='Du '+fmt(start,{day:'numeric',month:'long'})+' au '+fmt(end,{day:'numeric',month:'long',year:'numeric'});
      const group=elt('div',null,'agenda-week');for(let n=0;n<7;n++)day(group,add(start,n),values,true);result.append(group);
    }
    if(mode==='month'){
      title.textContent=fmt(selected,{month:'long',year:'numeric'});calendar(result,selected,values,false);
      const start=first(selected),last=add(addMonth(start,1),-1);
      const inMonth=values.filter(e=>e.end>=start&&e.start<=last);if(!inMonth.length)result.append(elt('p','Aucun événement prévu pour ce mois.','agenda-empty'));
      inMonth.forEach(e=>card(result,e,true));
    }
    if(mode==='year'){
      const y=schoolYear(selected), start=y+'-08-01';
      title.textContent='Année scolaire '+y+'–'+(y+1);
      const grid=elt('div',null,'agenda-year');
      for(let n=0;n<12;n++){
        const d=addMonth(start,n),box=elt('section',null,'agenda-month');
        const monthTitle=elt('h4');btn(monthTitle,fmt(d,{month:'long',year:'numeric'}),()=>jump(d,'month'));
        box.append(monthTitle);calendar(box,d,values,true);grid.append(box);
      } result.append(grid);
    }
 }
 render();
 observer=new MutationObserver(()=>{if(!mounted())close();else if(dialog&&!dialog.open)close();});
 observer.observe(document.documentElement,{childList:true,subtree:true});
 if(dialog)observer.observe(dialog,{attributes:true,attributeFilter:['open','class']});
 dialog?.addEventListener('close',close);
 window.addEventListener('pagehide',close);
 if(!demo()){const p=new URL(location.href).searchParams;
   if(p.has('agenda')){const url=new URL(location.href);url.searchParams.delete('agenda');history.replaceState(history.state,'',url.href);}
   document.addEventListener('visibilitychange',visibility);window.addEventListener('online',resume);
   timer=setInterval(()=>{if(!mounted())close();else if(visible()&&!localOnly)void loadOnline(true);},60000);
   queueMicrotask(()=>void loadOnline(true));
 }
}
window.schoolAgenda={open,close:()=>closeActive()};
addEventListener('DOMContentLoaded',()=>{if(new URL(location.href).searchParams.has('agenda'))document.querySelector('[data-open="agenda"]')?.click();});
})();
