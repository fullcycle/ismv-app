/* Lecture locale XLSX : archive ZIP et cellules OOXML. Aucun script ni formule exécutés. */
(function (host) {
  'use strict';
  const months = ['janvier','fevrier','mars','avril','mai','juin','juillet','aout','septembre','octobre','novembre','decembre'];
  const norm = s => String(s ?? '').normalize('NFD').replace(/\p{M}/gu,'').toLowerCase().trim();
  const clean = s => String(s ?? '').trim();
  const date = (y,m,d) => new Date(Date.UTC(y,m-1,d));
  const iso = d => d.toISOString().slice(0,10);
  const weekdays = ['di','lu','ma','me','je','ve','sa'];
  const cap = 4*1024*1024;
  function zip(array) {
    if (array.byteLength < 22 || array.byteLength > cap) throw Error('Classeur absent ou trop volumineux (4 Mo maximum).');
    const view=new DataView(array), u16=p=>view.getUint16(p,true), u32=p=>view.getUint32(p,true);
    const bytes=new Uint8Array(array), decode=new TextDecoder();
    let end=-1;
    for(let i=bytes.length-22;i>=Math.max(0,bytes.length-65557);i--) {
      if(u32(i)===0x06054b50 && i+22+u16(i+20)===bytes.length){end=i;break;}
    }
    if(end<0||u16(end+4)||u16(end+6))throw Error('Ce fichier n’est pas un classeur XLSX compatible.');
    let p=u32(end+16), total=0;
    const count=u16(end+10), items=new Map();
    if(count>400||p>end)throw Error('Archive XLSX non compatible.');
    for(let i=0;i<count;i++){
      if(p+46>end||u32(p)!==0x02014b50)throw Error('Archive XLSX endommagée.');
      const len=u16(p+28), next=p+46+len+u16(p+30)+u16(p+32);
      if(next>end)throw Error('Archive XLSX endommagée.');
      const name=decode.decode(bytes.subarray(p+46,p+46+len));
      if(/^xl\/(?:workbook\.xml|_rels\/workbook\.xml\.rels|sharedStrings\.xml|worksheets\/sheet[^/]+\.xml)$/.test(name)){
        const size=u32(p+24), packed=u32(p+20), pos=u32(p+42), method=u16(p+10);
        if(items.has(name)||size>cap||(total+=size)>cap*2||pos+30>p||
          u32(pos)!==0x04034b50||![0,8].includes(method)||(u16(p+8)&1))throw Error('Archive XLSX non compatible.');
        const start=pos+30+u16(pos+26)+u16(pos+28);
        if(start+packed>p)throw Error('Archive XLSX endommagée.');
        items.set(name,{size,method,raw:bytes.subarray(start,start+packed)});
      }
      p=next;
    }
    return async function read(name){
      const entry=items.get(name);if(!entry)return null;
      let raw=entry.raw;
      if(entry.method===8){
        const stream=new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
        let used=0; raw=new Uint8Array(entry.size);
        try{for(;;){const {value,done}=await stream.read();if(done)break;if(used+value.length>raw.length){await stream.cancel();throw Error('Archive XLSX endommagée.');}raw.set(value,used);used+=value.length;}}finally{stream.releaseLock();}
        if(used!==entry.size)throw Error('Archive XLSX endommagée.');
      }
      if(raw.length!==entry.size)throw Error('Archive XLSX endommagée.');
      const xml=decode.decode(raw);
      if(/<!DOCTYPE|<!ENTITY/i.test(xml))throw Error('Classeur XML non compatible.');
      const doc=new DOMParser().parseFromString(xml,'application/xml');
      if(doc.getElementsByTagNameNS('*','parsererror').length)throw Error('Classeur XML endommagé.');
      return doc;
    };
  }
  const tags=(doc,tag)=>doc ? [...doc.getElementsByTagNameNS('*',tag)] : [];
  const text=(node,tag)=>tags(node,tag)[0]?.textContent??'';
  const joined=node=>tags(node,'t').filter(e=>e.parentNode.localName!=='rPh').map(x=>x.textContent).join('');
  function month(value) {
    const s=norm(value), match=s.match(/\b(20\d{2})\b/);
    const m=months.findIndex(n=>new RegExp('\\b'+n+'\\b').test(s));
    return match&&m>=0 ? {y:Number(match[1]),m:m+1} : null;
  }
  function time(v) {
    const s=clean(v);
    if(!/^0?\.\d+$/.test(s))return s;
    const min=Math.round(Number(s)*1440);
    return String(Math.floor(min/60)).padStart(2,'0')+'h'+String(min%60).padStart(2,'0');
  }
  function until(title,start){
    // Uniquement les plages explicites ; ne jamais déduire « encodage -> ... » comme une date de fin.
    const s=norm(title);
    let p=s.match(/\bdu\s+(\d{1,2})[./](\d{1,2})(?:[./](20\d{2}))?\s+au\s+(\d{1,2})[./](\d{1,2})(?:[./](20\d{2}))?\b/);
    const y=Number(start.slice(0,4)), m=Number(start.slice(5,7));
    let end;
    if(p&&Number(p[1])===Number(start.slice(8))&&Number(p[2])===m&&(!p[3]||Number(p[3])===y)) {
      const em=Number(p[5]), ed=Number(p[4]);
      end=date(Number(p[6])||y+(em<m?1:0),em,ed);
      if(end.getUTCDate()!==ed||end.getUTCMonth()+1!==em)return start;
    } else if(/\bconges?\b/.test(s)) {
      p=s.match(/(?:->|→|\bjusqu['’]?au\b)\s*(?:\w+\s+)?(\d{1,2})\s+([a-z]+)\b/);
      if(p){
        const em=months.indexOf(p[2])+1, ed=Number(p[1]);
        if(em){end=date(y+(em<m?1:0),em,ed);if(end.getUTCDate()!==ed||end.getUTCMonth()+1!==em)return start;}
      }
    }
    return end&&iso(end)>start&&end.getTime()-Date.parse(start)<=45*86400000?iso(end):start;
  }
  function extract(rows, name) {
    const period=month(name)||month(rows.slice(0,7).flat().join(' '));
    if(!period)return null;
    const h=rows.findIndex(row=>row.some(v=>norm(v)==='activites'));
    if(h<0)return null;
    const cols=rows[h].map(norm), j=cols.indexOf('activites');
    if(j<2)return null;
    const clazz=cols.findIndex(x=>x.startsWith('classes')), staff=cols.findIndex(x=>/^(professeur|mdp|personnel)/.test(x));
    const hours=cols.findIndex(x=>/^(heures?|horaires?)$/.test(x)), place=cols.findIndex(x=>/^lieux?$/.test(x));
    const {y,m}=period, events=[], warnings=[];
    let active='', previous=0;
    for(let i=h+1;i<rows.length;i++){
      const row=rows[i], day=clean(row[j-1]), wk=norm(row[j-2]);
      const title=clean(row[j]), aux=[clean(row[clazz]),clean(row[staff]),time(row[hours]),clean(row[place])];
      if(day){
        const d=Number(day), actual=date(y,m,d);
        const valid=/^\d{1,2}$/.test(day)&&d>=previous&&d>0&&actual.getUTCMonth()+1===m&&
          (!weekdays.includes(wk)||weekdays[actual.getUTCDay()]===wk);
        if(valid){active=iso(actual);previous=d;}
        else {
          // Aucune attribution arbitraire si l’activité est portée par une date incohérente.
          active='';
          if(!title)warnings.push('Une ligne de date incohérente a été ignorée ('+name+').');
        }
      } else if(wk.startsWith('*')||/^nb\b|^remarque\b|^notes?\b/.test(wk)){
        active='';
        continue;
      }
      if(!title&&!aux.some(Boolean))continue;
      if(!active){warnings.push('Une ligne sans date exploitable n’a pas été affichée ('+name+').');continue;}
      events.push({start:active,end:until(title,active),title:title||'Activité non précisée',classes:aux[0],staff:aux[1],hours:aux[2],place:aux[3]});
    }
    return {period:iso(date(y,m,1)),events,warnings};
  }
  async function parse(array) {
    const read=zip(array), wb=await read('xl/workbook.xml'), rel=await read('xl/_rels/workbook.xml.rels');
    if(!wb||!rel)throw Error('Ce classeur ne contient pas les onglets attendus.');
    const strings=tags(await read('xl/sharedStrings.xml'),'si').map(joined);
    const references=new Map(tags(rel,'Relationship').filter(e=>e.getAttribute('TargetMode')!=='External').map(e=>[e.getAttribute('Id'),e.getAttribute('Target')]));
    const out={periods:[],events:[],warnings:[]};
    for(const sheet of tags(wb,'sheet')){
      const target=references.get(sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id'));
      if(!target)continue;
      const path=target.startsWith('/')?target.slice(1):'xl/'+target;
      if(!/^xl\/worksheets\/sheet[^/]+\.xml$/.test(path))continue;
      const doc=await read(path), rows=[];
      for(const row of tags(doc,'row')){
        const cells=[];
        for(const cell of tags(row,'c')){
          const addr=cell.getAttribute('r').match(/^[A-Z]{1,2}(?=\d)/)?.[0];
          if(!addr)continue;
          let index=0;
          for(const letter of addr)index=index*26+letter.charCodeAt(0)-64;
          if(index>32)continue;
          const type=cell.getAttribute('t'), value=text(cell,'v');
          cells[index-1]=type==='s'?strings[Number(value)]??'':type==='inlineStr'?joined(cell):type==='e'?'':value;
        }
        rows.push(cells);
      }
      const result=extract(rows,sheet.getAttribute('name'));
      if(result){out.periods.push(result.period);out.events.push(...result.events);out.warnings.push(...result.warnings);}
    }
    if(!out.periods.length)throw Error('Aucun onglet mensuel avec la colonne « Activités » n’a été trouvé.');
    out.periods.sort();out.events.sort((a,b)=>a.start.localeCompare(b.start));
    return out;
  }
  host.ISMVAgendaXlsx={parse,extract,until,cap};
})(globalThis);
