// Nachgebaute Microsoft-Graph-Schnittstelle für eine Excel-Mappe (nur die Aufrufe, die store.js nutzt). Nur für Tests.
const colLetter=i=>{let s='';i++;while(i>0){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26)}return s};
const colIndex=l=>l.split('').reduce((a,c)=>a*26+c.charCodeAt(0)-64,0)-1;
class MockWB{
  constructor(init){this.sheets={};this.tables={};this.calls=[];this.etag=1;this.files=[];if(init)Object.assign(this,JSON.parse(JSON.stringify(init)))}
  // Tabelle: {sheet, c0, r0 (header row,1-based), ncol, nrow (data rows)}
  sheet(n){return this.sheets[n]||(this.sheets[n]=[])}
  get(sh,r,c){const s=this.sheet(sh);return (s[r]&&s[r][c]!==undefined)?s[r][c]:''}
  set(sh,r,c,v){const s=this.sheet(sh);s[r]=s[r]||[];if(typeof v==='string'&&v[0]==="'")v=v.slice(1);s[r][c]=v}
  tableValues(t){const out=[];for(let r=t.r0;r<=t.r0+t.nrow;r++){const row=[];for(let c=t.c0;c<t.c0+t.ncol;c++)row.push(this.get(t.sheet,r,c));out.push(row)}return out}
  addr(t){return `'${t.sheet}'!${colLetter(t.c0)}${t.r0}:${colLetter(t.c0+t.ncol-1)}${t.r0+t.nrow}`}
  handle(method,url,body,raw){
    this.calls.push(method+' '+decodeURIComponent(url.replace(/^.*?\/v1\.0/,'')));
    if(this.failAll)throw Object.assign(new Error('Netz weg'),{status:500});
    const u=decodeURIComponent(url);
    this.blobs=this.blobs||{};this.perms=this.perms||[{id:'own',roles:['owner'],grantedToV2:{user:{displayName:'Eltern'}}}];this.invites=this.invites||[];
    if(/\/me\/drive\/root\/search\(/.test(u))return {value:this.suche||[]};
    // Umzug von Google zurück: neue Datei im Stammordner (hier steht ITEM1 dafür), Vermerk neben der alten Mappe
    if(method==='PUT'&&/\/me\/drive\/root:\/.+:\/content/.test(u)){this.neueDatei=decodeURIComponent(url.match(/root:\/(.+):\/content/)[1]);return {id:'ITEM1',name:this.neueDatei,parentReference:{driveId:'D1',id:'ROOT'}}}
    if(method==='DELETE'&&/\/items\/ITEM1$/.test(u)){this.geloescht=true;return null}
    if(/\/items\/ROOT\/children\?.*filter=name eq/.test(u)){const n=u.match(/name eq '([^']+)'/)[1];return {value:Object.values(this.blobs).filter(b=>b.name===n)}}
    if(/\/me\/drive(\?|$)/.test(u))return {id:this.me||'D1'};
    if(/\/workbook\/createSession$/.test(u)){this.sessions=(this.sessions||0)+1;return {id:'S'+this.sessions,persistChanges:body&&body.persistChanges}}
    if(/\/v1\.0\/\$batch$/.test(url)){if(this.noBatch)throw Object.assign(new Error('batch aus'),{status:400});this.batches=(this.batches||0)+1;return {responses:body.requests.map(r=>{try{const x=this.handle(r.method,'https://graph.microsoft.com/v1.0'+r.url,null);return {id:r.id,status:200,body:x}}catch(e){return {id:r.id,status:e.status||500,body:{error:{code:'Mock',message:e.message}}}}})}}
    if(/\/items\/ITEM1\/content$/.test(u))return {__raw:Buffer.from('PK-fake-xlsx')};
    let m0;
    if(m0=u.match(/\/shares\/u!([^/]+)\/driveItem/)){const link=Buffer.from(m0[1].replace(/-/g,'+').replace(/_/g,'/'),'base64').toString();const b=Object.values(this.blobs).find(b=>link.includes(b.id));if(b)return {id:b.id,name:b.name,parentReference:{driveId:b.driveId,id:'ROOT'}}}
    if(m0=u.match(/\/drives\/([^/]+)\/items\/ROOT:\/(.+):\/content$/)){if(method!=='PUT')throw Object.assign(new Error('x'),{status:400});const name=m0[2];const ex=this.blobs[name];const id=ex?ex.id:'BLOB'+Object.keys(this.blobs).length;this.blobs[name]={id,name,driveId:m0[1],data:raw};this.etag;return {id,name,webUrl:'https://onedrive.example/'+id}}
    if(m0=u.match(/\/drives\/[^/]+\/items\/([^/]+)\/content$/)){const b=Object.values(this.blobs).find(b=>b.id===m0[1]);if(!b)throw Object.assign(new Error('nf'),{status:404});return {__raw:b.data}}
    if(m0=u.match(/\/items\/([^/]+)\/invite$/)){this.invites.push({item:m0[1],body});return {value:[{id:'perm-'+this.invites.length,roles:body.roles}]}}
    if(/\/items\/ITEM1\/permissions$/.test(u))return {value:this.perms};
    if(m0=u.match(/\/items\/ITEM1\/permissions\/([^/]+)$/)){if(method==='DELETE'){this.perms=this.perms.filter(p=>p.id!==m0[1]);return null}}
    if(/\/shares\/u!/.test(u))return {id:'ITEM1',name:'Kontaktbasis_Test.xlsx',parentReference:{driveId:'D1',id:'ROOT'}};
    if(/\/items\/ITEM1(\?|$)/.test(u)&&method==='GET')return {eTag:'"e'+this.etag+'"',lastModifiedDateTime:'x',name:'Kontaktbasis_Test.xlsx',parentReference:{driveId:this.me||'D1',id:'ROOT',path:'/drive/root:/Kontaktbasis'}};
    if(/\/items\/ITEM1\/copy$/.test(u)){this.pendingCopy=body.name;this.monitorPolls=0;return {__status:202,__loc:'https://api.onedrive.com/v1.0/monitor/m1'}}
    if(/\/items\/ROOT:\/Kontaktbasis Sicherungen$/.test(u)){if(this.folder)return {id:'FOLD'};const e=new Error('nf');e.status=404;throw e}
    if(/\/items\/ROOT\/children$/.test(u)&&method==='POST'){this.folder=true;return {id:'FOLD'}}
    if(/\/items\/FOLD\/children/.test(u))return {value:this.files.map((n,i)=>({id:'B'+i,name:n,createdDateTime:'2026-12-0'+(i%9)+'T00:00'}))};
    if(/\/items\/B(\d+)$/.test(u)&&method==='DELETE'){this.files.splice(+u.match(/B(\d+)$/)[1],1);return null}
    if(m0=u.match(/\/items\/([^/]+)\/workbook\/tables\('tblProtokoll'\)\/columns\('Zeitpunkt'\)\/range/)){const v=(this.verlauf||{})[m0[1]];if(!v)throw Object.assign(new Error('ItemNotFound'),{status:404});return {values:[['Zeitpunkt'],...v.map(x=>[x])]}}
    if(m0=u.match(/\/items\/([^/]+)\/workbook\/tables\('tblPersonen'\)\/columns\('Personen-ID'\)\/range/)){const n=(this.inhalt||{})[m0[1]];if(n===undefined)throw Object.assign(new Error('ItemNotFound'),{status:404});if(n===null)throw Object.assign(new Error('gesperrt'),{status:423});return {values:[['Personen-ID'],...(n?Array.from({length:n},(_,i)=>['P-'+i]):[['']])]}}
    let m;
    if(/\/workbook\/tables\?/.test(u))return {value:Object.keys(this.tables).map(n=>({name:n}))};
    if(/\/workbook\/worksheets\?/.test(u))return {value:Object.keys(this.sheets).map(n=>({name:n}))};
    if(m=u.match(/\/workbook\/tables\('([^']+)'\)\/range/)){const t=this.tables[m[1]];if(!t){const e=new Error('ItemNotFound');e.status=404;throw e}return {address:this.addr(t),values:this.tableValues(t)}}
    if(m=u.match(/\/workbook\/tables\('([^']+)'\)\/rows\/add$/)){const t=this.tables[m[1]];body.values.forEach(row=>{t.nrow++;row.forEach((v,i)=>this.set(t.sheet,t.r0+t.nrow,t.c0+i,v))});this.etag++;return {}}
    if(m=u.match(/\/workbook\/worksheets\/add$/)){if(this.sheets[body.name])throw Object.assign(new Error('exists'),{status:409});this.sheets[body.name]=[];this.etag++;return {name:body.name}}
    if(m=u.match(/\/workbook\/worksheets\('((?:[^']|'')+)'\)\/tables\/add$/)){const sh=m[1].replace(/''/g,"'");const a=body.address.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);const id='T'+Object.keys(this.tables).length;this.tables[id]={sheet:sh,c0:colIndex(a[1]),r0:+a[2],ncol:colIndex(a[3])-colIndex(a[1])+1,nrow:+a[4]-+a[2]};this.etag++;return {id}}
    if(m=u.match(/\/workbook\/tables\/([^/?']+)$/)){if(method==='PATCH'){this.tables[body.name]=this.tables[m[1]];delete this.tables[m[1]];return {}}}
    if(m=u.match(/\/workbook\/worksheets\('((?:[^']|'')+)'\)\/(freezePanes|range\(address='[^']*'\)\/format)/))return {};
    if(m=u.match(/\/workbook\/worksheets\('((?:[^']|'')+)'\)\/range\(address='([A-Z]+)(\d+):([A-Z]+)(\d+)'\)(\/delete)?(\?.*)?$/)){
      const sh=m[1].replace(/''/g,"'"),c0=colIndex(m[2]),r0=+m[3],c1=colIndex(m[4]),r1=+m[5];
      if(m[6]){// Zeile löschen, nach oben schieben
        const t=Object.values(this.tables).find(t=>t.sheet===sh&&r0>t.r0&&r0<=t.r0+t.nrow);const s=this.sheet(sh);const cnt=r1-r0+1;s.splice(r0,cnt);if(t)t.nrow-=cnt;this.etag++;return null}
      if(method==='PATCH'&&!body.values)return {};if(method==='PATCH'){body.values.forEach((row,i)=>row.forEach((v,j)=>{if(v!==null)this.set(sh,r0+i,c0+j,v)}));this.etag++;if(this.lostReply){this.lostReply--;throw Object.assign(new Error('Verbindung abgebrochen (geschrieben, Antwort verloren)'),{status:500})}return {}}
      if(this.keyReads!==undefined)this.keyReads++;if(this.beiKeyRead&&c0===c1&&method==='GET'){const f=this.beiKeyRead;this.beiKeyRead=null;f(sh)}if(this.sortOnKeyRead&&c0===c1&&method==='GET'){this.sortOnKeyRead=false;const tb=Object.values(this.tables).find(x=>x.sheet===sh);const s=this.sheet(sh);const a1=s[tb.r0+1];s[tb.r0+1]=s[tb.r0+2];s[tb.r0+2]=a1;this.etag++}const vals=[];for(let r=r0;r<=r1;r++){const row=[];for(let c=c0;c<=c1;c++)row.push(this.get(sh,r,c));vals.push(row)}return {values:vals}}
    throw Object.assign(new Error('Mock: unbekannt '+method+' '+u),{status:400});
  }
  tableObjs(name){const t=this.tables[name];const v=this.tableValues(t);const h=v[0];return v.slice(1).map(r=>Object.fromEntries(h.map((x,i)=>[x,r[i]])))}
}
async function attach(page,wb){
  await page.route(/api\.onedrive\.com\/v1\.0\/monitor/,async route=>{wb.monitorPolls=(wb.monitorPolls||0)+1;const done=wb.monitorPolls>=(wb.copyPolls||2)&&!wb.copyFail;if(done&&wb.pendingCopy){wb.files.push(wb.pendingCopy);wb.pendingCopy=null}await route.fulfill({status:200,contentType:'application/json',headers:{'access-control-allow-origin':'*'},body:JSON.stringify({status:wb.copyFail?'inProgress':done?'completed':'inProgress',percentageComplete:done?100:50})})});
  await page.route(/graph\.microsoft\.com/,async route=>{const req=route.request();let body=null;try{body=req.postDataJSON()}catch(e){}
    try{const r=wb.handle(req.method(),req.url(),body,req.postDataBuffer());if(r&&r.__status){await route.fulfill({status:r.__status,headers:{Location:r.__loc,'Access-Control-Expose-Headers':'Location'},body:''});return}if(r&&r.__raw){await route.fulfill({status:200,contentType:'application/octet-stream',body:r.__raw});return}await route.fulfill({status:r===null?204:200,contentType:'application/json',body:r===null?'':JSON.stringify(r)})}
    catch(e){await route.fulfill({status:e.status||500,contentType:'application/json',body:JSON.stringify({error:{code:'Mock',message:e.message}})})}});
}
module.exports={MockWB,attach,colLetter};
