// Code.gs를 구글 없이 돌려 보기 위한 간단한 흉내
const fs=require('fs'),path=require('path'),vm=require('vm'),crypto=require('crypto');
module.exports=function(){
  let gid=100,sheets=[],cache={},alerts=[],user='u1',active=null,row=2,forms=[];
  const chain=o=>new Proxy(o,{get:(t,k)=>k in t?t[k]:()=>chain(t)});
  const mk=name=>{const id=gid++,v=[];let max=1000;const sh={v,getName:()=>name,getSheetId:()=>id,getLastRow:()=>v.length,getMaxRows:()=>max,
    getDataRange:()=>({getValues:()=>{const w=Math.max(1,...v.map(r=>r.length));return v.length?v.map(r=>Array.from({length:w},(_,i)=>r[i]??'')):[['']]}}),
    getRange:(r,c,n=1,m=1)=>chain({setValues(a){if(a.length!==n||a.some(x=>x.length!==m))throw Error('range size');a.forEach((x,i)=>x.forEach((y,j)=>{while(v.length<r+i)v.push([]);v[r+i-1][c+j-1]=y}));return this},setValue(y){while(v.length<r)v.push([]);v[r-1][c-1]=y;return this}}),
    appendRow:r=>v.push([...r]),insertRowAfter:()=>max++,deleteRows:(r,n)=>{if(max-n<=1)throw Error('frozen');max-=n;v.splice(r-1,n)},setFrozenRows(){},getActiveCell:()=>({getRow:()=>row})};return sh};
  const ss={getId:()=>'ss',getSheets:()=>[...sheets],getSheetByName:n=>sheets.find(s=>s.getName()===n)||null,insertSheet:n=>{const s=mk(n);sheets.push(s);return s},deleteSheet:s=>{sheets=sheets.filter(x=>x!==s)},getActiveSheet:()=>active,getSpreadsheetTimeZone:()=>'Asia/Seoul'};
  const ctx={console,SpreadsheetApp:{getActiveSpreadsheet:()=>ss,openById:()=>ss,flush(){},getUi:()=>({alert:m=>{alerts.push(m);return 'YES'},ButtonSet:{},Button:{YES:'YES'}}),newDataValidation:()=>chain({})},
    Session:{getTemporaryActiveUserKey:()=>user},CacheService:{getScriptCache:()=>({get:k=>cache[k]??null,put:(k,v)=>{cache[k]=v},remove:k=>{delete cache[k]}})},
    Utilities:{getUuid:()=>crypto.randomUUID(),sleep(){},formatDate:(d,tz,f)=>{const p={};new Intl.DateTimeFormat('en-CA',{timeZone:tz,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).formatToParts(d).forEach(x=>p[x.type]=x.value);return f==='yyyy-MM-dd'?`${p.year}-${p.month}-${p.day}`:`${+p.month}월 ${+p.day}일 ${p.hour}:${p.minute}`}},
    FormApp:{DestinationType:{SPREADSHEET:1},createTextValidation:()=>chain({}),create:t=>{const heads=[],f={t,heads,published:false};forms.push(f);const item=()=>chain({setTitle(x){heads.push(x);return this}});
      return Object.assign(f,{setDescription(){},addTextItem:item,addParagraphTextItem:item,setRequireLogin(){throw Error('no workspace')},setDestination(){const s=ss.insertSheet('설문지 응답 시트');s.v.push(['타임스탬프',...heads])},getEditUrl:()=>'edit',getPublishedUrl:()=>'view',setPublished(b){f.published=b}})}}};
  vm.createContext(ctx);vm.runInContext(fs.readFileSync(path.join(__dirname,'../Code.gs'),'utf8'),ctx);
  return {ctx,ss,alerts,forms,sheet:n=>ss.getSheetByName(n),setUser:u=>user=u,select:(n,r)=>{active=ss.getSheetByName(n);row=r}};
};
