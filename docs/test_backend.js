const fs=require('fs'),vm=require('vm');
const store={};const cache={};
function mkSheet(){const d=[];return{d,getMaxRows:()=>1000,setFrozenRows(){},appendRow(r){d.push(r.map(String))},deleteRow(n){d.splice(n-1,1)},getLastRow:()=>d.length,
 getRange(r,c,nr,nc){return{setNumberFormat(){},getDisplayValues:()=>d.slice(r-1,r-1+nr).map(x=>x.slice(c-1,c-1+nc)),setValues(v){v.forEach((row,i)=>d[r-1+i]=row.map(String))}}}}}
const ctx={SpreadsheetApp:{getActive:()=>({getSheetByName:n=>store[n]||null,insertSheet:n=>store[n]=mkSheet()})},
 CacheService:{getScriptCache:()=>({get:k=>cache[k]??null,put:(k,v)=>cache[k]=v,remove:k=>delete cache[k]})},
 PropertiesService:{getScriptProperties:()=>({getProperty:()=>'9999'})},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
 Utilities:{getUuid:()=>'tok'+Math.random()},ContentService:{createTextOutput:s=>({s,setMimeType(){return this}}),MimeType:{JSON:1}},JSON,String,Number,Object};
vm.createContext(ctx);vm.runInContext(fs.readFileSync('Code.gs','utf8'),ctx);
const call=o=>JSON.parse(ctx.doPost({postData:{contents:JSON.stringify(o)}}).s);
const ok=(n,c)=>console.log(c?'PASS':'FAIL',n);
ctx.setup();ok('setup creates 9 sheets',Object.keys(store).length===9);
ok('customer add',call({action:'save',table:'customers',row:{phone:'0812345678',name:'สมชาย'}}).ok);
ok('customer overwrite skipped',call({action:'save',table:'customers',row:{phone:'0812345678',name:'hack'}}).skipped);
let r=call({action:'save',table:'orders',row:{id:'J1',phone:'0812345678',name:'สมชาย',items:'[]',total:100,status:'เสร็จแล้ว'}});
ok('order forced status',store.orders.d[1][6]==='รอยืนยัน');
call({action:'save',table:'orders',row:{id:'J2',phone:'0899999999',name:'B'}});
ok('customer sees only own orders',call({action:'list',table:'orders',phone:'0812345678'}).rows.length===1);
ok('list orders w/o phone denied',!call({action:'list',table:'orders'}).ok);
ok('customer edit order denied',call({action:'save',table:'orders',row:{id:'J1',phone:'0812345678',status:'x'}}).skipped);
ok('customer write prices denied',call({action:'save',table:'prices',row:{key:'a'}}).error==='forbidden');
ok('payment forced status',(call({action:'save',table:'payments',row:{id:'P1',orderId:'J1',phone:'0812345678',amount:'500',status:'ยืนยันแล้ว'}}),store.payments.d[1][6]==='รอตรวจสอบ'));
ok('bad login',!call({action:'login',phone:'1234'}).ok);
const tk=call({action:'login',phone:'9999'}).token;ok('good login',!!tk);
ok('admin lists all orders',call({action:'list',table:'orders',token:tk}).rows.length===2);
ok('admin confirm payment',(call({action:'save',table:'payments',token:tk,row:{id:'P1',orderId:'J1',phone:'0812345678',amount:'500',date:'',slip:'',status:'ยืนยันแล้ว',created:''}}),store.payments.d[1][6]==='ยืนยันแล้ว'));
ok('admin delete',(call({action:'delete',table:'orders',token:tk,id:'J2'}),store.orders.d.length===2));
call({action:'toggleLike',table:'likes',photo:'u1',phone:'081'});ok('like on',store.likes.d.length===2);call({action:'toggleLike',table:'likes',photo:'u1',phone:'081'});ok('like off',store.likes.d.length===1);
for(let i=0;i<5;i++)call({action:'login',phone:'x'});ok('lockout',call({action:'login',phone:'9999'}).error==='locked');
