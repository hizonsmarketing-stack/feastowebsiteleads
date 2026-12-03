// Mocked test of Code.gs. Run with: node test/mock-test.js
const fs=require('fs');
let grid=[[]];
const sheet={getName:()=>'Leads',
 getLastColumn:()=>grid[0].length, getLastRow:()=>grid[0].length?grid.length:0,
 getRange:(r,c,nr,nc)=>({getValues:()=>{const o=[];for(let i=0;i<nr;i++){o.push([]);for(let j=0;j<nc;j++)o[i].push((grid[r-1+i]||[])[c-1+j]??'')}return o},
   setValues:(v)=>{v.forEach((row,i)=>{grid[r-1+i]=grid[r-1+i]||[];row.forEach((x,j)=>grid[r-1+i][c-1+j]=x)});return {setFontWeight:()=>{}}}}),
 setFrozenRows:()=>{}};
global.SpreadsheetApp={getActiveSpreadsheet:()=>({getSheetByName:()=>sheet,getUrl:()=>'u'})};
global.Session={getScriptTimeZone:()=>'UTC'};
global.LockService={getScriptLock:()=>({waitLock(){},releaseLock(){}})};
global.Utilities={formatDate:()=>'2026-12-02 10:00:00'};
global.ContentService={MimeType:{JSON:1},createTextOutput:(s)=>({setMimeType(){return{getContent:()=>s}}})};
eval(fs.readFileSync(require('path').join(__dirname,'..','Code.gs'),'utf8').replace(/^const /gm,'var ')+';CONFIG.DEDUPE_FIELD="email";');
const T={token:CONFIG.SECRET};
const post=(body,type='application/json',params={})=>console.log(doPost({parameter:{...T,...params},parameters:Object.fromEntries(Object.entries({...T,...params}).map(([k,v])=>[k,[v]])),postData:{type,contents:body}}).getContent());
post(JSON.stringify({name:'A',email:'a@x.com',phone:'+1555',utm:{source:'fb'}}));
post(JSON.stringify([{name:'B',email:'b@x.com'},{name:'A2',email:'A@x.com'}]));
post(JSON.stringify({field_data:[{name:'full_name',values:['C']},{name:'email',values:['c@x.com']}]}));
post('name=D&email=d%40x.com','application/x-www-form-urlencoded',{name:'D',email:'d@x.com'});
console.log(doPost({parameter:{token:'bad'},postData:{}}).getContent());
console.table(grid);
