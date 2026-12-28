// Independent test deployment. Bind only to an empty sandbox spreadsheet.
// Enable the advanced Sheets service. Owner RPCs require a verified session.
function book_(){
 const id=PropertiesService.getScriptProperties().getProperty('SANDBOX_ID')
 if(!id)throw Error('CONFIG')
 return SpreadsheetApp.openById(id)
}
function init_(){
 const b=book_()
 if(b.getSheets().some(s=>s.getLastRow()!==0))throw Error('NOT_EMPTY')
 const data={
  master:['version','count','music_chunks'],
  meta:['','', ''],
  staging_queue:['nonce','received_ms','event'],
  leaderboard_summary:[1,0,0,0,0,0],
  audit_log:['at','code']
 }
 for(const [name,row] of Object.entries(data)){
  const s=b.getSheetByName(name)||b.insertSheet(name)
  s.getRange(1,1,1,row.length).setValues([row])
 }
}
// Explicit offline import of a reviewed public projection only. Two alternating banks.
function publish_(guest,relativeURL=''){
 if(!guest?.rows||!guest.state||!guest.rev||guest.rows.雲端存檔||
  !guest.rows.隊伍.every(t=>!t[1]&&!t[2])||!guest.state.teams.every(t=>!t[1]&&!t[2])||
  !/^(?:snapshots\/[\w.-]+\.json)?$/.test(relativeURL))throw Error('INVALID')
 const b=book_(),m=b.getSheetByName('meta'),master=b.getSheetByName('master')
 const bank=String(m.getRange(1,1,1,1).getValue()).startsWith('A')?'B':'A'
 const version=bank+Utilities.getUuid(),packed=Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(guest),'application/json','guest.json')).getBytes())
 const chunks=packed.match(/.{1,40000}/g)
 if(chunks.length>490)throw Error('SIZE')
 master.getRange(bank==='A'?2:502,1,chunks.length,3).setValues(chunks.map((x,i)=>[version,chunks.length,'~'+x]))
 SpreadsheetApp.flush()
 m.getRange(1,1,1,3).setValues([[version,Date.now(),relativeURL]])
 SpreadsheetApp.flush()
 CacheService.getScriptCache().remove('v2.meta')
 return version
}
function meta_(){
 const cache=CacheService.getScriptCache(),saved=cache.get('v2.meta')
 if(saved)return JSON.parse(saved)
 const [version,updated_at,snapshot_url]=book_().getSheetByName('meta').getRange(1,1,1,3).getValues()[0]
 if(!version)throw Error('UNREADY')
 const m={version,updated_at,snapshot_url}
 cache.put('v2.meta',JSON.stringify(m),30)
 return m
}
function snapshot_(version){
 if(version!==meta_().version)throw Error('STALE')
 const s=book_().getSheetByName('master'),start=version[0]==='A'?2:502
 const [id,count,first]=s.getRange(start,1,1,3).getValues()[0]
 if(id!==version||!Number.isInteger(count)||count<1||count>490)throw Error('STALE')
 const rows=count>1?s.getRange(start+1,1,count-1,3).getValues():[]
 if(rows.some(r=>r[0]!==id))throw Error('STALE')
 const bytes=Utilities.base64Decode([first,...rows.map(r=>r[2])].map(x=>x.slice(1)).join(''))
 return {version,data:JSON.parse(Utilities.ungzip(Utilities.newBlob(bytes,'application/gzip','guest.gz')).getDataAsString())}
}
function reply_(work){
 let result
 try{result={ok:true,code:'OK',message:'',data:work()}}
 catch(e){
  const code=['INVALID','STALE','BUSY','UNREADY','FORBIDDEN'].includes(e.message)?e.message:'SERVICE'
  if(code==='SERVICE')try{book_().getSheetByName('audit_log').appendRow([Date.now(),code])}catch(_){}
  result={ok:false,code,message:code==='INVALID'?'摘要格式不符':'請稍後重新整理',data:null}
 }
 return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON)
}
function doGet(e){return reply_(()=>{
 const p=e.parameter
 if(p.action==='meta')return meta_()
 if(p.action==='snapshot')return snapshot_(p.version)
 if(p.action==='music'){
  const s=book_().getSheetByName('master'),n=s.getRange(1,3,1,1).getValue()
  if(!Number.isInteger(n)||n<1||n>300)throw Error('UNREADY')
  return s.getRange(2,4,n,1).getValues().map(r=>r[0].slice(1)).join('')
 }
 throw Error('INVALID')
})}
function validate_(body,now){
 const bad=()=>{throw Error('INVALID')}
 if(typeof body!=='string'||body.length>512)bad()
 let x;try{x=JSON.parse(body)}catch{bad()}
 const integer=(n,a,b)=>Number.isSafeInteger(n)&&n>=a&&n<=b
 if(!x||typeof x.nonce!=='string'||!/^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/.test(x.nonce)||!integer(x.at,now-7*86400000,now+60000))bad()
 if(x.type==='visit'){
  if(Object.keys(x).length!==6||!integer(x.started,x.at-7*86400000,x.at)||!integer(x.seconds,0,Math.min(86400,Math.ceil((x.at-x.started)/1000)+1))||!integer(x.features,1,524287))bad()
 }else if(x.type==='match'){
  if(Object.keys(x).length!==6||![1,3,5].includes(x.best)||!integer(x.winner,0,1)||!Array.isArray(x.score)||x.score.length!==2||x.score[x.winner]!==Math.ceil(x.best/2)||!integer(x.score[1-x.winner],0,Math.floor(x.best/2)))bad()
 }else bad()
 return x
}
function doPost(e){return reply_(()=>{
 const now=Date.now(),x=validate_(e?.postData?.contents,now);return appendV2_(x,now)})}
function appendV2_(x,now){const b=book_()
 const sheetId=b.getSheetByName('staging_queue').getSheetId(),id=b.getId()
 const name='evt_'+x.nonce.replace(/-/g,'_')
 // A unique named range is a receipt on the queue header. A duplicate cancels
 // the whole atomic batch, including append, even after an ambiguous timeout.
 const requests=[{addNamedRange:{namedRange:{name,range:{sheetId,startRowIndex:0,endRowIndex:1,startColumnIndex:0,endColumnIndex:1}}}},
 {appendCells:{sheetId,rows:[{values:[x.nonce,now,JSON.stringify(x)].map(v=>({userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:v}}))}],fields:'userEnteredValue'}}]
 const lock=LockService.getScriptLock()
 if(!lock.tryLock(1500))throw Error('BUSY')
 let fail
 try{Sheets.Spreadsheets.batchUpdate({requests},id)}catch(e){fail=e}finally{lock.releaseLock()}
 if(fail&&!b.getRangeByName(name))throw fail
 return {nonce:x.nonce,duplicate:!!fail}
}

// Official actions are accepted only from the signed-in administrator UI.
function requireOwnerV2_(token){
 const mail=Session.getActiveUser().getEmail().trim().toLowerCase()
 const owner=PropertiesService.getScriptProperties().getProperty('ADMIN_EMAIL')
 if(!mail||mail!==owner||typeof token!=='string'||!token||CacheService.getUserCache().get('owner2.'+token)!==mail)throw Error('FORBIDDEN')
}
function loginV2(){return reply_(()=>{
 const mail=Session.getActiveUser().getEmail().trim().toLowerCase()
 if(!mail||mail!==PropertiesService.getScriptProperties().getProperty('ADMIN_EMAIL'))throw Error('FORBIDDEN')
 const token=Utilities.getUuid()+Utilities.getUuid();CacheService.getUserCache().put('owner2.'+token,mail,1800);return {token,until:Date.now()+1800000}
}).getContent()}
function logoutV2(token){return reply_(()=>{requireOwnerV2_(token);CacheService.getUserCache().remove('owner2.'+token);return true}).getContent()}
function officialV2(token,body){return reply_(()=>{requireOwnerV2_(token);const now=Date.now();return appendV2_(officialCheck_(body,now),now)}).getContent()}
function officialCheck_(body,now){
 const bad=()=>{throw Error('INVALID')};if(typeof body!=='string'||body.length>512)bad()
 let x;try{x=JSON.parse(body)}catch{bad()}
 if(!x||typeof x.nonce!=='string'||!/^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/.test(x.nonce)||!Number.isSafeInteger(x.at)||x.at<now-604800000||x.at>now+60000||typeof x.id!=='string'||!/^[-a-zA-Z0-9_]{1,64}$/.test(x.id)||!Number.isSafeInteger(x.rev)||x.rev<0)bad()
 if(x.type==='draw'){
  if(Object.keys(x).length!==6||!Number.isInteger(x.qty)||x.qty<1||x.qty>50)bad()
 }else if(x.type==='raid'){
  if(Object.keys(x).length!==9||typeof x.name!=='string'||!x.name.trim()||x.name.length>60||typeof x.mon!=='string'||!/^[-a-zA-Z0-9_]{1,32}$/.test(x.mon)||!Number.isSafeInteger(x.energy)||x.energy<1||typeof x.date!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(x.date)||!Number.isFinite(Date.parse(x.date))||new Date(x.date).toISOString().slice(0,10)!==x.date||x.date>Utilities.formatDate(new Date(now),'Asia/Taipei','yyyy-MM-dd'))bad()
 }else bad();return x
}
function settleV2_(state,x){
 const pool=x.type==='draw'?state.pools:state.raids
 if(!Object.hasOwnProperty.call(pool,x.id)||pool[x.id].rev!==x.rev)return {status:'STALE'}
 const obj=pool[x.id]
 if(x.type==='draw'){
  const weights=obj.items.map(r=>r.taken?0:r.weight),won=[]
  for(let i=0;i<x.qty;i++){
   let total=weights.reduce((a,v)=>a+v,0);if(!total)break
   let pick=Math.floor(Math.random()*total),j=weights.findIndex(w=>(pick-=w)<0)
   won.push(obj.items[j].row)
   if(obj.remove){weights[j]=0;obj.items[j].taken=true}
  }
  if(!won.length)return {status:'EMPTY'}
  if(obj.remove)obj.rev++
  return {status:'OK',won}
 }
 const r=obj,day=d=>Math.max(0,(Date.parse(d)-Date.parse(r.start))/86400000),clean=x=>+x.toFixed(9)
 if(r.closed||r.frozen||x.date<(r.lastDate||r.start)||!Object.hasOwnProperty.call(r.moves,x.mon))return {status:'CLOSED'}
 const m=r.moves[x.mon],base=m.s*x.energy+m.d*Math.floor(x.energy/m.c)+(m.k?m.o*Math.floor(x.energy/m.k):0),damage=base*m.mult
 if(!Number.isSafeInteger(base)||!Number.isFinite(damage)||damage<0||damage>Number.MAX_SAFE_INTEGER)return {status:'INVALID'}
 const before=Math.max(0,clean(r.hp-Math.min(r.hp,day(x.date)*r.hp*r.rate/100)-r.damage))
 if(!before)return {status:'CLOSED'}
 const credit=Math.min(before,damage),hp=clean(before-credit),name=x.name.trim()
 r.damage=clean(r.damage+credit);r.lastDate=x.date;r.rev++
 if(!hp){r.frozen=x.date;r.last=name}
 let p=r.ranking.find(v=>v.name===name);if(!p){p={name,total:0,pct:0};r.ranking.push(p)}
 p.total=clean(p.total+credit);p.pct+=credit*100/r.hp
 return {status:'OK',base,damage,credit,hp}
}
function mergeQueue_(){
 const b=book_(),q=b.getSheetByName('staging_queue'),s=b.getSheetByName('leaderboard_summary'),master=b.getSheetByName('master')
 const [cursor,visits,seconds,matches,blue,red]=s.getRange(1,1,1,6).getValues()[0]
 const n=Math.min(200,q.getLastRow()-cursor);if(n<=0)return 0
 const batch=q.getRange(cursor+1,1,n,3).getValues(),row=[cursor+n,visits,seconds,matches,blue,red],results=[]
 let state
 const errors=[]
 for(const [key,at,raw] of batch){
  let x
  try{
   if(!Number.isSafeInteger(at)||at<1||typeof raw!=='string'||raw.length>512)throw Error('INVALID')
   const o=JSON.parse(raw),auth=o?.type==='draw'||o?.type==='raid';x=auth?officialCheck_(raw,at):validate_(raw,at)
   if(key!==x.nonce)throw Error('KEY')
  }catch(e){
   if(!(e instanceof SyntaxError)&&!['INVALID','KEY'].includes(e.message))throw e
   const pos=cursor+results.length+1
   errors.push({values:[{userEnteredValue:{numberValue:Date.now()}},{userEnteredValue:{stringValue:'INVALID_QUEUE_ROW_'+pos}}]})
   results.push(['row_'+pos,JSON.stringify({status:'INVALID'})])
   continue
  }
  let result={status:'OK'}
  if(x.type==='visit'){row[1]++;row[2]+=x.seconds}
  else if(x.type==='match'){row[3]++;row[4+x.winner]++}
  else{state=state||JSON.parse(master.getRange(2,5,1,1).getValue());result=settleV2_(state,x)}
  results.push([key,JSON.stringify(result)])
 }
 function write(sheet,r,c,values){return {updateCells:{start:{sheetId:sheet.getSheetId(),rowIndex:r-1,columnIndex:c-1},rows:values.map(a=>({values:a.map(v=>({userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:v}}))})),fields:'userEnteredValue'}}}
 const requests=[{addNamedRange:{namedRange:{name:'batch_cursor_'+cursor,range:{sheetId:s.getSheetId(),startRowIndex:0,endRowIndex:1,startColumnIndex:0,endColumnIndex:1}}}},write(s,1,1,[row])]
 if(errors.length)requests.push({appendCells:{sheetId:b.getSheetByName('audit_log').getSheetId(),rows:errors,fields:'userEnteredValue'}})
 if(cursor+n>master.getMaxRows())requests.push({appendDimension:{sheetId:master.getSheetId(),dimension:'ROWS',length:cursor+n-master.getMaxRows()}})
 requests.push(write(master,cursor+1,7,results))
 if(state){const ranks=Object.entries(state.raids).map(([id,r])=>[id,r.ranking.map(p=>{const pct=Math.min(100,+p.pct.toFixed(9));return {...p,pct,count:(pct>=86?40:pct>=46?20:pct>=21?10:pct>=11?5:pct>=5?2:0)+(r.last===p.name?5:0)}}).sort((a,b)=>b.total-a.total)])
 requests.push(write(master,2,5,[[JSON.stringify(state)]]),write(s,2,1,[[JSON.stringify(ranks)]]))}
 Sheets.Spreadsheets.batchUpdate({requests},b.getId());return n
}
function install_(){
 if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='mergeQueue_'))
  ScriptApp.newTrigger('mergeQueue_').timeBased().everyMinutes(10).create()
}
