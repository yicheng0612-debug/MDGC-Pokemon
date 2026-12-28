// Independent test deployment. Bind only to an empty sandbox spreadsheet.
// Enable the advanced Sheets service. No externally callable admin functions.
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
  const code=['INVALID','STALE','BUSY','UNREADY'].includes(e.message)?e.message:'SERVICE'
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
 const now=Date.now(),x=validate_(e?.postData?.contents,now),b=book_()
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
})}
// Single scheduled consumer. Cursor and aggregates are committed in one row.
// Only anonymous match totals, never official scores, are accepted from players.
function mergeQueue_(){
 const b=book_(),q=b.getSheetByName('staging_queue'),s=b.getSheetByName('leaderboard_summary')
 const [cursor,visits,seconds,matches,blue,red]=s.getRange(1,1,1,6).getValues()[0]
 const n=Math.min(200,q.getLastRow()-cursor)
 if(n<=0)return 0
 const batch=q.getRange(cursor+1,2,n,2).getValues()
 const row=[cursor+n,visits,seconds,matches,blue,red]
 for(const [at,raw] of batch){
  const x=validate_(raw,at)
  if(x.type==='visit'){row[1]++;row[2]+=x.seconds}
  else{row[3]++;row[4+x.winner]++}
 }
 s.getRange(1,1,1,6).setValues([row])
 return n
}
function install_(){
 if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='mergeQueue_'))
  ScriptApp.newTrigger('mergeQueue_').timeBased().everyMinutes(10).create()
}
