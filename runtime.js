'use strict'
const MDGC2 = (()=>{
 const norm=x=>String(x??'').normalize('NFKC').trim().toLowerCase().replace(/^#/,'').replace(/^0+(?=\d)/,'').replace(/aloal$/,'alola').replace(/^130ms$/,'130sm').replace(/-shiny$/,'s')
 function index(list){
  const byId=new Map(),byName=new Map()
  for(const m of list){
   const name=norm(m.n)
   byId.set(norm(m.id),m)
   byName.set(name,byName.has(name)?null:m)
  }
  return {byId,find:v=>byId.get(norm(v))||byName.get(norm(v))||null}
 }
 function draw(list,qty,excluded=[],random=Math.random){
  if(!Number.isInteger(qty)||qty<1||qty>50)throw Error('數量錯誤')
  const blocked=new Set(excluded)
  const weights=list.map((r,i)=>blocked.has(i)||r[2].endsWith('z')?0:Number(r[5]))
  if(weights.some(w=>!Number.isSafeInteger(w)||w<0))throw Error('機率設定錯誤')
  const wins=[]
  while(wins.length<qty){
   const sum=weights.reduce((a,b)=>a+b,0)
   if(!sum)break
   let x=Math.floor(random()*sum)
   const i=weights.findIndex(w=>(x-=w)<0)
   wins.push(i)
   if(list[i][2].endsWith('x'))weights[i]=0
  }
  if(!wins.length)throw Error('已抽完')
  return wins
 }
 function create({api,storage,staticJSON,now=Date.now,sleep=ms=>new Promise(r=>setTimeout(r,ms)),scope}){
  const key='mdgc2:'+scope, queue=key+':pending_queue:',busy=new Map()
  let memory,loading
  function cached(k){try{return JSON.parse(storage.getItem(k))}catch{return null}}
  const valid=(v,version)=>v?.version===version&&v?.data?.rows&&v.data.state&&v.data.rev
  async function load(){
   const meta=await api('meta')
   if(!meta?.version)throw Error('版本缺失')
   if(valid(memory,meta.version))return memory
   const saved=cached(key)
   if(valid(saved,meta.version))return memory=saved
   let next
   if(meta.snapshot_url)try{next=await staticJSON(meta.snapshot_url)}catch{}
   if(!valid(next,meta.version))next=await api('snapshot',meta.version)
   if(!valid(next,meta.version))throw Error('快照版號不符')
   memory={version:meta.version,at:now(),data:next.data}
   try{storage.setItem(key,JSON.stringify(memory))}catch{console.warn('快取空間不足')}
   return memory
  }
  async function read(force=false){
   if(!loading&&(!memory||force))loading=load().finally(()=>{loading=null})
   return structuredClone((await (loading||memory)).data)
  }
  async function dispatch(event){
   const k=queue+event.nonce
   for(let attempt=0;attempt<=3;attempt++){
    if(attempt)await sleep(1000*2**(attempt-1))
    try{
     const receipt=await api('submit',event)
     if(receipt?.nonce!==event.nonce)throw Error('回執不符')
     storage.removeItem(k)
     return true
    }catch(err){if(err.permanent){
     storage.setItem(key+':rejected:'+event.nonce,JSON.stringify(event))
     storage.removeItem(k)
     console.warn('摘要遭拒，已隔離',event.nonce)
     return false
    }}
   }
   return false
  }
  function send(event,button){
   if(busy.has(event.nonce))return busy.get(event.nonce)
   if(button)button.disabled=true
   const k=queue+event.nonce,body=JSON.stringify(event)
   const task=(async()=>{
    const prior=storage.getItem(k)
    if(prior&&prior!==body)throw Error('相同識別碼有不同內容')
    storage.setItem(k,body)
    if(globalThis.navigator?.onLine===false)return false
    return dispatch(event)
   })().finally(()=>{busy.delete(event.nonce);if(button)button.disabled=false})
   busy.set(event.nonce,task)
   return task
  }
  async function flush(){
   const keys=Array.from({length:storage.length},(_,i)=>storage.key(i)).filter(k=>k?.startsWith(queue))
   for(const k of keys){const ev=cached(k);if(ev&&k===queue+ev.nonce&&!await send(ev)&&storage.getItem(k))break}
  }
  return {read,send,flush}
 }
 return {create,draw,index,norm}
})()
if(typeof module!=='undefined')module.exports=MDGC2
