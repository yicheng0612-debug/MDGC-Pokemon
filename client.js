'use strict'
const staticJSON=async path=>{
 const url=new URL(path,location.href)
 if(url.origin!==location.origin)throw Error('快照來源不符')
 const r=await fetch(url,{signal:AbortSignal.timeout(15000)})
 if(!r.ok)throw Error('找不到快照')
 return r.json()
}
async function apiV2(action,value){
 if(!MDGC_CONFIG.endpoint){
  if(action==='meta')return {version:MDGC_CONFIG.previewVersion,snapshot_url:'snapshots/test.json'}
  if(action==='music'&&typeof offlineTrack==='string')return offlineTrack
  throw Error('離線試玩無法連線')
 }
 const url=new URL(MDGC_CONFIG.endpoint)
 if(!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(url.href))throw Error('服務網址無效')
 const options={credentials:'omit',signal:AbortSignal.timeout(30000),cache:'no-store'}
 if(action==='submit')Object.assign(options,{method:'POST',headers:{'Content-Type':'text/plain;charset=UTF-8'},body:JSON.stringify(value),keepalive:true})
 else{url.searchParams.set('action',action);if(value)url.searchParams.set('version',value)}
 const response=await fetch(url,options),r=await response.json()
 if(!response.ok||!r.ok)throw Object.assign(Error(r.message||'無法讀取資料'),{permanent:r.code==='INVALID'})
 return r.data
}
const runtimeV2=MDGC2.create({api:apiV2,storage:MDGC_CONFIG.endpoint?localStorage:sessionStore21,staticJSON,scope:MDGC_CONFIG.scope})
let mapsV2=[],manifestV2
function indexV2(){
 mapsV2=[db.dex.filter(x=>!x.pending),db.dex].map(list=>{
  const index=MDGC2.index(list)
  for(const m of list)index.byId.set(MDGC2.norm(monLabel(m)),m)
  return index
 })
}
function fallbackV2(el){
 if(el.dataset.failedV2)return
 console.warn('缺圖',el.dataset.drive||el.alt||el.getAttribute('src')?.slice(-45))
 el.dataset.failedV2='1';el.onerror=null;el.removeAttribute('srcset')
 el.src=manifestV2?.fallback||'assets/missing.svg'
}
document.addEventListener('error',e=>{
 if(e.target instanceof HTMLImageElement){
  const el=e.target,src=el.getAttribute('src')
  queueMicrotask(()=>{if(el.isConnected&&(!el.getAttribute('src')||el.getAttribute('src')===src))fallbackV2(el)})
 }
},true)
async function assetsV2(){
 const {media,lists}=manifestV2=await staticJSON('asset-manifest.json')
 cards14=manifest14(lists[0]);heads14=manifest14(lists[1]);indexHeadsV2()
 for(const map of [packaged21,sprite24,audio24])for(const k of Object.keys(map)){
  if(Object.hasOwn(media,map[k]))map[k]=media[map[k]]
 }
 for(const [i,k] of ['bgclash','bgarena','bgfield','bgstadium16','bgvortex'].entries())
  document.documentElement.style.setProperty('--'+k,'url("'+media['ASSET40_'+i]+'")')
}
async function rpc21(name,...args){
 if(name==='read21'){
  const data=await runtimeV2.read(Boolean(args[1]))
  return data.rev===args[1]?{unchanged:true}:data
 }
 if(name==='sound35')return apiV2('music')
 throw Error('請使用管理站')
}
function summaryV2(type,fields,button){
 if(!MDGC_CONFIG.endpoint)return Promise.resolve(false)
 const ev={nonce:crypto.randomUUID(),at:Date.now(),type,...fields}
 return runtimeV2.send(ev,button).catch(err=>console.error('無法保存摘要',err.message))
}
async function startV2(){
 if(!MDGC_CONFIG.endpoint)main.textContent='正在準備離線試玩…'
 try{
  await Promise.all([assetsV2(),runtimeV2.read()])
  await refresh21(3)
  if(MDGC_CONFIG.endpoint&&!problem21){runtimeV2.flush().catch(console.warn);addEventListener('online',()=>runtimeV2.flush().catch(console.warn))}
 }catch(err){main.textContent='連線失敗，請重新整理。';console.warn(err.message)}
}
const headByIdV2=new Map(),headByNameV2=new Map()
function indexHeadsV2(){
 headByIdV2.clear();headByNameV2.clear()
 for(const [stem,file] of heads14){
  if(!file)continue
  headByIdV2.set(file.id,file)
  const num=stem.match(/^\d+/)?.[0],body=stem.slice(num?.length||0)
  if(!num||!body)continue
  for(const prefix of ['*',key(num)])for(const regional of [false,true]){
   if(regional&&!body.includes('阿羅拉'))continue
   const names=new Set([body]),base=body.replace(/^m\d?/,'')
   if(base.startsWith('超級'))names.add(base)
   if(regional&&body.endsWith('阿羅拉'))names.add(body.slice(0,-3))
   for(const name of names){
    const k=JSON.stringify([prefix,regional,name])
    headByNameV2.set(k,headByNameV2.has(k)?null:file)
   }
  }
 }
}
