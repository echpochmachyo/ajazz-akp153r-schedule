const fs=require('fs')
function list(s){const raw=s.match(/_DRIVE_ivd'\]\s*=\s*'([^']+)'/)[1];return JSON.parse(JSON.parse('"'+raw.replace(/\\x/g,'\\u00')+'"'))[0].map(a=>[a[0],a[2],a[9],a[10]])}
const {Workbook}=require('exceljs'),{Resvg}=require('@resvg/resvg-js')
const folders=['1kUYiSAafghhYR0ARyXwPW1HZPpHcFIag','1bdHCozxsjzy7BVd76sBTTK_ckhZ78wbo']
const slots=folders.map((_,i)=>{
 try{return {data:JSON.parse(fs.readFileSync('cache'+i+'.json')),offline:true}}catch{return {}}
})
const keys=new Map()
const norm=s=>String(s||'').toUpperCase().replace(/[–—−‑]/g,'-').replace(/\s/g,'').replace(/[A-Z]/g,c=>({'A':'А','B':'В','C':'С','E':'Е','H':'Н','K':'К','M':'М','O':'О','P':'Р','T':'Т','X':'Х'})[c]||c)
function newest(html){
 const entries=list(html).filter(([id,name])=>/^[\w-]+$/.test(id)&&/\.xlsx$/i.test(name))
 const [id,name,created,modified]=entries.sort((a,b)=>Math.max(b[2],b[3])-Math.max(a[2],a[3]))[0]
 return {id,name,version:[id,modified,name].join(':')}
}
async function parse(buffer){
 const book=await new Workbook().xlsx.load(buffer)
 const groups=new Set(),rows=[],lessons=[]
 let date=''
 for(const sheet of book.worksheets){
  const n=sheet.name.match(/пара\s*(\d+)/i)?.[1]
  if(!n)continue
  lessons.push(n)
  const day=sheet.getCell('A1').value
  if(day instanceof Date)date=day.toISOString().slice(0,10).split('-').reverse().join('.')
  sheet.eachRow((row,i)=>{
   if(i<2)return
   for(const col of [2,5]){
    const raw=norm(row.getCell(col).text)
    for(const group of raw.match(/[А-ЯЁA-Z]+-\d+[А-ЯЁA-Z]*/g)||[]){
     const room=row.getCell(col-1).text.trim(),teacher=row.getCell(col+1).text.trim()
     groups.add(group)
     if(!rows.some(r=>r.group===group&&r.n===n&&r.room===room&&r.teacher===teacher))rows.push({group,n,room,teacher})
    }
   }
  })
 }
 if(!lessons.length||!rows.length)throw Error('Неизвестная структура Excel')
 return {date,rows,lessons,groups:[...groups].sort((a,b)=>a.localeCompare(b,'ru'))}
}
async function get(url){
 const r=await fetch(url,{signal:AbortSignal.timeout(20000),headers:{'Cache-Control':'no-cache'}})
 if(!r.ok)throw Error('HTTP '+r.status)
 const data=Buffer.from(await r.arrayBuffer())
 if(data.length>10000000)throw Error('Слишком большой файл')
 return data
}
function refresh(i,force=false){
 const slot=slots[i]
 if(slot.pending)return slot.pending
 if(!force&&Date.now()-slot.checked<300000)return Promise.resolve()
 slot.pending=(async()=>{
  try{
   const file=newest((await get('https://drive.google.com/drive/folders/'+folders[i])).toString())
   if(file.version!==slot.data?.version||force){
    const data=await parse(await get('https://drive.usercontent.google.com/download?export=download&id='+file.id))
    slot.data={...file,...data,date:data.date||file.name.split('.xlsx')[0]}
    fs.writeFileSync('cache'+i+'.json',JSON.stringify(slot.data))
   }
   slot.offline=false
  }catch{slot.offline=true}
  finally{
   slot.checked=Date.now()
   slot.pending=null
   for(const [ctx,k] of keys)if(k.site===i)draw(ctx)
  }
 })()
 return slot.pending
}
function png(k,slot){
 const data=slot.data
 const found=data?.rows.filter(x=>x.group===k.group&&x.n===k.n)||[]
 const color=slot.offline?'#FFBF69':found.length?'#62E6CE':'#B0C7FF'
 const esc=s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;')
 function label(y,s,size,fill='#F5F9FF',weight=700){
  return '<text x="72" y="'+y+'" text-anchor="middle" fill="'+fill+'" font-family="Segoe UI" font-weight="'+weight+'" font-size="'+Math.min(size,190/Math.max(1,s.length))+'">'+esc(s)+'</text>'
 }
 let body=label(22,k.group+' · '+k.n+' пара',16,color)
 if(found.length===1){
  const x=found[0],parts=x.teacher.split(/\s+/)
  body+=label(76,x.room||'—',53)+label(98,parts[0]||'Нет данных',19)+label(116,parts.slice(1).join(' '),15,color)
 }else if(found.length){
  found.slice(0,3).forEach((x,i)=>body+=label(54+i*27,x.room+' '+x.teacher,16))
 }else{
  if(data&&!data.groups.includes(k.group))body+=label(91,'-',54)
  else body+=label(74,data?'Нет записи':slot.offline?'Нет связи':'Загрузка',23)+label(99,data?'на эту пару':'Google Диск',15,color)
 }
 body+=label(138,(slot.offline&&data?'КЭШ · ':'')+(data?.date||'Расписание'),14,slot.offline?color:'#BFCDE2')
 return new Resvg('<svg xmlns="http://www.w3.org/2000/svg" width="144" height="144"><rect width="144" height="144" rx="17" fill="#000000"/><rect width="144" height="30" rx="9" fill="#000000"/>'+body+'</svg>').render().asPng()
}
let ws
function send(event,context,payload){
 if(ws?.readyState===1)ws.send(JSON.stringify({event,context,payload,action:'com.local.schedule.lesson'}))
}
function draw(ctx){
 const k=keys.get(ctx)
 if(!k)return
 const slot=slots[k.site],d=slot.data
 send('setImage',ctx,{target:0,image:'data:image/png;base64,'+png(k,slot).toString('base64')})
 send('setTitle',ctx,{title:'',target:0})
 send('sendToPropertyInspector',ctx,{groups:d?.groups||[],site:k.site,date:d?.date,offline:slot.offline,checked:slot.checked,entries:d?.rows.filter(x=>x.group===k.group&&x.n===k.n)})
}
function receive({event,context:ctx,payload:p,action}){
 if(!ctx||action&&action!=='com.local.schedule.lesson')return
 if(event==='willDisappear')return keys.delete(ctx)
 if(event==='willAppear'||event==='didReceiveSettings'){
  const s=p?.settings||{}
  const k={site:Number(s.site)===1?1:0,group:norm(s.group||'ИС-21').slice(0,24),n:String(s.n||3)}
  keys.set(ctx,k);draw(ctx);refresh(k.site)
 }else if(keys.has(ctx)){
  if(event==='keyDown'||event==='sendToPlugin'&&p?.refresh)refresh(keys.get(ctx).site,true)
  else if(['propertyInspectorDidAppear','sendToPlugin'].includes(event))draw(ctx)
 }
}
if(require.main===module){
 const args=process.argv.slice(2)
 function arg(key){return args[args.findIndex(a=>a.toLowerCase()==='-'+key)+1]}
 const port=arg('port')
 if(!/^\d+$/.test(port))process.exit(1)
 ws=new WebSocket('ws://127.0.0.1:'+port)
 ws.onopen=()=>ws.send(JSON.stringify({event:arg('registerevent'),uuid:arg('pluginuuid')}))
 ws.onmessage=e=>{try{receive(JSON.parse(e.data))}catch{}}
 ws.onclose=()=>process.exit()
 setInterval(()=>{for(const site of new Set([...keys.values()].map(k=>k.site))){slots[site].checked=0;refresh(site)}},300000)
}
module.exports={parse,newest,refresh,slots,png}

