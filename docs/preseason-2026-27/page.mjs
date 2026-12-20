import {teams,summarize} from './stats.mjs'
const $=s=>document.querySelector(s)
function el(tag,value,parent){
  const node=document.createElement(tag)
  node.textContent=value
  parent.append(node)
  return node
}
const views={poohAvg:'Player Pooh Summary',school:'Pooh Summary by Team',fgPct:'Field Goal %',threePct:'3-Point %',ftPct:'Free Throw %',rebAvg:'Rebounds',blkAvg:'Blocked Shots',astAvg:'Assists',stlAvg:'Steals',toAvg:'Turnovers',pfAvg:'Personal Fouls'}
const labels={name:'Player',team:'School',position:'Pos',gp:'GP',minAvg:'Min/G',poohAvg:'Pooh/G',pooh:'Pooh',ptsAvg:'PTS/G',rebAvg:'REB/G',astAvg:'AST/G',stlAvg:'STL/G',blkAvg:'BLK/G',toAvg:'TO/G',pfAvg:'PF/G',fgPct:'FG%',threePct:'3P%',ftPct:'FT%',pts:'PTS',reb:'REB',ast:'AST',stl:'STL',blk:'BLK',to:'TO',pf:'PF',fg:'FGM',fga:'FGA',three:'3PM',tpa:'3PA',ft:'FTM',fta:'FTA',min:'MIN'}
const shots={fgPct:['fg','fga'],threePct:['three','tpa'],ftPct:['ft','fta']}
const summaryLabels={team:'Team Name',cost:'Cost',name:'Name',code:'Team',height:'Height',weight:'Weight',classYear:'Class',position:'Position',minAvg:'Min/G',poohAvg:'Avg',pooh:'Total',ptsAvg:'PPG',rebAvg:'R/G',astAvg:'A/G',blkAvg:'B/G',stlAvg:'S/G',toAvg:'T/G'}
const codes={333:'ALA',8:'ARK',2:'AUB',57:'FLA',61:'UGA',96:'UK',99:'LSU',344:'MSST',142:'MIZ',145:'MISS',201:'OU',2579:'SC',2633:'TENN',251:'TEX',245:'TA&M',238:'VAN'}
let schedule={},gameKeys=[]
let players=[],games={},view,key,dir,output=[]
const day=d=>new Date(d).toLocaleDateString('en-US',{month:'short',day:'numeric',timeZone:'America/Chicago'})
const stamp=d=>new Date(d).toLocaleString('en-US',{timeZone:'America/Chicago',dateStyle:'medium',timeStyle:'short'})+' CT'
for(const [id,name] of Object.entries(teams).sort((a,b)=>a[1].localeCompare(b[1])))$('#schools').add(new Option(name,id))
for(const [id,title] of Object.entries(views)){
  const b=el('button',title,$('nav'))
  b.id='v-'+id
  b.onclick=()=>location.hash=id
}
function select(){
  view=Object.hasOwn(views,location.hash.slice(1))?location.hash.slice(1):'poohAvg'
  key=view==='school'?'poohAvg':view
  dir=-1
  for(const b of $('nav').children)b.setAttribute('aria-pressed',b.id==='v-'+view)
  $('#attempts').hidden=!shots[view]
  draw()
}
window.onhashchange=select
for(const input of document.querySelectorAll('input,select'))input.oninput=draw
const fmt=(v,k)=>k.startsWith('game')?(v??''):v==null?'—':k.endsWith('Avg')?v.toFixed(2):k.endsWith('Pct')?v.toFixed(1)+'%':v
function detail(p){
  $('dialog h2').textContent=p.name+' · '+p.team
  const t=$('#log'); t.replaceChildren()
  const ks=['pooh','min','pts','reb','ast','stl','blk','to','pf','fg','fga','three','tpa','ft','fta']
  const h=t.insertRow()
  for(const s of ['Game',...ks.map(k=>labels[k])])el('th',s,h)
  for(const g of [...p.log].sort((a,b)=>b.date.localeCompare(a.date))){
    const r=t.insertRow()
    el('td',day(g.date)+' · '+g.name,r)
    for(const k of ks)el('td',g.stats[k],r)
  }
  $('dialog').showModal()
}
$('#close').onclick=()=>$('dialog').close()
function draw(){
  const t=$('#results');t.replaceChildren()
  const extra=shots[view]||[view.slice(0,-3)]
  const summary=view==='poohAvg'||view==='school'
  const title=k=>k.startsWith('game')?k.slice(4):(summary?summaryLabels[k]:null)||labels[k]
  const columns=summary?['team','cost','name','code','height','weight','classYear','position','minAvg','poohAvg','pooh',...gameKeys,'ptsAvg','rebAvg','astAvg','blkAvg','stlAvg','toAvg','gp']:[...new Set(['name','team','gp',...(view==='school'?[]:[view,...extra]),...Object.keys(labels).filter(k=>k!=='min')])]
  const h=t.insertRow()
  for(const k of columns){
    const th=el('th','',h)
    if(k==='name')th.className='pin'
    if(k.startsWith('game'))th.title='School game '+k.slice(4)+' · Pooh points'
    if(key===k)th.setAttribute('aria-sort',dir===1?'ascending':'descending')
    el('button',title(k)+(key===k?(dir===1?' ↑':' ↓'):''),th).onclick=()=>{
      dir=key===k?-dir:['name','team','position'].includes(k)?1:-1;key=k;draw()
    }
  }
  const search=$('#search').value.trim().toLowerCase()
  const list=players.filter(p=>(!$('#schools').value||p.school===$('#schools').value)&&p.name.toLowerCase().includes(search)&&p.gp>=Number($('#min').value)&&(!shots[view]||p[extra[1]]>=Number($('#att').value)))
  list.sort((a,b)=>(view==='school'?a.team.localeCompare(b.team):0)||
    Number(a[key]==null)-Number(b[key]==null)||dir*(typeof a[key]==='string'?a[key].localeCompare(b[key]):a[key]-b[key])||
    b.poohAvg-a.poohAvg||a.name.localeCompare(b.name))
  output=[columns.map(title)]
  let team=''
  for(const p of list){
    if(view==='school'&&team!==p.team){
      team=p.team
      const r=t.insertRow();r.className='group';el('td',team,r).colSpan=columns.length
    }
    const r=t.insertRow()
    output.push(columns.map(k=>fmt(p[k],k)))
    for(const k of columns){
      const c=el('td',k==='name'?'':fmt(p[k],k),r)
      if(k===key)c.className='active'
      if(k.startsWith('game')){
        const g=schedule[p.school][Number(k.slice(4))-1]
        c.title=g?day(g.date)+' · '+g.name+' · '+(p[k]??'Did not play'):'Not played yet'
      }
      if(k==='name'){c.className='pin';const b=el('button',p.name,c);b.className='player';b.onclick=()=>detail(p)}
    }
  }
  $('#csv').disabled=!list.length
  if(!list.length)el('td',players.length?'No players match these filters.':'Waiting for validated box scores.',t.insertRow()).colSpan=columns.length
}
$('#csv').onclick=()=>{
  const csv=output.map(row=>row.map(x=>'"'+String(x).replace(/^[=+@]/,"'$&").replaceAll('"','""')+'"').join(',')).join('\r\n')
  const a=document.createElement('a')
  a.href=URL.createObjectURL(new Blob(['\ufeff'+csv],{type:'text/csv'}));a.download='SEC-2026-27-'+view+'.csv';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),3000)
}
function render(data,bios={}){
  games=data;players=summarize(games)
  const all=Object.values(games)
  schedule=Object.fromEntries(Object.keys(teams).map(id=>[id,[]]))
  for(const g of all)schedule[g.school].push(g)
  for(const group of Object.values(schedule))group.sort((a,b)=>Date.parse(a.date)-Date.parse(b.date)||a.id.localeCompare(b.id))
  gameKeys=Array.from({length:Math.max(...Object.values(schedule).map(a=>a.length))},(_,i)=>'game'+(i+1))
  for(const p of players){
    const bio=bios[p.school+'-'+p.log[0].stats.id]||{}
    Object.assign(p,{cost:'',code:codes[p.school],height:bio.height||'',weight:bio.weight||'',classYear:bio.classYear||'',position:bio.position||p.position})
    const id=p.log[0].stats.id
    schedule[p.school].forEach((g,i)=>{
      const line=g.lines.find(x=>x.id===id)
      if(line)p[gameKeys[i]]=line.pooh
    })
  }
  $('#counts').textContent=players.length+' players · '+new Set(all.map(g=>g.id)).size+' games · '+new Set(all.map(g=>g.school)).size+' of 16 schools'
  $('#coverage').replaceChildren()
  for(const [id,name] of Object.entries(teams).sort((a,b)=>a[1].localeCompare(b[1]))){
    const group=all.filter(g=>g.school===id).sort((a,b)=>b.date.localeCompare(a.date))
    el('div',name+' · '+group.length+' games'+(group.length?' · latest '+day(group[0].date):''),$('#coverage'))
  }
  draw()
}
select()
const sources=['./games.json','https://raw.githubusercontent.com/hal9000moncrief-dotcom/Pooh-League/main/docs/preseason-2026-27/games.json']
let current=''
async function refresh(){
  const responses=await Promise.allSettled(sources.map(async url=>{
    const res=await fetch(url,{cache:'no-store',signal:AbortSignal.timeout(15000)})
    if(!res.ok)throw Error(res.status)
    return res.json()
  }))
  const latest=responses.map(r=>r.value).filter(x=>x?.games&&x.updated).sort((a,b)=>b.updated.localeCompare(a.updated))[0]
  if(!latest||latest.updated<current){
    $('#status').textContent=current?'Could not refresh. Showing data saved '+stamp(current):'Statistics unavailable. Retry shortly.'
    return
  }
  const pending=(latest.pending||[]).map(s=>teams[s.split(' ')[0]]||'ESPN')
  $('#status').textContent='Last data change · '+stamp(latest.updated)+(pending.length?' · Pending verification: '+pending.join(', '):'')
  if(latest.updated!==current){current=latest.updated;render(latest.games,latest.bios)}
}
refresh()
setInterval(refresh,900000)
document.addEventListener('visibilitychange',()=>{if(!document.hidden)refresh()})
