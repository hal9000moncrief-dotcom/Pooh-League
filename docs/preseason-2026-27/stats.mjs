export const teams = {333:'Alabama',8:'Arkansas',2:'Auburn',57:'Florida',61:'Georgia',96:'Kentucky',99:'LSU',344:'Mississippi State',142:'Missouri',145:'Ole Miss',201:'Oklahoma',2579:'South Carolina',2633:'Tennessee',251:'Texas',245:'Texas A&M',238:'Vanderbilt'}
const api='https://site.api.espn.com/apis/site/v2/sports/basketball/mens-college-basketball/'
const sleep=ms=>new Promise(r=>setTimeout(r,ms))
export async function get(path){
  for(let i=0;i<3;i++){
    try{
      const res=await fetch(api+path,{signal:AbortSignal.timeout(20000)})
      if(!res.ok) throw Error('ESPN '+res.status)
      return await res.json()
    }catch(e){if(i===2)throw e; await sleep(1200*(i+1))}
  }
}
export function games(schedule,id){
  if(!schedule.events?.length || (schedule.team?.id && String(schedule.team.id)!==id)) throw Error('Missing schedule '+id)
  const out=[]
  for(const e of schedule.events){
    const c=e.competitions?.[0], time=Date.parse(e.date)
    if(!(time>=Date.parse('2026-11-01T00:00:00-05:00') && time<Date.parse('2027-01-02T00:00:00-06:00')))continue
    if(e.exhibition || c?.exhibition || /exhibition|scrimmage/i.test(e.name+' '+JSON.stringify(c?.notes)))continue
    if(!(c?.status??e.status)?.type?.completed)continue
    const side=c.competitors.find(x=>String(x.team?.id??x.id)===id)
    if(!side || !e.id)throw Error('Bad event '+e.id)
    const score=side.score?.value??side.score?.displayValue??side.score
    out.push({id:String(e.id),date:e.date,school:id,score:Number(score),name:e.shortName||e.name})
  }
  if(!out.length && Date.now()>Date.parse('2026-12-01'))throw Error('No finals '+id)
  return out
}
export function parse(box,g){
  const side=box.boxscore?.players?.find(t=>String(t.team.id)===g.school)
  const byId=new Map()
  for(const s of side?.statistics||[]){
    if(!s.labels?.includes('PTS'))continue
    for(const a of [...(s.athletes||[]),...(s.bench||[]),...(s.reserves||[])]){
      if(a.didNotPlay || a.active===false && !a.stats?.length)continue
      const id=String(a.athlete?.id||''),name=a.athlete?.displayName||a.athlete?.fullName
      if(byId.has(id))continue
      if(!a.stats?.length || a.stats.every(x=>!x||x==='--')) continue
      const v=Object.fromEntries(s.labels.map((k,i)=>[k,a.stats[i]]))
      const num=x=>{if(!/^\d+$/.test(String(x)))throw Error('Invalid stat for '+name+' in '+g.id);return Number(x)}
      const shots=x=>{
        const parts=String(x).split(/[-/]/).map(num)
        if(parts.length!==2||parts[0]>parts[1])throw Error('Invalid shooting')
        return parts
      }
      const [fg,fga]=shots(v.FG),[three,tpa]=shots(v['3PT']??v['3P']),[ft,fta]=shots(v.FT)
      const [pts,reb,ast,stl,blk,to,pf]=['PTS','REB','AST','STL','BLK','TO','PF'].map(k=>num(v[k]))
      const [m,sec=0]=String(v.MIN).split(':').map(num),min=m+sec/60
      if(!id||!name||pts!==2*fg+three+ft)throw Error('Check player '+name)
      const pooh=pts+reb+ast+stl+blk-(fga-fg)-(fta-ft)-to
      byId.set(id,{id,name,position:a.athlete.position?.abbreviation||'',min,pts,reb,ast,stl,blk,to,pf,fg,fga,three,tpa,ft,fta,pooh})
    }
  }
  const lines=[...byId.values()]
  // ULM official game book, Nov 18. ESPN omitted Luis after the vacated win.
  // https://ulmwarhawks.com/boxscore.aspx?id=16647&path=mbball
  if(g.id==='401917982' && g.school==='99' && g.score===79 &&
     lines.length===8 && lines.reduce((n,p)=>n+p.pts,0)===68 &&
     !lines.some(p=>/\bLuis\b/i.test(p.name))){
    lines.push({id:'lsu-rj-luis-jr',name:'RJ Luis Jr.',position:'G',min:15,pts:11,reb:9,ast:1,
      stl:0,blk:1,to:1,pf:3,fg:3,fga:9,three:1,tpa:4,ft:4,fta:5,pooh:11+9+1+1-6-1-1})
  }
  if(lines.length<5||lines.reduce((n,p)=>n+p.pts,0)!==g.score){
    console.log('Box check',JSON.stringify({game:g,points:lines.reduce((n,p)=>n+p.pts,0),minutes:lines.reduce((n,p)=>n+p.min,0),totals:side?.statistics?.[0]?.totals,players:lines.map(p=>[p.name,p.pts]),scoreboard:box.header?.competitions?.[0]?.competitors?.map(t=>[t.id,t.score])}))
    throw Error('Incomplete box score '+g.id+' '+g.school)
  }
  return {...g,lines}
}
export async function update(old={},read=get,progress=()=>{},refresh=false){
  const data={...old},errors=[],queue=[],scheduleOK=new Set()
  async function run(list,fn){
    const work=list.slice()
    await Promise.all(Array.from({length:4},async()=>{
      while(work.length){
        const item=work.shift()
        try{await fn(item)}catch(e){errors.push(String(item.school||item)+' '+(item.id||'')+' '+e.message)}
      }
    }))
  }
  await run(Object.keys(teams),async id=>{
    const schedule=await read('teams/'+id+'/schedule?season=2027&seasontype=2')
    queue.push(...games(schedule,id))
    scheduleOK.add(id)
  })
  const seen=new Set(),pending=[]
  for(const g of queue){
    const key=g.school+'-'+g.id
    if(seen.has(key))continue
    seen.add(key)
    if(!data[key]||data[key].score!==g.score||refresh)pending.push(g)
  }
  let count=0
  await run(pending,async g=>{
    const key=g.school+'-'+g.id
    data[key]=parse(await read('summary?event='+g.id),g)
    progress(++count,pending.length,data)
  })
  if(!errors.length)for(const [key,g] of Object.entries(data))if(scheduleOK.has(g.school)&&!seen.has(key))delete data[key]
  return {data,errors}
}
export function summarize(data){
  const players=new Map()
  for(const game of Object.values(data)){
    for(const line of game.lines){
      const key=game.school+'-'+line.id
      if(!players.has(key))players.set(key,{name:line.name,school:game.school,team:teams[game.school],position:line.position,gp:0,log:[]})
      const p=players.get(key)
      p.gp++
      p.log.push({date:game.date,name:game.name,...{stats:line}})
      for(const [k,v] of Object.entries(line))if(typeof v==='number')p[k]=(p[k]||0)+v
    }
  }
  for(const p of players.values()){
    for(const k of ['min','pooh','pts','reb','ast','stl','blk','to','pf'])p[k+'Avg']=p[k]/p.gp
    for(const [k,a] of [['fg','fga'],['three','tpa'],['ft','fta']])p[k+'Pct']=p[a]?100*p[k]/p[a]:null
  }
  return [...players.values()]
}
