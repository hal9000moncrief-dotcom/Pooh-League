import {readFile,writeFile} from 'node:fs/promises'
import {update,teams,get} from '../docs/preseason-2026-27/stats.mjs'
const file='docs/preseason-2026-27/games.json'
let saved={}
try{saved=JSON.parse(await readFile(file,'utf8'))}catch(e){if(e.code!=='ENOENT')throw e}
const {games:old={},bios:previous={}}=saved
const bios={...previous}
// Seasonal exceptions for the vacated LSU game and missing ESPN class years.
bios['99-lsu-rj-luis-jr']??={height:"6' 7\"",weight:'220 lbs',classYear:'SR',position:'G'}
const {data,errors}=await update(old,undefined,(i,n)=>{if(i%25===0)console.log(i,'of',n)},process.env.FULL==='true')
const sorted=x=>Object.fromEntries(Object.entries(x).sort(([a],[b])=>a.localeCompare(b)))
const games=sorted(data)
for(const id of Object.keys(teams))console.log(teams[id],Object.values(games).filter(g=>g.school===id).length)
if(errors.length)console.error(errors)
const pending=errors.map(e=>e.split(' ').slice(0,2).join(' ')).sort()
const prior=saved.pending||[]
for(const school of Object.keys(teams)){
  const players=new Map(Object.values(games).filter(g=>g.school===school).flatMap(g=>g.lines.map(p=>[p.id,p.name])))
  if(process.env.FULL!=='true' && [...players.keys()].every(id=>bios[school+'-'+id]))continue
  try{
    const roster=await get('teams/'+school+'/roster?season=2027')
    const athletes=(roster.athletes||[]).flatMap(a=>a.items||[a])
    for(const [id,name] of players){
      const a=athletes.find(x=>String(x.id)===id) || (id==='lsu-rj-luis-jr' && athletes.find(x=>/Luis/.test(x.displayName)))
      if(!a)continue
      bios[school+'-'+id]={
        height:a.displayHeight||(a.height?Math.floor(a.height/12)+"' "+a.height%12:''),
        weight:a.displayWeight||(a.weight?a.weight+' lbs':''),
        classYear:a.experience?.abbreviation||a.experience?.displayValue||a.experience?.name||'',
        position:a.position?.abbreviation||''
      }
    }
    console.log('Roster',teams[school],athletes.length,'unmatched',[...players].filter(([id])=>!bios[school+'-'+id]).map(x=>x[1]))
  }catch(e){console.warn('Roster unavailable',school,e.message)}
}
for(const [key,year] of [['2-5345015','SR'],['96-5454840','JR']]){
  if(bios[key])bios[key].classYear||=year
}
if(Object.keys(games).length && (JSON.stringify(sorted(old))!==JSON.stringify(games)||JSON.stringify(pending)!==JSON.stringify(prior)||JSON.stringify(previous)!==JSON.stringify(bios))){
  await writeFile(file,JSON.stringify({updated:new Date().toISOString(),pending,bios,games})+'\n')
}
if(errors.length)process.exitCode=1
