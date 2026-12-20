import {readFile,writeFile} from 'node:fs/promises'
import {update,teams} from '../docs/preseason-2026-27/stats.mjs'
const file='docs/preseason-2026-27/games.json'
let old={}
try{old=JSON.parse(await readFile(file,'utf8')).games}catch(e){if(e.code!=='ENOENT')throw e}
const {data,errors}=await update(old,undefined,(i,n)=>{if(i%25===0)console.log(i,'of',n)},process.env.FULL==='true')
const sorted=x=>Object.fromEntries(Object.entries(x).sort(([a],[b])=>a.localeCompare(b)))
const games=sorted(data)
for(const id of Object.keys(teams))console.log(teams[id],Object.values(games).filter(g=>g.school===id).length)
if(errors.length)console.error(errors)
const pending=errors.map(e=>e.split(' ').slice(0,2).join(' ')).sort()
let prior=[]
try{prior=JSON.parse(await readFile(file,'utf8')).pending||[]}catch(e){if(e.code!=='ENOENT')throw e}
if(Object.keys(games).length && (JSON.stringify(sorted(old))!==JSON.stringify(games)||JSON.stringify(pending)!==JSON.stringify(prior))){
  await writeFile(file,JSON.stringify({updated:new Date().toISOString(),pending,games})+'\n')
}
if(errors.length)process.exitCode=1
