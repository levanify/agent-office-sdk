import { openProject } from './types.mjs'
import { checkTypes } from './by-type.mjs'
import { root, sourceFiles, read } from './source.mjs'
let t=performance.now(); const lap=(s)=>{console.error(s,Math.round(performance.now()-t)); t=performance.now()}
const all=sourceFiles(), files=all.filter(f=>/\.tsx?$/.test(f)); lap('list '+files.length); console.log(all.filter(f=>!/\.(tsx?|md)$/.test(f)||f.endsWith('.d.ts')))
const p=openProject(root); lap('open')
const got=p.answer(...files.map(f=>p.program.getSourceFile.gen(root+f))); lap('sources')
const given=files.map((file,i)=>({file,source:got[i]})).filter(x=>x.source); console.log('not in program', files.length-given.length, files.filter((f,i)=>!got[i]).slice(0,5))
const hits=checkTypes(given,p); lap('asked')
for (const h of hits) { const s=given.find(g=>g.file===h.file).source.text; console.log(`${h.file}:${s.slice(0,h.at).split('\n').length} [${h.rule}] ${h.message.slice(0,60)} || ${s.slice(h.at,h.at+110).replace(/\n/g,' ')}`) }
process.exit()
