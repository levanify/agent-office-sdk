import { openProject } from './types.mjs'
import { ts } from './parse.mjs'
import { root, sourceFiles } from './source.mjs'
import { isTest, find, engines } from './places.mjs'
const p = openProject(root), t0=performance.now(); let n=0, bad=0
for (const file of sourceFiles()) { if (!/\.tsx?$/.test(file) || isTest(file) || /^packages\/checks|^packages\/core\/src\/define/.test(file)) continue
  const s = p.sourceOf(file); if (!s) { console.log('not in program', file); continue }
  const names = s.statements.filter(ts.isVariableStatement).flatMap((v)=>[...v.declarationList.declarations]).filter(d=>!(d.initializer&&ts.isFunctionLike(d.initializer))).map((d)=>d.name)
  if (!names.length) continue
  for (const [i,ty] of p.types.checker.getTypeAtLocation(names).entries()) { n++; if (p.types.changes(ty)) { bad++; console.log(file, names[i].getText(), '::', p.types.say(ty).slice(0,160)) } }
}
console.log(n, bad, Math.round(performance.now()-t0)); p.close()
