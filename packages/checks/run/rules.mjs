import { checkTypes, typedRules } from '../lint/by-type.mjs'
import { knownGaps } from '../lint/known-gaps.mjs'
import { judgePath, places } from '../lint/places.mjs'
import { check, rules } from '../lint/rules.mjs'
import { closeParser, parse } from '../lint/parse.mjs'
import { read, root, sourceFiles } from '../lint/source.mjs'
import { exampleFile, openExamples } from '../lint/types.mjs'

const each = (entry, name, rule) => ['wrong', 'right'].flatMap((kind) => (entry[kind] ?? []).map((given) => { const [file, code, beside] = Array.isArray(given) ? given : [entry.at ?? 'packages/react/src/workspace/tabs.ts', given]; return { name, rule, file, code, beside, isWrong: kind === 'wrong' } }))
const examples = [...rules, ...typedRules].flatMap((r) => each(r, r.id, r.id)).concat(knownGaps.flatMap((g) => each({ wrong: g.refused, right: g.accepted }, g.name, g.rule)))
const isCode = (e) => /\.tsx?$/.test(e.file), coded = examples.filter(isCode), types = await openExamples(root, coded)
const files = (await types.sourcesOf(coded.map((e, i) => exampleFile(i, e.file)))).map((source, i) => ({ file: exampleFile(i, coded[i].file), source })), reached = await types.importsOf(files), typed = Map.groupBy(await checkTypes(files, types, typedRules, (file) => file.replace(/^\.examples\/\d+\//, '')), (hit) => hit.file)
const hitsOf = (e) => { const problem = judgePath(e.file)
  if (!isCode(e)) return problem === undefined ? [] : [{ rule: 'known-place', message: problem }]
  const { file, source } = files[coded.indexOf(e)]
  return [...check(source, { file: e.file, found: (what) => reached.get(`${file} ${what}`) }), ...(typed.get(file) ?? [])] }
let problems = 0
const tell = (line) => { problems++; console.log(line) }
for (const e of examples) { const hits = hitsOf(e); if (e.isWrong ? !hits.some((h) => h.rule === e.rule) : hits.length > 0) tell(`${e.name}, ${e.isWrong ? 'wrong' : 'right'}: ${e.file} ${e.code}\n   ${hits.map((h) => `${h.rule}: ${h.message}`).join('\n   ') || 'not noticed'}`) }
await types.close()
const every = 'K21 accepts a real file of every kind of place, with every rule switched on', paths = sourceFiles().filter((f) => /\.(tsx?|mjs)$/.test(f) && !f.endsWith('.d.ts')), excused = new Set(JSON.parse(read('exceptions.json')).map((e) => e.file))
for (const place of places.filter((p) => !p.path.endsWith('.d'))) {
  const file = paths.find((f) => place.pattern.test(f) && !excused.has(f) && !/\.(test|cases)\./.test(f))
  if (file === undefined) { if (!examples.some((e) => !e.isWrong && place.pattern.test(e.file))) tell(`${every}: no file stands in ${place.path}, so nobody knows whether the rules accept one`) }
  else for (const hit of check(await parse(file, read(file)), { file })) tell(`${every}: ${file} ${hit.rule}: ${hit.message}`)
}
await closeParser()
for (const rule of [...rules, ...typedRules]) if (!examples.some((e) => e.isWrong && e.rule === rule.id)) tell(`${rule.id} has no example that it must refuse`)
console.log(`rules: ${rules.length + typedRules.length} rules, ${examples.length} examples, ${knownGaps.length} groups of known gaps, ${problems} problems`)
process.exitCode = problems ? 1 : 0
