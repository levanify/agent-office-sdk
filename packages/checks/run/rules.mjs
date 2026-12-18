import { check, rules } from '../lint/rules.mjs'
import { parse } from '../lint/parse.mjs'

let problems = 0, examples = 0
for (const r of rules) for (const kind of ['wrong', 'right']) for (const example of r[kind]) {
  examples++
  const [file, code] = Array.isArray(example) ? example : [r.at ?? 'packages/react/src/workspace/tabs.ts', example], hits = check(parse(file, code), { file })
  if (kind === 'wrong' ? hits.some((h) => h.rule === r.id) : hits.length === 0) continue
  problems++
  console.log(`${r.id}, ${kind}: ${code}\n   ${hits.map((h) => `${h.rule}: ${h.message}`).join('\n   ') || 'not noticed'}`)
}
console.log(`rules: ${rules.length} rules, ${examples} examples, ${problems} problems`)
process.exitCode = problems ? 1 : 0
