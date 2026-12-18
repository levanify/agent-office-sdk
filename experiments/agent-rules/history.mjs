// node experiments/agent-rules/history.mjs <git folder> <file with one fix per line, starting with its commit>
// For each past fix: did a rule object to a line that the fix then removed, and stop objecting afterwards?
import { parse, ts } from '../core-types/compiler.mjs'
import { rules, check } from './rules.mjs'
import { execFileSync } from 'node:child_process'
import { readFileSync } from 'node:fs'

const [repo, list] = process.argv.slice(2)
const git = (...args) => execFileSync('git', ['-C', repo, ...args], { encoding: 'utf8', maxBuffer: 1 << 28, stdio: ['ignore', 'pipe', 'ignore'] })
const chosen = rules.filter((r) => ['no-type-escape', 'repeatable-engine', 'no-shared-state', 'use-lifetime', 'no-swallowed-error'].includes(r.id))
const hits = (name, text) => { const s = parse(name, text)
  return check(s, { file: name, engine: true }, chosen).map((h) => ({ rule: h.rule, line: s.getLineAndCharacterOfPosition(h.at).line + 1 })) }
const count = (list, rule) => list.filter((h) => h.rule === rule).length

const fixes = readFileSync(list, 'utf8').trim().split('\n')
let looked = 0, missing = 0; const stopped = {}, titles = []
for (const fix of fixes) {
  const sha = fix.split(' ')[0]
  let diff; try { diff = git('diff', '-U0', '--no-renames', `${sha}^`, sha, '--', '*.ts', '*.tsx', ':!*.spec.ts', ':!*.spec.tsx', ':!*.test.ts', ':!**/__tests__/**', ':!**/locale/**') } catch { missing++; continue }
  looked++
  const found = new Set()
  for (const part of diff.split(/^diff --git /m).slice(1)) {
    const name = /^a\/(\S+)/.exec(part)[1], removed = new Set()
    for (const [, start, size = '1'] of part.matchAll(/^@@ -(\d+)(?:,(\d+))?/gm)) for (let i = 0; i < +size; i++) removed.add(+start + i)
    if (!removed.size || /^(examples|mockdata|common|e2e)\//.test(name)) continue
    const before = hits(name, git('show', `${sha}^:${name}`))
    let after = []; try { after = hits(name, git('show', `${sha}:${name}`)) } catch { continue }   // a deleted file fixed nothing
    for (const h of before) if (removed.has(h.line) && count(after, h.rule) < count(before, h.rule)) found.add(`${h.rule}  ${name}:${h.line}`)
  }
  const rulesHit = new Set([...found].map((f) => f.split('  ')[0]))
  for (const r of rulesHit) stopped[r] = (stopped[r] ?? 0) + 1
  if (rulesHit.size) titles.push(`${fix.slice(0, 120)}\n     ${[...found].slice(0, 4).join('\n     ')}`)
}
if (!looked) throw new Error('None of these commits is in that history, so this measured nothing')
console.log(`${looked} fixes looked at, ${missing} not in this history, ${titles.length} where a rule objected to a line the fix removed`)
console.table(stopped)
if (process.argv.includes('--list')) console.log(titles.join('\n'))
