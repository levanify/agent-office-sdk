import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { compare, inWords } from '../src/contracts/compare.ts'
import { contractNow } from '../src/contracts/contract-now.ts'
import { exampleProblems } from '../src/contracts/old-examples.ts'
import { historiesNow, historyProblems, Histories } from '../src/contracts/histories.ts'
import { roomToGrow } from '../src/contracts/room-to-grow.ts'
import { Saved } from '../src/contracts/saved-contract.ts'

const folder = new URL('../contract/', import.meta.url), file = new URL('2026-12-19.json', folder), history = new URL('2026-12-19-histories.json', folder)
const now = await contractNow(), cramped = roomToGrow(now)
for (const problem of cramped) console.log(`  leaves no room to grow: ${problem}`)
if (process.argv.includes('--publish')) {
  if (existsSync(file)) { console.log('contract: this version is published already, and never changes again'); process.exit(1) }
  if (cramped.length > 0) { console.log('contract: not published. These cost nothing now, and cannot be repaired later'); process.exit(1) }
  mkdirSync(folder, { recursive: true })
  writeFileSync(file, `${JSON.stringify(now, undefined, 1)}\n`)
  writeFileSync(history, `${JSON.stringify(historiesNow())}\n`)
  console.log('contract: the first version is saved')
} else if (!existsSync(file)) {
  console.log(`contract: nothing is published yet, so nothing can break. ${Object.keys(now.actions).length} actions and ${Object.values(now.edits).flat().length} edits leave ${cramped.length === 0 ? 'room to grow' : `${cramped.length} places without room to grow`}. Publish with --publish`)
  if (cramped.length > 0) process.exitCode = 1
} else {
  const was = Saved.parse(JSON.parse(readFileSync(file, 'utf8'))), changes = compare(was, now), broken = [...changes.filter((c) => c.level === 'breaks').map(inWords), ...exampleProblems(was), ...historyProblems(Histories.parse(JSON.parse(readFileSync(history, 'utf8'))))]
  for (const line of [...broken, ...changes.filter((c) => c.level !== 'breaks').map(inWords)]) console.log(`  ${line}`)
  console.log(`contract: ${Object.keys(was.actions).length} actions, ${Object.values(was.edits).flat().length} edits, ${Object.values(was.recorded).flatMap(Object.keys).length} kinds of recorded step. ${broken.length} changes would break somebody, and ${changes.length - changes.filter((c) => c.level === 'breaks').length} need a person`)
  if (broken.length > 0 || cramped.length > 0) process.exitCode = 1
}
process.exit()
