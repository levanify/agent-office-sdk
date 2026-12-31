import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { compare, inWords } from '../src/contracts/compare.ts'
import { execFileSync } from 'node:child_process'
import { Schema } from 'effect'
import { Announced, atRelease, lackingIn, takenOff } from '@office/server'
import { contractNow, namesNow } from '../src/contracts/contract-now.ts'
import { exampleProblems } from '../src/contracts/old-examples.ts'
import { historiesNow, historyProblems, Histories } from '../src/contracts/histories.ts'
import { roomToGrow } from '../src/contracts/room-to-grow.ts'
import { Saved } from '../src/contracts/saved-contract.ts'

const date = '2026-12-19'
const folder = new URL('../contract/', import.meta.url),
  file = new URL(date + '.json', folder),
  history = new URL(date + '-histories.json', folder)
const now = await contractNow(),
  cramped = roomToGrow(now),
  list = new URL('../../server/src/contract/announced.json', import.meta.url),
  inGit = 'packages/server/src/contract/announced.json'
const stored = Schema.decodeUnknownSync(Saved),
  storedHistories = Schema.decodeUnknownSync(Histories),
  asAnnounced = Schema.decodeUnknownSync(Announced),
  read = (text) => asAnnounced(JSON.parse(text)),
  announced = read(readFileSync(list, 'utf8')),
  names = namesNow(now)
const release = (on) => {
  writeFileSync(list, `${JSON.stringify(atRelease(announced, names, on), undefined, 1)}\n`)
  console.log(`contract: the list of what is announced is ready for the release of ${on}`)
}
const committed = () => {
  try {
    return read(
      execFileSync('git', ['show', `HEAD:${inGit}`], {
        cwd: new URL('../../../', import.meta.url),
        encoding: 'utf8',
        stdio: ['ignore', 'pipe', 'ignore'],
      }),
    )
  } catch {
    return { announced: {}, able: {} }
  }
}
const gone = [
  ...takenOff(committed(), announced).map(
    (name) => `"${name}" was announced, and is taken off the list or has another day`,
  ),
  ...lackingIn(Object.keys(announced.announced), names).map(
    (name) => `"${name}" was announced, and this version cannot do it`,
  ),
]
for (const line of gone) console.log(`  BREAKS: ${line}. What was announced stays`)
if (gone.length > 0) {
  console.log(`contract: ${gone.length} promises would be broken`)
  process.exit(1)
}
const releasing = process.argv.includes('--release')
  ? (process.argv[process.argv.indexOf('--release') + 1] ?? '')
  : undefined
if (releasing !== undefined && (!/^\d{4}-\d{2}-\d{2}$/.test(releasing) || !existsSync(file))) {
  console.log('contract: say the day, as in --release 2027-01-15, and publish the first version before that')
  process.exit(1)
}
for (const problem of cramped) console.log(`  leaves no room to grow: ${problem}`)
if (process.argv.includes('--publish')) {
  if (existsSync(file)) {
    console.log('contract: this version is published already, and never changes again')
    process.exit(1)
  }
  if (cramped.length > 0) {
    console.log('contract: not published. These cost nothing now, and cannot be repaired later')
    process.exit(1)
  }
  mkdirSync(folder, { recursive: true })
  writeFileSync(file, `${JSON.stringify(now, undefined, 1)}\n`)
  writeFileSync(history, `${JSON.stringify(historiesNow())}\n`)
  release(date)
  console.log('contract: the first version is saved')
} else if (!existsSync(file)) {
  console.log(
    `contract: nothing is published yet, so nothing can break. ${Object.keys(now.actions).length} actions and ${Object.values(now.edits).flat().length} edits leave ${cramped.length === 0 ? 'room to grow' : `${cramped.length} places without room to grow`}. Publish with --publish`,
  )
  if (cramped.length > 0) process.exitCode = 1
} else {
  const was = stored(JSON.parse(readFileSync(file, 'utf8'))),
    changes = compare(was, now),
    broken = [
      ...changes.filter((c) => c.level === 'breaks').map(inWords),
      ...exampleProblems(was),
      ...historyProblems(storedHistories(JSON.parse(readFileSync(history, 'utf8'))), date),
    ]
  for (const line of [...broken, ...changes.filter((c) => c.level !== 'breaks').map(inWords)]) console.log(`  ${line}`)
  console.log(
    `contract: ${Object.keys(was.actions).length} actions, ${Object.values(was.edits).flat().length} edits, ${Object.values(was.recorded).flatMap(Object.keys).length} kinds of recorded step. ${broken.length} changes would break somebody, and ${changes.length - changes.filter((c) => c.level === 'breaks').length} need a person`,
  )
  if (broken.length > 0 || cramped.length > 0) process.exitCode = 1
  else if (releasing !== undefined) release(releasing)
}
process.exit()
