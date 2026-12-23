import { execFileSync } from 'node:child_process'
import { writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { realDesk, runs } from './native/desk.ts'
import { sha } from './native/digest.ts'
import { beforeOffice, byOffice, same } from './native/judge.ts'
import type { Program } from "./native/programs.data.ts"
import { pagesOf } from './native/pdf-words.ts'
import { type Proven, receiptsFor, writeReceipts } from './native/receipts.ts'
import { askForAccess, blockedBy, captureAll } from './native/session.ts'
import { specimens } from './native/specimens.ts'
import { type Specimen, Unmade } from './native/specimen.ts'
import { Store } from './native/store.ts'

const root = fileURLToPath(new URL('../../../', import.meta.url)),
  help = `bun packages/checks/factory/native.ts <what> [--program Word] [--only words-in-a-name] [--seconds 90] [--same-names]
  prepare   makes every specimen and compares it with what was written beforehand, without Office
  access    lets a person at the Mac give each program access, then tries a second file
  run       has Office open, read, save and print every specimen that it has not done yet, then compares
  compare   compares what Office saved earlier
  receipts  writes a receipt for each line whose comparisons all match, on a clean commit`
const { positionals, values } = parseArgs({
  allowPositionals: true,
  options: {
    program: { type: 'string' },
    only: { type: 'string' },
    seconds: { type: 'string', default: '90' },
    'same-names': { type: 'boolean', default: false },
  },
})
const say = (line: string): void => void process.stdout.write(line + '\n'),
  store = new Store(join(root, '.local/office'), values['same-names'] ? 'same three names' : 'own names'),
  limits = { each: Number(values.seconds) * 1000, patience: 8_000 }
const chosen = (['Word', 'PowerPoint', 'Excel'] as const).filter((one) => values.program === undefined || values.program === one)
const wanted = specimens.filter(({ program, name }) => chosen.includes(program) && name.includes(values.only ?? ''))
const git = (...args: readonly string[]): string => execFileSync('git', args, { cwd: root, encoding: 'utf8' }).trim()

function prepare(): number {
  let wrong = 0
  for (const one of wanted) {
    try {
      const rows = beforeOffice(one, one.make()),
        bad = one.broken === true ? [] : rows.filter((row) => !same(row))
      wrong += bad.length
      say((bad.length === 0 ? 'ready   ' : 'DIFFERS ') + one.program + '/' + one.name + ', ' + rows.length + ' facts')
      for (const row of bad) say('    ' + row.line + ' ' + row.at + ': expected ' + JSON.stringify(row.expected) + ', found ' + JSON.stringify(row.actual))
    } catch (error) {
      if (!(error instanceof Unmade)) throw error
      wrong++
      say('NOT MADE ' + one.program + '/' + one.name + ': ' + error.message)
    }
  }
  return wrong
}
function compare(): { readonly wrong: number; readonly proven: readonly Proven[] } {
  const proven: Proven[] = []
  let wrong = 0
  for (const one of wanted) {
    const input = sha(one.make()),
      capture = store.current(one, input)
    if (capture === undefined) {
      say('NOT DONE ' + one.program + '/' + one.name)
      wrong++
      continue
    }
    if (one.broken === true) continue
    if (capture.outcome.kind !== 'saved') {
      say('REFUSED  ' + one.program + '/' + one.name + ': ' + (capture.outcome.kind === 'refused' ? capture.outcome.says : capture.outcome.kind))
      wrong++
      continue
    }
    const rows = byOffice(one, { saved: store.saved(one, capture), live: capture.outcome.live, pages: pagesOf(store.printed(one, capture)) }),
      bad = rows.filter((row) => !same(row))
    proven.push({ capture, rows })
    wrong += bad.length
    say((bad.length === 0 ? 'matches  ' : 'DIFFERS  ') + one.program + '/' + one.name + ', ' + rows.length + ' comparisons')
    for (const row of bad) say('    ' + row.line + ' ' + row.at + ': expected ' + JSON.stringify(row.expected) + ', found ' + JSON.stringify(row.actual))
  }
  return { wrong, proven }
}
async function access(): Promise<number> {
  let missing = 0
  for (const program of chosen) {
    const [first, second] = ['access-first', 'access-second'].map((name): Specimen => ({ name, program, make: firstOf(program), claims: [] }))
    if (first === undefined || second === undefined) continue
    const bytes = first.make(),
      papers = { first: store.papers(first, sha(bytes)), second: store.papers(second, sha(bytes)) }
    store.lay(papers.first, bytes)
    store.lay(papers.second, bytes)
    if (!runs(program)) say(program + ' starts now')
    else {
      const blocked = blockedBy(realDesk, program)
      if (blocked !== undefined) say(blocked.why)
    }
    say('\n' + program + ': press "Select..." if it is there, choose the folder ' + join(root, '.local/office') + ' and press "Grant Access"')
    const got = await askForAccess(realDesk, program, papers, { ...limits, person: 600_000 }, { say })
    if (got !== 'the folder') missing++
    say(program + ': ' + (typeof got === 'string' ? 'access to ' + got : got.kind))
  }
  return missing
}
const firstOf = (program: Program) => (): Uint8Array => {
  const one = specimens.find((its) => its.program === program && its.broken !== true)
  if (one === undefined) throw new Error('There is no specimen for ' + program)
  return one.make()
}
async function run(): Promise<number> {
  const { stopped } = await captureAll(realDesk, store, wanted, limits, { say })
  const { wrong } = compare()
  for (const { program, why } of stopped) say('STOPPED ' + program + ': ' + why + '. Give the same command again to go on')
  return wrong + stopped.length
}
function receipts(): number {
  if (git('status', '--porcelain') !== '') throw new Error('Commit first. A receipt names the exact build')
  const { proven } = compare(),
    files = receiptsFor(git('rev-parse', 'HEAD'), proven)
  writeReceipts(root, files)
  say(files.size / 2 + ' receipts written')
  return 0
}
const [what] = positionals
const wrong = what === 'prepare' ? prepare() : what === 'access' ? await access() : what === 'run' ? await run() : what === 'compare' ? compare().wrong : what === 'receipts' ? receipts() : undefined
if (wrong === undefined) say(help)
if (what === 'run' || what === 'compare') writeFileSync(join(root, '.local/office/last.txt'), new Date().toISOString() + ' ' + wrong + ' differences\n')
process.exitCode = wrong === 0 ? 0 : 1
