import { execFileSync } from 'node:child_process'
import { writeFileSync } from 'node:fs'
import { basename, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { realDesk } from './native/desk.ts'
import { sha } from './native/digest.ts'
import { says } from './native/drive.ts'
import { beforeOffice, byOffice, caught, same } from './native/judge.ts'
import { openFolder } from './native/outside-files.ts'
import { pagesOf } from './native/pdf-words.ts'
import type { Program } from './native/programs.data.ts'
import { type Proven, receiptsFor, writeReceipts } from './native/receipts.ts'
import { askForAccess, blockedBy, captureAll } from './native/session.ts'
import { specimens } from './native/specimens.ts'
import { type Specimen, Unmade, unlocked } from './native/specimen.ts'
import { Store } from './native/store.ts'

const root = fileURLToPath(new URL('../../../', import.meta.url)),
  help = `node packages/checks/factory/native.ts <what> [--program Word] [--only words-in-a-name] [--seconds 90]
  A deliberately damaged file blocks its program until a person answers, so it runs only with --only damaged
  A file with a password is never handed to a program, because nobody gives a password to Office
  prepare   makes every specimen and compares it with what was written beforehand, without Office
  access    lets a person at the Mac give all programs access at once, then repeats without a person
  run       has Office open, read, save and print every specimen that it has not done yet, then compares
  compare   compares what Office saved earlier
  folder    has Office open, print and save every xlsx, docx and pptx file in --from, and writes office.txt there.
            A file with macros, connections or links to other files is not opened
  receipts  writes a receipt for each line whose comparisons all match, on a clean commit`
const { positionals, values } = parseArgs({
  allowPositionals: true,
  options: {
    program: { type: 'string' },
    only: { type: 'string' },
    from: { type: 'string' },
    seconds: { type: 'string', default: '90' },
  },
})
const say = (line: string): void => void process.stdout.write(line + '\n'),
  store = new Store(join(root, '.local/office')),
  limits = { each: Number(values.seconds) * 1000, patience: 8_000 }
const chosen = (['Word', 'PowerPoint', 'Excel'] as const).filter(
  (one) => values.program === undefined || values.program === one,
)
const opened = specimens.filter(({ password }) => password === undefined),
  wanted = opened.filter(
    ({ program, name, trap }) =>
      chosen.includes(program) && (values.only === undefined ? trap !== 'damaged file' : name.includes(values.only)),
  )
const git = (...args: readonly string[]): string => execFileSync('git', args, { cwd: root, encoding: 'utf8' }).trim()

async function prepare(): Promise<number> {
  let wrong = 0
  for (const one of wanted) {
    try {
      const rows = beforeOffice(one, await unlocked(one, one.make())),
        bad = one.trap !== undefined ? [] : rows.filter((row) => !same(row))
      wrong += bad.length
      say((bad.length === 0 ? 'ready   ' : 'DIFFERS ') + one.program + '/' + one.name + ', ' + rows.length + ' facts')
      for (const row of bad)
        say(
          '    ' +
            row.line +
            ' ' +
            row.at +
            ': expected ' +
            JSON.stringify(row.expected) +
            ', found ' +
            JSON.stringify(row.actual),
        )
    } catch (error) {
      if (!(error instanceof Unmade)) throw error
      wrong++
      say('NOT MADE ' + one.program + '/' + one.name + ': ' + error.message)
    }
  }
  return wrong
}
async function compare(): Promise<{ readonly wrong: number; readonly proven: readonly Proven[] }> {
  const proven: Proven[] = []
  let wrong = 0
  for (const one of wanted) {
    const input = sha(one.make()),
      capture = one.trap === undefined ? store.current(one, input) : store.found(one, input)
    if (capture === undefined) {
      say('NOT DONE ' + one.program + '/' + one.name)
      wrong++
      continue
    }
    const { outcome } = capture,
      rows =
        outcome.kind === 'saved'
          ? byOffice(one, {
              saved: await unlocked(one, store.saved(one, capture)),
              live: outcome.live,
              pages: pagesOf(store.printed(one, capture)),
            })
          : []
    if (one.trap !== undefined) {
      const seen = caught(one.trap, outcome.kind, rows)
      if (!seen) wrong++
      say((seen ? 'caught   ' : 'MISSED   ') + one.program + '/' + one.name + ', a ' + one.trap + ': ' + outcome.kind)
      continue
    }
    if (outcome.kind !== 'saved') {
      say(
        'REFUSED  ' + one.program + '/' + one.name + ': ' + (outcome.kind === 'refused' ? outcome.says : outcome.kind),
      )
      wrong++
      continue
    }
    const bad = rows.filter((row) => !same(row))
    proven.push({ capture, rows })
    wrong += bad.length
    say(
      (bad.length === 0 ? 'matches  ' : 'DIFFERS  ') +
        one.program +
        '/' +
        one.name +
        ', ' +
        rows.length +
        ' comparisons',
    )
    for (const row of bad)
      say(
        '    ' +
          row.line +
          ' ' +
          row.at +
          ': expected ' +
          JSON.stringify(row.expected) +
          ', found ' +
          JSON.stringify(row.actual),
      )
  }
  return { wrong, proven }
}
async function access(): Promise<number> {
  const answers = await Promise.all(
    chosen.map(async (program) => {
      const blocked = blockedBy(realDesk, program)
      if (blocked !== undefined) say(blocked.why)
      const one = firstOf(program),
        { source, saved, printed } = store.papers(program, one.ending)
      say(program + ' will ask for ' + [source, saved, printed].map((path) => basename(path)).join(', '))
      const got = await store.alone(program, () =>
        askForAccess(realDesk, store, one, { ...limits, person: 1_800_000 }, { say }),
      )
      say(program + ': ' + (typeof got === 'string' ? got : says(program, got)))
      return got
    }),
  )
  return answers.filter((got) => got !== 'ready').length
}
const firstOf = (program: Program): Specimen => {
  const one = (values.only === undefined ? specimens : wanted).find(
    (its) => its.program === program && its.trap === undefined && its.password === undefined,
  )
  if (one === undefined) throw new Error('There is no specimen for ' + program)
  return one
}
async function run(): Promise<number> {
  for (const { program, name } of specimens.filter((one) => chosen.includes(one.program) && !opened.includes(one)))
    say('LEFT OUT ' + program + '/' + name + ': it opens only with a password, and nobody gives one to Office')
  const { stopped } = await captureAll(realDesk, store, wanted, limits, { say })
  const { wrong } = await compare()
  for (const { program, why } of stopped)
    say('STOPPED ' + program + ': ' + why + '. Give the same command again to go on')
  return wrong + stopped.length
}
async function folder(): Promise<number> {
  const { from } = values
  if (from === undefined) throw new Error('Name the folder with --from')
  const { told, stopped } = await openFolder(realDesk, store, from, limits, say),
    bad = told.filter(({ good }) => !good),
    lines = [
      ...told.map(({ name, said }) => name + ': ' + said),
      ...stopped.map(
        ({ program, why }) => 'STOPPED ' + program + ': ' + why + '. Give the same command again to go on',
      ),
      told.length - bad.length + ' of ' + told.length + ' files are good',
    ]
  writeFileSync(join(from, 'office.txt'), lines.join('\n') + '\n')
  for (const line of lines) say(line)
  return bad.length + stopped.length
}
async function receipts(): Promise<number> {
  if (git('status', '--porcelain') !== '') throw new Error('Commit first. A receipt names the exact build')
  if (values.program !== undefined || values.only !== undefined)
    throw new Error('Receipts need every file of a feature. Leave out --program and --only')
  const { proven } = await compare(),
    { files, withheld } = receiptsFor(git('rev-parse', 'HEAD'), opened, proven)
  writeReceipts(root, files)
  for (const why of withheld) say('NO RECEIPT ' + why)
  say(files.size / 2 + ' receipts written')
  return 0
}
const [what] = positionals
const wrong =
  what === 'prepare'
    ? await prepare()
    : what === 'access'
      ? await access()
      : what === 'run'
        ? await run()
        : what === 'compare'
          ? (await compare()).wrong
          : what === 'folder'
            ? await folder()
            : what === 'receipts'
              ? await receipts()
              : undefined
if (wrong === undefined) say(help)
if (what === 'run' || what === 'compare')
  writeFileSync(join(root, '.local/office/last.txt'), new Date().toISOString() + ' ' + wrong + ' differences\n')
process.exitCode = wrong === 0 ? 0 : 1
