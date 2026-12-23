import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { baseline } from './runtime/inventory.ts'
import { verifyAt } from './expanded/verify.ts'
import { codeNow, ranOn, runAll, titlesIn } from './release/all-tests.ts'
import { officeSaid, ownerSaid } from './release/judged.data.ts'
import { linesIn, linesOf, unitsIn } from './release/plan.ts'
import { readyBeta } from './release/ready-beta.ts'
import { releases } from './release/releases.data.ts'
import { numbersOf, readiness, standingOf, unknownNumbers, type State } from './release/standing.ts'

const { values, positionals } = parseArgs({
  allowPositionals: true,
  options: {
    run: { type: 'boolean', default: false },
    all: { type: 'boolean', default: false },
    workers: { type: 'string', default: '3' },
    parts: { type: 'string' },
    'speed-parts': { type: 'string' },
  },
})
const release = new Map(Object.entries(releases)).get(positionals[0] ?? ''),
  repository = fileURLToPath(new URL('../../../', import.meta.url)),
  say = (line: string): void => {
    process.stdout.write(`${line}\n`)
  }
if (positionals[0] === 'beta')
  process.exit(
    (await readyBeta(
      repository,
      { ...values, speedParts: values['speed-parts'], workers: Number(values.workers) },
      say,
    ))
      ? 0
      : 1,
  )
if (release === undefined) {
  process.stderr.write(
    `bun run ready <beta | ${Object.keys(releases).join(' | ')}> says what is proven for a release, what is not, and why. --run runs every test first, on the committed code. --all shows the proven lines too\n`,
  )
  process.exit(2)
}
const expected = await baseline(repository)
if (values.run) {
  const ran = await runAll(repository, Number(values.workers), expected)
  if (ran !== 'done') {
    process.stderr.write(
      `The results do not count: ${{ 'not committed': 'some changes are not committed', 'changed meanwhile': 'the code changed while the tests ran', 'no result': 'the test runner stopped without a result' }[ran]}\n`,
    )
    process.exit(2)
  }
}
const text = (path: string): Promise<string> => readFile(join(repository, path), 'utf8'),
  all = linesIn(await text('docs/capabilities.md')),
  units = unitsIn(await text('docs/build-units.md')),
  { title, upTo } = release,
  lines = linesOf({ lines: all, units, upTo })
const gaps = [...(await text('docs/known-gaps.md')).matchAll(/^\| (K\d{2}) \|/gm)].map(([, id = '']) => id),
  titles = await titlesIn(repository),
  code = await codeNow(repository),
  ran = await ranOn(repository, code, expected)
const speed = await ranOn(repository, code, await baseline(repository, 'speed'), 'speed')
const measured = speed !== undefined && speed.length > 0 && speed.every((one) => one.state === 'passed')
const unknown = unknownNumbers(new Set([...all.map((line) => line.id), ...gaps]), titles),
  evidence = {
    named: new Set(titles.flatMap((one) => numbersOf(one.title))),
    ran: ran === undefined ? undefined : [...ran, ...(speed ?? [])],
    officeSaid,
    ownerSaid,
    units,
  },
  standings = lines.map((line) => standingOf(line, evidence))
say(
  `${title}: ${lines.length} lines, up to unit ${upTo}, on ${code.commit.slice(0, 7)}${code.isClean ? '' : ' with changes that are not committed'}`,
)
for (const state of [
  'open',
  'waits for real Office',
  'waits for the owner',
  'proven',
] as const satisfies readonly State[]) {
  const here = standings.filter((one) => one.state === state)
  say(`\n${state}: ${here.length}`)
  if (state !== 'proven' || values.all)
    for (const { line, why } of here) say(`  ${line.id}  ${line.unit.padEnd(10)} ${line.does}. ${why}`)
}
if (unknown.length > 0) say(`\nTests name numbers that no page lists:\n  ${unknown.join('\n  ')}`)
const needed = {
  office: lines.filter((line) => line.judge === 'Office' && !officeSaid.some((said) => said.line === line.id)).length,
  owner: units
    .filter(
      (unit) =>
        unit.needsOwner &&
        lines.some((line) => line.unit === unit.name) &&
        !ownerSaid.some((said) => said.unit === unit.name),
    )
    .map((unit) => unit.name),
}
say(
  `\nWhatever the tests say, ${needed.office} lines need real Office, and the owner has to look at ${needed.owner.length === 0 ? 'nothing' : `units ${needed.owner.join(', ')}`}`,
)
const expanded = await verifyAt(repository, ran)
say('Expanded capabilities on hold ' + String(expanded.open.length) + ' of ' + String(expanded.ledger.length))
if (values.all) for (const one of expanded.ledger) say(one.id + ' ' + one.release + ' ' + one.missing.join(', '))
for (const problem of expanded.errors) say(problem)
const legacy = readiness(standings, unknown)
if (positionals[0] === 'customers') {
  const { version, blocked, preview, previewOpen, leftOut } = expanded.firstRelease
  say(
    'Performance cases passed ' +
      String(speed?.filter((t) => t.state === 'passed').length ?? 0) +
      ' of ' +
      String(speed?.length ?? 0) +
      (measured ? '' : ' (hold, run bun run speed on this clean revision)'),
  )
  say('V1 originals proven ' + standings.filter((s) => s.state === 'proven').length + ' of ' + standings.length)
  say('Version 1 rows ' + version.length + ', on hold ' + blocked.length)
  say('Preview rows ' + preview.length + ', with open evidence ' + previewOpen.length + '. They do not hold version 1')
  for (const why of new Set(leftOut.map((one) => one.why))) {
    const ids = leftOut.filter((one) => one.why === why).map(({ id }) => id)
    say('Left out of version 1: ' + ids.join(', ') + '. ' + why)
  }
}
const answer =
  (positionals[0] !== 'customers' || measured) &&
  (positionals[0] === 'customers' ? expanded.firstRelease : expanded).ready &&
  code.isClean &&
  ran !== undefined &&
  ran.length > 0 &&
  ran.every((one) => one.state === 'passed')
    ? legacy
    : 'not ready'
say(`\nrelease: ${answer}`)
process.exitCode = { ready: 0, 'not ready': 1, 'waits for a person': 3 }[answer]
