import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { ownDatabase } from './closed/own-database.ts'
import { firstRuns } from './gate/first-failure.ts'
import { titlesIn } from './release/all-tests.ts'
import { linesIn, unitsIn } from './release/plan.ts'
import { numbersOf } from './release/standing.ts'

const repository = fileURLToPath(new URL('../../../', import.meta.url)),
  { values, positionals } = parseArgs({
    allowPositionals: true,
    options: {
      base: { type: 'string', default: 'HEAD' },
      change: { type: 'string', default: repository },
      unit: { type: 'string' },
      workers: { type: 'string', default: '2' },
      help: { type: 'boolean', default: false },
    },
  })
const say = (line: string): void => {
  process.stdout.write(`${line}\n`)
}
if (values.help) {
  say(
    'pnpm fails-first [case files] [--base HEAD] [--change <folder, patch or commit>] [--unit 2.3]\nPuts new cases on the code as it was, and says of each whether it fails as it should. --unit also wants a case for every line of that unit, and looks at the units that it needs',
  )
  process.exit()
}

async function aboutUnit(name: string, shown: ReadonlySet<string>): Promise<readonly string[]> {
  const text = (path: string): Promise<string> => readFile(join(repository, 'docs', path), 'utf8'),
    lines = linesIn(await text('capabilities.md')),
    unit = unitsIn(await text('build-units.md')).find((one) => one.name === name)
  if (unit === undefined) return [`There is no unit ${name} in docs/build-units.md`]
  const named = new Set((await titlesIn(repository)).flatMap(({ title }) => numbersOf(title)))
  return [
    ...lines
      .filter((line) => line.unit === name && !shown.has(line.id))
      .map((line) => `${line.id} has no new case that fails: ${line.does}`),
    ...lines
      .filter((line) => unit.needs.includes(line.unit) && !named.has(line.id))
      .map((line) => `Unit ${name} needs ${line.unit}, and no test names its line ${line.id}: ${line.does}`),
  ]
}
const database = await ownDatabase()
try {
  const { cases, control } = await firstRuns({
    repository,
    base: values.base,
    change: values.change,
    workers: Number(values.workers),
    allowed: database === undefined ? {} : { database },
    ...(positionals.length === 0 ? {} : { only: positionals }),
  })
  if (typeof control !== 'string') {
    say(
      `Not decided. The cases that were there already do not pass on ${values.base}, so the surroundings are broken:\n  ${control.broken}`,
    )
    process.exitCode = 2
  } else {
    for (const { name, first, why } of cases) say(`${first.padEnd(20)} ${name}\n                     ${why}`)
    const shown = cases.filter(({ first }) => first === 'fails as it should' || first === 'not built yet'),
      problems =
        values.unit === undefined
          ? []
          : await aboutUnit(values.unit, new Set(shown.flatMap(({ name }) => name.match(/\b[A-Z]\d{2}\b/g) ?? [])))
    for (const problem of problems) say(`NO  ${problem}`)
    say(
      `\n${shown.length} of ${cases.length} new cases fail on ${values.base} for a good reason${control === 'sound' ? '' : '. No older case stands beside them, so nothing shows that the surroundings are sound'}`,
    )
    process.exitCode = cases.length > 0 && shown.length === cases.length && problems.length === 0 ? 0 : 1
  }
} finally {
  await database?.stop()
}
