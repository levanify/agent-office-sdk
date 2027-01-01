import { copyFile, mkdir, writeFile } from 'node:fs/promises'
import { basename, join } from 'node:path'
import { createInterface } from 'node:readline/promises'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { keepsFolder } from './gate/before.ts'
import { idFrom, readReport, seriousKinds, today } from './reports/form.ts'

const help = `pnpm report asks the questions one by one. Or give the answers:
  --did "..." --expected "..." --happened "..."   in your own words
  --crashed                                       it stopped with an error
  --serious "${seriousKinds.join('" | "')}"
  --file book.xlsx --may-be-shared                a copy of it goes to the agent
  --outside --looked-at                           it came from a customer, and you have read it
`
const { values } = parseArgs({
  options: {
    did: { type: 'string' },
    expected: { type: 'string' },
    happened: { type: 'string' },
    crashed: { type: 'boolean', default: false },
    serious: { type: 'string' },
    file: { type: 'string' },
    'may-be-shared': { type: 'boolean', default: false },
    outside: { type: 'boolean', default: false },
    'looked-at': { type: 'boolean', default: false },
    help: { type: 'boolean', default: false },
  },
})
const stop = (words: string): never => {
  process.stderr.write(`${words}\n`)
  process.exit(2)
}
if (values.help) {
  process.stdout.write(help)
  process.exit()
}
if (values.file !== undefined && !values['may-be-shared'])
  stop('An agent will see the whole file. Add --may-be-shared if that is fine, or leave the file out and describe it')

const told = { did: values.did ?? '', expected: values.expected ?? '', happened: values.happened ?? '' }
if (Object.values(told).includes('')) {
  if (!process.stdin.isTTY) stop(help)
  const ask = createInterface({ input: process.stdin, output: process.stdout })
  for (const [part, question] of [
    ['did', 'What did you do? '],
    ['expected', 'What did you expect? '],
    ['happened', 'What happened? '],
  ] as const)
    while (told[part] === '') told[part] = (await ask.question(question)).trim()
  ask.close()
}
const id = idFrom(today(), told.happened),
  folder = join(keepsFolder(fileURLToPath(new URL('../../../', import.meta.url))), 'reports', id)
const report = readReport(
  JSON.stringify({
    id,
    sender: 'person',
    ...told,
    crashed: values.crashed,
    serious: values.serious ?? null,
    file: values.file === undefined ? null : { path: basename(values.file), mayBeShared: true },
    fromOutside: values.outside,
    lookedAt: !values.outside || values['looked-at'],
  }),
)
await mkdir(folder, { recursive: true })
if (values.file !== undefined) await copyFile(values.file, join(folder, basename(values.file)))
await writeFile(join(folder, 'report.json'), `${JSON.stringify(report, undefined, 2)}\n`, { flag: 'wx' })
process.stdout.write(`${join(folder, 'report.json')}\n`)
