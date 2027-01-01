import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { inWords } from './gate/findings.ts'
import { judge } from './gate/judge.ts'
import { readReport } from './reports/form.ts'

const { values } = parseArgs({
  options: {
    base: { type: 'string', default: 'HEAD' },
    change: { type: 'string' },
    report: { type: 'string' },
    rule: { type: 'string' },
    models: { type: 'string' },
    related: { type: 'boolean', default: false },
    'no-database': { type: 'boolean', default: false },
    workers: { type: 'string', default: '3' },
  },
})
const { base, change, rule, models } = values
if (change === undefined) {
  process.stderr.write(
    'Say what to judge: pnpm gate --change <folder, patch or commit> [--base HEAD] [--report report.json] [--rule second.patch] [--models test-files] [--related] [--no-database] [--workers 3]\n',
  )
  process.exit(2)
}
const report = values.report === undefined ? undefined : readReport(await readFile(values.report, 'utf8'))
const verdict = await judge({
  repository: fileURLToPath(new URL('../../../', import.meta.url)),
  base,
  change,
  whole: !values.related,
  database: !values['no-database'],
  workers: Number(values.workers),
  tell: (line) => process.stderr.write(`  ${line}\n`),
  ...(report === undefined ? {} : { report }),
  ...(rule === undefined ? {} : { rule }),
  ...(models === undefined ? {} : { models }),
})
process.stdout.write(inWords(verdict))
process.exitCode = { accepted: 0, 'nothing changed': 0, refused: 1, 'needs a person': 3, 'good so far': 4 }[
  verdict.answer
]
