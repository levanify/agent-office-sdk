import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { letAgentWork } from './closed/agent.ts'
import { removeCopy } from './closed/fresh-copy.ts'
import { prepare, prompt } from './closed/prepare.ts'
import { must } from './closed/programs.ts'
import { readChange } from './gate/change.ts'
import { inWords } from './gate/findings.ts'
import { judge } from './gate/judge.ts'
import { readReport } from './reports/form.ts'

const {
  positionals: [path],
  values,
} = parseArgs({
  allowPositionals: true,
  options: {
    agent: { type: 'string' },
    minutes: { type: 'string', default: '60' },
    pass: { type: 'string', multiple: true, default: [] },
    workers: { type: 'string', default: '3' },
  },
})
if (path === undefined) {
  process.stderr.write(
    'Say which report: pnpm repair <report.json> [--agent "claude -p ..."] [--minutes 60] [--pass NAME_OF_A_SETTING]\n',
  )
  process.exit(2)
}
const repository = fileURLToPath(new URL('../../../', import.meta.url)),
  report = readReport(await readFile(path, 'utf8')),
  folder = dirname(path),
  commit = (await must('git', ['rev-parse', 'HEAD'], { in: repository })).trim()
const place = await prepare({
  repository,
  commit,
  report,
  ...(report.sender !== 'product' && report.file !== null ? { file: join(folder, report.file.path) } : {}),
})
if (values.agent === undefined) {
  process.stdout.write(
    `The copy is ready. Start an agent in it, with these words:\n  cd ${place.folder}\n  ${prompt}\nThen judge what it did:\n  pnpm gate --base ${commit} --report ${path} --change ${place.folder}\n`,
  )
  process.exit()
}
const { ran, answer } = await letAgentWork(place, {
    command: values.agent,
    minutes: Number(values.minutes),
    pass: values.pass,
  }),
  { patch } = await readChange({ repository, base: commit, change: place.folder })
await removeCopy(place)
await mkdir(folder, { recursive: true })
for (const [name, text] of Object.entries({
  'base.txt': commit,
  'change.patch': patch,
  'answer.md': answer,
  'agent.log': ran.out,
}))
  await writeFile(join(folder, name), text)
const verdict = await judge({
  repository,
  base: commit,
  change: join(folder, 'change.patch'),
  report,
  workers: Number(values.workers),
  tell: (line) => process.stderr.write(`  ${line}\n`),
})
await writeFile(join(folder, 'verdict.json'), `${JSON.stringify(verdict, undefined, 2)}\n`)
process.stdout.write(
  `${answer.trim()}\n\n${inWords(verdict)}${verdict.answer === 'nothing changed' ? '' : `The change: ${join(folder, 'change.patch')}\nA second look: pnpm second-look ${path} --agent "..."\n`}`,
)
process.exitCode = ['accepted', 'nothing changed'].includes(verdict.answer) ? 0 : 3
