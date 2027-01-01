import { readFile, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { parseArgs } from 'node:util'
import { ownDatabase } from './closed/own-database.ts'
import { prompt } from './closed/prepare.ts'
import { lookAgain, ofAPerson, openForALook, readPatch, type Look } from './gate/second-look.ts'
import { readReport } from './reports/form.ts'

const {
  positionals: [path],
  values,
} = parseArgs({
  allowPositionals: true,
  options: {
    agent: { type: 'string' },
    found: { type: 'string' },
    why: { type: 'string' },
    minutes: { type: 'string', default: '60' },
    pass: { type: 'string', multiple: true, default: [] },
    workers: { type: 'string', default: '3' },
  },
})
const stop = (words: string): never => {
  process.stderr.write(`${words}\n`)
  process.exit(2)
}
if (path === undefined)
  stop(
    'pnpm second-look <report.json> --agent "claude -p ..." lets another agent try to prove a repair wrong.\npnpm second-look <report.json> opens a copy for a person.\npnpm second-look <report.json> --found nothing|"a fault" --why "..." writes down what a person found',
  )
else {
  const folder = dirname(path),
    asked = {
      repository: fileURLToPath(new URL('../../../', import.meta.url)),
      base: (await readFile(join(folder, 'base.txt'), 'utf8')).trim(),
      patch: await readPatch(folder),
      report: readReport(await readFile(path, 'utf8')),
    }
  if (asked.patch === '') stop('This repair changed nothing, so there is nothing to look at')
  const finish = async (look: Look): Promise<void> => {
    await writeFile(join(folder, 'second-look.json'), `${JSON.stringify(look, undefined, 2)}\n`)
    process.stdout.write(
      `${[...look.cases, look.why].filter((line) => line !== '').join('\n')}\n\nsecond look by ${look.by}: ${look.found}\n`,
    )
    process.exitCode = look.found === 'nothing' ? 0 : look.found === 'a fault that a case shows' ? 1 : 3
  }
  if (values.found !== undefined || values.why !== undefined)
    await finish(
      ofAPerson(values.found, values.why) ??
        stop('Say --found nothing or --found "a fault", and --why with what you tried'),
    )
  else if (values.agent === undefined) {
    const { place } = await openForALook(asked)
    process.stdout.write(
      `The repaired code is in ${place.folder}\nFor an agent that you start there by hand: ${prompt}`,
    )
  } else {
    const database = await ownDatabase()
    try {
      await finish(
        await lookAgain(asked, {
          command: values.agent,
          minutes: Number(values.minutes),
          pass: values.pass,
          workers: Number(values.workers),
          allowed: database === undefined ? {} : { database },
        }),
      )
    } finally {
      await database?.stop()
    }
  }
}
