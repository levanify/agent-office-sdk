import { Schema } from 'effect'
import { cp, mkdir } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { parseArgs } from 'node:util'
import { freshCopy, removeCopy } from './closed/fresh-copy.ts'
import { must } from './closed/programs.ts'
import { differences, Measured, tableOf } from './pace/compare.ts'

const { values } = parseArgs({
    options: {
      before: { type: 'string', default: 'origin/main' },
      rounds: { type: 'string', default: '5' },
      strict: { type: 'boolean', default: false },
    },
  }),
  root = process.cwd(),
  worker = 'packages/checks/factory/pace/worker.ts',
  products = ['spreadsheet', 'deck', 'document'],
  rounds = Number(values.rounds)
if (!Number.isInteger(rounds) || rounds < 3 || rounds > 20) throw new Error('Choose 3 to 20 rounds')
const measured = async (folder: string): Promise<Measured> => {
  const all: Measured = {}
  for (const product of products)
    Object.assign(
      all,
      Schema.decodeUnknownSync(Measured)(
        JSON.parse(await must(process.execPath, ['--no-env-file', '--no-install', worker, product], { in: folder })),
      ),
    )
  return all
}
const commit = (await must('git', ['rev-parse', '--verify', `${values.before}^{commit}`], { in: root })).trim(),
  copy = await freshCopy({ repository: root, commit })
try {
  await mkdir(dirname(join(copy.folder, worker)), { recursive: true })
  await cp(join(root, worker), join(copy.folder, worker))
  const before: Measured[] = [],
    after: Measured[] = []
  const measure = async (): Promise<void> => {
    for (let round = 0; round < rounds; round++) {
      const isOldFirst = round % 2 === 0
      if (isOldFirst) before.push(await measured(copy.folder))
      after.push(await measured(root))
      if (!isOldFirst) before.push(await measured(copy.folder))
    }
  }
  const slowerSoFar = (): number => differences(before, after).filter((row) => row.isSlower).length
  await measure()
  for (let again = 0; again < 2 && slowerSoFar() > 0; again++) await measure()
  const rows = differences(before, after),
    slower = rows.filter((row) => row.isSlower)
  process.stdout.write(`Compared with ${commit.slice(0, 9)}, ${after.length} rounds each\n\n${tableOf(rows)}\n\n`)
  process.stdout.write(
    slower.length === 0 ? 'Nothing became slower or larger\n' : `${slower.length} became slower or larger\n`,
  )
  if (values.strict && slower.length > 0) process.exitCode = 1
} finally {
  await removeCopy(copy)
}
