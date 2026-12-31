import { existsSync, globSync, readFileSync, writeFileSync } from 'node:fs'
import { parseArgs } from 'node:util'
import { discover } from './runtime/discovery.ts'
import { baseline, verifiedIn } from './runtime/inventory.ts'
import { needsMore, runnable } from './runtime/needs-more.ts'
import { putTogether, secondsIn } from './runtime/shares.ts'

const { values, positionals } = parseArgs({
    options: { on: { type: 'string' }, 'keep-seconds': { type: 'boolean' } },
    allowPositionals: true,
  }),
  [folder] = positionals,
  root = process.cwd()
if (folder === undefined) throw new Error('Name the folder that holds the reports of all shares')
const all = discover(root, false),
  here = runnable(all, values.on, existsSync(`${root}/reference`)),
  reports = globSync('**/*.xml', { cwd: folder }).map((file) => readFileSync(`${folder}/${file}`, 'utf8')),
  { files, cases } = putTogether(reports, here, verifiedIn(await baseline(root), here))
process.stdout.write(`${reports.length} shares ran ${files} of ${all.length} test files and ${cases} cases\n`)
for (const file of all.filter((one) => !here.includes(one)))
  process.stdout.write(`::warning file=${file}::Did not run here, because it needs ${needsMore[file]}\n`)
if (values['keep-seconds'] === true)
  writeFileSync(
    `${root}/packages/checks/factory/runtime/seconds.json`,
    `${JSON.stringify(secondsIn(reports), undefined, 2)}\n`,
  )
