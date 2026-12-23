import { globSync, readFileSync } from 'node:fs'
import { discover } from './runtime/discovery.ts'
import { baseline } from './runtime/inventory.ts'
import { putTogether } from './runtime/shares.ts'

const [folder] = process.argv.slice(2),
  root = process.cwd()
if (folder === undefined) throw new Error('Name the folder that holds the reports of all shares')
const reports = globSync('**/*.xml', { cwd: folder }).map((file) => readFileSync(`${folder}/${file}`, 'utf8')),
  { files, cases } = putTogether(reports, discover(root, false), await baseline(root))
process.stdout.write(`${reports.length} shares ran all ${files} test files and ${cases} cases\n`)
