import { codeNow, ranOn, runAll } from './release/all-tests.ts'
import { discover } from './runtime/discovery.ts'
import { execute } from './runtime/execute.ts'
import { baseline } from './runtime/inventory.ts'

const root = process.cwd()
const code = await codeNow(root)
if (!code.isClean) {
  process.stdout.write('Working copy. Timing results will not count for release.\n')
  if ((await execute(root, discover(root, true), 1, true)).failed) process.exitCode = 1
} else {
  const required = await baseline(root, 'speed')
  const run = await runAll(root, 1, required, 'speed', true)
  const after = await codeNow(root)
  if (run !== 'done' || after.commit !== code.commit)
    throw Error('A complete speed run on one clean commit is required. ' + run)
  const results = await ranOn(root, after, required, 'speed')
  if (results === undefined || results.length === 0 || results.some((one) => one.state !== 'passed'))
    process.exitCode = 1
}
