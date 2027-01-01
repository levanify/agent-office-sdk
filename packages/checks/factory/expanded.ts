import { mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { readRun, verifyAt } from './expanded/verify.ts'

const repository = fileURLToPath(new URL('../../../', import.meta.url)),
  output = process.argv[2]
const folder = join(repository, '.local/factory'),
  report = join(folder, 'expanded.json')
await mkdir(folder, { recursive: true })
await rm(report, { force: true })
async function inspect() {
  if (output === undefined) return verifyAt(repository)
  try {
    return verifyAt(repository, readRun(repository, await readFile(output, 'utf8')))
  } catch {
    const result = await verifyAt(repository)
    return {
      ...result,
      ready: false,
      errors: [...result.errors, 'Full test report missing, unsuccessful or invalid. See the test runner output.'],
    }
  }
}
const next =
  'Next: `bun run evidence:renew` renews the digests of changed files, and says where you have to judge. What it leaves red is yours: bring a missing test back, or link a new file under its feature in docs/coverage/claims.json with 64 zeros as the digest and run it again.\n'
const result = await inspect().catch((error: unknown) => {
  process.stderr.write((error instanceof Error ? error.message : String(error)) + '\n' + next)
  process.exit(1)
})
await writeFile(report, JSON.stringify(result, undefined, 2))
for (const error of result.errors) process.stderr.write(error + '\n')
for (const [id, why] of result.exempt.firstFailure)
  process.stdout.write('exempt from a first failure, not proven: ' + id + '. ' + why + '\n')
for (const id of result.exempt.sameTests) process.stdout.write('exempt from a changed test, not proven: ' + id + '\n')
for (const { id, path, reason, now } of result.replaced)
  process.stdout.write(
    'replaced by a correction, not proven: ' + id + ' ' + path + '. ' + reason + '. Now ' + now + '\n',
  )
for (const { to, starts } of result.movedOut.products)
  process.stdout.write('moved out to ' + to + ', no longer checked here: ' + starts.join(', ') + '\n')
process.stdout.write(
  String(result.movedOut.measuredBefore.length) +
    ' files changed by the move or after it. Measurements from before are kept, not repeated\n',
)
for (const path of result.exempt.paths) process.stdout.write('exempt from naming a feature, not proven: ' + path + '\n')
for (const place of ['version 1', 'preview', 'left out'])
  for (const { id, why, tests } of result.withoutRow.filter((one) => one.place === place))
    process.stdout.write(
      place +
        ', without a row, not proven: ' +
        id +
        (why === undefined ? '' : '. Not built: ' + why) +
        tests.map(({ file, title }) => '\n  tested by ' + file + ': ' + title).join('') +
        '\n',
    )
process.stdout.write(
  'Expanded scope ' +
    String(result.ledger.length) +
    ' registered, ' +
    String(result.open.length) +
    ' on hold, ' +
    String(result.errors.length) +
    ' errors\n',
)
if (result.errors.length > 0) {
  process.stderr.write(next)
  process.exitCode = 1
}
