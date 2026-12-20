import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { readRun, verifyAt } from './expanded/verify.ts'

const repository = fileURLToPath(new URL('../../../', import.meta.url)), output = process.argv[2]
const ran = output === undefined ? undefined : readRun(repository, await readFile(output, 'utf8'))
const result = await verifyAt(repository, ran), folder = join(repository, '.local/factory')
await mkdir(folder, { recursive: true })
await writeFile(join(folder, 'expanded.json'), JSON.stringify(result, undefined, 2))
for (const error of result.errors) process.stderr.write(error + '\n')
process.stdout.write('Expanded scope ' + String(result.ledger.length) + ' registered, ' + String(result.open.length) + ' on hold, ' + String(result.errors.length) + ' errors\n')
if (result.errors.length > 0) process.exitCode = 1
