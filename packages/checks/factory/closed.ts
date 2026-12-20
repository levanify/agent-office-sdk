import { realpath } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { placesFolder } from './closed/fresh-copy.ts'
import { runClosed } from './closed/run-closed.ts'

const folder = await realpath(process.cwd()), command = process.argv.slice(2)
if (dirname(folder) !== await placesFolder() || command.length === 0) {
  process.stderr.write('Run this inside a copy that bun run repair or bun run drill made, with the command to run: bun closed.ts bun packages/checks/run/types.mjs\n')
  process.exit(2)
}
const { code, tookTooLong } = await runClosed({ folder, libraries: await realpath(join(folder, 'node_modules/.bun')) }, command, { shows: true, minutes: 15 })
if (tookTooLong) process.stdout.write('It took too long and was stopped\n')
process.exitCode = code
