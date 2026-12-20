import { spawnSync } from 'node:child_process'
import { existsSync } from 'node:fs'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('../../../', import.meta.url)), test = 'packages/checks/factory/runtime/tests.ts'
const steps = [
  ['Every formula of the real models comes to the number that Excel saved', 'packages/checks/run/models.mjs'],
  ['After each change at random to a real model, the numbers are those of a full calculation', 'packages/checks/run/long.mjs', 'model-changes', '--seed', '1', '--chains', '12'],
  ['Every function, beside LibreOffice and by rule', 'packages/checks/run/functions.mjs'],
  ['Opening and saving a real workbook loses nothing', 'packages/checks/run/round-trip.mjs'],
  ['What we write has no fault that Office would repair', test, 'packages/checks/src/decks', 'packages/checks/src/documents', 'packages/checks/src/charts', 'packages/sheet/src/file'],
]
if (!existsSync(`${root}test-files`)) throw new Error('This needs the models in test-files, which are never in the repository. See docs/research/test-files.md')
const failed = []
for (const [what, ...args] of steps) {
  process.stdout.write(`\n== ${what}\n`)
  if (spawnSync(process.execPath, args, { cwd: root, stdio: 'inherit' }).status !== 0) failed.push(what)
}
process.stdout.write(failed.length === 0 ? '\nAll checks against real files passed\n' : `\nFAILED: ${failed.join('; ')}\n`)
process.exitCode = failed.length === 0 ? 0 : 1
