import { readFile } from 'node:fs/promises'
import { CannotStart, startLocally } from '@office/server'
import { builtApp, report, run, tell, whyNotStarted } from './run.ts'
import { trialIn } from './trial.ts'

async function start(): Promise<void> {
  const appFolder = await builtApp()
  if (appFolder === undefined) throw new CannotStart('The app is not built yet. Run bun --bun run --filter @office/app build, then start again')
  const trial = process.env['OFFICE_TRIAL_FILE'], plans = trial === undefined ? undefined : trialIn(await readFile(trial, 'utf8').catch((error: unknown) => { throw new CannotStart('The file that OFFICE_TRIAL_FILE names cannot be read', { cause: error }) }), tell)
  run(await startLocally({ port: Number(process.env['PORT'] ?? 4100), appFolder, report, ...(plans === undefined ? {} : { plans }) }))
}
await start().catch((error: unknown) => { report(whyNotStarted(error)); process.exitCode = 1 })
