import { CannotStart, startLocally } from '@office/server'
import { builtApp, report, run, whyNotStarted } from './run.ts'

async function start(): Promise<void> {
  const appFolder = await builtApp()
  if (appFolder === undefined) throw new CannotStart('The app is not built yet. Run pnpm --filter @office/app build, then start again')
  run(await startLocally({ port: Number(process.env['PORT'] ?? 4100), appFolder, report }))
}
await start().catch(whyNotStarted)
