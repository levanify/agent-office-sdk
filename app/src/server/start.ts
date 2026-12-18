import { access } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { startLocally } from '@office/server'
import { report, run } from './run.ts'

async function builtApp(): Promise<string> {
  const folder = fileURLToPath(new URL('../../dist/', import.meta.url))
  await access(`${folder}index.html`).catch((error: unknown) => { throw new Error('The app is not built yet. Run pnpm --filter @office/app build, then start again', { cause: error }) })
  return folder
}
run(await startLocally({ port: Number(process.env['PORT'] ?? 4100), appFolder: await builtApp(), report }))
