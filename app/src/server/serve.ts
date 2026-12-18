import { readFile } from 'node:fs/promises'
import { CannotStart, startServer } from '@office/server'
import { builtApp, isMissing, report, run, tell } from './run.ts'
import { readSettings } from './settings.ts'

const textOf = (path: string | URL): Promise<string> => readFile(path, 'utf8')
const licenceKey = (): Promise<string | undefined> => textOf(new URL('./licence-key.pem', import.meta.url)).catch((error: unknown) => { if (isMissing(error)) return undefined; throw error })

async function serve(): Promise<void> {
  const settings = await readSettings(process.env, textOf, await licenceKey()), appFolder = await builtApp()
  run(await startServer({ ...settings, ...(appFolder === undefined ? {} : { appFolder }), report, tell }))
}
await serve().catch((error: unknown) => {
  if (error instanceof CannotStart) process.stderr.write(`The server did not start. ${error.message}\n`)
  else report(error)
  process.exitCode = 1
})
