import { readFile } from 'node:fs/promises'
import { CannotStart, startServer } from '@office/server'
import { report, run, tell } from './run.ts'
import { readSettings } from './settings.ts'

const textOf = (path: string | URL): Promise<string> => readFile(path, 'utf8')
const isMissing = (error: unknown): boolean => typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT'
const licenceKey = (): Promise<string | undefined> => textOf(new URL('./licence-key.pem', import.meta.url)).catch((error: unknown) => { if (isMissing(error)) return undefined; throw error })

await startServer({ ...await readSettings(process.env, textOf, await licenceKey()), report, tell }).then(run).catch((error: unknown) => {
  if (error instanceof CannotStart) process.stderr.write(`The server did not start. ${error.message}\n`)
  else report(error)
  process.exitCode = 1
})
