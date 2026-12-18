import { readdir } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { CannotStart, type Started } from '@office/server'

export const tell = (line: string): void => { process.stdout.write(`${line}\n`) }
export const report = (error: unknown): void => { process.stderr.write(`${error instanceof Error ? error.stack ?? error.message : String(error)}\n`) }
export const isMissing = (error: unknown): boolean => typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT'
export async function builtApp(): Promise<string | undefined> {
  const folder = fileURLToPath(new URL('../../dist/', import.meta.url)), there: readonly string[] = await readdir(folder).catch((error: unknown) => { if (isMissing(error)) return []; throw error })
  return there.includes('index.html') ? folder : undefined
}

export function whyNotStarted(error: unknown): void {
  if (error instanceof CannotStart) process.stderr.write(`The server did not start. ${error.message}\n`)
  else report(error)
  process.exitCode = 1
}
export function run({ office, address, firstLink }: Started): void {
  tell(firstLink === undefined ? `Open ${address}` : `Open ${firstLink}\nThis link makes the first account, and works once`)
  const stop = (): void => { office.close().then(() => process.exit(0), (error: unknown) => { report(error); process.exit(1) }) }
  process.once('SIGINT', stop)
  process.once('SIGTERM', stop)
}
