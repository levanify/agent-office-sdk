import type { Started } from '@office/server'

export const tell = (line: string): void => { process.stdout.write(`${line}\n`) }
export const report = (error: unknown): void => { process.stderr.write(`${error instanceof Error ? error.stack ?? error.message : String(error)}\n`) }

export function run({ office, address, firstLink }: Started): void {
  tell(firstLink === undefined ? `Open ${address}` : `Open ${firstLink}\nThis link makes the first account, and works once`)
  const stop = (): void => { office.close().then(() => process.exit(0), (error: unknown) => { report(error); process.exit(1) }) }
  process.once('SIGINT', stop)
  process.once('SIGTERM', stop)
}
