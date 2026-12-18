import { access, readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { loadFonts } from '@office/draw'
import { decks, spreadsheets, startLocally } from '@office/server'

const tell = (line: string): void => { process.stdout.write(`${line}\n`) }
const report = (error: unknown): void => { process.stderr.write(`${error instanceof Error ? error.stack ?? error.message : String(error)}\n`) }

async function start(): Promise<void> {
  const fontFolder = new URL('../../../packages/draw/fonts/', import.meta.url), appFolder = fileURLToPath(new URL('../../dist/', import.meta.url))
  await access(`${appFolder}index.html`).catch((error: unknown) => { throw new Error('The app is not built yet. Run pnpm --filter @office/app build, then start again', { cause: error }) })
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  const { office, address, firstLink } = await startLocally({ types: [spreadsheets(fonts), decks(fonts)], port: Number(process.env['PORT'] ?? 4100), appFolder, report })
  tell(firstLink === undefined ? `Open ${address}` : `Open ${firstLink}\nThis link makes the first account, and works once`)
  const stop = (): void => { office.close().then(() => process.exit(0), (error: unknown) => { report(error); process.exit(1) }) }
  process.once('SIGINT', stop)
  process.once('SIGTERM', stop)
}
await start()
