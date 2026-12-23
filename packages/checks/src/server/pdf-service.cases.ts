import { join } from 'node:path'
import { actionClient, type OfficeActionClient } from '@office/core'
import { startServer, type Office } from '@office/server'
import { pdfPlace, pdfReaders, comparisons, type PdfConnect } from './pdf-edits.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { mixedPdf } from './mixed-pdf.cases.ts'

interface Trial {
  readonly id: string
  readonly reader: OfficeActionClient
  readonly outsider: OfficeActionClient
  readonly restart: () => Promise<OfficeActionClient>
  readonly record: (operation: string, expected: unknown, actual: unknown) => void
}
type Surface = 'sdk' | 'http' | 'mcp'
type Run = (trial: Trial) => Promise<void>
async function compare(surface: Surface, via: (origin: string) => PdfConnect, run: Run, bytes: Uint8Array) {
  const { place, port } = await pdfPlace()
  const address = 'http://127.0.0.1:' + port
  const setup = {
    database: { owner: place.database.owner, password: place.database.password },
    files: join(place.folder, 'files'),
    record: join(place.folder, 'record'),
    host: '127.0.0.1',
    address,
    port,
    pdfPages: true,
  }
  let office: Office | undefined
  const { rows, record } = comparisons(surface)
  try {
    office = (await startServer(setup)).office
    const { id, agent, other } = await pdfReaders(office, bytes),
      connect = via(address)
    await run({
      id,
      reader: connect(agent),
      outsider: connect(other),
      restart: async () => {
        await office?.close()
        office = (await startServer(setup)).office
        return connect(agent.on(office))
      },
      record,
    })
    process.stdout.write('PDF_READ_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await office?.close()
    await place.drop()
  }
}

export const installedPdf = (run: Run, bytes = mixedPdf()) =>
  withInstalledClient(async (connect) => compare('sdk', () => connect, run, bytes))
export const pdfHttp = (run: Run, bytes = mixedPdf()) =>
  compare(
    'http',
    (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
    run,
    bytes,
  )
export const pdfMcp = (run: Run, bytes = mixedPdf()) =>
  compare('mcp', (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)), run, bytes)
export type { Trial }
