import type { FontBook } from '@office/draw'
import { actionClient, type OfficeActionClient } from '@office/core'
import { pdfPages, picturePainter, type Office } from '@office/server'
import type { Pdfium } from '@office/pdf'
import { expect } from 'vitest'
import { Schema } from 'effect'
import { sent } from './changed-in-office.ts'
import { withInstalledClient } from './installed-client.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, makePlace, openOffice, Caller } from './test-office.ts'

interface Trial {
  readonly id: string
  readonly editor: OfficeActionClient
  readonly peer: OfficeActionClient
  readonly viewer: OfficeActionClient
  readonly reviewer: () => Promise<OfficeActionClient>
  readonly outsider: OfficeActionClient
  readonly next: () => string
  readonly restart: () => Promise<OfficeActionClient>
  readonly record: (operation: string, expected: unknown, actual: unknown) => void
  readonly download: (client: OfficeActionClient, format: 'pdf' | 'original') => Promise<Buffer>
}
type Connect = (who: Caller) => OfficeActionClient
type Test = (trial: Trial) => Promise<void>
type Surface = 'sdk' | 'http' | 'mcp'
export type PdfConnect = Connect
export async function pdfPlace() {
  const place = await makePlace(),
    first = openOffice(place),
    { port } = await first.listen({ port: 0 })
  await first.close()
  return { place, port }
}
export function comparisons(surface: Surface) {
  const rows: {
    readonly operation: string
    readonly surface: string
    readonly expected: unknown
    readonly actual: unknown
  }[] = []
  return {
    rows,
    record: (operation: string, expected: unknown, actual: unknown) => {
      expect(actual, operation).toEqual(expected)
      rows.push({ operation, surface, expected, actual })
    },
  }
}
export async function pdfReaders(office: Office, bytes: Uint8Array) {
  const team = await company(office, 'press')
  const agent = await agentOf(await joins(office, team, 'reader', 'viewer'), true)
  const id = idIn(
    await team.boss.do('create', {
      type: 'pdf',
      title: 'Proof',
      from: await sent(team.boss, 'Proof.pdf', bytes),
      in: team.shared,
    }),
  )
  const other = await agentOf((await company(office, 'other')).boss, true)
  return { id, agent, other }
}
async function compare(
  surface: Surface,
  via: (origin: string) => Connect,
  bytes: Uint8Array,
  trial: Test,
  fonts?: FontBook,
  pdfium?: Pdfium,
) {
  const { place, port } = await pdfPlace()
  const origin = 'http://127.0.0.1:' + port
  const painter = await picturePainter(new URL('../../../draw/fonts/', import.meta.url))
  const launch = () => openOffice(place, { types: [pdfPages(fonts, pdfium)], origin, painter })
  let office = launch()
  try {
    await office.listen({ port })
    const team = await company(office, 'editor'),
      client = via(origin)
    const connect = (who: Caller) =>
      client(new Caller(office, who.key, (key, name, input) => office.act(key, name, input)))
    const writer = await agentOf(await joins(office, team, 'writer', 'editor'))
    const id = idIn(
      await team.boss.do('create', {
        type: 'pdf',
        title: 'Leaf',
        from: await sent(team.boss, 'Leaf.pdf', bytes),
        in: team.shared,
      }),
    )
    const { rows, record } = comparisons(surface)
    await trial({
      id,
      editor: connect(writer),
      reviewer: async () => connect(await agentOf(await joins(office, team, 'reviewer', 'commenter'))),
      peer: connect(await agentOf(team.boss)),
      viewer: connect(await agentOf(await joins(office, team, 'viewer', 'viewer'))),
      outsider: connect(await agentOf((await company(office, 'other')).boss)),
      next: () => writer.changeId(),
      restart: async () => {
        await office.close()
        office = launch()
        await office.listen({ port })
        return connect(writer.on(office))
      },
      record,
      download: async (client, format) => {
        const result = good(await client.act('download', { id, format }))
        const file = await fetch(Schema.decodeUnknownSync(Schema.String)(result.url))
        expect(file.status).toBe(200)
        return Buffer.from(await file.arrayBuffer())
      },
    })
    process.stdout.write('PDF_EDIT_OBSERVATIONS ' + JSON.stringify(rows) + '\n')
    return rows.map((row) => row.actual)
  } finally {
    await office.close()
    await place.drop()
  }
}
export function pdfEdits(bytes: Uint8Array, trial: Test, fonts?: FontBook, pdfium?: Pdfium) {
  return {
    sdk: () => withInstalledClient((connect) => compare('sdk', () => connect, bytes, trial, fonts, pdfium)),
    http: () =>
      compare(
        'http',
        (origin) => (who) => actionClient((name, body) => overHttp(who, origin).caller.send(name, body)),
        bytes,
        trial,
        fonts,
        pdfium,
      ),
    mcp: () =>
      compare(
        'mcp',
        (origin) => (who) => actionClient((name, body) => overMcp(who, origin).send(name, body)),
        bytes,
        trial,
        fonts,
        pdfium,
      ),
  }
}
