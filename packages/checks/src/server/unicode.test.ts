import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

const read = Schema.Struct({
  cells: Schema.Array(Schema.Array(Schema.Struct({ value: Schema.Union([Schema.String, Schema.Finite]) }))),
})
const replace = (point: number) => [{ edit: 'setCells', at: 'Sheet1!A1', values: [[point]] }]

it('N05 A07 E03 keeps Unicode formulas private and resolves concurrent changes once across HTTP and MCP [cap:FN-UNICHAR] [cap:FN-UNICODE]', async () => {
  const { office, origin, acme, boss, mia, close } = await openFiles()
  try {
    const agent = await agentOf(boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const viewer = await joins(office, acme, 'viewer', 'viewer'),
      stranger = await company(office, 'other')
    for (const [writer, reader] of [
      [http, mcp],
      [mcp, http],
    ] as const) {
      const id = idIn(await writer.do('create', { type: 'spreadsheet', title: 'Characters', in: acme.shared }))
      await writer.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[128640, '=UNICHAR(A1)', '=UNICODE(B1)']] }])
      const values = async (who: Caller) =>
        Schema.decodeUnknownSync(read)(await who.read(id, { place: 'Sheet1!A1:C1' })).cells[0]?.map(
          (cell) => cell.value,
        )
      expect(await values(reader)).toEqual([128640, '🚀', 128640])
      expect(await viewer.tryEdit(id, replace(65))).toMatchObject({ refused: 'not_allowed' })
      expect(await stranger.boss.send('fetch', { id, what: 'content', place: 'Sheet1!A1:C1' })).toMatchObject({
        refused: 'not_found',
      })
      const before = await writer.read(id, { place: 'Sheet1!A1:C1' })
      const request = {
        id,
        request: idIn(before, 'request'),
        seen: [idIn(before, 'seen')],
        baseRevision: numberIn(before),
        changeId: writer.changeId(),
        edits: replace(20013),
      }
      const change = idIn(good(await writer.send('edit', request)), 'change')
      expect(idIn(good(await reader.send('edit', request)), 'change')).toBe(change)
      expect(await values(viewer)).toEqual([20013, '中', 20013])
      await reader.do('undo', { of: [change] })
      expect(await values(writer)).toEqual([128640, '🚀', 128640])
      const stale = await writer.read(id, { place: 'Sheet1!A1:C1' })
      await mia.edit(id, replace(8364))
      expect(
        await writer.send('edit', {
          ...request,
          request: idIn(stale, 'request'),
          seen: [idIn(stale, 'seen')],
          baseRevision: numberIn(stale),
          changeId: writer.changeId(),
        }),
      ).toMatchObject({ refused: 'changed_since' })
      expect(await values(reader)).toEqual([8364, '€', 8364])
    }
  } finally {
    await close()
  }
}, 120_000)
