import { actionClient } from '@office/core'
import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, type Caller } from './test-office.ts'

const cells = Schema.Array(
  Schema.Struct({ id: Schema.String, place: Schema.String, cell: Schema.Struct({ value: Schema.Finite }) }),
)

it('T13 pages an oversized reply across typed transports and rejects stale or foreign cursors [cap:WORK-K1]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, mia, origin } = files
    const expected = Array.from({ length: 501 }, (_, i) => i + 1)
    const id = await sheetWith(
      boss,
      'Paging',
      expected.map((n) => [n]),
      acme.shared,
    )
    const agent = await agentOf(boss)
    const client = (who: Caller) => actionClient((name, body) => who.send(name, body))
    const direct = client(agent),
      http = client(overHttp(agent, origin).caller),
      mcp = client(overMcp(agent, origin))
    const foreign = overMcp(await agentOf(mia), origin)
    const what = 'object'
    const place = 'Sheet1!A1:A501'
    const query = { id, place, limit: 500 }
    const cursors: string[] = []
    const pages: string[][] = []
    for (const { first, second } of [
      { first: direct, second: http },
      { first: http, second: mcp },
      { first: mcp, second: direct },
    ]) {
      expect(await first.act('fetch', { ...query, what, limit: 501 })).toMatchObject({ refused: 'invalid' })
      const page = good(await first.act('fetch', { ...query, what }))
      const before = Schema.decodeUnknownSync(cells)(page.objects)
      expect(before).toHaveLength(500)
      const after = page.next
      if (after === undefined) throw Error('Missing continuation')
      cursors.push(after)
      const more = { ...query, after }
      expect(await foreign.send('fetch', { ...more, what })).toMatchObject({ refused: 'changed_since' })
      const last = good(await second.act('fetch', { ...more, what }))
      expect(last.revision).toBe(page.revision)
      expect(last.next).toBeUndefined()
      const rows = before.concat(Schema.decodeUnknownSync(cells)(last.objects))
      expect(rows.map((row) => row.cell.value)).toEqual(expected)
      expect(rows.map((row) => row.place)).toEqual(expected.map((n) => 'Sheet1!A' + n))
      const ids = rows.map((row) => row.id)
      expect(new Set(ids).size).toBe(501)
      pages.push(ids)
    }
    expect(pages[0]).toEqual(pages[1])
    expect(pages[1]).toEqual(pages[2])
    await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!A501', values: [[999]] }])
    for (const after of cursors)
      expect(await direct.act('fetch', { ...query, what, after })).toMatchObject({ refused: 'changed_since' })
    const saved = good(await mcp.act('fetch', { id, what, place: 'Sheet1!A501' }))
    expect(Schema.decodeUnknownSync(cells)(saved.objects).map((row) => row.cell.value)).toEqual([999])
  } finally {
    await files.close()
  }
}, 120000)
