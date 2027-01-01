import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { Schema } from 'effect'
import { askMcp, overMcp } from './over-mcp.ts'
import { agentOf, whomOf, good, idIn, joins, numberIn, saying, type Caller } from './test-office.ts'

it('T06 enforces viewer, read-only and removed access across agent operations [cap:ACTION-EDIT]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, boss, mia, origin } = files
    const id = await sheetWith(boss, 'Budget', [[10]], acme.shared)
    const place = 'Sheet1!A1'
    const update = (amount: number) => ({ edit: 'setCells', at: place, values: [[amount]] })
    const doors = (who: Caller) => [who, overHttp(who, origin).caller, overMcp(who, origin)]
    const viewer = await joins(office, acme, 'viewer', 'viewer')
    const initial = numberIn(await boss.read(id))
    const readOnly = await agentOf(mia, true)
    for (const account of [await agentOf(viewer), readOnly]) {
      for (const [index, who] of doors(account).entries()) {
        expect(await cellsIn(who, id, place)).toEqual([[10]])
        if (account === readOnly && index === 2) {
          const listed = await askMcp(origin, readOnly.key, 'tools/list')
          const listing = Schema.decodeUnknownSync(
            Schema.Struct({ result: Schema.Struct({ tools: Schema.Array(Schema.Struct({ name: Schema.String })) }) }),
          )(listed.json)
          expect(listing.result.tools.map((tool) => tool.name)).toEqual(['search', 'fetch', 'download', 'open'])
          const denied = await askMcp(origin, readOnly.key, 'tools/call', {
            name: 'edit',
            arguments: { id, edits: [update(20)] },
          })
          expect(denied.json).toMatchObject({
            error: { code: -32602, message: saying('There is no tool called edit') },
          })
          continue
        }
        expect(await who.tryEdit(id, [update(20)])).toMatchObject({ refused: 'not_allowed' })
      }
    }
    expect(numberIn(await boss.read(id))).toBe(initial)
    const editor = await agentOf(mia)
    const allowed = good(await editor.tryEdit(id, [update(30)]))
    expect(numberIn(allowed)).toBe(initial + 1)
    const before = await editor.read(id, { place })
    const removal = await boss.do('share', { id: acme.shared, change: { kind: 'remove', from: whomOf(acme, 'mia') } })
    good(await boss.approve(removal))
    for (const who of doors(editor)) {
      expect(await who.send('fetch', { id, what: 'content', place })).toMatchObject({ refused: 'not_found' })
      const pending = {
        id,
        changeId: who.changeId(),
        baseRevision: numberIn(before),
        request: idIn(before, 'request'),
        seen: [idIn(before, 'seen')],
        edits: [update(40)],
      }
      expect(await who.send('edit', pending)).toMatchObject({ refused: 'not_found' })
    }
    expect(numberIn(await boss.read(id))).toBe(numberIn(allowed))
    expect(await cellsIn(boss, id, place)).toEqual([[30]])
  } finally {
    await files.close()
  }
}, 120000)
