import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, emailOf, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

it('T06 enforces viewer, read-only and removed access across agent operations', async () => {
  const files = await openFiles()
  try {
    const { office, acme, boss, mia, origin } = files
    const id = await sheetWith(boss, 'Budget', [[10]], acme.shared)
    const place = 'Sheet1!A1'
    const update = (amount: number) => ({ edit: 'setCells', at: place, values: [[amount]] })
    const doors = (who: Caller) => [who, overHttp(who, origin).caller, overMcp(who, origin)]
    const viewer = await joins(office, acme, 'viewer', 'viewer')
    const initial = numberIn(await boss.read(id))
    for (const account of [await agentOf(viewer), await agentOf(mia, true)]) {
      for (const who of doors(account)) {
        expect(await cellsIn(who, id, place)).toEqual([[10]])
        expect(await who.tryEdit(id, [update(20)])).toMatchObject({ refused: 'not_allowed' })
      }
    }
    expect(numberIn(await boss.read(id))).toBe(initial)
    const editor = await agentOf(mia)
    const allowed = good(await editor.tryEdit(id, [update(30)]))
    expect(numberIn(allowed)).toBe(initial + 1)
    const before = await editor.read(id, { place })
    const removal = await boss.do('share', { id: acme.shared, change: { kind: 'remove', from: emailOf(acme, 'mia') } })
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
