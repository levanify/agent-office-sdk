import { isRefusal, type Refusal } from '@office/core'
import type { Reply } from '@office/server'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, emailOf, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

const reason = (reply: Reply | Refusal): string => (isRefusal(reply) ? reply.refused : 'accepted')
async function basis(who: Caller, id: string) {
  const look = await who.do('fetch', { id, what: 'outline' })
  return { id, request: idIn(look, 'request'), seen: [idIn(look, 'seen')], baseRevision: numberIn(look) }
}
it('N05 E03 lets only an editor of the same organisation redraw a generated matrix or read it [cap:SH-40]', async () => {
  const files = await openFiles()
  try {
    const { office, acme, boss, mia, origin } = files
    const viewer = await joins(office, acme, 'victor', 'viewer'),
      asViewer = overHttp(await agentOf(viewer), origin).caller,
      asEditor = overMcp(await agentOf(mia), origin),
      outside = overHttp(await agentOf((await company(office, 'outside')).boss), origin).caller
    const id = await sheetWith(boss, 'Draws', [['=RANDARRAY(3,2,1,1000,TRUE)']], acme.shared),
      shown = await cellsIn(boss, id, 'Sheet1!A1:B3'),
      revision = numberIn(await boss.read(id))
    expect(new Set(shown.flat()).size).toBeGreaterThan(1)
    expect(await cellsIn(asViewer, id, 'Sheet1!A1:B3')).toEqual(shown)
    const redraw = [{ edit: 'recalculate', random: true }],
      own = await basis(asViewer, id)
    expect(reason(await asViewer.tryEdit(id, redraw))).toBe('not_allowed')
    expect(reason(await asViewer.tryEdit(id, [{ edit: 'setCalculation', seed: 7 }]))).toBe('not_allowed')
    expect(reason(await outside.send('fetch', { id, what: 'content', place: 'Sheet1!A1:B3' }))).toBe('not_found')
    expect(reason(await outside.tryEdit(id, redraw))).toBe('not_found')
    const forged = (target: string) =>
      outside.send('edit', { ...own, id: target, changeId: outside.changeId(), edits: redraw })
    const known = await forged(id)
    expect(isRefusal(known)).toBe(true)
    expect(known).toEqual(await forged('f_' + 'x'.repeat(id.length - 2)))
    expect(numberIn(await boss.read(id))).toBe(revision)
    expect(await cellsIn(boss, id, 'Sheet1!A1:B3')).toEqual(shown)
    const drawn = await asEditor.edit(id, redraw),
      fresh = await cellsIn(asViewer, id, 'Sheet1!A1:B3')
    expect(fresh).not.toEqual(shown)
    expect(reason(await asViewer.send('undo', { of: [idIn(drawn, 'change')], changeId: asViewer.changeId() }))).toBe(
      'not_allowed',
    )
    expect(reason(await outside.send('undo', { of: [idIn(drawn, 'change')], changeId: outside.changeId() }))).toBe(
      'not_found',
    )
    expect(await cellsIn(boss, id, 'Sheet1!A1:B3')).toEqual(fresh)
  } finally {
    await files.close()
  }
}, 120_000)
it('N05 S10 replaces a fixed region once when an agent repeats its request and stops an editor whose role changed [cap:SH-41]', async () => {
  const files = await openFiles()
  try {
    const { acme, boss, mia, origin } = files,
      http = overHttp(await agentOf(mia), origin).caller
    const id = await sheetWith(
      boss,
      'Rates',
      [
        [1, 2],
        [3, 4],
      ],
      acme.shared,
    )
    await boss.edit(id, [{ edit: 'setArrayFormula', range: 'Sheet1!D1:E2', formula: '=A1:B2*2' }])
    const request = {
      ...(await basis(http, id)),
      changeId: http.changeId(),
      edits: [{ edit: 'setArrayFormula', range: 'Sheet1!D1:E2', formula: '=A1:B2*10' }],
    }
    const replies = (await Promise.all([1, 2, 3].map(() => http.send('edit', request)))).map(good),
      [first] = replies
    if (first === undefined) throw new Error('Missing reply')
    const region = [
      [10, 20],
      [30, 40],
    ]
    expect(new Set(replies.map((reply) => idIn(reply, 'change'))).size).toBe(1)
    expect(numberIn(await boss.read(id))).toBe(numberIn(first))
    expect(await cellsIn(boss, id, 'Sheet1!D1:E2')).toEqual(region)
    await boss.do('undo', { of: [idIn(first, 'change')] })
    expect(await cellsIn(http, id, 'Sheet1!D1:E2')).toEqual([
      [2, 4],
      [6, 8],
    ])
    expect(idIn(await http.do('edit', request), 'change')).toBe(idIn(first, 'change'))
    expect(await cellsIn(http, id, 'Sheet1!D1:E2')).toEqual([
      [2, 4],
      [6, 8],
    ])
    const started = await basis(http, id)
    good(
      await boss.approve(
        await boss.send('share', {
          id: acme.shared,
          change: { kind: 'give', to: emailOf(acme, 'mia'), role: 'viewer' },
          changeId: boss.changeId(),
        }),
      ),
    )
    const late = await http.send('edit', { ...started, changeId: http.changeId(), edits: request.edits })
    expect(reason(late)).toBe('not_allowed')
    expect(await cellsIn(boss, id, 'Sheet1!D1:E2')).toEqual([
      [2, 4],
      [6, 8],
    ])
  } finally {
    await files.close()
  }
}, 120_000)
