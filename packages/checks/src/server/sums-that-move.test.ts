import { joinedTypes } from '@office/server'
import { expect, it } from 'vitest'
import { given, importCopy, openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn, openOffice, type Caller } from './test-office.ts'

it('N05 keeps the right sum when one change alters its numbers and then moves it, on every server, in the file and after undo [cap:CMD-SPREADSHEET-MOVE-CELLS]', async () => {
  const { close, boss, acme, origin, place } = await openFiles(),
    types = await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
    beside = openOffice(place, { types }),
    restarted = openOffice(place, { types })
  try {
    const agent = await agentOf(boss),
      mcp = overMcp(agent, origin),
      http = overHttp(agent, origin).caller
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Costs', in: acme.shared }))
    await mcp.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[1], [2]] },
      { edit: 'setCells', at: 'Sheet1!D1', values: [['=SUM(A1:A2)', '=SEQUENCE(2)']] },
    ])
    const reads = (who: Pick<Caller, 'do'>, at: string, file = id) =>
        who.do('fetch', { id: file, what: 'content', place: `Sheet1!${at}` }),
      shows = (value: number) => ({ cells: [[{ value }]] })
    expect(await reads(boss.on(beside), 'D1')).toMatchObject(shows(3))
    const edit = await mcp.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[100]] },
      { edit: 'moveCells', from: 'Sheet1!D1', to: 'Sheet1!G5' },
    ])
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    expect([
      await reads(mcp, 'G5'),
      await reads(http, 'G5'),
      await reads(boss, 'G5', copy),
      await reads(boss.on(beside), 'G5'),
      await reads(boss.on(restarted), 'G5'),
    ]).toMatchObject([shows(102), shows(102), shows(102), shows(102), shows(102)])
    await mcp.do('undo', { of: [idIn(edit, 'change')] })
    expect([await reads(http, 'D1'), await reads(boss.on(beside), 'D1')]).toMatchObject([shows(3), shows(3)])
  } finally {
    await beside.close()
    await restarted.close()
    await close()
  }
}, 120_000)
