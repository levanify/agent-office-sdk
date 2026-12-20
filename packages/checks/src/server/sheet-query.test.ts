import { expect, it } from 'vitest'
import { given, importCopy, openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

it('N05 S02 groups mixed cells, reorders the spill after insertion and recalculates on reimport and undo', async () => {
  const files = await openFiles(), { boss, acme, origin } = files
  try {
    const auth = await agentOf(boss), mcp = overMcp(auth, origin), http = overHttp(auth, origin).caller
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Bookings', in: acme.shared }))
    const formula = "=QUERY(A1:C7,\"select A, sum(B), count(B) where C = 'paid' group by A order by sum(B) desc\",1)"
    await mcp.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [['Region', 'Units', 'Status'], ['North', 5, 'paid'], ['South', 8, 'paid'], ['North', 'pending', 'paid'], ['North', 90, 'due'], ['North', 4, 'paid'], ['West', 2, 'paid']] },
      { edit: 'setCells', at: 'Sheet1!F1', values: [[formula]] },
    ])
    const read = { id, what: 'content', place: 'Sheet1!F1:H4' }
    const north = [{ value: 'North' }, { value: 9 }, { value: 3 }], west = [{ value: 'West' }, { value: 2 }, { value: 1 }]
    const before = { cells: [[{ value: 'Region' }, { value: 'sum Units' }, { value: 'count Units' }], north, [{ value: 'South' }, { value: 8 }, { value: 1 }], west] }
    expect(await http.do('fetch', read)).toMatchObject(before)
    const inserted = await http.edit(id, [{ edit: 'insertRows', before: 'Sheet1!6', values: [['South', 3, 'paid']] }])
    const after = { cells: [[{}, {}, {}], [{ value: 'South' }, { value: 11 }, { value: 2 }], north, west] }
    expect(await mcp.do('fetch', read)).toMatchObject(after)
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    expect(await http.do('fetch', { ...read, id: copy })).toMatchObject(after)
    await http.do('undo', { of: [idIn(inserted, 'request')] })
    expect(await mcp.do('fetch', read)).toMatchObject(before)
  } finally { await files.close() }
}, 120_000)
