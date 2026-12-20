import { expect, it } from 'vitest'
import { given, importCopy, openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

it('N05 S02 clips and flattens a range through transport edits, XLSX re-import and undo [cap:FN-ARRAY_CONSTRAIN] [cap:FN-FLATTEN]', async () => {
  const { close, boss, acme, origin } = await openFiles()
  try {
    const agent = await agentOf(boss), mcp = overMcp(agent, origin), http = overHttp(agent, origin).caller
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Rows', in: acme.shared }))
    await mcp.edit(id, [
      { edit: 'setCells', at: 'Sheet1!A1', values: [[1, 2, 30], [3, 4, 60]] },
      { edit: 'setCells', at: 'Sheet1!D1', values: [['=FLATTEN(ARRAY_CONSTRAIN(A1:C2,2,2))']] },
    ])
    const read = { id, what: 'content', place: 'Sheet1!D1:D4' }
    const cells = (second: number) => ({ cells: [1, second, 3, 4].map((value) => [{ value }]) })
    expect(await http.do('fetch', read)).toMatchObject(cells(2))
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    const edit = await http.edit(copy, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[7]] }])
    expect(await mcp.do('fetch', { ...read, id: copy })).toMatchObject(cells(7))
    expect(await mcp.do('fetch', read)).toMatchObject(cells(2))
    await mcp.do('undo', { of: [idIn(edit, 'change')] })
    expect(await http.do('fetch', { ...read, id: copy })).toMatchObject(cells(2))
  } finally { await close() }
}, 120_000)
