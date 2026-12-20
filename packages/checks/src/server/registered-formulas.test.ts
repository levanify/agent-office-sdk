import { expect, it } from 'vitest'
import { given, importCopy, openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

it('N05 S02 registers a deterministic workbook function, validates scalar arguments and pins the version across save, delete and undo', async () => {
  const files = await openFiles(), { boss, acme, origin } = files
  try {
    const auth = await agentOf(boss), mcp = overMcp(auth, origin), http = overHttp(auth, origin).caller
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Forecast', in: acme.shared }))
    const signature = { package: 'Sales', version: 1, parameters: [{ name: 'price', type: 'number' }, { name: 'units', type: 'number' }], returns: 'number' }
    const name = 'AO_Sales_Gross_v1', registration = { edit: 'setName', name, means: '=ROUND(price*units,2)', signature }
    await mcp.edit(id, [registration])
    const formula = '=AO_Sales_Gross_v1(A1,B1)'
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[7.25, 3, formula, '=AO_Sales_Gross_v1("7",2)']] }])
    const read = { what: 'content', id, place: 'Sheet1!C1:D1' }
    expect(await mcp.do('fetch', read)).toMatchObject({ cells: [[{ value: 21.75 }, { error: '#VALUE!' }]] })
    expect(JSON.stringify(await http.do('fetch', { id, what: 'outline' }))).toContain(name)
    for (const means of ['=RAND()', '=A1', '=price+tax', '=SUM(A1:A9)', '=NOW()', '=INDIRECT("A1")', '=price)+1', '=price&units']) {
      expect(await http.tryEdit(id, [{ ...registration, name: 'AO_Sales_Other_v1', means }])).toHaveProperty('refused')
    }
    expect(await http.tryEdit(id, [{ ...registration, means: '=price*units*2' }])).toHaveProperty('refused', 'name_taken')
    expect(await mcp.tryEdit(id, [{ edit: 'setName', name, means: '=42' }])).toHaveProperty('refused')
    await http.edit(id, [{ ...registration, name: 'AO_Sales_Gross_v2', means: '=price*units*2', signature: { ...signature, version: 2 } }])
    await mcp.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[4]] }])
    const expected = { cells: [[{ value: 29 }, { error: '#VALUE!' }]] }
    expect(await http.do('fetch', read)).toMatchObject(expected)
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    expect(await http.do('fetch', { ...read, id: copy })).toMatchObject(expected)
    const removed = await mcp.edit(id, [{ edit: 'deleteName', name }])
    expect(await http.do('fetch', read)).toMatchObject({ cells: [[{ error: '#NAME?' }, { error: '#NAME?' }]] })
    await mcp.do('undo', { of: [idIn(removed, 'request')] })
    expect(await http.do('fetch', read)).toMatchObject(expected)
  } finally { await files.close() }
}, 120_000)
