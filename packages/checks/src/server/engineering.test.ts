import { expect, it } from 'vitest'
import { given, importCopy, openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

it('N05 S02 recalculates unit conversions and complex identities and refuses incompatible units per cell', async () => {
  const files = await openFiles(), { boss, acme, origin } = files
  try {
    const auth = await agentOf(boss), mcp = overMcp(auth, origin), http = overHttp(auth, origin).caller
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Physics', in: acme.shared })), at = 'Sheet1!A1'
    const read = { what: 'content', id, place: 'Sheet1!A1:E1' }
    await mcp.edit(id, [{ edit: 'setCells', at, values: [[36, '=CONVERT(A1,"km/h","m/s")', '=COMPLEX(3,4)', '=IMPRODUCT(C1,IMCONJUGATE(C1))', '=CONVERT(A1,"m","g")']] }])
    expect(await http.do('fetch', read)).toMatchObject({ cells: [[{ value: 36 }, { value: 10 }, { value: '3+4i' }, { value: '25' }, { error: '#N/A' }]] })
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [['=IMSQRT(C1)', '=IMPOWER(A2,2)', '=ROUND(IMREAL(IMEXP(IMLN(C1))),8)', '=IMSEC(0)']] }])
    const results = { cells: [[{ value: '2+i' }, { value: '3+4i' }, { value: 3 }, { value: '1' }]] }
    expect(await mcp.do('fetch', { ...read, place: 'Sheet1!A2:D2' })).toMatchObject(results)
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    expect(await mcp.do('fetch', { ...read, id: copy })).toMatchObject({ cells: [[{}, { value: 10 }, { value: '3+4i' }, { value: '25' }, { error: '#N/A' }]] })
    expect(await http.do('fetch', { ...read, id: copy, place: 'Sheet1!A2:D2' })).toMatchObject(results)
    await http.edit(id, [{ edit: 'setCells', at, values: [[72]] }])
    expect(await mcp.do('fetch', read)).toMatchObject({ cells: [[{ value: 72 }, { value: 20 }, {}, {}, {}]] })
  } finally { await files.close() }
}, 120_000)
