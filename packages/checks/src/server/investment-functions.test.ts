import { isRefusal, type Refusal } from '@office/core'
import { workbooks } from '@office/sheet'
import { Schema } from 'effect'
import { expect, it } from 'vitest'
import { given, importCopy, openFiles } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

const examples = [
  ['DOLLARDE(1.02,16)', 1.125],
  ['DOLLARFR(1.125,32)', 1.04],
  ['ISPMT(0.1,0,4,100)', -10],
  ['PDURATION(0.025,2000,2200)', 3.85986616262265],
  ['FVSCHEDULE(1,{0.09,0.11,0.1})', 1.33089],
  ['TBILLEQ(43000,43090,0.05)', 0.0513361462728551],
  ['ACCRINTM(43000,43180,0.07,1000)', 34.8055555555556],
  ['PRICEDISC(43000,43180,0.1,100)', 95.0277777777778],
  ['YIELDDISC(43000,43180,95,100)', 0.105851220229344],
  ['INTRATE(43000,43180,95,100)', 0.105851220229344],
  ['RECEIVED(43000,43180,95,0.1)', 99.9707687810582],
  ['COUPDAYSNC(DATE(2024,3,15),DATE(2024,9,15),2,0)', 180],
  ['PRICEMAT(DATE(2024,3,15),DATE(2024,9,15),DATE(2024,1,15),0.1,0.08,0)', 100.897435897436],
  ['YIELDMAT(DATE(2024,3,15),DATE(2024,9,15),DATE(2024,1,15),0.1,102,0)', 0.057877813504823],
  ['AMORLINC(2400,39679,39813,300,0,0.15,1)', 131.803278688525],
  ['AMORDEGRC(2400,39679,39813,1000,2,0.15,1)', 647],
  ['ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)', 99.8782860147213],
  ['ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)', 0.045192235629169],
  ['ODDFPRICE(DATE(2024,2,15),DATE(2024,10,15),DATE(2024,1,15),DATE(2024,4,15),0.06,0,100,2,0)', 104],
  ['ODDFYIELD(DATE(2024,2,15),DATE(2024,10,15),DATE(2024,1,15),DATE(2024,4,15),0.06,104,100,2,0)', 0],
] as const
const range = 'Sheet1!A1:A20'
function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function verify(payload: unknown, first: number): void {
  const { cells } = Schema.decodeUnknownSync(
    Schema.Struct({
      cells: Schema.Array(Schema.Tuple([Schema.Struct({ value: Schema.Finite })])).check(
        Schema.isBetweenLength(examples.length, examples.length),
      ),
    }),
  )(payload)
  expect(cells[0]?.[0].value).toBe(first)
  for (const [index, [, value]] of examples.entries())
    if (index !== 0) expect(cells[index]?.[0].value).toBeCloseTo(value, 8)
}

it('N05 S10 keeps twenty financial formulas live across an SDK export, XLSX import, MCP edit and HTTP download', async () => {
  const files = await openFiles(),
    { boss, acme, origin } = files
  try {
    const auth = await agentOf(boss),
      http = overHttp(auth, origin).caller,
      mcp = overMcp(auth, origin)
    let count = 0
    const local = {
      context: () => ({
        now: '2026-12-20T09:00:00.000Z',
        author: 'local',
        ids: { next: () => `quote${++count}` },
        linked: () => undefined,
        upload: () => undefined,
      }),
    }
    const session = workbooks.create('Cash flows', local)
    const values = examples.map(([formula]) => [`=${formula}`])
    success(success(session.range(range)).set(values))
    verify(success(success(session.range(range)).read()), 1.125)
    const id = idIn(await http.do('create', { type: 'spreadsheet', title: 'Investments', in: acme.shared }))
    const imported = await importCopy(boss, id, 'xlsx', success(session.exportOffice()).bytes, acme.shared)
    const read = { id: imported, what: 'content', place: range }
    const before = await mcp.do('fetch', read)
    verify(before, 1.125)
    const change = await mcp.edit(imported, [{ edit: 'setCells', at: 'Sheet1!A1', values: [['=DOLLARDE(1.1,32)']] }])
    verify(await http.do('fetch', read), 1.3125)
    const reopened = success(workbooks.importOffice(await given(boss, imported), 'Rates.xlsx', local))
    verify(success(success(reopened.range(range)).read()), 1.3125)
    await http.do('undo', { of: [idIn(change, 'change')] })
    expect((await mcp.do('fetch', read))['cells']).toEqual(before['cells'])
  } finally {
    await files.close()
  }
}, 120_000)
