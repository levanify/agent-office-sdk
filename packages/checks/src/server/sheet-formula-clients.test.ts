import { expect, it } from 'vitest'
import { overHttpAndMcp, throughInstalledClient, type Feature } from './sheet-lifecycle.ts'

const rounded = (value: unknown): unknown => (typeof value === 'number' ? Math.round(value * 1e8) / 1e8 : value)
const calculation = (
  id: Feature['id'],
  given: Feature['given'],
  formulas: readonly (readonly [string, unknown])[],
  unfinished: string,
): Feature => ({
  id,
  discovers: 'spreadsheet.setCells',
  given,
  change: [{ edit: 'setCells', at: 'Sheet1!E1', values: formulas.map(([formula]) => [formula]) }],
  read: async ({ values }) => (await values(`Sheet1!E1:E${formulas.length}`)).map((row) => row.map(rounded)),
  before: formulas.map(() => [null]),
  after: formulas.map(([, value]) => [rounded(value)]),
  refused: [
    {
      why: 'a formula that does not end',
      edits: [{ edit: 'setCells', at: 'Sheet1!E1', values: [[unfinished]] }],
      says: 'invalid',
    },
  ],
})
const totals = calculation(
  'SH-31',
  [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [[10], [null], [{ kind: 'text', text: '5' }], ['North'], [20], [true], [0]],
    },
    { edit: 'setHidden', rows: 'Sheet1!5:5', hidden: true },
  ],
  [
    ['=SUM(A1:A7)', 30],
    ['=AVERAGE(A1:A7)', 10],
    ['=COUNT(A1:A7)', 3],
    ['=COUNTA(A1:A7)', 6],
    ['=SUBTOTAL(109,A1:A7)', 10],
    ['=SUM("5",TRUE)', 6],
    ['=AVERAGE(A2:A4)', '#DIV/0!'],
  ],
  '=SUM(A1:A7',
)
const cash = calculation(
  'SH-42',
  [{ edit: 'setCells', at: 'Sheet1!A1', values: [[-1000], [300], [420], [680]] }],
  [
    ['=NPV(10%,A2:A4)+A1', 130.728775356874],
    ['=IRR(A1:A4)', 0.163405600688989],
    ['=NPV(IRR(A1:A4),A2:A4)+A1', 0],
    ['=PMT(1%,12,-1000)', 88.848788678341],
    ['=PV(1%,12,88.848788678341)', -1000],
    ['=PMT(1%,12,-1000,0,1)', 87.969097701328],
    ['=IRR(A2:A4)', '#NUM!'],
  ],
  '=IRR(A1:A4',
)
const units = calculation(
  'SH-43',
  [{ edit: 'setCells', at: 'Sheet1!A1', values: [[100, '3+4i']] }],
  [
    ['=CONVERT(A1,"km/h","m/s")', 27.7777777777778],
    ['=CONVERT(A1,"C","F")', 212],
    ['=IMPRODUCT(B1,IMCONJUGATE(B1))', '25'],
    ['=IMABS(B1)', 5],
    ['=CONVERT(1,"m","kg")', '#N/A'],
    ['=IMABS("3+4x")', '#NUM!'],
  ],
  '=CONVERT(A1,"km/h"',
)
const features = [totals, cash, units]

it('A11 N05 totals mixed cells, values cash flows and converts units through the installed client [cap:SH-31] [cap:SH-42] [cap:SH-43]', async () => {
  expect(await throughInstalledClient(async () => features)).toBe(
    features.reduce((rows, f) => rows + 11 + f.refused.length, 0),
  )
}, 300_000)

it('A11 N05 gives the same totals, returns and conversions over HTTP and MCP [cap:SH-31] [cap:SH-42] [cap:SH-43]', async () => {
  expect(await overHttpAndMcp(async () => features)).toBe(features.reduce((rows, f) => rows + 11 + f.refused.length, 0))
}, 300_000)
