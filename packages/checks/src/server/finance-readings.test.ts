import { inflateRawSync } from 'node:zlib'
import { bytesOfText, OfficePackage } from '@office/ooxml'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { given, sent } from './changed-in-office.ts'
import { idIn, listIn } from './test-office.ts'
import { agentsOffice, type AgentsOffice, type WorkingAgent } from './working-agent.ts'

const macros = new Uint8Array(
  inflateRawSync(
    Buffer.from(
      [
        '7ZbBattAEIb/teU4Njg4l4B9khcSbAImdsDxxQFLdiA5tEYq6bHYyaYyTZ0iSdDS9tpD36JvkL5B36B9hBb6GvV2pN1Qt5Biu6VQ',
        '4m+ZnRlpVzOzkgd/+rj5+d378hf8wiHSmMoc1vADRpKGpgik9LWplBIaueK/4hvJVIuh3+WKu8Nxr8Nf7r3mhXxvYHW43bOPelZz',
        'v3XQb7faSugeboW9uUY66QRfDeRg6JZAU0n1DtcTImygnHiuh9hrJOsSuFK7SpWQpRmOuPBF4JWBrPIQuzO7Kj/tKmJ5WOUa3TD0',
        'x6MohDBPrUf3hk/J6JicMgcl+9vywZ7fuv8mb3qAi2hkJlUh8Ab++EwEqNYKeZPAwyv/SeAJgTCo8uPJs4gMXqs7wwkeiyq3mryG',
        'uj28PIsuhwhFId+fnJtwoxH+AvHvPaX7+k0fiN/UVK64Czi4ohHCRB8T0j5eYBG2kGFSwzAf8boPevEpLHSxPOtgTM58w/N+89AM',
        '4OA+Tqh6Gw+wOEWkmJwBc7KjFM4xhv9H9av4hv7vNe/5v1UmXFBLphGigWXY0PEzC8SPc91WJhyKfQGf5gDePzr/ONdXWBHzHQ==',
      ].join(''),
      'base64',
    ),
  ),
)
const relations = (items: string): string =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`,
  office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  main = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${office}"`
const texts: Readonly<Record<string, string>> = {
  '[Content_Types].xml':
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
  '_rels/.rels': relations(`<Relationship Id="b" Type="${office}/officeDocument" Target="xl/workbook.xml"/>`),
  'xl/workbook.xml': `<workbook ${main}><sheets><sheet name="Inputs" sheetId="1" r:id="s"/></sheets></workbook>`,
  'xl/_rels/workbook.xml.rels': relations(
    `<Relationship Id="s" Type="${office}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="m" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>`,
  ),
  'xl/worksheets/sheet1.xml': `<worksheet ${main}><sheetData><row r="1"><c r="A1" t="str"><v>AAPL US Equity</v></c><c r="B1"><f>_xll.BDP($A1,"PX_LAST")</f><v>101.5</v></c></row><row r="2"><c r="B2"><f>B1*1.07</f><v>108.605</v></c></row></sheetData></worksheet>`,
}
const book = new OfficePackage(
  new Map([
    ...Object.entries(texts).map(([path, text]) => [path, bytesOfText(text)] as const),
    ['xl/vbaProject.bin', macros] as const,
  ]),
).save(1)
const Macro = giving({ module: Schema.String, code: Schema.optional(Schema.String) }),
  AddIn = giving({ place: Schema.String, value: Schema.Finite }),
  Check = giving({ kind: Schema.String, place: Schema.String })

describe('a model with macros and formulas of a data provider, through the server', () => {
  let its: AgentsOffice, agent: WorkingAgent, id: string
  beforeAll(async () => {
    its = await agentsOffice()
    agent = await its.agentFor(its.acme.boss)
    id = await agent.makes('spreadsheet', 'Prices', [], {
      from: await sent(its.acme.boss, 'Prices.xlsm', book),
      in: its.acme.shared,
      asNew: true,
    })
  }, 170_000)
  afterAll(async () => {
    await its.close()
  })
  const read = (what: string, place?: string) =>
    its.acme.boss.do('fetch', { id, what, ...(place === undefined ? {} : { place }) })

  it('F06 N13 gives an agent the macros, the data provider formulas and the checks', async () => {
    expect(listIn(await read('macros'), 'macros', Macro).map((m) => m.module)).toEqual(['Sheet1', 'Refresh'])
    expect(listIn(await read('macros', 'RefreshPrices'), 'macros', Macro)[0]?.code).toContain('Range("B2")')
    expect(listIn(await read('addIns'), 'addIns', AddIn)).toMatchObject([{ place: 'Inputs!B1', value: 101.5 }])
    expect(listIn(await read('checks'), 'checks', Check)).toMatchObject([
      { kind: 'number_in_formula', place: 'Inputs!B2', value: '1.07' },
    ])
  }, 170_000)
  it('F05 F10 names the macro that an edit touches, and gives the file back with its macros', async () => {
    await agent.reads(id)
    const reply = await agent.edits(id, [{ edit: 'insertRows', before: 'Inputs!2' }])
    expect(JSON.stringify(reply)).toContain('Inputs!B2 in Refresh.RefreshPrices')
    const back = await given(its.acme.boss, id)
    expect(OfficePackage.open(back).bytes('xl/vbaProject.bin')).toEqual(macros)
    expect(OfficePackage.open(back).text('[Content_Types].xml')).toContain('macroEnabled')
  }, 170_000)
  it('N13 says that only a workbook has these readings', async () => {
    const report = idIn(await its.acme.boss.do('create', { type: 'document', title: 'Report' }))
    expect(await its.acme.boss.send('fetch', { id: report, what: 'checks' })).toMatchObject({
      refused: 'unsupported',
    })
  }, 170_000)
})
