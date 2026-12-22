import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { readSheet } from './read-workbook.ts'

it('N05 S10 verifies imported guards against the body and excludes hidden and forged registrations [cap:SH-48]', () => {
  const typed = (body: string) =>
    '=LAMBDA(label,IF(AND(ISTEXT(label)),LET(aoResult,' +
    body +
    ',IF(ISLOGICAL(aoResult),aoResult,IF(ISERROR(aoResult),aoResult,#VALUE!))),#VALUE!))'
  const formula = typed('LEN(TRIM(label))>0')
  const book = writtenWorkbook({
    sheets: { Sheet1: { A1: 4 } },
    names: {
      AO_Text_Blank_v1: formula,
      AO_Text_Secret_v1: formula,
      AO_Text_Sheet_v1: formula,
      AO_Text_Read_v1: typed('A1>0'),
      AO_Text_Private_v1: typed('TaxRate>0'),
      AO_Text_Unsafe_v1: typed('INDIRECT(label)>0'),
      AO_Text_False_v1: formula.replace('ISTEXT(label)', 'ISTEXT("always")'),
      AO_Text_Bad_v1: '=LAMBDA(label,TRUE)',
      TaxRate: '=0.1',
    },
  })
  const sheet = book.sheets[0]
  if (!sheet) throw new Error('Missing sheet')
  book.putNames(
    book.names.map((n) =>
      n.name === 'AO_Text_Sheet_v1'
        ? { ...n, sheet: sheet.id }
        : n.name === 'AO_Text_Secret_v1' || n.name === 'TaxRate'
          ? { ...n, hidden: true }
          : n,
    ),
  )
  for (const role of ['viewer', 'owner'] as const) {
    const reply = readSheet(book, { what: 'outline', role, place: undefined, after: undefined, limit: 30 })
    if (isRefusal(reply)) throw new Error(reply.message)
    const rows = reply.outline ?? []
    expect(rows.filter((row) => 'registeredFunction' in row).map((row) => row.place)).toEqual(['AO_Text_Blank_v1'])
    expect(rows.find((row) => row.place === 'AO_Text_Blank_v1')).toHaveProperty('registeredFunction', {
      package: 'Text',
      version: 1,
      parameters: [{ name: 'label', type: 'text' }],
      returns: 'boolean',
      functions: ['LEN', 'TRIM'],
      limits: { parameters: 8, characters: 512, tokens: 128 },
    })
    expect(JSON.stringify(rows)).not.toMatch(/LAMBDA|INDIRECT|TaxRate|Secret|always|aoResult/)
  }
})
