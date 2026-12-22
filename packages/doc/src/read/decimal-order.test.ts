import { expect, it } from 'vitest'
import { documents } from '../public.ts'
import { done, host } from '../layout/section-widths.cases.ts'

it('W03 compares long decimals and exact percentages without machine rounding and protects extra headers [cap:DO-34]', () => {
  const file = documents.create('Prices', host),
    table = 'table 1'
  const content = [
    ['Unit'],
    ['Fixed'],
    ['9,007,199,254,740,993'],
    ['9,007,199,254,740,992'],
    ['3.0050'],
    ['3.004999999999999999'],
    ['20%'],
    ['0.2'],
    ['−0.02'],
    ['-0.20000'],
    [''],
  ]
  done(file.edit([{ edit: 'addTable', where: 'end', headingRows: 1, totalRow: false, content }]))
  const rows = () =>
    content.map((_, i) => done(file.read({ what: 'object', place: table + ' A' + (i + 1) })).objects?.[0]?.text)
  const sort = { header: 2, columns: [{ column: 1, type: 'number' as const, direction: 'ascending' as const }] }
  done(file.edit([{ edit: 'setTableLayout', table, sort }]))
  expect(rows()).toEqual([
    'Unit',
    'Fixed',
    '-0.20000',
    '−0.02',
    '20%',
    '0.2',
    '3.004999999999999999',
    '3.0050',
    '9,007,199,254,740,992',
    '9,007,199,254,740,993',
    '',
  ])
  const saved = done(file.save())
  for (const text of ['-', '1,20.1', '2,,000', '1e3', '0.0.0', 'X']) {
    expect(
      file.edit([
        { edit: 'setText', at: table + ' A3', text },
        { edit: 'setTableLayout', table, sort },
      ]),
    ).toHaveProperty('refused', 'invalid')
    expect(done(file.save())).toEqual(saved)
  }
})
