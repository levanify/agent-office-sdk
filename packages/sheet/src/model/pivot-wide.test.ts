import { isRefusal } from '@office/core'
import { attribute, child, everyElement, readXml } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import {
  again,
  atNine,
  calculated,
  contextOf,
  done,
  faultsOf,
  openSheet,
  shown,
  type OpenSheet,
} from '../changing/on-the-rich-workbook.ts'
import { partIn, written } from '../file/made-file.ts'
import { boxIn } from './boxes.ts'
import { shownValue } from './cell.ts'
import { pivotsOn } from './pivot-status.ts'

const rich = calculated()
const sales = [
  ['Region', 'Product', 'Channel', 'Amount', 'Sold'],
  ['North', 'Posters', 'Web', 120, 46037],
  ['North', 'Posters', 'Store', 80, 46042],
  ['North', 'Cards', 'Web', 40, 46117],
  ['South', 'Posters', 'Web', 150, 46122],
  ['South', 'Cards', 'Store', 60, 46402],
  ['South', 'Cards', 'Web', null, 46407],
]
function pivot(...inputs: readonly Readonly<Record<string, unknown>>[]): OpenSheet {
  const file = openSheet(rich)
  done(file.request([{ edit: 'addSheet', name: 'Sales' }], contextOf('u_1', 'a'), atNine))
  done(file.request([{ edit: 'setCells', at: 'Sales!A1', values: sales }], contextOf('u_1', 'b'), atNine))
  for (const [i, input] of inputs.entries())
    done(
      file.request(
        [{ edit: 'setPivot', at: 'Sales!H1', source: 'Sales!A1:E7', ...input }],
        contextOf('u_1', `p${i}`),
        atNine,
      ),
    )
  return file
}
function cellsOf(file: OpenSheet): readonly (readonly unknown[])[] {
  const sheet = file.reader.sheetNamed('Sales'),
    box = sheet?.parts.pivots?.[0] === undefined ? undefined : boxIn(sheet, sheet.parts.pivots[0].area)
  if (sheet === undefined || box === undefined) return []
  return Array.from({ length: box.toRow - box.fromRow + 1 }, (_, r) =>
    Array.from({ length: box.toColumn - box.fromColumn + 1 }, (_, c) => {
      const row = sheet.rows.keyAt(box.fromRow + r),
        column = sheet.columns.keyAt(box.fromColumn + c)
      return row === undefined || column === undefined ? undefined : shownValue(sheet.cell(row, column))
    }),
  )
}
const native = (file: OpenSheet): string => partIn(written(file.reader).bytes, 'xl/pivotTables/pivotTable1.xml')

describe('pivots with several fields', () => {
  it('S11 shows several values with names of their own and no columns', () => {
    const file = pivot({
      rows: 'Region',
      columns: null,
      values: [
        { field: 'Amount', name: 'Total' },
        { field: 'Amount', aggregate: 'countNumbers', name: 'Numbers' },
        { field: 'Channel', aggregate: 'count' },
      ],
    })
    expect(cellsOf(file)).toEqual([
      ['Region', 'Total', 'Numbers', 'count of Channel'],
      ['North', 240, 3, 3],
      ['South', 210, 2, 3],
      ['Grand Total', 450, 5, 6],
    ])
    const xml = native(file)
    expect(xml).toMatch(/<location ref="H1:K4" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"\/>/)
    expect(xml).toMatch(/<colFields count="1"><field x="-2"\/><\/colFields>/)
    expect(xml).toContain('<dataField name="Numbers" fld="3" subtotal="countNums"/>')
    expect(faultsOf(file)).toEqual([])
    const kept = again(file)
    expect(kept.reader.sheetNamed('Sales')?.parts.pivots?.length ?? 0).toBeLessThanOrEqual(1)
  })
  it('S11 puts two row fields beside each other with subtotals', () => {
    const file = pivot({ rows: ['Region', 'Product'], columns: 'Channel', values: 'Amount' })
    expect(cellsOf(file)).toEqual([
      ['sum of Amount', null, 'Channel', null, null],
      ['Region', 'Product', 'Store', 'Web', 'Grand Total'],
      ['North', 'Cards', null, 40, 40],
      [null, 'Posters', 80, 120, 200],
      ['North Total', null, 80, 160, 240],
      ['South', 'Cards', 60, null, 60],
      [null, 'Posters', null, 150, 150],
      ['South Total', null, 60, 150, 210],
      ['Grand Total', null, 140, 310, 450],
    ])
    expect(native(file)).toContain(
      '<rowItems count="7"><i><x/><x/></i><i r="1"><x v="1"/></i><i t="default"><x/></i><i><x v="1"/><x/></i><i r="1"><x v="1"/></i><i t="default"><x v="1"/></i><i t="grand"><x/></i></rowItems>',
    )
    expect(faultsOf(file)).toEqual([])
  })
  it('S11 puts the row fields in one column, and several values under each column', () => {
    const file = pivot({
      rows: ['Region', 'Product'],
      columns: 'Channel',
      values: [
        { field: 'Amount', name: 'Total' },
        { field: 'Amount', aggregate: 'max', name: 'Most' },
      ],
      layout: 'compact',
      rowOrder: 'largest',
    })
    expect(cellsOf(file).slice(0, 5)).toEqual([
      [null, 'Channel', null, null, null, null, null],
      [null, 'Store', null, 'Web', null, 'Total Total', 'Total Most'],
      ['Row Labels', 'Total', 'Most', 'Total', 'Most', null, null],
      ['North', 80, 80, 160, 120, 240, 120],
      ['Posters', 80, 80, 120, 120, 200, 120],
    ])
    const tree = readXml(native(file)),
      items = child(tree, 'colItems')
    expect(items === undefined ? 0 : [...everyElement(items)].filter((e) => e.name === 'i').length).toBe(6)
    expect(attribute(child(tree, 'location'), 'firstDataRow')).toBe('3')
    expect(faultsOf(file)).toEqual([])
  })
  it('S11 numbers a heading that comes twice, as Excel does', () => {
    const file = pivot()
    done(file.request([{ edit: 'setCells', at: 'Sales!E1', values: [['Amount']] }], contextOf('u_1', 'h'), atNine))
    done(
      file.request(
        [
          {
            edit: 'setPivot',
            at: 'Sales!H1',
            source: 'Sales!A1:E7',
            rows: 'Region',
            columns: null,
            values: ['Amount', { field: 'Amount2', aggregate: 'min' }],
          },
        ],
        contextOf('u_1', 'j'),
        atNine,
      ),
    )
    expect(cellsOf(file)[0]).toEqual(['Region', 'sum of Amount', 'min of Amount2'])
  })
  it('S11 groups dates by month over all years', () => {
    expect(cellsOf(pivot({ rows: 'Sold', columns: null, values: 'Amount', rowDates: 'monthOfYear' }))).toEqual([
      ['Sold', 'sum of Amount'],
      [1, 260],
      [4, 190],
      ['Grand Total', 450],
    ])
  })
  it('S11 keeps the other fields when one thing changes, says what they are, and finds a result by name', () => {
    const file = pivot(
      {
        rows: ['Region', 'Product'],
        columns: null,
        values: [{ field: 'Amount', name: 'Total' }, 'Channel'],
        aggregate: 'count',
      },
      { showAs: 'shareOfColumn', source: undefined },
      { showAs: 'value', source: undefined },
    )
    const sheet = file.reader.sheetNamed('Sales')
    expect(sheet === undefined ? [] : pivotsOn(file.reader, sheet)).toMatchObject([
      {
        rows: 'Region',
        moreRows: ['Product'],
        valueName: 'Total',
        moreValues: [{ field: 'Channel', aggregate: 'count' }],
        state: 'current',
      },
    ])
    done(
      file.request(
        [
          {
            edit: 'setCells',
            at: 'Sales!A20',
            values: [
              [
                '=GETPIVOTDATA("Total",H1,"Region","North","Product","Posters")',
                '=GETPIVOTDATA("Total",H1,"Region","South")',
                '=GETPIVOTDATA("count of Channel",H1)',
              ],
            ],
          },
        ],
        contextOf('u_1', 'g'),
        atNine,
      ),
    )
    file.settle(atNine)
    expect(shown(file, 'Sales!A20 Sales!B20 Sales!C20')).toEqual([2, 2, 6])
  })
  it.each([
    [{ rows: ['Region', 'Region'], columns: null, values: 'Amount' }, 'Select distinct'],
    [{ rows: 'Region', columns: null, values: ['Amount', 'Amount'] }, 'a name of its own'],
    [{ rows: 'Region', columns: null, values: { field: 'Amount', name: 'Amount' } }, 'a name of its own'],
    [{ rows: 'Region', columns: null, values: 'Amount', showAs: 'rank' }, 'A rank, a running total'],
  ])('S11 refuses %j', (input, message) => {
    const file = pivot(),
      made = file.request(
        [{ edit: 'setPivot', at: 'Sales!H1', source: 'Sales!A1:E7', ...input }],
        contextOf('u_1', 'z'),
        atNine,
      )
    expect(
      'refusal' in made && isRefusal(made.refusal)
        ? made.refusal.message
        : 'refusal' in made
          ? made.refusal.message
          : 'done',
    ).toContain(message)
  })
})
