import { isRefusal, type Refusal } from '@office/core'
import { OfficePackage } from '@office/ooxml'
import { workbooks, openSnapshot, readSheet } from '@office/sheet'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const budget = () => {
  let count = 0
  const host = {
    context: () => ({
      now: '2026-12-19T00:00:00.000Z',
      author: 'owner',
      ids: { next: () => 'row' + ++count },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
  const book = workbooks.create('Budget', host)
  value(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Region', 'Quarter', 'Sales'],
          ['West', 'Q2', 5],
          ['East', 'Q1', 7],
          ['East', 'Q1', 9],
          [null, 'Q2', 8],
        ],
      },
    ]),
  )
  value(
    book.edit([
      { edit: 'setTable', name: 'Data', range: 'Sheet1!A1:C5' },
      { edit: 'addSheet', name: 'Summary' },
    ]),
  )
  return { book, host }
}
const pivot = {
  edit: 'setPivot',
  at: 'Summary!B2',
  source: 'Data',
  rows: 'Region',
  columns: 'Quarter',
  values: 'Sales',
  aggregate: 'sum',
} as const
it('S11 S02 groups duplicate and blank keys, refreshes across row insertion and heading rename, then undoes and reopens', () => {
  const { book, host } = budget()
  value(book.edit([pivot]))
  const target = value(book.range('Summary!B2:E7'))
  const amounts = () =>
    value(target.read()).cells.map((row) => row.map((cell) => (cell.state === 'empty' ? null : cell.value)))
  const first = [
    ['sum of Sales', 'Quarter', null, null],
    ['Region', 'Q1', 'Q2', 'Grand Total'],
    ['East', 16, null, 16],
    ['West', null, 5, 5],
    ['(blank)', null, 8, 8],
    ['Grand Total', 16, 13, 29],
  ]
  expect(amounts()).toEqual(first)
  expect(book.edit([{ edit: 'setCells', at: 'Summary!C3', values: [[77]] }])).toMatchObject({ refused: 'pivot' })
  value(book.edit([{ edit: 'insertRows', before: 'Sheet1!3', values: [['West', 'Q1', 11]] }]))
  value(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [['Area']] },
      { edit: 'setCells', at: 'Sheet1!C2', values: [[12]] },
    ]),
  )
  value(book.edit([{ edit: 'setPivot', at: pivot.at }]))
  expect(amounts()).toEqual([
    ['sum of Sales', 'Quarter', null, null],
    ['Area', 'Q1', 'Q2', 'Grand Total'],
    ['East', 16, null, 16],
    ['West', 11, 12, 23],
    ['(blank)', null, 8, 8],
    ['Grand Total', 27, 20, 47],
  ])
  const again = workbooks.open(value(book.save()), host)
  value(book.undo())
  expect(amounts()).toEqual(first)
  value(again.edit([{ edit: 'setPivot', at: pivot.at, remove: true }]))
  expect(value(value(again.range('Summary!E7')).read()).cells[0]?.[0]).toEqual({ state: 'empty' })
  value(again.undo())
  expect(value(value(again.range('Summary!E7')).read()).cells[0]?.[0]?.value).toBe(47)
  book.dispose()
  again.dispose()
})
it('S11 S05 preserves adjacent user content on creation and growing refresh', () => {
  const { book } = budget()
  value(book.edit([{ edit: 'setCells', at: 'Summary!E7', values: [[99]] }]))
  expect(book.edit([pivot])).toMatchObject({ refused: 'in_the_way' })
  value(book.undo())
  value(book.edit([pivot]))
  value(
    book.edit([
      { edit: 'setCells', at: 'Summary!C8', values: [[99]] },
      { edit: 'setCells', at: 'Sheet1!A6', values: [['North', 'Q2', 4]] },
    ]),
  )
  expect(book.edit([{ edit: 'setPivot', at: pivot.at }])).toMatchObject({ refused: 'in_the_way' })
  expect(value(value(book.range('Summary!C8')).read()).cells[0]?.[0]?.value).toBe(99)
  book.dispose()
})
it('S11 F02 exports shared native pivot caches, preserves both reports on return and omits caches from a values-only copy', () => {
  const { book, host } = budget()
  value(book.edit([pivot, { ...pivot, at: 'Summary!H2', aggregate: 'count' }]))
  const bytes = value(book.exportOffice()).bytes,
    pack = OfficePackage.open(bytes)
  const count = (file: OfficePackage, kind: string) =>
    file.paths.filter((p) => p.startsWith('xl/' + kind) && p.endsWith('.xml')).length
  expect(count(pack, 'pivotCache/pivotCacheDefinition')).toBe(1)
  expect(count(pack, 'pivotCache/pivotCacheRecords')).toBe(1)
  expect(count(pack, 'pivotTables/pivotTable')).toBe(2)
  expect(pack.text('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('name="Data"')
  expect(pack.text('xl/pivotCache/pivotCacheRecords1.xml')).toContain('count="4"')
  expect(pack.text('xl/pivotTables/pivotTable1.xml')).toContain('ref="B2:E7"')
  expect(pack.text('xl/pivotTables/pivotTable1.xml')).toContain('firstDataRow="2"')
  expect(pack.text('xl/pivotTables/pivotTable2.xml')).toContain('subtotal="count"')
  expect(count(OfficePackage.open(value(book.exportOffice('numbers')).bytes), 'pivotCache/')).toBe(0)
  const opened = value(workbooks.importOffice(bytes, 'Report.xlsx', host))
  expect(value(value(opened.range('Summary!E7')).read()).cells[0]?.[0]?.value).toBe(29)
  expect(opened.edit([{ edit: 'setCells', at: 'Summary!C3', values: [[0]] }])).toMatchObject({ refused: 'pivot' })
  const copy = OfficePackage.open(value(opened.exportOffice()).bytes)
  expect(count(copy, 'pivotCache/pivotCacheDefinition')).toBe(1)
  expect(count(copy, 'pivotTables/pivotTable')).toBe(2)
  opened.dispose()
  book.dispose()
})
it('S11 F02 marks changed amounts and dimensions stale, prevents inconsistent native caches and restores on undo or refresh', () => {
  const { book, host } = budget()
  value(book.edit([pivot]))
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!C2', values: [[12]] }]))
  expect(book.exportOffice()).toMatchObject({ refused: 'unconfirmed' })
  const next = workbooks.open(value(book.save()), host)
  expect(value(next.pivots())).toEqual([
    {
      at: 'Summary!B2',
      source: 'Data',
      rows: 'Region',
      columns: 'Quarter',
      values: 'Sales',
      aggregate: 'sum',
      state: 'stale',
    },
  ])
  expect(next.exportOffice('refresh')).toMatchObject({ refused: 'unconfirmed' })
  expect(
    OfficePackage.open(value(next.exportOffice('numbers')).bytes).paths.some((p) => p.startsWith('xl/pivot')),
  ).toBe(false)
  value(book.undo())
  expect(value(book.pivots())[0]?.state).toBe('current')
  value(next.edit([{ edit: 'setPivot', at: pivot.at }]))
  expect(value(next.pivots())[0]?.state).toBe('current')
  expect(OfficePackage.open(value(next.exportOffice()).bytes).text('xl/pivotCache/pivotCacheRecords1.xml')).toContain(
    'count="4"',
  )
  value(next.edit([{ edit: 'setCells', at: 'Sheet1!A3', values: [['North']] }]))
  expect(next.exportOffice()).toMatchObject({ refused: 'unconfirmed' })
  next.dispose()
  expect(next.pivots()).toMatchObject({ refused: 'deleted' })
  book.dispose()
})
it('S11 L05 follows individual pivot contributions through pagination and stable row IDs, refusing an old cursor or a stale result', () => {
  const { book } = budget()
  value(book.edit([pivot]))
  const page = value(book.pivotRows('Summary!C4', { limit: 1 }))
  expect(page.rows.map((item) => item.place)).toEqual(['Sheet1!C3'])
  expect(page.total).toBe(2)
  if (page.next === undefined) throw new Error('Expected another source row')
  const second = value(book.pivotRows('Summary!C4', { after: page.next }))
  expect(second.rows.map((item) => item.place)).toEqual(['Sheet1!C4'])
  expect(value(book.pivotRows('Summary!E7')).total).toBe(4)
  expect(value(book.pivotRows('Summary!D4')).total).toBe(0)
  expect(book.pivotRows('Summary!B2')).toMatchObject({ refused: 'invalid' })
  value(book.edit([{ edit: 'insertRows', before: 'Sheet1!3', values: [['West', 'Q1', 11]] }]))
  expect(book.pivotRows('Summary!C4', { after: page.next })).toMatchObject({ refused: 'changed_since' })
  expect(book.pivotRows('Summary!C4')).toMatchObject({ refused: 'unconfirmed' })
  value(book.edit([{ edit: 'setPivot', at: pivot.at }]))
  const current = value(book.pivotRows('Summary!C4'))
  expect(current.rows.map((item) => item.place)).toEqual(['Sheet1!C4', 'Sheet1!C5'])
  expect(current.rows.map((item) => item.row)).toEqual([page.rows[0]?.row, second.rows[0]?.row])
  book.dispose()
})
it('L05 S11 traces a grand total to its members without marking the derived numbers as typed', () => {
  const { book } = budget()
  value(book.edit([pivot]))
  const reader = openSnapshot(value(book.save()))
  const trace = (after?: string) =>
    value(readSheet(reader, { what: 'trace', place: 'Summary!E7', after, limit: 2, role: 'owner' }))
  const start = trace(),
    middle = trace(start.next),
    end = trace(middle.next)
  expect([start, middle, end].flatMap((p) => p.sources?.map((step) => step.place) ?? [])).toEqual([
    'Summary!E7',
    'Sheet1!C2',
    'Sheet1!C3',
    'Sheet1!C4',
    'Sheet1!C5',
  ])
  expect(end.complete).toBe(true)
  const untraced = value(
    readSheet(reader, {
      what: 'trace',
      only: 'no_source',
      place: 'Summary',
      after: undefined,
      limit: 50,
      role: 'owner',
    }),
  )
  expect(untraced.sources).toEqual([])
  book.dispose()
})
it('S11 F02 refuses a native export when blank and literal blank labels cannot share a cache', () => {
  const { book } = budget()
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!A3', values: [['(blank)']] }, pivot]))
  expect(book.exportOffice()).toMatchObject({ refused: 'unsupported' })
  expect(value(book.pivots())[0]?.nativeProblem).toContain('blank')
  value(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A3', values: [['East']] },
      { edit: 'setPivot', at: pivot.at },
    ]),
  )
  expect(value(book.exportOffice()).bytes.length).toBeGreaterThan(0)
  book.dispose()
})
it('S11 F02 reopens an editable pair, refreshes both, then removes each native definition without dangling references', () => {
  const { book, host } = budget()
  value(book.edit([pivot, { ...pivot, at: 'Summary!H2', aggregate: 'count' }]))
  const bytes = value(book.exportOffice()).bytes
  const returned = value(workbooks.importOffice(bytes, 'Two.xlsx', host))
  expect(value(returned.pivots())).toHaveLength(2)
  value(
    returned.edit([
      { edit: 'setCells', at: 'Sheet1!C2', values: [[20]] },
      { edit: 'setPivot', at: pivot.at },
      { edit: 'setPivot', at: 'Summary!H2' },
    ]),
  )
  const second = value(workbooks.importOffice(value(returned.exportOffice()).bytes, 'Refreshed.xlsx', host))
  expect(value(second.pivots())).toHaveLength(2)
  expect(value(value(second.range('Summary!E7')).read()).cells[0]?.[0]?.value).toBe(44)
  value(
    second.edit([
      { edit: 'setPivot', at: pivot.at, remove: true },
      { edit: 'setPivot', at: 'Summary!H2', remove: true },
    ]),
  )
  const none = OfficePackage.open(value(second.exportOffice()).bytes)
  expect(none.paths.filter((p) => p.startsWith('xl/pivot'))).toEqual([])
  expect(none.text('xl/workbook.xml')).not.toContain('pivotCaches')
  const foreign = OfficePackage.open(bytes),
    path = 'xl/pivotTables/pivotTable1.xml'
  foreign.setBytes(
    path,
    new TextEncoder().encode(foreign.text(path)?.replace('<location ', '<location custom="unowned" ')),
  )
  const preserved = value(workbooks.importOffice(foreign.save(1), 'Foreign.xlsx', host))
  expect(value(preserved.pivots())).toEqual([])
  expect(preserved.edit([{ edit: 'setCells', at: 'Summary!C4', values: [[4]] }])).toMatchObject({ refused: 'pivot' })
  expect(OfficePackage.open(value(preserved.exportOffice()).bytes).text(path)).toContain('custom="unowned"')
  for (const session of [book, returned, second, preserved]) session.dispose()
})
it('S11 groups dates by year and quarter, orders by subtotal and keeps drill-through aligned on refresh and undo', () => {
  const { book, host } = budget()
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!B2', values: [[45292], [45383], [45412], [45658]] }]))
  value(book.edit([{ ...pivot, columnDates: 'quarter', rowOrder: 'largest' }]))
  const amounts = () =>
    value(value(book.range('Summary!B3:F7')).read()).cells.map((line) =>
      line.map((cell) => (cell.state === 'empty' ? null : cell.value)),
    )
  expect(amounts()).toEqual([
    ['Region', '2024 Q1', '2024 Q2', '2025 Q1', 'Grand Total'],
    ['East', null, 16, null, 16],
    ['(blank)', null, null, 8, 8],
    ['West', 5, null, null, 5],
    ['Grand Total', 5, 16, 8, 29],
  ])
  expect(value(book.pivotRows('Summary!D4')).rows.map((row) => row.place)).toEqual(['Sheet1!C3', 'Sheet1!C4'])
  expect(value(book.exportOffice())).toMatchObject({ ending: 'xlsx' })
  const restored = workbooks.open(value(book.save()), host)
  expect(value(restored.pivots())[0]).toMatchObject({ columnDates: 'quarter', rowOrder: 'largest', state: 'current' })
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!C2', values: [[19]] }]))
  value(book.edit([{ edit: 'setPivot', at: pivot.at }]))
  expect(amounts()[1]).toEqual(['West', 19, null, null, 19])
  value(book.undo())
  expect(amounts()[1]?.[0]).toBe('East')
  value(restored.edit([{ edit: 'setPivot', at: pivot.at, columnDates: 'year', rowOrder: 'smallest' }]))
  expect(value(restored.pivotRows('Summary!C4')).rows[0]?.place).toBe('Sheet1!C2')
  expect(restored.edit([{ edit: 'setPivot', at: pivot.at, rowDates: 'month' }])).toMatchObject({ refused: 'invalid' })
  restored.dispose()
  book.dispose()
})
it('S11 L05 computes shares, cumulative sums and tied ranks after filtering and traces the operands of each result', () => {
  const { book, host } = budget()
  value(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A2',
        values: [
          ['West', 'Q2', 16],
          ['East', 'Q1', 7],
          ['East', 'Q2', 9],
          ['North', 'Q1', 8],
        ],
      },
    ]),
  )
  const read = () =>
    value(value(book.range('Summary!C4:E7')).read()).cells.map((line) =>
      line.map((cell) => (cell.state === 'empty' ? null : cell.value)),
    )
  value(book.edit([{ ...pivot, showAs: 'rank' }]))
  expect(read()).toEqual([
    [2, 2, 1],
    [1, null, 3],
    [null, 1, 1],
    [null, null, null],
  ])
  expect(value(book.pivotRows('Summary!E4')).total).toBe(4)
  const change = { edit: 'setPivot', at: pivot.at } as const
  value(book.edit([{ ...change, showAs: 'runningTotal' }]))
  expect(read()).toEqual([
    [7, 16, 16],
    [8, 8, 8],
    [null, 16, 16],
    [15, 40, 40],
  ])
  expect(value(book.pivotRows('Summary!D4')).rows.map((r) => r.place)).toEqual(['Sheet1!C3', 'Sheet1!C4'])
  value(book.edit([{ ...change, showAs: 'shareOfRow' }]))
  expect(read()[0]).toEqual([7 / 16, 9 / 16, 1])
  expect(value(book.pivotRows('Summary!C4')).total).toBe(2)
  value(book.edit([{ ...change, showAs: 'shareOfColumn' }]))
  expect(read()[0]).toEqual([7 / 15, 9 / 25, 16 / 40])
  value(book.edit([{ ...change, showAs: 'shareOfTotal', filter: { field: 'Region', members: ['East', 'WEST'] } }]))
  expect(read()[0]).toEqual([7 / 32, 9 / 32, 0.5])
  expect(value(book.pivotRows('Summary!C4')).total).toBe(3)
  const restored = workbooks.open(value(book.save()), host)
  expect(value(restored.pivots())[0]).toMatchObject({
    showAs: 'shareOfTotal',
    filter: { field: 'Region', members: ['East', 'WEST'] },
    state: 'current',
  })
  expect(restored.exportOffice()).toMatchObject({ refused: 'unsupported' })
  value(book.edit([{ ...change, showAs: 'rank' }]))
  expect(read().slice(0, 2)).toEqual([
    [1, 2, 1],
    [null, 1, 1],
  ])
  value(book.edit([{ ...change, showAs: 'value', filter: null }]))
  expect(read()[3]).toEqual([15, 25, 40])
  value(book.undo())
  expect(read()[0]).toEqual([1, 2, 1])
  restored.dispose()
  book.dispose()
})
it('S11 compares typed members without converting text and handles zero denominators', () => {
  const { book } = budget()
  value(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A2',
        values: [
          [1, 'Q1', 5],
          ['1', 'Q1', 8],
          [1, 'Q2', -5],
          [null, 'Q1', 18],
        ],
      },
    ]),
  )
  value(book.edit([{ ...pivot, showAs: 'shareOfRow', filter: { field: 'Region', members: [1] } }]))
  expect(value(book.pivotRows('Summary!C4')).total).toBe(2)
  expect(value(value(book.range('Summary!C4')).read()).cells[0]?.[0]?.error).toBe('#DIV/0!')
  book.dispose()
})
it('S11 L05 narrows a date interval across a year boundary, includes the final afternoon and tracks the column after renaming', () => {
  const { book, host } = budget()
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!B2', values: [[45656], [45657], [45658.75], [45659]] }]))
  const window = { field: 'Quarter', from: '2024-12-31', through: '2025-01-01' }
  value(book.edit([{ ...pivot, columnDates: 'quarter', dateWindow: window }]))
  expect(value(book.pivotRows('Summary!E5')).rows.map((row) => row.place)).toEqual(['Sheet1!C3', 'Sheet1!C4'])
  expect(value(value(book.range('Summary!E5')).read()).cells[0]?.[0]?.value).toBe(16)
  value(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!B1', values: [['Date']] },
      { edit: 'setPivot', at: pivot.at },
    ]),
  )
  const again = workbooks.open(value(book.save()), host)
  expect(value(again.pivots())[0]?.dateWindow).toEqual({ ...window, field: 'Date' })
  expect(
    again.edit([{ edit: 'setPivot', at: pivot.at, dateWindow: { ...window, field: 'Date', from: '2025-01-02' } }]),
  ).toMatchObject({ refused: 'invalid' })
  value(again.edit([{ edit: 'setPivot', at: pivot.at, dateWindow: null }]))
  expect(value(again.pivotRows('Summary!E7')).total).toBe(4)
  value(again.undo())
  expect(value(again.pivotRows('Summary!E5')).total).toBe(2)
  book.dispose()
  again.dispose()
})
it('S11 S13 shares a selection across sheets and a range chart through refresh, undo, reopen and clear', () => {
  const { book, host } = budget()
  const at = 'Sheet1!F1'
  value(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A2',
        values: [
          ['West', 'Q2', 5],
          ['East', 'Q1', 7],
          ['East', 'Q2', 9],
          ['West', 'Q1', 8],
        ],
      },
    ]),
  )
  value(book.edit([pivot, { ...pivot, at, aggregate: 'count', filtersFrom: pivot.at }]))
  value(
    book.edit([
      { edit: 'addChart', on: 'Summary!B10', kind: 'column', title: 'Sales', data: { range: 'Summary!B3:D5' } },
    ]),
  )
  const chart = () => {
    const reader = openSnapshot(value(book.save()))
    const entries = (place?: string) =>
      value(readSheet(reader, { what: 'outline', place, role: 'owner', limit: 50, after: undefined })).outline
    return entries(entries()?.find((item) => item.title.startsWith('Chart '))?.id)?.[0]?.title
  }
  const total = () => value(value(book.range('Sheet1!I4')).read()).cells[0]?.[0]?.value
  expect(chart()).toContain('East | 7 | 9')
  const change = { edit: 'setPivot' as const, at: pivot.at, filter: { field: 'Region', members: ['West'] } }
  value(book.edit([change]))
  expect(chart()).toContain('West | 8 | 5')
  expect(chart()).not.toContain('East')
  expect(total()).toBe(2)
  expect(value(book.pivotRows('Sheet1!I4')).rows.map((row) => row.place)).toEqual(['Sheet1!C2', 'Sheet1!C5'])
  const again = workbooks.open(value(book.save()), host)
  expect(value(again.pivots()).find((item) => item.at === at)).toMatchObject({
    filtersFrom: pivot.at,
    filter: change.filter,
    state: 'current',
  })
  expect(again.edit([{ edit: 'setPivot', at: pivot.at, remove: true }])).toMatchObject({ refused: 'in_the_way' })
  expect(again.edit([{ edit: 'setPivot', at: pivot.at, filtersFrom: at }])).toMatchObject({ refused: 'invalid' })
  expect(again.edit([{ edit: 'setPivot', at, filter: null }])).toMatchObject({ refused: 'invalid' })
  value(again.edit([{ edit: 'setCells', at: 'Sheet1!I5', values: [[999]] }]))
  const clear = { ...change, filter: null }
  expect(again.edit([clear])).toMatchObject({ refused: 'in_the_way' })
  expect(value(again.pivotRows('Summary!E5')).total).toBe(2)
  value(again.undo())
  value(again.edit([clear]))
  expect(value(again.pivotRows('Sheet1!I5')).total).toBe(4)
  value(book.undo())
  expect(chart()).toContain('East | 7 | 9')
  expect(value(book.pivotRows('Sheet1!I5')).total).toBe(4)
  value(book.edit([{ edit: 'setPivot', at, filtersFrom: null }, change]))
  expect(value(book.pivotRows('Sheet1!I5')).total).toBe(4)
  again.dispose()
  book.dispose()
})
it('S11 L05 calculates per row or independently over each subtotal and traces both inputs', () => {
  const { book, host } = budget()
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!D1', values: [['Cost'], [3], [2], [7], [4]] }]))
  const expression = { name: 'Margin', scope: 'group' as const, formula: '([Sales]-[Cost])/[Sales]' }
  const update = { edit: 'setPivot' as const, at: pivot.at }
  value(book.edit([{ ...pivot, expression }]))
  const amounts = () =>
    value(value(book.range('Summary!C4:E7')).read()).cells.map((line) => line.map((cell) => cell.value ?? null))
  expect(amounts()).toEqual([
    [7 / 16, null, 7 / 16],
    [null, 2 / 5, 2 / 5],
    [null, 4 / 8, 4 / 8],
    [7 / 16, 6 / 13, 13 / 29],
  ])
  const trace = value(
    readSheet(openSnapshot(value(book.save())), {
      what: 'trace',
      place: 'Summary!C4',
      after: undefined,
      limit: 20,
      role: 'owner',
    }),
  )
  expect(trace.sources?.map((item) => item.place)).toEqual([
    'Summary!C4',
    'Sheet1!C3',
    'Sheet1!D3',
    'Sheet1!C4',
    'Sheet1!D4',
  ])
  expect(book.edit([{ ...update, expression: { ...expression, formula: '[Margin]*2' } }])).toMatchObject({
    refused: 'invalid',
  })
  expect(book.edit([{ ...update, expression: { ...expression, formula: 'SUM(A1:A4)' } }])).toMatchObject({
    refused: 'invalid',
  })
  value(book.edit([{ ...update, expression: { ...expression, scope: 'row' } }]))
  expect(amounts()[0]?.[0]).toBeCloseTo(5 / 7 + 2 / 9)
  expect(amounts()[3]?.[2]).toBeCloseTo(5 / 7 + 2 / 9 + 2 / 5 + 4 / 8)
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!D1', values: [['Expense'], [4]] }]))
  expect(value(book.pivots())[0]?.state).toBe('stale')
  value(book.edit([update]))
  const again = workbooks.open(value(book.save()), host)
  expect(value(again.pivots())[0]?.expression?.formula).toContain('[Expense]')
  expect(value(again.pivots())[0]?.state).toBe('current')
  expect(again.exportOffice()).toMatchObject({ refused: 'unsupported' })
  value(book.edit([{ ...update, expression: null }]))
  expect(amounts()[3]?.[2]).toBe(29)
  value(book.undo())
  expect(amounts()[3]?.[2]).toBeCloseTo(5 / 7 + 2 / 9 + 1 / 5 + 4 / 8)
  book.dispose()
  again.dispose()
})
it('S11 S13 resizes a chart across changing pivot series and categories without plotting totals', () => {
  const { book, host } = budget()
  value(
    book.edit([
      pivot,
      {
        edit: 'addChart',
        name: 'Trend',
        on: 'Summary!H1',
        kind: 'column',
        title: 'Sales',
        data: { range: 'Summary!B3:D6' },
      },
    ]),
  )
  const refresh = { edit: 'setPivot' as const, at: pivot.at }
  value(book.edit([{ ...refresh, chart: 'Summary!Trend' }]))
  const title = (current: typeof book) =>
    value(
      readSheet(openSnapshot(value(current.save())), {
        what: 'outline',
        place: 'Summary!Trend',
        role: 'owner',
        limit: 10,
        after: undefined,
      }),
    ).outline?.[0]?.title
  expect(book.edit([{ edit: 'deleteShapes', shapes: ['Summary!Trend'] }])).toMatchObject({ refused: 'not_allowed' })
  expect(book.edit([{ edit: 'setChartData', chart: 'Summary!Trend', data: { range: 'Summary!B3:C4' } }])).toMatchObject(
    { refused: 'invalid' },
  )
  expect(book.edit([{ ...pivot, at: 'Summary!B11', chart: 'Summary!Trend' }])).toMatchObject({ refused: 'invalid' })
  const before = title(book)
  expect(before).toContain('West |')
  expect(before).not.toContain('Grand Total')
  value(book.edit([{ ...refresh, rows: 'Quarter', columns: 'Region' }]))
  expect(title(book)).toContain('Q1 | 16')
  expect(title(book)).toContain('Q2 |')
  expect(title(book)).not.toContain('Grand Total')
  value(book.undo())
  expect(title(book)).toEqual(before)
  value(book.edit([{ ...refresh, filter: { field: 'Region', members: ['East'] } }]))
  const narrowed = title(book)
  expect(narrowed).toContain('East | 16')
  for (const absent of ['West', 'Q2', 'Grand Total', '(blank)']) expect(narrowed).not.toContain(absent)
  const again = workbooks.open(value(book.save()), host)
  expect(value(again.pivots())[0]?.chart).toBe('Summary!Trend')
  value(
    again.edit([
      { edit: 'setCells', at: 'Sheet1!A6', values: [['North', 'Q3', 23]] },
      { ...refresh, filter: null },
    ]),
  )
  const after = title(again)
  expect(after).toContain('North |')
  expect(after).toContain('Q3')
  expect(after).toContain('23')
  expect(after).not.toContain('Grand Total')
  expect(again.exportOffice()).toMatchObject({ refused: 'unsupported' })
  value(again.undo())
  expect(title(again)).toEqual(narrowed)
  value(book.undo())
  expect(title(book)).toEqual(before)
  value(book.edit([{ ...refresh, chart: null }]))
  expect(value(book.pivots())[0]?.chart).toBeUndefined()
  expect(title(book)).toEqual(before)
  book.dispose()
  again.dispose()
})

it('S18 S11 refuses all linked outputs when a second sheet disallows pivot changes', () => {
  const { book } = budget()
  const at = 'Sheet1!F1',
    change = { edit: 'setPivot' as const, at: pivot.at, filter: { field: 'Region', members: ['West'] } }
  value(book.edit([pivot, { ...pivot, at, aggregate: 'count', filtersFrom: pivot.at }]))
  value(book.edit([{ edit: 'protectSheet', sheet: 'Sheet1', on: true, editable: 'Sheet1!F1:M12' }]))
  const before = value(book.pivots()),
    revision = book.revision
  expect(book.edit([change])).toHaveProperty('refused', 'not_allowed')
  expect(value(book.pivots())).toEqual(before)
  expect(book.revision).toBe(revision)
  value(book.edit([{ edit: 'protectSheet', sheet: 'Sheet1', on: true, allowed: ['pivotTables'] }]))
  value(book.edit([change]))
  expect(value(book.pivots()).find((item) => item.at === at)?.filter).toEqual(change.filter)
})

it('S11 moves overlapping and cross-sheet reports with their filter consumers and rolls back collisions', () => {
  const { book, host } = budget(),
    at = 'Sheet1!F1'
  value(book.edit([pivot, { ...pivot, at, aggregate: 'count', filtersFrom: pivot.at }]))
  const move = { edit: 'setPivot' as const, at: pivot.at, moveTo: 'Summary!C3' }
  value(book.edit([move]))
  const cell = (place: string) => value(value(book.range(place)).read()).cells[0]?.[0]
  expect(cell('Summary!B2')).toEqual({ state: 'empty' })
  expect(cell('Summary!F8')?.value).toBe(29)
  expect(value(book.pivots()).find((p) => p.at === at)?.filtersFrom).toBe(move.moveTo)
  const change = { ...move, at: move.moveTo, moveTo: 'Sheet1!A2' },
    before = book.revision
  expect(book.edit([change])).toHaveProperty('refused')
  expect(book.revision).toBe(before)
  expect(cell('Summary!F8')?.value).toBe(29)
  value(book.edit([{ ...change, moveTo: 'Sheet1!L2' }]))
  expect(cell('Summary!F8')).toEqual({ state: 'empty' })
  expect(cell('Sheet1!O7')?.value).toBe(29)
  const again = workbooks.open(value(book.save()), host)
  expect(value(again.pivots()).find((p) => p.at === at)?.filtersFrom).toBe('Sheet1!L2')
  value(again.edit([{ edit: 'setPivot', at: 'Sheet1!L2', filter: { field: 'Region', members: ['East'] } }]))
  expect(value(again.pivots()).find((p) => p.at === at)?.filter?.members).toEqual(['East'])
  value(book.undo())
  expect(cell('Summary!F8')?.value).toBe(29)
  expect(cell('Sheet1!O7')).toEqual({ state: 'empty' })
  value(book.undo())
  expect(cell('Summary!E7')?.value).toBe(29)
  expect(value(book.pivots()).find((p) => p.at === at)?.filtersFrom).toBe(pivot.at)
})
