import { Schema } from 'effect'
import { unpackFiles } from '@office/ooxml'
import { readFile } from 'node:fs/promises'
import { Address, Amount, ArtifactId, isRefusal, type Context, type Refusal } from '@office/core'
import { loadFonts } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'

const host = () => {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-19T09:00:00.000Z',
      author: 'local',
      ids: { next: () => `place${++next}` },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
it('U01 S10 edits a named range, renders the result, reopens Office bytes and undoes one batch', async () => {
  const session = workbooks.create('Budget', host()),
    changes: string[] = []
  const stop = session.onChange((event) => {
    changes.push(`${event.kind} ${event.revision}`)
  })
  success(
    session.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [[2, 3, '=A1*B1']] },
      { edit: 'setName', name: 'Inputs', means: 'Sheet1!A1:B1' },
    ]),
  )
  const inputs = success(session.range('Inputs')),
    total = success(session.range('Sheet1!C1'))
  expect(success(total.read()).cells).toMatchObject([[{ value: 6 }]])
  success(inputs.set([[5, 7]]))
  expect(success(total.read()).cells).toMatchObject([[{ value: 35 }]])
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  expect(success(total.pages(fonts)).page(0)).toBeDefined()
  const file = success(session.exportOffice()),
    copy = success(workbooks.importOffice(file.bytes, 'Budget.xlsx', host()))
  expect(success(success(copy.range('Sheet1!C1')).read()).cells).toMatchObject([[{ value: 35 }]])
  success(session.undo())
  expect(success(total.read()).cells).toMatchObject([[{ value: 6 }]])
  success(session.redo())
  expect(success(total.read()).cells).toMatchObject([[{ value: 35 }]])
  stop()
  session.dispose()
  session.dispose()
  expect(changes).toEqual(['edit 1', 'edit 2', 'undo 3', 'redo 4'])
  expect(inputs.read()).toMatchObject({ refused: 'deleted' })
  copy.dispose()
})
it('S02 S03 follows inserted rows, refuses removed targets and rolls back a failed batch', () => {
  const session = workbooks.create('Revenue', host())
  success(session.edit([{ edit: 'setCells', at: 'Sheet1!B3', values: [[9]] }]))
  const cell = success(session.range('Sheet1!B3')),
    before = success(session.save())
  expect(
    session.edit([
      { edit: 'setCells', at: 'Sheet1!B3', values: [[10]] },
      { edit: 'setCells', at: 'Gone!A1', values: [[12]] },
    ]),
  ).toHaveProperty('refused')
  expect(success(cell.read()).cells).toMatchObject([[{ value: 9 }]])
  expect(cell.set([[10, 11]])).toHaveProperty('refused')
  success(session.edit([{ edit: 'insertRows', before: 'Sheet1!2', count: 1 }]))
  expect(success(cell.read()).range).toBe('Sheet1!B4')
  expect(success(session.objects(cell.place)).objects).toMatchObject([
    { id: cell.place, place: 'Sheet1!B4', numberFormat: 'General', cell: { value: 9 } },
  ])
  expect(success(session.compare(before)).revision).toBe(2)
  success(session.edit([{ edit: 'deleteRows', rows: 'Sheet1!4:4' }]))
  expect(cell.set([[77]])).toMatchObject({ refused: 'deleted' })
  success(session.undo())
  expect(success(cell.read()).cells).toMatchObject([[{ value: 9 }]])
  session.dispose()
})
it('U01 drops unsubscribed handlers across repeated mounts and announces disposal exactly once', () => {
  const session = workbooks.create('Reopen', host()),
    events: string[] = []
  for (let mount = 0; mount < 40; mount++) {
    const stop = session.onChange((event) => {
      events.push(event.kind)
    })
    success(session.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[mount]] }]))
    stop()
    stop()
    expect(events).toHaveLength(mount + 1)
  }
  session.onChange((event) => {
    events.push(event.kind)
  })
  session.dispose()
  session.dispose()
  expect(events.filter((kind) => kind === 'disposed')).toEqual(['disposed'])
  expect(session.undo()).toMatchObject({ refused: 'deleted' })
  expect(session.save()).toMatchObject({ refused: 'deleted' })
})
it('N05 S10 recalculates selected, expanded and wrapped arrays from an exported workbook', () => {
  const session = workbooks.create('Array report', host())
  success(
    session.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 2],
          [3, 4],
          [5, 6],
        ],
      },
    ]),
  )
  success(
    session.edit([
      { edit: 'setCells', at: 'Sheet1!D1', values: [['=EXPAND(CHOOSEROWS(CHOOSECOLS(A1:B3,2,1),-1,1),3,2,0)']] },
      { edit: 'setCells', at: 'Sheet1!G1', values: [['=WRAPCOLS(TOCOL(WRAPROWS(B1:B3,2,0)),2)']] },
    ]),
  )
  const cells = (book: typeof session, address: string) =>
    success(success(book.range(address)).read()).cells.map((line) => line.map((cell) => cell.value))
  expect(cells(session, 'Sheet1!D1:E3')).toEqual([
    [6, 5],
    [2, 1],
    [0, 0],
  ])
  const copy = success(workbooks.importOffice(success(session.exportOffice()).bytes, 'Report.xlsx', host()))
  expect(cells(copy, 'Sheet1!G1:H2')).toEqual([
    [2, 6],
    [4, 0],
  ])
  success(copy.edit([{ edit: 'setCells', at: 'Sheet1!B3', values: [[16]] }]))
  expect(cells(copy, 'Sheet1!D1:E3')).toEqual([
    [16, 5],
    [2, 1],
    [0, 0],
  ])
  expect(cells(copy, 'Sheet1!G1:H2')).toEqual([
    [2, 16],
    [4, 0],
  ])
  copy.dispose()
  session.dispose()
})
it('S11 S13 builds a linked dashboard from a blank workbook and verifies the margin in the agent guide', () => {
  const book = workbooks.create('Dashboard', host())
  const result = book.edit([
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['Region', 'Quarter', 'Sales', 'Cost'],
        ['North', 'Q1', 12, 8],
        ['North', 'Q2', 14, 9],
        ['South', 'Q1', 10, 7],
        ['South', 'Q2', 15, 10],
      ],
    },
    { edit: 'setTable', name: 'Deals', range: 'Sheet1!A1:D5' },
    { edit: 'setPivot', at: 'Sheet1!F1', source: 'Deals', rows: 'Region', columns: 'Quarter', values: 'Sales' },
    {
      edit: 'setPivot',
      at: 'Sheet1!K1',
      source: 'Deals',
      rows: 'Region',
      columns: 'Quarter',
      values: 'Sales',
      aggregate: 'count',
      filtersFrom: 'Sheet1!F1',
    },
    { edit: 'addChart', on: 'Sheet1!F8', kind: 'column', name: 'Trend', data: { range: 'Sheet1!F2:H4' } },
    { edit: 'setPivot', at: 'Sheet1!F1', chart: 'Sheet1!Trend' },
  ])
  success(result)
  const changed = book.edit([
    {
      edit: 'setPivot',
      at: 'Sheet1!F1',
      filter: { field: 'Region', members: ['North'] },
      expression: { name: 'Margin', formula: '([Sales]-[Cost])/[Sales]', scope: 'group' },
    },
  ])
  success(changed)
  const cell = (at: string) => success(success(book.range(at)).read()).cells[0]?.[0]?.value
  expect(cell('Sheet1!I4')).toBeCloseTo(9 / 26)
  expect(cell('Sheet1!N4')).toBe(2)
  expect(success(book.pivotRows('Sheet1!I4')).total).toBe(2)
  expect(success(book.exportOffice('numbers')).bytes.length).toBeGreaterThan(0)
  success(book.undo())
  expect(cell('Sheet1!I5')).toBe(51)
  book.dispose()
})
it('N05 S10 keeps a seeded matrix stable between redraws, restores the sequence on undo and exports its formula', () => {
  const book = workbooks.create('Generated', host())
  const seed = { edit: 'setCalculation', seed: 37 } as const
  success(book.edit([seed, { edit: 'setCells', at: 'Sheet1!A1', values: [['=RANDARRAY(2,3)']] }]))
  const read = (session: typeof book) =>
    success(success(session.range('Sheet1!A1:C2')).read())
      .cells.flat()
      .map((cell) => cell.value)
  const before = read(book)
  expect(before.every((n) => typeof n === 'number' && n >= 0 && n < 1)).toBe(true)
  success(book.recalculate(true))
  expect(read(book)).not.toEqual(before)
  success(book.undo())
  expect(read(book)).toEqual(before)
  success(book.edit([{ ...seed, seed: 81 }]))
  expect(read(book)).not.toEqual(before)
  success(book.edit([seed]))
  expect(read(book)).toEqual(before)
  const copy = success(workbooks.importOffice(success(book.exportOffice()).bytes, 'Generated.xlsx', host()))
  expect(success(success(copy.range('Sheet1!A1')).read()).cells[0]?.[0]?.formula).toBe('=RANDARRAY(2,3)')
  expect(read(copy)).toEqual(before)
  success(copy.edit([seed]))
  expect(read(copy)).toEqual(before)
  copy.dispose()
  book.dispose()
})
it('N05 S10 creates, reopens and replaces a fixed array as one region and refuses a partial change', () => {
  const book = workbooks.create('Array', host())
  const fixed = { edit: 'setArrayFormula', range: 'Sheet1!C1:D2', formula: '=A1:B2*2' } as const
  success(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 2],
          [3, 4],
        ],
      },
    ]),
  )
  expect(book.edit([{ ...fixed, range: 'Sheet1!A1:B2' }])).toMatchObject({ refused: 'would_cover' })
  expect(book.edit([{ ...fixed, range: 'Sheet1!A1:XFD1048576' }])).toMatchObject({ refused: 'invalid' })
  success(book.edit([fixed]))
  const read = (session: typeof book) =>
    success(success(session.range(fixed.range)).read()).cells.map((line) => line.map((cell) => cell.value))
  expect(read(book)).toEqual([
    [2, 4],
    [6, 8],
  ])
  const copy = success(workbooks.importOffice(success(book.exportOffice()).bytes, 'Fixed.xlsx', host()))
  expect(read(copy)).toEqual(read(book))
  expect(copy.edit([{ edit: 'setCells', at: 'Sheet1!D2', values: [[9]] }])).toMatchObject({ refused: 'part_of_array' })
  expect(copy.edit([{ ...fixed, range: 'Sheet1!C1:D1' }])).toMatchObject({ refused: 'part_of_array' })
  success(copy.edit([{ ...fixed, formula: '=A1:B2*5' }]))
  expect(read(copy)).toEqual([
    [5, 10],
    [15, 20],
  ])
  success(copy.undo())
  expect(read(copy)).toEqual(read(book))
  success(copy.edit([{ edit: 'setCells', at: 'Sheet1!B2', values: [[10]] }]))
  expect(read(copy)).toEqual([
    [2, 4],
    [6, 20],
  ])
  copy.dispose()
  book.dispose()
})
it('C05 U01 refuses empty actions with the same invalid result as the service and leaves history alone', () => {
  const session = workbooks.create('Empty', host())
  for (const reply of [session.edit([]), session.undo(), session.redo()])
    expect(reply).toMatchObject({ refused: 'invalid' })
  expect(session.revision).toBe(0)
  session.dispose()
})

it('U01 N05 S02 calculates a versioned function over a query spill in Node and recalculates the XLSX copy', () => {
  const session = workbooks.create('Revenue', host())
  success(
    session.edit([
      {
        edit: 'setName',
        name: 'AO_Sales_Gross_v1',
        means: '=ROUND(price*units,2)',
        signature: {
          package: 'Sales',
          version: 1,
          parameters: [
            { name: 'price', type: 'number' },
            { name: 'units', type: 'number' },
          ],
          returns: 'number',
        },
      },
    ]),
  )
  success(
    session.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['West', 2],
          ['East', 1],
          ['West', 1],
        ],
      },
      {
        edit: 'setCells',
        at: 'Sheet1!D1',
        values: [
          ['=QUERY(A1:B3,"select A,sum(B) group by A order by sum(B) desc")', null, '=AO_Sales_Gross_v1(7.25,E1)'],
        ],
      },
    ]),
  )
  const result = success(session.range('Sheet1!D1:F1'))
  const expected = [[{ value: 'West' }, { value: 3 }, { value: 21.75 }]]
  expect(success(result.read()).cells).toMatchObject(expected)
  const copy = success(workbooks.importOffice(success(session.exportOffice()).bytes, 'Revenue.xlsx', host()))
  const opened = success(copy.range('Sheet1!D1:F1'))
  expect(success(opened.read()).cells).toMatchObject(expected)
  success(success(copy.range('Sheet1!B2')).set([[6]]))
  expect(success(opened.read()).cells).toMatchObject([[{ value: 'East' }, { value: 6 }, { value: 43.5 }]])
  success(copy.undo())
  expect(success(opened.read()).cells).toMatchObject(expected)
  copy.dispose()
  session.dispose()
})

it('S07 styles a substring across runs without changing adjacent words or calculated results', () => {
  const session = workbooks.create('Mixed', host()),
    at = 'Sheet1!A1'
  success(session.edit([{ edit: 'setCells', at, values: [['ABcdEF', '=LEN(A1)']] }]))
  const both = success(session.range('Sheet1!A1:B1'))
  success(session.edit([{ edit: 'setTextStyle', at, from: 2, to: 6, font: { italic: true } }]))
  const before = success(both.read())
  success(session.edit([{ edit: 'setTextStyle', at, from: 0, to: 4, font: { bold: true, colour: '#173659' } }]))
  const cells = success(both.read()).cells
  expect(cells).toMatchObject([
    [
      {
        value: 'ABcdEF',
        runs: [
          { text: 'AB', font: { bold: true, colour: '#173659' } },
          { text: 'cd', font: { italic: true, bold: true, colour: '#173659' } },
          { text: 'EF', font: { italic: true } },
        ],
      },
      { value: 6 },
    ],
  ])
  const saved = success(session.exportOffice()),
    copy = success(workbooks.importOffice(saved.bytes, 'Mixed.xlsx', host()))
  expect(success(success(copy.range('Sheet1!A1:B1')).read()).cells).toMatchObject(cells)
  success(session.undo())
  expect(success(both.read())).toEqual(before)
  success(session.redo())
  expect(success(both.read()).cells).toEqual(cells)
  expect(
    session.edit([{ edit: 'setTextStyle', at: 'Sheet1!B1', from: 0, to: 1, font: { italic: true } }]),
  ).toHaveProperty('refused', 'invalid')
  success(session.edit([{ edit: 'setCells', at, values: [['a🟢b']] }]))
  expect(session.edit([{ edit: 'setTextStyle', at, from: 1, to: 2, font: { bold: true } }])).toHaveProperty(
    'refused',
    'invalid',
  )
  session.dispose()
  copy.dispose()
})

it('S04 moves whole columns and rows by identity across a name and restores them on undo', () => {
  const session = workbooks.create('Moving', host())
  success(
    session.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 10, 20, 30, '=B1+SUM(Prices)'],
          [2, 11, 21, 31, '=B2'],
        ],
      },
      { edit: 'setName', name: 'Prices', means: 'Sheet1!C1:D1' },
    ]),
  )
  const kept = success(session.range('Sheet1!B1')),
    prices = success(session.range('Prices'))
  success(session.edit([{ edit: 'moveAxes', range: 'Sheet1!B:B', before: 'Sheet1!E:E' }]))
  const first = success(session.range('Sheet1!A1:E1'))
  expect(success(first.read()).cells).toMatchObject([
    [{ value: 1 }, { value: 20 }, { value: 30 }, { value: 10 }, { value: 60 }],
  ])
  expect(success(first.read()).cells[0]?.[4]?.formula).toContain('D1')
  expect(success(prices.read()).cells).toMatchObject([[{ value: 20 }, { value: 30 }]])
  success(kept.set([[15]]))
  expect(success(first.read()).cells[0]?.[4]?.value).toBe(65)
  success(session.edit([{ edit: 'moveAxes', range: 'Sheet1!2:2', before: 'Sheet1!1:1' }]))
  const office = success(session.exportOffice()),
    copy = success(workbooks.importOffice(office.bytes, 'Moving.xlsx', host()))
  expect(success(success(copy.range('Sheet1!D1:E2')).read()).cells).toMatchObject([
    [{ value: 11 }, { value: 11 }],
    [{ value: 15 }, { value: 65 }],
  ])
  success(session.undo())
  success(session.undo())
  success(session.undo())
  expect(success(success(session.range('Sheet1!B1:E1')).read()).cells).toMatchObject([
    [{ value: 10 }, { value: 20 }, { value: 30 }, { value: 60 }],
  ])
  success(session.redo())
  expect(success(first.read()).cells[0]?.[3]?.value).toBe(10)
  session.dispose()
  copy.dispose()
})

it('S04 refuses to split a merged cell or validation range and carries the complete rule on undo', () => {
  const session = workbooks.create('Weekly', host())
  success(
    session.edit([
      { edit: 'mergeCells', range: 'Sheet1!B2:C2', how: 'merge' },
      {
        edit: 'setInputRule',
        range: 'Sheet1!B3:B6',
        rule: { allow: 'list', from: ['Actual', 'Forecast'] },
        whenWrong: { do: 'stop', text: 'Choose Actual or Forecast' },
      },
    ]),
  )
  for (const [range, before] of [
    ['Sheet1!B:B', 'Sheet1!E:E'],
    ['Sheet1!4:4', 'Sheet1!1:1'],
  ] as const) {
    expect(session.edit([{ edit: 'moveAxes', range, before }])).toHaveProperty('refused', 'would_split')
  }
  success(session.edit([{ edit: 'moveAxes', range: 'Sheet1!B:C', before: 'Sheet1!E:E' }]))
  const xml = () =>
    new TextDecoder().decode(unpackFiles(success(session.exportOffice()).bytes).get('xl/worksheets/sheet1.xml'))
  expect(xml()).toContain('sqref="C3:C6"')
  expect(xml()).toContain('ref="C2:D2"')
  success(session.undo())
  expect(xml()).toContain('sqref="B3:B6"')
  expect(xml()).toContain('ref="B2:C2"')
  session.dispose()
})

it('S04 refuses an axis move that would silently change the cells in a range formula', () => {
  const session = workbooks.create('Crossing', host())
  success(session.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[10, 20, 30, '=SUM(A1:B1)']] }]))
  expect(session.edit([{ edit: 'moveAxes', range: 'Sheet1!B:B', before: 'Sheet1!D:D' }])).toHaveProperty(
    'refused',
    'would_split',
  )
  expect(success(success(session.range('Sheet1!D1')).read()).cells).toMatchObject([[{ value: 30 }]])
  session.dispose()
})

it('S01 T07 finds calculated, displayed and formula matches in sparse ranges after replacement and undo', () => {
  const session = workbooks.create('Find', host()),
    place = 'Sheet1!A1:XFD1048576'
  success(
    session.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [['West', '=IF(A1="West",0.25,0.5)']] },
      { edit: 'setStyle', range: 'Sheet1!B1', numberFormat: '0%' },
      { edit: 'setCells', at: 'Sheet1!B999999', values: [['WEST']] },
    ]),
  )
  const hits = (text: string, inside: 'value' | 'shown' | 'formula', matchCase = false) =>
    success(session.objects(place, { find: { text, inside, matchCase, wholeCell: inside !== 'formula' } })).objects.map(
      (o) => o.place,
    )
  expect(hits('0.25', 'value')).toEqual(['Sheet1!B1'])
  expect(hits('25%', 'shown')).toEqual(['Sheet1!B1'])
  expect(hits('West', 'formula')).toEqual(['Sheet1!B1'])
  expect(hits('West', 'value', true)).toEqual(['Sheet1!A1'])
  const matches = hits('West', 'value')
  expect(matches).toEqual(['Sheet1!A1', 'Sheet1!B999999'])
  success(
    session.edit([
      {
        edit: 'replaceText',
        find: 'West',
        in: matches,
        replacement: 'East',
        matchCase: false,
        wholeWords: false,
        formulas: 'leave',
      },
    ]),
  )
  expect(hits('25%', 'shown')).toEqual([])
  expect(hits('50%', 'shown')).toEqual(['Sheet1!B1'])
  expect(hits('East', 'value')).toEqual(matches)
  success(session.undo())
  expect(hits('25%', 'shown')).toEqual(['Sheet1!B1'])
  session.dispose()
})

it('S28 inserts uploaded pictures, replaces one and keeps the other after undo and Office export', () => {
  const red = new Uint8Array(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
      'base64',
    ),
  )
  const black = new Uint8Array(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
      'base64',
    ),
  )
  const local = host(),
    context = () => ({
      ...local.context(),
      upload: (id: string) => (id === 'red' ? red : id === 'black' ? black : undefined),
    })
  const session = workbooks.create('Logos', { context })
  const logo = {
    edit: 'addPicture',
    at: 'Sheet1!C2',
    upload: 'red',
    name: 'Logo',
    description: 'Company logo',
    width: 80,
  } as const
  expect(session.edit([{ ...logo, upload: 'missing' }])).toHaveProperty('refused', 'invalid')
  success(session.edit([logo, { ...logo, at: 'Sheet1!E5', name: 'Other' }]))
  const media = (bytes: Uint8Array) =>
    [...unpackFiles(bytes)].filter(([name]) => name.startsWith('xl/media/')).map(([, bytes]) => bytes)
  const snapshot = workbooks.open(success(session.save()), { context })
  const before = success(snapshot.exportOffice()).bytes
  expect(media(before)).toContainEqual(red)
  const text = new TextDecoder().decode(unpackFiles(before).get('xl/drawings/drawing1.xml'))
  expect(text).toContain('Company logo')
  expect(text).toContain('<xdr:col>2</xdr:col>')
  expect(text).toContain('<xdr:row>1</xdr:row>')
  const reopened = success(workbooks.importOffice(before, 'Logos.xlsx', { context }))
  success(reopened.edit([{ edit: 'addPicture', replace: 'Sheet1!Logo', upload: 'black', description: 'Updated' }]))
  const after = success(reopened.exportOffice()).bytes
  expect(media(after)).toEqual(expect.arrayContaining([red, black]))
  const again = success(workbooks.importOffice(after, 'New.xlsx', { context }))
  success(again.edit([{ edit: 'deleteShapes', shapes: ['Sheet1!Other'] }]))
  expect(media(success(again.exportOffice()).bytes)).toEqual([black])
  success(reopened.undo())
  expect(media(success(reopened.exportOffice()).bytes)).not.toContainEqual(black)
  success(reopened.redo())
  expect(media(success(reopened.exportOffice()).bytes)).toContainEqual(black)
  success(session.undo())
  expect(media(success(session.exportOffice()).bytes)).toEqual([])
  for (const item of [session, snapshot, reopened, again]) item.dispose()
})

it('S28 keeps text and attached connector ends on moved shapes after reopening in Office format', () => {
  const session = workbooks.create('Flow', host())
  success(
    session.edit([
      { edit: 'addShape', at: 'Sheet1!B2', name: 'Start', kind: 'rect', text: 'Open', width: 80, height: 36 },
      { edit: 'addShape', at: 'Sheet1!H7', name: 'Finish', kind: 'ellipse', text: 'Shipped', width: 100, height: 60 },
    ]),
  )
  success(
    session.edit([{ edit: 'addShape', kind: 'connector', name: 'Next', from: 'Sheet1!Start', to: 'Sheet1!Finish' }]),
  )
  const file = success(session.exportOffice()).bytes
  const drawing = (bytes: Uint8Array) => new TextDecoder().decode(unpackFiles(bytes).get('xl/drawings/drawing1.xml'))
  const xml = drawing(file)
  expect(xml).toContain('Shipped')
  expect(xml).toContain('xdr:cxnSp')
  const again = success(workbooks.importOffice(file, 'Flow.xlsx', host()))
  success(again.edit([{ edit: 'placeOnSheet', shape: 'Sheet1!Finish', at: 'Sheet1!K10', text: 'Delivered' }]))
  const updated = drawing(success(again.exportOffice()).bytes)
  expect(success(again.outline('Sheet1!Finish')).outline[0]?.title).toContain('Delivered')
  expect(updated).toContain('Delivered')
  expect(updated).not.toContain('Shipped')
  const connector = (text: string) => text.split('<xdr:oneCellAnchor').find((s) => s.includes('<xdr:cxnSp>'))
  expect(connector(updated)).not.toEqual(connector(xml))
  for (const text of [xml, updated]) {
    for (const [part, name] of [
      ['stCxn', 'Start'],
      ['endCxn', 'Finish'],
    ]) {
      const id = text.match(new RegExp('id="([0-9]+)" name="' + name + '"'))?.[1]
      expect(id).toBeTruthy()
      expect(connector(text)).toContain('<a:' + part + ' id="' + id + '"')
    }
  }
  success(again.undo())
  expect(drawing(success(again.exportOffice()).bytes)).toContain('Shipped')
  success(again.redo())
  expect(drawing(success(again.exportOffice()).bytes)).toContain('Delivered')
  success(again.edit([{ edit: 'deleteShapes', shapes: ['Sheet1!Finish'] }]))
  const detached = connector(drawing(success(again.exportOffice()).bytes))
  expect(detached).toContain('a:stCxn')
  expect(detached).not.toContain('a:endCxn')
  session.dispose()
  again.dispose()
})

it('L04 S22 inspects linked numbers without changing them and reports unavailable sources after reopening', () => {
  const local = host(),
    base = local.context()
  let latest = 11,
    available: 'online' | 'gone' | 'offline' | 'old' = 'online'
  const linked: Context['linked'] = (artifact, address) =>
    available === 'offline'
      ? undefined
      : available === 'gone'
        ? 'gone'
        : {
            artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
            address: Schema.decodeUnknownSync(Address)(address),
            revision: latest,
            mark: 'stamp' + latest,
            old: available === 'old',
            rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(latest) }]],
            shown: [[String(latest)]],
            format: undefined,
          }
  const client = { context: () => ({ ...base, linked }) },
    book = workbooks.create('Watch', client)
  success(
    book.edit([
      { edit: 'linkTo', at: 'Sheet1!A1', artifact: 'a_1', address: 'Model!B3' },
      { edit: 'setCells', at: 'Sheet1!B1', values: [['=A1+1']] },
    ]),
  )
  const snapshot = success(book.save()),
    copy = workbooks.open(snapshot, client),
    revision = copy.revision
  const status = () => success(copy.sources()).links
  expect(status()).toMatchObject([{ at: 'Sheet1!A1', address: 'Model!B3', saved: '11', state: 'current' }])
  latest = 27
  expect(status()).toMatchObject([{ saved: '11', state: 'changed', latestRevision: 27 }])
  available = 'old'
  expect(status()).toMatchObject([{ state: 'unconfirmed' }])
  available = 'gone'
  expect(status()).toMatchObject([{ state: 'gone' }])
  available = 'offline'
  expect(status()).toMatchObject([{ state: 'not_checked_yet', saved: '11' }])
  expect(copy.edit([{ edit: 'updateLinks', links: 'all' }])).toHaveProperty('refused')
  expect(copy.revision).toBe(revision)
  const result = success(copy.range('Sheet1!B1'))
  expect(success(result.read()).cells).toMatchObject([[{ value: 12 }]])
  available = 'online'
  success(copy.edit([{ edit: 'updateLinks', links: 'all' }]))
  expect(success(result.read()).cells).toMatchObject([[{ value: 28 }]])
  expect(status()).toMatchObject([{ saved: '27', state: 'current' }])
  success(copy.undo())
  expect(status()).toMatchObject([{ saved: '11', state: 'changed' }])
  copy.dispose()
  expect(copy.sources()).toHaveProperty('refused')
})
