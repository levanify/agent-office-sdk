import { readFile } from 'node:fs/promises'
import { loadFonts } from '@office/draw'
import { fontFolder } from '../access/office-with-real-files.ts'
import { isRefusal, type Refusal } from '@office/core'
import { unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function author() {
  let next = 0
  return { context: () => ({ now: '2026-12-20T09:00:00.000Z', author: 'local', ids: { next: () => 'local' + ++next }, linked: () => undefined, upload: () => undefined }) }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Book = ReturnType<typeof workbooks.create>
const exported = (session: Book) => done(session.exportOffice()).bytes
const read = (book: Book, at: string) => done(done(book.range(at)).read()).cells
const part = (session: Book, path = 'xl/worksheets/sheet1.xml') => new TextDecoder().decode(unpackFiles(exported(session)).get(path))
const reopened = (book: Book) => done(workbooks.importOffice(exported(book), 'Operations.xlsx', author()))

it('S09 moves a copy ahead of the original and recalculates their formulas independently', () => {
  const book = workbooks.create('Orders', author())
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[11, '=A1*3']] }, { edit: 'copySheet', sheet: 'Sheet1', name: 'Trial' }]))
  done(book.edit([{ edit: 'moveSheet', sheet: 'Trial', position: 1 }, { edit: 'setCells', at: 'Trial!A1', values: [[12]] }]))
  const names = part(book, 'xl/workbook.xml')
  expect(names.indexOf('name="Trial"')).toBeGreaterThan(0)
  expect(names.indexOf('name="Trial"')).toBeLessThan(names.indexOf('name="Sheet1"'))
  const copy = reopened(book)
  for (const version of [book, copy]) {
    expect(read(version, 'Trial!B1')).toMatchObject([[{ value: 36 }]])
    expect(read(version, 'Sheet1!B1')).toMatchObject([[{ value: 33 }]])
  }
  copy.dispose()
  book.dispose()
})

it('S29 merges four cells, splits them and restores the original span without losing its title', () => {
  const book = workbooks.create('Title', author()), range = 'Sheet1!B2:C3'
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!B2', values: [['Summary']] }, { edit: 'mergeCells', range, how: 'merge' }]))
  done(book.edit([{ edit: 'mergeCells', range, how: 'split' }]))
  expect(part(book)).not.toContain('ref="B2:C3"')
  expect(read(book, 'Sheet1!B2')).toMatchObject([[{ value: 'Summary' }]])
  done(book.undo())
  const copy = reopened(book)
  expect(part(copy)).toContain('ref="B2:C3"')
  expect(read(copy, 'Sheet1!B2')).toMatchObject([[{ value: 'Summary' }]])
  copy.dispose()
  book.dispose()
})

it('S08 freezes headers and retains hidden rows, nested outlines and manual sizes after fitting', () => {
  const book = workbooks.create('Groups', author())
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Long heading'], ['Detail']] },
    { edit: 'setStyle', range: 'Sheet1!A1', font: { size: 23 } }, { edit: 'setSize', columns: 'Sheet1!A:A', size: 'fit' }]))
  const fitted = part(book)
  done(book.edit([{ edit: 'setSize', columns: 'Sheet1!A:A', size: 90 }, { edit: 'setSize', rows: 'Sheet1!1:1', size: 36 }]))
  expect(part(book)).not.toEqual(fitted)
  done(book.edit([{ edit: 'setSheetView', sheet: 'Sheet1', frozenRows: 1, frozenColumns: 1 },
    { edit: 'setGroup', rows: 'Sheet1!2:8', level: 1, closed: false }, { edit: 'setGroup', rows: 'Sheet1!4:6', level: 2, closed: true },
    { edit: 'setHidden', rows: 'Sheet1!9:9', hidden: true }]))
  done(book.edit([{ edit: 'insertRows', before: 'Sheet1!5', count: 1 }]))
  done(book.edit([{ edit: 'setGroup', rows: 'Sheet1!4:7', level: 2, closed: false }]))
  const copy = reopened(book), xml = part(copy)
  expect(xml).toContain('topLeftCell="B2"')
  expect(xml).toContain('ht="36"')
  expect(xml).toContain('outlineLevel="2"')
  expect(xml).toMatch(/<row\b(?=[^>]*\br="10")(?=[^>]*hidden="1")/)
  copy.dispose()
  book.dispose()
})

it('S19 distinguishes value, formula and format pastes and fills relative references in both directions', () => {
  const book = workbooks.create('Pastes', author())
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[2], [4, '=A2*3'], [6], [8], [10]] },
    { edit: 'setStyle', range: 'Sheet1!B2', numberFormat: '0.00' }]))
  for (const what of ['values', 'formulas', 'formats'] as const) {
    done(book.edit([{ edit: 'copyCells', from: 'Sheet1!B2', to: 'Sheet1!B4', what }]))
    const result = read(book, 'Sheet1!B4')[0]?.[0]
    if (what === 'formats') {
      expect(result?.state).toBe('empty')
      done(book.edit([{ edit: 'setCells', at: 'Sheet1!B4', values: [[7]] }]))
      expect(read(book, 'Sheet1!B4')).toMatchObject([[{ shown: '7.00' }]])
      done(book.undo())
    } else {
      expect(result?.value).toBe(what === 'formulas' ? 24 : 12)
      expect(result?.formula !== undefined).toBe(what === 'formulas')
    }
    done(book.undo())
    expect(read(book, 'Sheet1!B4')[0]?.[0]?.state).toBe('empty')
  }
  done(book.edit([{ edit: 'fillCells', range: 'Sheet1!B1:B2', direction: 'up' }, { edit: 'fillCells', range: 'Sheet1!B2:B5', direction: 'down' }]))
  const copy = reopened(book)
  expect(read(copy, 'Sheet1!B1:B5').map(([cell]) => cell?.value)).toEqual([6, 12, 18, 24, 30])
  copy.dispose()
  book.dispose()
})

it('S06 S07 S26 preserves angled and stacked text, borders, fills, wrapped text, codes and a plain note', () => {
  const book = workbooks.create('Report', author())
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Growth', 'Market', 0.123]] },
    { edit: 'setStyle', range: 'Sheet1!A1', font: { bold: true }, borders: { bottom: 'thin' }, fill: '#DAEAF8', alignment: { wrap: true, across: 'centre', turn: 45 } },
    { edit: 'setStyle', range: 'Sheet1!B1', alignment: { turn: 255 } }, { edit: 'setStyle', range: 'Sheet1!C1', numberFormat: '0.0%' },
    { edit: 'setNote', cell: 'Sheet1!C1', text: 'Preliminary figure' }]))
  const copy = reopened(book), styles = part(copy, 'xl/styles.xml'), files = unpackFiles(exported(copy))
  for (const item of ['textRotation="45"', 'textRotation="255"', 'wrapText="1"', 'horizontal="center"', 'DAEAF8', 'style="thin"']) expect(styles).toContain(item)
  expect(read(copy, 'Sheet1!C1')).toMatchObject([[{ value: 0.123, shown: '12.3%' }]])
  const notes = [...files.entries()].filter(([path]) => /comments.*\.xml$/i.test(path))
  expect(notes).toHaveLength(1)
  expect(new TextDecoder().decode(notes[0]?.[1])).toContain('Preliminary figure')
  expect([...files.keys()].some((p) => p.includes('threadedComments'))).toBe(false)
  copy.dispose()
  book.dispose()
})

it('S12 moves matching fill and font colours first or last and preserves value tie breakers', () => {
  const session = workbooks.create('Priorities', author())
  const range = 'Sheet1!A1:B5'
  done(session.edit([
    { edit: 'setCells', at: 'Sheet1!A1', values: [['Team', 'Rank'], ['South', 1], ['East', 3], ['North', 4], ['West', 2]] },
    { edit: 'setStyle', range: 'Sheet1!A3', fill: '#FFC000' },
    { edit: 'setStyle', range: 'Sheet1!A5', fill: '#FFC000' },
    { edit: 'setStyle', range: 'Sheet1!B2', font: { colour: '#118833' } },
    { edit: 'setStyle', range: 'Sheet1!B5', font: { colour: '#118833' } },
  ]))
  const order = (file: Book) => read(file, 'Sheet1!A1:A5').map((r) => r[0]?.value)
  done(session.edit([{ edit: 'sort', range, by: [{ column: 'Team', fill: '#ffc000' }, { column: 'Rank' }] }]))
  expect(order(session)).toEqual(['Team', 'West', 'East', 'South', 'North'])
  const again = reopened(session)
  expect(order(again)).toEqual(order(session))
  done(again.edit([{ edit: 'sort', range, by: [{ column: 'Rank', font: '#118833', descending: true }] }]))
  expect(order(again)).toEqual(['Team', 'East', 'North', 'West', 'South'])
  done(again.undo())
  expect(order(again)).toEqual(order(session))
  expect(again.edit([{ edit: 'sort', range, by: [{ column: 'Rank', fill: '#118833', font: '#888888' }] }])).toHaveProperty('refused', 'invalid')
  again.dispose()
  session.dispose()
})

it('S13 S11 filters by colour on a range or table and exports the matching differential style', () => {
  for (const table of [false, true]) {
    const book = workbooks.create('Mask', author())
    const range = 'Sheet1!A1:B5'
    done(book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [['Item', 'Weight'], ['Apple', 3], ['Pear', 5], ['Cherry', 7], ['Orange', 4]] },
      { edit: 'setStyle', range: 'Sheet1!A2', fill: '#E53346' },
      { edit: 'setStyle', range: 'Sheet1!A4', fill: '#E53346' },
      { edit: 'setStyle', range: 'Sheet1!B3', font: { colour: '#137044' } },
    ]))
    if (table) done(book.edit([{ edit: 'setTable', name: 'Fruit', range }]))
    const target = table ? 'Fruit' : range
    const filter = { edit: 'setFilter', range: target } as const
    done(book.edit([{ ...filter, columns: [{ column: 'Item', fill: '#e53346' }] }]))
    const hidden = (b: Book) => [...part(b).matchAll(/<row [^>]*r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))
    expect(hidden(book)).toEqual([3, 5])
    const xml = (b: Book) => part(b, table ? 'xl/tables/table1.xml' : 'xl/worksheets/sheet1.xml')
    expect(xml(book)).toContain('colorFilter')
    expect(part(book, 'xl/styles.xml')).toContain('FFE53346')
    const copy = reopened(book)
    expect(hidden(copy)).toEqual([3, 5])
    done(copy.edit([{ ...filter, columns: [{ column: 'Weight', font: '#137044' }] }]))
    expect(hidden(copy)).toEqual([2, 4, 5])
    expect(xml(copy)).toContain('cellColor="0"')
    const reloaded = reopened(copy)
    done(reloaded.edit([{ ...filter, columns: null }]))
    expect(hidden(reloaded)).toEqual([])
    done(reloaded.undo())
    expect(hidden(reloaded)).toEqual([2, 4, 5])
    for (const b of [book, copy, reloaded]) b.dispose()
  }
})

it('S25 stores two custom checkbox values and recalculates totals after toggling and undo', () => {
  const book = workbooks.create('Tasks', author()), range = 'Sheet1!A1:A3'
  const rule = { allow: 'checkbox', checked: 'Done', unchecked: 'Waiting' } as const
  done(book.edit([
    { edit: 'setCells', at: 'Sheet1!A1', values: [['Done', '=COUNTIF(A1:A3,"Done")'], ['Waiting']] },
    { edit: 'setInputRule', range, rule },
  ]))
  const check = (file: Book, n: number) => {
    const cells = read(file, 'Sheet1!A1:B3')
    expect(cells[0]?.[1]?.value).toBe(n)
    expect(cells[1]?.[0]).toMatchObject({ checkbox: { checked: 'Done', unchecked: 'Waiting', on: n === 2 } })
    expect(cells[2]?.[0]).toMatchObject({ state: 'empty', checkbox: { on: false } })
  }
  check(book, 1)
  expect(part(book)).toContain('Done,Waiting')
  const file = reopened(book)
  check(file, 1)
  done(done(file.range('Sheet1!A2')).set([['Done']]))
  check(file, 2)
  done(file.undo())
  check(file, 1)
  expect(file.edit([{ edit: 'setInputRule', range, rule: { ...rule, checked: 'waiting' } }])).toHaveProperty('refused', 'invalid')
  for (const item of [book, file]) item.dispose()
})

it('S01 previews quoted fields, protects occupied cells and reopens formula-like fields as text', () => {
  const book = workbooks.create('Survey', author()), range = 'Sheet1!A2:A3', split = { delimiter: ',' }
  const change = { edit: 'splitText', range, ...split } as const
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A2', values: [['"Lee, Mae","said ""yes""",=2+2', 'Existing'], ['009,,end']] }]))
  const first = done(book.objects(range, { split, limit: 2 }))
  expect(first.objects).toMatchObject([{ place: 'Sheet1!A2', text: 'Lee, Mae', kind: 'field' }, { place: 'Sheet1!B2', text: 'said "yes"', kind: 'collision', cell: { value: 'Existing' } }])
  expect(done(book.objects(range, { split, after: first.next ?? '' })).objects.map((x) => x.text)).toEqual(['=2+2', '009', '', 'end'])
  expect(book.edit([change])).toHaveProperty('refused', 'invalid')
  expect(read(book, 'Sheet1!B2')[0]?.[0]?.value).toBe('Existing')
  done(book.edit([{ ...change, overwrite: true }]))
  const copy = reopened(book)
  for (const file of [book, copy]) {
    expect(read(file, 'Sheet1!A2:C3')).toMatchObject([[{ value: 'Lee, Mae' }, { value: 'said "yes"' }, { state: 'typed', value: '=2+2' }], [{ value: '009' }, { state: 'empty' }, { value: 'end' }]])
  }
  done(book.undo())
  expect(read(book, 'Sheet1!B2')[0]?.[0]?.value).toBe('Existing')
  done(book.edit([{ ...change, destination: 'Sheet1!D2' }]))
  expect(read(book, 'Sheet1!F2')[0]?.[0]?.value).toBe('=2+2')
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A3', values: [['"incomplete']] }]))
  expect(book.objects(range, { split })).toHaveProperty('refused', 'invalid')
  expect(book.edit([{ ...change, overwrite: true }])).toHaveProperty('refused', 'invalid')
  for (const file of [book, copy]) file.dispose()
})

it('S04 previews typed duplicate keys with stable row identities and preserves references across undo', () => {
  const book = workbooks.create('Codes', author()), rows = 'Sheet1!A1:C8'
  const duplicates = { keys: ['A', 'B'] }, change = { edit: 'deleteRows', rows, duplicates } as const
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [
    ['Key', 'Code', 'Owner'], ['X', 1, 'First'], ['X', '1', 'Text'], ['x', 1, 'Other'],
    ['Y', null, 'Blank'], ['Y', null, 'Repeat'], ['Key', 'Code', 'Header twin'], ['Z', true, 'Last'],
  ] }, { edit: 'setCells', at: 'Sheet1!F1', values: [['=C8']] }]))
  const order = () => read(book, 'Sheet1!C1:C8').map(([c]) => c?.value)
  const before = order(), last = done(book.objects('Sheet1!C8')).objects[0]?.id
  const preview = done(book.objects(rows, { duplicates }))
  expect(preview.objects).toMatchObject([{ kind: 'duplicate', place: 'Sheet1!4:4', text: 'Sheet1!2:2' }, { kind: 'duplicate', place: 'Sheet1!6:6', text: 'Sheet1!5:5' }])
  expect(preview.objects[0]?.id).not.toBe(preview.objects[1]?.id)
  expect(order()).toEqual(before)
  done(book.edit([change]))
  expect(order().slice(0, 6)).toEqual(['Owner', 'First', 'Text', 'Blank', 'Header twin', 'Last'])
  expect(done(book.objects('Sheet1!C6')).objects[0]?.id).toEqual(last)
  expect(read(book, 'Sheet1!F1')[0]?.[0]).toMatchObject({ formula: '=C6', value: 'Last' })
  const copy = reopened(book)
  expect(read(copy, 'Sheet1!C6')[0]?.[0]?.value).toBe('Last')
  expect(done(book.objects('Sheet1!A1:C6', { duplicates })).objects).toEqual([])
  done(book.undo())
  expect(order()).toEqual(before)
  expect(read(book, 'Sheet1!F1')[0]?.[0]).toMatchObject({ formula: '=C8', value: 'Last' })
  expect(done(book.objects(rows, { duplicates })).objects).toEqual(preview.objects)
  done(book.edit([{ ...change, duplicates: { ...duplicates, keep: 'last', matchCase: true } }]))
  expect(order().slice(0, 7)).toEqual(['Owner', 'First', 'Text', 'Other', 'Repeat', 'Header twin', 'Last'])
  done(book.undo())
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!D4', values: [['Protected neighbour']] }]))
  expect(book.edit([change])).toHaveProperty('refused', 'invalid')
  expect(book.edit([{ ...change, duplicates: { keys: ['D'] } }])).toHaveProperty('refused', 'invalid')
  for (const file of [book, copy]) file.dispose()
})

it('S25 previews the whole paste under custom rules and refuses every bad address without touching formulas', () => {
  const book = workbooks.create('Checks', author()), at = 'Sheet1!A2', range = 'Sheet1!A2:B4'
  done(book.edit([{ edit: 'setCells', at, values: [[5, 6, '=A2+B2'], [2, 9, '=A3+B3'], [1, 8, '=A4+B4']] }]))
  done(book.edit([
    { edit: 'setInputRule', range: 'Sheet1!B2:B4', rule: { allow: 'formula', formula: '=B2>A2' }, blankAllowed: false },
    { edit: 'setInputRule', range: 'Sheet1!A2:A4', rule: { allow: 'wholeNumber', is: 'between', value: 0, and: 12 } },
  ]))
  const before = read(book, 'Sheet1!A2:C4')
  const paste = { edit: 'setCells', at, validate: true } as const
  const wrong = book.edit([{ ...paste, values: [[9, 8], [-1, 1], [4, 3]] }])
  expect(wrong).toHaveProperty('refused', 'invalid')
  expect(isRefusal(wrong) && wrong.message).toMatch(/Sheet1!B2.*Sheet1!A3.*Sheet1!B4/)
  expect(read(book, 'Sheet1!A2:C4')).toEqual(before)
  done(book.edit([{ ...paste, values: [[1, 2], [6, 7], [7, 8]] }]))
  expect(read(book, 'Sheet1!C2:C4').map(([x]) => x?.value)).toEqual([3, 13, 15])
  done(book.undo())
  expect(read(book, 'Sheet1!A2:C4')).toEqual(before)
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!G2', values: [[9, 8], [-1, 1], [4, 3]] }]))
  const copied = book.edit([{ edit: 'copyCells', from: 'Sheet1!G2:H4', to: at, what: 'values', validate: true }])
  expect(isRefusal(copied) && copied.message).toMatch(/Sheet1!B2.*Sheet1!A3.*Sheet1!B4/)
  expect(read(book, 'Sheet1!A2:C4')).toEqual(before)
  expect(book.edit([{ ...paste, values: [[1, null]] }])).toHaveProperty('refused', 'invalid')
  expect(read(book, range)[0]?.[1]?.value).toBe(6)
  book.dispose()
})

it('S11 S13 grows a filtered table, preserves its stripes and updates structured references after renaming', () => {
  const book = workbooks.create('Orders', author()), range = 'Sheet1!A1:C3'
  done(book.edit([
    { edit: 'setCells', at: 'Sheet1!A1', values: [['Item', 'Qty', 'Cost'], ['Tea', 3], ['Rice', 5]] },
    { edit: 'setTable', range, name: 'Orders', bandedRows: true, style: 'TableStyleMedium2' },
  ]))
  done(book.edit([
    { edit: 'setCells', at: 'Sheet1!C2', values: [['=[@Qty]*2'], ['=[@Qty]*2']] },
    { edit: 'setCells', at: 'Sheet1!F1', values: [['=SUM(Orders[Qty])']] },
    { edit: 'setFilter', range: 'Orders', columns: [{ column: 'Qty', conditions: [{ is: 'greaterThan', value: 3 }] }] },
  ]))
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A4', values: [['Apple', 7]] }]))
  const table = (file: Book) => part(file, 'xl/tables/table1.xml')
  expect(table(book)).toContain('ref="A1:C4"')
  expect(table(book)).toContain('showRowStripes="1"')
  expect(table(book)).toContain('customFilter')
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!B1', values: [['Units']] }]))
  const copy = reopened(book)
  for (const file of [book, copy]) {
    expect(table(file)).toContain('name="Units"')
    expect(read(file, 'Sheet1!F1')[0]?.[0]).toMatchObject({ value: 15, formula: '=SUM(Orders[Units])' })
    expect(read(file, 'Sheet1!C2:C3').map(([c]) => c?.value)).toEqual([6, 10])
    expect(read(file, 'Sheet1!C2')[0]?.[0]?.formula).toContain('Units')
  }
  done(book.undo())
  expect(read(book, 'Sheet1!F1')[0]?.[0]?.formula).toBe('=SUM(Orders[Qty])')
  done(book.undo())
  expect(read(book, 'Sheet1!F1')[0]?.[0]?.value).toBe(8)
  for (const file of [book, copy]) file.dispose()
})

it('S12 S13 orders ties, intersects dates with text choices, clears both and normalises spaces', () => {
  const book = workbooks.create('Prices', author()), range = 'Sheet1!A1:C5'
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [
    ['Team', 'Date', 'Owner'], ['Tea', 45003, 'Lucy'], ['Bee', 45004, 'Dave'], ['Tea', 45002, 'Fran'], ['Tea', 45001, 'Lee'],
  ] }, { edit: 'setCells', at: 'Sheet1!F1', values: [['=TRIM("  A  B  —  003!  ")']] }]))
  done(book.edit([{ edit: 'setStyle', range: 'Sheet1!B2:B5', numberFormat: 'yyyy-mm-dd' }, { edit: 'sort', range, by: [{ column: 'Team' }, { column: 'Date' }] }]))
  expect(read(book, 'Sheet1!C2:C5').map(([v]) => v?.value)).toEqual(['Dave', 'Lee', 'Fran', 'Lucy'])
  done(book.edit([{ edit: 'setFilter', range, columns: [{ column: 'Team', values: ['Tea'] }, { column: 'Date', conditions: [{ is: 'greaterThanOrEqual', value: 45002 }] }] }]))
  const hidden = (b: Book) => [...part(b).matchAll(/<row [^>]*r="(\d+)"[^>]*hidden="1"/g)].map((m) => Number(m[1]))
  const copy = reopened(book)
  for (const file of [book, copy]) {
    expect(hidden(file)).toEqual([2, 3])
    expect(read(file, 'Sheet1!F1')[0]?.[0]?.value).toBe('A B — 003!')
    done(file.edit([{ edit: 'setFilter', range, columns: null }]))
    expect(hidden(file)).toEqual([])
    file.dispose()
  }
})

it('S14 stops at the first matching style and preserves bars, icons and gradients across reopen', async () => {
  const book = workbooks.create('Scales', author()), range = 'Sheet1!A1:A4'
  const fonts = await loadFonts((file) => readFile(new URL(file, fontFolder)))
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[-8, -8, -8, -8], [0, 0, 0, 0], [24, 24, 24, 24], [null, null, null, null]] }]))
  done(book.edit([
    { edit: 'setConditionalFormats', range, rules: [
      { when: 'value', is: 'lessThan', value: 0, stop: true, look: { fill: '#AC1357' } },
      { when: 'formula', formula: '=A1<0', look: { fill: '#CEAC02' } },
    ] },
    { edit: 'setConditionalFormats', range: 'Sheet1!B1:B4', rules: [{ when: 'bar', colour: '#0022FF' }] },
    { edit: 'setConditionalFormats', range: 'Sheet1!C1:C4', rules: [{ when: 'icons', icons: '3Flags' }] },
    { edit: 'setConditionalFormats', range: 'Sheet1!D1:D4', rules: [{ when: 'colourScale', stops: [{ at: 'min', colour: '#00DD33' }, { at: 'max', colour: '#CA39BB' }] }] },
  ]))
  const painting = (file: Book) => JSON.stringify(done(done(file.range('Sheet1!A1:D4')).pages(fonts)).page(0)).toLowerCase()
  const copy = reopened(book)
  for (const file of [book, copy]) {
    const page = painting(file)
    expect(page).toContain('ac1357')
    expect(page).not.toContain('ceac02')
    for (const element of ['dataBar', 'iconSet', 'colorScale', 'stopIfTrue="1"']) expect(part(file)).toContain(element)
  }
  done(copy.edit([{ edit: 'setConditionalFormats', range, rules: [{ when: 'formula', formula: '=A1<0', look: { fill: '#CEAC02' } }] }]))
  expect(painting(copy)).toContain('ceac02')
  done(copy.undo())
  expect(painting(copy)).toContain('ac1357')
  for (const file of [book, copy]) file.dispose()
})

it('S13 keeps named views independent on the same table and never exports a private filter', () => {
  const book = workbooks.create('Regions', author()), range = 'Sheet1!A1:B5'
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Team', 'Points'], ['East', 3], ['West', 2], ['East', 1], ['West', 5]] }, { edit: 'setTable', name: 'Scores', range }]))
  const xml = part(book), table = part(book, 'xl/tables/table1.xml')
  const east = { name: 'Mine', columns: [{ column: 'Team', values: ['East'] }] }, west = { name: 'Mine', columns: [{ column: 'Team', values: ['West'] }] }
  const first = done(book.objects('Scores', { filterView: east, limit: 1 }))
  expect(first.objects).toMatchObject([{ kind: 'visibleRow', place: 'Sheet1!2:2' }])
  expect(done(book.objects('Scores', { filterView: west })).objects.map((o) => o.place)).toEqual(['Sheet1!3:3', 'Sheet1!5:5'])
  const next = done(book.objects('Scores', { filterView: east, after: first.next ?? '', limit: 1 }))
  expect(next.objects).toMatchObject([{ kind: 'visibleRow', place: 'Sheet1!4:4' }])
  expect(part(book)).toBe(xml)
  expect(part(book, 'xl/tables/table1.xml')).toBe(table)
  done(book.edit([{ edit: 'setCells', at: 'Sheet1!A3', values: [['East']] }]))
  expect(done(book.objects('Scores', { filterView: east })).objects.map((o) => o.place)).toEqual(['Sheet1!2:2', 'Sheet1!3:3', 'Sheet1!4:4'])
  expect(book.objects('Scores', { filterView: { name: 'Wrong', columns: [{ column: 'Absent', values: [2] }] } })).toHaveProperty('refused', 'invalid')
  book.dispose()
})
