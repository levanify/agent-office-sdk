import type { RawEdit } from '@office/core'
import { referencesIn, writeFormula } from '../calculator/formula-text.ts'
import { columnLetters, quotedSheet, readSpot, writeBox, type Box } from '../model/address.ts'
import { boxIn, cellsIn, span } from '../model/boxes.ts'
import { shownValue } from '../model/cell.ts'
import { readAreaName } from '../model/place.ts'
import { boxAt } from '../model/source-pieces.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { notCurrentIn, workedOutAgain, type OpenSheet } from './on-the-rich-workbook.ts'
import { headingText } from './heading-names.ts'
import type { Random } from './random-edits.ts'
import { doing, made } from './trying-edits.ts'

const months = { A1: 'Item', A2: 10, A3: 20, B2: 1 } as const
export const structured = (): OpenSheet =>
  doing(
    made(
      {
        Data: {
          A1: 'Price',
          B1: 'Qty',
          C1: 'Value',
          A2: 10,
          B2: 3,
          C2: 1,
          A3: 20,
          B3: 4,
          C3: 2,
          F2: 5,
          F5: 'x',
          H1: '=SUM(Deals[Price])',
          H2: '=SUM(Deals[[Qty]:[Value]])',
          H3: '=SUM(Deals)',
          H4: '=SUM(Jan:Mar!A2:A6)',
          H5: '=SUM(Prices)',
          H6: '=SUM(A2:A6)',
          J1: '=SEQUENCE(2)',
          J5: '=SUM(J1#)',
        },
        Jan: months,
        Feb: months,
        Mar: months,
        List: {
          A1: 'Name',
          B1: 'Amount',
          C1: 'Rate',
          A2: 'a',
          B2: 1,
          C2: 5,
          A3: 'b',
          B3: 2,
          C3: 6,
          A4: 'c',
          B4: 3,
          C4: 7,
          A5: 'd',
          B5: 4,
          C5: 8,
          E1: '=SUM(B2:B5)',
          E2: '=SUBTOTAL(109,C2:C5)',
          E3: '=SUM(Jan:Mar!A2)',
        },
      },
      { Prices: 'Data!$A$2:$A$6' },
    ),
    { edit: 'setTable', name: 'Deals', range: 'Data!A1:C3' },
    { edit: 'mergeCells', range: 'Data!F2:G2', how: 'merge' },
    {
      edit: 'setFilter',
      range: 'List!A1:C5',
      columns: [{ column: 'Amount', conditions: [{ is: 'greaterThan', value: 1 }] }],
    },
    {
      edit: 'setCells',
      at: 'List!G1',
      values: [
        ['Group', 'Sum'],
        [5, 50],
        [1, 60],
      ],
    },
    { edit: 'setTable', name: 'Flags', range: 'List!G1:H3', totals: { Sum: 'sum' } },
    {
      edit: 'setCells',
      at: 'Jan!D1',
      values: [
        [null, '=A2*2'],
        [5, null],
        [7, null],
      ],
    },
    { edit: 'setSensitivityTable', range: 'Jan!D1:E3', columnInput: 'Jan!A2' },
    { edit: 'citeSource', at: 'Data!A2:B5', note: 'From the report' },
    { edit: 'citeSource', at: 'List!B2', web: 'https://example.com/' },
    { edit: 'citeSource', at: 'Data!D4', note: 'To come' },
    { edit: 'linkTo', at: 'Data!F6', artifact: 'a_1', address: 'Model!C12' },
    { edit: 'addComment', at: 'Data!B2', text: 'Why?' },
    { edit: 'addComment', at: 'List!C3', text: 'Who?' },
    { edit: 'setNote', cell: 'Data!C3', text: 'Checked' },
    { edit: 'setInputRule', range: 'List!B2:B6', rule: { allow: 'list', from: '1,2' } },
    { edit: 'setConditionalFormats', range: 'Data!A2:C5', rules: [{ when: 'blanks', look: { bold: true } }] },
    { edit: 'setHyperlink', at: 'Data!F5', to: 'https://example.com/' },
  )

export function structureEdit(random: Random, book: WorkbookReader): RawEdit {
  const pick = <T>(list: readonly T[]): T => {
    const one = list[random(list.length)]
    if (one === undefined) throw new Error('An empty list')
    return one
  }
  const names = book.sheets.map((s) => s.name),
    tables = book.sheets.flatMap((sheet) =>
      tableBoxes(sheet).map(({ table, box }) => ({
        name: table.name,
        at: `'${sheet.name}'!${writeBox(box)}`,
        headings: table.columns.map((c) => c.name),
      })),
    )
  const merged = book.sheets.flatMap((sheet) =>
    sheet.parts.merges.flatMap((m) => {
      const box = boxIn(sheet, m)
      return box === undefined ? [] : [`'${sheet.name}'!${writeBox(box)}`]
    }),
  )
  const sheet = random(2) === 0 ? (names[0] ?? pick(names)) : pick(names),
    row = (): number => 1 + random(8),
    letter = (): string => columnLetters(1 + random(9)),
    cell = (): string => `'${sheet}'!${letter()}${row()}`
  const range = (): string => {
    const r = row(),
      c = 1 + random(8)
    return `'${sheet}'!${columnLetters(c)}${r}:${columnLetters(c + random(3))}${r + random(3)}`
  }
  const table = tables.length === 0 ? { name: 'Deals', at: range(), headings: ['Price'] } : pick(tables),
    block = (): string => pick([table.at, merged.length === 0 ? range() : pick(merged), range()]),
    heading = (): string => pick(table.headings)
  const value = (): string | number | null =>
    pick<string | number | null>([
      random(90),
      random(90),
      null,
      `=SUM(${table.name}[${heading()}])`,
      `=SUM(${table.name})`,
      '=SUM(Jan:Mar!A3)',
      `=SEQUENCE(${1 + random(3)})`,
      '=SUM(Prices)',
    ])
  const lines = `'${sheet}'!${row()}:${row()}`,
    values = (): readonly (readonly (string | number | null)[])[] => [
      Array.from({ length: 1 + random(6) }, () => (random(2) === 0 ? null : random(90))),
    ]
  const resized = (): string => {
    const at = readSpot(table.at),
      box = at?.box
    return at === undefined || box === undefined
      ? range()
      : `${table.at.slice(0, table.at.lastIndexOf('!'))}!${writeBox({ ...box, toRow: Math.max(box.fromRow + 1, box.toRow - random(3) + 1), toColumn: Math.max(box.fromColumn, box.toColumn - random(3) + 1) })}`
  }
  const said: readonly (() => RawEdit)[] = [
    () => ({ edit: 'moveCells', from: block(), to: cell(), linksMayGo: true }),
    () => ({ edit: 'moveCells', from: table.at, to: cell(), linksMayGo: true }),
    () => ({ edit: 'copyCells', from: block(), to: cell(), linksMayGo: true }),
    () => ({
      edit: 'copyCells',
      from: block(),
      to: cell(),
      what: pick(['values', 'formulas', 'formats']),
      oldIsFine: true,
    }),
    () => ({ edit: 'insertRows', before: `'${sheet}'!${row()}`, values: values() }),
    () => ({
      edit: 'insertColumns',
      before: `'${sheet}'!${letter()}`,
      ...(random(2) === 0 ? { count: 1 } : { values: [[null], [random(90)]] }),
    }),
    () => ({ edit: 'insertRows', before: `'${sheet}'!${row()}`, count: 1 + random(2) }),
    () => ({ edit: 'insertCells', range: range(), shift: pick(['down', 'right']) }),
    () => ({ edit: 'deleteCells', range: range(), shift: pick(['up', 'left']) }),
    () => ({ edit: 'deleteRows', rows: lines }),
    () => ({ edit: 'deleteColumns', columns: `'${sheet}'!${letter()}` }),
    () => ({ edit: 'setCells', at: cell(), values: [[value()]] }),
    () => ({ edit: 'setCells', at: cell(), values: [[random(90)]] }),
    () => ({
      edit: 'setCells',
      at: cell(),
      values: [
        [value(), value()],
        [value(), value()],
      ],
    }),
    () => ({ edit: 'mergeCells', range: range(), how: pick(['merge', 'split']), contentMayGo: true }),
    () => ({ edit: 'setTable', table: table.name, totals: pick([null, { [heading()]: 'sum' }]) }),
    () => ({ edit: 'setTable', range: range(), name: `T${random(50)}ab` }),
    () => ({ edit: 'setTable', table: table.name, name: `N${random(50)}ab` }),
    () => ({ edit: 'removeTable', table: table.name }),
    () => ({
      edit: 'setFilter',
      range: table.name,
      columns: pick([[], [{ column: heading(), conditions: [{ is: 'greaterThan', value: 5 }] }]]),
    }),
    () => ({ edit: 'setHidden', rows: lines, hidden: random(2) === 0 }),
    () => ({ edit: 'sort', range: table.name, by: [{ column: heading() }], oldIsFine: true }),
    () => ({ edit: 'clearCells', range: range(), what: pick(['content', 'formats', 'everything']), linksMayGo: true }),
    () => ({ edit: 'fillCells', range: range(), direction: pick(['down', 'right']) }),
    () => ({ edit: 'setNote', cell: cell(), text: 'A note' }),
    () => ({ edit: 'setHyperlink', at: cell(), to: 'https://example.com/' }),
    () => ({ edit: 'copySheet', sheet, name: `Copy ${random(1_000)}` }),
    () => ({ edit: 'deleteSheet', sheet: pick(names) }),
    () => ({ edit: 'moveSheet', sheet, position: 1 + random(names.length) }),
    () => ({ edit: 'setConditionalFormats', range: range(), rules: [{ when: 'blanks', look: { bold: true } }] }),
    () => ({
      edit: 'setTable',
      table: table.name,
      range: resized(),
      linksMayGo: random(2) === 0,
      ...pick([{}, {}, { totals: { [heading()]: 'sum' } }, { totals: false }]),
    }),
    () => ({ edit: 'setTable', table: table.name, totals: pick([false, { [heading()]: 'sum' }]) }),
    () => ({ edit: 'setSensitivityTable', range: range(), columnInput: cell(), mayCover: random(2) === 0 }),
    () => ({ edit: 'citeSource', at: pick([cell(), range()]), note: 'Our estimate' }),
    () => ({ edit: 'removeSource', at: pick([cell(), range()]) }),
    () => ({ edit: 'linkTo', at: cell(), artifact: 'a_1', address: 'Model!C12' }),
    () => ({ edit: 'addComment', at: cell(), text: 'Why?' }),
    () => ({ edit: 'setInputRule', range: range(), rule: pick([null, { allow: 'list', from: '1,2' }]) }),
    () => ({ edit: 'setHyperlink', at: range(), to: pick([null, 'https://example.com/']) }),
    () => ({ edit: 'setStyle', range: range(), numberFormat: pick(['0.0%', 'General']) }),
    () => ({ edit: 'setFilter', range: pick([range(), table.name]), columns: pick([null, []]), replace: true }),
    () => ({
      edit: 'mergeCells',
      range: range(),
      how: pick(['merge', 'across']),
      contentMayGo: random(2) === 0,
      linksMayGo: random(2) === 0,
    }),
  ]
  return pick(said)()
}

const besideACopy: ReadonlySet<string> = new Set([
  'copySheet',
  'citeSource',
  'removeSource',
  'removeTable',
  'setTable',
  'mergeCells',
  'setHidden',
  'moveSheet',
  'deleteSheet',
  'deleteRows',
  'deleteColumns',
])
const isBesideACopy = (one: RawEdit, other: RawEdit): boolean => one.edit === 'copySheet' && besideACopy.has(other.edit)
export const orderIsTheirs = (one: RawEdit, other: RawEdit): boolean =>
  isBesideACopy(one, other) ||
  isBesideACopy(other, one) ||
  (/^insert(?:Rows|Columns)$/.test(one.edit) && one.edit === other.edit && one['before'] === other['before'])
type NotCurrent = ReadonlySet<string>
type Kept = 'all' | 'both orders' | NotCurrent
const sheetView = (book: WorkbookReader, sheet: SheetReader, kept: Kept): unknown => {
  const { parts } = sheet,
    spot = (area: Parameters<typeof boxIn>[1]): string => {
      const box = boxIn(sheet, area)
      return box === undefined ? 'gone' : writeBox(box)
    },
    spots = (areas: readonly Parameters<typeof boxIn>[1][]): string => areas.map(spot).sort().join(' ')
  const cells = [...sheet.filledRows]
    .flatMap(([key, line]) =>
      [...line].flatMap(([column, cell]) => {
        const row = sheet.rows.positionOf(key),
          at = sheet.columns.positionOf(column),
          shown = kept === 'both orders' && cell.result?.state === 'out_of_date' ? 'out of date' : shownValue(cell)
        if (
          row !== undefined &&
          at !== undefined &&
          typeof kept !== 'string' &&
          kept.has(`${quotedSheet(sheet.name)}!${columnLetters(at)}${row}`)
        )
          return []
        return row === undefined || at === undefined || (shown === null && cell.formula === undefined)
          ? []
          : [
              `${columnLetters(at)}${String(row).padStart(5, '0')} ${JSON.stringify(shown)} ${cell.formula === undefined ? '' : writeFormula(cell.formula, { book, sheet, row, column: at })}`,
            ]
      }),
    )
    .sort()
  return {
    name: sheet.name,
    cells,
    merges: spots(parts.merges),
    links: parts.links.map((l) => `${spot(l.area)} ${l.to}`).sort(),
    rules: kept === 'both orders' ? [] : parts.formatRules.map((r) => spots(r.areas)).sort(),
    notes: parts.notes
      .filter((n) => kept === 'all' || !/until it is calculated again|formula was left out/.test(n.text))
      .map((n) => `${spot({ fromRow: n.row, toRow: n.row, fromColumn: n.column, toColumn: n.column })} ${n.text}`)
      .sort(),
    tables: parts.tables
      .map(
        (t) =>
          `${t.name} ${spot(t.area)} ${t.columns.map((c) => `${c.name}:${sheet.columns.positionOf(c.column)}`).join(',')} ${t.filter?.columns.map((c) => sheet.columns.positionOf(c.column)).join(',') ?? ''}`,
      )
      .sort(),
    filter:
      parts.filter === null
        ? ''
        : `${spot(parts.filter.area)} ${parts.filter.columns.map((c) => sheet.columns.positionOf(c.column)).join(',')}`,
    hidden: [...sheet.rowSizes]
      .flatMap(([key, size]) =>
        size.hidden === true
          ? [`${sheet.rows.positionOf(key)}${size.filtered === true && kept === 'all' ? ' by a filter' : ''}`]
          : [],
      )
      .sort(),
  }
}
const isFilled = (sheet: SheetReader, row: number, column: number): boolean => {
  const r = sheet.rows.keyAt(row),
    c = sheet.columns.keyAt(column),
    cell = r === undefined || c === undefined ? undefined : sheet.cell(r, c)
  return cell !== undefined && (cell.formula !== undefined || shownValue(cell) !== null)
}
const filledOf = (box: Box, sheet: SheetReader): readonly string[] =>
  cellsIn(box) > 2_000
    ? [writeBox(box)]
    : span(box.fromRow, box.toRow).flatMap((row) =>
        span(box.fromColumn, box.toColumn).flatMap((column) =>
          isFilled(sheet, row, column) ? [`${columnLetters(column)}${row}`] : [],
        ),
      )
function marginView(book: WorkbookReader, kept: Kept): unknown {
  const shown = (at: string, named: (box: Box, sheet: SheetReader) => readonly string[]): readonly string[] => {
    const sheet = book.sheets.find((s) => s.id === readAreaName(at)?.sheet),
      box = sheet === undefined ? undefined : boxAt(sheet, at)
    return sheet === undefined || box === undefined
      ? ['gone']
      : named(box, sheet).map((name) => `${sheet.name}!${name}`)
  }
  const whole = (at: string): readonly string[] => shown(at, (box) => [writeBox(box)]),
    { comments, links, sources } = book.margin
  return {
    comments: comments.flatMap((c) => whole(c.at).map((at) => `${at} ${c.text}`)).sort(),
    links: links.flatMap((l) => whole(l.at).map((at) => `${at} ${l.address}`)).sort(),
    sources: sources
      .flatMap((s) =>
        kept === 'both orders'
          ? shown(s.at, filledOf).map((at) => `${at} ${JSON.stringify({ ...s, id: undefined, at: undefined })}`)
          : whole(s.at).map((at) => `${at} ${s.id.replace(/(?<=.)x.*$/, '')}`),
      )
      .sort(),
  }
}
const acrossSheets = (book: WorkbookReader): boolean =>
  book.sheets.some((sheet) =>
    [...sheet.filledRows.values()].some((line) =>
      [...line.values()].some(
        ({ formula }) => formula !== undefined && referencesIn(formula).some((r) => r.lastSheet !== undefined),
      ),
    ),
  )
const sheetsInView = (book: WorkbookReader, kept: Kept): readonly SheetReader[] =>
  kept !== 'both orders' || acrossSheets(book)
    ? book.sheets
    : [...book.sheets].sort((a, b) => (a.name < b.name ? -1 : 1))
export const plainView = (book: WorkbookReader, kept: Kept = 'all'): readonly unknown[] => [
  ...sheetsInView(book, kept).map((sheet) => sheetView(book, sheet, kept)),
  ...(typeof kept === 'string' ? [marginView(book, kept)] : []),
]
export function savedAndAgain(file: OpenSheet): {
  readonly saved: readonly unknown[]
  readonly again: readonly unknown[]
} {
  const kept = notCurrentIn(file)
  return { saved: plainView(file.reader, kept), again: plainView(workedOutAgain(file).reader, kept) }
}
export const lostColumns = (book: WorkbookReader): readonly string[] =>
  book.sheets.flatMap((sheet) =>
    tableBoxes(sheet).flatMap(({ table, box }) =>
      table.columns.flatMap(({ name, column }, i) => {
        const heading = sheet.rows.keyAt(box.fromRow),
          cell = heading === undefined ? undefined : sheet.cell(heading, column),
          right =
            sheet.columns.positionOf(column) === box.fromColumn + i &&
            (!table.headings || [name, name.trim()].includes(headingText(cell)))
        return right ? [] : [`${table.name}[${name}]`]
      }),
    ),
  )
