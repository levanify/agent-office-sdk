import { refuse, type Refusal } from '@office/core'
import { NumberFormats } from '@office/draw'
import { element, type Element, type Node } from '@office/ooxml'
import { shownValue, type Scalar } from '../model/cell.ts'
import { pivotsOn } from '../model/pivot-status.ts'
import { unusableName } from '../model/sheet-name.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { dateIn } from './csv-values.ts'
import { odsCalculation } from './ods-calculation.ts'
import { openFormula, writeOdsNames } from './ods-formulas.ts'
import { odsPackage, odsType } from './ods-package.ts'
import type { Left } from './office-file.ts'
import { shownText, whatLeaves, type Copy } from './what-leaves.ts'

function dateStyles(time: boolean): readonly Element[] {
  const name = time ? 'Timestamp' : 'Date'
  const field = (kind: string) => element('number:' + kind, { 'number:style': 'long' })
  const literal = (text: string) => element('number:text', {}, [text])
  return [
    element('number:date-style', { 'style:name': name }, [
      field('year'),
      literal('-'),
      field('month'),
      literal('-'),
      field('day'),
      ...(time ? [literal(' '), field('hours'), literal(':'), field('minutes'), literal(':'), field('seconds')] : []),
    ]),
    element('style:style', {
      'style:name': 'Cell' + name,
      'style:family': 'table-cell',
      'style:data-style-name': name,
    }),
  ]
}
function paragraph(text: string): Element {
  const parts: Node[] = []
  for (const word of text.match(/ +|\t|[^ \t]+/g) ?? []) {
    if (word.startsWith(' ')) parts.push(element('text:s', { 'text:c': word.length }))
    else if (word === '\t') parts.push(element('text:tab'))
    else parts.push(word)
  }
  return element('text:p', {}, parts)
}
function written(
  value: Scalar,
  formula: string | undefined,
  format: string,
  formats: NumberFormats,
  note: (message: string) => void,
): Element {
  const attributes = { 'table:formula': formula }
  if (typeof value === 'number') {
    if (
      formats.isDate(format) &&
      formats
        .code(format)
        .sections[0]?.pieces.some((part) => part.kind === 'date' && (part.letter === 'y' || part.letter === 'd')) ===
        true
    ) {
      const whole = Number.isInteger(value)
      const text = formats.show(value, whole ? 'yyyy-mm-dd' : 'yyyy-mm-dd hh:mm:ss').text
      if (dateIn(text) !== undefined)
        return element(
          'table:table-cell',
          {
            ...attributes,
            'table:style-name': whole ? 'CellDate' : 'CellTimestamp',
            'office:value-type': 'date',
            'office:date-value': text.replace(' ', 'T'),
          },
          [paragraph(text)],
        )
      note('Dates outside the supported calendar were saved as serial numbers.')
    }
    return element('table:table-cell', { ...attributes, 'office:value-type': 'float', 'office:value': value }, [
      paragraph(String(value)),
    ])
  }
  if (typeof value === 'boolean')
    return element(
      'table:table-cell',
      { ...attributes, 'office:value-type': 'boolean', 'office:boolean-value': String(value) },
      [paragraph(shownText(value))],
    )
  if (value === null) return element('table:table-cell', attributes)
  if (typeof value !== 'string') note('Spreadsheet errors were saved with their error text.')
  return element(
    'table:table-cell',
    { ...attributes, 'office:value-type': 'string' },
    shownText(value).split('\n').map(paragraph),
  )
}
const blankCells = (count: number) =>
  element('table:table-cell', { 'table:number-columns-repeated': count === 1 ? undefined : count })
const byPosition = (a: readonly [number, unknown], b: readonly [number, unknown]) => a[0] - b[0]
export function leaveAsOds(book: WorkbookReader, copy: Copy): Left | Refusal {
  const first = book.sheets[0]
  if (first === undefined || book.sheets.length > 256)
    return refuse('unsupported', 'An ODS workbook needs between 1 and 256 sheets')
  if (
    book.structure !== undefined ||
    book.sheets.some(
      (sheet) =>
        sheet.parts.protection !== null ||
        (sheet.parts.rangePolicies?.length ?? 0) > 0 ||
        sheet.visibility !== 'visible' ||
        [...sheet.rowSizes.values(), ...sheet.columnSizes.values()].some((size) => size.hidden),
    )
  )
    return refuse('unsupported', 'ODS conversion cannot preserve hidden or protected ranges and sheets')
  const named = unusableName(book.sheets)
  if (named !== undefined) return refuse('unsupported', named)
  const leaving = whatLeaves(book, copy)
  if (
    leaving.notCurrent.length > 0 ||
    book.sheets.some((sheet) => pivotsOn(book, sheet).some((p) => p.state !== 'current'))
  )
    return refuse('unconfirmed', 'Refresh out-of-date values before exporting ODS')
  const notes = new Set([
    'ODS conversion keeps cell data and supported formulas. Presentation, objects and advanced formatting are omitted.',
  ])
  const note = (message: string) => notes.add(message)
  const names = new Set<string>()
  const defined =
    copy === 'numbers' ? undefined : writeOdsNames({ book, sheet: first }, note, (name) => names.add(name))
  const formats = new NumberFormats({ date1904: book.calculation.date1904 })
  const tables: Element[] = [...odsCalculation(book.calculation)]
  let remaining = 200_000,
    characters = 16_000_000
  for (const sheet of book.sheets) {
    const rows: Element[] = []
    let previous = 0,
      wide = 1
    const data = [...sheet.filledRows]
      .flatMap(([key, cells]) => {
        const row = sheet.rows.positionOf(key)
        return row === undefined ? [] : [[row, cells] as const]
      })
      .sort(byPosition)
    for (const [row, contents] of data) {
      const cells: Element[] = []
      let last = 0
      const listed = [...contents]
        .flatMap(([key, cell]) => {
          const column = sheet.columns.positionOf(key)
          return column === undefined ? [] : [[column, cell] as const]
        })
        .sort(byPosition)
      for (const [column, original] of listed) {
        const cell = leaving.cell(sheet.id, row, column, original),
          value = shownValue(cell)
        if (value === null && cell.formula === undefined) continue
        const formula =
          cell.formula === undefined ? undefined : openFormula(cell.formula, { book, sheet, row, column }, names)
        if (cell.formula !== undefined && formula === undefined) {
          if (value === null) return refuse('unconfirmed', 'Calculate unsupported formulas before exporting ODS')
          note('Unsupported formulas were converted to cached values and will not update.')
        }
        remaining--
        characters -= (formula?.length ?? 0) + (typeof value === 'string' ? value.length : 0)
        if (remaining < 0 || characters < 0)
          return refuse('too_large', 'This workbook exceeds the ODS conversion limit')
        if (column > last + 1) cells.push(blankCells(column - last - 1))
        cells.push(written(value, formula, book.style(cell.style).numberFormat, formats, note))
        last = column
      }
      if (cells.length === 0) continue
      if (row > previous + 1)
        rows.push(element('table:table-row', { 'table:number-rows-repeated': row - previous - 1 }, [blankCells(1)]))
      rows.push(element('table:table-row', {}, cells))
      previous = row
      wide = Math.max(last, wide)
    }
    if (rows.length === 0) rows.push(element('table:table-row', {}, [blankCells(1)]))
    tables.push(
      element('table:table', { 'table:name': sheet.name }, [
        element('table:table-column', { 'table:number-columns-repeated': wide }),
        ...rows,
      ]),
    )
  }
  if (defined !== undefined) tables.push(defined)
  const bytes = odsPackage(tables, [...dateStyles(false), ...dateStyles(true)])
  if (bytes === undefined) return refuse('too_large', 'This workbook exceeds the ODS content size limit')
  return { bytes, notes: [...notes], type: odsType, ending: 'ods', notCurrent: [] }
}
