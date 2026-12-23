import { refuse, type Refusal } from '@office/core'
import { NumberFormats } from '@office/draw'
import { element, type Element, type Node } from '@office/ooxml'
import { pictureIn, shownValue, type Scalar } from '../model/cell.ts'
import { pivotsOn } from '../model/pivot-status.ts'
import { unusableName } from '../model/sheet-name.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { dateIn } from './csv-values.ts'
import { odsCalculation } from './ods-calculation.ts'
import { openError, openFormula, writeOdsNames } from './ods-formulas.ts'
import { odsPackage, odsType } from './ods-package.ts'
import type { Left } from './office-file.ts'
import { OdsFormats } from './write-ods-formats.ts'
import { loadableRules } from './loadable-rules.ts'
import { picturesLeftOut, replacedNotes, shownText, whatLeaves, type Copy } from './what-leaves.ts'

function paragraph(text: string): Element {
  const parts: Node[] = []
  for (const word of text.match(/ +|\t|[^ \t]+/g) ?? []) {
    if (word.startsWith(' ')) parts.push(element('text:s', { 'text:c': word.length }))
    else if (word === '\t') parts.push(element('text:tab'))
    else parts.push(word)
  }
  return element('text:p', {}, parts)
}
function spillingOn(sheet: SheetReader): ReadonlySet<string> {
  const from = new Set<string>()
  for (const [, cells] of sheet.filledRows)
    for (const [, { spilledFrom }] of cells) {
      if (spilledFrom === undefined) continue
      from.add(`${sheet.rows.positionOf(spilledFrom.row)} ${sheet.columns.positionOf(spilledFrom.column)}`)
    }
  return from
}
interface OpenFormula {
  readonly text: string
  readonly matrix: boolean
}
interface Looks {
  readonly formats: NumberFormats
  readonly styles: OdsFormats
}
function written(
  value: Scalar,
  formula: OpenFormula | undefined,
  format: string,
  { formats, styles }: Looks,
  note: (message: string) => void,
): Element {
  const style = value === null ? undefined : styles.nameOf(format),
    spans = formula?.matrix === true ? 1 : undefined,
    attributes = {
      'table:formula': formula?.text,
      'table:number-matrix-columns-spanned': spans,
      'table:number-matrix-rows-spanned': spans,
      'table:style-name': style,
    }
  if (value !== null && style === undefined && !/^general$/i.test(format))
    note('Some number formats have no equal in ODS and were left out.')
  if (typeof value === 'number') {
    if (
      formats.isDate(format) &&
      formats
        .code(format)
        .sections[0]?.pieces.some((part) => part.kind === 'date' && (part.letter === 'y' || part.letter === 'd')) ===
        true
    ) {
      const whole = Number.isInteger(value)
      const text = formats.show(value, whole ? 'yyyy-mm-dd' : 'yyyy-mm-dd hh:mm:ss').text,
        usual = whole ? 'yyyy-mm-dd' : 'yyyy-mm-dd hh:mm:ss'
      if (dateIn(text) !== undefined)
        return element(
          'table:table-cell',
          {
            ...attributes,
            'table:style-name': style ?? styles.nameOf(usual),
            'office:value-type': 'date',
            'office:date-value': text.replace(' ', 'T'),
          },
          [paragraph(style === undefined ? text : formats.show(value, format).text)],
        )
      note('Dates outside the supported calendar were saved as serial numbers.')
    }
    const seen = style === undefined ? undefined : formats.show(value, format)
    return element('table:table-cell', { ...attributes, 'office:value-type': 'float', 'office:value': value }, [
      paragraph(seen === undefined || seen.impossible ? String(value) : seen.text),
    ])
  }
  if (typeof value === 'boolean')
    return element(
      'table:table-cell',
      { ...attributes, 'office:value-type': 'boolean', 'office:boolean-value': String(value) },
      [paragraph(shownText(value))],
    )
  if (value === null) return element('table:table-cell', attributes)
  const error = typeof value === 'string' ? undefined : (formula?.text ?? openError(value.error))
  if (typeof value !== 'string' && error === undefined) note('Spreadsheet errors were saved with their error text.')
  return element(
    'table:table-cell',
    {
      ...attributes,
      'table:formula': error ?? formula?.text,
      'office:value-type': 'string',
      'office:string-value': error === undefined ? undefined : '',
    },
    shownText(value).split('\n').map(paragraph),
  )
}
const blankCells = (count: number) =>
  element('table:table-cell', { 'table:number-columns-repeated': count === 1 ? undefined : count })
const matching = /\b(?:COUNTIFS?|SUMIFS?|AVERAGEIFS?|MAXIFS|MINIFS|MATCH|XMATCH|[HV]?LOOKUP|XLOOKUP|SEARCH|D[A-Z]+)\(/
const byPosition = (a: readonly [number, unknown], b: readonly [number, unknown]) => a[0] - b[0]
export function leaveAsOds(given: WorkbookReader, copy: Copy): Left | Refusal {
  const { book, names: changedNames } = loadableRules(given),
    first = book.sheets[0]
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
    ...replacedNotes(leaving.replaced, { sheets: book.sheets, others: changedNames }),
  ])
  const note = (message: string) => notes.add(message)
  const names = new Set<string>()
  const defined =
    copy === 'numbers' ? undefined : writeOdsNames({ book, sheet: first }, note, (name) => names.add(name))
  const looks = { formats: new NumberFormats({ date1904: book.calculation.date1904 }), styles: new OdsFormats() }
  let hasPatterns = false
  const tables: Element[] = []
  let remaining = 200_000,
    characters = 16_000_000
  for (const sheet of book.sheets) {
    const rows: Element[] = []
    let previous = 0,
      wide = 1
    const spilling = spillingOn(sheet)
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
        if (pictureIn(cell) !== undefined) note(picturesLeftOut)
        if (value === null && cell.formula === undefined) continue
        const formula =
          cell.formula === undefined || spilling.has(`${row} ${column}`)
            ? undefined
            : openFormula(cell.formula, { book, sheet, row, column }, names)
        if (cell.formula !== undefined && formula === undefined) {
          if (value === null) return refuse('unconfirmed', 'Calculate unsupported formulas before exporting ODS')
          note('Unsupported formulas were converted to cached values and will not update.')
        }
        hasPatterns ||= formula !== undefined && matching.test(formula)
        remaining--
        characters -= (formula?.length ?? 0) + (typeof value === 'string' ? value.length : 0)
        if (remaining < 0 || characters < 0)
          return refuse('too_large', 'This workbook exceeds the ODS conversion limit')
        if (column > last + 1) cells.push(blankCells(column - last - 1))
        const matrix = cell.formula?.kind === 'dynamic'
        cells.push(
          written(
            value,
            formula === undefined ? undefined : { text: formula, matrix },
            book.style(cell.style).numberFormat,
            looks,
            note,
          ),
        )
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
  const bytes = odsPackage([...odsCalculation(book.calculation, hasPatterns), ...tables], looks.styles.styles)
  if (bytes === undefined) return refuse('too_large', 'This workbook exceeds the ODS content size limit')
  return { bytes, notes: [...notes], type: odsType, ending: 'ods', notCurrent: [] }
}
