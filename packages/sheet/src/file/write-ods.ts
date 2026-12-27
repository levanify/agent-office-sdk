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
import { hiddenKept, OdsLines } from './ods-lines.ts'
import { odsTable, type FilledRow } from './write-ods-table.ts'
import { OdsFormats } from './write-ods-formats.ts'
import { loadableRules } from './loadable-rules.ts'
import { pivotsLeftAsValues } from './pivots-left-as-values.ts'
import { picturesLeftOut, removedNotes, replacedNotes, shownText, whatLeaves, type Copy } from './what-leaves.ts'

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
const matching = /\b(?:COUNTIFS?|SUMIFS?|AVERAGEIFS?|MAXIFS|MINIFS|MATCH|XMATCH|[HV]?LOOKUP|XLOOKUP|SEARCH|D[A-Z]+)\(/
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
        sheet.visibility === 'veryHidden',
    )
  )
    return refuse(
      'unsupported',
      'ODS conversion cannot preserve protected ranges and sheets, or sheets that only code can show',
    )
  const named = unusableName(book.sheets)
  if (named !== undefined) return refuse('unsupported', named)
  const leaving = whatLeaves(book, copy)
  if (
    leaving.notCurrent.length > 0 ||
    book.sheets.some((sheet) => pivotsOn(book, sheet).some((p) => p.state !== 'current'))
  )
    return refuse('unconfirmed', 'Refresh out-of-date values before exporting ODS')
  const notes = new Set([
    'ODS conversion keeps cell data, supported formulas, the look of numbers, merged cells, hidden rows, columns and sheets, column widths and row heights. Other formatting and objects are omitted.',
    ...pivotsLeftAsValues(book),
    ...replacedNotes(leaving.replaced, { sheets: book.sheets, others: changedNames }),
    ...removedNotes(leaving),
  ])
  const note = (message: string) => notes.add(message)
  if (
    book.sheets.some(
      (sheet) =>
        sheet.visibility !== 'visible' ||
        [...sheet.rowSizes.values(), ...sheet.columnSizes.values()].some((size) => size.hidden),
    )
  )
    note(hiddenKept)
  const names = new Set<string>()
  const defined =
    copy === 'numbers' ? undefined : writeOdsNames({ book, sheet: first }, note, (name) => names.add(name))
  const looks = { formats: new NumberFormats({ date1904: book.calculation.date1904 }), styles: new OdsFormats() },
    lines = new OdsLines()
  let hasPatterns = false
  const tables: Element[] = []
  let remaining = 200_000,
    characters = 16_000_000
  for (const sheet of book.sheets) {
    const filled = new Map<number, FilledRow>()
    const spilling = spillingOn(sheet)
    for (const [rowKey, contents] of sheet.filledRows) {
      const row = sheet.rows.positionOf(rowKey),
        cells = new Map<number, Element>()
      if (row === undefined) continue
      for (const [columnKey, original] of contents) {
        const column = sheet.columns.positionOf(columnKey)
        if (column === undefined) continue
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
        const matrix = cell.formula?.kind === 'dynamic'
        cells.set(
          column,
          written(
            value,
            formula === undefined ? undefined : { text: formula, matrix },
            book.style(cell.style).numberFormat,
            looks,
            note,
          ),
        )
      }
      if (cells.size > 0) filled.set(row, cells)
    }
    tables.push(odsTable({ book, sheet, filled, lines }))
  }
  if (defined !== undefined) tables.push(defined)
  const bytes = odsPackage(
    [...odsCalculation(book.calculation, hasPatterns), ...tables],
    [...lines.styles, ...looks.styles.styles],
  )
  if (bytes === undefined) return refuse('too_large', 'This workbook exceeds the ODS content size limit')
  return { bytes, notes: [...notes], type: odsType, ending: 'ods', notCurrent: [] }
}
