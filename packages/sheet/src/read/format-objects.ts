import { placeFrom, refuse, type Refusal } from '@office/core'
import { FormulaAnswers } from '../calculator/formula-answers.ts'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { displayRules } from '../layout/rules.ts'
import { acrossSaid, downSaid } from '../model/alignment-words.ts'
import { TableLooks } from '../calculator/table-looks.ts'
import { readSpot, splitSheet } from '../model/address.ts'
import { boxIn } from '../model/boxes.ts'
import type { StoredFormula } from '../model/cell.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import { plainColour } from '../model/plain-colour.ts'
import { placeOfCell } from '../model/place.ts'
import type { FormatRule } from '../model/sheet-parts.ts'
import type { Colour } from '../model/style.ts'
import type { WorkbookReader, SheetReader } from '../model/workbook.ts'
import { markOf } from './marks.ts'
import type { ObjectPage } from './objects.ts'
import { boxName, cellName, notThere } from './places.ts'

function definition(book: WorkbookReader, sheet: SheetReader, rule: FormatRule, priority: number) {
  const areas = rule.areas.flatMap((area) => {
    const box = boxIn(sheet, area)
    return box === undefined ? [] : [boxName({ sheet, whole: 'cells', box })]
  })
  const first = rule.areas[0],
    corner = first === undefined ? undefined : boxIn(sheet, first)
  const formula = (stored: StoredFormula) =>
    writeFormula(loadFormula(stored), {
      book,
      sheet,
      ...(corner === undefined ? {} : { row: corner.fromRow, column: corner.fromColumn }),
    })
  const {
    kind,
    stop,
    compare,
    text,
    rank,
    percent,
    bottom,
    below,
    equalAverage,
    deviations,
    period,
    icons,
    reversed,
    valueShown,
    style,
  } = rule
  const stops = rule.stops.map(({ at, value, colour, inclusive }) => ({
    at,
    colour,
    inclusive,
    value: value === undefined ? undefined : formula(value),
  }))
  return {
    kind: 'conditionalFormat' as const,
    id: placeFrom(rule.id),
    place: areas[0] ?? sheet.name,
    text: JSON.stringify({
      priority,
      areas,
      kind,
      stop,
      compare,
      formulas: rule.formulas.map(formula),
      text,
      rank,
      percent,
      bottom,
      below,
      equalAverage,
      deviations,
      period,
      stops,
      icons,
      reversed,
      valueShown,
      style,
    }),
  }
}

function appearance(book: WorkbookReader, sheet: SheetReader, row: number, column: number): ObjectPage | Refusal {
  const r = sheet.rows.keyAt(row),
    c = sheet.columns.keyAt(column)
  if (r === undefined || c === undefined) return refuse('deleted', 'The cell is outside the sheet')
  const id = placeOfCell(sheet.id, r, c),
    mark = markOf(book, id)
  const colour = (value: Colour | undefined) => plainColour(value, book.theme)
  const tables = new TableLooks(book, sheet),
    rules = displayRules(book, sheet, { colour }, new FormulaAnswers(book).ask)
  const cell = sheet.cell(r, c),
    base = tables.dress(row, column, book.style(cell?.style ?? inheritedStyle(sheet, r, c)))
  const { matched, result } = rules.inspect(row, column, cell, base)
  const { font, fill, borders, numberFormat, alignment } = result?.style ?? base
  const text = JSON.stringify({
    matched,
    fill: fill.pattern === 'none' ? null : (colour(fill.colour) ?? null),
    pattern: fill.pattern,
    colour: colour(font.colour) ?? '#000000',
    bold: font.bold,
    italic: font.italic,
    underline: font.underline,
    strike: font.strike,
    borders,
    numberFormat,
    alignment: { ...alignment, across: acrossSaid(alignment.across), down: downSaid(alignment.down) },
    bar: result?.bar,
    icon: result?.icon,
    valueHidden: result?.valueHidden ?? false,
    notExact: [...rules.doubts, ...tables.notExact],
  })
  return {
    objects: [{ id, kind: 'cellFormat', place: cellName(sheet, row, column), text }],
    marks: mark === undefined ? new Map() : new Map([[id, mark]]),
  }
}

export function formatObjects(
  book: WorkbookReader,
  address: string,
  limit: number,
  after: string | undefined,
  incompatible: boolean,
): ObjectPage | Refusal | undefined {
  const { sheet: name, rest } = splitSheet(address)
  if (name === undefined || (rest !== '@formats' && !rest.startsWith('@formats:'))) return undefined
  if (incompatible) return refuse('invalid', 'Inspect conditional formats separately from other previews')
  const sheet = book.sheetNamed(name)
  if (sheet === undefined) return notThere(book, address)
  if (!Number.isSafeInteger(limit) || limit < 1 || limit > 500)
    return refuse('invalid', 'Choose between 1 and 500 rules')
  if (rest !== '@formats') {
    const spot = readSpot(rest.slice('@formats:'.length)),
      box = spot?.box
    if (
      spot?.sheet !== undefined ||
      spot?.whole !== 'cells' ||
      box === undefined ||
      box.fromColumn !== box.toColumn ||
      box.fromRow !== box.toRow ||
      after !== undefined
    )
      return refuse('invalid', 'Inspect one cell such as Sheet1!@formats:B2')
    return appearance(book, sheet, box.fromRow, box.fromColumn)
  }
  const rules = sheet.parts.formatRules.toSorted((a, b) => a.priority - b.priority),
    offset = Number(after ?? 0)
  if (!Number.isSafeInteger(offset) || offset < 0 || offset >= Math.max(1, rules.length))
    return refuse('invalid', 'Use the next page of conditional formats')
  const objects = rules
    .slice(offset, offset + limit)
    .map((rule, index) => definition(book, sheet, rule, offset + index + 1))
  return { objects, marks: new Map(), ...(offset + limit < rules.length ? { next: String(offset + limit) } : {}) }
}
