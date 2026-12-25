import { columnPosition } from '../model/address.ts'
import type { Area, Formula, Result } from '../model/cell.ts'
import type { FormulaShape } from '../model/formula-shape.ts'
import { columnKey, mostColumns, mostRows, rowKey } from '../model/ids.ts'
import type { Sheet } from '../model/workbook.ts'

const unusual = /[^\t\n\r -~]|_xlop\./i,
  needsReading = /[:[]/,
  longest = 8_192
interface Pattern {
  readonly words: string
  readonly references: number
}
export function patternOf(text: string, row: number, column: number): Pattern | undefined {
  if (text.length > longest || unusual.test(text)) return undefined
  const spots = /'(?:[^']|'')*'|"(?:[^"]|"")*"|(?<![\w.\\$])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w.([!?\\])(:?)/g
  let words = '',
    from = 0,
    references = 0,
    start: { readonly row: number; readonly column: number } | undefined
  for (const match of text.matchAll(spots)) {
    const between = text.slice(from, match.index)
    if (needsReading.test(between) || (start !== undefined && between !== '')) return undefined
    from = match.index + match[0].length
    const [whole, stillColumn = '', letters, stillRow = '', digits, colon] = match
    if (letters === undefined) {
      if (start !== undefined) return undefined
      words += between + whole
      continue
    }
    const across = columnPosition(letters),
      down = Number(digits)
    if (across > mostColumns || down < 1 || down >= mostRows) return undefined
    words += `${between}\u0001${stillColumn}${stillColumn === '' ? across - column : across},${stillRow}${stillRow === '' ? down - row : down}`
    if (start !== undefined) {
      if (colon === ':') return undefined
      words += `${start.row > down ? '^' : ''}${start.column > across ? '<' : ''}`
      if (start.column === 1 && across === mostColumns) return undefined
      start = undefined
    } else {
      references++
      words += `${colon ?? ''}\u0002`
      if (colon === ':') start = { row: down, column: across }
    }
  }
  const rest = text.slice(from)
  return start !== undefined || needsReading.test(rest) ? undefined : { words: words + rest, references }
}
interface Place {
  readonly row: number
  readonly column: number
  readonly result: Result
  readonly style: number
  readonly kind: Formula['kind']
  readonly area?: Area
}
const blockAt = ({ kind, area, row, column }: Place): string =>
  area === undefined
    ? kind
    : `${kind} ${area.fromRow - row},${area.fromColumn - column},${area.toRow - row},${area.toColumn - column}`
export class RepeatedFormulas {
  readonly #sheet: Sheet
  readonly #known = new Map<string, FormulaShape>()
  constructor(sheet: Sheet) {
    this.#sheet = sheet
  }
  put(text: string, place: Place, read: () => Formula): Formula {
    const { row, column, result, style } = place,
      pattern = patternOf(text, row, column),
      words = pattern === undefined ? '' : `${blockAt(place)}\u0003${pattern.words}`,
      known = pattern === undefined ? undefined : this.#known.get(words),
      [down, across] = [rowKey(row), columnKey(column)],
      formula = known === undefined ? read() : known.at(down, across)
    this.#sheet.putCell(
      down,
      across,
      { typed: null, rich: undefined, formula, result, spilledFrom: undefined, style },
      known,
    )
    if (pattern === undefined || known !== undefined) return formula
    const shape = this.#sheet.formulaShape(down, across)
    if (shape !== undefined && formula.parts.filter((part) => typeof part !== 'string').length === pattern.references)
      this.#known.set(words, shape)
    return formula
  }
}
