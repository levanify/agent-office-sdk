import type { CellReply, Refusal } from '@office/core'
import { calculatorOf } from '../calculator/calculate.ts'
import { vendorOf, vendorsIn } from '../calculator/vendor-functions.ts'
import { quotedSheet } from '../model/address.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { cellAt, cellReply, shownText, type Spot } from './cell-reply.ts'
import { cellName, notThere, spotAt } from './places.ts'

export interface VendorCall {
  readonly source: string
  readonly function: string
  readonly inputs: readonly { readonly name: string; readonly says: string; readonly value?: string }[]
}
export interface VendorReply {
  readonly place: string
  readonly formula: string
  readonly calls: readonly VendorCall[]
  readonly state: CellReply['state']
  readonly value?: CellReply['value']
}
export interface VendorPage {
  readonly addIns: readonly VendorReply[]
  readonly notes: readonly string[]
  readonly next?: string
}
function inputsFrom(text: string, open: number): readonly string[] {
  const found: string[] = []
  let depth = 0,
    quote: string | undefined,
    from = open + 1
  for (let i = open; i < text.length; i++) {
    const c = text[i]
    if (quote !== undefined) {
      if (c === quote) quote = undefined
    } else if (c === '"' || c === "'") quote = c
    else if (c === '(' || c === '{' || c === '[') depth++
    else if (c === ')' || c === '}' || c === ']') {
      if (--depth > 0) continue
      const last = text.slice(from, i).trim()
      return found.length === 0 && last === '' ? [] : [...found, last]
    } else if (c === ',' && depth === 1) {
      found.push(text.slice(from, i).trim())
      from = i + 1
    }
  }
  return found
}
const isCell = /^(?:(?:'(?:[^']|'')+'|[\w.\u0080-\uffff]+)!)?\$?[A-Z]{1,3}\$?\d{1,7}$/i
export function callsIn(book: WorkbookReader, spot: Spot, formula: string): readonly VendorCall[] {
  const plain = formula.replaceAll(/"(?:[^"]|"")*"/g, (quoted) => `"${' '.repeat(quoted.length - 2)}"`)
  return [...plain.matchAll(/(?<![\w.\\?\u0080-\uffff])([A-Z_][\w.]*)\s*\(/gi)].flatMap((m) => {
    const [whole, called = ''] = m,
      vendor = vendorOf(called)
    if (vendor === undefined) return []
    const { source, takes } = vendor
    return [
      {
        source,
        function: called,
        inputs: inputsFrom(formula, m.index + whole.length - 1).map((says, i) => {
          const at = isCell.test(says)
              ? spotAt(book, says.includes('!') ? says : `${quotedSheet(spot.sheet.name)}!${says}`)
              : undefined,
            value =
              at === undefined
                ? /^"((?:[^"]|"")*)"$/.exec(says)?.[1]?.replaceAll('""', '"')
                : shownText(book, cellAt({ sheet: at.sheet, row: at.box.fromRow, column: at.box.fromColumn }))
          return {
            name: takes[Math.min(i, takes.length - 1)] ?? 'input',
            says,
            ...(value === undefined ? {} : { value }),
          }
        }),
      },
    ]
  })
}
function* vendorSpots(book: WorkbookReader): Generator<Spot> {
  const known = calculatorOf(book)?.onlyExcel()
  if (known !== undefined) {
    const at = known
      .flatMap(({ sheet: id, row, column }) => {
        const sheet = book.sheet(id),
          r = sheet?.rows.positionOf(row),
          c = sheet?.columns.positionOf(column)
        return sheet === undefined || r === undefined || c === undefined ? [] : [{ sheet, row: r, column: c }]
      })
      .sort((a, b) =>
        a.sheet !== b.sheet
          ? book.sheets.indexOf(a.sheet) - book.sheets.indexOf(b.sheet)
          : a.row === b.row
            ? a.column - b.column
            : a.row - b.row,
      )
    yield* at
    return
  }
  for (const sheet of book.sheets)
    for (const [rowKey, line] of sheet.filledRows)
      for (const [columnKey, cell] of line) {
        const row = sheet.rows.positionOf(rowKey),
          column = sheet.columns.positionOf(columnKey)
        if (cell.formula !== undefined && row !== undefined && column !== undefined) yield { sheet, row, column }
      }
}
export function vendorsOf(
  book: WorkbookReader,
  {
    place,
    after,
    limit,
  }: { readonly place: string | undefined; readonly after: string | undefined; readonly limit: number },
): VendorPage | Refusal {
  const only = place === undefined ? undefined : spotAt(book, place),
    from = after === undefined ? 0 : Number(after),
    found: VendorReply[] = [],
    sources = new Map<string, number>()
  if (place !== undefined && only === undefined) return notThere(book, place)
  let all = 0
  for (const spot of vendorSpots(book)) {
    const { sheet, row, column } = spot
    if (
      only !== undefined &&
      (only.sheet !== sheet ||
        row < only.box.fromRow ||
        row > only.box.toRow ||
        column < only.box.fromColumn ||
        column > only.box.toColumn)
    )
      continue
    const cell = cellAt(spot),
      whose = cell?.formula === undefined ? [] : vendorsIn(cell.formula)
    if (whose.length === 0) continue
    for (const one of whose) sources.set(one, (sources.get(one) ?? 0) + 1)
    if (all++ < from || found.length >= limit) continue
    const { formula = '', state, value, lastKnown, error } = cellReply(book, spot, cell),
      last = value ?? lastKnown ?? error
    found.push({
      place: cellName(sheet, row, column),
      formula,
      calls: callsIn(book, spot, formula),
      state,
      ...(last === undefined ? {} : { value: last }),
    })
  }
  return {
    addIns: found,
    notes:
      all === 0
        ? ['No formula here needs an Excel add-in']
        : [
            `${[...sources].map(([source, n]) => `${n} from ${source}`).join(', ')}. Each holds its last saved value. Only Excel with the add-in and a licence can refresh them. To bring in new values and keep the formulas, use confirmResults with "values"`,
          ],
    ...(from + found.length < all ? { next: String(from + found.length) } : {}),
  }
}
