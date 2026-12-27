import { columnLetters, quotedSheet } from '../model/address.ts'
import { withoutNoise } from '../model/digits.ts'
import { boxOfReference } from '../calculator/formula-reference.ts'
import { span } from '../model/boxes.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { ModelCheck } from './model-checks.ts'
import { sideBySide, type Compared, type Line } from './statement-lines.ts'

const assets = /^total assets\b/,
  bothSides =
    /^total (?:liabilities|equity|(?:share|stock)holders? equity|capital|funds)\b.*(?:and|&|\+|,|\/).*(?:equity|liabilities|capital|funds|deficit)/,
  liabilities = /^total liabilities$/,
  equity = /^total (?:(?:share|stock)holders? |owners? |common )?(?:equity|deficit)$/,
  heldCash = /^(?:total )?(?:cash|cash (?:and|&) (?:cash |bank )?(?:equivalents?|balances?|bank)|cash at bank)(?:$|,)/,
  closingCash =
    /^(?:(?:ending|closing|year end|period end)\b.*\bcash\b.*|cash\b.*\b(?:ending|closing|end of|at end)\b.*|closing balance of cash)$/,
  ownCheck = /\b(?:check|checks|balanced|difference should be|should be zero|must be zero)\b/,
  settingOfCheck = /\b(?:tolerance|threshold)\b/,
  spending =
    /\b(?:costs?|cogs|expenses?|opex|capex|capital expenditures?|depreciation|amortisation|amortization|taxes|dividends? paid|repayments?)\b/,
  notSpending =
    /\b(?:%|percent|margin|growth|ratio|per|rate|before|excluding|cumulative|accumulated|net|change|increase|savings?|cash|balance|left|after|difference|float|minimum|available)\b/,
  earning = /^(?:total |net )?(?:revenues?|sales|turnover|income from .*)\b/,
  result = /\b(?:profit|ebitda?|earnings|net income|operating income|cash flow|margin)\b/
const mostShown = 6,
  nameOf = ({ sheet, row }: Line, column?: number): string =>
    `${quotedSheet(sheet.name)}!${column === undefined ? `${row}:${row}` : `${columnLetters(column)}${row}`}`
const isApart = ({ one, other }: Compared): boolean =>
  Math.abs(one - other) > Math.max(1e-6, 1e-6 * Math.max(Math.abs(one), Math.abs(other)))
function compared(
  kind: ModelCheck['kind'],
  what: string,
  one: Line,
  others: readonly Line[],
  sides: readonly Compared[],
): readonly ModelCheck[] {
  const apart = sides.filter(isApart),
    where = `${nameOf(one)} against ${others.map((o) => nameOf(o)).join(' plus ')}`
  if (sides.length === 0) return []
  if (apart.length === 0)
    return [{ place: nameOf(one), kind, passes: true, says: `${what} in all ${sides.length} columns: ${where}` }]
  const shown = apart
    .slice(0, mostShown)
    .map((c) => `${columnLetters(c.column)}${one.row} by ${withoutNoise(c.one - c.other)}`)
    .join(', ')
  return [
    {
      place: nameOf(one, apart[0]?.column),
      kind,
      passes: false,
      says: `${what} in ${sides.length - apart.length} of ${sides.length} columns only: ${where}. Apart at ${shown}${apart.length > mostShown ? ` and ${apart.length - mostShown} more` : ''}`,
    },
  ]
}
export function balances(book: WorkbookReader, lines: readonly Line[]): readonly ModelCheck[] {
  return lines
    .filter((l) => assets.test(l.label))
    .flatMap((total, i, all) => {
      const next = all[i + 1]?.row ?? Infinity,
        after = lines.filter((l) => l.row > total.row && l.row < next),
        both = after.find((l) => bothSides.test(l.label)),
        owed = after.find((l) => liabilities.test(l.label)),
        owned = after.find((l) => equity.test(l.label)),
        others = both !== undefined ? [both] : owed !== undefined && owned !== undefined ? [owed, owned] : []
      return others.length === 0
        ? []
        : compared('balance', 'The balance sheet balances', total, others, sideBySide(book, total, others))
    })
}
export function cashTies(book: WorkbookReader, lines: readonly Line[]): readonly ModelCheck[] {
  const ends = lines.filter((l) => closingCash.test(l.label)),
    held = lines
      .filter((l) => assets.test(l.label))
      .flatMap((total) => {
        const above = lines.filter((l) => l.sheet === total.sheet && l.row < total.row && heldCash.test(l.label))
        return above.slice(-1)
      })
  return held.flatMap((one) => {
    const near = ends.filter((l) => l.sheet === one.sheet),
      end = near.find((l) => l.row > one.row) ?? near.at(-1) ?? ends[0]
    return end === undefined || end === one
      ? []
      : compared('cash', 'Cash ties to the cash flow', one, [end], sideBySide(book, one, [end]))
  })
}
export const ownChecks = (lines: readonly Line[]): readonly ModelCheck[] =>
  lines
    .filter((l) => ownCheck.test(l.label) && !settingOfCheck.test(l.label))
    .flatMap((line) => {
      const off = [...line.numbers].filter(([, n]) => Math.abs(n) > 1e-3 && n !== 1)
      return off.length === 0
        ? []
        : [
            {
              place: nameOf(line, off[0]?.[0]),
              kind: 'own_check' as const,
              passes: false,
              says: `The workbook has its own check here ("${line.label}") and ${off.length} of its ${line.numbers.size} numbers are not zero`,
              value: String(withoutNoise(off[0]?.[1] ?? 0)),
            },
          ]
    })
export function signs(lines: readonly Line[]): readonly ModelCheck[] {
  const costs = lines.filter((l) => spending.test(l.label) && !notSpending.test(l.label)),
    found: ModelCheck[] = []
  for (const line of costs) {
    const values = [...line.numbers].filter(([, n]) => n !== 0),
      minus = values.filter(([, n]) => n < 0),
      plus = values.filter(([, n]) => n > 0),
      odd = minus.length < plus.length ? minus : plus
    if (values.length === 0) continue
    if (odd.length > 0 && values.length >= 4 && odd.length <= values.length / 4)
      found.push({
        place: nameOf(line, odd[0]?.[0]),
        kind: 'sign',
        passes: false,
        says: `"${line.label}" has the opposite sign here from its other ${values.length - odd.length} columns`,
        value: String(withoutNoise(odd[0]?.[1] ?? 0)),
      })
  }
  return found
}

export function wrongSums(sheet: SheetReader, lines: readonly Line[]): readonly ModelCheck[] {
  const byRow = new Map(lines.map((l) => [l.row, l]))
  return lines.flatMap((total): readonly ModelCheck[] => {
    for (const column of total.numbers.keys()) {
      const rows = summedBy(sheet, total.row, column)
      if (rows === undefined) continue
      const costs = rows.flatMap((row): readonly (readonly [Line, number])[] => {
          const line = byRow.get(row),
            value = line?.numbers.get(column) ?? 0
          return line === undefined ||
            value === 0 ||
            !spending.test(line.label) ||
            notSpending.test(line.label) ||
            /deprec|amorti/.test(line.label)
            ? []
            : [[line, value]]
        }),
        plus = costs.filter(([, n]) => n > 0),
        minus = costs.filter(([, n]) => n < 0),
        hasEarned = rows.some((row) => {
          const line = byRow.get(row)
          return line !== undefined && earning.test(line.label) && (line.numbers.get(column) ?? 0) > 0
        }),
        named = (its: typeof costs): string =>
          its
            .slice(0, mostShown)
            .map(([l]) => `"${l.label}" on row ${l.row}`)
            .join(', ')
      if (plus.length > 0 && hasEarned && result.test(total.label))
        return [
          {
            place: nameOf(total, column),
            kind: 'sign',
            passes: false,
            says: `"${total.label}" adds ${named(plus)} to revenue instead of taking it off`,
          },
        ]
      if (plus.length > 0 && minus.length > 0)
        return [
          {
            place: nameOf(total, column),
            kind: 'sign',
            passes: false,
            says: `"${total.label}" adds costs with different signs: ${named(minus)} below zero, ${named(plus)} above zero`,
          },
        ]
      return []
    }
    return []
  })
}
function summedBy(sheet: SheetReader, row: number, column: number): readonly number[] | undefined {
  const rowKey = sheet.rows.keyAt(row),
    columnKey = sheet.columns.keyAt(column),
    formula = rowKey === undefined || columnKey === undefined ? undefined : sheet.cell(rowKey, columnKey)?.formula
  if (formula?.kind !== 'plain') return undefined
  const text = formula.parts
    .map((part) => (typeof part === 'string' ? part : '§'))
    .join('')
    .replaceAll(/\s/g, '')
  if (!/^=?(?:SUM\(§(?:,§)*\)|\+?§(?:\+§)+)$/i.test(text)) return undefined
  const boxes = formula.parts.flatMap((part) => (typeof part === 'string' ? [] : [boxOfReference(sheet, part)]))
  if (
    formula.parts.some((part) => typeof part !== 'string' && part.sheet !== undefined && part.sheet !== sheet.id) ||
    boxes.some((b) => b?.fromColumn !== column || b.toColumn !== column || b.toRow - b.fromRow > 200)
  )
    return undefined
  return boxes.flatMap((b) => (b === undefined ? [] : span(b.fromRow, b.toRow)))
}
