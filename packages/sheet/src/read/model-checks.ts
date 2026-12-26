import type { Refusal } from '@office/core'
import { shapeOf } from '../calculator/column-formula.ts'
import type { Cell, Formula } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { wrongOn, type Check } from './checks.ts'
import { boxName, notThere, spotAt } from './places.ts'
import { balances, cashTies, ownChecks, signs, wrongSums } from './statement-checks.ts'
import { typedNumbersIn } from './typed-numbers.ts'
import { linesOn } from './statement-lines.ts'

export interface ModelCheck {
  readonly place: string
  readonly kind: 'balance' | 'cash' | 'own_check' | 'error' | 'not_current' | 'differs' | 'sign' | 'number_in_formula'
  readonly passes: boolean
  readonly says: string
  readonly value?: string
}
export interface ModelPage {
  readonly checks: readonly ModelCheck[]
  readonly notes: readonly string[]
  readonly next?: string
}
const inOrder: readonly ModelCheck['kind'][] = [
    'balance',
    'cash',
    'own_check',
    'error',
    'not_current',
    'differs',
    'sign',
    'number_in_formula',
  ],
  mostOfAKind = 500,
  longestLapse = 3,
  measures: ReadonlySet<string> = new Set(['4', '12', '52', '100', '360', '365', '366', '1000', '1000000'])
class Problems {
  readonly #found = new Map<ModelCheck['kind'], ModelCheck[]>()
  readonly #count = new Map<ModelCheck['kind'], number>()
  readonly add = (check: ModelCheck): void => {
    const list = this.#found.get(check.kind) ?? []
    this.#found.set(check.kind, list)
    if (!check.passes) this.#count.set(check.kind, (this.#count.get(check.kind) ?? 0) + 1)
    if (list.length < mostOfAKind) list.push(check)
  }
  get all(): readonly ModelCheck[] {
    return inOrder.flatMap((kind) =>
      (this.#found.get(kind) ?? []).toSorted((a, b) => Number(a.passes) - Number(b.passes)),
    )
  }
  readonly count = (kind: ModelCheck['kind']): number => this.#count.get(kind) ?? 0
}
const byColumn = (
  sheet: SheetReader,
  cells: Iterable<readonly [Parameters<SheetReader['columns']['positionOf']>[0], Cell]>,
) =>
  [...cells]
    .flatMap(([key, cell]) => {
      const column = sheet.columns.positionOf(key)
      return column === undefined ? [] : [{ column, cell }]
    })
    .sort((a, b) => a.column - b.column)
interface Stretch {
  readonly shape: string
  readonly formula: Formula | undefined
  readonly from: number
  readonly to: number
}
interface Block {
  readonly numbers: string
  readonly from: number
  readonly to: number
  readonly fromRow: number
  readonly toRow: number
}
function blocksOf(rows: readonly (Omit<Block, 'fromRow' | 'toRow'> & { readonly row: number })[]): readonly Block[] {
  const blocks: Block[] = [],
    newest = new Map<string, number>()
  for (const { row, ...its } of rows.toSorted((a, b) => a.row - b.row)) {
    const key = `${its.from}/${its.to}/${its.numbers}`,
      at = newest.get(key) ?? -1,
      above = blocks[at]
    if (above?.toRow === row - 1) blocks[at] = { ...above, toRow: row }
    else newest.set(key, blocks.push({ ...its, fromRow: row, toRow: row }) - 1)
  }
  return blocks
}
function unevenRows(book: WorkbookReader, sheet: SheetReader): readonly ModelCheck[] {
  const found: ModelCheck[] = [],
    typed: Parameters<typeof blocksOf>[0][number][] = []
  for (const [key, cells] of sheet.filledRows) {
    const row = sheet.rows.positionOf(key)
    if (row === undefined) continue
    const stretches: Stretch[] = []
    for (const { column, cell } of byColumn(sheet, cells)) {
      const shape =
          cell.formula?.kind === 'plain'
            ? shapeOf(book, sheet, cell.formula, row, column)
            : cell.formula === undefined && typeof cell.typed === 'number'
              ? 'typed'
              : '',
        last = stretches.at(-1)
      if (last?.shape === shape && last.to + 1 === column) stretches[stretches.length - 1] = { ...last, to: column }
      else stretches.push({ shape, formula: cell.formula, from: column, to: column })
    }
    const placeOf = ({ from, to }: Stretch): string =>
      boxName({ sheet, box: { fromRow: row, toRow: row, fromColumn: from, toColumn: to }, whole: 'cells' })
    for (const stretch of stretches) {
      const numbers =
        stretch.formula === undefined ? [] : typedNumbersIn(stretch.formula).filter((n) => !measures.has(n))
      if (numbers.length > 0)
        typed.push({ row, from: stretch.from, to: stretch.to, numbers: [...new Set(numbers)].join(', ') })
    }
    for (const [i, lapse] of stretches.entries()) {
      const before = stretches[i - 1],
        after = stretches[i + 1],
        size = lapse.to - lapse.from + 1
      if (
        lapse.shape === '' ||
        before === undefined ||
        after === undefined ||
        before.shape !== after.shape ||
        before.shape === 'typed' ||
        before.shape === '' ||
        before.to + 1 !== lapse.from ||
        lapse.to + 1 !== after.from ||
        size < 2 ||
        size > longestLapse ||
        after.to - after.from + before.to - before.from + 2 <= size
      )
        continue
      found.push({
        place: placeOf(lapse),
        kind: 'differs',
        passes: false,
        says:
          lapse.shape === 'typed'
            ? 'Typed numbers in the middle of a row of formulas'
            : 'Formulas that differ from the same one on both sides of them in this row',
      })
    }
  }
  return [
    ...found,
    ...blocksOf(typed).map(({ numbers, from, to, fromRow, toRow }): ModelCheck => ({
      place: boxName({ sheet, box: { fromRow, toRow, fromColumn: from, toColumn: to }, whole: 'cells' }),
      kind: 'number_in_formula',
      passes: false,
      says: 'A number typed inside a formula. An assumption belongs in its own cell with a label',
      value: numbers,
    })),
  ]
}
function notCurrentOn(sheet: SheetReader): ModelCheck | undefined {
  let count = 0,
    first: { readonly row: number; readonly column: number } | undefined
  for (const [rowKey, cells] of sheet.filledRows)
    for (const [columnKey, { result }] of cells) {
      if (result === undefined || result.state === 'calculated' || result.state === 'saved') continue
      const row = sheet.rows.positionOf(rowKey),
        column = sheet.columns.positionOf(columnKey)
      count++
      if (first === undefined && row !== undefined && column !== undefined) first = { row, column }
    }
  return first === undefined
    ? undefined
    : {
        place: boxName({
          sheet,
          box: { fromRow: first.row, toRow: first.row, fromColumn: first.column, toColumn: first.column },
          whole: 'cells',
        }),
        kind: 'not_current',
        passes: false,
        says: `${count} results on this sheet are old or missing, the first one here. Do not report them as current`,
      }
}
const fromCheck = ({ place, kind, says, value }: Check): readonly ModelCheck[] =>
  kind === 'no_source' || kind === 'number_in_formula'
    ? []
    : [{ place, kind, says, passes: false, ...(value === undefined ? {} : { value }) }]
export function modelChecksOf(
  book: WorkbookReader,
  {
    place,
    after,
    limit,
  }: { readonly place: string | undefined; readonly after: string | undefined; readonly limit: number },
): ModelPage | Refusal {
  const only = place === undefined ? undefined : spotAt(book, place)
  if (place !== undefined && only === undefined) return notThere(book, place)
  const sheets = only === undefined ? book.sheets : [only.sheet],
    problems = new Problems(),
    lines = sheets.map(linesOn),
    from = after === undefined ? 0 : Number(after)
  for (const [i, its] of lines.entries()) {
    const on = sheets[i]
    for (const c of [
      ...balances(book, its),
      ...ownChecks(its),
      ...signs(its),
      ...(on === undefined ? [] : wrongSums(on, its)),
    ])
      problems.add(c)
  }
  for (const c of cashTies(book, lines.flat())) problems.add(c)
  for (const sheet of sheets) {
    const old = notCurrentOn(sheet)
    if (old !== undefined) problems.add(old)
    for (const c of wrongOn(book, sheet).flatMap(fromCheck)) problems.add(c)
    for (const c of unevenRows(book, sheet)) problems.add(c)
  }
  const { all } = problems,
    page = all.slice(from, from + limit),
    counted = inOrder.flatMap((kind) => (problems.count(kind) === 0 ? [] : [`${problems.count(kind)} ${words[kind]}`])),
    has = (kind: ModelCheck['kind']): boolean => all.some((c) => c.kind === kind)
  return {
    checks: page,
    notes: [
      counted.length === 0 ? 'Nothing to look at was found' : `To look at: ${counted.join(', ')}`,
      ...(has('balance')
        ? []
        : [
            'No balance sheet with total assets and total liabilities and equity was recognised, so nothing was balanced',
          ]),
      ...(has('cash')
        ? []
        : ['No closing cash of a cash flow was recognised beside a balance sheet, so cash was not tied']),
      'Typed numbers that only turn months, days or thousands into each other, such as 12, 365 and 1000, are left out',
      'These checks read labels and shapes. A finding may be meant, and passing them does not prove a model right',
    ],
    ...(from + limit < all.length ? { next: String(from + limit) } : {}),
  }
}
const words: Readonly<Record<ModelCheck['kind'], string>> = {
  balance: 'balance sheets that do not balance',
  cash: 'cash balances that do not tie',
  own_check: 'checks of the workbook itself that fail',
  error: 'errors',
  not_current: 'sheets with old or missing results',
  differs: 'cells that differ from their neighbours',
  sign: 'possible sign errors',
  number_in_formula: 'places with typed numbers in formulas',
}
