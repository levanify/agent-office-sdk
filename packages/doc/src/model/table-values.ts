import { digits15, refuse } from '@office/core'
import { child, elementsOf, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { fieldRuns, fieldSeats, saidBy } from './field-results.ts'
import { readInline } from './inline.ts'
import { fieldLocked } from './page-fields.ts'
import { calculation } from './table-expression.ts'
import { allSeats, columnCount, type Seat } from './table-grid.ts'
import type { Area } from './table-changes.ts'
import type { Invalid } from './targets.ts'
import { lookAt, runOf } from './text-changes.ts'
import { idOf } from './tree.ts'

const paragraphIn = (cell: Element): Element | undefined => {
  const [p, ...rest] = elementsOf(cell).filter((c) => c.name !== 'w:tcPr')
  return p?.name === 'w:p' && rest.length === 0 ? p : undefined
}
export function expressionIn(cell: Element): string | undefined {
  const p = paragraphIn(cell)
  if (p === undefined) return undefined
  const [seat, ...others] = fieldSeats(p)
  return seat === undefined ||
    others.length !== 0 ||
    fieldLocked(seat) ||
    seat.at !== 0 ||
    calculation(seat.code) === undefined ||
    readInline(p).text !== saidBy(seat)
    ? undefined
    : seat.code
}
interface Output {
  readonly target: Seat
  readonly code: string
}
function calculations(doc: DocReader, table: Element, change?: Output) {
  const grid = allSeats(table),
    width = columnCount(table)
  const answers = new Map<Element, number | null>(),
    active = new Set<Element>()
  const at = (row: number, col: number) => grid[row]?.find((s) => s.column <= col && s.column + s.wide > col)
  let budget = 1_000_000
  function value(target: Seat): number | null | undefined {
    const { cell, row, column } = target
    if (active.has(cell) || active.size >= 64) return undefined
    const cached = answers.get(cell)
    if (cached !== undefined) return cached
    const code = change?.target.cell === cell ? change.code : expressionIn(cell)
    if (code === undefined) {
      const p = paragraphIn(cell),
        raw = p === undefined ? '' : doc.inline(p).text.trim()
      const number = /^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$/.test(raw) ? Number(raw) : undefined
      const answer = number !== undefined && Number.isFinite(number) ? number : null
      answers.set(cell, answer)
      return answer
    }
    const evaluate = calculation(code)
    if (evaluate === undefined) return undefined
    active.add(cell)
    const result = evaluate({
      single: (point) => {
        if (--budget < 0) return undefined
        const item = at(point.row, point.col)
        return item === undefined || item.merge === 'goes-on' || point.col !== item.column
          ? undefined
          : (value(item) ?? undefined)
      },
      many: (range) => {
        const top =
          typeof range === 'string'
            ? range === 'ABOVE'
              ? 0
              : range === 'BELOW'
                ? row + 1
                : row
            : Math.min(range.first.row, range.last.row)
        const bottom =
          typeof range === 'string'
            ? range === 'ABOVE'
              ? row - 1
              : range === 'BELOW'
                ? grid.length - 1
                : row
            : Math.max(range.first.row, range.last.row)
        const left =
          typeof range === 'string'
            ? range === 'LEFT'
              ? 0
              : range === 'RIGHT'
                ? column + 1
                : column
            : Math.min(range.first.col, range.last.col)
        const right =
          typeof range === 'string'
            ? range === 'LEFT'
              ? column - 1
              : range === 'RIGHT'
                ? width - 1
                : column
            : Math.max(range.first.col, range.last.col)
        if (bottom >= grid.length || right >= width) return undefined
        const found: number[] = []
        for (let r = top; r <= bottom; r++)
          for (let c = left; c <= right; c++) {
            if (--budget < 0) return undefined
            const item = at(r, c)
            if (item === undefined || item.column !== c || item.merge === 'goes-on') continue
            const n = value(item)
            if (n === undefined) return undefined
            if (n !== null) found.push(n)
          }
        return found
      },
    })
    active.delete(cell)
    if (result === undefined || !Number.isFinite(result)) return undefined
    const answer = digits15(result)
    answers.set(cell, answer)
    return answer
  }
  return { grid, value }
}
export function tableAnswers(doc: DocReader, table: Element): ReadonlyMap<string, string> {
  const out = new Map<string, string>()
  const { grid, value } = calculations(doc, table)
  for (const row of grid)
    for (const seat of row) {
      if (!doc.holds(seat.cell).fields || expressionIn(seat.cell) === undefined) continue
      const p = paragraphIn(seat.cell),
        id = p === undefined ? undefined : idOf(p)
      if (id === undefined) continue
      const n = value(seat)
      out.set(id + ' 0', n === undefined || n === null ? '#VALUE!' : String(n))
    }
  return out
}
function plain(p: Element, formula: boolean): boolean {
  return elementsOf(p).every(
    (e) =>
      e.name === 'w:pPr' ||
      (e.name === 'w:r' &&
        elementsOf(e).every(
          (c) =>
            c.name === 'w:rPr' || c.name === 'w:t' || (formula && (c.name === 'w:fldChar' || c.name === 'w:instrText')),
        )),
  )
}
export function tableField(doc: DocReader, table: Element, area: Area, expression: string | null): Element | Invalid {
  const target = allSeats(table)[area.top]?.find((s) => s.column === area.left)
  if (area.left !== area.right || area.top !== area.bottom || target === undefined || target.merge === 'goes-on')
    return refuse('invalid', 'Choose one uncovered formula cell')
  const p = paragraphIn(target.cell),
    old = expressionIn(target.cell)
  if (p === undefined || !plain(p, old !== undefined))
    return refuse('invalid', 'Choose a single plain paragraph without linked or protected content')
  const look = lookAt(p, 0, true)
  const properties = child(p, 'w:pPr')
  const replace = (runs: readonly Element[]) =>
    withChildren(p, [...(properties === undefined ? [] : [properties]), ...runs])
  if (expression === null)
    return old === undefined
      ? refuse('invalid', 'There is no supported table formula to remove')
      : replace([runOf(doc.inline(p).text, look)])
  if (calculation(expression) === undefined)
    return refuse('invalid', 'Use decimal arithmetic, A1 addresses or supported table aggregates such as =SUM(ABOVE)')
  const result = calculations(doc, table, { target, code: expression }).value(target)
  if (result === undefined || result === null)
    return refuse('invalid', 'Check table references, numeric inputs, division by zero or a circular calculation')
  return replace(fieldRuns(expression, String(result), look))
}
