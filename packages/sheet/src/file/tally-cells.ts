import { has } from './packed-cells.ts'
import { NumberReader } from './packed-numbers.ts'

export interface Tally {
  readonly cells: number
  readonly numbers: number
  readonly texts: number
  readonly spilled: number
  readonly formulas: number
  readonly parts: number
  readonly different: number
}
export function tallyCells(packed: Uint8Array): Tally {
  const from = new NumberReader(packed)
  let cells = 0,
    numbers = 0,
    texts = 0,
    spilled = 0,
    formulas = 0,
    parts = 0,
    different = 0
  while (from.hasMore) {
    const known = new Set<number>()
    let row = 0
    for (let rows = from.count(); rows > 0; rows--) {
      row += from.count()
      let column = 0
      for (let left = from.count(); left > 0; left--) {
        const marks = from.byte()
        column += from.count()
        if ((marks & has.style) > 0) from.count()
        passScalar(marks & 7, from)
        cells++
        if ((marks & 7) === 3) texts++
        else if ((marks & 7) > 0) numbers++
        if ((marks & has.rich) > 0) from.count()
        if ((marks & has.formula) > 0) {
          const formula = passFormula(from, row, column)
          formulas++
          parts += formula.parts
          if (!known.has(formula.print)) {
            known.add(formula.print)
            different += formula.parts
          }
        }
        if ((marks & has.result) > 0) passScalar(from.byte() & 7, from)
        if ((marks & has.spilled) > 0) {
          from.count()
          from.count()
          spilled++
        }
      }
    }
  }
  return { cells, numbers, texts, spilled, formulas, parts, different }
}
function passScalar(tag: number, from: NumberReader): void {
  if (tag === 1 || tag === 3 || tag === 7) from.count()
  else if (tag === 2) from.real()
  else if (tag === 6) from.byte()
}
const mixed = (print: number, next: number): number => (Math.imul(print, 31) + next) | 0
function passArea(from: NumberReader, print: number, fixed: number, row: number, column: number): number {
  const top = from.step(),
    left = from.step(),
    bottom = top + from.step(),
    right = left + from.step()
  return mixed(
    mixed(
      mixed(mixed(print, (fixed & 1) === 0 ? top : top + row), (fixed & 2) === 0 ? left : left + column),
      (fixed & 4) === 0 ? bottom : bottom + row,
    ),
    (fixed & 8) === 0 ? right : right + column,
  )
}
function passFormula(
  from: NumberReader,
  row: number,
  column: number,
): { readonly parts: number; readonly print: number } {
  const kind = from.byte()
  let print = (kind & 8) === 0 ? kind : passArea(from, kind, 0, row, column)
  const parts = from.count()
  for (let left = parts; left > 0; left--) {
    const part = from.byte()
    print = mixed(print, part)
    if (part === 0) {
      print = mixed(print, from.count())
      continue
    }
    const fixed = from.byte()
    print = mixed(print, fixed)
    if ((part & 8) > 0) print = mixed(print, from.count())
    if ((part & 16) > 0) print = mixed(print, from.count())
    print = passArea(from, print, fixed, row, column)
  }
  return { parts, print }
}
