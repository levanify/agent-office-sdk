import { columnNumber } from './table-grid.ts'
interface Point {
  readonly row: number
  readonly col: number
}
type Ray = 'ABOVE' | 'BELOW' | 'LEFT' | 'RIGHT'
type Range = Ray | { readonly first: Point; readonly last: Point }
interface Values {
  readonly single: (at: Point) => number | undefined
  readonly many: (range: Range) => readonly number[] | undefined
}
type Calculation = (values: Values) => number | undefined
function address(word: string): Point | undefined {
  const match = /^([A-Z]{1,2})([1-9]\d{0,4})$/.exec(word)
  if (match === null) return undefined
  const col = columnNumber(match[1] ?? '') + 1,
    row = Number(match[2])
  return col > 63 || row > 32767 ? undefined : { row: row - 1, col: col - 1 }
}
function aggregate(name: string, numbers: readonly number[]): number | undefined {
  if (name === 'COUNT') return numbers.length
  if (name === 'SUM') return numbers.reduce((x, y) => x + y, 0)
  if (numbers.length === 0) return undefined
  if (name === 'PRODUCT') return numbers.reduce((x, y) => x * y, 1)
  if (name === 'MIN') return numbers.reduce((x, y) => Math.min(x, y))
  if (name === 'MAX') return numbers.reduce((x, y) => Math.max(x, y))
  return numbers.reduce((x, y) => x + y, 0) / numbers.length
}
function binary(left: Calculation, op: string, right: Calculation): Calculation {
  return (values) => {
    const a = left(values),
      b = right(values)
    if (a === undefined || b === undefined || !Number.isFinite(a) || !Number.isFinite(b)) return undefined
    if (op === '+') return a + b
    if (op === '-') return a - b
    if (op === '*') return a * b
    return b === 0 ? undefined : a / b
  }
}
export function calculation(code: string): Calculation | undefined {
  if (code.length > 256 || !/^=[A-Za-z0-9 +*():./-]+$/.test(code)) return undefined
  const words =
    code
      .slice(1)
      .toUpperCase()
      .match(/[A-Z]+[0-9]*|\d+(?:\.\d+)?|\.\d+|[^ ]/g) ?? []
  let index = 0
  const take = (): string => words[index++] ?? ''
  function range(): Range | undefined {
    const word = take()
    if (word === 'ABOVE' || word === 'BELOW' || word === 'LEFT' || word === 'RIGHT') return word
    const first = address(word)
    if (first === undefined) return undefined
    if (words[index] !== ':') return { first, last: first }
    index++
    const last = address(take())
    return last === undefined ? undefined : { first, last }
  }
  function atom(level: number): Calculation | undefined {
    if (level > 32) return undefined
    const word = take()
    if (word === '(') {
      const inside = expression(level + 1, 0)
      return take() === ')' ? inside : undefined
    }
    if (word === '-' || word === '+') {
      const part = atom(level + 1)
      return part === undefined ? undefined : binary(() => 0, word, part)
    }
    if (/^(?:SUM|COUNT|AVERAGE|MIN|MAX|PRODUCT)$/.test(word)) {
      if (take() !== '(') return undefined
      const area = range()
      if (area === undefined || take() !== ')') return undefined
      return (values) => {
        const numbers = values.many(area)
        return numbers === undefined ? undefined : aggregate(word, numbers)
      }
    }
    const at = address(word)
    if (at !== undefined) return (values) => values.single(at)
    if (!/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(word)) return undefined
    const value = Number(word)
    return Number.isFinite(value) ? () => value : undefined
  }
  function expression(level: number, priority: number): Calculation | undefined {
    let left = atom(level)
    if (left === undefined) return undefined
    while (index < words.length) {
      const op = words[index] ?? ''
      const p = op === '*' || op === '/' ? 2 : op === '+' || op === '-' ? 1 : 0
      if (p <= priority) break
      index++
      const right = expression(level, p)
      if (right === undefined) return undefined
      left = binary(left, op, right)
    }
    return left
  }
  const result = expression(0, 0)
  return index === words.length ? result : undefined
}
