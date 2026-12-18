import type { Scalar } from '../model/cell.ts'
import { howNear } from './comparing.ts'
import type { Judge } from './criteria.ts'
import { NumberOrder, type Span } from './number-order.ts'
import { RowLists } from './row-lists.ts'
import { numberIn } from './typed-number.ts'
import { WordTable } from './word-table.ts'

interface Sorted { readonly order: NumberOrder; readonly lists: RowLists }
export interface Chosen { readonly spans: readonly Span[]; readonly codes: ReadonlySet<number>; readonly others: boolean; readonly empties: boolean; readonly even: boolean; readonly count: number }
const empty = 0, aNumber = -1, spareRows = 256, fewest = 8, afterAll = 2_147_483_647
const roomFor = (last: number): number => Math.ceil(last * 1.25) + spareRows

export class LineIndex {
  readonly #date1904: boolean
  readonly #values: Scalar[] = [null]
  readonly #words = new WordTable()
  readonly #odd: number[] = []
  #readings: NumberOrder | undefined
  #read = new Float64Array(0)
  #sorted: Sorted | undefined
  #filled = 0
  #codes: Int32Array
  #numbers: Float64Array
  #last: number
  constructor(last: number, at: (row: number) => Scalar, date1904: boolean) {
    this.#date1904 = date1904
    this.#last = last
    this.#codes = new Int32Array(last + 1)
    this.#numbers = new Float64Array(last + 1)
    for (let row = 1; row <= last; row++) {
      const value = at(row)
      if (value === null) continue
      this.#filled++
      if (typeof value === 'number') { this.#codes[row] = aNumber; this.#numbers[row] = value } else this.#codes[row] = this.#codeOf(value)
    }
  }
  get filled(): number { return this.#filled }
  get worn(): boolean { return this.#values.length > 2 * this.filled + spareRows }
  at(row: number): Scalar {
    const code = this.#codes[row] ?? empty
    return code === aNumber ? this.#numbers[row] ?? null : this.#values[code] ?? null
  }
  put(row: number, value: Scalar): void {
    const before = this.#codes[row] ?? empty
    if (before === aNumber) this.#sorted?.order.remove(row); else if (before !== empty) this.#sorted?.lists.remove(row, before)
    this.#filled += Number(value !== null) - Number(before !== empty)
    if (value === null) { if (row <= this.#last) this.#codes[row] = empty; return }
    if (row >= this.#codes.length) this.#widen(row)
    this.#last = Math.max(this.#last, row)
    if (typeof value === 'number') { this.#codes[row] = aNumber; this.#numbers[row] = value; this.#sorted?.order.insert(row, value); return }
    const known = this.#values.length, code = this.#codeOf(value)
    if (code === known) this.#sorted?.lists.addList()
    this.#codes[row] = code
    this.#sorted?.lists.insert(row, code)
  }
  #inOrder(): Sorted {
    if (this.#sorted !== undefined) return this.#sorted
    const numbers = new Int32Array(this.#filled), others = new Int32Array(this.#filled)
    let n = 0, o = 0
    for (let row = 1; row <= this.#last; row++) { const code = this.#codes[row] ?? empty; if (code === aNumber) numbers[n++] = row; else if (code !== empty) others[o++] = row }
    return this.#sorted = { order: new NumberOrder(this.#numbers, numbers.slice(0, n)), lists: new RowLists(this.#codes, others.slice(0, o), this.#values.length) }
  }
  #widen(row: number): void {
    const room = roomFor(row), codes = new Int32Array(room), numbers = new Float64Array(room)
    codes.set(this.#codes)
    numbers.set(this.#numbers)
    this.#codes = codes
    this.#numbers = numbers
    this.#sorted?.order.widen(numbers)
  }
  #codeOf(value: Exclude<Scalar, number | null>): number {
    const made = this.#values.length
    if (typeof value !== 'string') {
      const known = this.#odd.find((code) => { const v = this.#values[code]; return v === value || typeof v === 'object' && v !== null && typeof value === 'object' && v.error === value.error })
      if (known !== undefined) return known
      this.#odd.push(made)
    } else {
      const known = this.#words.maybeAlike(value).find((code) => this.#values[code] === value)
      if (known !== undefined) return known
      this.#words.add(value, made)
      this.#addReading(value, made)
    }
    this.#values.push(value)
    return made
  }
  #addReading(text: string, code: number): void {
    const n = this.#readings === undefined ? undefined : numberIn(text, { date1904: this.#date1904 })
    if (n === undefined) return
    if (code >= this.#read.length) { const wider = new Float64Array(roomFor(code)); wider.set(this.#read); this.#read = wider; this.#readings?.widen(wider) }
    this.#read[code] = n
    this.#readings?.insert(code, n)
  }
  #inReadingOrder(): NumberOrder {
    if (this.#readings !== undefined) return this.#readings
    const read = new Float64Array(roomFor(this.#values.length)), codes = new Int32Array(this.#values.length)
    let count = 0
    for (const [code, value] of this.#values.entries()) {
      const n = typeof value === 'string' ? numberIn(value, { date1904: this.#date1904 }) : undefined
      if (n !== undefined) { read[code] = n; codes[count++] = code }
    }
    this.#read = read
    return this.#readings = new NumberOrder(read, codes.slice(0, count))
  }

  choose({ fits, numbers, texts, turned }: Judge): Chosen {
    const wanted = (value: Scalar): boolean => fits(value) !== turned, spans: Span[] = [], codes = new Set<number>(), { order, lists } = this.#inOrder()
    if (numbers === 'lower' || numbers === 'higher') {
      const edge = order.rows.first(0, order.size, (row) => wanted(order.of(row)) === (numbers === 'higher'))
      const from = numbers === 'higher' ? edge : 0, to = numbers === 'higher' ? order.size : edge
      if (from < to) spans.push(order.span(from, to))
    } else if (numbers !== 'none') {
      const near = howNear(numbers.around), end = order.upTo(numbers.around + near)
      for (let from = order.below(numbers.around - near), to = from; from < end; from = to) { const value = order.at(from); to = order.upTo(value); if (wanted(value)) spans.push(order.span(from, to)) }
    }
    const ask = (code: number): void => { if (wanted(this.#values[code] ?? null)) codes.add(code) }
    if (texts === 'each') { for (const [code, value] of this.#values.entries()) if (typeof value === 'string') ask(code) }
    else if (texts !== 'none' && 'reading' in texts) { const readings = this.#inReadingOrder(); for (let place = readings.below(texts.reading), end = readings.upTo(texts.reading); place < end; place++) ask(readings.rows.at(place)) }
    else if (texts !== 'none') for (const code of this.#words.maybeAlike(texts.words)) ask(code)
    for (const code of this.#odd) ask(code)
    let listed = 0
    for (const code of codes) listed += lists.to(code) - lists.from(code)
    const all = turned ? allBut(order, spans) : spans
    return { spans: all, codes, others: turned, empties: fits(null), even: !turned && typeof numbers !== 'string' || all.length === 0, count: all.reduce((n, s) => n + s.to - s.from, turned ? lists.size - listed : listed) }
  }
  both(a: Chosen, b: Chosen): Chosen | undefined {
    if (a.others || b.others) return undefined
    const { order, lists } = this.#inOrder(), spans = a.spans.flatMap((s) => b.spans.flatMap((t) => { const from = Math.max(s.from, t.from), to = Math.min(s.to, t.to); return from < to ? [order.span(from, to)] : [] })), codes = new Set([...a.codes].filter((code) => b.codes.has(code)))
    let count = 0
    for (const { from, to } of spans) count += to - from
    for (const code of codes) count += lists.to(code) - lists.from(code)
    return { spans, codes, others: false, empties: a.empties && b.empties, even: a.even || b.even || spans.length === 0, count }
  }
  beside(n: number, how: number, from: number, to: number): Chosen {
    const spans: Span[] = [], { order } = this.#inOrder()
    let last: number | undefined, count = 0
    for (let place = how < 0 ? order.below(n) - 1 : order.upTo(n); place >= 0 && place < order.size;) {
      const value = order.at(place), start = order.below(value), end = order.upTo(value), first = order.rows.firstRow(start, end, from)
      if (last !== undefined && Math.abs(value - last) > howNear(value) + howNear(last)) break
      if (first < end && order.rows.at(first) <= to) { spans.push(order.span(start, end)); count += end - start; last = value }
      place = how < 0 ? start - 1 : end
    }
    return { spans, codes: new Set(), others: false, empties: false, even: true, count }
  }
  has({ spans, codes, others, empties }: Chosen, row: number): boolean {
    const code = this.#codes[row] ?? empty
    if (code === empty) return empties
    if (code !== aNumber) return codes.has(code) !== others
    const value = this.#numbers[row] ?? 0
    for (let i = 0; i < spans.length; i++) { const span = spans[i]; if (span !== undefined && value >= span.low && value <= span.high) return true }
    return false
  }
  count(chosen: Chosen, from: number, to: number): number {
    if (chosen.even && !chosen.others && !chosen.empties) { let count = 0; this.#eachList(chosen, from, to, (rows) => { count += rows.length }); return count }
    const outside = Math.max(0, Math.min(from, this.#last + 1) - 1) + Math.max(0, this.#last - to), inside = Math.max(0, Math.min(to, this.#last) - from + 1), across = outside < inside
    let fitting = 0, filled = 0
    const look = (first: number, last: number): void => { for (let row = first; row <= last; row++) if ((this.#codes[row] ?? empty) !== empty) { filled++; if (this.has(chosen, row)) fitting++ } }
    if (across) { look(1, Math.min(from - 1, this.#last)); look(to + 1, this.#last) } else look(from, Math.min(to, this.#last))
    return (across ? chosen.count - fitting : fitting) + (chosen.empties ? to - from + 1 - (across ? this.filled - filled : filled) : 0)
  }
  each(chosen: Chosen, from: number, to: number, take: (row: number) => boolean): void {
    if (chosen.empties || chosen.others || chosen.count * fewest > to - from) { for (let row = from, last = chosen.empties ? to : Math.min(to, this.#last); row <= last; row++) if (this.has(chosen, row) && !take(row)) return; return }
    const found: Int32Array[] = []
    if (chosen.even) this.#eachList(chosen, from, to, (rows) => { found.push(rows) })
    else { const { order } = this.#inOrder(); for (const span of chosen.spans) found.push(order.rows.part(span.from, span.to).slice().sort()); this.#eachList({ ...chosen, spans: [] }, from, to, (rows) => { found.push(rows) }) }
    const rows = inRowOrder(found)
    for (let i = 0; i < rows.length; i++) { const row = rows[i] ?? 0; if (row >= from && row <= to && !take(row)) return }
  }
  ends(chosen: Chosen, from: number, to: number, which: 'first' | 'last'): readonly number[] {
    const found: number[] = []
    this.#eachList(chosen, from, to, (rows) => { const row = which === 'first' ? rows[0] : rows.at(-1); if (row !== undefined) found.push(row) })
    return found.sort((a, b) => a - b)
  }
  #eachList({ spans, codes }: Chosen, first: number, last: number, take: (rows: Int32Array) => void): void {
    const { order, lists } = this.#inOrder(), within = ({ rows }: NumberOrder | RowLists, from: number, to: number): void => { const start = rows.firstRow(from, to, first), end = rows.firstRow(start, to, last + 1); if (start < end) take(rows.part(start, end)) }
    for (const { from, to } of spans) within(order, from, to)
    for (const code of codes) within(lists, lists.from(code), lists.to(code))
  }
}
function merged(a: Int32Array, b: Int32Array): Int32Array {
  const all = new Int32Array(a.length + b.length)
  let i = 0, j = 0
  for (let at = 0; at < all.length; at++) { const x = a[i] ?? afterAll, y = b[j] ?? afterAll; if (x < y) { all[at] = x; i++ } else { all[at] = y; j++ } }
  return all
}
function inRowOrder(lists: readonly Int32Array[]): Int32Array {
  const [first, second] = lists
  if (first !== undefined && lists.length < 3) return second === undefined ? first : merged(first, second)
  const middle = lists.length >> 1
  return lists.length === 0 ? new Int32Array() : merged(inRowOrder(lists.slice(0, middle)), inRowOrder(lists.slice(middle)))
}
function allBut(order: NumberOrder, spans: readonly Span[]): readonly Span[] {
  const found: Span[] = []
  let from = 0
  for (const { from: next, to } of spans) { if (from < next) found.push(order.span(from, next)); from = to }
  if (from < order.size) found.push(order.span(from, order.size))
  return found
}
