import { describe, expect, it } from 'vitest'
import { isRefusal, type Context } from '@office/core'
import { deleteRows } from '../edits/rows/delete-rows.ts'
import { insertRows } from '../edits/rows/insert-rows.ts'
import { moveCells } from '../edits/cells/move-cells.ts'
import { putBack } from '../edits/undo/put-back.ts'
import { columnLetters } from '../model/address.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { Calculator } from './calculate.ts'
import { writeCell, writtenWorkbook, type WrittenCell } from './written-workbook.ts'

const rows = 150, questions = 48, now = { now: '2026-12-19T11:00:00', fresh: 'no' } as const
const awkward: readonly Scalar[] = [
  0, 1, 2, 3, 5, -1, 0.3, 0.1 + 0.2, 1024, 1024 - 2 ** -43, 1024 + 2 ** -42, 1e15, 1e15 + 1, 0.5, 45_292, '1', ' 1', '1.0', '50%', '$5', '(3)', '1/1/2024', '', ' ', 'a', 'A', 'ab', 'Ab', 'abc', 'a*', '*', '~', '?', 'ΑΣ', 'ας', 'ασ', 'İ', 'i̇', '\u212a', 'k', 'é', 'e', 'co-op', 'coop', 'TRUE', 'true', true, false,
  '#N/A', '>1', '<>', { error: '#N/A' }, { error: '#DIV/0!' }, null, null,
]
function randomFrom(seed: number): (most: number) => number {
  let n = seed
  return (most) => { n = Math.imul(n, 1_103_515_245) + 12_345 >>> 0; return Math.floor(n / 4_294_967_296 * most) }
}
type Random = ReturnType<typeof randomFrom>
const one = <T>(random: Random, from: readonly T[], other: T): T => from[random(from.length)] ?? other
const written = (value: Scalar): string => typeof value === 'number' ? String(value) : typeof value === 'boolean' ? String(value).toUpperCase() : typeof value === 'string' ? `"${value}"` : value === null ? '""' : value.error
function dataAt(random: Random, row: number): WrittenCell {
  const formulas = [`=IF(A${row}>2,B${row},"")`, `=A${row}&""`, `=A${row}*1`, `=IFERROR(B${row}+1,"a")`, `=SUM(C$1:C${row})`, `=COUNTIF(A$1:A${row},A${row})`, `=MATCH(A${row},A:A,0)`]
  return random(4) === 0 ? one(random, formulas, '=1') : one(random, awkward, null)
}
function question(random: Random, row: number): string {
  const across = random(4) === 0, part = random(3), from = part === 0 ? 1 : random(20) + 1, to = part === 2 ? from + 80 : rows
  const column = (shift = 0): string => { const letter = one(random, ['A', 'B', 'C', 'D'], 'A'), line = random(4) + 1; if (across) return part === 0 ? `H!${line}:${line}` : `H!${columnLetters(from + shift)}${line}:${columnLetters(to + shift)}${line}`; return part === 0 ? `S!${letter}:${letter}` : `S!${letter}${from + shift}:${letter}${to + shift}` }
  const signs = ['', '', '=', '<>', '<', '>', '<=', '>='], wanted = (): string => { const value = one(random, awkward, 0), way = random(4); return way === 0 ? `W${random(20) + 1}` : way === 1 ? `"${one(random, signs, '')}"&W${random(20) + 1}` : way === 2 || typeof value !== 'string' && typeof value !== 'number' ? written(value) : `"${one(random, signs, '')}${value}"` }
  const same = random(4) === 0 ? column() : undefined, pair = (): string => `${same ?? column(part === 0 ? 0 : random(3))},${wanted()}`, pairs = (): string => Array.from({ length: random(3) + 1 }, pair).join(',')
  const plain = (): string => { const value = wanted(); return value === '""' ? `W${row % 20 + 1}` : value }
  return one(random, [
    `=COUNTIF(${column()},${wanted()})`, `=COUNTIFS(${pairs()})`, `=COUNTIFS(${pairs()})`, `=COUNTBLANK(${column()})`, `=SUMIF(${column()},${wanted()},${column()})`, `=SUMIFS(${column()},${pairs()})`, `=SUMIFS(S!C${from}:C${to},${part === 0 || across ? `S!A${from}:A${to},${wanted()}` : pairs()})`, `=AVERAGEIFS(${column()},${pairs()})`, `=MINIFS(${column()},${pairs()})`, `=MAXIFS(${column()},${pairs()})`,
    `=MATCH(${plain()},${column()},0)`, `=XMATCH(${plain()},${column()},${random(4) - 1},${random(2) * 2 - 1})`, `=XLOOKUP(${plain()},${column()},${column()},"none",${random(4) - 1},${random(2) * 2 - 1})`, `=IFERROR(VLOOKUP(${plain()},S!A${from}:D${to},${random(4) + 1},FALSE),"none")`, `=IFERROR(HLOOKUP(${plain()},H!A1:${columnLetters(to)}4,${random(4) + 1},FALSE),"none")`,
    `=IFERROR(SUMPRODUCT((S!A1:A${rows}=${plain()})*(S!B1:B${rows}<>${plain()})),"none")`, `=IFERROR(SUMPRODUCT(--(S!A1:A${rows}=${plain()}),S!C1:C${rows}),"none")`,
  ], '=1')
}
class Side {
  readonly book: Workbook
  readonly calculator: Calculator
  #made = 0
  readonly #context: Context = { ids: { next: () => `n${++this.#made}` }, author: 'u_1', now: '2026-12-19T00:00:00.000Z', linked: () => undefined, upload: () => undefined }
  constructor(sheets: { readonly [name: string]: { readonly [address: string]: WrittenCell } }, readsLines: 'from an index' | 'cell by cell') {
    this.book = writtenWorkbook({ sheets })
    this.calculator = new Calculator(this.book, readsLines)
    this.settle()
  }
  readonly settle = (): void => { this.calculator.recalculate({ touched: this.book.takeTouched(), ...now }) }
  readonly change = (edit: typeof insertRows | typeof deleteRows | typeof moveCells, input: object, back: boolean): void => {
    this.book.beginBatch()
    const prepared = edit.prepare(this.book, input, this.#context), undo = isRefusal(prepared) ? undefined : prepared.run(this.book)
    if (undo === undefined || isRefusal(undo)) return
    this.settle()
    if (!back) return
    const ready = putBack.confirm(this.book, undo.recorded), undone = isRefusal(ready) ? ready : ready.run(this.book)
    if (isRefusal(undone)) throw new Error(undone.message)
    this.settle()
  }
  readonly answers = (): readonly string[] => this.book.sheets.flatMap((sheet) => [...sheet.filledRows].flatMap(([row, cells]) => [...cells].flatMap(([column, cell]) => cell.formula === undefined ? [] : [`${sheet.name}/${sheet.rows.positionOf(row)}/${column} ${JSON.stringify(shownValue(cell))} ${cell.result?.state}`])))
}

describe('rows and columns that many formulas read', () => {
  for (const first of [1, 11, 21, 31]) it(`N02 gives the answers that reading every cell gives, through random edits, seeds ${first} to ${first + 9}`, () => {
    let indexed = 0
    for (let seed = first; seed < first + 10; seed++) {
      const random = randomFrom(seed * 7_919), cells: Record<string, WrittenCell> = {}, across: Record<string, WrittenCell> = {}, asked: Record<string, WrittenCell> = {}
      for (let row = 1; row <= rows; row++) for (const letter of ['A', 'B', 'C', 'D']) { const cell = letter === 'D' ? dataAt(random, row) : letter === 'C' && random(5) > 0 ? random(1_000) / 7 : one(random, awkward, null); if (cell !== null) cells[`${letter}${row}`] = cell }
      for (let place = 1; place <= rows; place++) for (let line = 1; line <= 4; line++) { const cell = random(6) === 0 ? `=S!${one(random, ['A', 'C', 'D'], 'A')}${place}` : one(random, awkward, null); if (cell !== null) across[`${columnLetters(place)}${line}`] = cell }
      for (let i = 1; i <= 20; i++) { const value = one(random, awkward, null); if (value !== null) asked[`W${i}`] = value }
      for (let i = 1; i <= questions; i++) asked[`A${i}`] = question(random, i)
      const sides = [new Side({ S: cells, H: across, Q: asked }, 'from an index'), new Side({ S: cells, H: across, Q: asked }, 'cell by cell')] as const, all = (work: (side: Side) => void): void => { for (const side of sides) work(side) }
      expect({ seed, answers: sides[0].answers() }).toEqual({ seed, answers: sides[1].answers() })
      for (let edit = 0; edit < 25; edit++) {
        const row = random(rows) + 1, letter = one(random, ['A', 'B', 'C', 'D'], 'A'), kind = random(12), back = random(2) === 0, count = random(2) + 1
        if (kind === 0) all((side) => { side.change(insertRows, { before: `S!${row}:${row}`, count }, back) })
        else if (kind === 1) all((side) => { side.change(deleteRows, { rows: `S!${row}:${row + 1}` }, back) })
        else if (kind === 2) all((side) => { side.change(moveCells, { from: `S!${letter}${row}:${letter}${row + 4}`, to: `S!${letter}${(row + 40) % rows + 1}` }, back) })
        else {
          const typed = Array.from({ length: random(8) === 0 ? 90 : 1 + random(3) }, (_, i) => ({ address: `${letter}${(row + i) % (rows + 5) + 1}`, cell: letter === 'D' ? dataAt(random, (row + i) % (rows + 5) + 1) : one(random, awkward, null) })), wanted = { address: `W${random(20) + 1}`, cell: one(random, awkward, null) }
          const there = { address: `${columnLetters(row)}${random(4) + 1}`, cell: one(random, awkward, null) }
          all((side) => { for (const { address, cell } of typed) writeCell(side.book, 'S', address, cell ?? undefined); if (kind > 8) writeCell(side.book, 'H', there.address, there.cell ?? undefined); if (kind === 3) writeCell(side.book, 'Q', wanted.address, wanted.cell ?? undefined); side.settle() })
        }
        expect({ seed, edit, kind, answers: sides[0].answers() }).toEqual({ seed, edit, kind, answers: sides[1].answers() })
      }
      indexed += sides[0].calculator.workings.cells.indexedLines
      expect(sides[1].calculator.workings.cells.indexedLines).toBe(0)
    }
    expect(indexed).toBeGreaterThan(20)
  }, 180_000)
  it('N02 forgets what it sorted when nobody has asked for it in a while', () => {
    const cells: Record<string, WrittenCell> = { C1: 1, D1: '=C1+1' }
    for (let row = 1; row <= 3_000; row++) cells[`A${row}`] = row
    const side = new Side({ S: cells, Q: { A1: '=COUNTIF(S!A:A,5)', A2: '=COUNTIF(S!A:A,6)', A3: '=COUNTIF(S!A:A,">7")' } }, 'from an index'), { cells: kept } = side.calculator.workings
    expect(kept.indexedLines).toBe(1)
    for (let edit = 0; edit < 12; edit++) { writeCell(side.book, 'S', 'C1', edit + 5); side.settle() }
    expect(kept.indexedLines).toBe(0)
    writeCell(side.book, 'S', 'A1', 6)
    side.settle()
    expect(side.answers().filter((answer) => answer.startsWith('Q/'))).toEqual(['Q/1/1 1 calculated', 'Q/2/1 2 calculated', 'Q/3/1 2993 calculated'])
  })
})
