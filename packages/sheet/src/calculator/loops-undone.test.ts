import { Schema } from 'effect'
import { Amount, OpenArtifact, type Context, type RawEdit, type Recorded } from '@office/core'
import { describe, expect, it } from 'vitest'
import { saveSnapshot } from '../file/snapshot.ts'
import { shownValue, type Scalar } from '../model/cell.ts'
import type { Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { sheet } from '../public.ts'
import { Calculator } from './calculate.ts'
import { RecordedResults } from './settle.ts'
import { writtenWorkbook, type WrittenCell } from './written-workbook.ts'

type Random = (most: number) => number
type Values = ReadonlyMap<string, Scalar>
const now = { now: '2026-12-19T11:00:00', fresh: 'no' } as const,
  calculation = {
    loops: true,
    loopCount: Schema.decodeUnknownSync(Amount)(400),
    loopChange: Schema.decodeUnknownSync(Amount)(1e-9),
  },
  pairs = 6,
  seeds = 60
function randomFrom(seed: number): Random {
  let n = seed
  return (most) => {
    n = (Math.imul(n, 1_103_515_245) + 12_345) >>> 0
    return Math.floor((n / 4_294_967_296) * most)
  }
}
class CircularWorkbook {
  readonly #file: OpenArtifact<WorkbookReader, Workbook>
  #made = 0
  #changes: readonly Recorded[] = []
  constructor(cells: { readonly [address: string]: WrittenCell }) {
    this.#file = new OpenArtifact(sheet, saveSnapshot(writtenWorkbook({ sheets: { S: cells }, calculation })))
    this.#file.settle(now)
  }
  readonly #context = (): Context => ({
    ids: { next: () => `k${(++this.#made).toString(36)}` },
    author: 'u_1',
    now: '2026-12-19T00:00:00Z',
    linked: () => undefined,
    upload: () => undefined,
  })
  readonly edit = (edit: RawEdit): void => {
    const done = this.#file.request([edit], this.#context(), now)
    if (!('refusal' in done)) this.#changes = [...this.#changes, done]
  }
  get changes(): readonly Recorded[] {
    return this.#changes
  }
  readonly type = (at: string, value: string | number): void => {
    this.edit({ edit: 'setCells', at: `S!${at}`, values: [[value]] })
  }
  readonly undo = (change: Recorded): boolean => {
    const at = this.#changes.indexOf(change)
    if (this.#changes.slice(at + 1).some((later) => this.#file.clashes(change.touched, later.touched))) return false
    const done = this.#file.accept(change.undo, now, {}, 'undo', [change.resultsBefore])
    if ('refusal' in done) return false
    this.#changes = this.#changes.filter((other) => other !== change)
    return true
  }
  readonly copy = (): Workbook => sheet.open(this.#file.save())
  readonly values = (): Values => valuesIn(this.copy())
}
const valuesIn = (book: Workbook): Map<string, Scalar> =>
  new Map(
    book.sheets.flatMap((on) =>
      [...on.filledRows].flatMap(([row, cells]) =>
        [...cells].flatMap(([column, cell]) =>
          cell.formula === undefined ? [] : [[`${on.id}/${row}/${column}`, shownValue(cell)] as const],
        ),
      ),
    ),
  )
function startingFrom(before: Values, change: Recorded): Values {
  const starts = new Map(before)
  if (change.resultsBefore !== undefined)
    for (const { sheet: on, cells } of Schema.decodeUnknownSync(RecordedResults)(change.resultsBefore).sheets)
      for (const [row, column, letter, value = null] of cells)
        if (letter === 'c' || letter === 's') starts.set(`${on}/${row}/${column}`, value)
  return starts
}
function workedFrom(book: Workbook, starts: Values): Values {
  for (const on of book.sheets)
    for (const [row, cells] of on.filledRows)
      for (const [column, cell] of cells) {
        const value = starts.get(`${on.id}/${row}/${column}`)
        if (cell.formula !== undefined && value !== undefined)
          book.putResult(on.id, row, column, { state: 'saved', value })
      }
  return new Map(
    new Calculator(book).workings.cells.all.flatMap((node) =>
      node.calculates ? [[node.name, node.value] as const] : [],
    ),
  )
}
const plain = (value: Scalar | undefined): string =>
  typeof value === 'number'
    ? value.toPrecision(7)
    : typeof value === 'object' && value !== null
      ? value.error
      : String(value)
const near = (a: Scalar | undefined, b: Scalar | undefined): boolean =>
  typeof a === 'number' && typeof b === 'number'
    ? Math.abs(a - b) <= 1e-6 * Math.max(1, Math.abs(a))
    : plain(a) === plain(b)
const differing = (a: Values, b: Values): readonly string[] =>
  [...new Set([...a.keys(), ...b.keys()])]
    .filter((name) => !near(a.get(name), b.get(name)))
    .map((name) => `${name}: ${plain(a.get(name))}, and from the start ${plain(b.get(name))}`)
const shown = (values: Values): readonly string[] =>
  [...values].map(([name, value]) => `${name} ${plain(value)}`).sort()
function circular(random: Random): Record<string, WrittenCell> {
  const cells: Record<string, WrittenCell> = {}
  for (let row = 1; row <= pairs; row++) {
    const from = row > 1 && random(3) === 0 ? `C${row - 1}` : `A${row}`,
      formulas = [
        `=(${from}+C${row})/${random(4) + 3}`,
        `=${from}*0.1+C${row}/4`,
        `=IF(C${row}>50,60,2)+${from}*0`,
        `=(${from}+AVERAGE(C${row}:C${row}))*0.2`,
      ]
    cells[`A${row}`] = random(20) + 1
    cells[`B${row}`] = formulas[random(formulas.length)] ?? '=1'
    cells[`C${row}`] = random(2) === 0 ? `=B${row}+A${row}` : `=B${row}*1.1`
    cells[`D${row}`] = `=B${row}/A${row}`
  }
  return cells
}
describe('taking back a change in a workbook with circular formulas', () => {
  it('N16 brings the numbers back after a typed value put an error into the circle, also when somebody changed something else since', () => {
    const made = new CircularWorkbook({ A1: 1000, B1: 0.1, C1: '=(A1+D1)/2*B1', D1: '=A1+C1', F1: 5, G1: '=F1*2' }),
      before = shown(made.values())
    made.type('B1', '=1/0')
    const [broken] = made.changes
    made.type('F1', 6)
    expect(shown(made.values()).filter((line) => line.endsWith('#DIV/0!') && !line.includes('/1/2 '))).toHaveLength(2)
    expect(broken === undefined ? false : made.undo(broken)).toBe(true)
    expect(shown(made.values()).filter((line) => !line.includes('/7 '))).toEqual(
      before.filter((line) => !line.includes('/7 ')),
    )
  })
  it('N16 shows no earlier number when what the circle needs has changed since', () => {
    const made = new CircularWorkbook({ A1: 1000, B1: 0.1, C1: '=(A1+D1)/2*B1', D1: '=A1+C1' })
    made.type('B1', 'none')
    const [broken] = made.changes
    made.type('A1', 'nothing')
    if (broken !== undefined) made.undo(broken)
    expect(shown(made.values()).every((line) => line.endsWith('#VALUE!'))).toBe(true)
  })
  it(`N16 gives what a full calculation gives that starts from the same numbers, in ${seeds} random workbooks`, () => {
    let compared = 0,
      healed = 0
    for (let seed = 1; seed <= seeds; seed++) {
      const random = randomFrom(seed * 7_919),
        made = new CircularWorkbook(circular(random)),
        row = (): number => random(pairs) + 1
      for (let turn = 0; turn < 30; turn++) {
        const kind = random(10),
          change = kind < 4 ? made.changes[random(made.changes.length)] : undefined
        if (change === undefined) {
          if (kind === 9) made.edit({ edit: 'insertRows', before: `S!${row()}:${row()}`, count: 1 })
          else made.type(`A${row()}`, kind > 6 ? (['none', '=1/0', 0][random(3)] ?? 0) : random(30) + 1)
          continue
        }
        const before = made.values(),
          starts = startingFrom(before, change)
        if (!made.undo(change)) continue
        compared++
        const after = made.values()
        if ([...before].some(([name, value]) => typeof value === 'object' && typeof after.get(name) === 'number'))
          healed++
        expect({ seed, turn, differing: differing(after, workedFrom(made.copy(), starts)) }).toEqual({
          seed,
          turn,
          differing: [],
        })
      }
    }
    expect(compared).toBeGreaterThan(200)
    expect(healed).toBeGreaterThan(50)
  }, 60_000)
})
