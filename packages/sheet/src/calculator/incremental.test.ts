import { describe, expect, it } from 'vitest'
import { shownValue, type Cell } from '../model/cell.ts'
import { putResults, settleWorkbook } from './settle.ts'
import { worked, type WorkedWorkbook } from './worked-workbook.ts'
import { writeCell, type WrittenCell } from './written-workbook.ts'

const rows = 14, letters = ['A', 'B', 'C', 'D', 'E', 'F'] as const, names = { Pick: '=S!$A$2', Block: '=S!$A$1:$B$6', Ahead: '=S!A1+1' }
function randomFrom(seed: number): (most: number) => number {
  let n = seed
  return (most) => { n = Math.imul(n, 1_103_515_245) + 12_345 >>> 0; return Math.floor(n / 4_294_967_296 * most) }
}
function contentAt(random: (most: number) => number): WrittenCell | undefined {
  const cell = (): string => `${letters[random(4)] ?? 'A'}${random(rows) + 1}`, range = (): string => `${cell()}:${cell()}`
  const formulas = [
    `=${cell()}+${cell()}`, `=SUM(${range()})`, `=IF(${cell()}>3,${cell()},${cell()})`, `=IFERROR(${cell()}/${cell()},-1)`, `=SUMIFS(A1:A9,B1:B9,">"&${cell()})`, `=OFFSET(A1,${random(4)},${random(3)})`,
    `=SUM(OFFSET(A1,0,0,IF(ISNUMBER(${cell()}),3,5),2))`, `=MATCH(${cell()},A1:A14,0)`, `=SUM(Block)+Pick`, `=Ahead`, `=INDEX(Block,2,1)`, `=COUNT(A:B)`, `=MAX(${range()})&"x"`, `=A1:B${random(3) + 1}*2`, `=MAKEARRAY(IF(ISNUMBER(${cell()}),2,3),1,LAMBDA(r,c,r))`, `=SUM(${cell()}#)`, `=AVERAGE(${range()})`,
  ]
  const kind = random(10)
  return kind < 4 ? random(12) - 2 : kind === 4 ? undefined : kind === 5 ? ['x', '5', true, ''][random(4)] ?? null : formulas[random(formulas.length)]
}
const lines = Array.from({ length: rows + 3 }, (_, i) => i + 1), all = letters.flatMap((l) => lines.map((line) => `${l}${line}`)), now = { now: '2026-12-19T11:00:00', fresh: 'no' } as const
type Look = () => readonly (Cell | undefined)[]
function lookAt(made: WorkedWorkbook): Look {
  const [sheet] = made.book.sheets
  if (sheet === undefined) throw new Error('A workbook has a sheet')
  const places = letters.flatMap((_, i) => lines.map((line) => ({ row: sheet.rows.keyAt(line), column: sheet.columns.keyAt(i + 1) })))
  return () => places.map(({ row, column }) => (row === undefined || column === undefined ? undefined : sheet.cell(row, column)))
}
const answers = (look: Look): readonly unknown[] => look().map((cell) => [shownValue(cell), cell?.result?.state])
const valuesOf = (look: Look, kept: readonly boolean[]): readonly unknown[] => look().flatMap((cell, i) => (kept[i] === true ? [{ at: all[i], value: shownValue(cell) }] : []))
function undoOne(made: WorkedWorkbook, look: Look, random: (most: number) => number): void {
  const address = `${letters[random(letters.length)] ?? 'A'}${random(rows) + 1}`, before = answers(look), found = made.book.find(`S!${address}`)
  if (found === undefined) return
  const { fromRow, fromColumn } = found.area, old = found.sheet.cell(fromRow, fromColumn)
  writeCell(made.book, 'S', address, contentAt(random))
  const settled = settleWorkbook(made.book, now)
  made.book.putCell(found.sheet.id, fromRow, fromColumn, old)
  if (settled !== undefined) putResults(made.book, settled.before)
  expect(answers(look)).toEqual(before)
}
describe('working out only what changed', () => {
  for (const loops of [false, true]) for (const first of [1, 51, 101, 151, 201, 251]) it(`N02 gives the same answer as working out everything, in workbooks ${loops ? 'where formulas need each other in a circle' : 'without circles'}, seeds ${first} to ${first + 49}`, () => {
    let compared = 0
    for (let seed = first; seed < first + 50; seed++) {
      const random = randomFrom(seed * 7_919), cells = new Map<string, WrittenCell>()
      const made = worked({}, { names }), look = lookAt(made)
      for (let edit = 0; edit < 60; edit++) {
        const address = `${letters[random(letters.length)] ?? 'A'}${random(rows) + 1}`, content = contentAt(random)
        made.type({ [address]: content })
        if (!loops && made.calculator.loops().length > 0) { made.type({ [address]: cells.get(address) }); continue }
        if (content === undefined) cells.delete(address); else cells.set(address, content)
        if (random(3) === 0) undoOne(made, look, random)
      }
      if (made.calculator.loops().length > 0 !== loops) continue
      if (look().some((cell) => cell?.spilledFrom !== undefined && cell.result?.state === 'missing')) continue
      const shown = answers(look)
      made.book.putNames(made.book.names)
      made.settle()
      expect({ seed, again: answers(look) }).toEqual({ seed, again: shown })
      const whole = worked(Object.fromEntries(cells), { names }), lookAtWhole = lookAt(whole)
      if ([...look(), ...lookAtWhole()].some((cell) => { const value = shownValue(cell); return typeof value === 'object' && value?.error === '#SPILL!' })) continue
      const lost = new Set([...made.calculator.loops(), ...whole.calculator.loops()].map((p) => `${letters[p.column - 1]}${p.row}`))
      const kept = look().map((cell, i) => !loops || !lost.has(all[i] ?? '') && cell?.result?.state !== 'out_of_date' && cell?.result?.state !== 'missing')
      compared++
      expect({ seed, values: valuesOf(look, kept) }).toEqual({ seed, values: valuesOf(lookAtWhole, kept) })
    }
    expect(compared).toBeGreaterThan(5)
  })
})
