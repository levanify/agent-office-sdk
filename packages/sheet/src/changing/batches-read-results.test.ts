import { describe, expect, it } from 'vitest'
import { writtenWorkbook, type WrittenCell } from '../calculator/written-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import type { Result, Scalar } from '../model/cell.ts'
import { sheet } from '../public.ts'
import { everyEdit } from './every-edit.data.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { randomEdit, randomFrom } from './random-edits.ts'
import { valueIn } from './reading-values.ts'
import { stateText } from './state-text.ts'
import type { RawEdit } from '@office/core'

const rich = calculated(), notRead = new Set(sheet.edits.filter((e) => e.results === 'not read').map((e) => e.name))
const cases = everyEdit.flatMap(({ edit, inputs }) => inputs.map((input, i) => ({ edit: { ...input, edit }, name: `${edit} ${i + 1}` })))
function withOtherResults(): Uint8Array {
  const file = sheet.open(rich), moved = (value: Scalar): Scalar => (typeof value === 'number' ? value * 3 + 1_000 : typeof value === 'string' ? `other ${value}` : typeof value === 'boolean' ? !value : 4)
  const next = (result: Result | undefined): Result | undefined => (result?.state === 'calculated' || result?.state === 'saved' ? { state: result.state, value: moved(result.value) } : result)
  for (const { id, filledRows } of file.sheets) for (const [row, line] of filledRows) for (const [column, cell] of line) if (cell.result !== undefined) file.putResult(id, row, column, next(cell.result))
  return saveSnapshot(file)
}
function madeOf(bytes: Uint8Array, edit: RawEdit): string {
  const file = openSheet(bytes), made = file.request([edit], contextOf(), undefined)
  return 'refusal' in made ? made.refusal.message : JSON.stringify(made.edits) + stateText(file.reader, 'none')
}
const open = (cells: { readonly [address: string]: WrittenCell }): OpenSheet => { const file = openSheet(saveSnapshot(writtenWorkbook({ sheets: { S: cells } }))); file.settle(atNine); return openSheet(file.save()) }
const values = (file: OpenSheet, ...addresses: readonly string[]): readonly unknown[] => addresses.map((address) => valueIn(file.reader, `S!${address}`))
const typed = (at: string, ...row: readonly (string | number)[]): RawEdit => ({ edit: 'setCells', at: `S!${at}`, values: [row] })

describe('edits that read results', () => {
  it('A01 makes the same of other results, for every edit that says it reads none', () => {
    const others = withOtherResults(), random = randomFrom(20_261), edits = [...cases.map((c) => c.edit), ...Array.from({ length: 400 }, () => randomEdit(random))].filter((e) => notRead.has(e.edit))
    expect(edits.filter((edit) => madeOf(rich, edit) !== madeOf(others, edit))).toEqual([])
    expect(madeOf(rich, { edit: 'copyCells', from: 'Revenue!B7:C7', to: 'Deals!F8', what: 'values' })).not.toBe(madeOf(others, { edit: 'copyCells', from: 'Revenue!B7:C7', to: 'Deals!F8', what: 'values' }))
  }, 120_000)
  it.each(cases)('A01 makes of one request what it makes of two: $name', ({ edit }) => {
    const before: RawEdit = { edit: 'setCells', at: 'Revenue!B3', values: [[777, 333]] }, file = openSheet(rich), apart = openSheet(rich), copy = openSheet(rich), start = stateText(file.reader)
    const together = file.request([before, edit], contextOf(), atNine)
    done(apart.request([before], contextOf(), atNine))
    const second = apart.request([edit], contextOf(), atNine)
    if ('refusal' in together || 'refusal' in second) { expect(together).toMatchObject({ refusal: 'refusal' in second ? second.refusal : {} }); expect(stateText(file.reader)).toBe(start); return }
    expect(stateText(file.reader)).toBe(stateText(apart.reader))
    copy.replay(together)
    expect(stateText(copy.reader)).toBe(stateText(file.reader))
    file.takeBack(together)
    expect(stateText(file.reader)).toBe(start)
  })
  it('S19 pastes the numbers that the same request works out', () => {
    const file = open({ A1: 100, B1: '=A1*2' })
    done(file.request([typed('A1', 200), { edit: 'copyCells', from: 'S!B1', to: 'S!B1', what: 'values' }], contextOf(), atNine))
    expect(values(file, 'B1')).toEqual([400])
  })
  it('S12 S13 sorts and filters by the numbers that the same request works out', () => {
    const cells = { A1: 'Key', A2: '=D2', A3: '=D3', A4: '=D4', D2: 1, D3: 2, D4: 3 }, change: RawEdit = { edit: 'setCells', at: 'S!D2', values: [[30], [20], [10]] }
    const sorted = open({ A1: '=D1', A2: '=D2', A3: '=D3', D1: 1, D2: 2, D3: 3, B1: 'a', B2: 'b', B3: 'c' })
    done(sorted.request([{ edit: 'setCells', at: 'S!D1', values: [[30], [20], [10]] }, { edit: 'sort', range: 'S!A1:B3', headings: false, by: [{ column: 'A', descending: true }] }], contextOf(), atNine))
    expect(values(sorted, 'B1', 'B2', 'B3')).toEqual(['a', 'b', 'c'])
    const filtered = open(cells)
    done(filtered.request([change, { edit: 'setFilter', range: 'S!A1:A4', columns: [{ column: 'Key', conditions: [{ is: 'greaterThan', value: 15 }] }] }], contextOf(), atNine))
    expect([...filtered.reader.sheets[0]?.rowSizes ?? []].filter(([, size]) => size.hidden).map(([row]) => filtered.reader.sheets[0]?.rows.positionOf(row))).toEqual([4])
  })
  it('A01 leaves an edit to the server while a number that it may need is not calculated', () => {
    let left = 0
    const file = open({ A1: 100, B1: '=A1*2' }), context = { ...contextOf(), leaveToServer: () => { left++ } }, paste: RawEdit = { edit: 'copyCells', from: 'S!B1', to: 'S!C1', what: 'values' }
    expect('refusal' in file.request([paste], context, undefined)).toBe(false)
    expect('refusal' in file.request([typed('A1', 5), typed('A2', 6)], context, undefined)).toBe(false)
    expect(left).toBe(0)
    expect(file.request([typed('A1', 200), paste], context, undefined)).toMatchObject({ index: 1 })
    expect(left).toBe(1)
  })
})
