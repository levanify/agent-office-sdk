import { describe, expect, it } from 'vitest'
import { writtenWorkbook, type WrittenCell } from '../calculator/written-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { everyEdit } from './every-edit.data.ts'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { randomEdit, randomFrom } from './random-edits.ts'
import { valueIn } from './reading-values.ts'
import { stateText } from './state-text.ts'
import type { Attempt, RawEdit, Recorded, Refusal } from '@office/core'

const rich = calculated(), staysInPlace = new Set(['setCells', 'copyCells', 'fillCells', 'clearCells', 'setStyle', 'setHidden', 'setNote', 'sort', 'mergeCells', 'setFilter', 'setConditionalFormats'])
function firstRefusal(edits: readonly RawEdit[], run: (edit: RawEdit) => Recorded | Attempt): Refusal | undefined {
  for (const edit of edits) { const made = run(edit); if ('refusal' in made) return made.refusal }
  return undefined
}
const cases = everyEdit.flatMap(({ edit, inputs }) => inputs.map((input, i) => ({ edit: { ...input, edit }, name: `${edit} ${i + 1}` })))
const open = (cells: { readonly [address: string]: WrittenCell }): OpenSheet => { const file = openSheet(saveSnapshot(writtenWorkbook({ sheets: { S: cells } }))); file.settle(atNine); return openSheet(file.save()) }
const values = (file: OpenSheet, ...addresses: readonly string[]): readonly unknown[] => addresses.map((address) => valueIn(file.reader, `S!${address}`))
const typed = (at: string, ...row: readonly (string | number)[]): RawEdit => ({ edit: 'setCells', at: `S!${at}`, values: [row] })

describe('edits that read results', () => {
  it.each(Array.from({ length: 8 }, (_, i) => i))('A01 makes of several random edits in one request what it makes of them one at a time (%i of 8)', (part) => {
    let together = 0
    for (let seed = part * 40 + 1; seed <= part * 40 + 40; seed++) {
      const random = randomFrom(seed * 7_919), inputs = Array.from({ length: 1 + random(3) }, (): RawEdit => ({ edit: 'setCells', at: `Revenue!${['B3', 'C3', 'B4', 'C5', 'D3'][random(5)] ?? 'B3'}`, values: [[random(900)]] }))
      const edits = [...inputs, ...Array.from({ length: 4 }, () => randomEdit(random)).filter((e) => staysInPlace.has(e.edit)), randomEdit(random)], one = openSheet(rich), each = openSheet(rich), contexts = [contextOf(), contextOf()] as const
      const made = one.request(edits, contexts[0], atNine), apart = firstRefusal(edits, (edit) => each.request([edit], contexts[1], atNine))
      expect({ seed, edits, refused: 'refusal' in made ? made.refusal.refused : undefined }).toEqual({ seed, edits, refused: apart?.refused })
      if ('refusal' in made) continue
      together++
      expect({ seed, edits, same: stateText(one.reader, 'trusted') === stateText(each.reader, 'trusted') }).toEqual({ seed, edits, same: true })
    }
    expect(together).toBeGreaterThan(4)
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
