import { describe, expect, it } from 'vitest'
import { sheet } from '../public.ts'
import { everyEdit, onOldResults } from './every-edit.data.ts'
import {
  ownerRange,
  policyGuard,
  atNine,
  calculated,
  calculatedWith,
  contextOf,
  copyOf,
  done,
  openSheet,
  type OpenSheet,
} from './on-the-rich-workbook.ts'
import { everyRefusal, type RefusalCases } from './every-refusal.data.ts'
import { stateText } from './state-text.ts'

const rich = calculated(),
  others = { pivot: calculatedWith('pivot'), unknown: calculatedWith('unknown') } as const
const text = (file: OpenSheet): string => stateText(file.reader)
const ofCharts = /Chart|Series|setAxis|setFinanceParts|deleteShapes|placeOnSheet/,
  own = sheet.edits.filter((e) => !ofCharts.test(e.name)),
  everyCase = [
    {
      edit: ownerRange.edit,
      proves: 'S18 [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]',
      inputs: [{ range: ownerRange.range, grants: ownerRange.grants }],
      start: rich,
    },
    ...everyEdit.map((c) => ({ ...c, start: rich })),
    ...onOldResults.map((c) => {
      const file = openSheet(rich)
      done(file.request([c.first], contextOf('u_3', 'f'), atNine))
      return { ...c, start: file.save() }
    }),
  ]

const refusals: readonly RefusalCases[] = [
  ...everyRefusal,
  {
    edit: ownerRange.edit,
    proves: 'S18 [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]',
    cases: {
      invalid: { input: { range: 'B3', grants: [] } },
      deleted: { input: { range: ownerRange.range, grants: null } },
      not_allowed: { input: { range: ownerRange.range, grants: ownerRange.grants } },
    },
  },
]
describe('every spreadsheet edit', () => {
  it('A01 has a case, and a case that is refused', () => {
    const done = new Set(everyCase.map((c) => c.edit)),
      refused = new Set(refusals.map((c) => c.edit))
    expect(own.map((e) => e.name).filter((name) => !done.has(name))).toEqual([])
    expect(own.filter((e) => e.refuses.length > 0 && !refused.has(e.name)).map((e) => e.name)).toEqual([])
  })
  for (const { edit, proves, inputs, start } of everyCase)
    for (const [i, input] of inputs.entries())
      it(`${proves} ${edit} is done, taken back, done again, saved and replayed the same (${i + 1})`, () => {
        const file = openSheet(start),
          copy = openSheet(start),
          frozen = copyOf(file.reader),
          before = text(file),
          seen = stateText(frozen)
        const change = done(file.request([{ edit, ...input }], contextOf(), atNine, policyGuard(edit))),
          after = text(file)
        expect(stateText(frozen)).toBe(seen)
        copy.replay(change)
        expect(text(copy)).toBe(after)
        expect(stateText(copyOf(file.reader))).toBe(after)
        expect(text(openSheet(file.save()))).toBe(after)
        const back = done(file.accept(change.undo, atNine, policyGuard(edit), 'undo'))
        expect(text(file)).toBe(before)
        done(file.accept(back.undo, atNine, policyGuard(edit), 'undo'))
        expect(text(file)).toBe(after)
        copy.takeBack(change)
        expect(text(copy)).toBe(before)
      })
  for (const { edit, proves, cases } of refusals)
    for (const [reason, { input, first, in: more }] of Object.entries(cases))
      it(`${proves} ${edit} is refused with clear words: ${reason}`, () => {
        const file = openSheet(more === undefined ? rich : others[more])
        if (first !== undefined) done(file.request([{ edit: 'setCells', ...first }], contextOf(), atNine))
        const before = text(file),
          tried = file.request([{ edit, ...input }], contextOf('u_2'), atNine)
        if (!('refusal' in tried)) throw new Error(`${edit} was done`)
        expect(tried.refusal.refused).toBe(reason)
        expect(tried.refusal.message).toMatch(/^.{10,}[^.]$/su)
        expect(text(file)).toBe(before)
      })
  for (const { edit, proves, inputs, start } of everyCase)
    it(`${proves} ${edit} never breaks when what it names was deleted in the meantime`, () => {
      for (const input of inputs)
        for (const gone of ['Revenue', 'Deals', 'Model']) {
          const change = done(openSheet(start).request([{ edit, ...input }], contextOf(), atNine, policyGuard(edit))),
            file = openSheet(start)
          done(file.request([{ edit: 'deleteSheet', sheet: gone }], contextOf('u_2', 'z'), atNine))
          const before = text(file),
            tried = file.accept(change.edits, atNine, policyGuard(edit))
          if ('refusal' in tried) expect(text(file)).toBe(before)
          else expect(text(openSheet(file.save()))).toBe(text(file))
        }
    })
})
