import { describe, expect, it } from 'vitest'
import type { Recorded, StoredEdit } from '@office/core'
import { atNine, calculated, contextOf, copyOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { randomEdit, randomFrom } from './random-edits.ts'
import { layoutIn, layoutOf, type SheetLayout } from '../model/meaning.ts'
import { stateText } from './state-text.ts'

const rich = calculated(), chains = 40, long = 100
const text = (file: OpenSheet): string => stateText(file.reader), undone = (file: OpenSheet): string => stateText(file.reader, file.reader.calculation.loops ? 'none' : 'trusted')
const layoutText = ({ blocks, labels, kinds, units }: SheetLayout): string => JSON.stringify([blocks, labels, [...units], [...kinds].filter(([, kind]) => kind !== 'blank').sort(([a], [b]) => a - b)])
const layoutsThat = (file: OpenSheet, how: typeof layoutOf): readonly string[] => file.reader.sheets.map((sheet) => layoutText(how(file.reader, sheet)))
interface Step { readonly undo: readonly StoredEdit[]; readonly before: string; readonly recorded: Recorded }

describe('long chains of random edits and undos', () => {
  for (let seed = 1; seed <= chains; seed++) it(`A10 comes back to each earlier state, with the same on every copy (${seed} of ${chains})`, () => {
    const random = randomFrom(seed * 7_919), file = openSheet(rich), copy = openSheet(rich), steps: Step[] = [], start = undone(file)
    let made = 0
    const takeBack = (): void => {
      const last = steps.pop()
      if (last === undefined) return
      copy.replay(done(file.accept(last.undo, atNine, {}, 'undo')))
      expect(undone(file)).toBe(last.before)
      expect(text(copy)).toBe(text(file))
      expect(layoutsThat(file, layoutIn)).toEqual(layoutsThat(file, layoutOf))
    }
    for (let tries = 0; made < long && tries < long * 20; tries++) {
      if (random(5) === 0) { takeBack(); continue }
      const before = undone(file), now = text(file), edit = randomEdit(random), recorded = file.request([edit], contextOf('u_1', `s${tries}x`), atNine)
      if ('refusal' in recorded) { expect(text(file)).toBe(now); continue }
      copy.replay(recorded)
      expect(layoutsThat(file, layoutIn)).toEqual(layoutsThat(file, layoutOf))
      steps.push({ undo: recorded.undo, before, recorded })
      if (++made % 20 === 0) { expect(text(copy)).toBe(text(file)); expect(stateText(copyOf(file.reader))).toBe(text(file)) }
    }
    expect(made).toBe(long)
    while (steps.length > 0) takeBack()
    expect(undone(file)).toBe(start)
    expect(undone(copy)).toBe(start)
  })
})
