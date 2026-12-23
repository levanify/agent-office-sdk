import { describe, expect, it } from 'vitest'
import { everyEdit } from '../changing/every-edit.data.ts'
import { atNine, calculated, contextOf, openSheet } from '../changing/on-the-rich-workbook.ts'
import { randomEdit, randomFrom } from '../changing/random-edits.ts'
import { formulaAt, opened, valueAt, written } from '../file/made-file.ts'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import { savedByExcel } from './excel-saves.ts'
import { heldAsValues, withoutNotesAt, wrongAt } from './lost-link-cells.ts'
import { saidBy } from './said-by-book.ts'
import { brought } from './trying-uploads.ts'

const start = calculated(),
  gave = written(openSheet(start).reader).bytes,
  snapshot = saveSnapshot(opened(gave))
function differences(
  edits: readonly Parameters<ReturnType<typeof openSheet>['request']>[0][number][],
  seed: string,
): readonly string[] {
  const there = openSheet(snapshot)
  let n = 0
  for (const edit of edits) there.request([edit], contextOf('u_1', `${seed}${++n}x`), atNine)
  const came = savedByExcel(written(there.reader).bytes),
    { after, told } = brought(start, gave, came),
    next = written(after.reader)
  const held = heldAsValues(openSnapshot(start), opened(gave), openSnapshot(after.save())),
    places = new Set(held.map((one) => one.place))
  const want = saidBy(opened(came)),
    have = saidBy(withoutNotesAt(opened(next.bytes), held))
  const wrong = [...new Set([...want.keys(), ...have.keys()])]
    .filter((key) => !places.has(key) && want.get(key) !== have.get(key))
    .map((key) => `${key}: ${String(want.get(key))} / ${String(have.get(key))}`)
  return told.notes.length > 0 ? [] : [...held.flatMap((one) => wrongAt(one, opened(came), next)), ...wrong].slice(0, 4)
}
const all = everyEdit.flatMap(({ edit, inputs }) =>
  inputs.map((input, i) => ({ name: `${edit} ${i + 1}`, asked: { ...input, edit } })),
)
describe('Every change that can be made in Excel', () => {
  it.each(all)(
    'F11 is the same here after the upload: $name',
    ({ asked }) => {
      expect(differences([asked], 'e')).toEqual([])
    },
    60_000,
  )
  it.each(Array.from({ length: 40 }, (_, i) => i + 1))(
    'F11 comes back whole after five random changes, number %i',
    (seed) => {
      const random = randomFrom(seed * 7_919)
      expect(
        differences(
          Array.from({ length: 5 }, () => randomEdit(random)),
          'r',
        ),
      ).toEqual([])
    },
    60_000,
  )
  it('F11 takes a number that somebody typed over the last value of a missing link [cap:SH-73]', () => {
    const typedOver = "'Model'!A8",
      there = openSheet(snapshot)
    expect([formulaAt(openSnapshot(start), typedOver), valueAt(openSnapshot(snapshot), typedOver)]).toEqual([
      '[1]Plan!B2*B2',
      21,
    ])
    there.request([{ edit: 'setCells', at: typedOver, values: [[25]] }], contextOf('u_1', 'v1x'), atNine)
    const { after, told } = brought(start, gave, savedByExcel(written(there.reader).bytes)),
      copy = opened(written(after.reader).bytes)
    expect(
      [openSnapshot(after.save()), copy].map((book) => [formulaAt(book, typedOver), valueAt(book, typedOver)]),
    ).toEqual([
      [undefined, 25],
      [undefined, 25],
    ])
    expect(told.asks.map((one) => one.shownAt)).toEqual(['Model!A8'])
  })
  it('F11 keeps the formula of a missing link when its input is deleted, and does not give its old number as current [cap:SH-73]', () => {
    const there = openSheet(snapshot),
      place = 'Model!A8'
    there.request([{ edit: 'deleteColumns', columns: "'Model'!B:B" }], contextOf('u_1', 'w1x'), atNine)
    const { after } = brought(start, gave, savedByExcel(written(there.reader).bytes)),
      next = written(after.reader),
      copy = opened(next.bytes)
    expect(formulaAt(openSnapshot(after.save()), place)).toBe('[1]Plan!B2*#REF!')
    expect(valueAt(copy, place)).toEqual({ error: '#N/A' })
    expect(formulaAt(copy, 'Model!D2')).toBe('TABLE(#REF!,#REF!)')
    expect(next.notCurrent.find((one) => one.place === place)).toMatchObject({
      lastKnown: 21,
      formulaRemoved: true,
      noted: true,
    })
  })
})
