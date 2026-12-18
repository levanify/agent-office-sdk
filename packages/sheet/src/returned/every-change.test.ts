import { describe, expect, it } from 'vitest'
import { everyEdit } from '../changing/every-edit.data.ts'
import { atNine, calculated, contextOf, openSheet } from '../changing/on-the-rich-workbook.ts'
import { randomEdit, randomFrom } from '../changing/random-edits.ts'
import { opened, written } from '../file/made-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { savedByExcel } from './excel-saves.ts'
import { saidBy } from './said-by-book.ts'
import { brought } from './trying-uploads.ts'

const start = calculated(), gave = written(openSheet(start).reader).bytes, snapshot = saveSnapshot(opened(gave))
function differences(edits: readonly Parameters<ReturnType<typeof openSheet>['request']>[0][number][], seed: string): readonly string[] {
  const there = openSheet(snapshot)
  let n = 0
  for (const edit of edits) there.request([edit], contextOf('u_1', `${seed}${++n}x`), atNine)
  const came = savedByExcel(written(there.reader).bytes), { after, told } = brought(start, gave, came), want = saidBy(opened(came)), have = saidBy(opened(written(after.reader).bytes))
  const wrong = [...new Set([...want.keys(), ...have.keys()])].filter((key) => want.get(key) !== have.get(key)).map((key) => `${key}: ${String(want.get(key))} / ${String(have.get(key))}`)
  return told.notes.length > 0 ? [] : wrong.slice(0, 4)
}
const all = everyEdit.flatMap(({ edit, inputs }) => inputs.map((input, i) => ({ name: `${edit} ${i + 1}`, asked: { ...input, edit } })))
describe('Every change that can be made in Excel', () => {
  it.each(all)('F11 is the same here after the upload: $name', ({ asked }) => { expect(differences([asked], 'e')).toEqual([]) }, 60_000)
  it.each(Array.from({ length: 40 }, (_, i) => i + 1))('F11 comes back whole after five random changes, number %i', (seed) => {
    const random = randomFrom(seed * 7_919)
    expect(differences(Array.from({ length: 5 }, () => randomEdit(random)), 'r')).toEqual([])
  }, 60_000)
})
