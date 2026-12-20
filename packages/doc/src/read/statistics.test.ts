import { isRefusal, type Refusal, type Role } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read, type StatisticsScope } from '../public.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, first = 'paragraph 1'
const boundaries = () => ({ words: new Intl.Segmenter('ja', { granularity: 'word' }), characters: new Intl.Segmenter('ja', { granularity: 'grapheme' }) })
const point = (offset: number, at = first) => ({ at, offset })
const fragment = 'e\u0301, 東京 👩‍💻!'
function sample() {
  const file = documents.create('Counts', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'X ' + fragment + ' Y' }, { paragraph: 'Fin.' }] }]))
  return file
}
const snapshot = (file: ReturnType<typeof sample>) => openSnapshot(done(file.save()))
function measure(doc: ReturnType<typeof snapshot>, query: StatisticsScope, role: Role) {
  return read(doc, { what: 'statistics', query, role, boundaries: boundaries() })
}
it('W08 counts punctuation, combining marks and a joined emoji in a multilingual selection [cap:DO-07]', () => {
  const file = sample(), original = snapshot(file), base = file.revision
  const query = { scope: 'selection', from: point(2), to: point(2 + fragment.length) } as const
  const counts = { words: 2, characters: 8, withoutSpaces: 6 }
  expect(measure(original, query, 'viewer')).toEqual({ statistics: counts, marks: new Map() })
  expect(done(measure(original, { ...query, to: point(4, 'paragraph 2') }, 'owner')).statistics).toEqual({ words: 4, characters: 14, withoutSpaces: 11 })
  expect(done(measure(original, { ...query, to: point(2) }, 'editor')).statistics).toEqual({ words: 0, characters: 0, withoutSpaces: 0 })
  expect(file.revision).toBe(base)
  const restored = done(documents.importOffice(done(file.exportOffice()).bytes, 'Counts.docx', host))
  expect(done(measure(snapshot(restored), query, 'commenter')).statistics).toEqual(counts)
})
it('W01 includes notes only on request and never counts deleted words or drawing placeholders [cap:DO-07]', () => {
  const file = documents.create('Notes', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'One old' }, { table: { content: [['Two', 'Three']], headingRows: 0, totalRow: false } }] },
    { edit: 'setText', at: first, part: { find: ' old' }, text: '', tracked: true },
    { edit: 'addFootnote', at: first, offset: 3, text: 'Extra note' },
  ]))
  const original = snapshot(file)
  const count = (includeNotes: boolean) => done(measure(snapshot(file), { scope: 'document', includeNotes }, 'viewer')).statistics
  const body = { words: 3, characters: 11, withoutSpaces: 11 }
  expect(count(false)).toEqual(body)
  expect(count(true)).toEqual({ words: 5, characters: 21, withoutSpaces: 20 })
  done(file.edit([{ edit: 'setText', at: 'table 1 A1', text: 'Two four' }]))
  expect(count(false)?.words).toBe(4)
  done(file.undo())
  expect(count(false)).toEqual(body)
  done(file.redo())
  expect(count(false)?.words).toBe(4)
  expect(done(measure(original, { scope: 'document', includeNotes: false }, 'owner')).statistics).toEqual(body)
})
it('W08 refuses offsets splitting a grapheme, invalid addresses and reversed selections [cap:DO-07]', () => {
  const doc = snapshot(sample())
  for (const [from, to] of [[point(0), point(3)], [point(9), point(11)], [point(0), point(200)], [point(4), point(2)], [point(2, 'paragraph 2'), point(1)], [point(0), point(1, 'paragraph 9')]] as const) {
    expect(measure(doc, { scope: 'selection', from, to }, 'owner')).toHaveProperty('refused', 'invalid')
  }
})
