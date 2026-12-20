import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Session = ReturnType<typeof documents.create>
const at = 'paragraph 1'
const proposals = (file: Session) => done(file.read({ what: 'outline' })).outline?.filter((e) => e.place.startsWith('change ')).map((e) => e.title)
const text = (file: Session) => done(file.read({ place: at })).text?.[0]?.text
function draft() {
  const ids = shelfContext().ids
  const author = (name: string) => ({ context: () => ({ ...shelfContext(), ids, author: name === 'Lee' ? 'u_1' : 'u_2', authorName: name }) })
  const file = documents.create('Review', author('Lee'))
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Review old data' }] }]))
  done(file.edit([
    { edit: 'setText', at, part: { from: 0, to: 0 }, text: 'Please ', tracked: true },
    { edit: 'setTextStyle', at, part: { find: 'Review' }, style: { bold: true }, tracked: true },
  ]))
  const other = documents.open(done(file.save()), author('Kim'))
  done(other.edit([
    { edit: 'setText', at, part: { find: 'old ' }, text: '', tracked: true },
    { edit: 'setTextStyle', at, part: { find: 'data' }, style: { italic: true }, tracked: true },
  ]))
  return done(documents.importOffice(done(other.exportOffice()).bytes, 'Review.docx', author('Lee')))
}
it('W07 identifies the exact words of two formatting proposals in one paragraph after DOCX import [cap:DO-60]', () => {
  const file = draft()
  expect(proposals(file)).toEqual([
    expect.stringContaining('added by Lee'), expect.stringContaining('formatted by Lee in paragraph 1: "Review"'),
    expect.stringContaining('deleted by Kim'), expect.stringContaining('formatted by Kim in paragraph 1: "data"'),
  ])
  const viewer = done(read(openSnapshot(done(file.save())), { what: 'outline', place: undefined, after: undefined, limit: 50, role: 'viewer' }))
  expect(viewer.outline?.filter((e) => e.place.startsWith('change '))).toEqual([])
})
it('W07 reviews authors independently and reverses the decision without losing another proposal [cap:DO-60]', () => {
  const file = draft()
  expect(text(file)).toBe('Please Review data')
  expect(file.edit([{ edit: 'reviewChanges', changes: ['change 99'], accept: true }])).toHaveProperty('refused')
  done(file.edit([{ edit: 'reviewChanges', changes: 'all', by: 'Kim', accept: false }]))
  expect(text(file)).toBe('Please Review old data')
  expect(proposals(file)).toHaveLength(2)
  done(file.undo())
  expect(text(file)).toBe('Please Review data')
  expect(proposals(file)).toHaveLength(4)
  done(file.redo())
  done(file.edit([{ edit: 'reviewChanges', changes: 'all', by: 'Lee', accept: true }]))
  expect(proposals(file)).toEqual([])
  const bytes = done(file.exportOffice()).bytes, root = OfficePackage.open(bytes).xml('word/document.xml')
  if (root === undefined) throw new Error('Missing document')
  const names = [...everyElement(root)].map((e) => e.name)
  expect(names.filter((name) => ['w:ins', 'w:del', 'w:rPrChange', 'w:b', 'w:i'].includes(name))).toEqual(['w:b'])
  expect(text(done(documents.importOffice(bytes, 'Final.docx', { context: shelfContext })))).toBe('Please Review old data')
})
