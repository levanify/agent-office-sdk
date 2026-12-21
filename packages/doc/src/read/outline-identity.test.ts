import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read } from '../public.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }
function draft() {
  const file = documents.create('Hierarchy', host)
  const parent = { paragraph: 'Sales', named: 'Heading 1' }, child = { paragraph: 'Profit', named: 'Heading 3' }
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [parent, child, parent, child, { paragraph: 'Detail' }] }]))
  return file
}
type File = ReturnType<typeof draft>
const outline = (file: File) => done(file.read({ what: 'outline' })).outline?.filter((e) => e.title.includes('(heading ')) ?? []
it('W02 keeps the nearest parent ID with a skipped heading level across page limits, movement and undo [cap:DO-16]', () => {
  const file = draft(), initial = outline(file), base = file.revision, saved = done(file.save()), ids = initial.map((h) => h.id ?? '')
  expect(new Set(ids).size).toBe(4)
  expect(initial.map((h) => h.place)).toEqual(ids)
  expect(initial).toMatchObject([{ depth: 1 }, { depth: 3, parent: ids[0] }, { depth: 1 }, { depth: 3, parent: ids[2] }])
  const page = done(read(openSnapshot(saved), { what: 'outline', role: 'viewer', after: '3', limit: 1, place: undefined }))
  expect(page.outline).toEqual([initial[3]])
  expect(file.revision).toBe(base)
  expect(done(file.save())).toEqual(saved)
  done(file.edit([{ edit: 'moveBlocks', blocks: ['paragraph 1', 'paragraph 2'], where: 'end' }]))
  expect(outline(file)).toEqual([initial[2], initial[3], initial[0], initial[1]])
  done(file.undo())
  expect(outline(file)).toEqual(initial)
  done(file.redo())
  const restored = done(documents.importOffice(done(file.exportOffice()).bytes, 'Moved.docx', host)), reopened = outline(restored)
  expect(reopened[1]).toMatchObject({ depth: 3, parent: reopened[0]?.id })
  expect(reopened[3]).toMatchObject({ depth: 3, parent: reopened[2]?.id })
})

it('W02 opens each address-like heading at its own paragraph and leaves ordinary paths readable [cap:DO-16]', () => {
  const file = documents.create('Addresses', host), labels = ['Overview', 'paragraph 1', 'Revenue > Expenses', 'change 8', 'k_1234', 'Plans, paragraph 2', 'Goals/link 1']
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: labels.map((paragraph) => ({ paragraph, named: 'Heading 1' })) }]))
  const entries = outline(file)
  expect(entries).toHaveLength(labels.length)
  expect(entries[0]?.place).toBe('Overview')
  for (const h of entries.slice(1)) {
    expect(h.place).toBe(h.id)
    expect(done(file.read({ what: 'object', place: h.place })).objects?.[0]?.id).toBe(h.id)
  }
})
