import { isRefusal, LocalSession } from '@office/core'
import {
  checkPackage,
  child,
  childrenOf,
  element,
  everyElement,
  mapElements,
  OfficePackage,
  textOf,
  withChildren,
  type Element,
} from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, openSnapshot, read, snapshotFor } from '../public.ts'
import { done, host, main } from './section-widths.cases.ts'

const options = [
  { value: 'todo', label: 'To review' },
  { value: 'ok', label: 'Approved' },
  { value: 'hold', label: 'Private hold' },
]
const choose = (selected: string | null, at = 'paragraph 1') => ({ edit: 'control', at, selected })
const create = { ...choose('todo'), options, status: true }
function draft() {
  const file = documents.create('Choices', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: 'Review: ' }, { paragraph: 'Next' }] }]))
  return new LocalSession(doc, done(file.save()), host)
}
type Draft = ReturnType<typeof draft>
const snapshot = (draft: Draft) => openSnapshot(done(draft.save()))
const exported = (session: Draft) =>
  OfficePackage.open(done(done(documents.open(done(session.save()), host)).exportOffice()).bytes)
function first(pack: OfficePackage) {
  const root = pack.xml(main)
  if (!root) throw Error('No main document')
  return root
}
const inside = (p: Element) => [...everyElement(p)].find((n) => n.name === 'w:sdt')
const inspect = (draft: Draft, place = 'paragraph 1') =>
  done(read(snapshot(draft), { what: 'object', place, limit: 1, after: undefined, role: 'editor' })).objects?.[0]
function imported(pack: OfficePackage) {
  const file = done(documents.importOffice(pack.save(), 'Status.docx', host))
  return new LocalSession(doc, done(file.save()), host)
}
it('W01 stores the selected status by stable value through moves, undo, label changes and Word reopen [cap:CMD-DOCUMENT-CONTROL] [cap:DO-52]', () => {
  const session = draft()
  expect(isRefusal(session.applyBatch([create]))).toBe(false)
  const current = inspect(session)
  if (!current) throw Error('Missing paragraph')
  expect(current).toMatchObject({
    text: 'Review: To review',
    documentControl: { selected: 'todo', status: true, options },
  })
  done(session.applyBatch([choose('ok')]))
  expect(inspect(session)).toMatchObject({ text: 'Review: Approved', documentControl: { selected: 'ok' } })
  done(session.undo())
  expect(inspect(session)).toMatchObject({ text: 'Review: To review', documentControl: { selected: 'todo' } })
  done(session.redo())
  const renamed = options.map((item) => (item.value === 'ok' ? { ...item, label: 'Cleared' } : item))
  done(
    session.applyBatch([
      { edit: 'moveBlocks', blocks: ['paragraph 1'], where: 'end' },
      { ...choose('ok', current.id), options: renamed },
    ]),
  )
  const pack = exported(session)
  expect(checkPackage(pack)).toEqual([])
  const node = inside(first(pack)),
    props = child(node, 'w:sdtPr'),
    list = child(props, 'w:dropDownList')
  expect(child(props, 'w:alias')?.attributes['w:val']).toBe('Status')
  expect(child(props, 'w:id')?.attributes['w:val']).toMatch(/^\d+$/)
  expect(list?.attributes['w:lastValue']).toBe('ok')
  expect(
    childrenOf(list, 'w:listItem').map((item) => [item.attributes['w:value'], item.attributes['w:displayText']]),
  ).toEqual([
    ['todo', 'To review'],
    ['ok', 'Cleared'],
    ['hold', 'Private hold'],
  ])
  expect(textOf(child(node, 'w:sdtContent'))).toBe('Cleared')
  const again = imported(pack)
  expect(inspect(again, 'paragraph 2')).toMatchObject({
    text: 'Review: Cleared',
    documentControl: { selected: 'ok', options: renamed, status: true },
  })
  done(again.applyBatch([choose('todo', 'paragraph 2'), choose(null, 'paragraph 2')]))
  expect(inspect(again, 'paragraph 2')?.text).toBe('Review: To review')
  expect(inside(first(exported(again)))).toBeUndefined()
  done(again.undo())
  expect(inspect(again, 'paragraph 2')).toMatchObject({ text: 'Review: Cleared', documentControl: { selected: 'ok' } })
})
it('W01 rejects invalid choices atomically and keeps the option list out of viewer snapshots and historical reads [cap:CMD-DOCUMENT-CONTROL] [cap:DO-52]', () => {
  const file = draft()
  expect(isRefusal(file.applyBatch([create]))).toBe(false)
  for (const invalid of [
    choose('Approved'),
    choose('absent'),
    choose('ok', 'paragraph 2'),
    { ...create, selected: null },
    { ...create, options: [...options, { value: 'todo', label: 'Duplicate' }] },
    { ...create, options: [...options, { value: 'other', label: 'Approved' }] },
    { ...create, options: [...options, { value: 'test', label: ' ' }] },
  ]) {
    expect(isRefusal(file.applyBatch([choose('ok'), invalid]))).toBe(true)
    expect(inspect(file)).toMatchObject({ text: 'Review: To review', documentControl: { selected: 'todo' } })
  }
  const reader = snapshot(file)
  const ask = { what: 'object', place: 'paragraph 1', limit: 1, after: undefined } as const
  expect(JSON.stringify(done(read(reader, { ...ask, role: 'editor', historyDisplay: '2026-12-19' })))).not.toContain(
    'documentControl',
  )
  for (const role of ['viewer', 'commenter'] as const) {
    const result = done(read(reader, { ...ask, role }))
    expect(result.objects?.[0]?.text).toBe('Review: To review')
    expect(JSON.stringify(result)).not.toMatch(/documentControl|Private hold|Approved/)
    const copy = new LocalSession(doc, snapshotFor(reader, role), host)
    expect(JSON.stringify(first(exported(copy)))).not.toMatch(/Private hold|Approved|w:lastValue|w:listItem/)
  }
})
function native(lock?: string) {
  const pack = exported(draft())
  const props = element('w:sdtPr', {}, [
    element('w:alias', { 'w:val': 'Category' }),
    element('w:id', { 'w:val': '82' }),
    ...(lock !== undefined ? [element(lock, { 'w:val': 'contentLocked' })] : []),
    element(
      'w:dropDownList',
      { 'w:lastValue': 'todo' },
      options.map(({ label, value }) => element('w:listItem', { 'w:displayText': label, 'w:value': value })),
    ),
  ])
  const selected = element('w:sdtContent', {}, [
    element('w:r', {}, [element('w:rPr', {}, [element('w:b')]), element('w:t', {}, ['Approved'])]),
  ])
  const firstTree = first(pack),
    p = child(child(firstTree, 'w:body'), 'w:p')
  pack.setXml(
    main,
    mapElements(firstTree, (e) =>
      e === p ? withChildren(e, [...e.children, element('w:sdt', {}, [props, selected])]) : e,
    ),
  )
  return imported(pack)
}
it('W01 follows the displayed label of an imported dropdown while preserving Word identity, formatting and locked controls [cap:CMD-DOCUMENT-CONTROL] [cap:DO-52]', () => {
  const file = native()
  expect(inspect(file)).toMatchObject({
    text: 'Review: Approved',
    documentControl: { status: false, selected: 'ok', options },
  })
  done(file.applyBatch([choose('todo')]))
  const node = inside(first(exported(file))),
    props = child(node, 'w:sdtPr')
  expect(child(props, 'w:id')?.attributes['w:val']).toBe('82')
  expect(child(props, 'w:alias')?.attributes['w:val']).toBe('Category')
  expect(child(child(props, 'w:dropDownList'), 'w:listItem')?.attributes['w:value']).toBe('todo')
  expect(child(child(child(child(node, 'w:sdtContent'), 'w:r'), 'w:rPr'), 'w:b')).toBeDefined()
  expect(textOf(child(node, 'w:sdtContent'))).toBe('To review')
  for (const name of ['w:lock', 'w:dataBinding']) {
    const locked = native(name)
    const before = inside(first(exported(locked)))
    expect(isRefusal(locked.applyBatch([create]))).toBe(true)
    expect(inside(first(exported(locked)))).toEqual(before)
  }
})
