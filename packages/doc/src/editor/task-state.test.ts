import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, element, OfficePackage, textOf, withChildren } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, type DocumentEdit } from '../public.ts'
import { copiedHtml } from './copy-html.ts'
import { ParagraphOrder } from './paragraph-order.ts'

const host = { context: shelfContext }, main = 'word/document.xml'
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function list() {
  const file = documents.create('Tasks', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: ['Review', 'Confirm', 'Confirm', 'Notes'].map((paragraph) => ({ paragraph })) },
    { edit: 'setList', paragraphs: ['paragraph 1', 'paragraph 2', 'paragraph 3'], list: { numbers: '1.1.1' } },
    { edit: 'setList', paragraphs: ['paragraph 2', 'paragraph 3'], level: 2 },
  ]))
  return file
}
type File = ReturnType<typeof list>
const task = (at: string, checked: boolean): DocumentEdit => ({ edit: 'setList', paragraphs: [at], checked })
const item = (file: File, at: string) => done(file.read({ what: 'object', place: at })).objects?.[0]
const labels = (file: File) => {
  const doc = openSnapshot(done(file.save()))
  return doc.blocks.map((b) => doc.label(b.id)?.text)
}

it('W02 toggles one of two equally named subtasks, moves the family and undoes each operation separately [cap:DO-13]', () => {
  const file = list(), ids = [1, 2, 3].map((i) => item(file, 'paragraph ' + i)?.id ?? ''), first = ids[1] ?? '', second = ids[2] ?? ''
  expect(file.edit([task(first, false), task(second, false)])).toMatchObject({ kind: 'edit' })
  const other = documents.open(done(file.save()), host), base = file.revision
  done(file.editAt(base, [task(second, true)]))
  expect(file.editAt(base, [task(second, false)])).toHaveProperty('refused', 'changed_since')
  expect(item(file, first)).toMatchObject({ task: { checked: false, label: 'Confirm' } })
  expect(item(file, second)).toMatchObject({ task: { checked: true, label: 'Confirm' } })
  done(file.edit([{ edit: 'moveBlocks', blocks: ids, where: 'end' }]))
  expect(labels(file)).toEqual([undefined, '1.', '1.1', '1.2'])
  expect(item(file, 'paragraph 4')).toMatchObject({ id: second, task: { checked: true } })
  done(file.undo())
  expect(item(file, 'paragraph 3')).toMatchObject({ id: second, task: { checked: true } })
  done(file.undo())
  expect(item(file, second)).toMatchObject({ task: { checked: false } })
  done(file.redo())
  done(file.redo())
  expect(item(other, second)).toMatchObject({ task: { checked: false } })
  done(file.edit([task(second, true)]))
  expect(item(file, second)).toMatchObject({ text: '☒Confirm', task: { checked: true } })
})

it('W08 keeps the fallback and checkbox in agreement through DOCX import and refuses a locked checkbox [cap:DO-13]', () => {
  const file = list(), at = 'paragraph 2'
  done(file.edit([task(at, true)]))
  const bytes = done(file.exportOffice()).bytes, pack = OfficePackage.open(bytes), root = pack.xml(main), body = child(root, 'w:body')
  const p = childrenOf(body, 'w:p')[1], control = child(p, 'w:sdt'), props = child(control, 'w:sdtPr')
  if (root === undefined || body === undefined || p === undefined || control === undefined || props === undefined) throw new Error('Missing task control')
  expect(root.attributes['xmlns:w14']).toBe('http://schemas.microsoft.com/office/word/2010/wordml')
  expect(child(child(props, 'w14:checkbox'), 'w14:checked')?.attributes['w14:val']).toBe('1')
  expect(textOf(child(control, 'w:sdtContent'))).toBe('☒')
  const copy = done(documents.importOffice(bytes, 'Task.docx', host))
  expect(item(copy, at)).toMatchObject({ task: { checked: true, label: 'Confirm' } })
  done(copy.edit([task(at, false)]))
  const doc = openSnapshot(done(copy.save())), flow = new ParagraphOrder().body(doc), block = flow.ids[1] ?? ''
  const html = copiedHtml({ doc, lostIn: () => [] }, flow, { from: { block, at: 0 }, to: { block, at: 8 } }, undefined)
  expect(html.replaceAll(/<[^>]+>/g, '')).toBe('☐Confirm')
  const locked = withChildren(props, [...props.children, element('w:lock', { 'w:val': 'sdtContentLocked' })])
  const next = withChildren(control, control.children.map((c) => c === props ? locked : c))
  const changed = withChildren(p, p.children.map((c) => c === control ? next : c))
  const inside = withChildren(body, body.children.map((c) => c === p ? changed : c))
  pack.setXml(main, withChildren(root, root.children.map((c) => c === body ? inside : c)))
  const protectedFile = done(documents.importOffice(pack.save(), 'Locked.docx', host)), before = done(protectedFile.save())
  const invalid: DocumentEdit[] = [task(at, false), task('paragraph 4', true), { edit: 'setList', paragraphs: [at, 'paragraph 3'], checked: true }]
  for (const edit of invalid) {
    expect(protectedFile.edit([task('paragraph 3', true), edit])).toHaveProperty('refused', 'invalid')
    expect(done(protectedFile.save())).toEqual(before)
  }
})
