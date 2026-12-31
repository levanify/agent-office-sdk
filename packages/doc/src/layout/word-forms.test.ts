import { Schema } from 'effect'
import { isRefusal, LocalSession, PersonId, type Guard } from '@office/core'
import {
  checkPackage,
  child,
  element,
  everyElement,
  OfficePackage,
  textOf,
  withChildren,
  writeXml,
} from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, openSnapshot, read } from '../public.ts'
import { done, host, main } from './section-widths.cases.ts'

const settings = 'word/settings.xml'
const at = (n: number) => 'paragraph ' + n
const field = (n: number, binding = 'approval') => ({ at: at(n), binding })
const control = (n: number, selected: string | null) => ({ edit: 'control', at: at(n), selected })
const opening = (n: number) => ({
  ...control(n, 'new'),
  options: [
    { value: 'new', label: 'New' },
    { value: 'ok', label: n === 3 ? 'Yes' : 'Approved' },
  ],
})
const protect = { edit: 'form', lockMode: 'forms', fields: [field(2), field(3)] }
const unlock = { edit: 'form', lockMode: 'none' }
const rewrite = { edit: 'setText', at: at(1), text: 'Different' }
function guard(
  role: 'owner' | 'editor' | 'viewer',
  via: 'person' | 'agent' = 'person',
  member = true,
  review = false,
): Guard {
  return {
    principal: {
      person: Schema.decodeUnknownSync(PersonId)('u_1'),
      role,
      via,
      member: () => member,
      ...(review ? { review: true } : {}),
    },
  }
}
function sample() {
  const file = documents.create('Decisions', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Fixed', 'Status ', 'Confirmed ', 'Other '].map((paragraph) => ({ paragraph })),
      },
    ]),
  )
  const session = new LocalSession(doc, done(file.save()), host)
  done(session.applyBatch([opening(2), opening(3), opening(4)]))
  return done(session.save())
}
function open(bytes = sample(), acting: Guard = guard('owner')) {
  return new LocalSession(doc, bytes, { ...host, guard: acting })
}
type Draft = ReturnType<typeof open>
const pack = (draft: Draft) =>
  OfficePackage.open(done(done(documents.open(done(draft.save()), host)).exportOffice()).bytes)
const back = (pack: OfficePackage) => done(done(documents.importOffice(pack.save(), 'Decisions.docx', host)).save())
function lines(draft: Draft) {
  return done(
    read(openSnapshot(done(draft.save())), {
      role: 'editor',
      what: 'content',
      limit: 4,
      after: undefined,
      place: undefined,
    }),
  ).text?.map((e) => e.text)
}
const initial = ['Fixed', 'Status New', 'Confirmed New', 'Other New']
const updated = ['Fixed', 'Status Approved', 'Confirmed Yes', 'Other New']
it('P10 W01 locks fixed Word content, fills repeated bindings and preserves the protection across undo and DOCX reopen [cap:CMD-DOCUMENT-FORM] [cap:DO-54]', () => {
  const draft = open()
  expect(isRefusal(draft.applyBatch([protect]))).toBe(false)
  expect(draft.applyBatch([rewrite])).toHaveProperty('refused', 'not_allowed')
  done(draft.undo())
  expect(child(pack(draft).xml(settings), 'w:documentProtection')).toBeUndefined()
  done(draft.redo())
  const written = pack(draft)
  expect(checkPackage(written)).toEqual([])
  expect(child(written.xml(settings), 'w:documentProtection')?.attributes).toMatchObject({
    'w:edit': 'forms',
    'w:enforcement': '1',
  })
  const body = written.xml(main)
  if (!body) throw Error('No document')
  expect([...everyElement(body)].filter((n) => n.name === 'w:tag').map((n) => n.attributes['w:val'])).toEqual([
    'ao-form:approval',
    'ao-form:approval',
  ])
  const editor = open(back(written), guard('editor', 'agent'))
  for (const edit of [
    rewrite,
    control(4, 'ok'),
    control(2, null),
    opening(3),
    { edit: 'moveBlocks', blocks: [at(1)], where: 'end' },
  ]) {
    expect(isRefusal(editor.applyBatch([edit]))).toBe(true)
    expect(lines(editor)).toEqual(initial)
  }
  expect(isRefusal(editor.applyBatch([control(2, 'ok'), control(3, 'else')]))).toBe(true)
  expect(lines(editor)).toEqual(initial)
  done(editor.applyBatch([control(3, 'ok')]))
  expect(lines(editor)).toEqual(updated)
  done(editor.undo())
  expect(lines(editor)).toEqual(initial)
  done(editor.redo())
  expect(lines(editor)).toEqual(updated)
  const owner = open(back(pack(editor)))
  expect(lines(owner)).toEqual(updated)
  done(owner.applyBatch([unlock]))
  expect(child(pack(owner).xml(settings), 'w:documentProtection')).toBeUndefined()
  done(owner.undo())
  expect(owner.applyBatch([rewrite])).toHaveProperty('refused', 'not_allowed')
  done(owner.redo())
  done(owner.applyBatch([rewrite]))
  expect(lines(owner)?.[0]).toBe('Different')
})
it('P10 W01 limits Word form management to the person owner and refuses ambiguous bindings before any changes [cap:CMD-DOCUMENT-FORM] [cap:DO-54]', () => {
  const before = sample()
  const draft = open(before)
  expect(isRefusal(draft.applyBatch([protect]))).toBe(false)
  const locked = done(draft.save())
  for (const principal of [
    {},
    guard('owner', 'agent'),
    guard('editor'),
    guard('viewer'),
    guard('owner', 'person', false),
    guard('owner', 'person', true, true),
  ]) {
    expect(open(before, principal).applyBatch([protect])).toHaveProperty('refused', 'not_allowed')
    expect(open(locked, principal).applyBatch([unlock])).toHaveProperty('refused', 'not_allowed')
  }
  for (const fields of [[field(1)], [field(2), field(2, 'other')], [field(2, 'wrong name')], []]) {
    const invalid = open(before)
    expect(isRefusal(invalid.applyBatch([{ ...protect, fields }]))).toBe(true)
    expect(done(invalid.save())).toEqual(before)
  }
  const inconsistent = open(before)
  done(inconsistent.applyBatch([control(2, 'ok')]))
  expect(isRefusal(inconsistent.applyBatch([protect]))).toBe(true)
})
it('P10 W01 keeps foreign Word restrictions and unknown control markup unchanged when an owner tries to edit [cap:CMD-DOCUMENT-FORM] [cap:DO-54]', () => {
  const imported = pack(open())
  const xml = imported.xml(settings),
    body = imported.xml(main)
  if (!xml || !body) throw Error('Missing main parts')
  const protection = element('w:documentProtection', { 'w:edit': 'readOnly', 'w:enforcement': '1' })
  imported.setXml(settings, withChildren(xml, [...xml.children, protection]))
  const value = element('w:sdtContent', {}, [element('w:r', {}, [element('w:t', {}, ['Kept'])])])
  const unknown = element('w:sdt', {}, [element('w:sdtPr', {}, [element('w:comboBox')]), value])
  const inside = child(body, 'w:body'),
    p = child(inside, 'w:p')
  if (!inside || !p) throw Error('Missing first paragraph')
  const modified = withChildren(
    inside,
    inside.children.map((e) => (e === p ? withChildren(p, [...p.children, unknown]) : e)),
  )
  imported.setXml(
    main,
    withChildren(
      body,
      body.children.map((e) => (e === inside ? modified : e)),
    ),
  )
  const locked = open(back(imported))
  expect(locked.applyBatch([rewrite])).toHaveProperty('refused', 'not_allowed')
  for (const edit of [control(2, 'ok'), unlock, protect]) expect(isRefusal(locked.applyBatch([edit]))).toBe(true)
  const result = pack(locked)
  expect(child(result.xml(settings), 'w:documentProtection')).toEqual(protection)
  const root = result.xml(main)
  if (!root) throw Error('Missing main')
  const kept = [...everyElement(root)].find((n) => n.name === 'w:sdt')
  if (!kept) throw Error('Missing combo box')
  expect(textOf(kept)).toBe('Kept')
  expect(writeXml(kept, false)).toBe(writeXml(unknown, false))
})
