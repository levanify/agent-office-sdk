import { Schema } from 'effect'
import { isRefusal, LocalSession, OpenArtifact, PersonId, type Guard } from '@office/core'
import { child, element, mapElements, OfficePackage, withChildren, writeXml } from '@office/ooxml'
import { expect, it } from 'vitest'
import { doc, documents, openSnapshot, read } from '../public.ts'
import { done, host, main } from './section-widths.cases.ts'

const settings = 'word/settings.xml'
const at = (n: number) => 'paragraph ' + n
const choose = (n: number, selected: string) => ({ edit: 'control', at: at(n), selected })
const options = [
  { value: 'new', label: 'New' },
  { value: 'ok', label: 'Approved' },
]
const rewrite = { edit: 'setText', at: at(1), text: 'Different' }
const guard = (role: 'owner' | 'editor', via: 'person' | 'agent' = 'person'): Guard => ({
  principal: { person: Schema.decodeUnknownSync(PersonId)('u_1'), role, via, member: () => true },
})
const open = (bytes: Uint8Array, acting: Guard) => new LocalSession(doc, bytes, { ...host, guard: acting })
type Draft = ReturnType<typeof open>
function form() {
  const file = documents.create('Decisions', host)
  done(
    file.edit([
      {
        edit: 'insertBlocks',
        where: 'end',
        blocks: ['Fixed', 'Status ', 'Again '].map((paragraph) => ({ paragraph })),
      },
    ]),
  )
  const owner = open(done(file.save()), guard('owner'))
  done(owner.applyBatch([2, 3].map((n) => ({ ...choose(n, 'new'), options }))))
  return owner
}
const protect = {
  edit: 'form',
  lockMode: 'forms',
  fields: [2, 3].map((n) => ({ at: at(n), binding: 'approval' })),
}
const pack = (draft: Draft) =>
  OfficePackage.open(done(done(documents.open(done(draft.save()), host)).exportOffice()).bytes)
const back = (file: OfficePackage) => done(done(documents.importOffice(file.save(), 'Decisions.docx', host)).save())
const lines = (draft: Draft) =>
  done(
    read(openSnapshot(done(draft.save())), {
      role: 'editor',
      what: 'content',
      limit: 3,
      after: undefined,
      place: undefined,
    }),
  ).text?.map((e) => e.text)
function filledInWord() {
  const owner = form()
  done(owner.applyBatch([protect]))
  const file = pack(owner),
    body = file.xml(main)
  if (!body) throw Error('No document')
  let seen = 0
  file.setXml(
    main,
    mapElements(body, (e) => (e.name === 'w:sdtContent' && ++seen === 1 ? withWords(e, 'Approved') : e)),
  )
  return back(file)
}
const withWords = (content: Parameters<typeof mapElements>[0], words: string) =>
  mapElements(content, (e) => (e.name === 'w:t' ? withChildren(e, [words]) : e))

it('P10 W01 keeps a form usable when Word returns different selections under one binding and restores both on undo [cap:CMD-DOCUMENT-FORM] [cap:DO-54]', () => {
  const returned = ['Fixed', 'Status Approved', 'Again New']
  const editor = open(filledInWord(), guard('editor', 'agent'))
  expect(lines(editor)).toEqual(returned)
  expect(editor.applyBatch([rewrite])).toHaveProperty('refused', 'not_allowed')
  expect(isRefusal(editor.applyBatch([choose(2, 'ok')]))).toBe(false)
  expect(lines(editor)).toEqual(['Fixed', 'Status Approved', 'Again Approved'])
  done(editor.undo())
  expect(lines(editor)).toEqual(returned)
  done(editor.redo())
  expect(lines(editor)).toEqual(['Fixed', 'Status Approved', 'Again Approved'])
  const owner = open(filledInWord(), guard('owner'))
  done(owner.applyBatch([{ edit: 'form', lockMode: 'none' }]))
  done(owner.applyBatch([rewrite]))
  expect(lines(owner)).toEqual(['Different', 'Status Approved', 'Again New'])
})
it('P10 W01 edits a file whose enforced Word setting restricts nothing and keeps formatting limits closed [cap:CMD-DOCUMENT-FORM] [cap:DO-54]', () => {
  const withRule = (attributes: Readonly<Record<string, string>>) => {
    const file = pack(form()),
      xml = file.xml(settings)
    if (!xml) throw Error('No settings')
    const rule = element('w:documentProtection', { ...attributes, 'w:enforcement': '1' })
    file.setXml(settings, withChildren(xml, [...xml.children, rule]))
    return { rule, draft: open(back(file), guard('editor')) }
  }
  for (const attributes of [{ 'w:edit': 'none' }, {}]) {
    const { rule, draft } = withRule(attributes)
    expect(isRefusal(draft.applyBatch([rewrite]))).toBe(false)
    expect(child(pack(draft).xml(settings), 'w:documentProtection')).toEqual(rule)
  }
  for (const attributes of [{ 'w:formatting': '1' }, { 'w:edit': 'comments' }]) {
    const { rule, draft } = withRule(attributes),
      refusal = draft.applyBatch([rewrite])
    expect(isRefusal(refusal) ? refusal.refused : 'accepted').toBe('not_allowed')
    expect(isRefusal(refusal) ? refusal.message : '').toContain('cannot be managed here')
    expect(child(pack(draft).xml(settings), 'w:documentProtection')).toEqual(rule)
  }
})
it('P10 W01 refuses a recorded edit of another name that carries the protection setting from an editor [cap:CMD-DOCUMENT-FORM] [cap:DO-54]', () => {
  const start = done(form().save())
  const source = new OpenArtifact(doc, start)
  const slot = {
    kind: 'slot',
    path: source.reader.related('settings') ?? '',
    key: 'w:documentProtection',
    xml: writeXml(element('w:documentProtection', { 'w:edit': 'readOnly', 'w:enforcement': '1' }), false),
  }
  const forged = [{ edit: 'setText', version: 1, recorded: { steps: [slot] } }]
  for (const acting of [guard('editor'), guard('owner', 'agent')]) {
    const file = new OpenArtifact(doc, start)
    expect(file.accept(forged, undefined, acting)).toHaveProperty('refusal.refused', 'not_allowed')
    expect(file.save()).toEqual(start)
  }
})
