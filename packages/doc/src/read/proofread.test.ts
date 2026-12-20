import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { child, childrenOf, OfficePackage, textOf } from '@office/ooxml'
import { expect, it } from 'vitest'
import { documents, openSnapshot, read, type ProofreadAsk } from '../public.ts'

function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, at = 'paragraph 1'
function draft() {
  const file = documents.create('Proof', host)
  done(file.edit([{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: [
    { text: 'Zoya ' }, { text: 'teh', style: { bold: true } }, { text: ' chat teh.' },
  ] }] }]))
  return file
}
type Draft = ReturnType<typeof draft>
const text = (file: Draft) => done(file.read({ place: at })).text?.[0]?.text
const spelling = { from: 0, to: 3, kind: 'spelling', replacement: 'the' }
const inspect = (file: Draft, provider: ProofreadAsk['provider'], selection = { from: 5, to: 8 }) => read(openSnapshot(done(file.save())), {
  what: 'proofread', role: 'editor', revision: file.revision, query: { at, language: 'en-US', selection }, provider,
})

it('W01 ties a correction to one selected occurrence and rejects stale acceptance after a later edit [cap:DO-08]', () => {
  const file = draft(), seen: string[] = [], base = file.revision
  const result = inspect(file, ({ text }) => { seen.push(text); return [spelling] })
  expect(result).toMatchObject({ proof: { revision: base, fixes: [{ kind: 'spelling', from: 5, to: 8, edit: { edit: 'setText', text: 'the' } }] } })
  expect(seen).toEqual(['teh'])
  const fix = done(result).proof?.fixes[0]
  if (fix === undefined) throw new Error('Missing suggestion')
  expect(file.revision).toBe(base)
  done(file.edit([{ edit: 'setText', at, part: { from: 0, to: 0 }, text: 'Dear ' }]))
  expect(file.editAt(base, [fix.edit])).toHaveProperty('refused', 'changed_since')
  expect(file.edit([fix.edit])).toHaveProperty('refused', 'invalid')
  expect(text(file)).toBe('Dear Zoya teh chat teh.')
})

it('W01 checks adjacent languages separately and accepts only the chosen spelling fix across DOCX reopen [cap:DO-08]', () => {
  const file = draft()
  done(file.edit([
    { edit: 'setTextStyle', at, style: { language: 'en-US' } },
    { edit: 'setTextStyle', at, part: { find: 'chat' }, style: { language: 'fr-FR' } },
  ]))
  const restored = done(documents.importOffice(done(file.exportOffice()).bytes, 'Before.docx', host))
  const seen: string[][] = []
  const proof = done(inspect(restored, ({ language, text }) => {
    seen.push([language, text])
    if (language === 'fr-FR') return [{ from: 0, to: 4, kind: 'grammar', replacement: 'chats' }]
    return [{ ...spelling, from: text.indexOf('teh'), to: text.indexOf('teh') + 3 }]
  }, { from: 0, to: 18 })).proof
  expect(seen).toEqual([['en-US', 'Zoya teh '], ['fr-FR', 'chat'], ['en-US', ' teh.']])
  expect(proof?.fixes.map((f) => [f.kind, f.language, f.from, f.to])).toEqual([['spelling', 'en-US', 5, 8], ['grammar', 'fr-FR', 9, 13], ['spelling', 'en-US', 14, 17]])
  const fix = proof?.fixes[0]
  if (fix === undefined || proof === undefined) throw new Error('Missing correction')
  done(restored.editAt(proof.revision, [fix.edit]))
  expect(restored.editAt(proof.revision, [fix.edit])).toHaveProperty('refused', 'changed_since')
  expect(text(restored)).toBe('Zoya the chat teh.')
  expect(text(file)).toBe('Zoya teh chat teh.')
  done(restored.undo())
  expect(text(restored)).toBe(text(file))
  done(restored.redo())
  const bytes = done(restored.exportOffice()).bytes
  const p = child(child(OfficePackage.open(bytes).xml('word/document.xml'), 'w:body'), 'w:p')
  const runs = childrenOf(p, 'w:r')
  expect(child(child(runs.find((r) => textOf(r) === 'chat'), 'w:rPr'), 'w:lang')?.attributes['w:val']).toBe('fr-FR')
  expect(child(child(runs.find((r) => textOf(r) === 'the'), 'w:rPr'), 'w:b')).toBeDefined()
  expect(text(done(documents.importOffice(bytes, 'After.docx', host)))).toBe('Zoya the chat teh.')
})

it('W07 withholds proofing text from non-editors and refuses invalid suggestions without mutation [cap:DO-08]', () => {
  const file = draft(), revision = file.revision, reader = openSnapshot(done(file.save()))
  for (const role of ['viewer', 'commenter'] as const) {
    const result = read(reader, { what: 'proofread', role, revision, query: { at, language: 'en' }, provider: () => { throw new Error('Unexpected disclosure') } })
    expect(result).toHaveProperty('refused', 'not_allowed')
  }
  for (const fix of [{ ...spelling, to: 4 }, { ...spelling, replacement: 'new\rline' }, { ...spelling, replacement: '\uD800' }, { ...spelling, edit: 'deleteBlocks' }]) {
    expect(inspect(file, () => [fix])).toHaveProperty('refused', 'invalid')
  }
  expect(file.edit([{ edit: 'setTextStyle', at, style: { language: 'a language' } }])).toHaveProperty('refused', 'invalid')
  expect(file.revision).toBe(revision)
  expect(text(file)).toBe('Zoya teh chat teh.')
})

it('W07 keeps linked and proposed words out of local proofing and refuses split characters [cap:DO-08]', () => {
  const file = draft(), seen: string[] = []
  done(file.edit([
    { edit: 'setHyperlink', at, part: { find: 'chat' }, to: 'https://example.org' },
    { edit: 'setText', at, part: { from: 18, to: 18 }, text: ' suggested', tracked: true },
  ]))
  const result = inspect(file, ({ text }) => { seen.push(text); return [] }, { from: 0, to: 28 })
  expect(result).toMatchObject({ proof: { fixes: [] } })
  expect(seen).toEqual(['Zoya teh ', ' teh.'])
  const emoji = draft()
  done(emoji.edit([{ edit: 'setText', at, text: '😀' }]))
  expect(inspect(emoji, () => [{ ...spelling, to: 1 }], { from: 0, to: 2 })).toHaveProperty('refused', 'invalid')
  expect(inspect(emoji, () => { throw new Error('Invalid range') }, { from: 1, to: 2 })).toHaveProperty('refused', 'invalid')
})
