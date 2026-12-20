import { readFile } from 'node:fs/promises'
import { isRefusal, type Refusal } from '@office/core'
import { loadFonts, shelfContext, type FontBook, type Instruction } from '@office/draw'
import { child, childrenOf, OfficePackage } from '@office/ooxml'
import { beforeAll, expect, it } from 'vitest'
import { documents, openSnapshot } from '../public.ts'

let fonts: FontBook
beforeAll(async () => { fonts = await loadFonts((name) => readFile(new URL(`../../../draw/fonts/${name}`, import.meta.url))) })
function done<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const host = { context: shelfContext }, start = 'paragraph 1', next = 'paragraph 4'
function draft() {
  const file = documents.create('Interruption', host)
  done(file.edit([
    { edit: 'insertBlocks', where: 'end', blocks: ['Start', 'Nested', 'Aside', 'Return', 'End'].map((paragraph) => ({ paragraph })) },
    { edit: 'setList', paragraphs: [start, 'paragraph 2'], list: { numbers: '1.1.1' } },
    { edit: 'setList', paragraphs: ['paragraph 2'], level: 2 },
    { edit: 'setParagraphStyle', at: next, style: { startOnNewPage: true } },
  ]))
  return file
}
type Draft = ReturnType<typeof draft>
function labels(file: Draft) {
  const reader = openSnapshot(done(file.save()))
  return reader.blocks.map((b) => reader.label(b.id)?.text)
}
const words = (items: readonly Instruction[]): string => items.map((i): string => 'inside' in i ? words(i.inside) : i.kind === 'glyphs' ? i.text : '').join('').replaceAll(/\s/g, '')

it('W02 refuses to discard a new numbering template when continuation is requested in the same edit [cap:DO-12]', () => {
  const file = draft(), base = file.revision, previous = labels(file)
  expect(file.edit([
    { edit: 'setText', at: next, text: 'Changed' },
    { edit: 'setList', paragraphs: [next], list: { numbers: 'A.' }, continues: start },
  ])).toHaveProperty('refused', 'invalid')
  expect(file.revision).toBe(base)
  expect(done(file.read({ place: next })).text?.[0]?.text).toBe('Return')
  expect(labels(file)).toEqual(previous)
})

it('W02 resumes a nested list across prose and a page break and restarts only the suffix through DOCX reopen [cap:DO-12]', () => {
  const file = draft(), other = documents.open(done(file.save()), host), base = file.revision
  done(file.editAt(base, [{ edit: 'setList', paragraphs: [next, 'paragraph 5'], continues: start }]))
  const ongoing = ['1.', '1.1', undefined, '2.', '3.']
  expect(labels(file)).toEqual(ongoing)
  expect(file.editAt(base, [{ edit: 'setList', paragraphs: [next], restartAt: 7 }])).toHaveProperty('refused', 'changed_since')
  const pages = done(file.pages(fonts))
  expect(words(pages.page(1)?.instructions ?? [])).toContain('2.Return')
  done(file.edit([{ edit: 'setList', paragraphs: [next], restartAt: 7 }]))
  const after = ['1.', '1.1', undefined, '7.', '8.']
  expect(labels(file)).toEqual(after)
  done(file.undo())
  expect(labels(file)).toEqual(ongoing)
  done(file.redo())
  expect(labels(other)).toEqual(['1.', '1.1', undefined, undefined, undefined])
  const bytes = done(file.exportOffice()).bytes, pack = OfficePackage.open(bytes)
  const ps = childrenOf(child(pack.xml('word/document.xml'), 'w:body'), 'w:p')
  const lists = ps.map((p) => child(child(p, 'w:pPr'), 'w:numPr'))
  const ids = lists.map((num) => child(num, 'w:numId')?.attributes['w:val'])
  expect(ids[0]).toBe(ids[1])
  expect(ids[0]).not.toBe(ids[3])
  expect(ids[3]).toBe(ids[4])
  expect(child(lists[1], 'w:ilvl')?.attributes['w:val']).toBe('1')
  const restart = childrenOf(pack.xml('word/numbering.xml'), 'w:num').find((n) => n.attributes['w:numId'] === ids[3])
  expect(child(child(restart, 'w:lvlOverride'), 'w:startOverride')?.attributes['w:val']).toBe('7')
  expect(labels(done(documents.importOffice(bytes, 'Lists.docx', host)))).toEqual(after)
})
